import {
  saveWorkbookViaSidecar,
  readArchiveEntriesText,
  readArchiveEntryText,
} from '@genoffice/xlsx-gateway/gateway/xlsx-package-io'
import type { CellEdit, SheetStructuralOps } from '@genoffice/xlsx-gateway/gateway/xlsx-gateway'
import type { SheetEditPlan } from '@genoffice/xlsx-gateway/gateway/xlsx-sheets'
import { decodeCsvBuffer } from '@genoffice/xlsx-gateway/gateway/csv-import'
import {
  blankXlsxBuffer,
  csvToXlsxBufferForOpen,
} from '@genoffice/xlsx-gateway/gateway/csv-import-xlsx'
import { refreshableQueriesOf } from '@genoffice/xlsx-gateway/gateway/xlsx-connection-refresh'
import type { PartReader } from '@genoffice/xlsx-gateway/gateway/xlsx-connections'
import { listWorkbookQueries } from '@genoffice/xlsx-gateway/gateway/xlsx-connections'
import { parsePivotDefinition } from '@genoffice/xlsx-gateway/gateway/xlsx-pivot'
import { parseSlicerState } from '@genoffice/xlsx-gateway/gateway/xlsx-slicer'
import { z } from 'zod'
import {
  externalLinksResultSchema,
  workbookConnectionsResultSchema,
  workbookFileSchema,
  workbookPivotDefinitionSchema,
  workbookQueriesResultSchema,
  workbookRedactionsResultSchema,
  workbookSlicerStateResultSchema,
  type ExternalLinksResult,
  type WorkbookConnectionsResult,
  type WorkbookFile,
  type WorkbookFilterRequest,
  type WorkbookFindCellsRequest,
  type WorkbookFormulaCellsRequest,
  type WorkbookMediaRequest,
  type WorkbookPivotDefinition,
  type WorkbookQueriesResult,
  type WorkbookRangeRequest,
  type WorkbookRecalcRequest,
  type WorkbookRecalcResult,
  type WorkbookRedactionsResult,
  type WorkbookSaveRequest,
  type WorkbookSlicerState,
} from '../shared/desktop-api'
import { putFile, takeFile, rmSync, mkdirSync } from '@genoffice/host/memfs'
import { assertZipInflatesWithinLimits } from '@genoffice/zip-gate'
import type { XlsxSidecarClient } from './sidecar-client'
import { manifestNamesSchema, readWorkbookRedactionPart } from './workbook-redactions'

/**
 * The Excel backend that the desktop build ran in its main process, now in a
 * Web Worker: workbook sessions over the WebAssembly xlsx engine, with every
 * file living in the worker's in-memory file system. The page hands it bytes
 * and gets bytes back; where those bytes come from and go to is the host's
 * business (packages/host), never the worker's.
 */

interface SessionInfo {
  /** the bytes the session streams from, in the in-memory file system */
  snapshotPath: string
  /** the session's own directory, removed when it closes */
  dir: string
  sheetNames: Map<string, string>
}

const MAX_LEGACY_IMPORT_BYTES = 512 * 1024 * 1024

const sidecarOpenResultSchema = workbookFileSchema.omit({
  sha256: true,
  readOnly: true,
})

const sidecarRecalcResultSchema = z
  .object({
    cells: z.array(
      z
        .object({
          sheet: z.string(),
          row: z.number().int().nonnegative(),
          column: z.number().int().nonnegative(),
          formatted: z.string(),
          number: z.number().optional(),
          isError: z.boolean().optional(),
          isFormula: z.boolean(),
        })
        .strict(),
    ),
    cached: z.boolean().optional(),
  })
  .strict()

async function sha256Hex(bytes: Uint8Array): Promise<string> {
  const digest = await crypto.subtle.digest('SHA-256', bytes as unknown as ArrayBuffer)
  return [...new Uint8Array(digest)].map((b) => b.toString(16).padStart(2, '0')).join('')
}

function extOf(name: string): string {
  const dot = name.lastIndexOf('.')
  return dot < 0 ? '' : name.slice(dot + 1).toLowerCase()
}

function stemOf(name: string): string {
  return name.replace(/\.[^.]+$/, '')
}

/** an OLE compound file: an encrypted OOXML package (or a legacy binary) */
function isCfb(bytes: Uint8Array): boolean {
  return bytes[0] === 0xd0 && bytes[1] === 0xcf && bytes[2] === 0x11 && bytes[3] === 0xe0
}

export interface OpenRequest {
  name: string
  bytes: Uint8Array
}

export interface PreparedSave {
  /** the saved workbook (.xlsx / .xlsm) */
  bytes: Uint8Array
  touchedEntries: string[]
}

/**
 * The engine reads zip parts without size limits, so a workbook passes the
 * same part-count and inflated-size gate as the docx and pptx engines before
 * it gets there (the xlsx gateway's limits): a zip bomb is refused instead of
 * growing the engine's memory until it traps.
 */
const WORKBOOK_ZIP_LIMITS = {
  maxParts: 10_000,
  maxPartBytes: 256 * 1024 * 1024,
  maxTotalBytes: 256 * 1024 * 1024,
} as const

async function assertWorkbookZip(bytes: Uint8Array): Promise<void> {
  try {
    await assertZipInflatesWithinLimits(bytes, WORKBOOK_ZIP_LIMITS)
  } catch {
    throw new Error('This file is too large or damaged to open.')
  }
}

export class SheetsBackend {
  private readonly sessions = new Map<string, SessionInfo>()
  private readonly pending = new Map<string, { dir: string; path: string }>()

  constructor(private readonly client: XlsxSidecarClient) {}

  private session(sessionId: string): SessionInfo {
    const session = this.sessions.get(sessionId)
    if (!session) throw new Error('Unknown workbook session.')
    return session
  }

  /**
   * Opens a workbook from its bytes. CSV/TSV and the legacy formats the engine
   * reads (.xls, .ods, .ots) become an .xlsx first; `needsSaveAs` then routes
   * their first save to a new .xlsx.
   */
  async open(request: OpenRequest): Promise<WorkbookFile> {
    const ext = extOf(request.name)
    const dir = `/work/${crypto.randomUUID()}`
    mkdirSync(dir, { recursive: true })
    try {
      let bytes = request.bytes
      let needsSaveAs = false
      let csvPath: string | undefined
      let emptyCsv = false
      let openName = request.name
      if (ext === 'csv' || ext === 'tsv') {
        const converted = await csvToXlsxBufferForOpen(
          decodeCsvBuffer(Buffer.from(bytes)),
          'Sheet1',
          ext === 'tsv' ? '\t' : undefined,
        )
        bytes = new Uint8Array(converted.buffer)
        emptyCsv = converted.empty
        if (ext === 'csv') csvPath = request.name
        else needsSaveAs = true
        openName = `${stemOf(request.name)}.xlsx`
      } else if (ext === 'xls' || ext === 'ods' || ext === 'ots') {
        if (bytes.byteLength > MAX_LEGACY_IMPORT_BYTES)
          throw new Error('This file is too large to open.')
        if (ext !== 'xls') await assertWorkbookZip(bytes)
        const source = `${dir}/source.${ext}`
        const target = `${dir}/converted.xlsx`
        putFile(source, bytes)
        await this.client.convertWorkbook({ path: source, targetPath: target })
        bytes = takeFile(target)
        needsSaveAs = true
        openName = `${stemOf(request.name)}.xlsx`
      } else if (bytes.byteLength === 0) {
        bytes = new Uint8Array(await blankXlsxBuffer('Sheet1'))
      } else if (isCfb(bytes)) {
        throw new Error('Password-protected workbooks cannot be opened here.')
      }
      await assertWorkbookZip(bytes)
      const snapshotPath = `${dir}/${openName.replace(/[\\/]/g, '_')}`
      putFile(snapshotPath, bytes)
      const opened = sidecarOpenResultSchema.parse(await this.client.open(snapshotPath, 'en'))
      this.sessions.set(opened.sessionId, {
        snapshotPath,
        dir,
        sheetNames: new Map(opened.sheets.map((sheet) => [sheet.id, sheet.name])),
      })
      return workbookFileSchema.parse({
        ...opened,
        path: csvPath ?? (needsSaveAs ? openName : request.name),
        name: csvPath ?? (needsSaveAs ? openName : request.name),
        sha256: await sha256Hex(bytes),
        fileBytes: bytes.byteLength,
        readOnly: false,
        needsSaveAs,
        passwordProtected: false,
        ...(csvPath === undefined ? {} : { csvPath }),
        ...(emptyCsv ? { emptyCsv: true } : {}),
        restoredFromRecovery: false,
        automaticRecoveryDisabled: false,
      })
    } catch (error) {
      rmSync(dir, { recursive: true, force: true })
      throw error
    }
  }

  async close(sessionId: string): Promise<void> {
    const session = this.sessions.get(sessionId)
    this.sessions.delete(sessionId)
    await this.client.close(sessionId).catch(() => undefined)
    if (session) rmSync(session.dir, { recursive: true, force: true })
  }

  readRange(request: WorkbookRangeRequest): Promise<unknown> {
    this.session(request.sessionId)
    return this.client.readRange(request)
  }

  readFormulas(request: WorkbookFormulaCellsRequest): Promise<unknown> {
    this.session(request.sessionId)
    return this.client.readFormulaCells(request)
  }

  filterRows(request: WorkbookFilterRequest): Promise<unknown> {
    this.session(request.sessionId)
    return this.client.filterRows(request)
  }

  findCells(request: WorkbookFindCellsRequest): Promise<unknown> {
    this.session(request.sessionId)
    return this.client.findCells(request)
  }

  readRowOutline(request: WorkbookFormulaCellsRequest): Promise<unknown> {
    this.session(request.sessionId)
    return this.client.readRowOutline(request)
  }

  readMedia(request: WorkbookMediaRequest): Promise<unknown> {
    this.session(request.sessionId)
    return this.client.readMedia(request)
  }

  async recalc(request: WorkbookRecalcRequest): Promise<WorkbookRecalcResult> {
    const session = this.session(request.sessionId)
    const fileSheetName = (sheetId: string): string => {
      const name = session.sheetNames.get(sheetId)
      if (name === undefined) throw new Error(`Unknown sheet for recalculation: ${sheetId}`)
      return name
    }
    const result = sidecarRecalcResultSchema.parse(
      await this.client.recalcCells({
        path: session.snapshotPath,
        edits: request.edits.map((edit) => ({
          sheet: fileSheetName(edit.sheetId),
          row: edit.row,
          column: edit.column,
          input: edit.input,
        })),
        reads: request.reads.map((read) => ({
          sheet: fileSheetName(read.sheetId),
          range: read.range,
        })),
      }),
    )
    const idsByName = new Map([...session.sheetNames].map(([id, name]) => [name, id]))
    return {
      cells: result.cells.flatMap((cell) => {
        const sheetId = idsByName.get(cell.sheet)
        if (sheetId === undefined) return []
        return [
          {
            sheetId,
            row: cell.row,
            column: cell.column,
            formatted: cell.formatted,
            ...(cell.number === undefined ? {} : { number: cell.number }),
            ...(cell.isError ? { isError: true } : {}),
            isFormula: cell.isFormula,
          },
        ]
      }),
    }
  }

  async readPivotDefinition(request: {
    sessionId: string
    path: string
    cachePath: string
  }): Promise<WorkbookPivotDefinition> {
    const session = this.session(request.sessionId)
    const [pivotXml, cacheXml] = await Promise.all([
      readArchiveEntryText(this.client, session.snapshotPath, request.path),
      readArchiveEntryText(this.client, session.snapshotPath, request.cachePath),
    ])
    return workbookPivotDefinitionSchema.parse(parsePivotDefinition(pivotXml, cacheXml))
  }

  async readSlicerState(request: { sessionId: string }): Promise<WorkbookSlicerState> {
    const session = this.session(request.sessionId)
    const manifest = manifestNamesSchema.parse(
      await this.client.archiveManifest(session.snapshotPath),
    )
    const names = manifest.entries.map((entry) => entry.name)
    if (!names.some((name) => /^xl\/(?:slicers|timelines)\/[^/]+\.xml$/.test(name))) return []
    const wanted = names.filter(
      (name) =>
        name === 'xl/workbook.xml' ||
        name === 'xl/_rels/workbook.xml.rels' ||
        /^xl\/(?:slicers|timelines|slicerCaches|timelineCaches|pivotTables)\/[^/]+\.xml$/.test(
          name,
        ) ||
        /^xl\/pivotCache\/pivotCacheDefinition\d*\.xml$/.test(name) ||
        /^xl\/worksheets\/(?:_rels\/)?[^/]+\.xml(?:\.rels)?$/.test(name),
    )
    const texts = await readArchiveEntriesText(this.client, session.snapshotPath, wanted)
    return workbookSlicerStateResultSchema.parse(
      await parseSlicerState({
        paths: async () => names,
        readText: async (path) => {
          const text = texts.get(path)
          if (text === undefined) throw new Error(`Workbook is missing ${path}.`)
          return text
        },
      }),
    )
  }

  async listConnections(request: { sessionId: string }): Promise<WorkbookConnectionsResult> {
    const session = this.session(request.sessionId)
    const manifest = manifestNamesSchema.parse(
      await this.client.archiveManifest(session.snapshotPath),
    )
    const wanted = manifest.entries
      .map((entry) => entry.name)
      .filter(
        (name) =>
          name === 'xl/connections.xml' ||
          name === 'xl/workbook.xml' ||
          name === 'xl/_rels/workbook.xml.rels' ||
          name.startsWith('xl/tables/') ||
          name.startsWith('xl/queryTables/') ||
          /^xl\/worksheets\/_rels\/[^/]+\.rels$/.test(name),
      )
    const texts = await readArchiveEntriesText(this.client, session.snapshotPath, wanted)
    const read: PartReader = async (path) => texts.get(path)
    return workbookConnectionsResultSchema.parse({ connections: await refreshableQueriesOf(read) })
  }

  async readRedactions(request: { sessionId: string }): Promise<WorkbookRedactionsResult> {
    const session = this.session(request.sessionId)
    return workbookRedactionsResultSchema.parse(
      await readWorkbookRedactionPart(this.client, session.snapshotPath),
    )
  }

  async readQueries(request: { sessionId: string }): Promise<WorkbookQueriesResult> {
    const session = this.session(request.sessionId)
    const manifest = manifestNamesSchema.parse(
      await this.client.archiveManifest(session.snapshotPath),
    )
    const names = new Set(manifest.entries.map((entry) => entry.name))
    return workbookQueriesResultSchema.parse(
      await listWorkbookQueries((path) =>
        names.has(path)
          ? readArchiveEntryText(this.client, session.snapshotPath, path)
          : Promise.resolve(undefined),
      ),
    )
  }

  async listExternalLinks(request: { sessionId: string }): Promise<ExternalLinksResult> {
    const session = this.session(request.sessionId)
    return externalLinksResultSchema.parse(
      await this.client.listExternalLinks({ path: session.snapshotPath }),
    )
  }

  readExternalLinkUsage(request: { sessionId: string }): Promise<unknown> {
    const session = this.session(request.sessionId)
    return this.client.readExternalLinkUsage({ path: session.snapshotPath })
  }

  /**
   * Writes the session's pending edits into a new package and returns its
   * bytes. The session keeps streaming from its old bytes until the page
   * confirms the host stored the new ones (commitSave); a canceled Save As
   * leaves everything as it was.
   */
  async prepareSave(request: WorkbookSaveRequest, macroEnabled: boolean): Promise<PreparedSave> {
    const session = this.session(request.sessionId)
    const dir = `/work/${crypto.randomUUID()}`
    mkdirSync(dir, { recursive: true })
    const targetPath = `${dir}/saved.${macroEnabled ? 'xlsm' : 'xlsx'}`
    try {
      const mutation = await writeWorkbookTo(this.client, session, request, targetPath)
      const bytes = takeFile(targetPath)
      // the page gets its own copy: the returned buffer is transferred away
      putFile(targetPath, bytes.slice())
      this.pending.set(request.sessionId, { dir, path: targetPath })
      return { bytes, touchedEntries: [...mutation.touchedEntries] }
    } catch (error) {
      rmSync(dir, { recursive: true, force: true })
      throw error
    }
  }

  /** The host stored the prepared bytes: the session moves onto them. */
  async commitSave(sessionId: string, name: string): Promise<WorkbookFile> {
    const pending = this.pending.get(sessionId)
    if (!pending) throw new Error('No save is pending for this workbook.')
    this.pending.delete(sessionId)
    const bytes = takeFile(pending.path)
    rmSync(pending.dir, { recursive: true, force: true })
    await this.close(sessionId)
    return this.open({ name, bytes })
  }

  discardSave(sessionId: string): void {
    const pending = this.pending.get(sessionId)
    this.pending.delete(sessionId)
    if (pending) rmSync(pending.dir, { recursive: true, force: true })
  }

  /** A recovery copy: the save pipeline's bytes, with the session untouched. */
  async recoveryBytes(request: WorkbookSaveRequest): Promise<Uint8Array> {
    const { bytes } = await this.prepareSave(request, false)
    this.discardSave(request.sessionId)
    return bytes
  }
}

export async function writeWorkbookTo(
  client: XlsxSidecarClient,
  session: SessionInfo,
  request: WorkbookSaveRequest,
  targetPath: string,
): Promise<Awaited<ReturnType<typeof saveWorkbookViaSidecar>>> {
  // Sheet ops resolve first: added sheets have Univer ids the session map
  // doesn't know, so cell edits into them resolve through the op's name.
  const addedSheetNames = new Map<string, string>()
  // Added sheet id → file name of the sheet whose part seeds the new part.
  const duplicateSources = new Map<string, string>()
  const renames: { sheetName: string; newName: string }[] = []
  const removals: string[] = []
  const hiddenChanges: { sheetName: string; hidden: boolean }[] = []
  const tabColorStates: { sheetName: string; color: string | null }[] = []
  let orderChanged = false
  for (const op of request.sheetOps) {
    if (op.kind === 'add-sheet') {
      addedSheetNames.set(op.sheetId, op.name)
      continue
    }
    if (op.kind === 'duplicate-sheet') {
      // The renderer resolves duplicate chains to a sheet the file knows,
      // so the source must be in the session map.
      const sourceName = session.sheetNames.get(op.sourceSheetId)
      if (!sourceName) throw new Error(`Unknown duplicate source ${op.sourceSheetId}.`)
      addedSheetNames.set(op.sheetId, op.name)
      duplicateSources.set(op.sheetId, sourceName)
      continue
    }
    if (op.kind === 'reorder-sheets') {
      orderChanged = true
      continue
    }
    const sheetName = addedSheetNames.get(op.sheetId) ?? session.sheetNames.get(op.sheetId)
    if (!sheetName) throw new Error(`Unknown worksheet ${op.sheetId}.`)
    if (op.kind === 'rename-sheet') renames.push({ sheetName, newName: op.newName })
    else if (op.kind === 'set-sheet-hidden') {
      hiddenChanges.push({ sheetName, hidden: op.hidden })
    } else if (op.kind === 'set-sheet-tab-color') {
      tabColorStates.push({ sheetName, color: op.color })
    } else removals.push(sheetName)
  }
  const renameByOriginal = new Map(renames.map((rename) => [rename.sheetName, rename.newName]))
  const resolveSheetName = (sheetId: string): string => {
    const sheetName = addedSheetNames.get(sheetId) ?? session.sheetNames.get(sheetId)
    if (!sheetName) throw new Error(`Unknown worksheet ${sheetId}.`)
    return sheetName
  }
  let sheetPlan: SheetEditPlan | undefined
  if (request.sheetOps.some((op) => op.kind !== 'set-sheet-tab-color')) {
    sheetPlan = {
      renames,
      additions: [...addedSheetNames].map(([sheetId, name]) => ({
        name,
        sourceSheetName: duplicateSources.get(sheetId),
      })),
      removals,
      hiddenChanges,
      orderChanged,
      order: request.sheetOrder.map((sheetId) => {
        const original = resolveSheetName(sheetId)
        return addedSheetNames.has(sheetId)
          ? original
          : (renameByOriginal.get(original) ?? original)
      }),
    }
  }

  const edits: CellEdit[] = request.edits.map((edit) => ({
    sheetName: resolveSheetName(edit.sheetId),
    row: edit.row,
    column: edit.column,
    writeValue: edit.writeValue,
    cell: { value: edit.value, formula: edit.formula },
    style: edit.style,
    rich: edit.rich,
    styleReset: edit.styleReset,
  }))
  const bulkConstantFills = (request.bulkConstantFills ?? []).map(({ sheetId, ...fill }) => ({
    sheetName: resolveSheetName(sheetId),
    ...fill,
  }))
  const opsBySheet = new Map<string, SheetStructuralOps['ops'][number][]>()
  for (const op of request.structuralOps) {
    const sheetName = resolveSheetName(op.sheetId)
    const sheetOps = opsBySheet.get(sheetName) ?? []
    if ('range' in op) {
      sheetOps.push({ kind: op.kind, range: op.range })
    } else if ('size' in op) {
      sheetOps.push({ kind: op.kind, start: op.start, end: op.end, size: op.size })
    } else if ('level' in op) {
      sheetOps.push({
        kind: op.kind,
        start: op.start,
        end: op.end,
        level: op.level,
        ...(op.collapsed === undefined ? {} : { collapsed: op.collapsed }),
      })
    } else if ('summaryBelow' in op) {
      sheetOps.push({
        kind: op.kind,
        summaryBelow: op.summaryBelow,
        summaryRight: op.summaryRight,
      })
    } else if ('hidden' in op) {
      sheetOps.push({ kind: op.kind, start: op.start, end: op.end, hidden: op.hidden })
    } else if ('style' in op) {
      sheetOps.push({ kind: op.kind, start: op.start, end: op.end, style: op.style })
    } else if ('before' in op) {
      sheetOps.push({ kind: op.kind, index: op.index, count: op.count, before: op.before })
    } else {
      sheetOps.push({ kind: op.kind, index: op.index, count: op.count })
    }
    opsBySheet.set(sheetName, sheetOps)
  }
  const structuralOps: SheetStructuralOps[] = [...opsBySheet].map(([sheetName, ops]) => ({
    sheetName,
    ops,
  }))
  const filterStates = request.filterStates.map((state) => ({
    sheetName: resolveSheetName(state.sheetId),
    filter: state.filter,
    hiddenRows: state.hiddenRows,
    visibilityRange: state.visibilityRange,
  }))
  const linksBySheet = new Map<string, { row: number; column: number; target: string | null }[]>()
  for (const link of request.hyperlinkEdits) {
    const sheetName = resolveSheetName(link.sheetId)
    const sheetLinks = linksBySheet.get(sheetName) ?? []
    sheetLinks.push({ row: link.row, column: link.column, target: link.target })
    linksBySheet.set(sheetName, sheetLinks)
  }
  const hyperlinkEdits = [...linksBySheet].map(([sheetName, links]) => ({
    sheetName,
    edits: links,
  }))
  const cfStates = request.cfStates.map((state) => ({
    sheetName: resolveSheetName(state.sheetId),
    rules: state.rules,
  }))
  const dvStates = request.dvStates.map((state) => ({
    sheetName: resolveSheetName(state.sheetId),
    rules: state.rules,
  }))
  const sheetProtections = request.sheetProtections.map(({ sheetId, ...state }) => ({
    sheetName: resolveSheetName(sheetId),
    ...state,
  }))
  const protectedRangeStates = request.protectedRangeStates.map((state) => ({
    sheetName: resolveSheetName(state.sheetId),
    ranges: state.ranges,
  }))
  const pageSetupStates = request.pageSetupStates.map(({ sheetId, ...state }) => ({
    sheetName: resolveSheetName(sheetId),
    ...state,
  }))
  const noteStates = request.noteStates.map(({ sheetId, notes }) => ({
    sheetName: resolveSheetName(sheetId),
    notes,
  }))
  const visualAdditions = request.visualAdditions.map((addition) => ({
    sheetName: resolveSheetName(addition.sheetId),
    anchor: addition.anchor,
    chart: addition.chart,
    shape: addition.shape,
    image: addition.image,
  }))
  const cellImageAdditions = (request.cellImageAdditions ?? []).map(({ sheetId, ...addition }) => ({
    sheetName: resolveSheetName(sheetId),
    ...addition,
  }))
  const tableAdditions = request.tableAdditions.map((table) => ({
    sheetName: resolveSheetName(table.sheetId),
    area: table.area,
    name: table.name,
    columnNames: table.columnNames,
    style: table.style,
    bandedRows: table.bandedRows,
    options: {
      headerRow: table.headerRow,
      totalsRow: table.totalsRow,
      firstColumn: table.firstColumn,
      lastColumn: table.lastColumn,
      bandedColumns: table.bandedColumns,
      filterButton: table.filterButton,
    },
  }))
  const tableEdits = (request.tableEdits ?? []).map(({ sheetId, ...edit }) => ({
    ...edit,
    sheetName: resolveSheetName(sheetId),
  }))
  const pivotAdditions = request.pivotAdditions.map((pivot) => ({
    sheetName: resolveSheetName(pivot.sheetId),
    sourceSheetName: resolveSheetName(pivot.sourceSheetId),
    sourceArea: pivot.sourceArea,
    location: pivot.location,
    name: pivot.name,
    fieldNames: pivot.fieldNames,
    rowFieldIndices: pivot.rowFieldIndices,
    columnFieldIndex: pivot.columnFieldIndex,
    pageFieldIndices: pivot.pageFieldIndices,
    pageLevelItems: pivot.pageLevelItems,
    pageItems: pivot.pageItems,
    rowItems: pivot.rowItems,
    rowLevelItems: pivot.rowLevelItems,
    rowLines: pivot.rowLines,
    columnItems: pivot.columnItems,
    columnFieldIndices: pivot.columnFieldIndices,
    colLevelItems: pivot.colLevelItems,
    colLines: pivot.colLines,
    groupings: pivot.groupings,
    filters: pivot.filters,
    rowHiddenItems: pivot.rowHiddenItems,
    colHiddenItems: pivot.colHiddenItems,
    values: pivot.values,
  }))
  const sparklineAdditions = request.sparklineAdditions.map(({ sheetId, ...group }) => ({
    sheetName: resolveSheetName(sheetId),
    ...group,
  }))
  // Slicer panels: same sheetId → sheet name mapping as the other
  // additions; part paths stay package-absolute.
  const slicerState =
    request.slicerState === null
      ? null
      : {
          slicers: request.slicerState.slicers.map(({ sheetId, ...control }) => ({
            ...control,
            sheetName: resolveSheetName(sheetId),
          })),
          removals: [...request.slicerState.removals],
        }
  // Recalculated formula values: sheetId → file sheet name, the same
  // resolution the cell edits use.
  const formulaValuesBySheet = new Map<
    string,
    { row: number; column: number; value: string | number | boolean | null | { error: string } }[]
  >()
  for (const cell of request.formulaValues) {
    const sheetName = resolveSheetName(cell.sheetId)
    const list = formulaValuesBySheet.get(sheetName) ?? []
    list.push({ row: cell.row, column: cell.column, value: cell.value })
    formulaValuesBySheet.set(sheetName, list)
  }
  const formulaValues = [...formulaValuesBySheet].map(([sheetName, cells]) => ({
    sheetName,
    cells,
  }))
  // The redaction part is keyed by sheet NAME, so there is nothing to resolve
  // here: the marks arrive under the names the session loaded, which is what
  // the gateway's re-keying against this save's renames and removals expects.
  const redactionStates =
    (request.redactionStates ?? null)?.map((state) => ({
      sheetName: state.sheetName,
      marks: state.marks.map((mark) => ({
        startRow: mark.startRow,
        endRow: mark.endRow,
        startColumn: mark.startColumn,
        endColumn: mark.endColumn,
        label: mark.label,
        // Carried through, not rebuilt from the known fields: this mapping is
        // the third place a mark passes through (the zod schema, the preload's
        // hand-rolled check, and here), and only the zod one refuses an unknown
        // key. The other two drop it silently, which is how a field added to the
        // mark can vanish between the renderer and the file with nothing failing.
        // Omitted when absent so an older part's bytes stay identical.
        ...('previousFill' in mark ? { previousFill: mark.previousFill ?? null } : {}),
      })),
    })) ?? null
  let mutation: Awaited<ReturnType<typeof saveWorkbookViaSidecar>>
  {
    mutation = await saveWorkbookViaSidecar({
      client,
      // The snapshot, not the live path: the save base must be the bytes this
      // session's pending edits were made against, regardless of what other
      // programs did to the file since.
      sourcePath: session.snapshotPath,
      targetPath,
      edits,
      bulkConstantFills,
      structuralOps,
      chartEdits: request.chartEdits,
      // Located by package-absolute drawingPath, so no sheet-name mapping.
      visualEdits: request.visualEdits,
      sheetPlan,
      filterStates,
      hyperlinkEdits,
      cfStates,
      dvStates,
      sheetProtections,
      tabColorStates,
      definedNamesState: request.definedNamesState,
      themeState: request.themeState,
      workbookProtectionState: request.workbookProtectionState,
      protectedRangeStates,
      visualAdditions,
      cellImageAdditions,
      pageSetupStates,
      noteStates,
      tableAdditions,
      tableEdits,
      pivotAdditions,
      sparklineAdditions,
      slicerState,
      formulaValues,
      formulaCachesFresh: request.formulaCachesFresh === true,
      pivotCacheRefreshPaths: request.pivotCacheRefreshPaths,
      // Output-area expansion from layout growth: sheetId → sheet name; the part
      // path is resolved by the gateway.
      pivotRefreshUpdates: request.pivotRefreshUpdates.map((update) => ({
        cachePath: update.cachePath,
        sheetName: resolveSheetName(update.sheetId),
        newOutputRef: update.newOutputRef,
        ...(update.relayout === undefined
          ? {}
          : {
              relayout: (({ sheetId: _sheetId, sourceSheetId, ...rest }) => ({
                ...rest,
                sourceSheetName: resolveSheetName(sourceSheetId),
              }))(update.relayout),
            }),
      })),
      redactionStates,
      externalLinkOps: request.externalLinkOps,
    })
  }
  return mutation
}
