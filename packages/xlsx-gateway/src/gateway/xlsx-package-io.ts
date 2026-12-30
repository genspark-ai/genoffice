import { randomUUID } from 'node:crypto'
import { closeSync, constants, openSync, readFileSync, writeFileSync, writeSync } from 'node:fs'
import { access, copyFile, mkdir, mkdtemp, open, rename, rm, stat, unlink } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { basename, dirname, extname, join } from 'node:path'

import { z } from 'zod'

import { MAX_PATCH_ENTRY_BYTES } from '../shared/edit-schemas'
import type { WorkbookChartEdit, WorkbookVisualEdit } from '../shared/edit-schemas'
import type { SheetFilterState } from './xlsx-filter'
import type { DefinedNamesState } from './xlsx-defined-names'
import type { SheetPageSetupState } from './xlsx-page-setup'
import type { SheetRedactionState } from './xlsx-redaction'
import type {
  CellEdit,
  BulkConstantFill,
  EntrySource,
  MutationPlan,
  PivotRefreshUpdate,
  SheetCfState,
  SheetDvState,
  SheetHyperlinkEdits,
  SheetNoteState,
  SheetProtectedRangesState,
  SheetProtectionState,
  SheetTabColorState,
  SheetPivotAddition,
  SheetSlicerState,
  SheetSparklineAddition,
  SheetStructuralOps,
  SheetTableAddition,
  SheetTableEdit,
  SheetVisualAddition,
  SheetFormulaValues,
  SheetCellImageAddition,
  SheetCellImageRemoval,
  ExternalLinkOps,
} from './xlsx-gateway'
import { planCellEditsToXlsx, syncFileBestEffort } from './xlsx-gateway'
import { normalizeOoxmlPartPrefix } from './xlsx-namespace'
import type { WorkbookThemeState } from './xlsx-theme'
import type { SheetEditPlan } from './xlsx-sheets'

const archiveEntrySchema = z.object({
  name: z.string(),
  crc32: z.number(),
  compressedSize: z.number(),
  uncompressedSize: z.number(),
})

export type ArchiveEntry = z.infer<typeof archiveEntrySchema>

const manifestResultSchema = z.object({ entries: z.array(archiveEntrySchema) })
const readEntriesResultSchema = z.object({
  entries: z.array(z.object({ name: z.string(), path: z.string() })),
})
const scanEntriesResultSchema = z.object({ matches: z.array(z.string()) })
const saveArchiveResultSchema = z.object({
  beforeEntries: z.array(archiveEntrySchema),
  afterEntries: z.array(archiveEntrySchema),
})

/// The subset of XlsxSidecarClient the streaming save path needs; tests can
/// substitute a stub.
export interface ArchiveClient {
  archiveManifest(path: string): Promise<unknown>
  readEntries(input: {
    readonly path: string
    readonly entries: readonly string[]
    readonly outputDir: string
  }): Promise<unknown>
  scanEntries(input: {
    readonly path: string
    readonly entries: readonly string[]
    readonly needle: string
  }): Promise<unknown>
  saveArchive(input: {
    readonly sourcePath: string
    readonly targetPath: string
    readonly replacements: readonly { name: string; contentPath: string }[]
    readonly removals: readonly string[]
    readonly additions: readonly { name: string; contentPath: string }[]
  }): Promise<unknown>
}

export interface StreamingSaveRequest {
  readonly client: ArchiveClient
  readonly sourcePath: string
  readonly targetPath: string
  readonly edits: readonly CellEdit[]
  readonly bulkConstantFills?: readonly BulkConstantFill[] | undefined
  readonly structuralOps?: readonly SheetStructuralOps[] | undefined
  readonly chartEdits?: readonly WorkbookChartEdit[] | undefined
  readonly sheetPlan?: SheetEditPlan | undefined
  readonly filterStates?: readonly SheetFilterState[] | undefined
  readonly hyperlinkEdits?: readonly SheetHyperlinkEdits[] | undefined
  readonly cfStates?: readonly SheetCfState[] | undefined
  readonly dvStates?: readonly SheetDvState[] | undefined
  readonly sheetProtections?: readonly SheetProtectionState[] | undefined
  readonly definedNamesState?: DefinedNamesState | null | undefined
  readonly visualAdditions?: readonly SheetVisualAddition[] | undefined
  readonly pageSetupStates?: readonly SheetPageSetupState[] | undefined
  readonly noteStates?: readonly SheetNoteState[] | undefined
  readonly tableAdditions?: readonly SheetTableAddition[] | undefined
  readonly tableEdits?: readonly SheetTableEdit[] | undefined
  /// Session-created pictures in cells ("Place in Cell").
  readonly cellImageAdditions?: readonly SheetCellImageAddition[] | undefined
  readonly cellImageRemovals?: readonly SheetCellImageRemoval[] | undefined
  readonly pivotAdditions?: readonly SheetPivotAddition[] | undefined
  readonly pivotCacheRefreshPaths?: readonly string[] | undefined
  readonly pivotRefreshUpdates?: readonly PivotRefreshUpdate[] | undefined
  readonly visualEdits?: readonly WorkbookVisualEdit[] | undefined
  readonly sparklineAdditions?: readonly SheetSparklineAddition[] | undefined
  /// Session slicer/timeline panels written as x14/x15 slicer parts; null =
  /// no slicer changes ride this save.
  readonly slicerState?: SheetSlicerState | null | undefined
  /// Recalculated formula-cell values written into <v>
  readonly formulaValues?: readonly SheetFormulaValues[] | undefined
  /// External-link breaks and source retargets, resolved on the final contents
  readonly externalLinkOps?: ExternalLinkOps | null | undefined
  readonly themeState?: WorkbookThemeState | null | undefined
  readonly workbookProtectionState?: { readonly lockStructure: boolean } | null | undefined
  readonly protectedRangeStates?: readonly SheetProtectedRangesState[] | undefined
  readonly tabColorStates?: readonly SheetTabColorState[] | undefined
  /** null/undefined = the caller does not know the marks; the part is left as it is */
  readonly redactionStates?: readonly SheetRedactionState[] | null | undefined
}

export interface StreamingSaveResult {
  readonly touchedEntries: readonly string[]
  readonly removedEntries: readonly string[]
  readonly addedEntries: readonly string[]
}

/// One-shot text read of an archive entry via the sidecar (extract to a
/// temp dir, read, clean up).
export async function readArchiveEntryText(
  client: ArchiveClient,
  sourcePath: string,
  entryName: string,
): Promise<string> {
  const workDir = await mkdtemp(join(tmpdir(), 'ai-excel-read-'))
  try {
    const extracted = readEntriesResultSchema.parse(
      await client.readEntries({ path: sourcePath, entries: [entryName], outputDir: workDir }),
    )
    const filePath = extracted.entries[0]?.path
    if (!filePath) throw new Error(`Workbook is missing ${entryName}.`)
    return normalizeOoxmlPartPrefix(readFileSync(filePath, 'utf8'))
  } finally {
    await rm(workDir, { recursive: true, force: true })
  }
}

/// One-shot text read of several archive entries via the sidecar (extract to a
/// temp dir, read, clean up). The sidecar fails the whole request when one of
/// the names is missing, so the caller must ask for names it knows exist.
export async function readArchiveEntriesText(
  client: ArchiveClient,
  sourcePath: string,
  entryNames: readonly string[],
): Promise<Map<string, string>> {
  const out = new Map<string, string>()
  if (entryNames.length === 0) return out
  const workDir = await mkdtemp(join(tmpdir(), 'ai-excel-read-'))
  try {
    const extracted = readEntriesResultSchema.parse(
      await client.readEntries({ path: sourcePath, entries: [...entryNames], outputDir: workDir }),
    )
    for (const [index, entry] of extracted.entries.entries()) {
      const name = entryNames[index]
      if (name === undefined || !entry.path) continue
      out.set(name, normalizeOoxmlPartPrefix(readFileSync(entry.path, 'utf8')))
    }
    return out
  } finally {
    await rm(workDir, { recursive: true, force: true })
  }
}

/// Streaming save channel: the gateway plans patched entry contents in
/// memory, the sidecar reassembles the archive on disk — untouched entries
/// are raw-copied compressed bytes, verified afterwards via CRC manifests.
export async function saveWorkbookViaSidecar(
  request: StreamingSaveRequest,
): Promise<StreamingSaveResult> {
  const workDir = await mkdtemp(join(tmpdir(), 'ai-excel-save-'))
  const stagedAway = await onlyTheFileTakesWrites(request.targetPath)
  const temporaryTarget = stagedAway
    ? join(workDir, `staged-${randomUUID()}.tmp`)
    : join(dirname(request.targetPath), `${basename(request.targetPath)}.${randomUUID()}.tmp`)
  try {
    const manifest = manifestResultSchema.parse(
      await request.client.archiveManifest(request.sourcePath),
    ).entries
    const source = createSidecarEntrySource(request.client, request.sourcePath, manifest, workDir)
    const plan = await planCellEditsToXlsx(
      source,
      request.edits,
      request.structuralOps ?? [],
      request.chartEdits ?? [],
      request.sheetPlan,
      request.filterStates ?? [],
      request.hyperlinkEdits ?? [],
      request.cfStates ?? [],
      request.dvStates ?? [],
      request.sheetProtections ?? [],
      request.definedNamesState ?? null,
      request.visualAdditions ?? [],
      request.pageSetupStates ?? [],
      request.noteStates ?? [],
      request.tableAdditions ?? [],
      request.pivotAdditions ?? [],
      request.pivotCacheRefreshPaths ?? [],
      request.pivotRefreshUpdates ?? [],
      request.visualEdits ?? [],
      request.sparklineAdditions ?? [],
      request.formulaValues ?? [],
      request.themeState ?? null,
      request.workbookProtectionState ?? null,
      request.protectedRangeStates ?? [],
      request.bulkConstantFills ?? [],
      request.tabColorStates ?? [],
      request.tableEdits ?? [],
      request.cellImageAdditions ?? [],
      request.externalLinkOps ?? null,
      request.redactionStates ?? null,
      request.slicerState ?? null,
      request.cellImageRemovals ?? [],
    )

    const replacements = await writePlanContents(workDir, 'replace', plan.replaced)
    const additions = [
      ...(await writePlanContents(workDir, 'add', plan.added)),
      ...(await writePlanContents(workDir, 'add-bin', plan.addedBinary)),
    ]
    const result = saveArchiveResultSchema.parse(
      await request.client.saveArchive({
        sourcePath: request.sourcePath,
        targetPath: temporaryTarget,
        replacements,
        removals: plan.removedEntries,
        additions,
      }),
    )

    // The source manifest was read before planning; if the file changed on
    // disk in between, the save's own before-manifest exposes the drift.
    if (!manifestsEqual(manifest, result.beforeEntries)) {
      throw new Error('The workbook changed on disk while saving — aborted.')
    }
    assertManifestPreserved(plan, result.beforeEntries, result.afterEntries)

    if (stagedAway) await copyStagedIntoTarget(temporaryTarget, request.targetPath)
    else await promoteFileAtomically(temporaryTarget, request.targetPath)
    return {
      touchedEntries: plan.touchedEntries,
      removedEntries: plan.removedEntries,
      addedEntries: plan.addedEntries,
    }
  } catch (error: unknown) {
    await rm(temporaryTarget, { force: true })
    throw error
  } finally {
    await rm(workDir, { recursive: true, force: true })
  }
}

function createSidecarEntrySource(
  client: ArchiveClient,
  sourcePath: string,
  manifest: readonly ArchiveEntry[],
  workDir: string,
): EntrySource {
  const entryByName = new Map(manifest.map((entry) => [entry.name, entry]))
  const cache = new Map<string, string>()
  let extractionCount = 0
  return {
    paths: async () => manifest.map((entry) => entry.name),
    has: async (path) => entryByName.has(path),
    canPatch: async (path) =>
      (entryByName.get(path)?.uncompressedSize ?? 0) <= MAX_PATCH_ENTRY_BYTES,
    containsText: async (path, needle) => {
      const scanned = scanEntriesResultSchema.parse(
        await client.scanEntries({ path: sourcePath, entries: [path], needle }),
      )
      return scanned.matches.includes(path)
    },
    releaseText: (path) => {
      cache.delete(path)
    },
    readText: async (path) => {
      const cached = cache.get(path)
      if (cached !== undefined) return cached
      const entry = entryByName.get(path)
      if (!entry) throw new Error(`Workbook is missing ${path}.`)
      if (entry.uncompressedSize > MAX_PATCH_ENTRY_BYTES) {
        throw new Error(
          `${path} is ${entry.uncompressedSize} bytes uncompressed — too large to edit. ` +
            'Entries above 500MB can be preserved but not patched.',
        )
      }
      const extractDir = join(workDir, `extract-${extractionCount}`)
      extractionCount += 1
      await mkdir(extractDir, { recursive: true })
      const extracted = readEntriesResultSchema.parse(
        await client.readEntries({ path: sourcePath, entries: [path], outputDir: extractDir }),
      )
      const filePath = extracted.entries[0]?.path
      if (!filePath) throw new Error(`Sidecar did not extract ${path}.`)
      const content = normalizeOoxmlPartPrefix(readFileSync(filePath, 'utf8'))
      cache.set(path, content)
      return content
    },
  }
}

async function writePlanContents(
  workDir: string,
  prefix: string,
  contents: ReadonlyMap<string, string | Uint8Array>,
): Promise<{ name: string; contentPath: string }[]> {
  const written: { name: string; contentPath: string }[] = []
  let index = 0
  for (const [name, content] of contents) {
    const contentPath = join(workDir, `${prefix}-${index}.bin`)
    index += 1
    if (typeof content === 'string') writeUtf8StringChunked(contentPath, content)
    else writeFileSync(contentPath, content)
    written.push({ name, contentPath })
  }
  return written
}

function writeUtf8StringChunked(path: string, content: string): void {
  const descriptor = openSync(path, 'wx')
  try {
    const chunkCharacters = 1024 * 1024
    // One reusable buffer (4 bytes/char upper bound) instead of a fresh
    // Buffer per chunk — a 300MB entry otherwise churns hundreds of MB of
    // external allocations while the GC is already under string pressure.
    const buffer = Buffer.allocUnsafe(4 * chunkCharacters)
    for (let start = 0; start < content.length;) {
      let end = Math.min(content.length, start + chunkCharacters)
      // Do not split a Unicode surrogate pair between independently encoded
      // chunks, or a non-BMP character would be replaced on disk.
      if (end < content.length) {
        const last = content.charCodeAt(end - 1)
        if (last >= 0xd800 && last <= 0xdbff) end -= 1
      }
      const bytes = buffer.write(content.slice(start, end), 0, 'utf8')
      for (let offset = 0; offset < bytes;) {
        const written = writeSync(descriptor, buffer, offset, bytes - offset)
        if (written === 0) throw new Error(`Could not finish writing ${path}.`)
        offset += written
      }
      start = end
    }
  } finally {
    closeSync(descriptor)
  }
}

function manifestsEqual(left: readonly ArchiveEntry[], right: readonly ArchiveEntry[]): boolean {
  if (left.length !== right.length) return false
  const key = (entry: ArchiveEntry): string =>
    `${entry.name}\u0000${entry.crc32}\u0000${entry.compressedSize}\u0000${entry.uncompressedSize}`
  const leftKeys = new Set(left.map(key))
  return right.every((entry) => leftKeys.has(key(entry)))
}

/// Fails closed when the saved archive differs from the source anywhere the
/// plan did not declare: untouched entries must survive byte-preserving raw
/// copy (identical CRC and sizes), removals must vanish, additions must
/// appear, and nothing else may exist.
export function assertManifestPreserved(
  plan: Pick<MutationPlan, 'replaced' | 'added' | 'removedEntries'> &
    Partial<Pick<MutationPlan, 'addedBinary'>>,
  before: readonly ArchiveEntry[],
  after: readonly ArchiveEntry[],
): void {
  const removed = new Set(plan.removedEntries)
  const replaced = new Set(plan.replaced.keys())
  const added = new Set([...plan.added.keys(), ...(plan.addedBinary?.keys() ?? [])])
  const beforeByName = new Map(before.map((entry) => [entry.name, entry]))
  const afterByName = new Map(after.map((entry) => [entry.name, entry]))

  for (const entry of before) {
    const saved = afterByName.get(entry.name)
    if (removed.has(entry.name)) {
      if (saved) throw new Error(`Saving should have removed ${entry.name} but did not — aborted.`)
      continue
    }
    if (!saved) throw new Error(`Saving would drop ${entry.name} — aborted.`)
    if (replaced.has(entry.name)) continue
    if (
      saved.crc32 !== entry.crc32 ||
      saved.compressedSize !== entry.compressedSize ||
      saved.uncompressedSize !== entry.uncompressedSize
    ) {
      throw new Error(`Saving would unexpectedly modify ${entry.name} — aborted.`)
    }
  }
  for (const name of added) {
    if (beforeByName.has(name)) {
      throw new Error(`Saving should have created ${name} but it already existed — aborted.`)
    }
    if (!afterByName.has(name)) {
      throw new Error(`Saving should have created ${name} but did not — aborted.`)
    }
  }
  for (const entry of after) {
    if (!beforeByName.has(entry.name) && !added.has(entry.name)) {
      throw new Error(`Saving would unexpectedly create ${entry.name} — aborted.`)
    }
  }
}

/** Transient Windows codes: antivirus/indexer/cloud sync briefly locks a path. */
const RETRYABLE_RENAME_CODES = new Set(['EPERM', 'EACCES', 'EBUSY'])
const RENAME_RETRIES = 4

const sleep = (ms: number) => new Promise((resolve) => setTimeout(resolve, ms))

/**
 * Same-directory temp + rename keeps the save atomic. Windows refuses the
 * rename with EPERM/EACCES/EBUSY while antivirus, search indexing, or cloud
 * sync briefly holds either path (user report: "EPERM: operation not permitted,
 * rename .tmp.xlsx → …") — retry with backoff, then fall back to copying the
 * finished bytes over the target in place; the temp file survives until the
 * copy lands. The in-place copy truncates the target before writing, so the
 * target is backed up first and restored if the copy dies halfway (the caller
 * deletes the temp on failure). A persistent lock (the workbook is open in
 * Excel) still fails: surface an actionable message instead of the raw errno,
 * keyed by a stable substring for the renderer's save-error localization table.
 */
export async function promoteFileAtomically(temporaryPath: string, path: string): Promise<void> {
  await syncFileBestEffort(temporaryPath)
  for (let attempt = 0; ; attempt += 1) {
    try {
      await rename(temporaryPath, path)
      return
    } catch (error) {
      const code = (error as NodeJS.ErrnoException).code ?? ''
      if (!RETRYABLE_RENAME_CODES.has(code)) throw error
      if (attempt >= RENAME_RETRIES) break
      await sleep(50 * 2 ** attempt)
    }
  }
  await copyOverLockedTarget(temporaryPath, path)
  await unlink(temporaryPath).catch(() => {})
}

/**
 * A folder that takes no new file around a workbook that still takes a write
 * (a shared folder where files may be changed but not added): no temp can be
 * created beside the workbook, yet the save can go into it. Windows reports
 * every folder as writable here, so nothing changes there.
 */
async function onlyTheFileTakesWrites(path: string): Promise<boolean> {
  if (process.platform === 'win32') return false
  try {
    await access(dirname(path), constants.W_OK)
    return false
  } catch {
    // the folder refuses; the workbook decides
  }
  return access(path, constants.W_OK).then(
    () => true,
    () => false,
  )
}

/** The save for such a folder: the finished package, staged elsewhere, is copied into the workbook. */
async function copyStagedIntoTarget(stagedPath: string, path: string): Promise<void> {
  await syncFileBestEffort(stagedPath)
  await copyOverLockedTarget(stagedPath, path)
}

const lockedTargetError = (path: string, cause: unknown) =>
  new Error(`The save target is locked by another program: ${path}`, { cause })

/**
 * Windows reports a file another program holds as EPERM or EACCES. Elsewhere
 * those two mean the file or its folder refuses the write, and closing another
 * program does not help: they reach the user as what they are.
 */
const heldByAnotherProgram = (code: string) =>
  code === 'EBUSY' || (process.platform === 'win32' && RETRYABLE_RENAME_CODES.has(code))

async function copyOverLockedTarget(temporaryPath: string, path: string): Promise<void> {
  const before = await stat(path).catch((error: NodeJS.ErrnoException) => {
    if (error.code === 'ENOENT') return null
    throw error
  })
  const backup = before ? join(tmpdir(), recoveredName(path, randomUUID())) : null
  if (backup) {
    try {
      await copyFile(path, backup)
    } catch (error) {
      const code = (error as NodeJS.ErrnoException).code ?? ''
      throw heldByAnotherProgram(code) ? lockedTargetError(path, error) : error
    }
  }
  try {
    await copyInPlace(temporaryPath, path)
  } catch (error) {
    if (backup && before) {
      const after = await stat(path).catch(() => null)
      const untouched = after?.size === before.size && after?.mtimeMs === before.mtimeMs
      // Once the read-and-write copy has opened the workbook it has truncated
      // it, whatever a cached stat on a FUSE mount still reports.
      const opened = process.platform !== 'win32' && targetWasOpened(error)
      const restored =
        (untouched && !opened) ||
        (await copyInPlace(backup, path).then(
          () => true,
          () => false,
        ))
      if (!restored) {
        // deliberately not matched by the renderer's localization table so
        // the surviving path reaches the user verbatim
        const survivor = await preserveBackup(backup, path)
        throw new Error(
          `The save target ${path} could not be restored after a failed save; the previous workbook contents were preserved at: ${survivor}`,
          { cause: error },
        )
      }
      await unlink(backup).catch(() => {})
    }
    const code = (error as NodeJS.ErrnoException).code ?? ''
    throw heldByAnotherProgram(code) ? lockedTargetError(path, error) : error
  }
  if (backup) await unlink(backup).catch(() => {})
}

/** One buffer of this size carries a whole copy, so a large workbook is never read into RAM. */
const COPY_CHUNK_BYTES = 1024 * 1024

/**
 * Overwrite `target` with `source` in place, never unlinking it. Outside
 * Windows plain reads and writes do it. No same-file check: the source is
 * always the save's fresh temp or the tmpdir backup, never the workbook.
 *
 * Outside Windows, the platform copy (libuv) sets the destination's mode before
 * it copies. A mount without permission support (GNOME gvfs SMB, WebDAV)
 * refuses that, and libuv then unlinks the destination it had opened: copied
 * over the workbook, that deletes it. Windows copies through CopyFileW, which
 * does neither, so the platform copy stays the only step there.
 */
async function copyInPlace(source: string, target: string): Promise<void> {
  if (process.platform === 'win32') {
    await copyFile(source, target)
    return
  }
  await writeCopy(source, target, 'w')
}

/**
 * Copy to a new name, leaving any file already there untouched (EEXIST). When
 * the platform copy fails otherwise, outside Windows the bytes go through plain
 * reads and writes. If only that second attempt finds the name taken, the first
 * error is reported, so EEXIST always means the file was there before.
 */
async function copyExclusive(source: string, target: string): Promise<void> {
  let platformError: unknown
  try {
    await copyFile(source, target, constants.COPYFILE_EXCL)
    return
  } catch (error) {
    if (process.platform === 'win32' || errorCode(error) === 'EEXIST') throw error
    platformError = error
  }
  try {
    await writeCopy(source, target, 'wx')
  } catch (error) {
    throw errorCode(error) === 'EEXIST' ? platformError : error
  }
}

const errorCode = (error: unknown) => (error as NodeJS.ErrnoException).code ?? ''

/** Set by writeCopy on a failure after it opened the target, which it truncates. */
const targetWasOpened = (error: unknown) =>
  (error as { targetOpened?: boolean } | null)?.targetOpened === true

/** Front-to-back copy through one buffer; the mode goes in at creation, as a separate chmod is what these mounts refuse. */
async function writeCopy(source: string, target: string, flags: 'w' | 'wx'): Promise<void> {
  const input = await open(source, 'r')
  try {
    const stats = await input.stat()
    if (!stats.isFile()) {
      throw Object.assign(new Error(`EINVAL: not a regular file, copy '${source}'`), {
        code: 'EINVAL',
      })
    }
    const output = await open(target, flags, stats.mode & 0o777)
    let closed = false
    try {
      const buffer = Buffer.allocUnsafe(COPY_CHUNK_BYTES)
      for (;;) {
        const { bytesRead } = await input.read(buffer, 0, buffer.length, null)
        if (bytesRead === 0) break
        let written = 0
        while (written < bytesRead) {
          const { bytesWritten } = await output.write(buffer, written, bytesRead - written, null)
          if (bytesWritten === 0) {
            throw Object.assign(new Error('EIO: the copy stopped making progress'), { code: 'EIO' })
          }
          written += bytesWritten
        }
      }
      closed = true
      // gvfs hands the bytes to the server on close, so a failed close is a failed copy.
      await output.close()
    } catch (error) {
      if (!closed) await output.close().catch(() => {})
      // Only a file this call created is removed; 'w' holds the user's workbook.
      if (flags === 'wx') await unlink(target).catch(() => {})
      throw error instanceof Error ? Object.assign(error, { targetOpened: true }) : error
    }
  } finally {
    await input.close().catch(() => {})
  }
}

/** Openable as a workbook wherever it ends up: keeps the name and extension. */
const recoveredName = (path: string, tag: string) => {
  const ext = extname(path)
  return `${basename(path, ext)}.recovered-${tag}${ext}`
}

/** Move the backup next to the workbook (temp dirs get swept); keep it where it is if that fails too. */
async function preserveBackup(backup: string, path: string): Promise<string> {
  const recovered = join(dirname(path), recoveredName(path, String(Date.now())))
  try {
    await copyExclusive(backup, recovered)
  } catch {
    return backup
  }
  await unlink(backup).catch(() => {})
  return recovered
}
