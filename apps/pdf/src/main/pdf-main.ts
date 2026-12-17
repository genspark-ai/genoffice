import { randomUUID } from 'node:crypto'
import { open, readFile, stat, writeFile } from 'node:fs/promises'
import { basename, dirname, join, resolve } from 'node:path'
import { BrowserWindow, dialog, ipcMain, shell } from '../browser/electron'
import type { WebContents } from '../browser/electron'
import {
  configuredAuthorName,
  readPdfDefaultZoom,
  safeExternalUrl,
  showOpenDialogWithMemory,
} from '../browser/desktop-utils'
import { USER_DATA_DIR, newDocumentPath, settleHostSave } from '../browser/files'
import { createI18n, getUiLang } from '@genoffice/i18n'
import { PDF_CHANNELS, PDF_READ_CHUNK_BYTES } from '../shared/ipc'

import { CertificateEncryptionError, WrongPasswordError, decryptDocument } from './pdf-crypt'
import { buildExportImagePaths, hasValidExportPageNumbers } from './export-images'
import type {
  ExportImagesRequest,
  ExportImagesResult,
  PdfAutoRenameResult,
  ExtractPagesRequest,
  ExtractPagesResult,
  InsertBlankPageRequest,
  InsertBlankPageResult,
  InsertPdfRequest,
  InsertPdfResult,
  MergePagesRequest,
  MergePagesResult,
  MergePdfRequest,
  MergePdfResult,
  PagePreviewRequest,
  ReplacePagesRequest,
  ReplacePagesResult,
  RestoreFileRequest,
  RestoreFileResult,
  SetPageSizeRequest,
  SetPageSizeResult,
  SplitPagesRequest,
  SplitPagesResult,
  SplitPdfRequest,
  SplitPdfResult,
  SavePdfRequest,
  SavePdfResult,
  CropPagesRequest,
  CropPagesResult,
  TextEditValidation,
  ValidateTextEditsRequest,
} from '../shared/ipc'
import type {
  CertificateErrorCode,
  CertificateInfo,
  InspectCertificateResult,
  ListSystemCertificatesResult,
  PdfSignatureInfo,
  SavedSignature,
  SignWithCertificateRequest,
  SignWithCertificateResult,
  SignaturePosition,
} from '../shared/ipc'
import { writePdfAtomically } from './atomic-write'
import {
  cropPagesBytes,
  extractPagesBytes,
  insertBlankPageBytes,
  insertPdfBytes,
  mergePagesBytes,
  mergePdfBytes,
  readStaticFormFills,
  replacePagesBytes,
  savePdfToPath,
  setPageSizeBytes,
  splitPagesBytes,
  splitPdfBytes,
} from './save-pdf'
import { readPdfText } from './read-text'
import { shrinkDocument } from './pdf-shrink'
import { PDFDocument } from 'pdf-lib'
import {
  addSignature,
  isSignatureData,
  loadSignatures,
  removeSignature,
  saveSignatures,
} from './signature-store'
import { generatedPdfName } from './generated-output'
import { validateRedactionRegions } from './redaction'
import { SignError, openCertificate, openExternalCertificate, signPdf } from './pdf-sign'
import type { ExternalSigner, SignPdfOptions } from './pdf-sign'
import { readPdfSignatures } from './pdf-signatures'
import { SystemStoreError, openSystemSigner, listSystemCertificates } from './system-certificates'
import type { SystemCertificateRef, SystemIdentity } from './system-certificates'

const tDlg = createI18n({
  en: {
    dlgExportImages: 'Export Images to Folder',
    dlgExtract: 'Extract Pages as PDF',
    dlgInsert: 'Choose a PDF to Import',
    dlgSplit: 'Split PDF into Folder',
    dlgMerge: 'Choose PDFs to Merge',
    dlgMergeSave: 'Save Merged PDF As',
    dlgMergePages: 'Save Merged Pages As',
    dlgReplace: 'Choose a Replacement PDF',
    dlgSplitPages: 'Save Split Pages As',
    dlgRedactCopy: 'Save Redacted Copy As',
    dlgPickCertificate: 'Choose a Certificate File',
    dlgSignedCopy: 'Save Signed Copy As',
    filterCertificate: 'Certificate Files (.p12, .pfx)',
    filterPdf: 'PDF Documents',
    closeUnsavedMsg: 'This PDF has unsaved changes.',
    closeUnsavedDetail: 'Do you want to save them before closing?',
    btnSave: 'Save',
    btnDontSave: "Don't Save",
    btnCancel: 'Cancel',
  },
})

/** A redaction or signed copy must never be the source itself. */
function isSameRedactionCopyPath(source: string, target: string): boolean {
  return resolve(source) === resolve(target)
}
type DlgKey =
  | 'dlgExportImages'
  | 'dlgExtract'
  | 'dlgInsert'
  | 'dlgSplit'
  | 'dlgMerge'
  | 'dlgMergeSave'
  | 'dlgMergePages'
  | 'dlgReplace'
  | 'dlgSplitPages'
  | 'dlgRedactCopy'
  | 'dlgPickCertificate'
  | 'dlgSignedCopy'
  | 'filterCertificate'
  | 'filterPdf'
  | 'closeUnsavedMsg'
  | 'closeUnsavedDetail'
  | 'btnSave'
  | 'btnDontSave'
  | 'btnCancel'
const tm = (key: DlgKey) => tDlg(getUiLang(), key)

/**
 * A PDF the editor makes (extracted, merged or split pages) is a new document:
 * written to a Save As path, it goes to the host, which asks where it goes.
 */
async function saveGeneratedPdf(
  suggestedName: string,
  bytes: Uint8Array,
): Promise<{ ok: true; path: string } | { ok: false; canceled?: boolean; error?: string }> {
  const path = newDocumentPath(generatedPdfName(suggestedName))
  await writeFile(path, bytes)
  const saved = await settleHostSave(path)
  return saved.ok ? { ok: true, path } : saved
}

/** a copy written to a path the save dialog gave: the host's answer is the outcome */
async function settledCopy(
  path: string,
): Promise<{ ok: true } | { ok: false; canceled?: boolean; error?: string }> {
  return settleHostSave(path)
}

/** Text edits and inserts draw with the bundled fonts the page loads at start. */
let fontsReady: Promise<void> = Promise.resolve()
export function setPdfFontsReady(ready: Promise<void>): void {
  fontsReady = ready.catch(() => undefined)
}
const textEditModule = async () => {
  await fontsReady
  return import('./text-edit')
}

/** Open path per view, queued at tab creation; the renderer consumes it after mount
 * (avoids did-finish-load races). Kept until the view is destroyed: a reload
 * (View > Reload) remounts the renderer and consumes again — a one-shot entry
 * would strand the tab on "No file to open". */
const openPathByWc = new Map<number, string>()
/** File paths granted to each view — readFile only allows these */
const allowedByWc = new Map<number, Set<string>>()
/** Unsaved-changes flags mirrored from the renderer; drives the save prompt before closing a tab/window */
const dirtyByWc = new Set<number>()
const closeSaveWaiters = new Map<number, (ok: boolean) => void>()
const saveAsWaiters = new Map<number, (ok: boolean) => void>()
/** Save As destination granted per view (main-process dialog pick); the save handler refuses any other non-source target */
const saveAsTargetByWc = new Map<number, string>()
/** Only a copy produced by this view may receive subsequent in-place redactions. */
const redactionPathByWc = new Map<number, string>()
const redactionFlows = new Set<number>()
/** A derived copy (redacted or certificate-signed) becomes this tab's document */
let pdfRedactionSavedHook: ((wc: WebContents, path: string) => void) | null = null

export function setPdfRedactionSavedHook(hook: (wc: WebContents, path: string) => void): void {
  pdfRedactionSavedHook = hook
}

/** Certificate files the user picked in this view, by opaque id; the renderer never learns the path */
type CertEntry =
  | { kind: 'file'; path: string }
  | { kind: 'system'; ref: SystemCertificateRef; identity?: SystemIdentity }
const certEntriesByWc = new Map<number, Map<string, CertEntry>>()

const certEntryOf = (wcId: number, id: unknown): CertEntry | undefined =>
  typeof id === 'string' ? certEntriesByWc.get(wcId)?.get(id) : undefined

function rememberCert(wcId: number, entry: CertEntry): string {
  const id = randomUUID()
  const entries = certEntriesByWc.get(wcId) ?? new Map<string, CertEntry>()
  entries.set(id, entry)
  certEntriesByWc.set(wcId, entries)
  return id
}

/** A system identity is exported once per use and its key material dropped as soon as it is done */
function releaseCertEntry(entry: CertEntry | undefined): void {
  if (entry?.kind === 'system') delete entry.identity
}

/** What signs: PKCS#12 bytes with their password, or an OS store that signs in place */
type CertMaterial =
  { kind: 'p12'; p12: Uint8Array; password: string } | { kind: 'in-place'; signer: ExternalSigner }

async function certMaterial(
  entry: CertEntry,
  password: string,
  storePassword?: string,
): Promise<CertMaterial> {
  if (entry.kind === 'file')
    return { kind: 'p12', p12: await readCertificateFile(entry.path), password }
  entry.identity ??= await openSystemSigner(entry.ref, storePassword)
  return entry.identity
}

/** Decrypt a PKCS#12 once, or read the chain an OS store reports; the key itself is never read for the latter */
function openMaterial(material: CertMaterial):
  | { ok: false; error: CertificateErrorCode }
  | {
      ok: true
      info: CertificateInfo[]
      sign: Pick<SignPdfOptions, 'loaded' | 'p12' | 'password' | 'external'>
    } {
  if (material.kind === 'in-place') {
    const opened = openExternalCertificate(material.signer)
    return opened.ok
      ? {
          ok: true,
          info: opened.info,
          sign: { external: { signer: material.signer, loaded: opened.loaded } },
        }
      : opened
  }
  const opened = openCertificate(material.p12, material.password)
  return opened.ok
    ? {
        ok: true,
        info: opened.info,
        sign: { loaded: opened.loaded, p12: material.p12, password: material.password },
      }
    : opened
}

const MAX_CERTIFICATE_FILE_BYTES = 4 * 1024 * 1024
const SIGNATURE_POSITIONS = new Set([
  'bottom-right',
  'bottom-left',
  'top-right',
  'top-left',
  'center',
])

async function readCertificateFile(path: string): Promise<Uint8Array> {
  if ((await stat(path)).size > MAX_CERTIFICATE_FILE_BYTES)
    throw new Error('certificate file too large')
  return new Uint8Array(await readFile(path))
}

/** Renderer input is untrusted: clamp and type-check everything that reaches the signer */
function parseSignOptions(request: SignWithCertificateRequest): {
  reason?: string
  location?: string
  contactInfo?: string
  certifyLevel?: 1 | 2 | 3
  visible?: {
    pageIndex: number
    position: SignaturePosition
    width: number
    height: number
    png: Uint8Array
  }
} | null {
  const text = (value: unknown): string | undefined =>
    typeof value === 'string' && value.trim() ? value.trim().slice(0, 500) : undefined
  const level = request.certifyLevel
  if (level !== undefined && level !== 1 && level !== 2 && level !== 3) return null
  const out: NonNullable<ReturnType<typeof parseSignOptions>> = {
    reason: text(request.reason),
    location: text(request.location),
    contactInfo: text(request.contactInfo),
    certifyLevel: level,
  }
  const v = request.visible
  if (v !== undefined) {
    if (
      !v ||
      !Number.isInteger(v.pageIndex) ||
      v.pageIndex < 0 ||
      !SIGNATURE_POSITIONS.has(v.position) ||
      !Number.isFinite(v.width) ||
      !Number.isFinite(v.height) ||
      v.width < 40 ||
      v.height < 20 ||
      v.width > 800 ||
      v.height > 800 ||
      typeof v.png !== 'string' ||
      v.png.length > 8 * 1024 * 1024
    ) {
      return null
    }
    out.visible = {
      pageIndex: v.pageIndex,
      position: v.position,
      width: v.width,
      height: v.height,
      png: new Uint8Array(Buffer.from(v.png, 'base64')),
    }
  }
  return out
}

export function pdfIsDirty(webContentsId: number): boolean {
  return dirtyByWc.has(webContentsId)
}

/** Drop the mirrored dirty flag (webContents.reload does not destroy the view). */
export function clearPdfDirty(webContentsId: number): void {
  dirtyByWc.delete(webContentsId)
}

/**
 * Close guard for the pdf renderer: true means proceed with closing.
 * Clean → true; dirty → Save / Don't Save / Cancel. On Save, ask the renderer to
 * write to disk and await the result; on failure or timeout stay open (renderer
 * has already shown the error).
 */
export async function requestPdfClose(
  contents: WebContents,
  parent?: BrowserWindow | null,
): Promise<boolean> {
  if (!dirtyByWc.has(contents.id) || contents.isDestroyed()) return true
  const options = {
    type: 'warning' as const,
    message: tm('closeUnsavedMsg'),
    detail: tm('closeUnsavedDetail'),
    buttons: [tm('btnSave'), tm('btnDontSave'), tm('btnCancel')],
    defaultId: 0,
    cancelId: 2,
    noLink: true,
  }
  const { response } =
    parent && !parent.isDestroyed()
      ? await dialog.showMessageBox(parent, options)
      : await dialog.showMessageBox(options)
  if (response === 2) return false
  if (response === 1) return true
  return await requestRendererSave(contents, true)
}

function requestRendererSave(contents: WebContents, flushAll: boolean): Promise<boolean> {
  return new Promise<boolean>((resolve) => {
    const timer = setTimeout(() => {
      closeSaveWaiters.delete(contents.id)
      resolve(false)
    }, 120_000)
    closeSaveWaiters.set(contents.id, (ok) => {
      clearTimeout(timer)
      resolve(ok)
    })
    contents.send(PDF_CHANNELS.closeSaveRequest, { flushAll })
  })
}

/** Ask the renderer to write pending edits to disk; clean views resolve true immediately.
 *  flushAll (export flows): the file must then hold everything on screen, so the form field
 *  whose card is open is written too; menu Save leaves it to Done */
export function flushPdfSave(contents: WebContents, flushAll = false): Promise<boolean> {
  if (contents.isDestroyed() || !dirtyByWc.has(contents.id)) return Promise.resolve(true)
  return requestRendererSave(contents, flushAll)
}

/** Menu Print: ask the renderer to run its print flow (save, rasterize, system dialog) */
export function sendPdfPrintRequest(contents: WebContents): void {
  if (!contents.isDestroyed()) contents.send(PDF_CHANNELS.printRequest)
}

/**
 * Marks the whole Save As flow (dialog included) for the renderer, which pauses
 * autosave meanwhile: opening the save dialog blurs the window, and a
 * blur-triggered autosave would write the pending edits into the original file.
 */
export function setPdfSaveAsInFlight(contents: WebContents, inFlight: boolean): void {
  if (!contents.isDestroyed()) contents.send(PDF_CHANNELS.saveAsFlow, inFlight)
}

/**
 * Menu Save As: grant targetPath to the view, then ask the renderer to apply its
 * pending edits onto the source bytes and write the result to targetPath only.
 * The original file is never written (non-destructive Save As).
 */
export function requestPdfSaveAs(contents: WebContents, targetPath: string): Promise<boolean> {
  if (contents.isDestroyed()) return Promise.resolve(false)
  const wcId = contents.id
  saveAsTargetByWc.set(wcId, targetPath)
  return new Promise<boolean>((resolve) => {
    const done = (ok: boolean) => {
      saveAsTargetByWc.delete(wcId)
      resolve(ok)
    }
    const timer = setTimeout(() => {
      saveAsWaiters.delete(wcId)
      done(false)
    }, 120_000)
    saveAsWaiters.set(wcId, (ok) => {
      clearTimeout(timer)
      done(ok)
    })
    contents.send(PDF_CHANNELS.saveAsRequest, targetPath)
  })
}

/** Saved signatures live in userData, shared by all documents and windows */
const signaturesPath = () => join(USER_DATA_DIR, 'pdf-signatures.json')

/** Serialize signature file read-modify-writes: several pdf views share one file */
let signatureQueue: Promise<unknown> = Promise.resolve()
function withSignatures(
  op: (list: SavedSignature[]) => Promise<SavedSignature[]>,
): Promise<SavedSignature[]> {
  const next = signatureQueue
    .catch(() => undefined)
    .then(async () => op(await loadSignatures(signaturesPath())))
  signatureQueue = next
  return next
}

let ipcRegistered = false

/** Filesystem seam for readMergeInputs; defaults to node:fs/promises */
export interface MergeInputIo {
  stat(path: string): Promise<{ size: number }>
  readFile(path: string): Promise<Uint8Array>
}

/**
 * Total size budget across the open document plus every merge-dialog pick.
 * The merge used to hold every picked file in memory at once (Promise.all
 * over readFile) on the main process — a singleton, where an OOM takes the
 * whole app down, not one tab; 30 × 200 MB scans were enough to get there.
 * 1 GiB comfortably covers realistic merge jobs while keeping the peak
 * read footprint bounded.
 */
export const MAX_MERGE_TOTAL_BYTES = 1_073_741_824

/**
 * Stat + sum every merge input before anything is read — refusing an
 * oversized merge must not require reading it first — then read the picked
 * files one at a time (so at most one extra copy is live) and finally the
 * base document, in the same order the merge appends them. Throws a readable
 * error when the total crosses MAX_MERGE_TOTAL_BYTES.
 */
export async function readMergeInputs(
  basePath: string,
  pickedPaths: readonly string[],
  io: MergeInputIo = { stat: (p) => stat(p), readFile: (p) => readFile(p) },
): Promise<{ base: Uint8Array; others: Uint8Array[] }> {
  // Same MB rounding the electron-utils remote-image cap error uses.
  const asMb = (bytes: number): number => Math.round(bytes / (1024 * 1024))
  let totalBytes = 0
  for (const input of [basePath, ...pickedPaths]) {
    totalBytes += (await io.stat(input)).size
    if (totalBytes > MAX_MERGE_TOTAL_BYTES) {
      throw new Error(
        `pdf: merge too large — the selected files total ${asMb(totalBytes)} MB, ` +
          `over the ${asMb(MAX_MERGE_TOTAL_BYTES)} MB merge limit`,
      )
    }
  }
  const others: Uint8Array[] = []
  for (const pickedPath of pickedPaths) {
    others.push(new Uint8Array(await io.readFile(pickedPath)))
  }
  return { base: new Uint8Array(await io.readFile(basePath)), others }
}

export function registerPdfIpc(): void {
  if (ipcRegistered) return
  ipcRegistered = true

  ipcMain.handle(PDF_CHANNELS.consumePending, (e) => openPathByWc.get(e.sender.id) ?? null)

  ipcMain.handle(PDF_CHANNELS.getUsername, (): string => configuredAuthorName())
  ipcMain.handle(PDF_CHANNELS.getDefaultZoom, () => readPdfDefaultZoom())

  // A page prints through the browser's own dialog (window.print): there is
  // no list of printers to print to silently, nor a print queue to spool to.
  ipcMain.handle(PDF_CHANNELS.printers, () => [])
  ipcMain.handle(PDF_CHANNELS.print, () => ({
    ok: false,
    error: 'Printing to a named printer is not available in the browser.',
  }))
  ipcMain.handle(PDF_CHANNELS.printFile, () => ({
    ok: false,
    error: 'Printing to a named printer is not available in the browser.',
  }))
  ipcMain.handle(PDF_CHANNELS.printerOptions, () => [])

  ipcMain.handle(PDF_CHANNELS.readFile, async (e, path: unknown) => {
    if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
      throw new Error('pdf: path not granted to this view')
    }
    const buf = await readFile(path)
    return buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength)
  })

  // Chunked reads for the same grant: one 42 MB ArrayBuffer over IPC has
  // killed renderers before first paint on Windows (genoffice#2366), while
  // small slices deserialize fine. The size rides along so the renderer's
  // loop needs no separate stat.
  ipcMain.handle(
    PDF_CHANNELS.readFileChunk,
    async (e, path: unknown, start: unknown, end: unknown) => {
      // the preload hands the grant's path, start and end as positional args
      if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
        throw new Error('pdf: path not granted to this view')
      }
      const from = typeof start === 'number' && Number.isInteger(start) && start >= 0 ? start : -1
      const to = typeof end === 'number' && Number.isInteger(end) && end >= from ? end : -1
      if (from < 0 || to < 0 || to - from > PDF_READ_CHUNK_BYTES) {
        throw new Error('pdf: invalid chunk range')
      }
      const handle = await open(path, 'r')
      try {
        const length = to - from
        const buf = Buffer.alloc(length)
        const { bytesRead } = await handle.read(buf, 0, length, from)
        const fileSize = (await handle.stat()).size
        return { data: new Uint8Array(buf.subarray(0, bytesRead)), fileSize }
      } finally {
        await handle.close()
      }
    },
  )
  // pdf.js has already accepted `password` for these bytes on the render side;
  // a failure here therefore means the standard handler refused it
  ipcMain.handle(PDF_CHANNELS.decryptPdf, async (_e, bytes: unknown, password: unknown) => {
    if (!(bytes instanceof Uint8Array) || typeof password !== 'string') {
      return { ok: false as const, reason: 'pdf: malformed decrypt request' }
    }
    try {
      const opened = await decryptDocument(bytes, password)
      return {
        ok: true as const,
        bytes: opened.bytes,
        permissions: opened.permissions,
        neededPassword: opened.neededPassword,
        unlockedAs: opened.unlockedAs,
      }
    } catch (err) {
      if (err instanceof WrongPasswordError) return { ok: false as const, reason: 'wrong-password' }
      if (err instanceof CertificateEncryptionError) {
        return { ok: false as const, reason: 'certificate-encryption' }
      }
      return { ok: false as const, reason: err instanceof Error ? err.message : String(err) }
    }
  })

  ipcMain.handle(PDF_CHANNELS.save, async (e, request: SavePdfRequest): Promise<SavePdfResult> => {
    const path = request?.path
    if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
      return { ok: false, error: 'pdf: path not granted to this view' }
    }
    // Save As targets must have been granted by requestPdfSaveAs (main-process dialog pick)
    const target = typeof request.targetPath === 'string' ? request.targetPath : path
    if (target !== path && saveAsTargetByWc.get(e.sender.id) !== target) {
      return { ok: false, error: 'pdf: target path not granted to this view' }
    }
    if (request.redactions !== undefined) {
      let regions
      try {
        regions = validateRedactionRegions(request.redactions)
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
      if (
        isSameRedactionCopyPath(path, target) &&
        !(
          target === path &&
          redactionPathByWc.get(e.sender.id) === path &&
          saveAsTargetByWc.get(e.sender.id) === path
        )
      ) {
        return { ok: false, error: 'pdf: permanent redaction requires Save As copy' }
      }
      // A redaction is intentionally its own irreversible transaction. Persist normal
      // changes first; otherwise a later annotation/form write could add recoverable
      // data after native removal.
      if (
        request.markups.length ||
        request.annotDeletes?.length ||
        request.drawings.length ||
        request.noteEdits?.length ||
        request.formValues.length ||
        request.stamps.length ||
        request.textEdits?.length ||
        request.textInserts?.length ||
        request.imageEdits?.length ||
        request.rotations?.length ||
        request.deletedPages?.length ||
        request.pageOrder?.length ||
        request.metadata
      ) {
        return { ok: false, error: 'pdf: save other pending edits before applying redactions' }
      }
      request = { ...request, redactions: regions }
    }
    try {
      await fontsReady
      const { skippedTextEdits, skippedTextInserts, skippedImageEdits } = await savePdfToPath(
        path,
        target,
        request,
      )
      // the save is done when the host holds the bytes, not the page's memory
      const hostSaved = await settleHostSave(target)
      if (!hostSaved.ok) {
        return {
          ok: false,
          error: hostSaved.canceled ? 'canceled' : (hostSaved.error ?? 'not saved'),
        }
      }
      if (request.redactions !== undefined) {
        // Commit document identity only after the atomic write succeeds. Revoke the
        // source grant so stale renderer requests cannot write back to the original.
        allowedByWc.set(e.sender.id, new Set([target]))
        openPathByWc.set(e.sender.id, target)
        redactionPathByWc.set(e.sender.id, target)
        try {
          pdfRedactionSavedHook?.(e.sender, target)
        } catch (err) {
          console.warn('[pdf] redaction saved hook failed:', err)
        }
      }
      return {
        ok: true,
        ...(skippedTextEdits.length > 0 ? { skippedTextEdits } : {}),
        ...(skippedTextInserts.length > 0 ? { skippedTextInserts } : {}),
        ...(skippedImageEdits.length > 0 ? { skippedImageEdits } : {}),
      }
    } catch (err) {
      return { ok: false, error: err instanceof Error ? err.message : String(err) }
    }
  })

  ipcMain.handle(PDF_CHANNELS.requestRedactionCopy, async (e, path: unknown): Promise<boolean> => {
    if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) return false
    if (redactionFlows.has(e.sender.id) || saveAsWaiters.has(e.sender.id)) return false
    redactionFlows.add(e.sender.id)
    const base = basename(path).replace(/\.pdf$/i, '')
    setPdfSaveAsInFlight(e.sender, true)
    try {
      if (redactionPathByWc.get(e.sender.id) === path) {
        return await requestPdfSaveAs(e.sender, path)
      }
      const parent = BrowserWindow.fromWebContents(e.sender)
      const options = {
        title: tm('dlgRedactCopy'),
        defaultPath: join(dirname(path), `${base}-redacted.pdf`),
        filters: [{ name: 'PDF', extensions: ['pdf'] }],
      }
      const picked = parent
        ? await dialog.showSaveDialog(parent, options)
        : await dialog.showSaveDialog(options)
      if (picked.canceled || !picked.filePath || isSameRedactionCopyPath(path, picked.filePath))
        return false
      return await requestPdfSaveAs(e.sender, picked.filePath)
    } finally {
      redactionFlows.delete(e.sender.id)
      setPdfSaveAsInFlight(e.sender, false)
    }
  })

  // An attachment to embed: the open dialog is main-side, the bytes travel base64
  // over the same IPC the stamp images already use
  ipcMain.handle(PDF_CHANNELS.pickAttachmentFile, async (e) => {
    if (!allowedByWc.has(e.sender.id)) {
      return { ok: false as const, reason: 'pdf: sender is not a registered PDF view' }
    }
    const win = BrowserWindow.fromWebContents(e.sender) ?? BrowserWindow.getFocusedWindow()
    const picked = await showOpenDialogWithMemory(dialog, win ?? undefined, {
      properties: ['openFile'],
    })
    const file = picked.filePaths[0]
    if (picked.canceled || !file) return { ok: false as const, cancelled: true }
    try {
      const bytes = await readFile(file)
      return {
        ok: true as const,
        name: basename(file),
        bytesBase64: bytes.toString('base64'),
      }
    } catch (err) {
      return { ok: false as const, reason: err instanceof Error ? err.message : String(err) }
    }
  })

  ipcMain.handle(
    PDF_CHANNELS.exportAttachment,
    async (e, path: unknown, name: unknown, bytesBase64: unknown) => {
      if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
        return { ok: false as const, reason: 'pdf: path not granted to this view' }
      }
      if (typeof name !== 'string' || typeof bytesBase64 !== 'string') {
        return { ok: false as const, reason: 'pdf: malformed export request' }
      }
      const parent = BrowserWindow.fromWebContents(e.sender)
      const picked = parent
        ? await dialog.showSaveDialog(parent, { defaultPath: join(dirname(path), name) })
        : await dialog.showSaveDialog({ defaultPath: join(dirname(path), name) })
      if (picked.canceled || !picked.filePath) return { ok: false as const, cancelled: true }
      try {
        await writeFile(picked.filePath, Buffer.from(bytesBase64, 'base64'))
        return { ok: true as const, targetPath: picked.filePath }
      } catch (err) {
        return { ok: false as const, reason: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  // the desktop app named a new blank PDF after its content; a page has no
  // untitled files: every document came from the host with its name
  ipcMain.handle(PDF_CHANNELS.isUntitled, (): boolean => false)
  ipcMain.handle(PDF_CHANNELS.autoRename, (): PdfAutoRenameResult => ({ renamed: false }))

  ipcMain.handle(PDF_CHANNELS.listPageImages, async (e, path: unknown) => {
    if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
      throw new Error('pdf: path not granted to this view')
    }
    // Lazy import like the text-edit paths: pdfium wasm only loads when the feature is used
    const { listPageImages } = await import('./image-edit')
    return listPageImages(new Uint8Array(await readFile(path)))
  })

  ipcMain.handle(PDF_CHANNELS.listStaticFormFills, async (e, path: unknown) => {
    if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
      throw new Error('pdf: path not granted to this view')
    }
    return readStaticFormFills(new Uint8Array(await readFile(path)))
  })

  ipcMain.handle(PDF_CHANNELS.ocrPage, async (_e, png: unknown) => {
    // bad payload = failed page ([]), never "no engine" (null) — null stops the caller's pass
    if (typeof png !== 'string' || png.length === 0 || png.length > 64 * 1024 * 1024) return []
    const { ocrPagePng } = await import('./ocr')
    return ocrPagePng(png)
  })

  ipcMain.handle(
    PDF_CHANNELS.pageImagePng,
    async (
      e,
      request: {
        path: string
        pageIndex: number
        rect: [number, number, number, number]
        scale?: number
      },
    ) => {
      const { path, pageIndex, rect, scale } = request ?? {}
      if (
        typeof path !== 'string' ||
        !allowedByWc.get(e.sender.id)?.has(path) ||
        typeof pageIndex !== 'number' ||
        !Array.isArray(rect)
      ) {
        throw new Error('pdf: path not granted to this view')
      }
      const { renderImagePng } = await import('./image-edit')
      return renderImagePng(
        new Uint8Array(await readFile(path)),
        pageIndex,
        rect,
        typeof scale === 'number' && Number.isFinite(scale) ? scale : 1,
      )
    },
  )

  ipcMain.handle(PDF_CHANNELS.pagePreviewPng, async (e, request: PagePreviewRequest) => {
    const { path, pageIndex, excludeRects, excludeAnnots, excludeText, clip, pxWidth, rotate } =
      request ?? {}
    if (
      typeof path !== 'string' ||
      !allowedByWc.get(e.sender.id)?.has(path) ||
      typeof pageIndex !== 'number' ||
      !Array.isArray(excludeRects) ||
      (excludeAnnots !== undefined && !Array.isArray(excludeAnnots)) ||
      (excludeText !== undefined && !Array.isArray(excludeText)) ||
      typeof clip !== 'object' ||
      typeof pxWidth !== 'number' ||
      typeof rotate !== 'number'
    ) {
      throw new Error('pdf: path not granted to this view')
    }
    const { renderPagePreviewPng } = await import('./image-edit')
    return renderPagePreviewPng(new Uint8Array(await readFile(path)), {
      pageIndex,
      excludeRects,
      excludeAnnots,
      excludeText,
      clip,
      pxWidth,
      rotate,
    })
  })

  ipcMain.handle(
    PDF_CHANNELS.validateTextEdits,
    async (e, request: ValidateTextEditsRequest): Promise<TextEditValidation[]> => {
      const { path, edits } = request ?? {}
      if (
        typeof path !== 'string' ||
        !allowedByWc.get(e.sender.id)?.has(path) ||
        !Array.isArray(edits)
      ) {
        throw new Error('pdf: path not granted to this view')
      }
      // Same lazy import as the save path: the pdfium wasm only loads when text editing is used
      const { validateTextEdits } = await textEditModule()
      return validateTextEdits(new Uint8Array(await readFile(path)), edits)
    },
  )

  ipcMain.handle(PDF_CHANNELS.listEditFonts, async (): Promise<string[]> => {
    const { listEditFonts } = await textEditModule()
    return listEditFonts()
  })

  ipcMain.handle(
    PDF_CHANNELS.canDrawText,
    async (_e, text: unknown, font: unknown, bold: unknown, italic: unknown): Promise<boolean> => {
      if (typeof text !== 'string') return false
      const { canDrawText } = await textEditModule()
      return canDrawText(
        text,
        typeof font === 'string' ? font : undefined,
        bold === true,
        italic === true,
      )
    },
  )

  ipcMain.handle(
    PDF_CHANNELS.extractPages,
    async (e, request: ExtractPagesRequest): Promise<ExtractPagesResult> => {
      const { path, pages, suggestedName } = request ?? {}
      if (
        typeof path !== 'string' ||
        !allowedByWc.get(e.sender.id)?.has(path) ||
        !Array.isArray(pages)
      ) {
        return { ok: false, error: 'pdf: path not granted to this view' }
      }
      try {
        const bytes = await extractPagesBytes(new Uint8Array(await readFile(path)), pages)
        const saved = await saveGeneratedPdf(String(suggestedName || 'pages.pdf'), bytes)
        if (!saved.ok)
          return saved.canceled
            ? { ok: true, canceled: true }
            : { ok: false, error: saved.error ?? 'pdf: not saved' }
        return { ok: true, savedPath: saved.path }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(
    PDF_CHANNELS.insertPdf,
    async (e, request: InsertPdfRequest): Promise<InsertPdfResult> => {
      const { path, afterPageIndex } = request ?? {}
      if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
        return { ok: false, error: 'pdf: path not granted to this view' }
      }
      const win =
        BrowserWindow.fromWebContents(e.sender) ?? BrowserWindow.getFocusedWindow() ?? undefined
      const picked = await showOpenDialogWithMemory(dialog, win, {
        title: tm('dlgInsert'),
        filters: [{ name: tm('filterPdf'), extensions: ['pdf'] }],
        properties: ['openFile'],
      })
      const other = picked.filePaths[0]
      if (picked.canceled || !other) return { ok: true, canceled: true }
      try {
        const { merged, count } = await insertPdfBytes(
          new Uint8Array(await readFile(path)),
          new Uint8Array(await readFile(other)),
          typeof afterPageIndex === 'number' ? afterPageIndex : -1,
        )
        await writePdfAtomically(path, merged)
        return { ok: true, insertedCount: count }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  ) // Compare: pick a second document and extract its per-page text main-side —
  // the bytes and the path stay here, the renderer gets text only
  ipcMain.handle(PDF_CHANNELS.compareReadPdf, async (e) => {
    if (!allowedByWc.has(e.sender.id)) {
      return { ok: false as const, reason: 'pdf: sender is not a registered PDF view' }
    }
    const win = BrowserWindow.fromWebContents(e.sender) ?? BrowserWindow.getFocusedWindow()
    const picked = await showOpenDialogWithMemory(dialog, win ?? undefined, {
      filters: [{ name: tm('filterPdf'), extensions: ['pdf'] }],
      properties: ['openFile'],
    })
    const file = picked.filePaths[0]
    if (picked.canceled || !file) return { ok: false as const, canceled: true }
    try {
      const text = await readPdfText(new Uint8Array(await readFile(file)))
      return {
        ok: true as const,
        name: basename(file),
        pageCount: text.pageCount,
        pages: text.pages.map((page) => page.text),
      }
    } catch (err) {
      return { ok: false as const, reason: err instanceof Error ? err.message : String(err) }
    }
  })

  // Compare: the open document's own text through the same pdfium engine as the
  // picked side — pdf.js and pdfium break lines differently, and a diff across
  // engines reports added and removed lines on files that are identical.
  ipcMain.handle(PDF_CHANNELS.compareReadOpen, async (e, path: unknown, password: unknown) => {
    if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
      return { ok: false as const, reason: 'pdf: path not granted to this view' }
    }
    try {
      const text = await readPdfText(new Uint8Array(await readFile(path)), {
        password: typeof password === 'string' ? password : undefined,
      })
      return {
        ok: true as const,
        name: basename(path),
        pageCount: text.pageCount,
        pages: text.pages.map((page) => page.text),
      }
    } catch (err) {
      return { ok: false as const, reason: err instanceof Error ? err.message : String(err) }
    }
  })

  // Reduce File Size: shrink a copy picked through the save dialog; the open
  // document is untouched
  ipcMain.handle(PDF_CHANNELS.reduceFileSize, async (e, path: unknown) => {
    if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
      return { ok: false as const, reason: 'pdf: path not granted to this view' }
    }
    const parent = BrowserWindow.fromWebContents(e.sender)
    const base = basename(path).replace(/\.pdf$/i, '')
    // the file name belongs in defaultPath: `title` only labels the dialog and
    // leaves the name field empty with no directory
    const filters = [{ name: tm('filterPdf'), extensions: ['pdf'] }]
    const picked = parent
      ? await dialog.showSaveDialog(parent, {
          defaultPath: base + '-small.pdf',
          filters,
        })
      : await dialog.showSaveDialog({ defaultPath: base + '-small.pdf', filters })
    if (picked.canceled || !picked.filePath) return { ok: false as const, canceled: true }
    try {
      const source = new Uint8Array(await readFile(path))
      const doc = await PDFDocument.load(source, { updateMetadata: false })
      const result = shrinkDocument(doc)
      // Object streams stay on: turning them off expands any file whose
      // producer used them — bigger output that the toast reported as a
      // reduction. A run that does not come out smaller writes nothing.
      const after = await doc.save({ useObjectStreams: true })
      if (after.length >= source.length) {
        return {
          ok: true as const,
          targetPath: picked.filePath,
          bytesBefore: source.length,
          bytesAfter: after.length,
          streamsRecompressed: result.streamsRecompressed,
          imagesDownsampled: result.imagesDownsampled,
        }
      }
      await writePdfAtomically(picked.filePath, after)
      const saved = await settledCopy(picked.filePath)
      if (!saved.ok) {
        return saved.canceled
          ? { ok: false as const, canceled: true }
          : { ok: false as const, reason: saved.error ?? 'pdf: not saved' }
      }
      return {
        ok: true as const,
        targetPath: picked.filePath,
        bytesBefore: source.length,
        bytesAfter: after.length,
        streamsRecompressed: result.streamsRecompressed,
        imagesDownsampled: result.imagesDownsampled,
      }
    } catch (err) {
      return { ok: false as const, reason: err instanceof Error ? err.message : String(err) }
    }
  })

  ipcMain.handle(
    PDF_CHANNELS.insertBlankPage,
    async (e, request: InsertBlankPageRequest): Promise<InsertBlankPageResult> => {
      const { path, afterPageIndex } = request ?? {}
      if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
        return { ok: false, error: 'pdf: path not granted to this view' }
      }
      try {
        const bytes = await insertBlankPageBytes(
          new Uint8Array(await readFile(path)),
          typeof afterPageIndex === 'number' ? afterPageIndex : -1,
        )
        await writePdfAtomically(path, bytes)
        return { ok: true }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(
    PDF_CHANNELS.splitPdf,
    async (e, request: SplitPdfRequest): Promise<SplitPdfResult> => {
      const { path, chunkSize, baseName } = request ?? {}
      if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
        return { ok: false, error: 'pdf: path not granted to this view' }
      }
      const win =
        BrowserWindow.fromWebContents(e.sender) ?? BrowserWindow.getFocusedWindow() ?? undefined
      const picked = await showOpenDialogWithMemory(dialog, win, {
        title: tm('dlgSplit'),
        properties: ['openDirectory', 'createDirectory'],
      })
      const dir = picked.filePaths[0]
      if (picked.canceled || !dir) return { ok: true, canceled: true }
      try {
        const parts = await splitPdfBytes(
          new Uint8Array(await readFile(path)),
          typeof chunkSize === 'number' ? chunkSize : 1,
        )
        const safeBase = String(baseName || 'split').replace(/[/\\:*?"<>|]/g, '_')
        for (const [i, bytes] of parts.entries()) {
          await writeFile(join(dir, `${safeBase}-${i + 1}.pdf`), bytes)
        }
        return { ok: true, savedDir: dir, count: parts.length }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(
    PDF_CHANNELS.mergePdf,
    async (e, request: MergePdfRequest): Promise<MergePdfResult> => {
      const { path, suggestedName } = request ?? {}
      if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
        return { ok: false, error: 'pdf: path not granted to this view' }
      }
      const win =
        BrowserWindow.fromWebContents(e.sender) ?? BrowserWindow.getFocusedWindow() ?? undefined
      const picked = await showOpenDialogWithMemory(dialog, win, {
        title: tm('dlgMerge'),
        filters: [{ name: tm('filterPdf'), extensions: ['pdf'] }],
        properties: ['openFile', 'multiSelections'],
      })
      if (picked.canceled || picked.filePaths.length === 0) return { ok: true, canceled: true }
      try {
        const { base, others } = await readMergeInputs(path, picked.filePaths)
        const { merged, appended } = await mergePdfBytes(base, others)
        const saved = await saveGeneratedPdf(String(suggestedName || 'merged.pdf'), merged)
        if (!saved.ok)
          return saved.canceled
            ? { ok: true, canceled: true }
            : { ok: false, error: saved.error ?? 'pdf: not saved' }
        return { ok: true, savedPath: saved.path, appendedCount: appended }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(
    PDF_CHANNELS.mergePages,
    async (e, request: MergePagesRequest): Promise<MergePagesResult> => {
      const { path, perSheet, direction, separator, suggestedName } = request ?? {}
      if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
        return { ok: false, error: 'pdf: path not granted to this view' }
      }
      if (!Number.isInteger(perSheet) || perSheet < 2 || perSheet > 16) {
        return { ok: false, error: 'pdf: pages-per-sheet must be 2-16' }
      }
      try {
        const bytes = await mergePagesBytes(new Uint8Array(await readFile(path)), {
          perSheet,
          direction: direction === 'horizontal' ? 'horizontal' : 'vertical',
          separator: separator === true,
        })
        const saved = await saveGeneratedPdf(String(suggestedName || 'merged-pages.pdf'), bytes)
        if (!saved.ok)
          return saved.canceled
            ? { ok: true, canceled: true }
            : { ok: false, error: saved.error ?? 'pdf: not saved' }
        return { ok: true, savedPath: saved.path }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(
    PDF_CHANNELS.replacePages,
    async (e, request: ReplacePagesRequest): Promise<ReplacePagesResult> => {
      const { path, pages } = request ?? {}
      if (
        typeof path !== 'string' ||
        !allowedByWc.get(e.sender.id)?.has(path) ||
        !Array.isArray(pages) ||
        pages.length === 0
      ) {
        return { ok: false, error: 'pdf: path not granted to this view' }
      }
      const win =
        BrowserWindow.fromWebContents(e.sender) ?? BrowserWindow.getFocusedWindow() ?? undefined
      const picked = await showOpenDialogWithMemory(dialog, win, {
        title: tm('dlgReplace'),
        filters: [{ name: tm('filterPdf'), extensions: ['pdf'] }],
        properties: ['openFile'],
      })
      const other = picked.filePaths[0]
      if (picked.canceled || !other) return { ok: true, canceled: true }
      try {
        const { merged, removed, inserted } = await replacePagesBytes(
          new Uint8Array(await readFile(path)),
          new Uint8Array(await readFile(other)),
          pages,
        )
        await writePdfAtomically(path, merged)
        return { ok: true, removed, inserted }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(
    PDF_CHANNELS.restoreFile,
    async (e, request: RestoreFileRequest): Promise<RestoreFileResult> => {
      const { path, bytes } = request ?? {}
      // a buffer from the renderer's realm (the web build's worker) fails instanceof
      if (
        typeof path !== 'string' ||
        !allowedByWc.get(e.sender.id)?.has(path) ||
        Object.prototype.toString.call(bytes) !== '[object ArrayBuffer]'
      ) {
        return { ok: false, error: 'pdf: path not granted to this view' }
      }
      try {
        await writePdfAtomically(path, new Uint8Array(bytes))
        return { ok: true }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(
    PDF_CHANNELS.setPageSize,
    async (e, request: SetPageSizeRequest): Promise<SetPageSizeResult> => {
      const { path, width, height } = request ?? {}
      if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
        return { ok: false, error: 'pdf: path not granted to this view' }
      }
      if (!(Number.isFinite(width) && width > 0 && Number.isFinite(height) && height > 0)) {
        return { ok: false, error: 'pdf: invalid page size' }
      }
      try {
        const bytes = await setPageSizeBytes(new Uint8Array(await readFile(path)), width, height)
        await writePdfAtomically(path, bytes)
        return { ok: true }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(
    PDF_CHANNELS.splitPages,
    async (e, request: SplitPagesRequest): Promise<SplitPagesResult> => {
      const { path, perPage, suggestedName } = request ?? {}
      if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
        return { ok: false, error: 'pdf: path not granted to this view' }
      }
      if (perPage !== 2 && perPage !== 4 && perPage !== 9) {
        return { ok: false, error: 'pdf: unsupported split grid' }
      }
      try {
        const bytes = await splitPagesBytes(new Uint8Array(await readFile(path)), perPage)
        const saved = await saveGeneratedPdf(String(suggestedName || 'split-pages.pdf'), bytes)
        if (!saved.ok)
          return saved.canceled
            ? { ok: true, canceled: true }
            : { ok: false, error: saved.error ?? 'pdf: not saved' }
        return { ok: true, savedPath: saved.path }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(
    PDF_CHANNELS.cropPages,
    async (e, request: CropPagesRequest): Promise<CropPagesResult> => {
      const { path, pages, rect } = request ?? {}
      if (
        typeof path !== 'string' ||
        !allowedByWc.get(e.sender.id)?.has(path) ||
        !Array.isArray(pages) ||
        pages.length === 0 ||
        !rect
      ) {
        return { ok: false, error: 'pdf: path not granted to this view' }
      }
      try {
        const bytes = await cropPagesBytes(new Uint8Array(await readFile(path)), pages, rect)
        await writePdfAtomically(path, bytes)
        return { ok: true }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  ipcMain.handle(
    PDF_CHANNELS.exportImages,
    async (e, request: ExportImagesRequest): Promise<ExportImagesResult> => {
      const { images, pageNumbers, baseName } = request ?? {}
      if (!Array.isArray(images) || images.length === 0)
        return { ok: false, error: 'pdf: no images' }
      if (!hasValidExportPageNumbers(pageNumbers, images.length))
        return { ok: false, error: 'pdf: invalid page numbers' }
      const ext = request?.format === 'jpg' ? 'jpg' : 'png'
      const win =
        BrowserWindow.fromWebContents(e.sender) ?? BrowserWindow.getFocusedWindow() ?? undefined
      const picked = await showOpenDialogWithMemory(dialog, win, {
        title: tm('dlgExportImages'),
        properties: ['openDirectory', 'createDirectory'],
      })
      const dir = picked.filePaths[0]
      if (picked.canceled || !dir) return { ok: true, canceled: true }
      try {
        const outputPaths = buildExportImagePaths(dir, baseName, pageNumbers, ext)
        for (const [i, b64] of images.entries()) {
          await writeFile(outputPaths[i]!, Buffer.from(b64, 'base64'))
        }
        return { ok: true, savedDir: dir, count: images.length }
      } catch (err) {
        return { ok: false, error: err instanceof Error ? err.message : String(err) }
      }
    },
  )

  // ── Certificate (digital) signatures ──

  ipcMain.handle(
    PDF_CHANNELS.listDigitalSignatures,
    async (e, path: unknown): Promise<PdfSignatureInfo[]> => {
      if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) return []
      try {
        return await readPdfSignatures(new Uint8Array(await readFile(path)))
      } catch {
        return []
      }
    },
  )

  ipcMain.handle(PDF_CHANNELS.pickCertificate, async (e) => {
    const parent = BrowserWindow.fromWebContents(e.sender)
    const options = {
      title: tm('dlgPickCertificate'),
      properties: ['openFile' as const],
      filters: [{ name: tm('filterCertificate'), extensions: ['p12', 'pfx'] }],
    }
    const picked = parent
      ? await dialog.showOpenDialog(parent, options)
      : await dialog.showOpenDialog(options)
    const file = picked.filePaths[0]
    if (picked.canceled || !file) return null
    // The renderer only ever sees an opaque id; the path stays in the main process
    const certId = rememberCert(e.sender.id, { kind: 'file', path: file })
    return { certId, fileName: basename(file) }
  })

  ipcMain.handle(
    PDF_CHANNELS.listSystemCertificates,
    async (e, storePassword: unknown): Promise<ListSystemCertificatesResult> => {
      const listing = await listSystemCertificates(
        typeof storePassword === 'string' && storePassword ? storePassword : undefined,
      )
      // A fresh listing replaces the previous one; ids from the old listing stop working
      const entries = certEntriesByWc.get(e.sender.id)
      if (entries) {
        for (const [id, entry] of entries) if (entry.kind === 'system') entries.delete(id)
      }
      return {
        issues: listing.issues,
        certs: listing.certs.map((cert) => ({
          certId: rememberCert(e.sender.id, { kind: 'system', ref: cert.ref }),
          label: cert.label,
          commonName: cert.commonName,
          issuerCommonName: cert.issuerCommonName,
          validTo: cert.validTo,
          expired: cert.expired,
        })),
      }
    },
  )

  ipcMain.on(PDF_CHANNELS.releaseCertificate, (e, certId: unknown) => {
    if (typeof certId !== 'string') return
    const entries = certEntriesByWc.get(e.sender.id)
    const entry = entries?.get(certId)
    if (!entry) return
    releaseCertEntry(entry)
    // The renderer releases when its dialog closes (genoffice#2927): the id stops
    // resolving, so inspect and sign cannot start from it again
    entries!.delete(certId)
    if (entries!.size === 0) certEntriesByWc.delete(e.sender.id)
  })

  ipcMain.handle(
    PDF_CHANNELS.inspectCertificate,
    async (
      e,
      certId: unknown,
      password: unknown,
      storePassword: unknown,
    ): Promise<InspectCertificateResult> => {
      const entry = certEntryOf(e.sender.id, certId)
      if (!entry || typeof password !== 'string') return { ok: false, error: 'cert-invalid' }
      try {
        const material = await certMaterial(
          entry,
          password,
          typeof storePassword === 'string' && storePassword ? storePassword : undefined,
        )
        const opened = openMaterial(material)
        return opened.ok
          ? { ok: true, signer: opened.info[0]!, chain: opened.info }
          : { ok: false, error: opened.error }
      } catch (err) {
        return { ok: false, error: err instanceof SystemStoreError ? err.code : 'cert-invalid' }
      }
    },
  )

  ipcMain.handle(
    PDF_CHANNELS.signWithCertificate,
    async (e, request: SignWithCertificateRequest): Promise<SignWithCertificateResult> => {
      const path = request?.path
      if (typeof path !== 'string' || !allowedByWc.get(e.sender.id)?.has(path)) {
        return { ok: false, error: 'sign-failed', message: 'pdf: path not granted to this view' }
      }
      const certEntry = certEntryOf(e.sender.id, request.certId)
      if (!certEntry || typeof request.password !== 'string') {
        return { ok: false, error: 'cert-invalid' }
      }
      const options = parseSignOptions(request)
      if (!options) return { ok: false, error: 'sign-failed', message: 'pdf: invalid sign request' }
      if (redactionFlows.has(e.sender.id) || saveAsWaiters.has(e.sender.id)) {
        return { ok: false, error: 'sign-failed', message: 'pdf: another save is in progress' }
      }
      // The signature covers the file on disk; edits still in the renderer would silently be left out
      if (dirtyByWc.has(e.sender.id)) {
        return {
          ok: false,
          error: 'sign-failed',
          message: 'pdf: save pending edits before signing',
        }
      }
      redactionFlows.add(e.sender.id)
      setPdfSaveAsInFlight(e.sender, true)
      try {
        const material = await certMaterial(
          certEntry,
          request.password,
          typeof request.storePassword === 'string' && request.storePassword
            ? request.storePassword
            : undefined,
        )
        // Fail on a wrong password before asking where to save
        const opened = openMaterial(material)
        if (!opened.ok) return { ok: false, error: opened.error }

        const parent = BrowserWindow.fromWebContents(e.sender)
        const base = basename(path).replace(/\.pdf$/i, '')
        const dialogOptions = {
          title: tm('dlgSignedCopy'),
          defaultPath: join(dirname(path), `${base}-signed.pdf`),
          filters: [{ name: tm('filterPdf'), extensions: ['pdf'] }],
        }
        const picked = parent
          ? await dialog.showSaveDialog(parent, dialogOptions)
          : await dialog.showSaveDialog(dialogOptions)
        if (picked.canceled || !picked.filePath) return { ok: false, cancelled: true }
        const target = picked.filePath
        // Never overwrite the source: the original stays exactly as the user left it
        if (isSameRedactionCopyPath(path, target)) return { ok: false, cancelled: true }

        const signed = await signPdf(new Uint8Array(await readFile(path)), {
          ...opened.sign,
          ...options,
        })
        await writePdfAtomically(target, signed)
        const saved = await settledCopy(target)
        if (!saved.ok) {
          if (saved.canceled) return { ok: false, cancelled: true }
          return { ok: false, error: 'sign-failed', message: saved.error }
        }
        allowedByWc.set(e.sender.id, new Set([target]))
        openPathByWc.set(e.sender.id, target)
        try {
          pdfRedactionSavedHook?.(e.sender, target)
        } catch (err) {
          console.warn('[pdf] signed-copy hook failed:', err)
        }
        return { ok: true, path: target }
      } catch (err) {
        if (err instanceof SignError || err instanceof SystemStoreError) {
          return { ok: false, error: err.code }
        }
        return {
          ok: false,
          error: 'sign-failed',
          message: err instanceof Error ? err.message : String(err),
        }
      } finally {
        releaseCertEntry(certEntry)
        redactionFlows.delete(e.sender.id)
        setPdfSaveAsInFlight(e.sender, false)
      }
    },
  )

  ipcMain.handle(PDF_CHANNELS.listSignatures, () => withSignatures(async (list) => list))

  ipcMain.handle(PDF_CHANNELS.addSignature, (_e, data: unknown) =>
    withSignatures(async (list) => {
      if (!isSignatureData(data)) return list
      const next = addSignature(list, data)
      await saveSignatures(signaturesPath(), next)
      return next
    }),
  )

  ipcMain.handle(PDF_CHANNELS.removeSignature, (_e, id: unknown) =>
    withSignatures(async (list) => {
      if (typeof id !== 'string') return list
      const next = removeSignature(list, id)
      if (next.length !== list.length) await saveSignatures(signaturesPath(), next)
      return next
    }),
  )

  ipcMain.on(PDF_CHANNELS.dirtyChanged, (e, dirty: unknown) => {
    if (dirty === true) dirtyByWc.add(e.sender.id)
    else dirtyByWc.delete(e.sender.id)
  })

  ipcMain.on(PDF_CHANNELS.closeSaveResult, (e, ok: unknown) => {
    const waiter = closeSaveWaiters.get(e.sender.id)
    closeSaveWaiters.delete(e.sender.id)
    waiter?.(ok === true)
  })

  ipcMain.on(PDF_CHANNELS.saveAsResult, (e, ok: unknown) => {
    const waiter = saveAsWaiters.get(e.sender.id)
    saveAsWaiters.delete(e.sender.id)
    waiter?.(ok === true)
  })

  // Language channel shared with other modules; removeHandler tolerates duplicate registration
  ipcMain.removeHandler(PDF_CHANNELS.getLanguage)
  ipcMain.handle(PDF_CHANNELS.getLanguage, () => getUiLang())
}

/**
 * The page's one view (web contents 1): grant it `path` and queue the path
 * for the renderer, which asks for it once it has mounted.
 */
export function openPdfInPage(path: string | null, wcId = 1): void {
  registerPdfIpc()
  const allowed = new Set<string>()
  allowedByWc.set(wcId, allowed)
  if (path) {
    openPathByWc.set(wcId, path)
    allowed.add(path)
  } else openPathByWc.delete(wcId)
}

/** the document the view shows now (a signed or redacted copy replaces it) */
export function currentPdfPath(): string | null {
  return openPathByWc.get(1) ?? null
}

/** links inside a PDF open in a new browser tab, when they are web or mail links */
export function openPdfLink(url: string): void {
  const target = safeExternalUrl(url, { allowedProtocols: ['http:', 'https:', 'mailto:'] })
  if (target) void shell.openExternal(target)
}
