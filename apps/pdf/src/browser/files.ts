/**
 * The PDF back end (src/main) reads and writes documents by path. In the page
 * those paths live in the in-memory file system, and this module ties them to
 * the host:
 *
 * - a PDF the host hands over (the initial document, File ▸ Open) is put at
 *   /open/<id>/<name> and remembered with its host id;
 * - a Save As path (a redacted or signed copy, merged or extracted pages) is
 *   made up under /docs/<n>/<name>;
 * - when the back end finishes writing one of those paths, the bytes go to
 *   host.saveDocument (an id it already has: save over it; none: save as new);
 * - anything written under /exports/ (attachments, page pictures, split
 *   parts) goes to host.exportFile and is dropped from memory;
 * - the back end's per-user files (saved signatures, under /userdata/) are
 *   kept in the host's preferences, so they outlive the page.
 */
import { basename } from 'node:path'
import { getHost } from '@genoffice/host'
import {
  existsSync,
  mkdirSync,
  onFileWritten,
  putFile,
  readFileSync,
  rmSync,
  takeFile,
} from '@genoffice/host/memfs'

const MIME_BY_EXT: Record<string, string> = {
  pdf: 'application/pdf',
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  txt: 'text/plain',
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
}
export const mimeOf = (name: string): string =>
  MIME_BY_EXT[name.split('.').pop()?.toLowerCase() ?? ''] ?? 'application/octet-stream'

interface Tracked {
  /** host id; null until the first save of a new document lands */
  id: string | null
  name: string
}
const tracked = new Map<string, Tracked>()
let seq = 0

/** where src/main keeps per-user files (app.getPath('userData')) */
export const USER_DATA_DIR = '/userdata'
/** the per-user files kept (a write's temporary sibling is not one) */
export const USER_DATA_FILES: readonly string[] = ['pdf-signatures.json']
const userDataPref = (name: string): string => `pdf.userData.${name}`

/**
 * A file name as one path segment: a document name comes from the host (a
 * Foundry object property anyone with edit rights can set), so separators and
 * dot segments must not move the file elsewhere in the in-memory file system
 * (an `/exports/` path would leave as a download).
 */
export function safeFileName(name: string): string {
  const cleaned = String(name)
    // eslint-disable-next-line no-control-regex -- control characters are what is being removed
    .replace(/[\\/\u0000-\u001f]/g, '_')
    .replace(/^\.+/, '_')
    .slice(0, 255)
  return cleaned || 'Untitled.pdf'
}

/** Remember a document the host handed over; returns its path for the back end. */
export function adoptHostDocument(doc: { id: string; name: string; bytes: Uint8Array }): string {
  const name = safeFileName(doc.name)
  const path = `/open/${encodeURIComponent(doc.id || `local-${++seq}`)}/${name}`
  putFile(path, doc.bytes.slice())
  tracked.set(path, { id: doc.id || null, name })
  return path
}

/** a file the user picked that is not a host document (certificate, attachment, PDFs to merge) */
export function adoptLocalFile(name: string, bytes: Uint8Array): string {
  const path = `/picked/${++seq}/${safeFileName(name)}`
  putFile(path, bytes)
  return path
}

/** a path a Save As will write a new document to */
export function newDocumentPath(name: string): string {
  const dir = `/docs/${++seq}`
  mkdirSync(dir, { recursive: true })
  const file = safeFileName(name)
  const path = `${dir}/${file}`
  tracked.set(path, { id: null, name: file })
  return path
}

/** a path an export will write to; the file leaves through host.exportFile */
export function newExportPath(name: string): string {
  const dir = `/exports/${++seq}`
  mkdirSync(dir, { recursive: true })
  return `${dir}/${safeFileName(name)}`
}

/** a folder an export of several files (page pictures, split parts) writes into */
export function newExportDir(): string {
  const dir = `/exports/${++seq}`
  mkdirSync(dir, { recursive: true })
  return dir
}

/** the host's name of the document behind a path, for titles */
export function hostNameOf(path: string): string {
  return tracked.get(path)?.name ?? basename(path)
}

type SaveErrorHandler = (message: string) => void
let onSaveError: SaveErrorHandler = (message) => console.error('[pdf] save failed:', message)
export function setSaveErrorHandler(handler: SaveErrorHandler): void {
  onSaveError = handler
}

/** saves still being handed to the host, so the page can wait before it unloads */
const inFlight = new Set<Promise<void>>()
export const pendingSaves = (): Promise<unknown> => Promise.all([...inFlight])

type HostOutcome = { ok: true } | { ok: false; error?: string; canceled?: boolean }

/** host saves a caller is waiting on: their failure is the caller's to report */
const awaited = new Set<string>()
/** the host save of each path, while it runs */
const hostJobs = new Map<string, Promise<HostOutcome>>()

async function persist(path: string): Promise<HostOutcome> {
  const entry = tracked.get(path)
  if (!entry) return { ok: true }
  // the back end reads the file again (the next save starts from it), so the
  // bytes stay in memory: copy them out instead of taking them
  const bytes = new Uint8Array(readFileSync(path) as Uint8Array)
  const result = await getHost().saveDocument({
    id: entry.id,
    name: entry.name,
    bytes,
    mime: mimeOf(entry.name),
    mode: entry.id ? 'save' : 'saveAs',
  })
  if (result.ok) {
    entry.id = result.id
    return { ok: true }
  }
  const error = result.error ?? 'The document could not be saved.'
  if (!result.canceled && !awaited.has(path)) onSaveError(error)
  return { ok: false, error, canceled: result.canceled }
}

/**
 * Wait until the bytes just written to `path` have reached the host. A save
 * reports success only then: the in-memory file is not the user's document,
 * the host's copy is.
 */
export async function settleHostSave(path: string): Promise<HostOutcome> {
  const job = hostJobs.get(path)
  if (!job) return { ok: true }
  awaited.add(path)
  try {
    return await job
  } catch (error) {
    return { ok: false, error: error instanceof Error ? error.message : String(error) }
  } finally {
    awaited.delete(path)
  }
}

async function exportOut(path: string): Promise<void> {
  const name = basename(path)
  const bytes = takeFile(path)
  rmSync(path, { force: true })
  const result = await getHost().exportFile({ name, bytes, mime: mimeOf(name) })
  if (!result.ok && !result.canceled) onSaveError(result.error ?? 'The file could not be exported.')
}

/** put the per-user files kept in preferences back where the back end reads them */
export function restoreUserData(): void {
  mkdirSync(USER_DATA_DIR, { recursive: true })
  for (const name of USER_DATA_FILES) {
    const text = getHost().prefs.get<string | null>(userDataPref(name), null)
    const path = `${USER_DATA_DIR}/${name}`
    if (typeof text === 'string' && !existsSync(path)) putFile(path, new TextEncoder().encode(text))
  }
}

let installed = false
export function installFileBridge(): void {
  if (installed) return
  installed = true
  onFileWritten((path) => {
    if (path.startsWith(`${USER_DATA_DIR}/`)) {
      const name = path.slice(USER_DATA_DIR.length + 1)
      if (!USER_DATA_FILES.includes(name)) return
      const text = new TextDecoder().decode(readFileSync(path) as Uint8Array)
      try {
        getHost().prefs.set(userDataPref(name), text)
      } catch {
        /* storage full: the file lasts as long as the page */
      }
      return
    }
    let job: Promise<void> | null = null
    if (path.startsWith('/exports/')) job = exportOut(path)
    else if (tracked.has(path)) {
      const hostJob = persist(path)
      hostJobs.set(path, hostJob)
      void hostJob
        .finally(() => {
          if (hostJobs.get(path) === hostJob) hostJobs.delete(path)
        })
        .catch(() => undefined)
      job = hostJob.then(() => undefined)
    }
    if (!job) return
    const settled = job.catch((error) => {
      if (!awaited.has(path)) onSaveError(error instanceof Error ? error.message : String(error))
    })
    inFlight.add(settled)
    void settled.finally(() => inFlight.delete(settled))
  })
}
