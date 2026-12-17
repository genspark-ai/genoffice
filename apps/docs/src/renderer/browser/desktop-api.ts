import JSZip from 'jszip'
import { exposeSendForTests, printPdfForTests } from '@genoffice/host/e2e'
import { assertZipInflatesWithinLimits } from '@genoffice/zip-gate'
import {
  base64ToBytes,
  basename,
  bytesToBase64,
  getHost,
  type HostDocument,
  type OfficeHost,
} from '@genoffice/host'
import { COMMANDS, type CommandDef, type CommandMenuState } from '../../shared/commands'
import { bindingId, type KeyOverrides } from '../../shared/keybindings'
import { DOCS_MENU, type MenuNode } from '../../shared/menu-layout'
import {
  convertLegacyToDocxInWorker,
  LEGACY_IMPORT_MAX_BYTES,
  LegacyImportError,
} from './legacy-import'
import {
  MARKDOWN_MEDIA_DIR_TOKEN,
  type AutoSaveDefault,
  type DesktopApi,
  type DocFileInfo,
  type DocTheme,
  type MenuCommand,
  type MergeDataSourceResponse,
  type OpenDocxResult,
  type OpenFileResult,
  type PickImageResult,
  type SavedThemeEntry,
  type UiTheme,
} from '../../shared/ipc'
import { docImportKindForPath } from '../../shared/open-file'
import { readMergeDataSource } from './merge-data-source'
import { MENU_STRINGS, type MenuStringKey } from '../menu-bar/menu-strings'
import { t } from '../i18n/locale'
import { promptName } from '@genoffice/ui/message-box'
import { MEASUREMENT_UNIT_PREF, measurementUnitState } from '@genoffice/ui/measurement'
import { openPdfView } from './pdf-view'
import {
  convertPdfInWorker,
  convertPdfToDocxInWorker,
  PDF_IMPORT_MAX_BYTES,
  PDF_IMPORT_MAX_PAGES,
  PdfImportError,
} from './pdf-import'
import { setImportProgress } from './import-progress'

/**
 * The browser's stand-in for the desktop bridge Docs was written against.
 *
 * Everything the Electron main process did with the file system, dialogs and
 * native menus is done here through the page's host (packages/host): files
 * come from and go to the host, preferences and recovery copies live in the
 * browser. Nothing here talks to the network: no host does.
 */

const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
const DOTX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.template'
const OPEN_ACCEPT = [
  '.docx',
  '.docm',
  '.dotx',
  '.dotm',
  '.doc',
  '.dot',
  '.odt',
  '.ott',
  '.hwp',
  '.hwpx',
  '.pdf',
]

type Listener<T> = (value: T) => void

/** a tiny event channel standing in for one IPC message */
function channel<T>() {
  const listeners = new Set<Listener<T>>()
  return {
    emit(value: T): void {
      for (const listener of [...listeners]) listener(value)
    },
    on(listener: Listener<T>): () => void {
      listeners.add(listener)
      return () => listeners.delete(listener)
    },
  }
}

const menuCommands = channel<{ command: MenuCommand; payload?: string }>()
const commandStates = channel<CommandMenuState>()
const pastePlain = channel<void>()
const openDocx = channel<Exclude<OpenDocxResult, null>>()
let lastCommandState: CommandMenuState = { checked: [], disabled: [] }

// under the e2e suite: the menu commands the desktop main process sent the window
exposeSendForTests((channel, command, payload) => {
  if (channel === 'menu:command')
    dispatchMenuCommand(command as MenuCommand, typeof payload === 'string' ? payload : undefined)
})

/** run a Docs command as if the menu bar had sent it (the in-page menu bar and the key layer call this) */
export function dispatchMenuCommand(command: MenuCommand, payload?: string): void {
  menuCommands.emit({ command, payload })
}

/** follow the checked / disabled state the editor reports for its commands */
export function onCommandState(listener: (state: CommandMenuState) => void): () => void {
  listener(lastCommandState)
  return commandStates.on(listener)
}

/** Edit > Paste and Match Style from the menu bar */
export function requestPastePlain(): void {
  pastePlain.emit()
}

// ---- preferences ----

const PREF = {
  theme: 'ui.theme',
  docTheme: 'ui.documentTheme',
  unit: MEASUREMENT_UNIT_PREF,
  autoSave: 'docs.autoSaveDefault',
  keyOverrides: 'docs.keyOverrides',
  themes: 'docs.savedThemes',
  recent: 'docs.recentFiles',
} as const

function host(): OfficeHost {
  return getHost()
}

function pref<T>(key: string, fallback: T): T {
  return host().prefs.get(key, fallback)
}

function watchPref<T>(key: string, handler: (value: T) => void): () => void {
  return host().prefs.subscribe(key, (value) => handler(value as T))
}

/** the in-page settings (View ▸ Theme) write through these */
export function setUiTheme(theme: UiTheme): void {
  host().prefs.set(PREF.theme, theme)
}
export function getUiTheme(): UiTheme {
  return pref<UiTheme>(PREF.theme, 'system')
}
export function setDocTheme(theme: DocTheme): void {
  host().prefs.set(PREF.docTheme, theme)
}
export function getDocTheme(): DocTheme {
  return pref<DocTheme>(PREF.docTheme, 'follow')
}

// ---- documents ----

/**
 * File > Properties' General tab: the size of the document as the host holds it,
 * from the last open or save in this tab. A host document has no folder and no
 * creation time, so the path is the name alone and both times are that open or save.
 */
let fileFacts: (DocFileInfo & { id: string }) | null = null
function rememberFile(id: string, name: string, size: number): void {
  const now = Date.now()
  fileFacts = {
    id,
    path: `/${name}`,
    sizeBytes: size,
    createdMs: fileFacts?.id === id ? fileFacts.createdMs : now,
    modifiedMs: now,
  }
}

/** one-shot URL serving the bytes, as the editor expects of OpenFileResult.dataUrl */
function bytesUrl(bytes: Uint8Array, mime = DOCX_MIME): string {
  const url = URL.createObjectURL(new Blob([bytes as BlobPart], { type: mime }))
  // the editor fetches it once, right away; free it soon after
  setTimeout(() => URL.revokeObjectURL(url), 120_000)
  return url
}

function hashOf(bytes: Uint8Array): string {
  // FNV-1a over the bytes and their length: an identity for the opened bytes, not a security hash
  let h = 0x811c9dc5
  for (let i = 0; i < bytes.length; i++) {
    h ^= bytes[i]
    h = Math.imul(h, 0x01000193)
  }
  return `${(h >>> 0).toString(16)}-${bytes.length}`
}

function isEncryptedOoxml(bytes: Uint8Array): boolean {
  const magic = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]
  if (bytes.length < 8 || magic.some((b, i) => bytes[i] !== b)) return false
  // "EncryptedPackage" in UTF-16LE
  const needle = new Uint8Array([...'EncryptedPackage'].flatMap((c) => [c.charCodeAt(0), 0]))
  outer: for (let i = 0; i <= bytes.length - needle.length; i++) {
    for (let j = 0; j < needle.length; j++) if (bytes[i + j] !== needle[j]) continue outer
    return true
  }
  return false
}

function withDocxExtension(name: string): string {
  return name.replace(/\.(odt|ott|hwpx?|doc|dot|pdf)$/i, '.docx')
}

/** a picked or hosted file as the editor opens it: legacy formats converted to .docx first */
async function toOpenResult(
  doc: HostDocument,
  extra: Partial<OpenFileResult> = {},
): Promise<OpenDocxResult> {
  const kind = docImportKindForPath(doc.name)
  if (kind === 'pdf') {
    // a PDF opens in the PDF editor and stays a PDF (Edit in Word converts it)
    openPdfView(doc, pdfViewDeps)
    return null
  }
  if (kind) {
    let docx: Uint8Array
    try {
      docx = await convertLegacy(kind, doc.bytes)
    } catch (error) {
      window.alert(importFailureMessage(doc.name, error))
      return null
    }
    // the converted document is new: no file holds it until the user saves
    return {
      path: '',
      name: withDocxExtension(doc.name),
      dataUrl: bytesUrl(docx),
      hash: hashOf(docx),
      unsaved: true,
      ...extra,
    }
  }
  if (isEncryptedOoxml(doc.bytes)) {
    window.alert(
      `${doc.name} is password protected. Password-protected documents cannot be opened in the browser.`,
    )
    return null
  }
  rememberRecent(doc.id)
  rememberFile(doc.id, doc.name, doc.bytes.length)
  const draft = await host()
    .drafts.get(doc.id)
    .catch(() => null)
  if (draft) {
    return {
      path: doc.id,
      name: doc.name,
      dataUrl: bytesUrl(draft.bytes),
      hash: hashOf(doc.bytes),
      recovered: true,
      ...extra,
    }
  }
  return {
    path: doc.id,
    name: doc.name,
    dataUrl: bytesUrl(doc.bytes),
    hash: hashOf(doc.bytes),
    ...extra,
  }
}

const PPTX_MIME = 'application/vnd.openxmlformats-officedocument.presentationml.presentation'
const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'

const pdfViewDeps = {
  host,
  theme: () => getUiTheme(),
  watchTheme: (listener: (theme: string) => void) => watchPref<string>(PREF.theme, listener),
  async openAsWord(name: string, pdf: Uint8Array): Promise<void> {
    let docx: Uint8Array
    try {
      docx = await convertLegacy('pdf', pdf)
    } catch (error) {
      window.alert(importFailureMessage(name, error))
      return
    }
    openDocx.emit({
      path: '',
      name: withDocxExtension(name),
      dataUrl: bytesUrl(docx),
      hash: hashOf(docx),
      unsaved: true,
    })
  },
  async exportConverted(name: string, pdf: Uint8Array, format: 'pptx' | 'xlsx'): Promise<void> {
    let bytes: Uint8Array
    try {
      bytes = await convertPdfInWorker(pdf, format)
    } catch (error) {
      window.alert(importFailureMessage(name, error))
      return
    }
    await host().exportFile({
      name: name.replace(/\.pdf$/i, '') + `.${format}`,
      bytes,
      mime: format === 'pptx' ? PPTX_MIME : XLSX_MIME,
    })
  },
}

/** what the user is told when an imported file cannot be converted */
function importFailureMessage(name: string, error: unknown): string {
  if (error instanceof PdfImportError) {
    if (error.code === 'too-large') {
      return t('appPdfImportTooLarge', {
        name,
        max: Math.round(PDF_IMPORT_MAX_BYTES / (1024 * 1024)),
      })
    }
    if (error.code === 'too-many-pages') {
      return t('appPdfImportTooManyPages', { name, max: PDF_IMPORT_MAX_PAGES })
    }
    if (error.code === 'password-required') return t('appPdfImportPassword', { name })
    return t('appPdfImportFailed', { name })
  }
  if (error instanceof LegacyImportError && error.code === 'too-large') {
    return t('appImportTooLarge', {
      name,
      max: Math.round(LEGACY_IMPORT_MAX_BYTES / (1024 * 1024)),
    })
  }
  return `${name}: this file could not be read.`
}

async function convertLegacy(
  kind: NonNullable<ReturnType<typeof docImportKindForPath>>,
  bytes: Uint8Array,
) {
  // untrusted files: each conversion runs in a worker of its own
  if (kind !== 'pdf') return convertLegacyToDocxInWorker(kind, bytes)
  setImportProgress({ done: 0, total: 1 })
  try {
    return await convertPdfToDocxInWorker(bytes, undefined, undefined, setImportProgress)
  } finally {
    setImportProgress(null)
  }
}

const known = new Map<string, string>()
function rememberRecent(id: string): void {
  if (!id) return
  const recent = pref<string[]>(PREF.recent, []).filter((p) => p !== id)
  host().prefs.set(PREF.recent, [id, ...recent].slice(0, 10))
}

async function pickDoc(
  accept: readonly string[],
  description: string,
): Promise<HostDocument | null> {
  try {
    const doc = await host().pickDocument({ accept, description })
    if (doc) known.set(doc.id, doc.name)
    return doc
  } catch {
    return null
  }
}

function toBytes(data: ArrayBuffer | Uint8Array): Uint8Array {
  return data instanceof Uint8Array ? data : new Uint8Array(data)
}

/** a file from an <input type=file>, for pickers whose result is not a document */
function pickLocalFile(accept: readonly string[]): Promise<File | null> {
  return new Promise((resolve) => {
    const input = document.createElement('input')
    input.type = 'file'
    input.accept = accept.join(',')
    input.style.display = 'none'
    let settled = false
    const done = (file: File | null) => {
      if (settled) return
      settled = true
      input.remove()
      resolve(file)
    }
    input.addEventListener('change', () => done(input.files?.[0] ?? null))
    input.addEventListener('cancel', () => done(null))
    document.body.appendChild(input)
    input.click()
  })
}

async function exportBytes(
  name: string,
  bytes: Uint8Array | Blob,
  mime: string,
): Promise<{ ok: boolean; path?: string; error?: string }> {
  const result = await host().exportFile({ name, bytes, mime })
  return result.ok
    ? { ok: true, path: result.name }
    : { ok: false, ...(result.canceled ? {} : { error: result.error ?? 'Export failed' }) }
}

async function srcBytes(src: string): Promise<{ bytes: Uint8Array; mime: string } | null> {
  try {
    const response = await fetch(src)
    const blob = await response.blob()
    return { bytes: new Uint8Array(await blob.arrayBuffer()), mime: blob.type || 'image/png' }
  } catch {
    return null
  }
}

const IMAGE_EXT: Record<string, string> = {
  'image/png': 'png',
  'image/jpeg': 'jpg',
  'image/gif': 'gif',
  'image/webp': 'webp',
  'image/svg+xml': 'svg',
  'image/bmp': 'bmp',
}

/** File ▸ Print and Export ▸ PDF: the browser's print dialog ("Save as PDF" for a file) */
/**
 * Gives every page of the pagination preview a sheet of its own size for the
 * print job (a named @page per paper size), so Save as PDF in the print dialog
 * keeps the document's paper, mixed sizes included. The rules are a
 * constructed style sheet (the page CSP admits no inline <style>); the
 * returned function takes them away again.
 */
function sizePrintedPages(): () => void {
  const pages = Array.from(document.querySelectorAll<HTMLElement>('.pagination-preview .pv-page'))
  if (pages.length === 0 || typeof CSSStyleSheet !== 'function') return () => {}
  const rules = new Map<string, string>()
  for (const page of pages) {
    const width = parseFloat(page.style.width)
    const height = parseFloat(page.style.height)
    if (!(width > 0 && height > 0)) continue
    const name = `pv-sheet-${Math.round(width * 100)}x${Math.round(height * 100)}`
    if (!rules.has(name))
      rules.set(name, `@page ${name} { size: ${width}px ${height}px; margin: 0 }`)
    page.style.setProperty('page', name)
  }
  const first = rules.values().next().value
  // one paper size: the default sheet is enough, and a named page would force a
  // break before whatever follows the last page (a trailing blank sheet)
  if (rules.size <= 1) for (const page of pages) page.style.removeProperty('page')
  const sheet = new CSSStyleSheet()
  sheet.replaceSync(
    [
      ...(rules.size > 1 ? rules.values() : []),
      first ? first.replace(/^@page \S+/, '@page') : '',
    ].join('\n'),
  )
  document.adoptedStyleSheets = [...document.adoptedStyleSheets, sheet]
  return () => {
    document.adoptedStyleSheets = document.adoptedStyleSheets.filter((s) => s !== sheet)
    for (const page of pages) page.style.removeProperty('page')
  }
}

function browserPrint(): Promise<{ ok: boolean; error?: string }> {
  return new Promise((resolve) => {
    let done = false
    const finish = () => {
      if (done) return
      done = true
      window.removeEventListener('afterprint', finish)
      resolve({ ok: true })
    }
    window.addEventListener('afterprint', finish)
    try {
      window.print()
    } catch (error) {
      window.removeEventListener('afterprint', finish)
      resolve({ ok: false, error: String(error) })
      return
    }
    // print() blocks in most browsers; afterprint may not fire in all of them
    setTimeout(finish, 0)
  })
}

// ---- close guard ----

const closeCheckHandlers = new Set<() => void>()
let closeState: { dirty: boolean; autoSave: boolean } = { dirty: false, autoSave: false }

function installCloseGuard(): void {
  window.addEventListener('beforeunload', (event) => {
    for (const handler of closeCheckHandlers) handler()
    if (closeState.dirty) {
      event.preventDefault()
      event.returnValue = ''
    }
  })
}

// ---- the menu's key catalog ----

function menuLabel(key: string | undefined, id: string): string {
  return (key && MENU_STRINGS[key as MenuStringKey]) || id
}

/** every runnable command of the menu bar, filed under its top menu, for Customize Keyboard */
function keyCatalog(): { id: string; label: string; menu: string; path: string }[] {
  const out: { id: string; label: string; menu: string; path: string }[] = []
  const walk = (nodes: readonly MenuNode[], menu: string, trail: string[]) => {
    for (const node of nodes) {
      if (node === '---' || (typeof node === 'object' && ('slot' in node || 'role' in node)))
        continue
      if (typeof node === 'object' && 'submenu' in node) {
        walk(node.items, menu, [...trail, menuLabel(node.submenu, node.submenu)])
        continue
      }
      const cmd = typeof node === 'string' ? node : node.cmd
      const def: CommandDef = COMMANDS[cmd]
      if (def.role || def.planned) continue
      // Repeat's menu key is its greyed-out wording
      const labelKey = cmd === 'repeat' ? 'menuRepeat' : def.menuKey
      const label = menuLabel(typeof node === 'string' ? labelKey : node.label, cmd)
      const id = bindingId(cmd, typeof node === 'string' ? undefined : node.payload)
      out.push({ id, label, menu, path: [...trail, label].join(' \u25B8 ') })
    }
  }
  for (const top of DOCS_MENU) {
    const name = menuLabel(top.label, top.label)
    walk(top.items, name, [name])
  }
  const help = menuLabel('menuHelp', 'Help')
  walk(['shortcuts'], help, [help])
  return out
}

let installed = false

export function installBrowserDesktop(): void {
  if (installed) return
  installed = true
  installCloseGuard()

  const desktop: DesktopApi = {
    getLanguage: async () => 'en',
    getSystemLocale: async () => navigator.language || 'en-US',
    onLanguageChanged: () => () => {},
    getTheme: async () => getUiTheme(),
    onThemeChanged: (handler) => watchPref<UiTheme>(PREF.theme, handler),
    getDocumentTheme: async () => getDocTheme(),
    onDocumentThemeChanged: (handler) => watchPref<DocTheme>(PREF.docTheme, handler),
    getMeasurementUnit: async () => measurementUnitState(pref(PREF.unit, null)),
    setMeasurementUnit: async (unit) => {
      host().prefs.set(PREF.unit, unit)
      return measurementUnitState(unit)
    },
    onMeasurementUnitChanged: (handler) =>
      watchPref(PREF.unit, (unit) => handler(measurementUnitState(unit))),
    getAutoSaveDefault: async () =>
      pref<AutoSaveDefault>(PREF.autoSave, { on: false, updatedAt: 0 }),
    onAutoSaveDefaultChanged: (handler) => watchPref<AutoSaveDefault>(PREF.autoSave, handler),
    getAuthorName: () => host().userName(),
    onAuthorNameChanged: () => () => {},

    openDocx: async () => {
      const doc = await pickDoc(OPEN_ACCEPT, 'Word documents')
      return doc ? toOpenResult(doc) : null
    },
    openDocxPath: async () => null,
    confirmDocumentReplace: async () => true,
    openDocxDecrypt: async () => ({ ok: false, reason: 'unsupported' }),
    convertAltChunkHtml: async (html) => {
      const { altChunkHtmlToDocx } = await import('./alt-chunk-html')
      return altChunkHtmlToDocx(html).catch(() => null)
    },
    setDocPassword: async () => ({ ok: false }),
    docPasswordIntentRevision: async () => 0,
    discardDocPasswordIntents: async () => ({ ok: true }),
    consumePendingOpenDocx: async () => {
      const draftKey = new URLSearchParams(location.search).get('draft')
      if (draftKey) {
        const draft = await host()
          .drafts.get(draftKey)
          .catch(() => null)
        await host()
          .drafts.delete(draftKey)
          .catch(() => {})
        if (draft) {
          return {
            path: '',
            name: draft.name,
            dataUrl: bytesUrl(draft.bytes),
            hash: hashOf(draft.bytes),
            unsaved: true,
          }
        }
      }
      const doc = await host()
        .initialDocument('docs')
        .catch(() => null)
      if (!doc) return null
      known.set(doc.id, doc.name)
      return toOpenResult(doc)
    },
    consumeNewBlankDoc: async () => false,
    onOpenDocx: (handler) => openDocx.on(handler),
    onRenamedDocx: () => () => {},

    saveDocx: async (path, data, auto) => {
      const bytes = toBytes(data)
      const result = await host().saveDocument({
        id: path || null,
        name: known.get(path) ?? basename(path || 'Document.docx'),
        bytes,
        mime: DOCX_MIME,
        mode: auto ? 'auto' : 'save',
      })
      if (!result.ok) return { ok: false, error: result.canceled ? undefined : result.error }
      known.set(result.id, result.name)
      rememberFile(result.id, result.name, bytes.length)
      await host()
        .drafts.delete(path)
        .catch(() => {})
      return { ok: true }
    },
    writeRecoveryCopy: async (path, data) => {
      await host()
        .drafts.put(path || 'untitled-docs', {
          name: known.get(path) ?? basename(path || 'Document.docx'),
          bytes: toBytes(data),
        })
        .catch(() => {})
      return { ok: true }
    },
    saveDocxAs: async (defaultName, data) => {
      const name = /\.docx$/i.test(defaultName)
        ? defaultName
        : `${defaultName.replace(/\.[^.]*$/, '')}.docx`
      const result = await host().saveDocument({
        id: null,
        name,
        bytes: toBytes(data),
        mime: DOCX_MIME,
        mode: 'saveAs',
      })
      if (!result.ok) return { ok: false, error: result.canceled ? undefined : result.error }
      known.set(result.id, result.name)
      rememberRecent(result.id)
      return { ok: true, path: result.id }
    },
    saveDocxNew: async (defaultName, data) => {
      const name = /\.docx$/i.test(defaultName) ? defaultName : `${defaultName}.docx`
      const result = await host().saveDocument({
        id: null,
        name,
        bytes: toBytes(data),
        mime: DOCX_MIME,
        mode: 'save',
      })
      if (!result.ok) return { ok: false, error: result.canceled ? undefined : result.error }
      known.set(result.id, result.name)
      rememberRecent(result.id)
      return { ok: true, path: result.id }
    },
    getRecentFiles: async () => [],

    spellAddWord: async () => false,
    spellIgnoreWord: async () => false,
    spellResetIgnored: async () => {},
    spellReplace: async () => {},
    spellIsMisspelled: () => false,
    spellSuggestions: () => [],
    spellLanguages: async () => ({ active: [], available: [] }),
    spellSetLanguages: async () => ({ active: [], available: [] }),

    saveTemplate: async (defaultName, data) => {
      const name = `${defaultName.replace(/\.[^.]*$/, '')}.dotx`
      return exportBytes(name, toBytes(data), DOTX_MIME)
    },
    openTemplate: async () => {
      const doc = await pickDoc(['.dotx', '.dotm', '.docx'], 'Word templates')
      return doc ? toOpenResult(doc, { path: '', template: true }) : null
    },
    openTemplateDecrypt: async () => ({ ok: false, reason: 'unsupported' }),
    listTemplates: async () => [],
    listThemes: async () => pref<SavedThemeEntry[]>(PREF.themes, []),
    saveTheme: async (defaultName, themeXml) => {
      // the desktop asked through a save dialog in the themes folder; here the
      // gallery is the folder, and the name is asked in the page
      const stem = defaultName.replace(/\.(thmx|xml)$/i, '') || 'Theme'
      const name = await promptName({
        message: t('appThemeSaveName'),
        defaultValue: stem,
        okLabel: t('appSave'),
        cancelLabel: t('appCancel'),
        extension: 'thmx',
      })
      if (!name) return { ok: false }
      // the theme goes by the name it is saved under, as a theme Word saves does
      const { buildThmx, readThemeFileXml } = await import('@genoffice/docx-engine')
      const xml = (await readThemeFileXml(await buildThmx(themeXml, name))) ?? themeXml
      const themes = pref<SavedThemeEntry[]>(PREF.themes, []).filter((t) => t.name !== name)
      host().prefs.set(PREF.themes, [...themes, { name, xml }])
      return { ok: true, path: name }
    },
    deleteTheme: async (name) => {
      const themes = pref<SavedThemeEntry[]>(PREF.themes, [])
      host().prefs.set(
        PREF.themes,
        themes.filter((t) => t.name !== name),
      )
      return themes.some((t) => t.name === name)
    },
    pickTheme: async () => {
      const file = await pickLocalFile(['.thmx', '.xml'])
      if (!file) return null
      const name = file.name.replace(/\.(thmx|xml)$/i, '')
      try {
        if (/\.xml$/i.test(file.name)) return { name, xml: await file.text() }
        const bytes = new Uint8Array(await file.arrayBuffer())
        await assertZipInflatesWithinLimits(bytes)
        const zip = await JSZip.loadAsync(bytes)
        const part = zip.file('theme/theme/theme1.xml') ?? zip.file(/theme\d*\.xml$/)[0]
        return { name, xml: part ? await part.async('string') : null }
      } catch {
        return { name, xml: null }
      }
    },

    pickImage: async () => {
      const file = await pickLocalFile(['.png', '.jpg', '.jpeg', '.gif'])
      if (!file) return null
      const mime = (
        /\.png$/i.test(file.name)
          ? 'image/png'
          : /\.gif$/i.test(file.name)
            ? 'image/gif'
            : 'image/jpeg'
      ) as PickImageResult['mime']
      return {
        base64: bytesToBase64(new Uint8Array(await file.arrayBuffer())),
        mime,
        name: file.name,
        path: file.name,
        url: '',
      }
    },
    pickDocx: async () => {
      const doc = await pickDoc(['.docx', '.docm', '.dotx'], 'Word documents')
      if (!doc) return null
      if (isEncryptedOoxml(doc.bytes)) return { needsPassword: true }
      return { name: doc.name, path: doc.id, dataUrl: bytesUrl(doc.bytes) }
    },
    pickLinkFile: async () => null,
    readLinkSource: async () => ({ ok: false, reason: 'missing' }),
    openLinkSource: async () => false,
    organizerOpen: async () => {
      const doc = await pickDoc(['.docx', '.dotx'], 'Word documents')
      if (!doc) return null
      if (isEncryptedOoxml(doc.bytes)) return { needsPassword: true }
      return { name: doc.name, path: doc.id, dataUrl: bytesUrl(doc.bytes) }
    },
    organizerSave: async (path, data) => {
      const result = await host().saveDocument({
        id: path,
        name: known.get(path) ?? basename(path),
        bytes: toBytes(data),
        mime: DOCX_MIME,
        mode: 'save',
      })
      return result.ok
        ? { ok: true }
        : { ok: false, error: result.canceled ? undefined : result.error }
    },
    openResultTab: async (data) => {
      // a compare / combine result opens in a new tab as an unsaved document
      const key = `result-${Date.now().toString(36)}-${Math.random().toString(36).slice(2)}`
      await host().drafts.put(key, { name: 'Document.docx', bytes: toBytes(data) })
      const url = new URL(location.href)
      url.searchParams.set('draft', key)
      url.searchParams.delete('document')
      url.searchParams.delete('objectId')
      window.open(url.href, '_blank', 'noopener')
    },
    renameDoc: async () => ({ ok: false, error: 'failed' }),
    moveDoc: async () => null,
    fileInfo: async () => {
      if (!fileFacts) return null
      const { id: _id, ...info } = fileFacts
      return info
    },
    pickMergeDataSource: async (): Promise<MergeDataSourceResponse> => {
      const file = await pickLocalFile(['.xlsx', '.csv'])
      if (!file) return null
      try {
        return {
          ok: true,
          source: await readMergeDataSource(file.name, new Uint8Array(await file.arrayBuffer())),
        }
      } catch (error) {
        return { ok: false, error: error instanceof Error ? error.message : String(error) }
      }
    },
    writeMergeOutput: async ({ mode, files }) => {
      if (files.length === 0) return { ok: false, error: 'Nothing to write' }
      if (mode === 'perRecord' && files.length > 1) {
        const zip = new JSZip()
        for (const file of files) zip.file(file.name, file.data)
        const blob = await zip.generateAsync({ type: 'uint8array' })
        const result = await exportBytes('Merged documents.zip', blob, 'application/zip')
        return result.ok
          ? { ok: true, path: result.path, count: files.length }
          : { ok: false, canceled: !result.error, error: result.error }
      }
      const file = files[0]
      const result = await exportBytes(file.name, toBytes(file.data), DOCX_MIME)
      return result.ok
        ? { ok: true, path: result.path, count: 1 }
        : { ok: false, canceled: !result.error, error: result.error }
    },
    fontMetrics: async () => null,
    fontAliases: async () => ({}),

    print: () => browserPrint(),
    printsWholePreview: true,
    displayName: (path) => known.get(path),
    exportPdf: async (defaultName) => {
      const name = `${defaultName.replace(/\.[^.]*$/, '') || 'Document'}.pdf`
      const restore = sizePrintedPages()
      try {
        // under the end-to-end suite the browser's own PDF printer stands in for the dialog
        const saved = await printPdfForTests(name)
        if (saved !== undefined) return saved ? { ok: true, path: saved } : { ok: false }
        const result = await browserPrint()
        return result.ok ? { ok: true, path: 'PDF' } : result
      } finally {
        restore()
      }
    },
    exportHtml: (defaultName, html) =>
      exportBytes(
        `${defaultName.replace(/\.[^.]*$/, '')}.html`,
        new TextEncoder().encode(html),
        'text/html',
      ),
    exportMarkdown: async (defaultName, markdown, images) => {
      const name = `${defaultName.replace(/\.[^.]*$/, '')}.md`
      if (images.length === 0) {
        return exportBytes(name, new TextEncoder().encode(markdown), 'text/markdown')
      }
      // a Markdown file and its pictures go out together as one zip
      const zip = new JSZip()
      const media = `${defaultName.replace(/\.[^.]*$/, '')}_media`
      zip.file(name, markdown.split(MARKDOWN_MEDIA_DIR_TOKEN).join(media))
      let dropped = 0
      for (const image of images) {
        const data = await srcBytes(image.src)
        if (data) zip.file(`${media}/${image.name}`, data.bytes)
        else dropped++
      }
      const bytes = await zip.generateAsync({ type: 'uint8array' })
      const result = await exportBytes(name.replace(/\.md$/, '.zip'), bytes, 'application/zip')
      return { ...result, ...(dropped ? { imagesDropped: dropped } : {}) }
    },
    printPdfBuffer: async () => ({ ok: false, error: 'Not available in the browser' }),
    saveMergedPdf: async () => ({ ok: false, error: 'Not available in the browser' }),
    pickExportImagesTarget: async () => null,
    takeExportPdf: async () => ({ ok: false, error: 'Not available in the browser' }),
    writeExportImage: (_dir, fileName, pngBase64) =>
      exportBytes(fileName, base64ToBytes(pngBase64), 'image/png'),
    saveImageAs: async (src) => {
      const data = await srcBytes(src)
      if (!data) return { ok: false, error: 'The picture could not be read' }
      return exportBytes(`Picture.${IMAGE_EXT[data.mime] ?? 'png'}`, data.bytes, data.mime)
    },
    copyImageToClipboard: async (dataUrl) => {
      try {
        const data = await srcBytes(dataUrl)
        if (!data) return false
        const png =
          data.mime === 'image/png'
            ? new Blob([data.bytes as BlobPart], { type: 'image/png' })
            : await toPng(dataUrl)
        await navigator.clipboard.write([new ClipboardItem({ 'image/png': png })])
        return true
      } catch {
        return false
      }
    },
    openNewTab: async () => {
      const url = new URL(location.href)
      url.searchParams.delete('document')
      url.searchParams.delete('objectId')
      url.searchParams.delete('draft')
      window.open(url.href, '_blank', 'noopener')
    },

    onMenuCommand: (handler) =>
      menuCommands.on(({ command, payload }) => handler(command, payload)),
    onPastePlain: (handler) => pastePlain.on(handler),
    onCloseCheck: (handler) => {
      closeCheckHandlers.add(handler)
      return () => closeCheckHandlers.delete(handler)
    },
    reportCloseCheck: (state) => {
      closeState = { dirty: state.dirty && !state.autoSave, autoSave: state.autoSave }
    },
    onCloseSaveRequest: () => () => {},
    reportCloseSaveResult: () => {},
    reportCommandState: (state) => {
      lastCommandState = state
      commandStates.emit(state)
    },
    keyCatalog: async () => keyCatalog(),
    getKeyOverrides: async () => pref<KeyOverrides>(PREF.keyOverrides, {}),
    setKeyOverrides: async (overrides) => {
      host().prefs.set(PREF.keyOverrides, overrides)
      return overrides
    },
    onKeyOverridesChanged: (handler) => watchPref<KeyOverrides>(PREF.keyOverrides, handler),
  }

  window.desktop = desktop
}

async function toPng(src: string): Promise<Blob> {
  const image = new Image()
  image.src = src
  await image.decode()
  const canvas = document.createElement('canvas')
  canvas.width = image.naturalWidth
  canvas.height = image.naturalHeight
  canvas.getContext('2d')?.drawImage(image, 0, 0)
  return new Promise((resolve, reject) =>
    canvas.toBlob((blob) => (blob ? resolve(blob) : reject(new Error('png'))), 'image/png'),
  )
}

/** a file dropped on the window opens like File ▸ Open */
export async function openDroppedFile(file: File): Promise<void> {
  const doc: HostDocument = {
    id: '',
    name: file.name,
    bytes: new Uint8Array(await file.arrayBuffer()),
  }
  const result = await toOpenResult(doc, { path: '', unsaved: true })
  if (result) openDocx.emit(result)
}
