/**
 * Starts the PDF back end inside the page, in the order the desktop app's main
 * process and preload ran: the host bridge for saved files, the bundled fonts
 * text edits draw with, the IPC handlers (src/main), the few channels the
 * desktop shell answered, then the preload's window.pdfApi.
 */
import { readFile } from 'node:fs/promises'
import { basename } from 'node:path'
import { getHost } from '@genoffice/host'
import { putFile } from '@genoffice/host/memfs'
import { showMessageBox } from '@genoffice/ui/message-box'
import carlitoRegular from '@genoffice/ui/fonts/Carlito-Regular.ttf?url'
import carlitoBold from '@genoffice/ui/fonts/Carlito-Bold.ttf?url'
import carlitoItalic from '@genoffice/ui/fonts/Carlito-Italic.ttf?url'
import carlitoBoldItalic from '@genoffice/ui/fonts/Carlito-BoldItalic.ttf?url'
import {
  currentPdfPath,
  flushPdfSave,
  openPdfInPage,
  registerPdfIpc,
  setPdfFontsReady,
} from '../main/pdf-main'
import { PDF_CHANNELS, type PdfConvertFormat, type UiTheme } from '../shared/ipc'
import {
  PDF_CONVERT_MESSAGE,
  PDF_THEME_MESSAGE,
  embeddingHostKind,
  postToEmbedder,
} from '../shared/embed'
import { loadAuthorName } from './desktop-utils'
import { ipcMain, webContents } from './electron'
import {
  adoptHostDocument,
  hostNameOf,
  installFileBridge,
  restoreUserData,
  setSaveErrorHandler,
} from './files'

/**
 * Fonts a text edit draws with, at the paths the back end looks for them
 * (src/main/text-edit.ts EDIT_FONT_PATHS, and the system font index): Liberation
 * Sans from PDF.js' standard fonts (pdfjs/ next to the page) and Carlito.
 */
const LIBERATION_DIR = '/usr/share/fonts/truetype/liberation'
const CARLITO_DIR = '/usr/share/fonts/truetype/crosextra'
function bundledFonts(): Array<{ url: string; path: string }> {
  const pdfjsFont = (name: string) => new URL(`pdfjs/standard_fonts/${name}`, document.baseURI).href
  return [
    ...['Regular', 'Bold', 'Italic', 'BoldItalic'].map((style) => ({
      url: pdfjsFont(`LiberationSans-${style}.ttf`),
      path: `${LIBERATION_DIR}/LiberationSans-${style}.ttf`,
    })),
    { url: carlitoRegular, path: `${CARLITO_DIR}/Carlito-Regular.ttf` },
    { url: carlitoBold, path: `${CARLITO_DIR}/Carlito-Bold.ttf` },
    { url: carlitoItalic, path: `${CARLITO_DIR}/Carlito-Italic.ttf` },
    { url: carlitoBoldItalic, path: `${CARLITO_DIR}/Carlito-BoldItalic.ttf` },
  ]
}

async function loadBundledFonts(): Promise<void> {
  await Promise.all(
    bundledFonts().map(async ({ url, path }) => {
      try {
        const response = await fetch(url)
        if (response.ok) putFile(path, new Uint8Array(await response.arrayBuffer()))
      } catch {
        /* that face is missing: text it would draw falls back or is refused */
      }
    }),
  )
}

export const PREF_THEME = 'ui.theme'

/** the theme in the frame's address, until Word says it changed */
function embeddedTheme(): UiTheme | null {
  const theme = new URLSearchParams(window.location.search).get('theme')
  return theme === 'light' || theme === 'dark' || theme === 'system' ? theme : null
}

/** what the desktop shell answered for every editor window */
function registerShellChannels(): void {
  const send = (channel: string, value: unknown) => webContents.fromId(1)?.send(channel, value)
  const embedded = embeddingHostKind() !== null
  let theme: UiTheme = embeddedTheme() ?? getHost().prefs.get<UiTheme>(PREF_THEME, 'system')
  ipcMain.handle(PDF_CHANNELS.getTheme, () => theme)
  if (embedded) {
    window.addEventListener('message', (event: MessageEvent) => {
      if (event.source !== window.parent || event.origin !== window.location.origin) return
      const data = event.data as { type?: string; theme?: unknown } | null
      if (data?.type !== PDF_THEME_MESSAGE) return
      if (data.theme === 'light' || data.theme === 'dark' || data.theme === 'system') {
        theme = data.theme
        send(PDF_CHANNELS.themeChanged, theme)
      }
    })
  } else {
    getHost().prefs.subscribe(PREF_THEME, (value) => {
      theme = (value as UiTheme) ?? 'system'
      send(PDF_CHANNELS.themeChanged, theme)
    })
  }
  // the toolbar's Close and the window's Ctrl+W have no shell to ask
  ipcMain.on('app:chrome-pressed', () => undefined)
}

const CONVERTIBLE: ReadonlySet<PdfConvertFormat> = new Set(['docx', 'pptx', 'xlsx'])

/**
 * Convert ▸ Word / Excel / PowerPoint: Word converts (it has the converter and
 * opens a Word document itself); the file is the PDF as saved, so pending
 * edits are written first.
 */
function registerConvert(): void {
  ipcMain.handle(PDF_CHANNELS.convertOffice, async (event, format: unknown) => {
    if (typeof format !== 'string' || !CONVERTIBLE.has(format as PdfConvertFormat)) return
    if (!embeddingHostKind()) {
      await showMessageBox({
        type: 'info',
        message: 'Open this PDF from Word to convert it.',
        detail: 'Word converts PDFs to Word documents, presentations and workbooks.',
      })
      return
    }
    if (!(await flushPdfSave(event.sender, true))) return
    const path = currentPdfPath()
    if (!path) return
    const bytes = new Uint8Array(await readFile(path))
    postToEmbedder({
      type: PDF_CONVERT_MESSAGE,
      format,
      name: hostNameOf(path) || basename(path),
      bytes,
    })
  })
}

let started: Promise<void> | null = null

export function startPdfBackend(): Promise<void> {
  started ??= (async () => {
    setSaveErrorHandler((message) => {
      void showMessageBox({
        type: 'error',
        message: 'The PDF could not be saved.',
        detail: message,
      })
    })
    installFileBridge()
    restoreUserData()
    // text edits wait for these (the save and edit handlers do), the page does not
    setPdfFontsReady(loadBundledFonts())
    await loadAuthorName()
    registerShellChannels()
    registerPdfIpc()
    registerConvert()
    const initial = await getHost()
      .initialDocument('docs')
      .catch(() => null)
    openPdfInPage(initial ? adoptHostDocument(initial) : null)
    await import('../preload/index')
  })()
  return started
}
