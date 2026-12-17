import type { HostDocument, OfficeHost } from '@genoffice/host'
import { serveFrameHost } from '@genoffice/host/frame'
import {
  PDF_CLOSE_MESSAGE,
  PDF_CONVERT_MESSAGE,
  PDF_THEME_MESSAGE,
  type PdfConvertMessage,
} from '@genoffice/pdf/embed'

/**
 * Word opens a PDF in the PDF editor (apps/pdf, built into Docs' dist/pdf),
 * framed over the whole window: the PDF stays a PDF, is edited and saved as
 * one, and is a Word document only when the user asks (Edit in Word).
 *
 * The frame has no host of its own. Its file operations come back here
 * (serveFrameHost) and run on Word's host, so a PDF saves where Word's
 * documents do. Its own requests (close, convert) arrive as messages from it;
 * nothing from another window is listened to.
 */

export interface PdfViewDeps {
  host(): OfficeHost
  /** the UI theme now ('light' | 'dark' | 'system') */
  theme(): string
  /** follow theme changes; returns the unsubscribe */
  watchTheme(listener: (theme: string) => void): () => void
  /** Edit in Word: convert the PDF and open the .docx in Word */
  openAsWord(name: string, pdf: Uint8Array): Promise<void>
  /** Convert to PowerPoint / Excel: the file leaves as an export */
  exportConverted(name: string, pdf: Uint8Array, format: 'pptx' | 'xlsx'): Promise<void>
}

interface OpenView {
  overlay: HTMLDivElement
  stop(): void
}

let current: OpenView | null = null

/** the frame's address: the editor next to Word's page, told the host kind and theme */
export function pdfFrameUrl(hostKind: string, theme: string, base = document.baseURI): string {
  const url = new URL('pdf/index.html', base)
  url.searchParams.set('host', hostKind)
  url.searchParams.set('theme', theme)
  return url.href
}

/** is a PDF open over Word now? */
export function pdfViewOpen(): boolean {
  return current !== null
}

/** close the PDF view (its document was saved by the editor, or the user closed it) */
export function closePdfView(): void {
  const view = current
  current = null
  if (!view) return
  view.stop()
  view.overlay.remove()
}

/**
 * The tab is titled after the PDF while it is open. Word keeps titling the tab
 * after its own document (an effect in App), so what it sets meanwhile is
 * kept aside and put back when the PDF closes.
 */
function holdTitle(name: string): () => void {
  let wordTitle = document.title
  document.title = name
  const observer = new MutationObserver(() => {
    if (document.title === name) return
    wordTitle = document.title
    document.title = name
  })
  observer.observe(document.head, { subtree: true, childList: true, characterData: true })
  return () => {
    observer.disconnect()
    document.title = wordTitle
  }
}

export function openPdfView(doc: HostDocument, deps: PdfViewDeps): void {
  closePdfView()
  const host = deps.host()
  const overlay = document.createElement('div')
  overlay.className = 'pdf-view'
  const frame = document.createElement('iframe')
  frame.className = 'pdf-view-frame'
  frame.title = doc.name
  frame.src = pdfFrameUrl(host.kind, deps.theme())
  overlay.appendChild(frame)

  const frameWindow = () => frame.contentWindow
  // the frame's host: Word's, except that its document is this PDF
  const stopServing = serveFrameHost(frameWindow, () => ({
    kind: host.kind,
    initialDocument: async () => doc,
    pickDocument: (options) => host.pickDocument(options),
    saveDocument: (request) => host.saveDocument(request),
    exportFile: (request) => host.exportFile(request),
    userName: () => host.userName(),
    prefs: host.prefs,
    drafts: host.drafts,
  }))

  const onMessage = (event: MessageEvent) => {
    if (event.source !== frameWindow() || event.origin !== window.location.origin) return
    const data = event.data as { type?: unknown } | null
    if (data?.type === PDF_CLOSE_MESSAGE) {
      if (current?.overlay === overlay) closePdfView()
      return
    }
    if (data?.type === PDF_CONVERT_MESSAGE) {
      const message = data as PdfConvertMessage
      if (!(message.bytes instanceof Uint8Array) || typeof message.name !== 'string') return
      if (message.format === 'docx') {
        // the editor saved the PDF before sending it: Word takes over, showing
        // its own progress while the conversion runs
        if (current?.overlay === overlay) closePdfView()
        void deps.openAsWord(message.name, message.bytes)
      } else if (message.format === 'pptx' || message.format === 'xlsx') {
        void deps.exportConverted(message.name, message.bytes, message.format)
      }
    }
  }
  window.addEventListener('message', onMessage)
  const stopTheme = deps.watchTheme((theme) =>
    frameWindow()?.postMessage({ type: PDF_THEME_MESSAGE, theme }, window.location.origin),
  )
  const stopTitle = holdTitle(doc.name)

  document.body.appendChild(overlay)
  current = {
    overlay,
    stop: () => {
      stopServing()
      stopTheme()
      window.removeEventListener('message', onMessage)
      stopTitle()
    },
  }
  frame.focus()
}
