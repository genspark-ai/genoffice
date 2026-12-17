import * as electron from '../../src/browser/electron'
import { openPdfInPage } from '../../src/main/pdf-main'

interface FakeView {
  webContents: { id: number }
}

/**
 * Open `path` in a fresh view, the way the page opens its one document. A
 * test mocks the Electron stand-in with a `WebContentsView` class that builds
 * its fake web contents, so each call gets a sender of its own.
 */
export function createPdfView(path: string | null = null): FakeView {
  const View = (electron as unknown as { WebContentsView: new () => FakeView }).WebContentsView
  const view = new View()
  openPdfInPage(path, view.webContents.id)
  return view
}
