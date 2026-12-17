import { BrowserWindow } from 'electron'
import { mkdtemp, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { MAX_BOARD_BYTES } from '../shared/board'
import { pdfPageHtml } from '../shared/pdf-page'

const MAX_SIDE = 4096

export async function boardPdf(svg: unknown, width: unknown, height: unknown): Promise<Buffer> {
  const validSide = (value: unknown): value is number =>
    Number.isSafeInteger(value) && (value as number) > 0 && (value as number) <= MAX_SIDE
  if (typeof svg !== 'string' || !svg.startsWith('<svg') || svg.length > MAX_BOARD_BYTES * 2) {
    throw new Error('Invalid whiteboard export.')
  }
  if (!validSide(width) || !validSide(height)) throw new Error('Invalid whiteboard export size.')
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-pdf-'))
  const window = new BrowserWindow({
    show: false,
    webPreferences: { sandbox: true, javascript: false },
  })
  const contents = window.webContents
  // Only the page written below is ever shown: markup smuggled in after the SVG cannot move it.
  contents.on('will-navigate', (event) => event.preventDefault())
  contents.on('will-frame-navigate', (event) => event.preventDefault())
  contents.on('will-redirect', (event) => event.preventDefault())
  contents.setWindowOpenHandler(() => ({ action: 'deny' }))
  try {
    const page = join(dir, 'board.html')
    await writeFile(page, pdfPageHtml(svg, width, height), 'utf8')
    await window.loadFile(page)
    return await contents.printToPDF({
      preferCSSPageSize: true,
      printBackground: true,
      margins: { top: 0, bottom: 0, left: 0, right: 0 },
      pageRanges: '1',
    })
  } finally {
    window.destroy()
    await rm(dir, { recursive: true, force: true })
  }
}
