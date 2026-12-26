import { BrowserWindow } from 'electron'
import { mkdtemp, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { MAX_BOARD_BYTES, MAX_PAGES } from '../shared/board'
import { pdfPageHtml, type PdfSheet } from '../shared/pdf-page'

const MAX_SIDE = 4096

const validSide = (value: unknown): value is number =>
  Number.isSafeInteger(value) && (value as number) > 0 && (value as number) <= MAX_SIDE

function validSheets(value: unknown): PdfSheet[] {
  if (!Array.isArray(value) || !value.length || value.length > MAX_PAGES) {
    throw new Error('Invalid whiteboard export.')
  }
  let bytes = 0
  return value.map((sheet: Partial<PdfSheet> | null) => {
    const svg = sheet?.svg
    if (typeof svg !== 'string' || !svg.startsWith('<svg')) {
      throw new Error('Invalid whiteboard export.')
    }
    bytes += svg.length
    if (bytes > MAX_BOARD_BYTES * 2) throw new Error('Invalid whiteboard export.')
    if (!validSide(sheet?.width) || !validSide(sheet?.height)) {
      throw new Error('Invalid whiteboard export size.')
    }
    return { svg, width: sheet.width, height: sheet.height }
  })
}

/** A PDF with one sheet for each picture. */
export async function boardPdf(pictures: unknown): Promise<Buffer> {
  const sheets = validSheets(pictures)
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
    await writeFile(page, pdfPageHtml(sheets), 'utf8')
    await window.loadFile(page)
    return await contents.printToPDF({
      preferCSSPageSize: true,
      printBackground: true,
      margins: { top: 0, bottom: 0, left: 0, right: 0 },
      pageRanges: `1-${sheets.length}`,
    })
  } finally {
    window.destroy()
    await rm(dir, { recursive: true, force: true })
  }
}
