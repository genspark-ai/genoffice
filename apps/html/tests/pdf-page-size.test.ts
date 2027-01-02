import { readFile } from 'node:fs/promises'
import { fileURLToPath } from 'node:url'
import { describe, expect, it } from 'vitest'

// html-main.ts imports electron and cannot be loaded in this jsdom suite (see
// print-request.test.ts), so the PDF options are pinned by reading the source.
const MAIN = '../src/main/html-main.ts'

describe('HTML PDF export page size', () => {
  it('passes the document page size on to printToPDF, with A4 as the default', async () => {
    const main = await readFile(fileURLToPath(new URL(MAIN, import.meta.url)), 'utf8')
    const options = main.match(
      /async function renderPrintPdf\([\s\S]*?printToPDF\(\{\n([\s\S]*?)\n {4}\}\)/,
    )?.[1]
    expect(options, 'the printToPDF call of renderPrintPdf').toBeDefined()
    // Without preferCSSPageSize Chromium centers a `@page { size: 105mm 50mm }`
    // layout on an A4 sheet instead of writing a 105 x 50 mm page.
    expect(options).toMatch(/^ *preferCSSPageSize: true,$/m)
    expect(options).toMatch(/^ *pageSize: 'A4',$/m)
  })
})
