import { test, expect } from '@playwright/test'
import { mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import JSZip from 'jszip'
import { launchShell, closeAndSaveVideo, screenshotPath, waitForPageWithUrl } from './helpers'

/**
 * Two tables one above the other become one table when the paragraph between
 * them is deleted, as in Word (genoffice#3312): the lower table's rows keep
 * their own cell widths, one undo brings both tables back, and the file saves
 * as a single w:tbl.
 */

interface AidocsEditor {
  commands: { undo: () => boolean; redo: () => boolean }
}
interface AidocsWindow {
  __aidocs?: { editor?: AidocsEditor; save?: () => Promise<unknown> }
}

function tableXml(name: string, rows: number, widths: number[]): string {
  const grid = widths.map((w) => `<w:gridCol w:w="${w}"/>`).join('')
  const body = Array.from(
    { length: rows },
    (_, r) =>
      `<w:tr>${widths
        .map(
          (w, c) =>
            `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${name}${r + 1}${c + 1}</w:t></w:r></w:p></w:tc>`,
        )
        .join('')}</w:tr>`,
  ).join('')
  const line = (side: string) => `<w:${side} w:val="single" w:sz="4" w:space="0" w:color="auto"/>`
  const borders = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(line).join('')
  return `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders>${borders}</w:tblBorders></w:tblPr><w:tblGrid>${grid}</w:tblGrid>${body}</w:tbl>`
}

async function twoTablesDocx(): Promise<Buffer> {
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
  )
  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
  )
  const text = (value: string) => `<w:p><w:r><w:t>${value}</w:t></w:r></w:p>`
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${text('Before')}${tableXml('a', 2, [2400, 2400])}${text('Between')}${tableXml('b', 2, [1600, 1600, 1600])}${text('After')}</w:body></w:document>`,
  )
  return zip.generateAsync({ type: 'nodebuffer' })
}

async function documentXml(path: string): Promise<string> {
  const zip = await JSZip.loadAsync(readFileSync(path))
  return zip.file('word/document.xml')!.async('string')
}

test.describe('docs join tables', () => {
  let dir: string
  let docPath: string

  test.beforeEach(async () => {
    dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-table-join-')))
    docPath = join(dir, 'two-tables.docx')
    writeFileSync(docPath, await twoTablesDocx())
  })

  test.afterEach(() => {
    rmSync(dir, { recursive: true, force: true })
  })

  test('deleting the paragraph between two tables makes them one table, undo restores both, the file saves one table', async () => {
    test.setTimeout(180_000)
    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'docs-table-join',
      openFile: docPath,
    })
    const { app } = launched
    try {
      const editorPage = await waitForPageWithUrl(app, '://docs/')
      await editorPage.waitForFunction(
        () => Boolean((window as unknown as AidocsWindow).__aidocs?.editor),
        undefined,
        { timeout: 30_000 },
      )
      const tables = editorPage.locator('.doc-page .doc-table')
      await expect(tables).toHaveCount(2)

      // empty the paragraph, then Delete once more in the empty paragraph
      await editorPage.locator('.doc-page p', { hasText: 'Between' }).dblclick()
      await editorPage.keyboard.press('Delete')
      await expect(editorPage.locator('.doc-page p', { hasText: 'Between' })).toHaveCount(0)
      await expect(tables).toHaveCount(2)
      await editorPage.keyboard.press('Delete')
      await expect(tables).toHaveCount(1)
      await expect(tables.first().locator('tr')).toHaveCount(4)
      await expect(tables.first().locator('tr').nth(2).locator('td, th').first()).toHaveText('b11')
      await editorPage.screenshot({ path: screenshotPath('docs-table-join-joined') })

      await editorPage.evaluate(() =>
        (window as unknown as AidocsWindow).__aidocs!.editor!.commands.undo(),
      )
      await expect(tables).toHaveCount(2)
      await editorPage.evaluate(() =>
        (window as unknown as AidocsWindow).__aidocs!.editor!.commands.redo(),
      )
      await expect(tables).toHaveCount(1)

      expect(
        await editorPage.evaluate(() => (window as unknown as AidocsWindow).__aidocs!.save!()),
      ).toBe(true)
      await expect
        .poll(async () => (await documentXml(docPath)).match(/<w:tbl>/g)?.length, {
          timeout: 15_000,
        })
        .toBe(1)
      const xml = await documentXml(docPath)
      expect(xml.match(/<w:tr[ >]/g)).toHaveLength(4)
      // column edges of both layouts: 1600 | 2400 | 3200 | 4800
      expect(xml.match(/<w:gridCol /g)).toHaveLength(4)
      const cellWidths = [...xml.matchAll(/<w:tcW w:w="(\d+)"/g)].map((m) =>
        Math.round(Number(m[1]) / 100),
      )
      expect(cellWidths).toEqual([24, 24, 24, 24, 16, 16, 16, 16, 16, 16])
    } finally {
      await closeAndSaveVideo(launched, 'docs-table-join')
    }
  })
})
