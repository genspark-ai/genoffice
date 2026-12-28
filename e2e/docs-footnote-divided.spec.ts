/**
 * A footnote that does not fit goes on at the bottom of the next page. When two marks share
 * a line only the last note is divided: the first one stays whole on the page of the line.
 * Checked on the canvas and in the sheets that print.
 */
import { test, expect, type Page } from '@playwright/test'
import JSZip from 'jszip'
import { mkdtempSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'
import { docxWith } from './docs-objects-fixture'

const VIDEO_DIR = 'docs-footnote-divided'
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const SECT_PR =
  '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>' +
  '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>'

const mark = (id: number) =>
  `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="${id}"/></w:r>`
/** one line of exactly 20pt */
const line = (text: string, marks = '') =>
  '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="400" w:lineRule="exact"/></w:pPr>' +
  `<w:r><w:t>${text}</w:t></w:r>${marks}</w:p>`
const words = (word: string, count: number) =>
  Array.from({ length: count }, (_, i) => `${word}${i + 1}`).join(' ')

async function docxWithNotes(body: string, notes: string[]): Promise<Buffer> {
  const zip = await JSZip.loadAsync(await docxWith(body))
  const add = async (path: string, close: string, xml: string) =>
    zip.file(path, (await zip.file(path)!.async('string')).replace(close, xml + close))
  zip.file(
    'word/footnotes.xml',
    `<?xml version="1.0" encoding="UTF-8"?><w:footnotes ${W}>` +
      '<w:footnote w:type="separator" w:id="0"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>' +
      '<w:footnote w:type="continuationSeparator" w:id="1"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>' +
      notes
        .map(
          (text, i) =>
            `<w:footnote w:id="${i + 2}"><w:p><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> ${text}</w:t></w:r></w:p></w:footnote>`,
        )
        .join('') +
      '</w:footnotes>',
  )
  await add(
    'word/_rels/document.xml.rels',
    '</Relationships>',
    '<Relationship Id="rIdFn" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>',
  )
  await add(
    '[Content_Types].xml',
    '</Types>',
    '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>',
  )
  return zip.generateAsync({ type: 'nodebuffer' })
}

/** per footnote area: its notes, how much taller each row is than its text, and how far the rows run past the area */
const areas = (page: Page, area: string, row: string) =>
  page.evaluate(
    ([area, row]) =>
      Array.from(document.querySelectorAll(area))
        .map((el) => ({ el, rows: Array.from(el.querySelectorAll(row)) }))
        .filter(({ rows }) => rows.length > 0)
        .map(({ el, rows }) => ({
          notes: rows.map((r) => r.querySelector('sup')?.textContent ?? ''),
          spare: rows.map(
            (r) =>
              r.getBoundingClientRect().height - r.lastElementChild!.getBoundingClientRect().height,
          ),
          past:
            rows[rows.length - 1].getBoundingClientRect().bottom -
            el.getBoundingClientRect().bottom,
        })),
    [area, row],
  )

test('two marks on one line: only the last note goes on on the next page', async () => {
  test.setTimeout(120_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-footnote-divided-')))
  const docPath = join(dir, 'divided.docx')
  const fill = (word: string, count: number) =>
    Array.from({ length: count }, (_, i) => line(`${word} ${i + 1}`)).join('')
  const body =
    fill('Before', 24) + line('Both marks', mark(2) + mark(3)) + fill('After', 40) + SECT_PR
  writeFileSync(docPath, await docxWithNotes(body, [words('alpha', 24), words('bravo', 90)]))

  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: VIDEO_DIR,
    openFile: docPath,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://docs/')
    await expect(page.locator('.doc-page p').first()).toBeVisible({ timeout: 30_000 })

    const check = async (area: string, row: string) => {
      await expect
        .poll(async () => (await areas(page, area, row)).map((a) => a.notes), { timeout: 30_000 })
        .toEqual([['1', '2'], ['2']])
      const [first, second] = await areas(page, area, row)
      // the first note is drawn whole, the second loses its last lines to the next page
      expect(Math.abs(first.spare[0])).toBeLessThanOrEqual(1)
      expect(first.spare[1]).toBeLessThan(-10)
      expect(first.past).toBeLessThanOrEqual(1)
      expect(second.past).toBeLessThanOrEqual(1)
    }
    await check('.page-gap-notes, .page-notes', '.page-gap-note, .page-note')
    await page.screenshot({ path: test.info().outputPath('canvas.png') })
    await page.evaluate(() =>
      (window as unknown as { __openPagePreview?: () => void }).__openPagePreview?.(),
    )
    await expect(page.locator('.pv-page')).toHaveCount(3, { timeout: 30_000 })
    await check('.pv-footnotes', '.pv-footnote')
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    rmSync(dir, { recursive: true, force: true })
  }
})
