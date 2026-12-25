/**
 * Formatting marks reach headers and footers (genoffice#2809): the strips at
 * the page edges, the ones between pages and the editor an open strip mounts
 * all show them, drawn beside the page so no line moves. In the body, the
 * mark of a paragraph that ends in a line break (an empty one too) sits on
 * that line instead of opening another.
 */
import { test, expect, type Page } from '@playwright/test'
import { mkdtempSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import JSZip from 'jszip'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

const VIDEO_DIR = 'docs-hf-formatting-marks'
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const run = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`
const para = (t: string) => `<w:p>${run(t)}</w:p>`
const TOGGLE = process.platform === 'darwin' ? 'Meta+8' : 'Control+Shift+8'

async function docx(): Promise<Buffer> {
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/><Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/></Types>',
  )
  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`,
  )
  zip.file(
    'word/_rels/document.xml.rels',
    `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId5" Type="${REL}/header" Target="header1.xml"/><Relationship Id="rId6" Type="${REL}/footer" Target="footer1.xml"/></Relationships>`,
  )
  zip.file(
    'word/header1.xml',
    `<?xml version="1.0" encoding="UTF-8"?><w:hdr ${W}>` +
      `<w:p><w:pPr><w:tabs><w:tab w:val="center" w:pos="4513"/><w:tab w:val="right" w:pos="9026"/></w:tabs></w:pPr>${run('Left one')}<w:r><w:tab/></w:r>${run('Mid two')}<w:r><w:tab/></w:r>${run('Acme\u00a0Corp')}</w:p>` +
      `<w:p>${run('Before the break')}<w:r><w:br/></w:r>${run('after it')}</w:p>` +
      `<w:p/></w:hdr>`,
  )
  zip.file(
    'word/footer1.xml',
    `<?xml version="1.0" encoding="UTF-8"?><w:ftr ${W}><w:p><w:pPr><w:jc w:val="right"/></w:pPr>${run('Footer text here')}</w:p></w:ftr>`,
  )
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8"?><w:document ${W} ${R}><w:body>` +
      para('First page') +
      '<w:p/>' +
      `<w:p>${run('Ends in a break')}<w:r><w:br/></w:r></w:p>` +
      '<w:p><w:pPr><w:jc w:val="center"/></w:pPr></w:p>' +
      `<w:p><w:r><w:br w:type="page"/></w:r></w:p>` +
      para('Second page') +
      '<w:p/>' +
      para('Last') +
      '<w:sectPr><w:headerReference w:type="default" r:id="rId5"/><w:footerReference w:type="default" r:id="rId6"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>' +
      '</w:body></w:document>',
  )
  return zip.generateAsync({ type: 'nodebuffer' })
}

/** every box the page layout rests on */
const geometry = (page: Page) =>
  page.evaluate(() => {
    const box = (el: Element) => {
      const r = el.getBoundingClientRect()
      return [Math.round(r.x), Math.round(r.y), Math.round(r.width), Math.round(r.height)]
    }
    return {
      paras: Array.from(document.querySelectorAll('.editor-scroll .ProseMirror.doc-page > p'), box),
      strips: Array.from(document.querySelectorAll('.editor-scroll .page-hf'), box),
    }
  })

/** per strip near the window: the marks drawn over it in reading order, its dots and its spaces */
const hfMarks = (page: Page) =>
  page.evaluate(() => {
    const svg = document.querySelector<SVGSVGElement>('.doc-fmt-hf')
    if (!svg) return null
    const box = svg.getBoundingClientRect()
    const scale = box.width / 100
    const glyphs = Array.from(svg.querySelectorAll('text'), (t) => ({
      ch: t.textContent ?? '',
      x: box.left + Number(t.getAttribute('x')) * scale,
      y: box.top + Number(t.getAttribute('y')) * scale,
    }))
    const d = svg.querySelector('path')?.getAttribute('d') ?? ''
    const dots = Array.from(d.matchAll(/M(-?[\d.]+) (-?[\d.]+)a([\d.]+)/g), (m) => ({
      x: box.left + (Number(m[1]) + Number(m[3])) * scale,
      y: box.top + Number(m[2]) * scale,
    }))
    const range = document.createRange()
    const strips = Array.from(document.querySelectorAll('.editor-scroll .page-hf'), (strip) => {
      const r = strip.getBoundingClientRect()
      const within = (g: { y: number }) => g.y > r.top && g.y < r.bottom + 1
      let spaces = 0
      const walker = document.createTreeWalker(strip, NodeFilter.SHOW_TEXT)
      for (let t = walker.nextNode() as Text | null; t; t = walker.nextNode() as Text | null) {
        // the stand-in of an empty drawn line is not a space of the document
        if (!t.parentElement?.closest('span, .page-hf-editor')) continue
        for (let i = t.data.indexOf(' '); i !== -1; i = t.data.indexOf(' ', i + 1)) {
          range.setStart(t, i)
          range.setEnd(t, i + 1)
          if (range.getBoundingClientRect().width > 0) spaces += 1
        }
      }
      return {
        marks: glyphs
          .filter(within)
          .sort((a, b) => Math.round((a.y - b.y) / 4) || a.x - b.x)
          .map((g) => g.ch)
          .join(''),
        dots: dots.filter(within).length,
        spaces,
      }
    })
    const stray = glyphs.length - strips.reduce((n, s) => n + s.marks.length, 0)
    return { strips, stray }
  })

// two tabs, a non-breaking space and the paragraph mark; a line break; the mark; an empty paragraph's mark
const HEADER_MARKS = '\u2192\u2192\u00b0\u00b6\u21b5\u00b6\u00b6'

test('formatting marks show in headers and footers and move no line', async () => {
  test.setTimeout(180_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-hfmarks-')))
  const docPath = join(dir, 'hf-marks.docx')
  writeFileSync(docPath, await docx())
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: VIDEO_DIR,
    openFile: docPath,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://docs/')
    const canvas = page.locator('.doc-zoom')
    const first = page.locator('.doc-page p', { hasText: 'First page' })
    await expect(first).toBeVisible({ timeout: 30_000 })
    await expect(page.locator('.editor-scroll .page-hf')).toHaveCount(4)
    const off = await geometry(page)
    expect(await hfMarks(page)).toBeNull()

    await first.click()
    await page.keyboard.press(TOGGLE)
    await expect(canvas).toHaveClass(/\bshow-marks\b/)
    await expect.poll(async () => (await hfMarks(page))?.strips[0].marks).toBe(HEADER_MARKS)
    // the empty paragraphs and the one ending in a break keep their one line
    expect(await geometry(page)).toEqual(off)

    const on = (await hfMarks(page))!
    expect(on.stray).toBe(0)
    expect(on.strips[0]).toEqual({ marks: HEADER_MARKS, dots: 5, spaces: 5 })
    expect(on.strips[1]).toEqual({ marks: '\u00b6', dots: 2, spaces: 2 })
    await page.screenshot({ path: test.info().outputPath('hf-marks.png') })

    // the strips further down get theirs as they scroll in
    const scroller = page.locator('.editor-scroll')
    await scroller.evaluate((el) => (el.scrollTop = el.scrollHeight))
    await expect
      .poll(async () => (await hfMarks(page))!.strips.slice(2))
      .toEqual([
        { marks: HEADER_MARKS, dots: 5, spaces: 5 },
        { marks: '\u00b6', dots: 2, spaces: 2 },
      ])
    await scroller.evaluate((el) => (el.scrollTop = 0))

    // zoomed, the marks stay on their strips
    const zoomTo = async (percent: number) => {
      await page.evaluate((value) => {
        const slider = document.querySelector<HTMLInputElement>('.zoom-slider')!
        Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(
          slider,
          String(value),
        )
        slider.dispatchEvent(new Event('input', { bubbles: true }))
        slider.dispatchEvent(new Event('change', { bubbles: true }))
      }, percent)
      await expect(page.locator('.zoom-value')).toHaveText(`${percent}%`)
    }
    await zoomTo(200)
    await scroller.evaluate((el) => (el.scrollTop = 0))
    await expect
      .poll(async () => {
        const m = (await hfMarks(page))!
        return [m.stray, m.strips[0]]
      })
      .toEqual([0, { marks: HEADER_MARKS, dots: 5, spaces: 5 }])
    await page.screenshot({ path: test.info().outputPath('hf-marks-200.png') })
    await zoomTo(100)
    await scroller.evaluate((el) => (el.scrollTop = 0))

    // the open strip keeps its marks, and a typed space gets its dot
    await page.locator('.editor-scroll .page-hf-header').first().dblclick()
    const editor = page.locator('.page-hf-editor')
    await expect(editor).toBeVisible()
    await expect
      .poll(async () => (await hfMarks(page))!.strips[0])
      .toEqual({ marks: HEADER_MARKS, dots: 5, spaces: 5 })
    await page.keyboard.type(' x')
    await expect
      .poll(async () => (await hfMarks(page))!.strips[0])
      .toMatchObject({ dots: 6, spaces: 6 })
    await page.screenshot({ path: test.info().outputPath('hf-marks-editing.png') })
    await page.keyboard.press('Escape')
    await expect(editor).toHaveCount(0)

    // a strip between pages is inside the page: open, its tabs still get one arrow each
    const inner = page.locator('.editor-scroll .page-gap-hf.page-hf-header')
    await inner.scrollIntoViewIfNeeded()
    await inner.dblclick()
    await expect(editor).toBeVisible()
    await expect
      .poll(async () => (await hfMarks(page))!.strips[2])
      .toEqual({ marks: HEADER_MARKS, dots: 6, spaces: 6 })
    expect(
      await editor
        .locator('.doc-tab')
        .evaluateAll((tabs) => tabs.map((el) => getComputedStyle(el, '::after').content)),
    ).toEqual(['none', 'none'])
    await page.keyboard.press('Escape')
    await expect(editor).toHaveCount(0)

    await first.click()
    await page.keyboard.press(TOGGLE)
    await expect(canvas).not.toHaveClass(/\bshow-marks\b/)
    await expect.poll(async () => await hfMarks(page)).toBeNull()
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    rmSync(dir, { recursive: true, force: true })
  }
})
