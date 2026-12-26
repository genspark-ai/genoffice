/**
 * A document in columns that runs over several pages: every page turns its columns at the
 * page bottom, the band between two pages runs across the whole paper, and no line of the
 * text sits in a page margin or under the band. Checked for two and three equal columns and
 * for two columns of different widths, with text only and with pictures and tables between
 * the paragraphs, at two zoom levels, and after typing a line into a paragraph that is cut
 * between two columns.
 * A table taller than a column runs on row by row at the top of the next one, on the same
 * page and on the next, and stays so at another zoom level.
 * On a 1x display below 100% the rows of a table come out taller than they were laid out:
 * the text below the table stays below it, and the next column still starts at the page top.
 */
import { test, expect, type Page } from '@playwright/test'
import { mkdtempSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'
import { docxWith } from './docs-objects-fixture'

const VIDEO_DIR = 'docs-columns-pagination'
const PAGE =
  '<w:pgSz w:w="12240" w:h="15840"/>' +
  '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>'
const SENTENCE =
  'The quick brown fox jumps over the lazy dog while the five boxing wizards jump quickly; ' +
  'pack my box with five dozen liquor jugs and sphinx of black quartz judge my vow. '
const RUN =
  '<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:sz w:val="22"/></w:rPr>'
const tag = (n: number) => `P${String(n).padStart(3, '0')}`
const SPACING = '<w:pPr><w:spacing w:after="120" w:line="276" w:lineRule="auto"/></w:pPr>'
const paragraphs = (count: number, from = 1) =>
  Array.from(
    { length: count },
    (_, i) =>
      `<w:p>${SPACING}` +
      `<w:r>${RUN}<w:t xml:space="preserve">${tag(from + i)} ${SENTENCE}${SENTENCE}</w:t></w:r></w:p>`,
  ).join('')
const BORDERS = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
  .map((side) => `<w:${side} w:val="single" w:sz="4" w:space="0" w:color="000000"/>`)
  .join('')
/** a table of two columns, as wide as the narrow column (2 in) */
const table = (name: string, rows: number) =>
  `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblLayout w:type="fixed"/>` +
  `<w:tblBorders>${BORDERS}</w:tblBorders></w:tblPr>` +
  `<w:tblGrid><w:gridCol w:w="1440"/><w:gridCol w:w="1440"/></w:tblGrid>` +
  Array.from(
    { length: rows },
    (_, r) =>
      `<w:tr>` +
      ['a', 'b']
        .map(
          (cell) =>
            `<w:tc><w:tcPr><w:tcW w:w="1440" w:type="dxa"/></w:tcPr><w:p>${SPACING}` +
            `<w:r>${RUN}<w:t>${name} r${r + 1} ${cell}</w:t></w:r></w:p></w:tc>`,
        )
        .join('') +
      `</w:tr>`,
  ).join('') +
  `</w:tbl>`
/** a paragraph holding one picture in the line, size in inches */
const picture = (id: number, width: number, height: number) => {
  const size = `cx="${Math.round(width * 914400)}" cy="${Math.round(height * 914400)}"`
  return (
    `<w:p>${SPACING}<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">` +
    `<wp:extent ${size}/><wp:effectExtent l="0" t="0" r="0" b="0"/>` +
    `<wp:docPr id="${id}" name="Picture ${id}"/>` +
    `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
    `<pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="Picture ${id}"/><pic:cNvPicPr/></pic:nvPicPr>` +
    `<pic:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
    `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext ${size}/></a:xfrm>` +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>` +
    `</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`
  )
}
/** paragraphs with three pictures and two tables between them, each narrow enough for either column */
const paragraphsPicturesAndTables = () =>
  paragraphs(5) +
  picture(1, 1.6, 1.2) +
  paragraphs(4, 6) +
  table('T1', 6) +
  paragraphs(8, 10) +
  picture(2, 1.8, 2.4) +
  paragraphs(6, 18) +
  table('T2', 12) +
  paragraphs(10, 24) +
  picture(3, 1.5, 1.5) +
  paragraphs(14, 34)

const UNEQUAL =
  '<w:cols w:num="2" w:equalWidth="0"><w:col w:w="2880" w:space="720"/><w:col w:w="5760"/></w:cols>'
const LAYOUTS: Array<{ name: string; cols: string; body: string; columns: number }> = [
  {
    name: 'two equal columns',
    cols: '<w:cols w:num="2" w:space="720"/>',
    body: paragraphs(60),
    columns: 2,
  },
  {
    name: 'three equal columns',
    cols: '<w:cols w:num="3" w:space="360"/>',
    body: paragraphs(80),
    columns: 3,
  },
  {
    // the column after the table starts at the page top at every zoom
    name: 'two equal columns with a table of twenty rows',
    cols: '<w:cols w:num="2" w:space="720"/>',
    body: paragraphs(1) + table('T', 20) + paragraphs(40, 2),
    columns: 2,
  },
  { name: 'two columns of different widths', cols: UNEQUAL, body: paragraphs(60), columns: 2 },
  {
    name: 'two columns of different widths with pictures and tables',
    cols: UNEQUAL,
    body: paragraphsPicturesAndTables(),
    columns: 2,
  },
]

interface Audit {
  pages: number
  /** page bands that do not run from the paper's left edge to its right edge */
  narrowBands: number
  /** text lines under a page band or in the margins above and below it */
  linesInGap: number
  /** text lines above the first page's text area or below the last page's */
  linesOffPaper: number
  /** text lines of two paragraphs painted over each other */
  overlaps: number
  /** pages on which a column starts lower than the first one */
  lowColumns: number
  /** paragraphs that start before the paragraph ahead of them, by page, column and height */
  outOfOrder: number
  /** columns used on the fullest page */
  columns: number
  /** the first paragraph that is cut between two columns of one page */
  cut: string | null
}

/** the canvas as painted */
const audit = (page: Page): Promise<Audit> =>
  page.evaluate(() => {
    const pm = document.querySelector('.editor-scroll .ProseMirror') as HTMLElement
    const paper = pm.getBoundingClientRect()
    const factor = paper.width / pm.offsetWidth
    const style = getComputedStyle(pm)
    const tol = 2
    const bands = Array.from(pm.querySelectorAll<HTMLElement>('.page-gap:not(.page-gap-carry)'))
      .map((gap) => {
        const r = (
          gap.matches('.page-gap-table') ? (gap.querySelector('.page-gap-table-fill') ?? gap) : gap
        ).getBoundingClientRect()
        return { left: r.left, right: r.right, top: r.top, bottom: r.bottom }
      })
      .sort((a, b) => a.top - b.top)
    const lines: Array<{
      block: number
      left: number
      right: number
      top: number
      bottom: number
    }> = []
    const blocks = Array.from(pm.children).filter((el) => el.tagName === 'P')
    const range = document.createRange()
    blocks.forEach((block, bi) => {
      const walker = document.createTreeWalker(
        block,
        NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT,
        {
          acceptNode: (node) =>
            node.nodeType === 1
              ? (node as Element).matches('.page-gap, .ProseMirror-widget')
                ? NodeFilter.FILTER_REJECT
                : NodeFilter.FILTER_SKIP
              : node.nodeValue?.trim()
                ? NodeFilter.FILTER_ACCEPT
                : NodeFilter.FILTER_SKIP,
        },
      )
      for (let node = walker.nextNode(); node; node = walker.nextNode()) {
        // word by word: a line's trailing space hangs past its box
        const words = /\S+/g
        for (let m = words.exec(node.nodeValue ?? ''); m; m = words.exec(node.nodeValue ?? '')) {
          range.setStart(node, m.index)
          range.setEnd(node, m.index + m[0].length)
          for (const r of Array.from(range.getClientRects())) {
            if (r.width < 0.5) continue
            const last = lines[lines.length - 1]
            if (
              last &&
              last.block === bi &&
              Math.abs(last.top - r.top) < 1 &&
              r.left >= last.left
            ) {
              last.right = Math.max(last.right, r.right)
            } else {
              lines.push({ block: bi, left: r.left, right: r.right, top: r.top, bottom: r.bottom })
            }
          }
        }
      }
    })
    const pageOf = (y: number) => bands.filter((band) => band.top <= y).length
    const firstTop = paper.top + parseFloat(style.paddingTop) * factor
    const lastBottom = paper.bottom - parseFloat(style.paddingBottom) * factor
    let overlaps = 0
    const byTop = [...lines].sort((a, b) => a.top - b.top)
    for (let i = 0; i < byTop.length; i++) {
      for (let j = i + 1; j < byTop.length && byTop[j].top < byTop[i].bottom - 3; j++) {
        if (byTop[i].block === byTop[j].block) continue
        if (Math.min(byTop[i].right, byTop[j].right) - Math.max(byTop[i].left, byTop[j].left) > 3)
          overlaps++
      }
    }
    // the columns of each page, by the left edge of their lines
    const pages = new Map<number, Map<number, number>>()
    for (const line of lines) {
      const cols = pages.get(pageOf(line.top)) ?? new Map<number, number>()
      pages.set(pageOf(line.top), cols)
      const col = Math.round((line.left - paper.left) / (12 * factor))
      cols.set(col, Math.min(cols.get(col) ?? Infinity, line.top))
    }
    let lowColumns = 0
    let columns = 0
    for (const cols of pages.values()) {
      const tops = [...cols.values()]
      columns = Math.max(columns, tops.length)
      if (Math.max(...tops) - Math.min(...tops) > 6 * factor && cols.size > 1) {
        // the last page may hold fewer lines than columns: only a column that
        // starts lower than the first counts
        const first = cols.get(Math.min(...cols.keys())) as number
        if (tops.some((top) => top - first > 6 * factor)) lowColumns++
      }
    }
    let outOfOrder = 0
    let prev: { page: number; left: number; top: number } | null = null
    const seen = new Set<number>()
    for (const line of lines) {
      if (seen.has(line.block)) continue
      seen.add(line.block)
      const at = { page: pageOf(line.top), left: line.left, top: line.top }
      if (prev) {
        const sameColumn = Math.abs(at.left - prev.left) < 40 * factor
        const after =
          at.page > prev.page ||
          (at.page === prev.page && (sameColumn ? at.top >= prev.top - tol : at.left > prev.left))
        if (!after) outOfOrder++
      }
      prev = at
    }
    const cut = pm.querySelector('.doc-col-cut')
    return {
      pages: bands.length + 1,
      narrowBands: bands.filter(
        (band) =>
          Math.abs(band.left - paper.left) > tol || Math.abs(band.right - paper.right) > tol,
      ).length,
      linesInGap: lines.filter((line) =>
        bands.some((band) => line.bottom > band.top + tol && line.top < band.bottom - tol),
      ).length,
      linesOffPaper: lines.filter(
        (line) => line.top < firstTop - tol || line.bottom > lastBottom + tol,
      ).length,
      overlaps,
      lowColumns,
      outOfOrder,
      columns,
      cut: cut ? (/P\d{3}/.exec(cut.textContent ?? '')?.[0] ?? null) : null,
    }
  })

const CLEAN = {
  narrowBands: 0,
  linesInGap: 0,
  linesOffPaper: 0,
  overlaps: 0,
  lowColumns: 0,
  outOfOrder: 0,
}

/** the layout once two readings in a row agree and nothing is left to settle */
async function settled(page: Page): Promise<Audit> {
  let last = ''
  await expect
    .poll(
      async () => {
        const now = JSON.stringify(await audit(page))
        const same = now === last
        last = now
        return same
      },
      { timeout: 60_000, intervals: [700] },
    )
    .toBe(true)
  return JSON.parse(last) as Audit
}

async function setZoom(page: Page, percent: number) {
  await page.evaluate((value) => {
    const slider = document.querySelector('.zoom-slider') as HTMLInputElement
    const set = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!
    set.call(slider, String(value))
    slider.dispatchEvent(new Event('input', { bubbles: true }))
    slider.dispatchEvent(new Event('change', { bubbles: true }))
  }, percent)
}

test.describe('Docs columns over several pages', () => {
  for (const layout of LAYOUTS) {
    test(`${layout.name}: the columns turn at every page bottom and the page band crosses the paper`, async () => {
      const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-columns-')))
      const docPath = join(dir, 'columns.docx')
      writeFileSync(
        docPath,
        await docxWith(`${layout.body}<w:sectPr>${PAGE}${layout.cols}</w:sectPr>`),
      )
      const launched = await launchShell({
        onboardingSeen: true,
        videoDir: VIDEO_DIR,
        openFile: docPath,
      })
      try {
        const page = await waitForPageWithUrl(launched.app, '://docs/')
        await expect(page.locator('.doc-page p').first()).toBeVisible({ timeout: 30_000 })
        await expect
          .poll(async () => (await audit(page)).pages, { timeout: 60_000 })
          .toBeGreaterThan(3)

        const opened = await settled(page)
        expect(opened).toMatchObject(CLEAN)
        expect(opened.columns).toBe(layout.columns)
        const starts = await columnStarts(page)
        // a paragraph runs on from the bottom of one column to the top of the next
        expect(opened.cut).not.toBeNull()

        await setZoom(page, 70)
        const small = await settled(page)
        expect(small).toMatchObject(CLEAN)
        expect(small.pages).toBe(opened.pages)
        // a zoom repaints the same layout: every column starts as far below its
        // page top as it did at 100% (a device pixel at 70% is 1.4px of the page)
        expect(startsDrift(starts, await columnStarts(page))).toBeLessThan(2.5)
        await setZoom(page, 100)
        await settled(page)

        // a line more in the paragraph that is cut between two columns: the text
        // after it moves down, and nothing is painted over anything
        await page.evaluate((name) => {
          const pm = document.querySelector('.editor-scroll .ProseMirror') as HTMLElement & {
            editor: {
              state: {
                doc: {
                  forEach(
                    f: (node: { textContent: string; nodeSize: number }, offset: number) => void,
                  ): void
                }
              }
              chain(): { focus(): { setTextSelection(pos: number): { run(): void } } }
            }
          }
          let pos = 0
          pm.editor.state.doc.forEach((node, offset) => {
            if (node.textContent.startsWith(name)) pos = offset + node.nodeSize - 1
          })
          pm.editor.chain().focus().setTextSelection(pos).run()
        }, opened.cut as string)
        await page.keyboard.type(
          ' One more line of text typed at the end of this paragraph, for the columns to make room for.',
        )
        const typed = await settled(page)
        expect(typed).toMatchObject(CLEAN)

        await page.keyboard.press('Enter')
        await page.keyboard.type('A new paragraph after it.')
        expect(await settled(page)).toMatchObject(CLEAN)
      } finally {
        await closeAndSaveVideo(launched, VIDEO_DIR)
        rmSync(dir, { recursive: true, force: true })
      }
    })
  }
})

/** a table of two columns and `rows` rows, `widthTwips` wide */
const tableOfRows = (rows: number, widthTwips: number) => {
  const half = widthTwips / 2
  const line = (side: string) => `<w:${side} w:val="single" w:sz="4" w:space="0" w:color="000000"/>`
  const cell = (text: string) =>
    `<w:tc><w:tcPr><w:tcW w:w="${half}" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:after="0"/></w:pPr>` +
    `<w:r>${RUN}<w:t>${text}</w:t></w:r></w:p></w:tc>`
  return (
    `<w:tbl><w:tblPr><w:tblW w:w="${widthTwips}" w:type="dxa"/><w:tblBorders>` +
    ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(line).join('') +
    `</w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="${half}"/><w:gridCol w:w="${half}"/></w:tblGrid>` +
    Array.from(
      { length: rows },
      (_, i) => `<w:tr>${cell(`R${i + 1}`)}${cell(`R${i + 1} b`)}</w:tr>`,
    ).join('') +
    '</w:tbl>'
  )
}

const TABLES = [
  { name: 'two equal columns', cols: LAYOUTS[0].cols, before: 4, rows: 80, width: 4320 },
  { name: 'three equal columns', cols: LAYOUTS[1].cols, before: 6, rows: 130, width: 2880 },
  { name: 'two columns of different widths', cols: UNEQUAL, before: 3, rows: 80, width: 2880 },
  // it would fit a column, and starts low in the last one of its page
  { name: 'a page turn', cols: LAYOUTS[0].cols, before: 8, rows: 24, width: 4320 },
]

interface TableAudit {
  /** the runs of rows by page and column: "page:column first-last" */
  parts: string[]
  /** rows that are not below the row before them or at the top of a later column */
  outOfOrder: number
  /** rows above or below their page's text area */
  offPage: number
  /** parts of the table that open a column lower than its top */
  lowParts: number
  /** paragraphs painted over a row */
  overlaps: number
  /** rows or cells that are not as wide as the first row's */
  otherWidths: number
  /** pages that are not as tall as the paper (px, the page band included) */
  oddPages: number[]
}

const auditTable = (page: Page): Promise<TableAudit> =>
  page.evaluate(() => {
    const pm = document.querySelector('.editor-scroll .ProseMirror') as HTMLElement
    const paper = pm.getBoundingClientRect()
    const factor = paper.width / pm.offsetWidth
    const style = getComputedStyle(pm)
    const margin = { top: 96, bottom: 96, band: 28, paper: 1056 }
    const gapBottoms = Array.from(pm.querySelectorAll('.page-gap:not(.page-gap-carry)'))
      .map(
        (gap) => (gap.querySelector('.page-gap-table-fill') ?? gap).getBoundingClientRect().bottom,
      )
      .sort((a, b) => a - b)
    const tops = [paper.top + parseFloat(style.paddingTop) * factor, ...gapBottoms]
    const rows = Array.from(
      pm.querySelectorAll<HTMLElement>('table > tbody > tr:not([data-gap-row])'),
    ).map((tr) => {
      const r = tr.getBoundingClientRect()
      const page = tops.filter((top) => top <= r.top + 3).length
      return {
        page,
        left: Math.round((r.left - paper.left) / factor),
        top: (r.top - tops[page - 1]) / factor,
        bottom: (r.bottom - tops[page - 1]) / factor,
        rect: r,
        widths: [tr, ...Array.from(tr.children)].map(
          (el) => el.getBoundingClientRect().width / factor,
        ),
      }
    })
    const parts: Array<{ page: number; left: number; from: number; to: number; top: number }> = []
    let outOfOrder = 0
    rows.forEach((row, i) => {
      const prev = rows[i - 1]
      const part = parts[parts.length - 1]
      if (prev && prev.page === row.page && Math.abs(prev.left - row.left) < 2) {
        if (Math.abs(row.top - prev.bottom) > 1.5) outOfOrder++
        part.to = i + 1
        return
      }
      if (prev && !(row.page > prev.page || (row.page === prev.page && row.left > prev.left)))
        outOfOrder++
      parts.push({ page: row.page, left: row.left, from: i + 1, to: i + 1, top: row.top })
    })
    const lines = Array.from(pm.children)
      .filter((el) => el.tagName === 'P')
      .flatMap((el) => {
        const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT)
        const rects: DOMRect[] = []
        while (walker.nextNode()) {
          const range = document.createRange()
          range.selectNodeContents(walker.currentNode)
          rects.push(...Array.from(range.getClientRects()).filter((r) => r.width > 3))
        }
        return rects
      })
    const textHeight = margin.paper - margin.top - margin.bottom
    const pitch = margin.paper + margin.band
    return {
      parts: parts.map((p) => `${p.page}:${p.left} ${p.from}-${p.to}`),
      outOfOrder,
      offPage: rows.filter((r) => r.top < -2 || r.bottom > textHeight + 2).length,
      lowParts: parts.slice(1).filter((p) => p.top > 3).length,
      overlaps: lines.filter((l) =>
        rows.some(
          ({ rect: r }) =>
            Math.min(l.right, r.right) - Math.max(l.left, r.left) > 3 &&
            Math.min(l.bottom, r.bottom) - Math.max(l.top, r.top) > 4 * factor,
        ),
      ).length,
      otherWidths: rows.filter((r) =>
        r.widths.some((w, i) => Math.abs(w - rows[0].widths[i]) > 0.6),
      ).length,
      // the space after a page's last paragraph may be missing above the band
      oddPages: tops
        .slice(1)
        .map((top, i) => Math.round((top - tops[i]) / factor - pitch))
        .filter((off) => Math.abs(off) > 10),
    }
  })

const CLEAN_TABLE = {
  outOfOrder: 0,
  offPage: 0,
  lowParts: 0,
  overlaps: 0,
  otherWidths: 0,
  oddPages: [],
}

/** a part without its left edge: "page first-last" */
const rowsOfPart = (part: string) => part.replace(/:\d+ /, ' ')

async function settledTable(page: Page): Promise<TableAudit> {
  await settled(page)
  return auditTable(page)
}

/** the middle of a table cell on screen */
const cellPoint = async (page: Page, text: string) => {
  const cell = page.locator('.doc-page td', { hasText: new RegExp(`^${text}$`) })
  await cell.scrollIntoViewIfNeeded()
  const box = (await cell.boundingBox())!
  return { x: box.x + box.width / 2, y: box.y + box.height / 2 }
}

test.describe('Docs tables in columns', () => {
  for (const layout of TABLES) {
    test(`${layout.name}: a table runs on row by row at the top of the next column`, async () => {
      const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-columns-')))
      const docPath = join(dir, 'table.docx')
      const text = paragraphs(layout.before + 14)
      const at = text.split('</w:p>').slice(0, layout.before).join('</w:p>').length + 6
      writeFileSync(
        docPath,
        await docxWith(
          `${text.slice(0, at)}${tableOfRows(layout.rows, layout.width)}${text.slice(at)}` +
            `<w:sectPr>${PAGE}${layout.cols}</w:sectPr>`,
        ),
      )
      const launched = await launchShell({
        onboardingSeen: true,
        videoDir: VIDEO_DIR,
        openFile: docPath,
      })
      try {
        const page = await waitForPageWithUrl(launched.app, '://docs/')
        await expect(page.locator('.doc-page td').first()).toBeVisible({ timeout: 30_000 })
        const opened = await settledTable(page)
        expect(opened).toMatchObject(CLEAN_TABLE)
        // on the table's first page and over the page turn
        expect(opened.parts.length).toBeGreaterThan(1)
        expect(new Set(opened.parts.map((p) => p.split(':')[0])).size).toBeGreaterThan(1)

        // a zoom repaints the same layout: the same rows open every column, and the
        // text after the table starts its columns where it did at 100%
        const starts = await columnStarts(page)
        await setZoom(page, 70)
        const small = await settledTable(page)
        // (a border on a device pixel may move a part's left edge by a pixel)
        expect(small.parts.map(rowsOfPart)).toEqual(opened.parts.map(rowsOfPart))
        expect(small).toMatchObject({ outOfOrder: 0, lowParts: 0 })
        expect(startsDrift(starts, await columnStarts(page))).toBeLessThan(2.5)
        await setZoom(page, 100)
        await settledTable(page)

        // a click on a row of the second part lands in that row, and typing there
        // makes the row taller: the rows after it move on, column by column
        const target = Number(/ (\d+)-/.exec(opened.parts[1])![1]) + 2
        const point = await cellPoint(page, `R${target}`)
        await page.mouse.click(point.x, point.y)
        await page.keyboard.press('End')
        await page.keyboard.type(' and several more words that need a few lines of their own here')
        await expect(
          page.locator('.doc-page td', { hasText: `R${target} and several` }),
        ).toBeVisible()
        const typed = await settledTable(page)
        expect(typed).toMatchObject(CLEAN_TABLE)

        // undone, every row is back where it was
        await page.keyboard.press('ControlOrMeta+z')
        await expect
          .poll(async () => page.locator('.doc-page td', { hasText: 'several more' }).count())
          .toBe(0)
        const undone = await settledTable(page)
        expect(undone).toMatchObject(CLEAN_TABLE)
        expect(undone.parts).toEqual(opened.parts)
      } finally {
        await closeAndSaveVideo(launched, VIDEO_DIR)
        rmSync(dir, { recursive: true, force: true })
      }
    })
  }
})

/** how far under the last row of each table the text after it starts, in px at 100% (negative: over it) */
const belowTables = (page: Page): Promise<number[]> =>
  page.evaluate(() => {
    const pm = document.querySelector('.editor-scroll .ProseMirror') as HTMLElement
    const factor = pm.getBoundingClientRect().width / pm.offsetWidth
    const blocks = Array.from(pm.children).filter(
      (el) => el.tagName === 'P' || el.tagName === 'TABLE',
    )
    const out: number[] = []
    blocks.forEach((table, i) => {
      const next = blocks[i + 1]
      if (table.tagName !== 'TABLE' || next?.tagName !== 'P') return
      const rows = table.querySelectorAll<HTMLElement>(':scope > tbody > tr:not([data-gap-row])')
      const last = rows[rows.length - 1].getBoundingClientRect()
      const walker = document.createTreeWalker(next, NodeFilter.SHOW_TEXT)
      const range = document.createRange()
      range.selectNodeContents(walker.nextNode() as Node)
      const line = range.getClientRects()[0]
      // the paragraph under the table, not one at the top of the next column
      if (line.top < last.top || Math.abs(line.left - last.left) > 40 * factor) return
      out.push(Math.round(((line.top - last.bottom) / factor) * 10) / 10)
    })
    return out
  })

/** where every column of every page starts, its table rows included: px at 100% below the page top */
const columnStarts = (page: Page): Promise<Record<string, number>> =>
  page.evaluate(() => {
    const pm = document.querySelector('.editor-scroll .ProseMirror') as HTMLElement
    const paper = pm.getBoundingClientRect()
    const factor = paper.width / pm.offsetWidth
    const tops = [
      paper.top,
      ...Array.from(pm.querySelectorAll('.page-gap:not(.page-gap-carry)'))
        .map(
          (gap) =>
            (gap.querySelector('.page-gap-table-fill') ?? gap).getBoundingClientRect().bottom,
        )
        .sort((a, b) => a - b),
    ]
    const starts: Record<string, number> = {}
    const note = (r: DOMRect) => {
      const n = tops.filter((top) => top <= r.top + 30 * factor).length
      const key = `${n}:${Math.round((r.left - paper.left) / (24 * factor))}`
      const top = Math.round(((r.top - tops[n - 1]) / factor) * 2) / 2
      if (!(key in starts) || starts[key] > top) starts[key] = top
    }
    for (const el of Array.from(pm.children)) {
      if (el.tagName === 'TABLE') {
        for (const tr of Array.from(el.querySelectorAll(':scope > tbody > tr:not([data-gap-row])')))
          note(tr.getBoundingClientRect())
      } else if (el.tagName === 'P') {
        // the first line of the paragraph, and of each part of it in a later column
        const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT)
        const range = document.createRange()
        for (let node = walker.nextNode(); node; node = walker.nextNode()) {
          if (!node.nodeValue?.trim() || node.parentElement?.closest('.page-gap')) continue
          range.setStart(node, 0)
          range.setEnd(node, 1)
          const r = range.getClientRects()[0]
          if (r) note(r)
        }
      }
    }
    return starts
  })

const startsDrift = (a: Record<string, number>, b: Record<string, number>) =>
  Math.max(0, ...Object.keys(a).map((key) => Math.abs(a[key] - (b[key] ?? Infinity))))

test.describe('Docs tables in columns on a 1x display', () => {
  const DOCS = [
    {
      name: 'a table of twenty rows in the first of two columns',
      body: paragraphs(1) + table('T', 20) + paragraphs(40, 2),
    },
    {
      name: 'two tables in one column',
      body: paragraphs(1) + table('T1', 6) + paragraphs(1, 2) + table('T2', 6) + paragraphs(40, 3),
    },
    {
      name: 'a table that runs through the columns',
      body: paragraphs(4) + tableOfRows(60, 4320) + paragraphs(30, 5),
    },
  ]
  for (const doc of DOCS) {
    test(`${doc.name}: below 100% the text under the table stays under it and the columns start at the page top`, async () => {
      const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-columns-')))
      const docPath = join(dir, 'tables.docx')
      writeFileSync(
        docPath,
        await docxWith(`${doc.body}<w:sectPr>${PAGE}${LAYOUTS[0].cols}</w:sectPr>`),
      )
      // a border thinner than a device pixel is drawn one device pixel wide: on a 1x
      // display that makes every row taller below 100%, whatever the machine's own display
      const launched = await launchShell({
        onboardingSeen: true,
        videoDir: VIDEO_DIR,
        openFile: docPath,
        switches: ['--force-device-scale-factor=1'],
      })
      try {
        const page = await waitForPageWithUrl(launched.app, '://docs/')
        await expect(page.locator('.doc-page td').first()).toBeVisible({ timeout: 30_000 })
        await expect
          .poll(async () => (await audit(page)).pages, { timeout: 60_000 })
          .toBeGreaterThan(2)
        const opened = await settled(page)
        const under = await belowTables(page)
        expect(under.length).toBeGreaterThan(0)
        const starts = await columnStarts(page)
        for (const zoom of [70, 50]) {
          await setZoom(page, zoom)
          const small = await settled(page)
          expect(small.pages).toBe(opened.pages)
          expect(small).toMatchObject({ linesInGap: 0, overlaps: 0, outOfOrder: 0, narrowBands: 0 })
          // the text under each table starts under its last row, as at 100% (a device
          // pixel at 50% is 2px of the page)
          const now = await belowTables(page)
          expect(now).toHaveLength(under.length)
          for (const gap of now) expect(gap).toBeGreaterThan(-2.5)
          // and every column still starts where it did
          expect(startsDrift(starts, await columnStarts(page))).toBeLessThan(2.5)
        }
      } finally {
        await closeAndSaveVideo(launched, VIDEO_DIR)
        rmSync(dir, { recursive: true, force: true })
      }
    })
  }

  test('page borders, line numbers, column rules and change bars follow a page that ends lower', async () => {
    const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-columns-')))
    const docPath = join(dir, 'tables.docx')
    const edge = (side: string) =>
      `<w:${side} w:val="single" w:sz="12" w:space="24" w:color="2060C0"/>`
    const borders = `<w:pgBorders w:offsetFrom="page">${['top', 'left', 'bottom', 'right'].map(edge).join('')}</w:pgBorders>`
    const numbered = '<w:lnNumType w:countBy="1" w:restart="newPage"/>'
    const ruled = '<w:cols w:num="2" w:sep="1" w:space="720"/>'
    // a tracked insertion opens every fourth paragraph: its change bar stands in the margin
    const added = (id: number) =>
      `<w:ins w:id="${id}" w:author="Reviewer" w:date="2026-01-05T10:00:00Z">` +
      `<w:r>${RUN}<w:t xml:space="preserve">Added. </w:t></w:r></w:ins>`
    const opening = `<w:p>${SPACING}`
    const body = DOCS[0].body
      .split(opening)
      .map((rest, i) => (i > 0 && i % 4 === 0 ? added(900 + i) + rest : rest))
      .join(opening)
    writeFileSync(
      docPath,
      await docxWith(`${body}<w:sectPr>${PAGE}${borders}${numbered}${ruled}</w:sectPr>`),
    )
    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: VIDEO_DIR,
      openFile: docPath,
      switches: ['--force-device-scale-factor=1'],
    })
    try {
      const page = await waitForPageWithUrl(launched.app, '://docs/')
      await expect(page.locator('.doc-page td').first()).toBeVisible({ timeout: 30_000 })
      await expect
        .poll(async () => (await audit(page)).pages, { timeout: 60_000 })
        .toBeGreaterThan(2)
      await settled(page)
      // what is drawn per page, against the pages and lines the canvas shows (px at 100%):
      // each border box from its page's edges, each column rule from the first line of its
      // page, each line number from the line nearest to it, each inserted word from the
      // change bar beside its line
      const overlays = () =>
        page.evaluate(() => {
          const wrap = document.querySelector<HTMLElement>('.editor-scroll .page-wrap')!
          const pm = wrap.querySelector<HTMLElement>('.ProseMirror.doc-page')!
          const origin = wrap.getBoundingClientRect().top
          const factor = pm.getBoundingClientRect().width / pm.offsetWidth
          const y = (clientY: number) => (clientY - origin) / factor
          const gaps = Array.from(
            wrap.querySelectorAll<HTMLElement>('.page-gap:not(.page-gap-carry)'),
          )
            .map((gap) => {
              const r = gap.getBoundingClientRect()
              const style = getComputedStyle(gap)
              return {
                top: y(r.top) + (parseFloat(style.getPropertyValue('--gap-mb')) || 0),
                bottom: y(r.bottom) - (parseFloat(style.getPropertyValue('--gap-mt')) || 0),
              }
            })
            .sort((a, b) => a.top - b.top)
          const tops = [0, ...gaps.map((gap) => gap.bottom)]
          const feet = [...gaps.map((gap) => gap.top), wrap.getBoundingClientRect().height / factor]
          const pageOf = (at: number) => tops.filter((top) => top <= at + 0.5).length - 1
          const lines: Array<{ top: number; bottom: number }> = []
          const walker = document.createTreeWalker(pm, NodeFilter.SHOW_TEXT)
          const range = document.createRange()
          for (let node = walker.nextNode(); node; node = walker.nextNode()) {
            if (!node.nodeValue?.trim() || node.parentElement?.closest('.page-gap, table')) continue
            range.selectNodeContents(node)
            for (const r of Array.from(range.getClientRects()))
              if (r.width > 3) lines.push({ top: y(r.top), bottom: y(r.bottom) })
          }
          const firstLine = tops.map(() => Infinity)
          for (const line of lines) {
            const n = pageOf((line.top + line.bottom) / 2)
            firstLine[n] = Math.min(firstLine[n], line.top)
          }
          const boxes = (selector: string) =>
            Array.from(wrap.querySelectorAll<HTMLElement>(selector)).map((el) => {
              const r = el.getBoundingClientRect()
              return { top: y(r.top), bottom: y(r.bottom), page: pageOf(y((r.top + r.bottom) / 2)) }
            })
          const worst = (values: number[]) => Math.max(0, ...values.map(Math.abs))
          const borders = boxes('.page-border-overlay')
          const rules = boxes('.page-column-rule')
          const numbers = boxes('.page-line-number')
          const bars = boxes('.change-bar')
          const inserted = Array.from(pm.querySelectorAll<HTMLElement>('*'))
            .filter((el) => !el.childElementCount && el.textContent?.trim() === 'Added.')
            .map((el) => {
              range.selectNodeContents(el)
              const r = range.getClientRects()[0]
              return y((r.top + r.bottom) / 2)
            })
          return {
            pages: tops.length,
            // the last page is a whole sheet: the canvas ends at its paper bottom
            lastSheet: feet[feet.length - 1] - tops[tops.length - 1],
            borders: borders.length,
            rules: rules.length,
            numbers: numbers.length,
            inserted: inserted.length,
            // the middle of an inserted word's line lies within a change bar
            barOff: worst(
              inserted.map((mid) =>
                Math.min(...bars.map((bar) => Math.max(bar.top - mid, mid - bar.bottom, 0))),
              ),
            ),
            // a border box stands as far from its page's top as from its foot
            borderOff: worst(
              borders.map((b) => b.top - tops[b.page] - (feet[b.page] - b.bottom)).slice(0, -1),
            ),
            ruleOff: worst(rules.map((r) => r.top - firstLine[r.page])),
            numberOff: worst(
              numbers.map((n) =>
                Math.min(
                  ...lines.map((line) =>
                    Math.abs((line.top + line.bottom) / 2 - (n.top + n.bottom) / 2),
                  ),
                ),
              ),
            ),
          }
        })
      const opened = await overlays()
      expect(opened.borders).toBe(opened.pages)
      expect(opened.rules).toBe(opened.pages)
      expect(opened.numbers).toBeGreaterThan(100)
      expect(opened.inserted).toBeGreaterThan(5)
      const offs = (o: typeof opened) => Math.max(o.borderOff, o.ruleOff, o.numberOff, o.barOff)
      expect(offs(opened)).toBeLessThan(1)
      for (const zoom of [70, 50]) {
        await setZoom(page, zoom)
        await settled(page)
        // the table's rows came out taller and its page ends lower: every page after it
        // stands lower than the layout at 100% has it
        const small = await overlays()
        expect(small).toMatchObject({
          borders: opened.borders,
          rules: opened.rules,
          numbers: opened.numbers,
        })
        // (a device pixel at 50% is 2px of the page)
        expect(offs(small)).toBeLessThan(2.5)
        expect(Math.abs(small.lastSheet - opened.lastSheet)).toBeLessThan(2.5)
      }
      // back at 100% they stand where they did
      await setZoom(page, 100)
      await settled(page)
      const back = await overlays()
      expect(back).toMatchObject({
        borders: opened.borders,
        rules: opened.rules,
        numbers: opened.numbers,
      })
      expect(offs(back)).toBeLessThan(1)
      expect(Math.abs(back.lastSheet - opened.lastSheet)).toBeLessThan(1)
    } finally {
      await closeAndSaveVideo(launched, VIDEO_DIR)
      rmSync(dir, { recursive: true, force: true })
    }
  })

  test('Multiple Pages paints the page after such a table from its own top', async () => {
    const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-columns-')))
    const docPath = join(dir, 'tables.docx')
    writeFileSync(
      docPath,
      await docxWith(`${DOCS[0].body}<w:sectPr>${PAGE}${LAYOUTS[0].cols}</w:sectPr>`),
    )
    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: VIDEO_DIR,
      openFile: docPath,
      switches: ['--force-device-scale-factor=1'],
    })
    try {
      const page = await waitForPageWithUrl(launched.app, '://docs/')
      await expect(page.locator('.doc-page td').first()).toBeVisible({ timeout: 30_000 })
      await expect
        .poll(async () => (await audit(page)).pages, { timeout: 60_000 })
        .toBeGreaterThan(2)
      await settled(page)
      // the grid zooms out to show two pages side by side: the rows of the table on
      // page 1 come out taller, and its page ends lower
      await page.locator('.ribbon-tab', { hasText: /^View$/ }).click()
      await page.locator(':is(.rb-big, .rb-small)', { hasText: /^Multiple Pages$/ }).click()
      await page.locator('.doc-zoom.multipage').waitFor({ timeout: 15_000 })
      await expect(page.locator('.zoom-value')).not.toHaveText('100%')
      await expect(page.locator('.mp-slot[data-page="2"] .mp-block').first()).toBeAttached({
        timeout: 15_000,
      })
      // page 2 is painted from copies of the canvas blocks, the paragraph that turns
      // the page among them: the page gap inside that copy ends where the slot starts
      const leadOffset = () =>
        page.evaluate(() => {
          const live = document.querySelector<HTMLElement>('.doc-live')!
          const zoom = live.getBoundingClientRect().width / parseFloat(live.style.width)
          const slot = document.querySelector<HTMLElement>('.mp-slot[data-page="2"]')!
          const top = slot.getBoundingClientRect().top
          const ends = Array.from(
            slot.querySelectorAll<HTMLElement>('.page-gap:not(.page-gap-carry)'),
          )
            .filter((gap) => gap.getBoundingClientRect().top < top)
            .map((gap) => {
              const mt = parseFloat(getComputedStyle(gap).getPropertyValue('--gap-mt')) || 0
              return (gap.getBoundingClientRect().bottom - top) / zoom - mt
            })
          return ends.length ? Math.max(...ends.map(Math.abs)) : Infinity
        })
      await expect.poll(leadOffset, { timeout: 15_000 }).toBeLessThan(1.5)
      // and the taller page has a taller slot: no page lies over another
      const boxes = await page.evaluate(() =>
        Array.from(document.querySelectorAll<HTMLElement>('.mp-slot, .doc-live')).map((el) => {
          const r = el.getBoundingClientRect()
          return [r.left, r.top, r.right, r.bottom]
        }),
      )
      const overlap = boxes.some((a, i) =>
        boxes.some(
          (b, j) =>
            j > i &&
            Math.min(a[2], b[2]) - Math.max(a[0], b[0]) > 0.5 &&
            Math.min(a[3], b[3]) - Math.max(a[1], b[1]) > 0.5,
        ),
      )
      expect(overlap).toBe(false)
    } finally {
      await closeAndSaveVideo(launched, VIDEO_DIR)
      rmSync(dir, { recursive: true, force: true })
    }
  })
})
