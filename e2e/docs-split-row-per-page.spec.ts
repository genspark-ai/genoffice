/**
 * A table row with several cells that runs over a page turn is shown as Word
 * shows it: the row stops at the foot of the page, the footer, the gap between
 * the pages and the next header follow, and every cell carries on at the top
 * of the next page (genoffice#2651). It used to be drawn as one unbroken row
 * with a dashed line across it.
 *
 * The plan itself (which line each cell resumes at) is unit-tested in
 * pagination.test.ts; this drives the real editor.
 */
import { test, expect, type Page } from '@playwright/test'
import { mkdtempSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import JSZip from 'jszip'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'

const para = (text: string) => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`
const cell = (tag: string, lines: number) =>
  `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${Array.from({ length: lines }, (_, i) =>
    para(`${tag}${String(i + 1).padStart(2, '0')} cell line`),
  ).join('')}</w:tc>`
const BORDER = '<w:top w:val="single" w:sz="8" w:space="0" w:color="000000"/>'
  .concat('<w:left w:val="single" w:sz="8" w:space="0" w:color="000000"/>')
  .concat('<w:bottom w:val="single" w:sz="8" w:space="0" w:color="000000"/>')
  .concat('<w:right w:val="single" w:sz="8" w:space="0" w:color="000000"/>')
  .concat('<w:insideH w:val="single" w:sz="8" w:space="0" w:color="000000"/>')
  .concat('<w:insideV w:val="single" w:sz="8" w:space="0" w:color="000000"/>')

const HEADER_ROW = `<w:tr><w:trPr><w:tblHeader/></w:trPr>${['Left heading', 'Right heading']
  .map((t) => `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${para(t)}</w:tc>`)
  .join('')}</w:tr>`

/**
 * eighteen lead paragraphs, then a two-cell row far taller than what is left
 * of the page (under a repeating header row when asked for)
 */
async function splitRowDocx(header = false): Promise<Buffer> {
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
  )
  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
  )
  const lead = Array.from({ length: 18 }, (_, i) => para(`Lead paragraph ${i + 1}.`)).join('')
  const table = `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/><w:tblBorders>${BORDER}</w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>${header ? HEADER_ROW : ''}<w:tr>${cell('L', 40)}${cell('R', 30)}</w:tr></w:tbl>`
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8"?><w:document ${W}><w:body>${lead}${table}${para('After the table.')}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`,
  )
  return zip.generateAsync({ type: 'nodebuffer' })
}

interface SplitState {
  turns: number
  cuts: number
  /** per cell of the split row */
  cells: Array<{
    gapTop: number
    gapBottom: number
    turn: boolean
    lastAbove: number
    firstBelow: number
    firstBelowText: string
  } | null>
  rowHeight: number
  rowFill: number
  edges: number[]
  /** the header rows repeated below each turn of the split row */
  repeats: Array<{ top: number; bottom: number; text: string; gapBottom: number }>
  spacers: number[]
}

function splitState(page: Page): Promise<SplitState> {
  return page.evaluate(() => {
    const pm = document.querySelector('.doc-page')!
    const row = Array.from(pm.querySelectorAll('tr')).find((tr) =>
      tr.querySelector('.page-gap-split'),
    )
    const lineRects = (td: Element) =>
      Array.from(td.querySelectorAll('p')).flatMap((p) => {
        if (p.closest('.page-repeat-grid')) return []
        const range = document.createRange()
        range.selectNodeContents(p)
        const r = Array.from(range.getClientRects()).find((q) => q.height > 0 && q.height < 40)
        return r ? [{ top: r.top, bottom: r.bottom, text: p.textContent ?? '' }] : []
      })
    const cells = Array.from(row?.children ?? []).map((td) => {
      const gap = td.querySelector<HTMLElement>('.page-gap-split')
      if (!gap) return null
      const g = gap.getBoundingClientRect()
      const lines = lineRects(td)
      const above = lines.filter((l) => l.bottom <= g.top + 1)
      const below = lines.filter((l) => l.top >= g.bottom - 1)
      return {
        gapTop: g.top,
        gapBottom: g.bottom,
        turn: gap.classList.contains('page-gap'),
        lastAbove: above.length ? g.top - above[above.length - 1].bottom : NaN,
        firstBelow: below.length ? below[0].top - g.bottom : NaN,
        firstBelowText: below[0]?.text.slice(0, 3) ?? '',
        covered: lines.length - above.length - below.length,
      }
    })
    return {
      turns: pm.querySelectorAll('.page-gap:not(.page-gap-carry)').length,
      cuts: pm.querySelectorAll('.page-gap-cut').length,
      cells,
      rowHeight: row?.getBoundingClientRect().height ?? 0,
      rowFill: parseFloat((row as HTMLElement | undefined)?.style.height ?? '') || 0,
      edges: Array.from(pm.querySelectorAll<HTMLElement>('.page-gap-row-edge')).map(
        (e) => e.getBoundingClientRect().width,
      ),
      repeats: Array.from(pm.querySelectorAll<HTMLElement>('.page-repeat-grid')).map((g) => {
        const r = g.getBoundingClientRect()
        return {
          top: r.top,
          bottom: r.bottom,
          text: g.textContent ?? '',
          gapBottom: g.parentElement!.getBoundingClientRect().bottom,
        }
      }),
      spacers: Array.from(pm.querySelectorAll<HTMLElement>('.page-repeat-spacer')).map(
        (e) => e.getBoundingClientRect().height,
      ),
    }
  })
}

async function settled(page: Page): Promise<SplitState> {
  let prev = ''
  let state = await splitState(page)
  for (let i = 0; i < 100; i++) {
    await page.waitForTimeout(300)
    state = await splitState(page)
    const cur = JSON.stringify(state)
    if (cur === prev && state.cells.length > 0) return state
    prev = cur
  }
  return state
}

/** a key pressed before the editor holds the clicked caret runs at the old one */
async function caretInto(page: Page, text: string): Promise<void> {
  await page.locator('.doc-page td p', { hasText: text }).first().click()
  await expect
    .poll(() =>
      page.evaluate(() => {
        type Hook = {
          editor: { state: { selection: { $head: { parent: { textContent: string } } } } }
        }
        const { editor } = (window as unknown as { __aidocs: Hook }).__aidocs
        return editor.state.selection.$head.parent.textContent
      }),
    )
    .toContain(text)
}

test.describe('a multi-cell table row over a page turn', () => {
  test('is split per page, each cell carrying on at the top of the next', async () => {
    test.setTimeout(300_000)
    const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-split-row-')))
    const docPath = join(dir, 'split-row.docx')
    writeFileSync(docPath, await splitRowDocx())

    const app = await launchShell({
      onboardingSeen: true,
      videoDir: 'docs-split-row-per-page',
      openFile: docPath,
    })
    const page = await waitForPageWithUrl(app.app, '://docs/')
    try {
      await page.locator('.doc-page td p', { hasText: 'L01 cell line' }).first().waitFor()
      const s = await settled(page)

      // the row runs over two page turns (the right cell ends on the second
      // page): real gaps, one per page, and no dashed marker
      expect(s.turns).toBe(2)
      expect(s.cuts).toBe(0)
      expect(s.cells).toHaveLength(2)
      const [left, right] = s.cells as Array<NonNullable<SplitState['cells'][number]>>
      expect([left.turn, right.turn].filter(Boolean)).toHaveLength(1)

      // both cells' bands cover the same strip
      expect(Math.abs(left.gapTop - right.gapTop)).toBeLessThan(1.5)
      expect(Math.abs(left.gapBottom - right.gapBottom)).toBeLessThan(1.5)

      // no line of either cell sits under the band, the page before ends just
      // above it and both cells resume flush below it, at the same line
      for (const c of [left, right]) {
        expect((c as unknown as { covered: number }).covered).toBe(0)
        expect(c.lastAbove).toBeGreaterThanOrEqual(-1)
        // less than two line pitches (space after and the cell margin included)
        expect(c.lastAbove).toBeLessThan(60)
        expect(c.firstBelow).toBeGreaterThanOrEqual(-1)
        expect(c.firstBelow).toBeLessThan(8)
      }
      expect(left.firstBelowText.slice(1)).toBe(right.firstBelowText.slice(1))

      // the row is exactly as tall as the page plan plus its two gaps
      const gapPx = left.gapBottom - left.gapTop
      expect(Math.abs(s.rowHeight - (s.rowFill + 2 * gapPx))).toBeLessThan(1.5)

      // at each turn the row is closed at the page foot and reopened at the next head
      expect(s.edges).toHaveLength(4)
      for (const w of s.edges) expect(w).toBeGreaterThan(500)

      // typing on the second page keeps the split in place
      await caretInto(page, 'R12 cell line')
      await page.keyboard.press('End')
      await page.keyboard.type(' edited')
      const after = await settled(page)
      expect(after.turns).toBe(2)
      expect(after.cuts).toBe(0)
      expect(after.cells.filter(Boolean)).toHaveLength(2)
      expect(Math.abs(after.cells[0]!.gapTop - after.cells[1]!.gapTop)).toBeLessThan(1.5)

      // lines added to the taller cell and taken out again leave the split
      // where it was: the fill stamped while the row was taller must not plan
      // the next one
      // (a line well above the first turn: its paragraph holds no gap to click on)
      await caretInto(page, 'L02 cell line')
      await page.keyboard.press('End')
      for (const key of ['Enter', 'x', 'Enter', 'y']) await page.keyboard.press(key)
      await expect
        .poll(async () => (await splitState(page)).rowFill, { timeout: 30_000 })
        .toBeGreaterThan(after.rowFill + 20)
      await settled(page)
      for (let i = 0; i < 4; i++) await page.keyboard.press('Backspace')
      await expect
        .poll(async () => Math.abs((await splitState(page)).rowFill - after.rowFill), {
          timeout: 30_000,
        })
        .toBeLessThan(1.5)
      const back = await settled(page)
      expect(back.turns).toBe(2)
      expect(Math.abs(back.rowFill - after.rowFill)).toBeLessThan(1.5)
      expect(back.cells.map((c) => c?.firstBelowText)).toEqual(
        after.cells.map((c) => c?.firstBelowText),
      )
    } finally {
      await closeAndSaveVideo(app)
      rmSync(dir, { recursive: true, force: true })
    }
  })

  test('repeats the header rows above the part on the next page', async () => {
    test.setTimeout(300_000)
    const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-split-row-')))
    const docPath = join(dir, 'split-row-header.docx')
    writeFileSync(docPath, await splitRowDocx(true))

    const app = await launchShell({
      onboardingSeen: true,
      videoDir: 'docs-split-row-repeat-header',
      openFile: docPath,
    })
    const page = await waitForPageWithUrl(app.app, '://docs/')
    try {
      await page.locator('.doc-page td p', { hasText: 'L01 cell line' }).first().waitFor()
      const s = await settled(page)
      expect(s.turns).toBe(2)
      expect(s.cuts).toBe(0)

      // one copy of the header per turn, flush under the turn's band
      expect(s.repeats).toHaveLength(2)
      for (const r of s.repeats) {
        expect(r.text).toContain('Left heading')
        expect(r.text).toContain('Right heading')
        expect(Math.abs(r.top - r.gapBottom)).toBeLessThan(1.5)
        expect(r.bottom - r.top).toBeGreaterThan(15)
      }
      // every cell keeps the header's room, and resumes below it
      const headerPx = s.repeats[0].bottom - s.repeats[0].top
      expect(s.spacers).toHaveLength(3)
      for (const h of s.spacers) expect(Math.abs(h - headerPx)).toBeLessThan(1.5)
      const [left, right] = s.cells as Array<NonNullable<SplitState['cells'][number]>>
      for (const c of [left, right]) {
        expect(c.firstBelow).toBeGreaterThanOrEqual(headerPx - 1.5)
        expect(c.firstBelow).toBeLessThan(headerPx + 8)
      }
      expect(left.firstBelowText.slice(1)).toBe(right.firstBelowText.slice(1))

      // the row: the page plan, its two gaps and the two header copies
      const gapPx = left.gapBottom - left.gapTop
      expect(Math.abs(s.rowHeight - (s.rowFill + 2 * (gapPx + headerPx)))).toBeLessThan(2)
      // closed at each page foot; the header opens the next page itself
      expect(s.edges).toHaveLength(2)
    } finally {
      await closeAndSaveVideo(app)
      rmSync(dir, { recursive: true, force: true })
    }
  })
})
