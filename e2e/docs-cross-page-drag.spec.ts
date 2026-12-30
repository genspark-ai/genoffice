/**
 * A text drag selects across pages (genoffice#3517): down the single column
 * with the view scrolling along, and in Multiple Pages onto the pages beside
 * and below the one the drag began on, whichever page it began on.
 */
import { test, expect, type Page } from '@playwright/test'
import { mkdtempSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import JSZip from 'jszip'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl, type LaunchedApp } from './helpers'

const COUNT = 200
const label = (i: number) => `Para ${String(i).padStart(3, '0')} lorem ipsum`

async function docx(): Promise<Buffer> {
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
  )
  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
  )
  const body = Array.from(
    { length: COUNT },
    (_, i) => `<w:p><w:r><w:t>${label(i)}</w:t></w:r></w:p>`,
  ).join('')
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body}</w:body></w:document>`,
  )
  return zip.generateAsync({ type: 'nodebuffer' })
}

interface Point {
  x: number
  y: number
}

interface Probe {
  /** paragraph numbers of the selection's ends */
  anchor: number
  head: number
  scrollTop: number
  /** Multiple Pages: the page the editor sits on */
  active: number
  /** Multiple Pages: text highlighted on the painted pages */
  painted: string
}

const LIVE = '.doc-page[contenteditable="true"]'

const probe = (page: Page): Promise<Probe> =>
  page.evaluate((live) => {
    const { state } = (document.querySelector(live) as unknown as { editor: any }).editor
    const para = (pos: number): number => {
      const m = /Para (\d+)/.exec(state.doc.resolve(pos).parent.textContent)
      return m ? Number(m[1]) : -1
    }
    const slots = new Set(
      Array.from(document.querySelectorAll<HTMLElement>('.mp-slot')).map((el) =>
        Number(el.dataset.page),
      ),
    )
    let active = 0
    if (slots.size) for (active = 1; slots.has(active);) active++
    const marks = (CSS as unknown as { highlights: Map<string, Set<Range>> }).highlights.get(
      'docs-multipage-selection',
    )
    return {
      anchor: para(state.selection.anchor),
      head: para(state.selection.head),
      scrollTop: document.querySelector('.editor-scroll')!.scrollTop,
      active,
      painted: marks ? Array.from(marks).join('|') : '',
    }
  }, LIVE)

const selectedText = (page: Page): Promise<string> =>
  page.evaluate((live) => {
    const { state } = (document.querySelector(live) as unknown as { editor: any }).editor
    return state.doc.textBetween(state.selection.from, state.selection.to, '\n')
  }, LIVE)

/** a point inside the text of a paragraph, on the editor or on a painted page */
const textPoint = (page: Page, index: number): Promise<Point> =>
  page.evaluate((text) => {
    // in Multiple Pages the editor's own copy of another page is clipped away
    const shown = document.querySelector('.doc-zoom.multipage .doc-live')?.getBoundingClientRect()
    const p = Array.from(document.querySelectorAll('.editor-scroll p')).find((el) => {
      if (!(el.textContent ?? '').includes(text)) return false
      const r = el.getBoundingClientRect()
      if (!r.height) return false
      return !shown || !!el.closest('.mp-slot') || (r.top >= shown.top && r.bottom <= shown.bottom)
    })
    if (!p) throw new Error(`paragraph not on screen: ${text}`)
    const tn = document.createTreeWalker(p, NodeFilter.SHOW_TEXT).nextNode()!
    const r = document.createRange()
    r.setStart(tn, 2)
    r.setEnd(tn, 8)
    const b = r.getBoundingClientRect()
    return { x: b.right, y: b.top + b.height / 2 }
  }, label(index))

const pane = (page: Page): Promise<{ top: number; bottom: number }> =>
  page.evaluate(() => {
    const r = document.querySelector('.editor-scroll')!.getBoundingClientRect()
    return { top: r.top, bottom: r.bottom }
  })

const scrollTo = async (page: Page, where: 'top' | 'end'): Promise<void> => {
  await page.evaluate((w) => {
    const el = document.querySelector('.editor-scroll')!
    el.scrollTop = w === 'top' ? 0 : el.scrollHeight
  }, where)
  await page.waitForTimeout(400)
}

/** press at `from`, move to `to` in `steps`, hold, read the selection with the button still down, release */
async function drag(
  page: Page,
  from: Point,
  to: Point,
  steps: number,
  holdMs = 300,
): Promise<Probe> {
  // a press inside a selection would drag its text instead of selecting
  await page.evaluate((live) => {
    ;(document.querySelector(live) as unknown as { editor: any }).editor.commands.setTextSelection(
      1,
    )
  }, LIVE)
  await page.waitForTimeout(300)
  await page.mouse.move(from.x, from.y)
  await page.mouse.down()
  for (let step = 1; step <= steps; step++) {
    await page.mouse.move(
      from.x + ((to.x - from.x) * step) / steps,
      from.y + ((to.y - from.y) * step) / steps,
    )
    await page.waitForTimeout(25)
  }
  await page.waitForTimeout(holdMs)
  const held = await probe(page)
  await page.mouse.up()
  await page.waitForTimeout(300)
  return held
}

async function open(videoDir: string): Promise<{ launched: LaunchedApp; page: Page; dir: string }> {
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-cross-page-drag-')))
  const docPath = join(dir, 'pages.docx')
  writeFileSync(docPath, await docx())
  const launched = await launchShell({ onboardingSeen: true, videoDir, openFile: docPath })
  const page = await waitForPageWithUrl(launched.app, '://docs/')
  await page.locator('.doc-page .page-gap').first().waitFor({ state: 'attached' })
  await page.waitForTimeout(1500)
  return { launched, page, dir }
}

test('a drag down the single column crosses page turns and scrolls the view', async () => {
  test.setTimeout(150_000)
  const { launched, page, dir } = await open('docs-cross-page-drag')
  try {
    const turn = await page.evaluate(() => {
      const scroller = document.querySelector<HTMLElement>('.editor-scroll')!
      const gap = document.querySelector<HTMLElement>('.doc-page .page-gap')!
      const g = gap.getBoundingClientRect()
      const s = scroller.getBoundingClientRect()
      scroller.scrollTop += g.top + g.height / 2 - (s.top + s.height / 2)
      const at = gap.getBoundingClientRect()
      let last = -1
      for (const el of Array.from(document.querySelectorAll('.doc-page > p'))) {
        const m = /Para (\d+)/.exec(el.textContent ?? '')
        if (m && el.getBoundingClientRect().bottom <= at.top + 1) last = Number(m[1])
      }
      return { last, top: at.top, bottom: at.bottom }
    })
    await page.waitForTimeout(400)
    expect(turn.last).toBeGreaterThan(5)
    const above = await textPoint(page, turn.last - 2)
    const below = await textPoint(page, turn.last + 3)

    const across = await drag(page, above, below, 15)
    expect([across.anchor, across.head]).toEqual([turn.last - 2, turn.last + 3])

    // over the turn itself the selection ends at the page boundary
    for (const y of [turn.top + 20, (turn.top + turn.bottom) / 2, turn.bottom - 20]) {
      const down = await drag(page, above, { x: above.x + 40, y }, 15)
      expect(down.anchor).toBe(turn.last - 2)
      expect([turn.last, turn.last + 1]).toContain(down.head)
      const up = await drag(page, below, { x: below.x + 40, y }, 15)
      expect(up.anchor).toBe(turn.last + 3)
      expect([turn.last, turn.last + 1]).toContain(up.head)
    }

    const box = await pane(page)
    await scrollTo(page, 'top')
    const first = await textPoint(page, 3)
    for (const y of [box.bottom - 4, box.bottom + 15]) {
      await scrollTo(page, 'top')
      const held = await drag(page, first, { x: first.x, y }, 15, 3000)
      expect(held.scrollTop).toBeGreaterThan(600)
      expect(held.anchor).toBe(3)
      expect(held.head).toBeGreaterThan(turn.last + 5)
    }

    // the selection bar's line drag scrolls the same way
    await scrollTo(page, 'top')
    const barX = await page.evaluate(
      (live) => document.querySelector(live)!.getBoundingClientRect().left + 30,
      LIVE,
    )
    const lines = await drag(
      page,
      { x: barX, y: first.y },
      { x: barX, y: box.bottom - 4 },
      15,
      3000,
    )
    expect(lines.scrollTop).toBeGreaterThan(600)
    expect(lines.anchor).toBe(3)
    expect(lines.head).toBeGreaterThan(turn.last + 5)

    await scrollTo(page, 'end')
    const lastPara = await textPoint(page, COUNT - 2)
    for (const y of [box.top + 4, box.top - 15]) {
      await scrollTo(page, 'end')
      const before = (await probe(page)).scrollTop
      const held = await drag(page, lastPara, { x: lastPara.x, y }, 15, 3000)
      expect(held.scrollTop).toBeLessThan(before - 600)
      expect(held.anchor).toBe(COUNT - 2)
      expect(held.head).toBeLessThan(COUNT - 30)
    }
  } finally {
    await closeAndSaveVideo(launched)
    rmSync(dir, { recursive: true, force: true })
  }
})

test('a drag in Multiple Pages selects onto the other pages', async () => {
  test.setTimeout(150_000)
  const { launched, page, dir } = await open('docs-cross-page-drag-multipage')
  try {
    await page.locator('.ribbon-tab', { hasText: /^View$/ }).click()
    await page.locator(':is(.rb-big, .rb-small)', { hasText: /^Multiple Pages$/ }).click()
    await page.locator('.doc-zoom.multipage').waitFor()
    await expect(page.locator('.mp-slot[data-page="2"] p').first()).toBeVisible()
    await page.waitForTimeout(800)
    const perPage = await page.locator('.mp-slot[data-page="2"] p').count()
    expect(perPage).toBeGreaterThan(10)
    const onPage1 = await textPoint(page, 7)
    const onPage2 = await textPoint(page, perPage + 12)
    expect(onPage2.x).toBeGreaterThan(onPage1.x + 100)

    // from the editor's page onto the painted page beside it, in one move
    const beside = await drag(page, onPage1, onPage2, 1, 600)
    expect([beside.anchor, beside.head]).toEqual([7, perPage + 12])
    expect(beside.active).toBe(2)
    expect(beside.painted).toContain(label(8))
    expect(beside.painted).toContain(label(perPage - 1))
    expect(beside.painted).not.toContain(label(perPage + 1))
    await page.screenshot({ path: 'test-results/docs-cross-page-drag-multipage.png' })
    const settled = await probe(page)
    expect([settled.anchor, settled.head, settled.active]).toEqual([7, perPage + 12, 2])

    // a press on a painted page starts a drag there; back onto page 1
    const back = await drag(page, onPage2, onPage1, 12)
    expect([back.anchor, back.head]).toEqual([perPage + 12, 7])
    expect(back.active).toBe(1)
    expect(back.painted).toContain(label(perPage + 3))

    // a triple click's drag takes whole paragraphs onto the page beside it
    await page.mouse.move(onPage1.x, onPage1.y)
    await page.mouse.click(onPage1.x, onPage1.y, { clickCount: 2 })
    await page.mouse.down({ clickCount: 3 })
    await page.mouse.move(onPage2.x, onPage2.y)
    await page.waitForTimeout(600)
    const paragraphs = await probe(page)
    expect(paragraphs.active).toBe(2)
    expect(await selectedText(page)).toBe(
      Array.from({ length: perPage + 6 }, (_, i) => label(7 + i)).join('\n'),
    )
    await page.mouse.up()
    await page.waitForTimeout(300)

    const box = await pane(page)
    // held at the bottom edge: from the editor's page, then from a painted page
    for (const start of [onPage1, onPage2]) {
      await scrollTo(page, 'top')
      const held = await drag(page, start, { x: start.x, y: box.bottom - 4 }, 12, 3000)
      expect(held.scrollTop).toBeGreaterThan(400)
      expect(held.anchor).toBe(start === onPage1 ? 7 : perPage + 12)
      expect(held.head).toBeGreaterThan(perPage * 4)
      expect(held.active).toBeGreaterThan(4)
    }

    // back in the single column the highlight of the painted pages is gone
    await page.locator(':is(.rb-big, .rb-small)', { hasText: /^One Page$/ }).click()
    await expect(page.locator('.doc-zoom.multipage')).toHaveCount(0)
    expect((await probe(page)).painted).toBe('')
  } finally {
    await closeAndSaveVideo(launched)
    rmSync(dir, { recursive: true, force: true })
  }
})
