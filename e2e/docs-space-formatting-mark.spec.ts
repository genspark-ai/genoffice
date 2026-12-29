/**
 * Formatting marks show Word's dot in every ordinary space (genoffice#2809),
 * drawn beside the editor so the text and its DOM stay as they are.
 */
import { test, expect, type Page } from '@playwright/test'
import { mkdtempSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'
import { docxWith, para, shapeParagraph } from './docs-objects-fixture'

const VIDEO_DIR = 'docs-space-formatting-mark'
const run = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`
const JUSTIFIED =
  'Justified text stretches every gap between two words so that each line fills the measure from margin to margin, and the dot stays in the middle of its gap however wide the gap has become on that line.'

const layout = (page: Page) =>
  page.evaluate(() => {
    const pm = document.querySelector('.editor-scroll .ProseMirror.doc-page')!
    const svg = document.querySelector<SVGSVGElement>('.doc-fmt-spaces')
    const dots: Array<[number, number]> = []
    if (svg) {
      const box = svg.getBoundingClientRect()
      const scale = box.width / 100
      const d = Array.from(svg.querySelectorAll('path'), (el) => el.getAttribute('d') ?? '').join(
        '',
      )
      for (const m of d.matchAll(/M(-?[\d.]+) (-?[\d.]+)a([\d.]+)/g))
        dots.push([
          box.left + (Number(m[1]) + Number(m[3])) * scale,
          box.top + Number(m[2]) * scale,
        ])
    }
    // every space of the body text, with how far its dot is from the middle of the gap
    const range = document.createRange()
    const spaces: Array<{ off: number | null; inXHeight: boolean }> = []
    for (const p of Array.from(pm.querySelectorAll(':scope > p'))) {
      const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT)
      for (let t = walker.nextNode() as Text | null; t; t = walker.nextNode() as Text | null) {
        for (let i = t.data.indexOf(' '); i !== -1; i = t.data.indexOf(' ', i + 1)) {
          range.setStart(t, i)
          range.setEnd(t, i + 1)
          const r = range.getBoundingClientRect()
          const dot = dots.find(
            ([x, y]) => x >= r.left && x <= r.right && y >= r.top && y <= r.bottom,
          )
          spaces.push({
            off: dot ? Math.abs(dot[0] - (r.left + r.width / 2)) : null,
            inXHeight: !!dot && dot[1] > r.top + r.height * 0.4 && dot[1] < r.top + r.height * 0.8,
          })
        }
      }
    }
    return {
      layer: !!svg,
      dots: dots.length,
      spaces,
      elements: pm.querySelectorAll('*').length,
      paras: Array.from(pm.querySelectorAll('p')).map((p) => {
        const r = p.getBoundingClientRect()
        return [Math.round(r.x), Math.round(r.y), Math.round(r.width), Math.round(r.height)]
      }),
    }
  })

test('formatting marks draw a dot in every space without touching the text', async () => {
  test.setTimeout(180_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-space-')))
  const docPath = join(dir, 'spaces.docx')
  writeFileSync(
    docPath,
    await docxWith(
      `<w:p>${run('One space, two  spaces')}</w:p>` +
        `<w:p><w:pPr><w:jc w:val="both"/></w:pPr>${run(JUSTIFIED)}</w:p>` +
        para('Last') +
        '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>',
    ),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: VIDEO_DIR,
    openFile: docPath,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://docs/')
    const canvas = page.locator('.doc-zoom')
    const last = page.locator('.doc-page p', { hasText: 'Last' })
    await expect(last).toBeVisible({ timeout: 30_000 })
    const off = await layout(page)
    expect(off.layer).toBe(false)
    const total = off.spaces.length
    expect(total).toBe(4 + JUSTIFIED.split(' ').length - 1)

    await last.click()
    await page.keyboard.press(process.platform === 'darwin' ? 'Meta+8' : 'Control+Shift+8')
    await expect(canvas).toHaveClass(/\bshow-marks\b/)
    await expect.poll(async () => (await layout(page)).dots).toBe(total)
    const on = await layout(page)
    // each dot is in the middle of its own gap, stretched or not, at mid x-height
    expect(on.spaces.filter((s) => s.off === null || s.off > 0.6 || !s.inXHeight)).toEqual([])
    // nothing moved, and the editor got no element for the spaces
    expect(on.paras).toEqual(off.paras)
    expect(on.elements).toBe(off.elements)
    await page.screenshot({ path: test.info().outputPath('space-marks.png') })

    await page.keyboard.press('End')
    await page.keyboard.type(' word')
    await expect.poll(async () => (await layout(page)).dots).toBe(total + 1)

    await page.keyboard.press(process.platform === 'darwin' ? 'Meta+8' : 'Control+Shift+8')
    await expect(canvas).not.toHaveClass(/\bshow-marks\b/)
    await expect.poll(async () => (await layout(page)).layer).toBe(false)
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    rmSync(dir, { recursive: true, force: true })
  }
})

/** spaces inside the scroller's window, and how many of them have a dot in their own box */
const visibleSpaces = (page: Page) =>
  page.evaluate(() => {
    const pm = document.querySelector('.editor-scroll .ProseMirror.doc-page')!
    const view = document.querySelector('.editor-scroll')!.getBoundingClientRect()
    const svg = document.querySelector<SVGSVGElement>('.doc-fmt-spaces')
    const dots: Array<[number, number]> = []
    if (svg) {
      const box = svg.getBoundingClientRect()
      const scale = box.width / 100
      const d = Array.from(svg.querySelectorAll('path'), (el) => el.getAttribute('d') ?? '').join(
        '',
      )
      for (const m of d.matchAll(/M(-?[\d.]+) (-?[\d.]+)a([\d.]+)/g))
        dots.push([
          box.left + (Number(m[1]) + Number(m[3])) * scale,
          box.top + Number(m[2]) * scale,
        ])
    }
    const range = document.createRange()
    const columns = new Set<number>()
    let spaces = 0
    let dotted = 0
    for (const p of Array.from(pm.querySelectorAll(':scope > p'))) {
      const t = p.firstChild?.firstChild ?? p.firstChild
      if (!(t instanceof Text)) continue
      for (let i = t.data.indexOf(' '); i !== -1; i = t.data.indexOf(' ', i + 1)) {
        range.setStart(t, i)
        range.setEnd(t, i + 1)
        const r = range.getBoundingClientRect()
        if (r.height === 0 || r.bottom < view.top || r.top > view.bottom) continue
        spaces++
        columns.add(Math.round(p.getBoundingClientRect().left))
        if (dots.some(([x, y]) => x >= r.left && x <= r.right && y >= r.top && y <= r.bottom))
          dotted++
      }
    }
    return { spaces, dotted, columns: columns.size }
  })

test('every column of a multi-column page gets its dots, wherever the window is', async () => {
  test.setTimeout(180_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-space-cols-')))
  const docPath = join(dir, 'columns.docx')
  const body = Array.from(
    { length: 60 },
    (_, i) =>
      `<w:p>${run(`Block ${i} ${'runs down its narrow column for several lines. '.repeat(4)}`)}</w:p>`,
  ).join('')
  writeFileSync(
    docPath,
    await docxWith(
      body +
        '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/><w:cols w:num="3" w:space="720"/></w:sectPr>',
    ),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: VIDEO_DIR,
    openFile: docPath,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://docs/')
    const first = page.locator('.doc-page p', { hasText: 'Block 0 ' })
    await expect(first).toBeVisible({ timeout: 30_000 })
    // the document runs over several pages of three columns, far taller than the window
    await expect
      .poll(() =>
        page.evaluate(() => {
          const pm = document.querySelector<HTMLElement>('.editor-scroll .ProseMirror.doc-page')!
          const pages = pm.querySelectorAll('.page-gap:not(.page-gap-carry)').length + 1
          const lefts = new Set(
            Array.from(pm.querySelectorAll(':scope > p'), (p) =>
              Math.round(p.getBoundingClientRect().left),
            ),
          )
          return pages > 2 && lefts.size === 3 && pm.offsetHeight > innerHeight * 3
        }),
      )
      .toBe(true)
    await first.click()
    await page.keyboard.press(process.platform === 'darwin' ? 'Meta+8' : 'Control+Shift+8')
    await expect(page.locator('.doc-zoom')).toHaveClass(/\bshow-marks\b/)
    for (const at of [0, 0.35, 0.7, 1]) {
      await page.evaluate((f) => {
        const scroller = document.querySelector('.editor-scroll')!
        scroller.scrollTop = (scroller.scrollHeight - scroller.clientHeight) * f
      }, at)
      await expect
        .poll(async () => {
          const seen = await visibleSpaces(page)
          return seen.spaces > 0 && seen.columns === 3 && seen.dotted === seen.spaces
        })
        .toBe(true)
    }
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    rmSync(dir, { recursive: true, force: true })
  }
})

test('a text box placed far below its anchor keeps its dots while the text beside it is edited', async () => {
  test.setTimeout(180_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-space-box-')))
  const docPath = join(dir, 'box.docx')
  const box = shapeParagraph(1, 150, 800, 300, 60).replace(
    '<wps:bodyPr/>',
    `<wps:txbx><w:txbxContent><w:p>${run('Words in a box, with  spaces to mark.')}</w:p></w:txbxContent></wps:txbx><wps:bodyPr/>`,
  )
  writeFileSync(
    docPath,
    await docxWith(
      box +
        Array.from({ length: 60 }, (_, i) => para(`filler ${i}`)).join('') +
        '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>',
    ),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: VIDEO_DIR,
    openFile: docPath,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://docs/')
    const textBox = page.locator('.doc-page .doc-textbox')
    await expect(textBox).toBeVisible({ timeout: 30_000 })
    await page.locator('.doc-page p', { hasText: 'filler 0' }).first().click()
    await page.keyboard.press(process.platform === 'darwin' ? 'Meta+8' : 'Control+Shift+8')
    await expect(page.locator('.doc-zoom')).toHaveClass(/\bshow-marks\b/)

    /** [spaces in the box, those with a dot, how far above the window the anchor block is in window heights] */
    const inBox = () =>
      page.evaluate(() => {
        const pm = document.querySelector('.editor-scroll .ProseMirror.doc-page')!
        const boxEl = pm.querySelector('.doc-textbox')!
        let anchor: Element = boxEl
        while (anchor.parentElement !== pm) anchor = anchor.parentElement!
        const svg = document.querySelector<SVGSVGElement>('.doc-fmt-spaces')!
        const frame = svg.getBoundingClientRect()
        const scale = frame.width / 100
        const d = Array.from(svg.querySelectorAll('path'), (el) => el.getAttribute('d') ?? '').join(
          '',
        )
        const dots = Array.from(d.matchAll(/M(-?[\d.]+) (-?[\d.]+)a([\d.]+)/g), (m) => [
          frame.left + (Number(m[1]) + Number(m[3])) * scale,
          frame.top + Number(m[2]) * scale,
        ])
        const range = document.createRange()
        const walker = document.createTreeWalker(boxEl, NodeFilter.SHOW_TEXT)
        let spaces = 0
        let dotted = 0
        for (let t = walker.nextNode() as Text | null; t; t = walker.nextNode() as Text | null) {
          for (let i = t.data.indexOf(' '); i !== -1; i = t.data.indexOf(' ', i + 1)) {
            range.setStart(t, i)
            range.setEnd(t, i + 1)
            const r = range.getBoundingClientRect()
            spaces++
            if (dots.some(([x, y]) => x >= r.left && x <= r.right && y >= r.top && y <= r.bottom))
              dotted++
          }
        }
        return [spaces, dotted, -anchor.getBoundingClientRect().bottom / innerHeight]
      })

    // at 200% the box is more than a window below its anchor
    await page.evaluate(() => {
      const slider = document.querySelector<HTMLInputElement>('.zoom-slider')!
      Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!.call(slider, '200')
      slider.dispatchEvent(new Event('input', { bubbles: true }))
      slider.dispatchEvent(new Event('change', { bubbles: true }))
    })
    await expect(page.locator('.zoom-value')).toHaveText('200%')
    // the label rides the target zoom; the canvas applies it a beat later
    // (debounced), and the scroll below reads geometry that only means
    // something at the applied zoom
    await expect
      .poll(
        () =>
          page.evaluate(
            () => (document.querySelector('.doc-zoom') as HTMLElement | null)?.style.zoom ?? '',
          ),
        { message: 'canvas zoom applied' },
      )
      .toBe('2')
    // the box at the bottom of the window, its anchor well above the top
    await page.evaluate(() => {
      const boxEl = document.querySelector('.editor-scroll .ProseMirror.doc-page .doc-textbox')!
      document.querySelector('.editor-scroll')!.scrollTop +=
        boxEl.getBoundingClientRect().bottom - innerHeight + 40
    })
    await expect.poll(async () => (await inBox()).slice(0, 2)).toEqual([8, 8])
    expect((await inBox())[2]).toBeGreaterThan(0.3)

    // an edit repaints only close to the window: the anchor is outside that, the box is not
    await page.evaluate(() => {
      type Pm = { state: { tr: { insertText(t: string, pos: number): unknown } } } & {
        posAtDOM(node: Node, offset: number): number
        dispatch(tr: unknown): void
      }
      const pm = document.querySelector('.editor-scroll .ProseMirror.doc-page')!
      const view = (pm as unknown as { editor: { view: Pm } }).editor.view
      const p = Array.from(pm.querySelectorAll(':scope > p')).find((el) => {
        const r = el.getBoundingClientRect()
        return r.top > innerHeight * 0.3 && r.bottom < innerHeight * 0.6
      })!
      view.dispatch(view.state.tr.insertText('typed here ', view.posAtDOM(p, 0)))
    })
    await expect(page.locator('.doc-page > p', { hasText: 'typed here' })).toHaveCount(1)
    await page.evaluate(
      () => new Promise((done) => requestAnimationFrame(() => requestAnimationFrame(done))),
    )
    const after = await inBox()
    expect(after.slice(0, 2)).toEqual([8, 8])
    expect(after[2]).toBeGreaterThan(0.3)
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    rmSync(dir, { recursive: true, force: true })
  }
})

test('text cut off by a row of fixed height gets no dots', async () => {
  test.setTimeout(120_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-space-clip-')))
  const docPath = join(dir, 'clip.docx')
  const words = (n: number) => Array.from({ length: n }, () => 'word').join(' ')
  writeFileSync(
    docPath,
    await docxWith(
      para(words(12)) +
        '<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>' +
        '<w:tr><w:trPr><w:trHeight w:val="360" w:hRule="exact"/></w:trPr>' +
        `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${para(words(40))}</w:tc></w:tr></w:tbl>` +
        para('end') +
        '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>',
    ),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: VIDEO_DIR,
    openFile: docPath,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://docs/')
    await expect(page.locator('.doc-page td')).toBeVisible({ timeout: 30_000 })
    await page.locator('.doc-page > p', { hasText: 'end' }).click()
    await page.keyboard.press(process.platform === 'darwin' ? 'Meta+8' : 'Control+Shift+8')
    await expect(page.locator('.doc-zoom')).toHaveClass(/\bshow-marks\b/)

    /** spaces that can be seen, spaces that cannot, and how many of each have a dot */
    const count = () =>
      page.evaluate(() => {
        const pm = document.querySelector('.editor-scroll .ProseMirror.doc-page')!
        const svg = document.querySelector<SVGSVGElement>('.doc-fmt-spaces')
        if (!svg) return null
        const frame = svg.getBoundingClientRect()
        const scale = frame.width / 100
        const d = Array.from(svg.querySelectorAll('path'), (el) => el.getAttribute('d') ?? '').join(
          '',
        )
        const dots = Array.from(d.matchAll(/M(-?[\d.]+) (-?[\d.]+)a([\d.]+)/g), (m) => [
          frame.left + (Number(m[1]) + Number(m[3])) * scale,
          frame.top + Number(m[2]) * scale,
        ])
        const range = document.createRange()
        const tally = (blocks: Element[]) => {
          const out = { seen: 0, seenDotted: 0, hidden: 0, hiddenDotted: 0 }
          for (const block of blocks) {
            const walker = document.createTreeWalker(block, NodeFilter.SHOW_TEXT)
            for (
              let t = walker.nextNode() as Text | null;
              t;
              t = walker.nextNode() as Text | null
            ) {
              const parent = t.parentElement!
              for (let i = t.data.indexOf(' '); i !== -1; i = t.data.indexOf(' ', i + 1)) {
                range.setStart(t, i)
                range.setEnd(t, i + 1)
                const r = range.getBoundingClientRect()
                const dot = dots.find(
                  ([x, y]) => x >= r.left && x <= r.right && y >= r.top && y <= r.bottom,
                )
                // where the dot is, or about where it would be
                const [x, y] = dot ?? [r.left + r.width / 2, r.top + r.height * 0.58]
                const hit = document.elementFromPoint(x, y)
                const seen =
                  !!hit &&
                  (hit === parent || (hit.contains(parent) && hit.matches('p, .cell-clip')))
                const dotted = !!dot
                if (seen) out.seen++
                else out.hidden++
                if (dotted) out[seen ? 'seenDotted' : 'hiddenDotted']++
              }
            }
          }
          return out
        }
        return {
          body: tally(Array.from(pm.querySelectorAll(':scope > p'))),
          cell: tally(Array.from(pm.querySelectorAll('td'))),
        }
      })

    await expect
      .poll(async () => {
        const c = await count()
        return (
          !!c &&
          c.body.hidden === 0 &&
          c.body.seenDotted === c.body.seen &&
          c.cell.hidden > 0 &&
          c.cell.hiddenDotted === 0 &&
          c.cell.seen > 0 &&
          c.cell.seenDotted === c.cell.seen
        )
      })
      .toBe(true)
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    rmSync(dir, { recursive: true, force: true })
  }
})
