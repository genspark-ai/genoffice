/**
 * Formatting marks show Word's arrow on every tab (genspark-ai/genoffice#2809):
 * a plain tab, a right tab with a dot leader and a tab in a table cell. The
 * arrow is drawn over the tab's gap, so turning marks on moves nothing.
 */
import { test, expect, type Page } from '@playwright/test'
import { mkdtempSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'
import { docxWith, para } from './docs-objects-fixture'

const VIDEO_DIR = 'docs-tab-formatting-mark'

const TAB = '<w:r><w:tab/></w:r>'
const run = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`
const BODY =
  para('Opening paragraph') +
  `<w:p>${run('Name')}${TAB}${run('Value')}</w:p>` +
  '<w:p><w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="8000"/></w:tabs></w:pPr>' +
  `${run('Chapter one')}${TAB}${run('12')}</w:p>` +
  '<w:tbl><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>' +
  `<w:tc><w:p>${run('Cell')}${TAB}${run('tabbed')}</w:p></w:tc>` +
  `<w:tc>${para('Plain cell')}</w:tc></w:tr></w:tbl>` +
  para('Closing paragraph') +
  '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>'

/** each tab's box and mark, and each paragraph's box, as laid out now */
const tabLayout = (page: Page) =>
  page.evaluate(() => {
    const box = (el: Element) => {
      const r = el.getBoundingClientRect()
      return [Math.round(r.x), Math.round(r.y), Math.round(r.width), Math.round(r.height)]
    }
    const tabs = Array.from(document.querySelectorAll('.doc-page .doc-tab'))
    return {
      tabs: tabs.map(box),
      marks: tabs.map((el) => getComputedStyle(el, '::after').content),
      paras: Array.from(document.querySelectorAll('.doc-page p')).map(box),
    }
  })

test('formatting marks draw an arrow on every tab without moving the text', async () => {
  test.setTimeout(180_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-tabmark-')))
  const docPath = join(dir, 'tabs.docx')
  writeFileSync(docPath, await docxWith(BODY))
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: VIDEO_DIR,
    openFile: docPath,
  })
  try {
    const { app } = launched
    const page = await waitForPageWithUrl(app, '://docs/')
    const canvas = page.locator('.doc-zoom')
    await expect(page.locator('.doc-page p', { hasText: 'Closing paragraph' })).toBeVisible({
      timeout: 30_000,
    })
    // every tab is laid out (the tab-stop pass decorates it)
    await expect(page.locator('.doc-page .doc-tab')).toHaveCount(3, { timeout: 30_000 })
    await expect(canvas).not.toHaveClass(/\bshow-marks\b/)
    const off = await tabLayout(page)
    expect(off.marks).toEqual(['none', 'none', 'none'])

    await page.locator('.doc-page p', { hasText: 'Opening paragraph' }).click()
    await page.keyboard.press(process.platform === 'darwin' ? 'Meta+8' : 'Control+Shift+8')
    await expect(canvas).toHaveClass(/\bshow-marks\b/)
    const on = await tabLayout(page)
    expect(on.marks).toEqual(['"→"', '"→"', '"→"'])
    // the leader still has its dots
    const leader = page.locator('.doc-page .doc-tab-leader-dot')
    await expect(leader).toHaveCount(1)
    expect(await leader.evaluate((el) => getComputedStyle(el, '::before').content)).not.toBe('none')
    // nothing moved: the tabs keep their advance and the lines their height
    expect(on.tabs).toEqual(off.tabs)
    expect(on.paras).toEqual(off.paras)
    // the arrow sits at the start of the tab's gap
    const arrowLeft = await page
      .locator('.doc-page .doc-tab')
      .first()
      .evaluate((el) => {
        const after = getComputedStyle(el, '::after')
        return { position: after.position, left: after.left }
      })
    expect(arrowLeft).toEqual({ position: 'absolute', left: '0px' })
    await page.screenshot({ path: test.info().outputPath('tab-marks.png') })

    await page.keyboard.press(process.platform === 'darwin' ? 'Meta+8' : 'Control+Shift+8')
    await expect(canvas).not.toHaveClass(/\bshow-marks\b/)
    expect((await tabLayout(page)).marks).toEqual(['none', 'none', 'none'])
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    rmSync(dir, { recursive: true, force: true })
  }
})
