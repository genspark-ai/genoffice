/**
 * Three places where a Word habit carries over: the hits Find leaves
 * highlighted are a selection a formatting command reaches as a whole, the
 * triangle of a collapsed heading works from the keyboard, and the style area
 * of Draft view names paragraphs in table cells and is dragged wider.
 */
import { test, expect } from '@playwright/test'
import { mkdtempSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'
import { docxWith, para, withWordPart } from './docs-objects-fixture'
import { clickMenu } from './docs-word-acceptance-kit'

const VIDEO_DIR = 'docs-find-hits-style-area-keys'
const MOD = process.platform === 'darwin' ? 'Meta' : 'Control'
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const STYLES =
  `<?xml version="1.0" encoding="UTF-8"?><w:styles ${W}>` +
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
  '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/>' +
  '<w:basedOn w:val="Normal"/><w:pPr><w:keepNext/><w:outlineLvl w:val="0"/></w:pPr>' +
  '<w:rPr><w:b/><w:sz w:val="32"/></w:rPr></w:style></w:styles>'
const heading = (text: string) =>
  `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`
const cell = (...paragraphs: string[]) =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${paragraphs.map(para).join('')}</w:tc>`
const TABLE =
  '<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr>' +
  '<w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>' +
  `<w:tr>${cell('needle cell', 'cell second')}${cell('cell beside')}</w:tr></w:tbl>`
const BODY =
  para('Intro paragraph') +
  heading('Alpha') +
  para('needle one') +
  TABLE +
  para('needle three') +
  heading('Beta') +
  para('Last paragraph')

interface TextNode {
  type?: string
  text?: string
  marks?: { type: string }[]
  content?: TextNode[]
}

test('kept Find hits take one Bold, the collapsed triangle takes Enter, the style area names cell paragraphs and drags wider', async () => {
  test.setTimeout(240_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-find-hits-')))
  const docPath = join(dir, 'leftovers.docx')
  writeFileSync(docPath, await withWordPart(await docxWith(BODY), 'styles', STYLES))
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: VIDEO_DIR,
    openFile: docPath,
  })
  const { app } = launched
  try {
    const page = await waitForPageWithUrl(app, '://docs/')
    await page.waitForFunction(
      () => Boolean((window as never as { __aidocs?: { editor?: unknown } }).__aidocs?.editor),
      undefined,
      { timeout: 30_000 },
    )
    await expect(page.locator('.doc-page p', { hasText: 'Last paragraph' })).toBeVisible({
      timeout: 30_000,
    })
    const focusEditor = async () => {
      await page.evaluate(() =>
        (
          window as never as { __aidocs: { editor: { commands: { focus(): boolean } } } }
        ).__aidocs.editor.commands.focus(),
      )
      await expect
        .poll(() => page.evaluate(() => !!document.activeElement?.closest('.ProseMirror')))
        .toBe(true)
    }
    const boldTexts = () =>
      page.evaluate(() => {
        const out: string[] = []
        const walk = (node: TextNode) => {
          if (node.text && node.marks?.some((mark) => mark.type === 'bold')) out.push(node.text)
          node.content?.forEach(walk)
        }
        walk(
          (
            window as never as { __aidocs: { editor: { getJSON(): TextNode } } }
          ).__aidocs.editor.getJSON(),
        )
        return out
      })

    // ---- Find: the hits kept on the page are selected, and Bold reaches all three ----
    await page.locator('.doc-page p', { hasText: 'Intro paragraph' }).click()
    await clickMenu(app, ['Edit', 'Find', 'Find…'])
    const panel = page.locator('.find-panel')
    await panel.locator('.find-input').first().fill('needle')
    await expect(panel.locator('.find-count')).toHaveText('1/3')
    await panel.locator('input[name="find-highlight-all"]').check()
    await page.keyboard.press('Escape')
    await expect(panel).toHaveCount(0)
    await expect(page.locator('.doc-page .search-hit')).toHaveCount(3)
    // one hit is the live selection, the other two join it
    await expect(page.locator('.doc-page .doc-multi-range')).toHaveCount(2)
    expect(await boldTexts()).toEqual([])
    await focusEditor()
    await page.keyboard.press(`${MOD}+b`)
    await expect.poll(boldTexts).toEqual(['needle', 'needle', 'needle'])
    await page.screenshot({ path: test.info().outputPath('find-hits-bold.png') })
    // a click lets the selection go
    await page.locator('.doc-page p', { hasText: 'Last paragraph' }).click()
    await expect(page.locator('.doc-page .doc-multi-range')).toHaveCount(0)

    // ---- the triangle of a collapsed heading is a tab stop and Enter opens the heading ----
    const body = page.locator('.doc-page p', { hasText: 'needle one' })
    await page.locator('.doc-page h1', { hasText: /^Alpha$/ }).hover()
    await page.locator('.heading-toggle-hover').click()
    await expect(body).toBeHidden()
    const triangle = page.locator('.doc-page .heading-toggle.is-collapsed')
    await expect(triangle).toHaveAttribute('tabindex', '0')
    await triangle.focus()
    await expect(triangle).toBeFocused()
    // Tab leaves the triangle for the heading's text; the heading stays collapsed
    await page.keyboard.press('Tab')
    await expect(triangle).not.toBeFocused()
    await expect
      .poll(() => page.evaluate(() => document.activeElement?.classList.contains('ProseMirror')))
      .toBe(true)
    await expect(body).toBeHidden()
    await triangle.focus()
    await page.keyboard.press('Enter')
    await expect(body).toBeVisible()
    await expect(triangle).toHaveCount(0)
    // the caret is on the heading and nothing was typed into the document
    await expect
      .poll(() => page.evaluate(() => !!document.activeElement?.closest('.ProseMirror')))
      .toBe(true)
    await expect(page.locator('.doc-page h1', { hasText: /^Alpha$/ })).toHaveCount(1)

    // ---- Draft view's style area: a row for each cell paragraph, and a boundary to drag ----
    await app.evaluate(({ webContents }) => {
      for (const wc of webContents.getAllWebContents())
        if (wc.getURL().includes('://docs/')) wc.send('menu:command', 'preferences')
    })
    await page.getByRole('spinbutton', { name: /Style area width/ }).fill('1')
    await page.getByRole('button', { name: 'Close', exact: true }).click()
    await clickMenu(app, ['View', 'Draft'])
    await expect(page.locator('.doc-zoom.view-draft')).toBeVisible()
    // six paragraphs of the body and the two in the first cell; the cell beside shares a line
    const names = page.locator('.style-area-name')
    await expect(names).toHaveCount(8)
    const rows = await page.evaluate(() => {
      const top = (el: Element) => el.getBoundingClientRect().top
      const labels = [...document.querySelectorAll('.style-area-name')].map(top)
      const cellTops = [...document.querySelectorAll('.doc-page td p')].map(top)
      return { labels, cellTops }
    })
    for (const cellTop of rows.cellTops.slice(0, 2))
      expect(rows.labels.some((label) => Math.abs(label - cellTop) < 3)).toBe(true)

    const areaWidth = () =>
      page.evaluate(() =>
        parseFloat(
          getComputedStyle(document.querySelector('.editor-scroll')!).getPropertyValue(
            '--style-area-w',
          ),
        ),
      )
    const start = await areaWidth()
    expect(start).toBeGreaterThan(20)
    const grip = (await page.locator('.style-area-grip').boundingBox())!
    const row = (await names.first().boundingBox())!
    const x = grip.x + grip.width / 2
    const y = row.y + row.height / 2
    await page.mouse.move(x, y)
    await page.mouse.down()
    await page.mouse.move(x + 20, y, { steps: 4 })
    await page.mouse.move(x + 40, y, { steps: 4 })
    await page.mouse.up()
    await expect.poll(areaWidth).toBe(Math.round(start + 40))
    expect(await page.evaluate(() => Number(localStorage.getItem('aidocs.styleAreaWidth')))).toBe(
      Math.round(start + 40) * 15,
    )
    await expect(names).toHaveCount(8)
    await page.screenshot({ path: test.info().outputPath('style-area-dragged.png') })
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    rmSync(dir, { recursive: true, force: true })
    rmSync(launched.userDataDir, { recursive: true, force: true })
  }
})
