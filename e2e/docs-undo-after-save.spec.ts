/**
 * Undo reaches back past a save (genoffice#3322). Formatting applied to a
 * stretch of text, then Save, then Undo: the formatting comes off again. The
 * saved file reads back with run properties the editor's own text did not
 * carry yet, which used to count as another document and empty the history.
 */
import { test, expect, type Page } from '@playwright/test'
import { mkdtempSync, realpathSync, rmSync, statSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'
import { docxWith, para } from './docs-objects-fixture'

const VIDEO_DIR = 'docs-undo-after-save'
const RUN_PROPS =
  '<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="24"/><w:lang w:val="en-US"/></w:rPr>'
const DOCS = {
  'plain text': ['alpha bravo charlie', 'delta echo foxtrot'].map(para).join(''),
  'text with a font and a size': `<w:p><w:r>${RUN_PROPS}<w:t>alpha bravo charlie</w:t></w:r></w:p>`,
}
const FORMATS = {
  Bold: 'ControlOrMeta+b',
  Underline: 'ControlOrMeta+u',
  'a larger font size': 'ControlOrMeta+Shift+.',
  'Heading 1': 'ControlOrMeta+Alt+1',
}

/** how the last word of the first paragraph is drawn, and the kind of paragraph it is in */
const lookOf = (page: Page, kindOnly: boolean) =>
  page.evaluate((kindOnly) => {
    const para = document.querySelector('.doc-page p, .doc-page h1')!
    const walker = document.createTreeWalker(para, NodeFilter.SHOW_TEXT)
    let last: Node | null = null
    while (walker.nextNode()) if (walker.currentNode.textContent?.trim()) last = walker.currentNode
    const inner = last!.parentElement!
    let underlined = false
    for (let el: Element | null = inner; el && el !== para; el = el.parentElement)
      underlined ||= getComputedStyle(el).textDecorationLine.includes('underline')
    // the fixture has no styles part: the one a save with a heading writes restyles the text
    if (kindOnly) return para.tagName
    const style = getComputedStyle(inner)
    return [style.fontWeight, underlined, style.fontSize].join(' ')
  }, kindOnly)

for (const [docName, body] of Object.entries(DOCS)) {
  for (const [format, keys] of Object.entries(FORMATS)) {
    test(`Undo after Save takes ${format} back off ${docName}`, async () => {
      test.setTimeout(120_000)
      const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-undo-after-save-')))
      const docPath = join(dir, 'doc.docx')
      writeFileSync(docPath, await docxWith(body))
      const launched = await launchShell({
        onboardingSeen: true,
        videoDir: VIDEO_DIR,
        openFile: docPath,
      })
      try {
        const page = await waitForPageWithUrl(launched.app, '://docs/')
        const first = page.locator('.doc-page p', { hasText: 'alpha' }).first()
        await expect(first).toBeVisible({ timeout: 30_000 })
        await first.dblclick()
        await expect.poll(() => page.evaluate(() => String(getSelection()).trim())).toBe('charlie')
        const look = () => lookOf(page, format === 'Heading 1')
        const before = await look()
        await page.keyboard.press(keys)
        await expect.poll(look).not.toBe(before)
        const formatted = await look()

        const written = statSync(docPath).mtimeMs
        await page.keyboard.press('ControlOrMeta+s')
        await expect
          .poll(() => statSync(docPath).mtimeMs, { timeout: 30_000 })
          .toBeGreaterThan(written)
        // the reload that follows the write is what used to empty the history
        await page.waitForTimeout(1500)
        expect(await look()).toBe(formatted)

        await page.keyboard.press('ControlOrMeta+z')
        await expect.poll(look).toBe(before)
        await page.keyboard.press('ControlOrMeta+Shift+z')
        await expect.poll(look).toBe(formatted)
      } finally {
        await closeAndSaveVideo(launched, VIDEO_DIR)
        rmSync(dir, { recursive: true, force: true })
      }
    })
  }
}
