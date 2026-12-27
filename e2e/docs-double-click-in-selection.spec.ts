/**
 * A double or triple click that starts on the selection. The editor selects the word or the
 * paragraph itself and calls the browser's handling of that press off; the browser had noted the
 * first press as one on the selection, to be collapsed to a caret on release unless it turned into
 * a drag, and the note outlived the press the editor answered: the release that ended the click
 * left a caret where the word had just been selected, and the next command went to the caret.
 */
import { test, expect, type Page } from '@playwright/test'
import { open, selectParagraph, selectWord } from './docs-word-acceptance-kit'

const VIDEO = 'docs-double-click-in-selection'
const LINE = 'alpha beta gamma'
const BODY =
  `<w:p><w:r><w:t xml:space="preserve">${LINE}</w:t></w:r></w:p>` +
  '<w:p><w:r><w:t>closing words</w:t></w:r></w:p>'

interface Point {
  x: number
  y: number
}

/** the middle of `word` where it is drawn, and the right edge of the block it stands in */
const placeOf = (page: Page, word: string): Promise<Point & { lineEnd: number }> =>
  page.evaluate((word) => {
    const root = document.querySelector('main.editor-scroll .ProseMirror')!
    const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT)
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
      const at = (node.textContent ?? '').indexOf(word)
      if (at < 0) continue
      const range = document.createRange()
      range.setStart(node, at)
      range.setEnd(node, at + word.length)
      const box = range.getBoundingClientRect()
      const block = node.parentElement!.closest('p')!.getBoundingClientRect()
      return { x: box.left + box.width / 2, y: box.top + box.height / 2, lineEnd: block.right }
    }
    throw new Error(`"${word}" is not on the page`)
  }, word)

/** what is selected, as the browser shows it and as the editor holds it */
const selected = (page: Page) =>
  page.evaluate(() => {
    const { editor } = (window as never as { __aidocs: { editor: any } }).__aidocs
    const { from, to } = editor.state.selection
    return { shown: String(getSelection()), held: editor.state.doc.textBetween(from, to) as string }
  })

const both = (text: string) => ({ shown: text, held: text })

// Each click below lands well away from the one before it: two presses close together in place
// and time count as one double or triple click, whatever was meant.
test('a double or triple click that starts on the selection selects the word or the paragraph', async () => {
  test.setTimeout(120_000)
  const s = await open(VIDEO, BODY, 'in-selection.docx')
  const { page } = s
  try {
    await expect(page.locator('.doc-page p', { hasText: LINE }).first()).toBeVisible({
      timeout: 30_000,
    })

    // a word inside a longer selection: the word with the space after it
    await selectParagraph(page, LINE)
    await expect.poll(() => selected(page)).toEqual(both(LINE))
    const beta = await placeOf(page, 'beta')
    await page.mouse.dblclick(beta.x, beta.y)
    await expect.poll(() => selected(page)).toEqual(both('beta '))

    // the word that is the selection already
    await selectWord(page, 'gamma')
    await expect.poll(() => selected(page)).toEqual(both('gamma'))
    const gamma = await placeOf(page, 'gamma')
    await page.mouse.dblclick(gamma.x, gamma.y)
    await expect.poll(() => selected(page)).toEqual(both('gamma'))

    // past the end of the line whose last word is selected: that word again
    await page.mouse.dblclick(gamma.lineEnd - 40, gamma.y)
    await expect.poll(() => selected(page)).toEqual(both('gamma'))

    // a triple click from inside the selection: the whole paragraph
    await selectWord(page, 'alpha')
    await expect.poll(() => selected(page)).toEqual(both('alpha'))
    const alpha = await placeOf(page, 'alpha')
    await page.mouse.click(alpha.x, alpha.y, { clickCount: 3 })
    await expect.poll(() => selected(page)).toEqual(both(LINE))
    await page.screenshot({ path: test.info().outputPath('triple-click-in-selection.png') })
  } finally {
    await s.close()
  }
})
