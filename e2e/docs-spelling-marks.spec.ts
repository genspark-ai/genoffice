/**
 * The red lines under misspelled words are drawn by the page, so the words a
 * file came with have one without anyone typing next to them. They are a CSS
 * highlight: the test reads which words it covers.
 */
import { test, expect, type Page } from '@playwright/test'
import { mkdtempSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'
import { docxWith, para } from './docs-objects-fixture'

const VIDEO_DIR = 'docs-spelling-marks'
const POLL = { timeout: 20_000, intervals: [250, 500, 1000] }

/** the words under a red line, in the order they stand on the page */
const marked = (page: Page) =>
  page.evaluate(() => {
    const highlight = (CSS as unknown as { highlights: Map<string, Set<Range>> }).highlights.get(
      'docs-spelling',
    )
    return [...(highlight ?? [])]
      .sort((a, b) => a.compareBoundaryPoints(Range.START_TO_START, b))
      .map((range) => range.toString())
  })

test('misspelled words of an opened file are marked; typing, Ignore Once and the Spelling button follow', async () => {
  test.setTimeout(180_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-spelling-marks-')))
  const docPath = join(dir, 'marks.docx')
  writeFileSync(
    docPath,
    await docxWith(para('First the mispeled word and plmokn here.') + para('A clean line')),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: VIDEO_DIR,
    openFile: docPath,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://docs/')
    await expect(page.locator('.doc-page p', { hasText: 'mispeled' })).toBeVisible({
      timeout: 30_000,
    })
    const known = await page.evaluate(() => {
      const api = (window as unknown as { desktop: { spellIsMisspelled?(w: string): boolean } })
        .desktop
      return api.spellIsMisspelled?.('mispeled') === true && !api.spellIsMisspelled?.('clean')
    })
    test.skip(!known, 'no dictionary in this environment')

    // nothing was typed: the words came with the file
    await expect.poll(() => marked(page), POLL).toEqual(['mispeled', 'plmokn'])
    await page.screenshot({ path: test.info().outputPath('marks-on-open.png') })

    // the word being typed waits for the caret to leave it
    await page.evaluate(() => {
      const { editor } = (
        window as unknown as { __aidocs: { editor: import('@tiptap/core').Editor } }
      ).__aidocs
      editor
        .chain()
        .focus()
        .setTextSelection(editor.state.doc.content.size - 1)
        .run()
    })
    await page.keyboard.type(' wrnog', { delay: 20 })
    await expect(page.locator('.doc-page p', { hasText: 'A clean line wrnog' })).toBeVisible()
    expect(await marked(page)).toEqual(['mispeled', 'plmokn'])
    await page.keyboard.type(' ', { delay: 20 })
    await expect.poll(() => marked(page), POLL).toEqual(['mispeled', 'plmokn', 'wrnog'])

    // Ignore Once takes the line off that word
    await page.locator('.doc-page p', { hasText: 'plmokn' }).evaluate((p) => {
      const node = [...p.querySelectorAll('*'), p]
        .flatMap((el) => [...el.childNodes])
        .find((n) => n.nodeType === 3 && n.textContent!.includes('plmokn'))!
      const range = document.createRange()
      const at = node.textContent!.indexOf('plmokn')
      range.setStart(node, at)
      range.setEnd(node, at + 6)
      const box = range.getBoundingClientRect()
      ;(window as unknown as { __at: { x: number; y: number } }).__at = {
        x: box.left + box.width / 2,
        y: box.top + box.height / 2,
      }
    })
    const at = await page.evaluate(
      () => (window as unknown as { __at: { x: number; y: number } }).__at,
    )
    await page.mouse.click(at.x, at.y, { button: 'right' })
    await page
      .locator('.ctx-menu .ctx-item', {
        has: page.locator('.ctx-label', { hasText: /^Ignore Once$/ }),
      })
      .click()
    await expect.poll(() => marked(page), POLL).toEqual(['mispeled', 'wrnog'])

    // Review > Spelling off: no lines; on again: they are back with no typing
    await page.getByRole('button', { name: 'Review' }).click()
    const spelling = page.getByRole('button', { name: 'Spelling' })
    await spelling.click()
    await expect.poll(() => marked(page), POLL).toEqual([])
    await spelling.click()
    await expect.poll(() => marked(page), POLL).toEqual(['mispeled', 'wrnog'])
    await page.screenshot({ path: test.info().outputPath('marks-back-on.png') })
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    rmSync(dir, { recursive: true, force: true })
  }
})

const CONSONANTS = 'bcdfghjklmnpqrstvwxz'
/** a made-up word no dictionary holds, different for every number */
const madeUp = (n: number) => {
  let word = 'zq'
  for (let rest = n + 400; rest > 0; rest = Math.floor(rest / 20)) word += CONSONANTS[rest % 20]
  return word
}
const madeUpWords = (first: number, count: number) =>
  Array.from({ length: count }, (_, i) => madeUp(first + i)).join(' ')

test('typing in a document where nearly every word is marked stays quick, and the marks are right after it', async () => {
  test.setTimeout(240_000)
  const PARAGRAPHS = 40
  const WORDS = 50
  const KEYS = 400
  // the bound is loose on purpose: before the marks were kept up change by change, a key in such
  // a document cost about 0.1 to 0.2 s on the CI runners
  const MOST_MS = 40_000
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-spelling-typing-')))
  const docPath = join(dir, 'marked-everywhere.docx')
  writeFileSync(
    docPath,
    await docxWith(
      Array.from({ length: PARAGRAPHS }, (_, p) => para(madeUpWords(p * WORDS, WORDS))).join(''),
    ),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: VIDEO_DIR,
    openFile: docPath,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://docs/')
    const first = page.locator('.doc-page p', { hasText: madeUp(0) }).first()
    await expect(first).toBeVisible({ timeout: 30_000 })
    const known = await page.evaluate(
      (word) =>
        (
          window as unknown as { desktop: { spellIsMisspelled?(w: string): boolean } }
        ).desktop.spellIsMisspelled?.(word) === true,
      madeUp(0),
    )
    test.skip(!known, 'no dictionary in this environment')
    await expect(page.getByRole('button', { name: 'Review' })).toBeVisible()
    await expect.poll(async () => (await marked(page)).length, POLL).toBeGreaterThan(3 * WORDS)

    let typed = ''
    for (let n = 0; typed.length < KEYS; n++) typed += madeUp(5000 + n) + ' '
    await first.click({ position: { x: 8, y: 8 } })
    await page.keyboard.press('Home')
    const started = Date.now()
    await page.keyboard.type(typed, { delay: 2 })
    await expect(first).toContainText(typed.trim(), { timeout: 120_000 })
    const took = Date.now() - started
    const summary = `${typed.length} keys with ${(await marked(page)).length} words marked: ${took} ms`
    console.log(`[spelling-marks typing] ${summary}`)
    test.info().annotations.push({ type: 'typing', description: summary })
    expect(took, summary).toBeLessThan(MOST_MS)

    // every misspelled word of the first paragraphs has its line, once, the typed ones included
    const expected = await page.evaluate((lead) => {
      const api = (window as unknown as { desktop: { spellIsMisspelled(w: string): boolean } })
        .desktop
      const paragraphs = [...document.querySelectorAll('.doc-page p')]
      const from = paragraphs.findIndex((p) => p.textContent!.includes(lead))
      return paragraphs
        .slice(from, from + 3)
        .flatMap((p) => p.textContent!.match(/\p{L}+/gu) ?? [])
        .filter((word) => api.spellIsMisspelled(word))
    }, madeUp(5000))
    expect(expected.length).toBeGreaterThanOrEqual(3 * WORDS + typed.trim().split(' ').length)
    await expect
      .poll(async () => (await marked(page)).slice(0, expected.length), POLL)
      .toEqual(expected)
    const all = await marked(page)
    expect(all.length).toBeLessThanOrEqual(2000)
    expect(all.every((word) => /^zq[a-z]+$/.test(word))).toBe(true)
    const places = await page.evaluate(() => {
      const highlight = (CSS as unknown as { highlights: Map<string, Set<Range>> }).highlights.get(
        'docs-spelling',
      )!
      const seen = new Map<Node, Set<number>>()
      for (const range of highlight) {
        const at = seen.get(range.startContainer) ?? new Set<number>()
        seen.set(range.startContainer, at.add(range.startOffset))
      }
      let distinct = 0
      for (const at of seen.values()) distinct += at.size
      return { ranges: highlight.size, distinct }
    })
    expect(places.distinct).toBe(places.ranges)
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    rmSync(dir, { recursive: true, force: true })
  }
})
