/**
 * A header being edited marks its misspelled words itself, as the body does,
 * and its right-click spelling items read and change the header's own text.
 * Spelling…, Next Misspelling and Hyphenation's Manual… go on from the body
 * through the headers, footers and text boxes.
 * New Comment is live at a caret that touches no word.
 */
import { test, expect, type ElectronApplication, type Page } from '@playwright/test'
import JSZip from 'jszip'
import { mkdtempSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'
import { docxWith, para, shapeParagraph, withLanguage } from './docs-objects-fixture'

const VIDEO_DIR = 'docs-proofing-outside-body'
const POLL = { timeout: 20_000, intervals: [250, 500, 1000] }
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const sect = (sideMargin: number) =>
  '<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/>' +
  '<w:pgSz w:w="12240" w:h="15840"/>' +
  `<w:pgMar w:top="1440" w:right="${sideMargin}" w:bottom="1440" w:left="${sideMargin}" w:header="720" w:footer="720" w:gutter="0"/>` +
  '</w:sectPr>'
const IS_MAC = process.platform === 'darwin'

/** a body of `body` under a header reading `header`, long enough for a second page */
async function docxWithHeader(header: string, body: string, sideMargin = 1440): Promise<Buffer> {
  const filler = Array.from({ length: 70 }, (_, i) => para(`Body line ${i + 1}`)).join('')
  const zip = await JSZip.loadAsync(await docxWith(body + filler + sect(sideMargin)))
  zip.file(
    'word/header1.xml',
    `<?xml version="1.0" encoding="UTF-8"?><w:hdr ${W}><w:p><w:r><w:t>${header}</w:t></w:r></w:p></w:hdr>`,
  )
  const patch = async (path: string, close: string, add: string) => {
    const part = (await zip.file(path)!.async('string')).replace(close, add + close)
    zip.file(path, part)
  }
  await patch(
    '[Content_Types].xml',
    '</Types>',
    '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>',
  )
  await patch(
    'word/_rels/document.xml.rels',
    '</Relationships>',
    `<Relationship Id="rIdHeader" Type="${REL}/header" Target="header1.xml"/>`,
  )
  return zip.generateAsync({ type: 'nodebuffer' })
}

/** the words under a red line in the body and in what is open for editing, in the order they stand on the page */
const marked = (page: Page) =>
  page.evaluate(() => {
    const highlight = (CSS as unknown as { highlights: Map<string, Set<Range>> }).highlights.get(
      'docs-spelling',
    )
    // the strips of a header that is not open carry lines of their own
    const closed = (range: Range) =>
      !!range.startContainer.parentElement?.closest('.page-hf:not(.page-hf-editing)')
    return [...(highlight ?? [])]
      .filter((range) => !closed(range))
      .sort((a, b) => a.compareBoundaryPoints(Range.START_TO_START, b))
      .map((range) => range.toString())
      .filter((word) => word !== '')
  })

/** the middle of `word` inside the header editor, in window coordinates */
const wordPoint = (page: Page, word: string) =>
  page.locator('.page-hf-editor').evaluate((root, word) => {
    const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT)
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
      const at = node.textContent!.indexOf(word)
      if (at === -1) continue
      const range = document.createRange()
      range.setStart(node, at)
      range.setEnd(node, at + word.length)
      const box = range.getBoundingClientRect()
      return { x: box.left + box.width / 2, y: box.top + box.height / 2 }
    }
    return null
  }, word)

/** a text box in front of the text reading `text` */
const boxed = (text: string) =>
  shapeParagraph(1, 260, 10, 200, 60).replace(
    '<wps:bodyPr/>',
    `<wps:txbx><w:txbxContent><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/>`,
  )

async function clickMenu(app: ElectronApplication, path: string[]) {
  const click = () =>
    app.evaluate(({ Menu }, path) => {
      let items = Menu.getApplicationMenu()?.items
      let item: Electron.MenuItem | undefined
      for (const label of path) {
        item = items?.find((candidate) => candidate.label === label)
        items = item?.submenu?.items
      }
      if (!item?.enabled) return false
      item.click()
      return true
    }, path)
  await expect.poll(click, { timeout: 15_000 }).toBe(true)
}

/** Word's Next Misspelling chord on the Mac; the command itself where the chord is not bound */
async function nextMisspelling(app: ElectronApplication, page: Page) {
  if (IS_MAC) await page.keyboard.press('Alt+F7')
  else
    await app.evaluate(({ webContents }) => {
      for (const contents of webContents.getAllWebContents())
        if (contents.getURL().includes('://docs/')) contents.send('menu:command', 'spell-next')
    })
  await page.waitForTimeout(300)
}

/** whether the dictionary flags every one of `wrong` and none of `right` */
const dictionaryKnows = (page: Page, wrong: string[], right: string[]) =>
  page.evaluate(
    async ({ wrong, right }) => {
      const api = (window as unknown as { desktop: { spellIsMisspelled?(w: string): boolean } })
        .desktop
      for (let i = 0; i < 40; i++) {
        if (
          wrong.every((w) => api.spellIsMisspelled?.(w) === true) &&
          !right.some((w) => api.spellIsMisspelled?.(w))
        )
          return true
        await new Promise((resolve) => setTimeout(resolve, 500))
      }
      return false
    },
    { wrong, right },
  )

/** the caret to the start of the body */
const caretToStart = (page: Page) =>
  page.evaluate(() => {
    const { editor } = (
      window as unknown as { __aidocs: { editor: import('@tiptap/core').Editor } }
    ).__aidocs
    editor.chain().focus().setTextSelection(1).run()
  })

const selectedText = (page: Page) => page.evaluate(() => window.getSelection()?.toString() ?? '')

const menuItem = (page: Page, label: RegExp) =>
  page.locator('.ctx-menu .ctx-item', { has: page.locator('.ctx-label', { hasText: label }) })

async function open(docPath: string) {
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: VIDEO_DIR,
    openFile: docPath,
  })
  const page = await waitForPageWithUrl(launched.app, '://docs/')
  await expect(page.locator('.doc-page p', { hasText: 'Body line 1' }).first()).toBeVisible({
    timeout: 30_000,
  })
  return { launched, page }
}

test('a header being edited marks its own misspelled words, and its right-click items act on them', async () => {
  test.setTimeout(180_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-proofing-outside-')))
  const docPath = join(dir, 'header.docx')
  writeFileSync(docPath, await docxWithHeader('A hedder with plmokn in it', para('A clean line')))
  const { launched, page } = await open(docPath)
  try {
    const known = await page.evaluate(() => {
      const api = (window as unknown as { desktop: { spellIsMisspelled?(w: string): boolean } })
        .desktop
      return api.spellIsMisspelled?.('plmokn') === true && !api.spellIsMisspelled?.('clean')
    })
    test.skip(!known, 'no dictionary in this environment')

    // the first page's header: nothing is typed, the words came with the file
    const header = page.locator('.page-wrap > .page-hf-header')
    await expect(header).toContainText('A hedder with plmokn in it')
    await header.dblclick()
    const editor = page.locator('.page-hf-editor')
    await expect(editor).toBeVisible()
    await expect(editor).toHaveAttribute('spellcheck', 'false')
    await expect.poll(() => marked(page), POLL).toEqual(['hedder', 'plmokn'])
    await page.screenshot({ path: test.info().outputPath('header-marks.png') })

    // Ignore Once on the header's word takes its line off
    const plmokn = (await wordPoint(page, 'plmokn'))!
    await page.mouse.click(plmokn.x, plmokn.y, { button: 'right' })
    await expect(menuItem(page, /^Ignore All$/)).toBeVisible()
    await expect(menuItem(page, /^Add to Dictionary$/)).toBeVisible()
    await page.screenshot({ path: test.info().outputPath('header-spelling-menu.png') })
    await menuItem(page, /^Ignore Once$/).click()
    await expect.poll(() => marked(page), POLL).toEqual(['hedder'])
    await expect(editor).toBeVisible()

    // a suggestion replaces the word in the header; without one, Ignore All clears it
    const hedder = (await wordPoint(page, 'hedder'))!
    await page.mouse.click(hedder.x, hedder.y, { button: 'right' })
    await expect(menuItem(page, /^Ignore All$/)).toBeVisible()
    const suggestion = page.locator('.ctx-menu [data-ctx="spell-suggestion"]').first()
    if (await suggestion.count()) {
      const to = (await suggestion.locator('.ctx-label').innerText()).trim()
      await suggestion.click()
      await expect(editor).toContainText(`A ${to} with plmokn in it`)
    } else {
      await menuItem(page, /^Ignore All$/).click()
    }
    await expect.poll(() => marked(page), POLL).toEqual([])
    await expect(page.locator('.doc-page p', { hasText: 'A clean line' })).toHaveText(
      'A clean line',
    )

    // a word typed in the header waits for the caret to leave it, then keeps its line
    await page.keyboard.press('End')
    await page.keyboard.type(' wrnog', { delay: 20 })
    expect(await marked(page)).toEqual([])
    await page.keyboard.type(' ', { delay: 20 })
    await expect.poll(() => marked(page), POLL).toEqual(['wrnog'])
    // the pause commits the header and the page is laid out again under it
    await page.waitForTimeout(1200)
    await expect.poll(() => marked(page), POLL).toEqual(['wrnog'])
    await page.keyboard.press('Escape')
    await expect(editor).toHaveCount(0)
    await expect(header).toContainText('wrnog')
    await expect.poll(() => marked(page), POLL).toEqual([])

    // a later page's header strip draws them the same way
    const gapHeader = page.locator('.page-gap-hf.page-hf-header').first()
    await gapHeader.scrollIntoViewIfNeeded()
    await gapHeader.dblclick()
    await expect(gapHeader.locator('.page-hf-editor')).toBeVisible()
    // Ignore Once held after the header closed: the word stays set aside on this page's strip too
    await expect.poll(() => marked(page), POLL).toEqual(['wrnog'])
    const wrnog = (await wordPoint(page, 'wrnog'))!
    await page.mouse.click(wrnog.x, wrnog.y, { button: 'right' })
    await menuItem(page, /^Ignore Once$/).click()
    await expect.poll(() => marked(page), POLL).toEqual([])
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    rmSync(dir, { recursive: true, force: true })
  }
})

test('Spelling… goes on from the body through the header and the text box, and Ignore Once in the header holds after it closes', async () => {
  test.setTimeout(180_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-proofing-outside-')))
  const docPath = join(dir, 'stories.docx')
  writeFileSync(
    docPath,
    await docxWithHeader('A hedder line', para('A bodyy word') + boxed('Box wrnog text')),
  )
  const { launched, page } = await open(docPath)
  try {
    const known = await dictionaryKnows(
      page,
      ['hedder', 'bodyy', 'wrnog', 'zzxq'],
      ['Box', 'line', 'word', 'text', 'Body'],
    )
    test.skip(!known, 'no dictionary in this environment')
    await caretToStart(page)
    await clickMenu(launched.app, ['Tools', 'Spelling and Grammar', 'Spelling and Grammar…'])
    const dialog = page.locator('.spelling-dialog')
    const word = dialog.locator('.spelling-context b')
    const ignoreOnce = dialog.getByRole('button', { name: 'Ignore Once', exact: true })
    const hfEditor = page.locator('.page-hf-editor')

    await expect(word).toHaveText('bodyy')
    await expect(hfEditor).toHaveCount(0)
    await ignoreOnce.click()

    // the body is done: the header opens with its word selected
    await expect(word).toHaveText('hedder')
    await expect(hfEditor).toBeVisible()
    await expect(dialog.locator('.spelling-context')).toHaveText('A hedder line')
    await page.screenshot({ path: test.info().outputPath('spelling-in-header.png') })
    await ignoreOnce.click()

    // then the text box, with the header closed again
    await expect(word).toHaveText('wrnog')
    await expect(hfEditor).toHaveCount(0)
    await page.screenshot({ path: test.info().outputPath('spelling-in-text-box.png') })
    const option = dialog.getByRole('option').first()
    if (await option.count()) {
      const to = (await option.innerText()).trim()
      await dialog.getByRole('button', { name: 'Change', exact: true }).click()
      await expect(page.locator('.doc-page .doc-textbox').first()).toContainText(`Box ${to} text`)
    } else {
      await ignoreOnce.click()
    }
    await expect(dialog.locator('.spelling-done')).toBeVisible()
    await dialog.getByRole('button', { name: 'OK', exact: true }).click()
    await expect(dialog).toBeHidden()

    // the header opened again draws no line under the word set aside, and does under a new one
    await page.locator('.page-wrap > .page-hf-header').dblclick()
    await expect(hfEditor).toBeVisible()
    await page.keyboard.press('End')
    await page.keyboard.type(' zzxq ', { delay: 20 })
    await expect.poll(() => marked(page), POLL).toEqual(['zzxq'])
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    rmSync(dir, { recursive: true, force: true })
  }
})

test('Next Misspelling goes from the body into the header, on to the text box and round to the body', async () => {
  test.setTimeout(180_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-proofing-outside-')))
  const docPath = join(dir, 'next.docx')
  writeFileSync(
    docPath,
    await docxWithHeader('A hedder line', para('A bodyy word') + boxed('Box wrnog text')),
  )
  const { launched, page } = await open(docPath)
  try {
    const known = await dictionaryKnows(
      page,
      ['hedder', 'bodyy', 'wrnog'],
      ['Box', 'line', 'word', 'text', 'Body'],
    )
    test.skip(!known, 'no dictionary in this environment')
    // the open-time respell kick focuses the body and shields keystrokes for a moment
    await page.waitForTimeout(1500)
    const menu = page.locator('.ctx-menu')
    const hfEditor = page.locator('.page-hf-editor')
    await caretToStart(page)

    await nextMisspelling(launched.app, page)
    await expect(menu).toBeVisible()
    await expect.poll(() => selectedText(page)).toBe('bodyy')
    await page.keyboard.press('Escape')
    await expect(menu).toHaveCount(0)

    // nothing more in the body: the header opens on its word, with the word's own menu
    await nextMisspelling(launched.app, page)
    await expect(hfEditor).toBeVisible()
    await expect(menu).toBeVisible()
    await expect.poll(() => selectedText(page)).toBe('hedder')
    await expect(menuItem(page, /^Add to Dictionary$/)).toBeVisible()
    await page.screenshot({ path: test.info().outputPath('next-in-header.png') })
    await menuItem(page, /^Ignore Once$/).click()
    await expect(menu).toHaveCount(0)
    await expect(hfEditor).toBeVisible()

    // from the header on: the text box, and the header closes behind
    await nextMisspelling(launched.app, page)
    await expect(menu).toBeVisible()
    await expect.poll(() => selectedText(page)).toBe('wrnog')
    await expect(hfEditor).toHaveCount(0)
    const suggestion = page.locator('.ctx-menu [data-ctx="spell-suggestion"]').first()
    if (await suggestion.count()) {
      const to = (await suggestion.locator('.ctx-label').innerText()).trim()
      await suggestion.click()
      await expect(page.locator('.doc-page .doc-textbox').first()).toContainText(`Box ${to} text`)
    } else {
      await menuItem(page, /^Ignore Once$/).click()
    }
    await expect(menu).toHaveCount(0)

    // round the end: the body's word again, the header's stays set aside
    await nextMisspelling(launched.app, page)
    await expect(menu).toBeVisible()
    await expect.poll(() => selectedText(page)).toBe('bodyy')
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    rmSync(dir, { recursive: true, force: true })
  }
})

test("Hyphenation's Manual… goes on into the header once the body has no word left to ask about", async () => {
  test.setTimeout(180_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-proofing-outside-')))
  const docPath = join(dir, 'manual.docx')
  const long =
    'lower internationalization of organizational responsibilities demonstrates characteristically ' +
    'disproportionate institutional representation throughout intercontinental telecommunication ' +
    'infrastructure notwithstanding considerable administrative misunderstanding concerning ' +
    'environmental sustainability recommendations and multidisciplinary investigations'
  // a column under 3 in wide: the header's long words reach the end of most lines, the body's lines are short
  writeFileSync(
    docPath,
    await withLanguage(await docxWithHeader(long, para('A short line'), 4100), 'en-US'),
  )
  const { launched, page } = await open(docPath)
  try {
    await clickMenu(launched.app, ['Tools', 'Hyphenation…'])
    await page.locator('.hyphenation-dialog').getByRole('button', { name: 'Manual…' }).click()
    const manual = page.locator('.manual-hyphenation-dialog')
    const word = manual.locator('.manual-hyphenation-word')
    const hfEditor = page.locator('.page-hf-editor')
    await expect(word.locator('.manual-hyphenation-point.active')).toHaveCount(1, {
      timeout: 30_000,
    })
    await expect(word).toHaveAttribute('aria-busy', 'false')
    await expect(hfEditor).toBeVisible()
    const asked = ((await word.textContent()) ?? '').replace(/-/g, '')
    expect(long).toContain(asked)
    await page.screenshot({ path: test.info().outputPath('manual-in-header.png') })

    // Yes: the optional hyphen goes into the header's own text
    await manual.getByRole('button', { name: 'Yes' }).click()
    await expect.poll(() => hfEditor.evaluate((el) => el.textContent ?? '')).toContain('\u00ad')
    // Cancel while more is asked, OK when the header had the last word
    await manual.getByRole('button', { name: /^(Cancel|OK)$/ }).click()
    await expect(manual).toBeHidden()
    // the run is over: the header it opened is closed and no candidates stay in the body
    await expect(hfEditor).toHaveCount(0)
    await expect(page.locator('.doc-page .doc-shy')).toHaveCount(0)
    await expect(page.locator('.page-wrap > .page-hf-header')).toContainText('lower')
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    rmSync(dir, { recursive: true, force: true })
  }
})

test('New Comment is live at a caret that touches no word, and holds on to the word before it', async () => {
  test.setTimeout(120_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-proofing-outside-')))
  const docPath = join(dir, 'comment.docx')
  writeFileSync(
    docPath,
    await docxWithHeader(
      'Plain header',
      '<w:p><w:r><w:t xml:space="preserve">Words  apart here</w:t></w:r></w:p>',
    ),
  )
  const { launched, page } = await open(docPath)
  try {
    // the caret between the two spaces
    await page.locator('.doc-page p', { hasText: 'apart here' }).first().click()
    await page.evaluate(() => {
      const { editor } = (
        window as unknown as { __aidocs: { editor: import('@tiptap/core').Editor } }
      ).__aidocs
      let at = -1
      editor.state.doc.descendants((node, pos) => {
        if (at === -1 && node.isText && node.text!.includes('Words  apart'))
          at = pos + node.text!.indexOf('Words  apart') + 'Words '.length
      })
      editor.chain().focus().setTextSelection(at).run()
    })
    await page.getByRole('button', { name: 'Review', exact: true }).click()
    const newComment = page.locator('.rb-big:not(.rb-group-fold)', { hasText: 'New Comment' })
    await expect(newComment).toBeEnabled()
    await newComment.click()
    const pane = page.locator('.comments-pane')
    await pane.locator('.comment-compose textarea').fill('between two spaces')
    await pane.locator('.comment-compose-actions button.primary').click()
    await expect(pane.locator('.comment-thread').first()).toContainText('between two spaces')
    await expect(page.locator('.doc-page .doc-comment').first()).toHaveText(/^Words$/)
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    rmSync(dir, { recursive: true, force: true })
  }
})
