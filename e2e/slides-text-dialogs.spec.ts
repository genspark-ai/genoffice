import {
  test,
  expect,
  _electron as electron,
  type ElectronApplication,
  type Page,
} from '@playwright/test'
import { mkdtemp, readFile, writeFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { createRequire } from 'node:module'
import JSZip from 'jszip'
import type { SlidesApi } from '../apps/slides/src/shared/ipc'
import { holdEvaluations } from './helpers'

declare global {
  interface Window {
    slidesApi: SlidesApi
  }
}

/**
 * Format ▸ Font…, Paragraph… and Columns…, as PowerPoint has them: each acts
 * on the selected text shape, or on the text being typed without leaving it,
 * and what it sets is in the saved file.
 *
 * The dialogs are opened from the application menu, which is the same at
 * every window width. The rectangle is centred on the slide so a click at the
 * stage centre selects it without canvas coordinate arithmetic.
 */

const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const WORDS = 'Alpha beta gamma delta epsilon zeta eta theta iota kappa lambda mu'
// long enough to run over into a second column
const LONG = Array.from({ length: 4 }, () => WORDS).join(' ')

async function buildPptx(path: string, words: string, grouped = false): Promise<void> {
  const box =
    '<p:sp><p:nvSpPr><p:cNvPr id="4" name="Box"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
    '<p:spPr><a:xfrm><a:off x="2514600" y="1143000"/><a:ext cx="4114800" cy="2857500"/></a:xfrm>' +
    '<a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="DDEBF7"/></a:solidFill></p:spPr>' +
    '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1800">' +
    '<a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:latin typeface="Arial"/></a:rPr>' +
    `<a:t>${words}</a:t></a:r></a:p></p:txBody>` +
    '</p:sp>'
  // the same box as one of two members of a group whose child space is the slide's
  const group =
    '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="2" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
    '<p:grpSpPr><a:xfrm><a:off x="914400" y="1143000"/><a:ext cx="5715000" cy="2857500"/>' +
    '<a:chOff x="914400" y="1143000"/><a:chExt cx="5715000" cy="2857500"/></a:xfrm></p:grpSpPr>' +
    '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Side"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
    '<p:spPr><a:xfrm><a:off x="914400" y="1143000"/><a:ext cx="914400" cy="914400"/></a:xfrm>' +
    '<a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="F4B183"/></a:solidFill></p:spPr>' +
    '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>' +
    box +
    '</p:grpSp>'
  const slide =
    `<?xml version="1.0"?><p:sld ${P} ${R} ${A}><p:cSld><p:spTree>` +
    '<p:nvGrpSpPr/><p:grpSpPr/>' +
    (grouped ? group : box) +
    '</p:spTree></p:cSld></p:sld>'
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>' +
      '<Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>' +
      '</Types>',
  )
  zip.file(
    '_rels/.rels',
    `<?xml version="1.0"?><Relationships xmlns="${RELS}">` +
      `<Relationship Id="rId1" Type="${OFFICE_DOC}/officeDocument" Target="ppt/presentation.xml"/>` +
      '</Relationships>',
  )
  zip.file(
    'ppt/presentation.xml',
    `<?xml version="1.0"?><p:presentation ${P} ${R} ${A}>` +
      '<p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst>' +
      '<p:sldSz cx="9144000" cy="5143500"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>',
  )
  zip.file(
    'ppt/_rels/presentation.xml.rels',
    `<?xml version="1.0"?><Relationships xmlns="${RELS}">` +
      `<Relationship Id="rId1" Type="${OFFICE_DOC}/slide" Target="slides/slide1.xml"/>` +
      '</Relationships>',
  )
  zip.file('ppt/slides/slide1.xml', slide)
  await writeFile(path, await zip.generateAsync({ type: 'nodebuffer' }))
}

interface Deck {
  app: ElectronApplication
  page: Page
  dir: string
  pptx: string
}

async function openDeck(words = WORDS, grouped = false): Promise<Deck> {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-text-dialogs-'))
  const pptx = join(dir, 'deck.pptx')
  await buildPptx(pptx, words, grouped)
  const require = createRequire(resolve('apps/slides/package.json'))
  const { ELECTRON_RUN_AS_NODE: _node, ...env } = process.env
  const app = await electron.launch({
    executablePath: require('electron'),
    args: [
      ...(process.platform === 'linux' ? ['--no-sandbox', '--disable-gpu'] : []),
      resolve('apps/slides'),
      pptx,
    ],
    env: { ...env, GENOFFICE_USER_DATA: join(dir, 'user-data'), GENOFFICE_LANG: 'en' },
  })
  holdEvaluations(app)
  const page = await app.firstWindow()
  await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
  return { app, page, dir, pptx }
}

async function closeDeck({ app, dir }: Deck): Promise<void> {
  // closing waits on the unsaved-changes prompt when a case failed before it saved
  try {
    app.process().kill('SIGKILL')
  } catch {
    // already gone
  }
  await rm(dir, { recursive: true, force: true }).catch(() => {})
}

/** Format ▸ <label> in the application menu; the item must be live */
async function openFromFormatMenu(deck: Deck, label: string): Promise<void> {
  await expect
    .poll(() =>
      deck.app.evaluate(({ Menu }, label) => {
        const format = Menu.getApplicationMenu()?.items.find((item) => item.label === 'Format')
        const item = format?.submenu?.items.find((entry) => entry.label === label)
        if (!item?.enabled) return false
        item.click()
        return true
      }, label),
    )
    .toBe(true)
  await expect(deck.page.locator('.modal')).toBeVisible()
}

/** the box's XML in the saved file; saving also keeps the close prompt away */
async function savedBox(deck: Deck): Promise<string> {
  await deck.page.evaluate(() => window.slidesApi.save())
  const zip = await JSZip.loadAsync(await readFile(deck.pptx))
  return zip.file('ppt/slides/slide1.xml')!.async('string')
}

const boxText = (page: Page) =>
  page.evaluate(async () => {
    const node = (await window.slidesApi.getRenderSlides())?.[0]?.nodes[0]
    return node && 'text' in node ? node.text : undefined
  })

const ok = (page: Page) => page.locator('.modal .modal-actions button.primary').click()

/** a list or colour field of the open dialog, and a text field */
const list = (page: Page, name: string) =>
  page.locator('.modal').getByRole('button', { name, exact: true })
const field = (page: Page, name: string) =>
  page.locator('.modal').getByRole('textbox', { name, exact: true })

/** pick an entry of a list by its value: the underline styles are drawn, not named */
async function choose(page: Page, name: string, value: string): Promise<void> {
  await list(page, name).click()
  await page.locator(`.modal [role="option"][data-value="${value}"]`).click()
}

/** two frames on: the page has drawn the slide the last edit sent back, which a dialog opens from */
const drawn = (page: Page) =>
  page.evaluate(
    () =>
      new Promise<void>((done) => requestAnimationFrame(() => requestAnimationFrame(() => done()))),
  )

test('Format > Font sets the selected shape, then the text selection without leaving the edit', async () => {
  test.setTimeout(180_000)
  const deck = await openDeck()
  const { page } = deck
  try {
    const modal = page.locator('.modal')
    await page.locator('.stage-wrap').first().click()

    await openFromFormatMenu(deck, 'Font…')
    await choose(page, 'Font style', 'boldItalic')
    await field(page, 'Font size').fill('24')
    await modal.getByLabel('Strikethrough', { exact: true }).check()
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-font-dialog.png' })
    await ok(page)
    await expect(modal).toHaveCount(0)

    let xml = await savedBox(deck)
    expect(xml).toMatch(/<a:rPr[^>]*\bsz="2400"/)
    expect(xml).toMatch(/<a:rPr[^>]*\bb="1"/)
    expect(xml).toMatch(/<a:rPr[^>]*\bi="1"/)
    expect(xml).toMatch(/<a:rPr[^>]*\bstrike="sngStrike"/)
    expect(xml).toContain(WORDS)

    // typing replaces the text; the dialog then acts on the selection and the edit stays open
    await page.keyboard.type('abc def')
    const editor = page.locator('.slide-text-editor')
    await expect(editor).toBeFocused()
    await page.keyboard.press('ControlOrMeta+a')
    await openFromFormatMenu(deck, 'Font…')
    await choose(page, 'Underline style', 'sng')
    await ok(page)
    await expect(modal).toHaveCount(0)
    await expect(editor).toBeFocused()
    await expect(editor).toHaveText('abc def')

    await page.keyboard.press('ArrowRight')
    await page.keyboard.type(' ghi')
    await page.keyboard.press('Escape')
    await expect(editor).toHaveCount(0)
    xml = await savedBox(deck)
    expect(xml).toContain('abc def')
    expect(xml).toContain('ghi')
    expect(xml).toMatch(/<a:rPr[^>]*\bu="sng"/)
  } finally {
    await closeDeck(deck)
  }
})

/** select one word of the text being typed */
const selectTyped = (page: Page, word: string) =>
  page.evaluate((word) => {
    const root = document.querySelector('.slide-text-editor')!
    const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT)
    const texts: Text[] = []
    for (let n = walker.nextNode(); n; n = walker.nextNode()) texts.push(n as Text)
    const from = texts
      .map((t) => t.data)
      .join('')
      .indexOf(word)
    const at = (offset: number, end: boolean): [Text, number] => {
      let seen = 0
      for (const t of texts) {
        if (offset < seen + t.data.length || (end && offset === seen + t.data.length))
          return [t, offset - seen]
        seen += t.data.length
      }
      throw new Error(`"${word}" is not in the text being typed`)
    }
    const range = document.createRange()
    range.setStart(...at(from, false))
    range.setEnd(...at(from + word.length, true))
    const selection = window.getSelection()!
    selection.removeAllRanges()
    selection.addRange(range)
  }, word)

/** the <a:r> holding exactly this text */
const runOf = (xml: string, text: string) =>
  xml.split('<a:r>').find((run) => run.includes(`<a:t>${text}</a:t>`)) ?? ''

test('Format > Font sets casing, an underline style with a colour and a double strikethrough on words being typed', async () => {
  test.setTimeout(180_000)
  const deck = await openDeck()
  const { page } = deck
  try {
    const modal = page.locator('.modal')
    await page.locator('.stage-wrap').first().click()
    await page.keyboard.type('abc def ghi')
    const editor = page.locator('.slide-text-editor')
    await expect(editor).toBeFocused()

    await selectTyped(page, 'def')
    await openFromFormatMenu(deck, 'Font…')
    // what could not be set while typing is live, and opens with the selection's own state
    await expect(modal.getByLabel('Small caps', { exact: true })).not.toBeChecked()
    await modal.getByLabel('Small caps', { exact: true }).check()
    await ok(page)
    await expect(modal).toHaveCount(0)
    await expect(editor).toBeFocused()
    // the letters stay the ones typed: casing is shown, not written into the text
    await expect(editor).toHaveText('abc def ghi')
    await expect(editor.locator('[data-cap="small"]')).toHaveText('def')

    await selectTyped(page, 'ghi')
    await openFromFormatMenu(deck, 'Font…')
    await expect(modal.getByLabel('Small caps', { exact: true })).not.toBeChecked()
    await choose(page, 'Underline style', 'wavy')
    await expect(list(page, 'Underline color')).toHaveText('Automatic')
    await list(page, 'Underline color').click()
    await modal.locator('.gcp-more input').fill('#00aa00')
    await list(page, 'Underline color').click()
    await expect(modal.locator('.gcp-palette')).toHaveCount(0)
    await modal.getByLabel('Double strikethrough', { exact: true }).check()
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-font-dialog-runs.png' })
    await ok(page)
    await expect(modal).toHaveCount(0)
    await expect(editor).toBeFocused()
    await expect(editor).toHaveText('abc def ghi')

    // the dialog reopens on the same words with what was set
    await selectTyped(page, 'ghi')
    await openFromFormatMenu(deck, 'Font…')
    await expect(list(page, 'Underline style')).toHaveAttribute('data-value', 'wavy')
    await expect(list(page, 'Underline color')).toHaveAttribute('data-value', '00AA00')
    await expect(modal.getByLabel('Double strikethrough', { exact: true })).toBeChecked()
    await expect(modal.getByLabel('Strikethrough', { exact: true })).not.toBeChecked()
    await page.keyboard.press('Escape')
    await expect(modal).toHaveCount(0)

    await page.keyboard.press('Escape')
    await expect(editor).toHaveCount(0)
    const check = (xml: string, last: string) => {
      expect(runOf(xml, 'def')).toMatch(/<a:rPr[^>]*\bcap="small"/)
      const styled = runOf(xml, last)
      expect(styled).toMatch(/<a:rPr[^>]*\bu="wavy"/)
      expect(styled).toMatch(/<a:rPr[^>]*\bstrike="dblStrike"/)
      expect(styled).toContain(
        '<a:uFill><a:solidFill><a:srgbClr val="00AA00"/></a:solidFill></a:uFill>',
      )
      expect(styled).not.toMatch(/\bcap="small"/)
      const plain = runOf(xml, 'abc ')
      expect(plain).not.toMatch(/\bcap=|\bu="wavy"|dblStrike|a:uFill/)
    }
    check(await savedBox(deck), 'ghi')

    // the slide draws the casing from the letters the file holds, and the lines in their styles
    const runs = ((await boxText(page))?.lines ?? []).flatMap((line) => line.runs)
    expect(runs.find((r) => r.text === 'DEF')).toMatchObject({ cap: 'small', srcText: 'def' })
    expect(runs.find((r) => r.text === 'ghi')).toMatchObject({
      underlineStyle: 'wavy',
      underlineColor: '#00AA00',
      strikeDouble: true,
    })

    // a second edit of the same text leaves all of it as set
    await drawn(page)
    await page.keyboard.press('F2')
    await expect(editor).toBeFocused()
    await expect(editor).toHaveText('abc def ghi')
    await page.keyboard.press('ArrowRight')
    await page.keyboard.type('!')
    await page.keyboard.press('Escape')
    await expect(editor).toHaveCount(0)
    check(await savedBox(deck), 'ghi!')
  } finally {
    await closeDeck(deck)
  }
})

test('Format > Paragraph sets alignment, spacing and line spacing in one step', async () => {
  test.setTimeout(180_000)
  const deck = await openDeck()
  const { page } = deck
  try {
    const modal = page.locator('.modal')
    await page.locator('.stage-wrap').first().click()

    await openFromFormatMenu(deck, 'Paragraph…')
    // the dialog opens with what the paragraph has
    await expect(list(page, 'Special')).toHaveAttribute('data-value', 'none')
    await expect(field(page, 'Before')).toHaveValue('0')
    await expect(list(page, 'Line Spacing')).toHaveAttribute('data-value', 'single')
    await choose(page, 'Alignment', 'right')
    await field(page, 'Before').fill('6')
    await field(page, 'After').fill('12')
    await choose(page, 'Line Spacing', 'multiple')
    await field(page, 'At').fill('1.5')
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-paragraph-dialog.png' })
    await ok(page)
    await expect(modal).toHaveCount(0)

    const xml = await savedBox(deck)
    expect(xml).toMatch(/<a:pPr[^>]*\balgn="r"/)
    expect(xml).toContain('<a:lnSpc><a:spcPct val="150000"/></a:lnSpc>')
    expect(xml).toContain('<a:spcBef><a:spcPts val="600"/></a:spcBef>')
    expect(xml).toContain('<a:spcAft><a:spcPts val="1200"/></a:spcAft>')

    // one dialog, one undo step
    await page
      .locator('.stage-wrap')
      .first()
      .click({ position: { x: 5, y: 5 } })
    await page.keyboard.press('ControlOrMeta+z')
    await expect.poll(async () => (await savedBox(deck)).includes('<a:lnSpc>')).toBe(false)
    expect(await savedBox(deck)).not.toMatch(/<a:pPr[^>]*\balgn="r"/)
  } finally {
    await closeDeck(deck)
  }
})

test('Format > Paragraph indents the text and sets an exact line spacing; Font sets casing and character spacing', async () => {
  test.setTimeout(180_000)
  const deck = await openDeck()
  const { page } = deck
  try {
    const modal = page.locator('.modal')
    await page.locator('.stage-wrap').first().click()

    await openFromFormatMenu(deck, 'Paragraph…')
    await field(page, 'Before text').fill('0.5 in')
    await choose(page, 'Special', 'hanging')
    await field(page, 'By').fill('0.25 in')
    await choose(page, 'Line Spacing', 'exactly')
    await field(page, 'At').fill('20')
    await ok(page)
    await expect(modal).toHaveCount(0)

    let xml = await savedBox(deck)
    expect(xml).toMatch(/<a:pPr[^>]*\bmarL="685800"/)
    expect(xml).toMatch(/<a:pPr[^>]*\bindent="-228600"/)
    expect(xml).toContain('<a:lnSpc><a:spcPts val="2000"/></a:lnSpc>')

    // the dialog reopens with what was set
    await drawn(page)
    await openFromFormatMenu(deck, 'Paragraph…')
    await expect(list(page, 'Special')).toHaveAttribute('data-value', 'hanging')
    await expect(list(page, 'Line Spacing')).toHaveAttribute('data-value', 'exactly')
    await expect(field(page, 'At')).toHaveValue('20')
    await page.keyboard.press('Escape')
    await expect(modal).toHaveCount(0)

    // while typing, the dialog acts on the paragraph being typed in and the edit stays open
    await page.keyboard.type('abc')
    const editor = page.locator('.slide-text-editor')
    await expect(editor).toBeFocused()
    await openFromFormatMenu(deck, 'Paragraph…')
    await field(page, 'Before text').fill('1 in')
    await field(page, 'At').fill('24')
    await ok(page)
    await expect(modal).toHaveCount(0)
    await expect(editor).toBeFocused()
    await expect(editor).toHaveText('abc')
    await page.keyboard.press('Escape')
    await expect(editor).toHaveCount(0)
    xml = await savedBox(deck)
    expect(xml).toContain('abc')
    expect(xml).toMatch(/<a:pPr[^>]*\bmarL="1143000"/)
    expect(xml).toMatch(/<a:pPr[^>]*\bindent="-228600"/)
    expect(xml).toContain('<a:lnSpc><a:spcPts val="2400"/></a:lnSpc>')

    await drawn(page)
    await openFromFormatMenu(deck, 'Font…')
    await modal.locator('label', { hasText: 'Small caps' }).locator('input').check()
    await modal.getByRole('tab', { name: 'Character Spacing' }).click()
    await choose(page, 'Spacing', 'expanded')
    await field(page, 'By').fill('2')
    await ok(page)
    await expect(modal).toHaveCount(0)

    xml = await savedBox(deck)
    expect(xml).toMatch(/<a:rPr[^>]*\bcap="small"/)
    expect(xml).toMatch(/<a:rPr[^>]*\bspc="200"/)
    expect(xml).toContain('abc')

    await drawn(page)
    await openFromFormatMenu(deck, 'Font…')
    await expect(modal.locator('label', { hasText: 'Small caps' }).locator('input')).toBeChecked()
    await modal.getByLabel('All caps', { exact: true }).check()
    await ok(page)
    await expect(modal).toHaveCount(0)
    expect(await savedBox(deck)).toMatch(/<a:rPr[^>]*\bcap="all"/)

    // Use kerning for fonts: on from 12 points until the text says otherwise
    await drawn(page)
    await openFromFormatMenu(deck, 'Font…')
    await modal.getByRole('tab', { name: 'Character Spacing' }).click()
    const kerning = modal.getByRole('checkbox', { name: 'Use kerning for fonts' })
    const from = modal.getByRole('textbox', { name: 'Use kerning for fonts' })
    await expect(kerning).toBeChecked()
    await expect(from).toHaveValue('12')
    await expect(modal.locator('.dlg-kerning')).toContainText('points and above')
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-font-dialog-kerning.png' })
    await kerning.uncheck()
    await expect(from).toBeDisabled()
    await ok(page)
    await expect(modal).toHaveCount(0)
    expect(await savedBox(deck)).toMatch(/<a:rPr[^>]*\bkern="0"/)

    await drawn(page)
    await openFromFormatMenu(deck, 'Font…')
    await modal.getByRole('tab', { name: 'Character Spacing' }).click()
    await expect(kerning).not.toBeChecked()
    await kerning.check()
    await from.fill('18')
    await ok(page)
    await expect(modal).toHaveCount(0)
    expect(await savedBox(deck)).toMatch(/<a:rPr[^>]*\bkern="1800"/)
  } finally {
    await closeDeck(deck)
  }
})

test('Format > Columns flows the text in columns, and the dialog reopens with them', async () => {
  test.setTimeout(180_000)
  const deck = await openDeck(LONG)
  const { page } = deck
  try {
    const modal = page.locator('.modal')
    await page.locator('.stage-wrap').first().click()
    expect((await boxText(page))?.columns).toBeUndefined()

    await openFromFormatMenu(deck, 'Columns…')
    await expect(modal.locator('input[type="number"]')).toHaveValue('1')
    await modal.locator('input[type="number"]').fill('2')
    await modal.locator('input[inputmode="decimal"]').fill('0.5 in')
    await ok(page)
    await expect(modal).toHaveCount(0)
    await expect
      .poll(async () => (await boxText(page))?.columns)
      .toEqual({
        count: 2,
        gapEmu: 457200,
      })
    // text being typed is committed and the edit closed, so the slide shows the columns
    await expect(page.locator('.slide-text-editor')).toHaveCount(0)
    const starts = ((await boxText(page))?.lines ?? []).map((line) => Math.round(line.runs[0]!.x))
    expect(new Set(starts).size).toBe(2)
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-columns-two.png' })

    const xml = await savedBox(deck)
    expect(xml).toMatch(/<a:bodyPr[^>]*\bnumCol="2"/)
    expect(xml).toMatch(/<a:bodyPr[^>]*\bspcCol="457200"/)

    await openFromFormatMenu(deck, 'Columns…')
    await expect(modal.locator('input[type="number"]')).toHaveValue('2')
    await modal.locator('input[type="number"]').fill('1')
    await ok(page)
    await expect.poll(async () => (await boxText(page))?.columns).toBeUndefined()
    expect(await savedBox(deck)).not.toMatch(/numCol=|spcCol=/)
  } finally {
    await closeDeck(deck)
  }
})

test('Format > Columns reaches a shape inside a group', async () => {
  test.setTimeout(180_000)
  const deck = await openDeck(LONG, true)
  const { page } = deck
  try {
    const modal = page.locator('.modal')
    const member = () =>
      page.evaluate(async () => {
        const group = (await window.slidesApi.getRenderSlides())?.[0]?.nodes[0]
        const box = group && 'children' in group ? group.children[1] : undefined
        return box && 'text' in box ? box.text?.columns : undefined
      })
    // the first click takes the group, the second its member under the pointer
    const stage = page.locator('.stage-wrap').first()
    await stage.click()
    await stage.click()

    await openFromFormatMenu(deck, 'Columns…')
    await modal.locator('input[type="number"]').fill('2')
    await modal.locator('input[inputmode="decimal"]').fill('0.25 in')
    await ok(page)
    await expect(modal).toHaveCount(0)
    await expect.poll(member).toEqual({ count: 2, gapEmu: 228600 })
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-columns-in-group.png' })

    const xml = await savedBox(deck)
    expect(xml.match(/numCol="2"/g)).toHaveLength(1)
    const boxBody = /name="Box"[\s\S]*?(<a:bodyPr[^>]*>)/.exec(xml)?.[1]
    expect(boxBody).toMatch(/\bnumCol="2"/)
    expect(boxBody).toMatch(/\bspcCol="228600"/)
    expect(xml).toContain('<p:grpSp>')
  } finally {
    await closeDeck(deck)
  }
})
