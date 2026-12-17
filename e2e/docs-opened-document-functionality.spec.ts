import { expect, test, type Locator, type Page } from '@playwright/test'
import type { Editor } from '@tiptap/core'
import { copyFile, readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import JSZip from 'jszip'
import {
  buildDocx,
  buildLaterPagePicturesDocx,
} from '../packages/docx-engine/tests/helpers/build-docx'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'

type DocsWindow = Window & {
  __openingParseComplete?: boolean
  __resumeOpeningParse(): void
  __aidocs: { editor: Editor; save(): Promise<boolean> }
  aiOffice: { openPath(path: string): Promise<void> }
}

const chapterCount = 8
const lastHeading = 'Fictional expedition 8'
const lastParagraph = 'Lunar log entry 8'
const confirmedEnd = 'Lunar log entry 8 verified'
const firstParagraph = 'Lunar log entry 1'

async function navigationDocument() {
  return buildDocx({
    bodyXml: Array.from({ length: chapterCount }, (_, i) => {
      const n = i + 1
      const pageBreak = n === 1 ? '' : '<w:pageBreakBefore/>'
      const bookmark = n === chapterCount ? '<w:bookmarkStart w:id="5" w:name="FinalLog"/>' : ''
      const bookmarkEnd = bookmark ? '<w:bookmarkEnd w:id="5"/>' : ''
      return (
        `<w:p><w:pPr><w:pStyle w:val="Heading1"/>${pageBreak}</w:pPr>${bookmark}` +
        `<w:r><w:t>Fictional expedition ${n}</w:t></w:r>${bookmarkEnd}</w:p>` +
        `<w:p><w:r><w:t>Lunar log entry ${n}</w:t></w:r></w:p>`
      )
    }).join(''),
  })
}

const body = (page: Page) => page.locator('.editor-scroll')
const heading = (page: Page) =>
  body(page).getByRole('heading', { name: new RegExp(lastHeading + '$') })
const navigation = async (page: Page) => {
  await page.locator('.ribbon-tab').getByText('View', { exact: true }).click()
  await page
    .locator('.rb-big')
    .filter({ hasText: /^Navigation Pane$/ })
    .click()
  return page.locator('.nav-pane')
}

async function openDocument(bytes: Uint8Array, run: (page: Page, file: string) => Promise<void>) {
  const file = test.info().outputPath('fictional.docx')
  await writeFile(file, bytes)
  const launched = await launchShell({
    openFile: file,
    onboardingSeen: true,
    recordVideo: false,
    videoDir: 'docs-opened-document-functionality',
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://docs/')
    await expect(body(page).locator('.ProseMirror').first()).toBeVisible()
    await run(page, file)
  } finally {
    // An assertion may fail while the document still contains a test edit.
    await launched.app.evaluate(({ dialog }) => {
      dialog.showMessageBox = async () => ({ response: 1, checkboxChecked: false })
    })
    await closeAndSaveVideo(launched)
  }
}

async function expectOnPaper(target: Locator) {
  await expect(target).toBeInViewport({ ratio: 0.8 })
}

async function savedXml(page: Page, file: string) {
  expect(await page.evaluate(() => (window as DocsWindow).__aidocs.save())).toBe(true)
  const docx = await JSZip.loadAsync(await readFile(file))
  return docx.file('word/document.xml')!.async('string')
}

const navigationCases: Record<string, (page: Page, file: string) => Promise<void>> = {
  'Headings opens a later chapter and sends immediate typing to its heading': async (
    page,
    file,
  ) => {
    const pane = await navigation(page)
    await expect(pane.locator('.nav-row')).toHaveCount(chapterCount)
    await pane.locator('.nav-row').filter({ hasText: lastHeading }).click()
    await page.keyboard.insertText('Confirmed ')
    await expectOnPaper(
      body(page).getByRole('heading', { name: /Confirmed Fictional expedition 8$/ }),
    )
    await expectOnPaper(body(page).getByText(lastParagraph, { exact: true }))
    const xml = await savedXml(page, file)
    expect(xml).toContain('>Fictional expedition 1</w:t>')
    expect(xml).toContain('>Confirmed Fictional expedition 8</w:t>')
  },
  'Pages shows every thumbnail and jumps to its paper': async (page) => {
    const pane = await navigation(page)
    await pane.getByRole('tab', { name: 'Pages', exact: true }).click()
    const sheets = pane.getByRole('button', { name: /^Page \d+$/ })
    await expect(sheets).toHaveCount(chapterCount)
    const last = sheets.last()
    await last.scrollIntoViewIfNeeded()
    await expect(last.locator('.nav-thumb-page')).toContainText(lastParagraph)
    await last.click()
    await expectOnPaper(heading(page))
  },
  'Results can find and reveal text across the document': async (page) => {
    const pane = await navigation(page)
    await pane.locator('input').first().fill('Lunar log entry')
    await expect(pane.locator('.nav-result')).toHaveCount(chapterCount)
    await pane.locator('.nav-result').last().click()
    await expectOnPaper(body(page).getByText(lastParagraph, { exact: true }))
    await pane.locator('input').first().fill(lastParagraph)
    await expect(pane.locator('.nav-result')).toHaveCount(1)
    await pane.getByRole('tab', { name: 'Pages', exact: true }).click()
    const hits = pane.getByRole('button', { name: /^Page \d+$/ })
    await expect(hits).toHaveCount(1)
    await expect(hits.first()).toHaveAccessibleName('Page 8')
  },
  'Document End sends immediate typing to the final paragraph and saves it': async (page, file) => {
    await page.keyboard.press(process.platform === 'darwin' ? 'Meta+ArrowDown' : 'Control+End')
    await page.keyboard.type(' verified')
    await expectOnPaper(body(page).getByText(confirmedEnd, { exact: true }))
    const xml = await savedXml(page, file)
    expect(xml).toContain(`>${firstParagraph}</w:t>`)
    expect(xml).toContain(`>${confirmedEnd}</w:t>`)
  },
}

for (const [name, check] of Object.entries(navigationCases)) {
  test(name, async () => {
    await openDocument(await navigationDocument(), async (page, file) => {
      await expect(page.locator('.status-page')).toContainText(`of ${chapterCount}`)
      await body(page)
        .getByRole('heading', { name: /Fictional expedition 1$/ })
        .click()
      await check(page, file)
    })
  })
}

for (const [target, value] of [
  ['page', '8'],
  ['bookmark', 'FinalLog'],
]) {
  test(`Go To ${target} shows the correct later-page heading`, async () => {
    await openDocument(await navigationDocument(), async (page) => {
      await expect(page.locator('.status-page')).toContainText(`of ${chapterCount}`)
      await body(page)
        .getByRole('heading', { name: /Fictional expedition 1$/ })
        .click()
      await page.keyboard.press(process.platform === 'darwin' ? 'Alt+Meta+g' : 'Control+g')
      const panel = page.locator('.find-panel')
      await panel.locator('.find-select').first().selectOption(target)
      const input = panel.locator('.find-goto-input')
      if (target === 'bookmark') await input.selectOption(value)
      else await input.fill(value)
      await panel.locator('.find-action-primary').click()
      await expectOnPaper(heading(page))
      await expect(page.locator('.status-page')).toHaveText('Page 8 of 8')
    })
  })
}

test('A search entered during opening refreshes when the entire document arrives', async () => {
  const file = test.info().outputPath('fictional-benchmark.docx')
  await copyFile(join(__dirname, '../benchmarks/docs/fixture-v1.docx'), file)
  const launched = await launchShell({
    env: { FORAOFFICE_DOCS_TEST_HOLD_IMPORT: '1' },
    onboardingSeen: true,
    recordVideo: false,
    videoDir: 'docs-opened-document-functionality',
  })
  try {
    await launched.page.evaluate((path) => (window as DocsWindow).aiOffice.openPath(path), file)
    const page = await waitForPageWithUrl(launched.app, '://docs/')
    await expect(body(page).locator('.ProseMirror').first()).toBeVisible()
    expect(await page.evaluate(() => (window as DocsWindow).__openingParseComplete)).toBe(false)
    const pane = await navigation(page)
    await pane.locator('input').first().fill('FVP1-FINAL')
    await expect(pane.locator('.nav-search-count')).toHaveText('…')
    await expect(pane.locator('.nav-result')).toHaveCount(0)
    await page.evaluate(() => (window as DocsWindow).__resumeOpeningParse())
    await expect(pane.locator('.nav-result')).toHaveCount(1, { timeout: 45_000 })
    await pane.locator('.nav-result').click()
    await expectOnPaper(body(page).getByText('FVP1-FINAL', { exact: true }))
  } finally {
    await closeAndSaveVideo(launched)
  }
})

function pictureGeometry(picture: Locator) {
  return picture.evaluate((element) => {
    const img = element.getBoundingClientRect()
    const pane = element.closest('.editor-scroll')!.getBoundingClientRect()
    return {
      y: img.top - pane.top,
      width: img.width,
      height: img.height,
      visible: (Math.min(img.bottom, pane.bottom) - Math.max(img.top, pane.top)) / img.height,
    }
  })
}

for (const [label, wrap, savedWrap] of [
  ['Square · picture left', 'square-left', /<wp:wrapSquare\b[^>]*wrapText="right"/],
  ['Square · picture right', 'square-right', /<wp:wrapSquare\b[^>]*wrapText="left"/],
  ['In Front of Text', 'front', /<wp:wrapNone\b/],
  ['Behind Text', 'behind', /<wp:anchor\b[^>]*behindDoc="1"/],
  ['Top and Bottom', 'topBottom', /<wp:wrapTopAndBottom\b/],
] as const) {
  test(`Wrap Text: ${label} preserves the later picture, its selection and saved document`, async () => {
    await openDocument(await buildLaterPagePicturesDocx(), async (page, file) => {
      await expect(page.locator('.status-page')).toContainText('of 3')
      const caption = body(page).getByText('Plate from the imaginary lunar station', {
        exact: true,
      })
      const scroller = body(page)
      await scroller.evaluate((element) => {
        element.scrollTop = element.scrollHeight / 3
      })
      await expect(caption).toBeVisible()
      const preview = body(page).locator('img.doc-protected-img').last()
      await preview.scrollIntoViewIfNeeded()
      const id = await preview.evaluate((img) =>
        img.closest('.doc-protected-image')!.getAttribute('data-idx'),
      )
      expect(id).not.toBeNull()
      const block = body(page).locator(`.doc-protected-image[data-idx="${id}"]`)
      const picture = block.locator('img.doc-protected-img')
      await picture.click()
      const before = await pictureGeometry(picture)
      expect(before.visible).toBeGreaterThan(0.9)
      await page.locator('.rb-wrap-dd').click()
      await page.getByText(label, { exact: true }).last().click()
      await expect(block).toHaveClass(new RegExp('img-wrap-' + wrap))
      await expect(block).toHaveClass(/ProseMirror-selectednode/)
      await expect.poll(async () => (await pictureGeometry(picture)).visible).toBeGreaterThan(0.9)
      const after = await pictureGeometry(picture)
      expect(after.width).toBeCloseTo(before.width, 0)
      expect(after.height).toBeCloseTo(before.height, 0)
      const xml = await savedXml(page, file)
      expect(xml).toMatch(savedWrap)
      expect(xml.match(/<wp:inline\b/g)).toHaveLength(1)
      expect(xml.match(/<wp:anchor\b/g)).toHaveLength(1)
      expect(xml).toContain('Plate from the imaginary lunar station')
    })
  })
}
