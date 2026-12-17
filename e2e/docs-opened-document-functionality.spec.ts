import { expect, test, type Locator, type Page } from '@playwright/test'
import type { Editor } from '@tiptap/core'
import { copyFile, readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import JSZip from 'jszip'
import { PNG } from 'pngjs'
import {
  buildDocx,
  buildLaterPagePicturesDocx,
  IMAGE_PARAGRAPH_XML,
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

for (const scenario of [
  'loaded',
  'pasted',
  'cropped',
  'returned to the line',
  'previously floating',
] as const) {
  test(`text stays beside an embedded picture ${scenario} on save and reopen`, async () => {
    const paste = scenario === 'pasted'
    const runProperties = '<w:rPr><w:sz w:val="24"/></w:rPr>'
    const smallPicture = IMAGE_PARAGRAPH_XML.replace(
      'cx="914400" cy="914400"',
      'cx="609600" cy="457200"',
    ).replace('<w:r>', '<w:r>' + runProperties)
    const cropped = smallPicture.replace(
      '</pic:blipFill>',
      '<a:srcRect l="20000"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>',
    )
    const floating = smallPicture
      .replace(
        '<wp:inline>',
        '<wp:anchor><wp:positionH relativeFrom="column"><wp:align>left</wp:align></wp:positionH>' +
          '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>',
      )
      .replace('/><a:graphic', '/><wp:wrapTopAndBottom/><a:graphic')
      .replace('</wp:inline>', '</wp:anchor>')
    const fixtures: Partial<Record<typeof scenario, string>> = {
      pasted: '<w:p/>',
      cropped,
      'previously floating': floating,
    }
    const doc = await buildDocx({ withImage: true, bodyXml: fixtures[scenario] ?? smallPicture })
    let saved!: Uint8Array
    await openDocument(doc, async (page, file) => {
      if (paste) {
        await body(page).locator('.ProseMirror p').first().click()
        await page.evaluate(async () => {
          const canvas = document.createElement('canvas')
          canvas.width = 64
          canvas.height = 48
          canvas.getContext('2d')!.fillRect(0, 0, 64, 48)
          const blob = await new Promise<Blob>((resolve) => canvas.toBlob((blob) => resolve(blob!)))
          const clipboard = new DataTransfer()
          clipboard.items.add(new File([blob], 'fictional-chart.png', { type: 'image/png' }))
          document.activeElement!.dispatchEvent(
            new ClipboardEvent('paste', {
              clipboardData: clipboard,
              bubbles: true,
              cancelable: true,
            }),
          )
        })
      }
      const image = body(page).locator('img.doc-inline-img, img.doc-protected-img').first()
      await expect(image).toBeVisible()
      await image.click()
      await expect(page.getByRole('button', { name: 'Picture Format', exact: true })).toBeVisible()
      if (scenario === 'returned to the line') {
        await page.locator('.rb-wrap-dd').click()
        await page.getByText('Square · picture right', { exact: true }).last().click()
        await expect(body(page).locator('.img-wrap-square-right')).toBeVisible()
      }
      if (scenario === 'returned to the line' || scenario === 'previously floating') {
        await page.locator('.rb-wrap-dd').click()
        await page.getByText('In Line with Text', { exact: true }).last().click()
        await expect(body(page).locator('.doc-inline-pic')).toBeVisible()
      }
      const visiblePicture = scenario === 'cropped' ? body(page).locator('.doc-img-crop') : image
      const box = (await visiblePicture.boundingBox())!
      const x = box.x + box.width + 100
      const y = box.y + box.height / 2
      await page.mouse.move(x, y)
      expect(
        await page.evaluate(
          ({ x, y }) =>
            !!document.elementFromPoint(x, y)?.closest('.doc-protected-image, .doc-inline-pic'),
          { x, y },
        ),
      ).toBe(false)
      await page.mouse.click(x, y)
      await page.keyboard.type('Fictional chart caption')
      await expect(
        body(page)
          .locator('p')
          .filter({ has: page.locator('img.doc-inline-img') }),
      ).toHaveText('Fictional chart caption')
      const xml = await savedXml(page, file)
      expect(xml).toMatch(
        /<wp:inline\b[\s\S]*?<\/wp:inline>(?:(?!<\/w:p>)[\s\S])*?Fictional chart caption/,
      )
      if (scenario === 'cropped') expect(xml).toContain('<a:srcRect l="20000"')
      if (!paste) expect(xml).toContain(runProperties)
      saved = await readFile(file)
    })
    await openDocument(saved, async (page) => {
      await expect(
        body(page)
          .locator('p')
          .filter({ has: page.locator('img.doc-inline-img') }),
      ).toHaveText('Fictional chart caption')
    })
  })
}

for (const fullWidth of [false, true]) {
  test(`the insertion point after a ${fullWidth ? 'column-width' : 'small'} picture is visible and follows text flow`, async () => {
    const pictureWidth = fullWidth ? (11906 - 3600) * 635 : 609600
    const pictureHeight = (fullWidth ? 800 : 48) * 9525
    const bytes = await buildDocx({
      withImage: true,
      bodyXml: IMAGE_PARAGRAPH_XML.replace(
        'cx="914400" cy="914400"',
        `cx="${pictureWidth}" cy="${pictureHeight}"`,
      ),
      sectPrXml:
        '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>' +
        '<w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800"/></w:sectPr>',
    })
    await openDocument(bytes, async (page, file) => {
      const image = body(page).locator('.doc-inline-pic img:visible')
      const paragraph = body(page).locator('p:has(.doc-inline-pic img:visible)')
      await expect(image).toBeInViewport({ ratio: fullWidth ? 0.4 : 1 })
      await page.bringToFront()
      const picture = (await image.boundingBox())!
      const scroller = (await body(page).boundingBox())!
      await page.mouse.click(
        picture.x + picture.width + 16,
        Math.min(picture.y + picture.height / 2, scroller.y + scroller.height - 20),
      )
      await expect
        .poll(() =>
          page.evaluate(() => {
            const { selection } = (window as DocsWindow).__aidocs.editor.state
            return selection.empty && selection.$head.nodeBefore?.type.name === 'docInlineImage'
          }),
        )
        .toBe(true)

      const current = (await image.boundingBox())!
      const bottom = current.y + current.height
      const top = Math.max(scroller.y, bottom - 25)
      const clip = {
        x: Math.floor(fullWidth ? current.x - 4 : current.x + current.width - 3),
        y: Math.floor(top),
        width: fullWidth ? Math.ceil(current.width) + 24 : 24,
        height: Math.floor(Math.min(scroller.y + scroller.height, bottom + 30) - top),
      }
      const baseline = PNG.sync.read(
        await page.screenshot({
          clip,
          caret: 'hide',
          scale: 'css',
          style: '.doc-picture-caret > span { visibility: hidden !important }',
        }),
      )
      await expect
        .poll(async () => {
          const current = PNG.sync.read(
            await page.screenshot({ clip, caret: 'initial', scale: 'css' }),
          )
          return !baseline.data.equals(current.data)
        })
        .toBe(true)

      const caption = 'Fictional chart note'
      await page.keyboard.insertText(caption)
      await expect(paragraph).toHaveText(caption)
      await expect(paragraph).not.toHaveClass(/doc-p-pic/)
      const position = await paragraph.evaluate((p) => {
        const box = p.querySelector('img.doc-inline-img')!.getBoundingClientRect()
        const range = document.createRange()
        range.selectNodeContents(p.lastChild!)
        const text = range.getBoundingClientRect()
        return {
          inset: text.left - box.left,
          belowPicture: text.top - box.bottom,
          textBottom: text.bottom,
        }
      })
      if (fullWidth) {
        expect(Math.abs(position.inset)).toBeLessThan(2)
        expect(position.belowPicture).toBeGreaterThanOrEqual(0)
        expect(position.textBottom).toBeLessThanOrEqual(scroller.y + scroller.height + 1)
      } else expect(position.inset).toBeGreaterThan(picture.width - 2)
      const xml = await savedXml(page, file)
      expect(xml).toMatch(/<\/wp:inline>(?:(?!<\/w:p>)[\s\S])*?Fictional chart note/)
    })
  })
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
      x: img.left - pane.left,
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
      const preview = body(page).locator('img.doc-inline-img, img.doc-protected-img').last()
      await preview.scrollIntoViewIfNeeded()
      const id = await preview.evaluate((img) =>
        img.closest('[data-idx]')!.getAttribute('data-idx'),
      )
      expect(id).not.toBeNull()
      const block = body(page).locator(
        `[data-idx="${id}"]:has(:is(img.doc-inline-img, img.doc-protected-img):visible)`,
      )
      const picture = block.locator('img.doc-inline-img, img.doc-protected-img')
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

function mixedWidthPictures(bodyXml: string) {
  const section = (width: number, height: number) =>
    `<w:sectPr><w:type w:val="nextPage"/><w:pgSz w:w="${width}" w:h="${height}"/>` +
    '<w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800"/></w:sectPr>'
  const sectionEnd = (text: string, width: number, height: number) =>
    `<w:p><w:pPr>${section(width, height)}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`
  return buildDocx({
    withImage: true,
    sectPrXml: section(11906, 16838),
    bodyXml:
      sectionEnd('Fictional station roster', 11906, 16838) +
      sectionEnd('Wide page for the imaginary atlas', 16838, 11906) +
      bodyXml,
  })
}

const pictureParagraph = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`
const widePicture = IMAGE_PARAGRAPH_XML.replace(
  'cx="914400" cy="914400"',
  'cx="3276600" cy="1828800"',
)

test('changing wrap keeps the paper painted and reflows text inside a narrower section', async () => {
  const surroundingText =
    'The lunar crew recorded the temperature and marked the fictional starlight chart. '
  const bytes = await mixedWidthPictures(
    pictureParagraph('Picture and observations') +
      widePicture +
      Array.from({ length: 5 }, () => pictureParagraph(surroundingText.repeat(2))).join(''),
  )
  await openDocument(bytes, async (page, file) => {
    const model = body(page).locator('[data-model-viewport]')
    await expect(model).toHaveAttribute('aria-busy', 'false')
    await body(page).evaluate((scroller) => {
      scroller.scrollTop = (scroller.scrollHeight / 3) * 2
    })
    const block = body(page).locator(
      '[data-idx]:has(> :is(.doc-img-wrap, .doc-inline-pic) img:visible)',
    )
    const image = block.locator('img.doc-protected-img, img.doc-inline-img')
    await image.scrollIntoViewIfNeeded()
    await image.click()

    // Count visible sheets on animation frames, including frames before the
    // second presentation takes over. A hidden destination is still measurable.
    const paperSelector =
      '.page-sheet, [data-model-viewport] [style*="--docs-page-shadow"], [data-retained-paper] [style*="--docs-page-shadow"]'
    await page.evaluate((selector) => {
      const scroller = document.querySelector('.editor-scroll')!
      const samples: { paper: boolean; picture: boolean }[] = []
      let next = 0
      const frame = () => {
        const pane = scroller.getBoundingClientRect()
        const visible = [...scroller.querySelectorAll(selector)].filter((sheet) => {
          const rect = sheet.getBoundingClientRect()
          return (
            getComputedStyle(sheet).visibility === 'visible' &&
            rect.width > 100 &&
            rect.height > 100 &&
            rect.bottom > pane.top + 4 &&
            rect.top < pane.bottom - 4
          )
        })
        const picture = [
          ...scroller.querySelectorAll('img.doc-protected-img, img.doc-inline-img'),
        ].some((img) => {
          const rect = img.getBoundingClientRect()
          return (
            getComputedStyle(img).visibility === 'visible' &&
            rect.height > 1 &&
            rect.bottom > pane.top &&
            rect.top < pane.bottom
          )
        })
        samples.push({ paper: visible.length > 0, picture })
        next = requestAnimationFrame(frame)
      }
      next = requestAnimationFrame(frame)
      Reflect.set(window, '__stopWrapPaperSampling', () => {
        cancelAnimationFrame(next)
        return samples
      })
    }, paperSelector)

    const geometry = () =>
      image.evaluate((img, selector) => {
        const picture = img.getBoundingClientRect()
        const paper = [...img.closest('.page-wrap')!.querySelectorAll(selector)]
          .filter((el) => getComputedStyle(el).visibility === 'visible')
          .map((el) => el.getBoundingClientRect())
          .find(
            (r) =>
              r.width > 100 && r.height > 100 && picture.top >= r.top && picture.top < r.bottom,
          )
        if (!paper) return null
        const anchor = img.closest('.doc-protected-image')!
        const editor = img.closest('.ProseMirror')!
        const runRects = []
        for (const paragraph of editor.querySelectorAll('p')) {
          if (!paragraph.textContent?.startsWith('The lunar crew')) continue
          const range = document.createRange()
          range.selectNodeContents(paragraph)
          runRects.push(...range.getClientRects())
        }
        const beside = runRects.filter(
          (r) => r.width > 1 && r.bottom > picture.top + 1 && r.top < picture.bottom - 1,
        )
        return {
          left: picture.left - paper.left,
          right: paper.right - picture.right,
          top: picture.top - paper.top,
          bottom: paper.bottom - picture.bottom,
          width: picture.width,
          height: picture.height,
          alongside: beside.length,
          textOnLeft: beside.some((r) => r.right <= picture.left + 1),
          textOnRight: beside.some((r) => r.left >= picture.right - 1),
          overlap: beside.some((r) => r.right > picture.left + 1 && r.left < picture.right - 1),
          textBeyondPaper: runRects.some(
            (r) =>
              r.top >= paper.top &&
              r.bottom <= paper.bottom &&
              (r.left < paper.left - 1 || r.right > paper.right + 1),
          ),
          selected: anchor.classList.contains('ProseMirror-selectednode'),
        }
      }, paperSelector)

    const choose = async (label: string, mode: string) => {
      await page.locator('.rb-wrap-dd').click()
      await page.getByText(label, { exact: true }).last().click()
      await expect(block).toHaveClass(new RegExp('img-wrap-' + mode))
    }
    await choose('Top and Bottom', 'topBottom')
    const initial = await geometry()
    expect(initial).toMatchObject({ alongside: 0, overlap: false, selected: true })

    const checkSide = async (side: 'left' | 'right') => {
      await choose('Square · picture ' + side, 'square-' + side)
      await expect(model).toHaveCount(0)
      await expect(body(page).locator('[data-native-paint-pending]')).toHaveCount(0)
      const boxes = await geometry()
      expect(boxes).not.toBeNull()
      expect(Math.min(boxes!.left, boxes!.right, boxes!.top, boxes!.bottom)).toBeGreaterThanOrEqual(
        -1,
      )
      expect(boxes!.width).toBeCloseTo(initial!.width, 0)
      expect(boxes!.height).toBeCloseTo(initial!.height, 0)
      expect(boxes).toMatchObject({
        overlap: false,
        selected: true,
        textOnLeft: side === 'right',
        textOnRight: side === 'left',
      })
      return boxes!
    }
    const left = await checkSide('left')
    const right = await checkSide('right')
    expect(right.left - left.left).toBeGreaterThan(40)
    expect(await savedXml(page, file)).toMatch(
      /<wp:positionH relativeFrom="column"><wp:align>right<\/wp:align><\/wp:positionH>/,
    )
    await choose('Top and Bottom', 'topBottom')
    await expect.poll(geometry).toMatchObject({ alongside: 0, overlap: false, selected: true })

    const samples = await page.evaluate(
      () =>
        Reflect.get(window, '__stopWrapPaperSampling')() as { paper: boolean; picture: boolean }[],
    )
    expect(samples.length).toBeGreaterThan(2)
    expect(samples.filter(({ paper, picture }) => !paper || !picture)).toEqual([])
    expect(await savedXml(page, file)).toContain('<wp:wrapTopAndBottom')

    await choose('Square · picture right', 'square-right')
    const drag = async (dx: number, dy: number) => {
      const start = (await image.boundingBox())!
      const x = start.x + start.width / 2
      const y = start.y + start.height / 2
      await page.mouse.move(x, y)
      await page.mouse.down()
      await page.mouse.move(x + dx, y + dy, { steps: 8 })
      const preview = await geometry()
      expect(preview).not.toBeNull()
      expect(Math.min(preview!.left, preview!.right)).toBeGreaterThanOrEqual(-1)
      await page.evaluate(() => {
        const pane = document.querySelector('.editor-scroll')!
        const samples: { left: number; top: number }[] = []
        const stop = new Promise<typeof samples>((resolve) => {
          pane.ownerDocument.addEventListener(
            'mouseup',
            () => {
              const frame = () => {
                const img = pane.querySelector('img.doc-protected-img')!.getBoundingClientRect()
                const sheet = Array.from(pane.querySelectorAll('.page-sheet'), (el) =>
                  el.getBoundingClientRect(),
                ).find((rect) => img.top >= rect.top && img.top < rect.bottom)
                samples.push(
                  sheet
                    ? { left: img.left - sheet.left, top: img.top - sheet.top }
                    : { left: -Infinity, top: -Infinity },
                )
                if (samples.length < 8) requestAnimationFrame(frame)
                else resolve(samples)
              }
              requestAnimationFrame(frame)
            },
            { capture: true, once: true },
          )
        })
        Reflect.set(window, '__floatDropFrames', stop)
      })
      await page.mouse.up()
      const frames = await page.evaluate(
        () => Reflect.get(window, '__floatDropFrames') as Promise<{ left: number; top: number }[]>,
      )
      for (const frame of frames) {
        expect(Math.abs(frame.left - preview!.left)).toBeLessThanOrEqual(2)
        expect(Math.abs(frame.top - preview!.top)).toBeLessThanOrEqual(2)
      }
      const landed = (await geometry())!
      expect(Math.min(landed.left, landed.right, landed.top, landed.bottom)).toBeGreaterThanOrEqual(
        -1,
      )
      expect(landed).toMatchObject({ overlap: false, textBeyondPaper: false, selected: true })
      return landed
    }

    const movedRight = await drag(25, 24)
    expect(movedRight).toMatchObject({ textOnLeft: true, textOnRight: false })
    const atRightEdge = await drag(movedRight.right + 40, 12)
    expect(atRightEdge.right).toBeCloseTo(0, 0)
    const movedLeft = await drag(-(atRightEdge.left - 36), 12)
    expect(movedLeft).toMatchObject({ textOnLeft: false, textOnRight: true })
    const atLeftEdge = await drag(-80, 12)
    expect(atLeftEdge.left).toBeCloseTo(0, 0)
    expect(await savedXml(page, file)).toMatch(
      /<wp:positionH relativeFrom="column"><wp:posOffset>-\d+<\/wp:posOffset><\/wp:positionH>/,
    )
  })
})

for (const inline of [false, true]) {
  const anchor = inline ? 'in a paragraph' : 'in its own paragraph'
  test(`changing a floating picture ${anchor} from behind text to in front changes the painted layer`, async () => {
    const notes = 'The imaginary observatory logged a signal while the violet comet passed. '
    const pictureXml = inline
      ? widePicture.replace('<w:p>', '<w:p><w:r><w:t>A fictional sky chart</w:t></w:r>')
      : widePicture
    const bytes = await mixedWidthPictures(
      pictureParagraph('A fictional observatory report') +
        pictureXml +
        Array.from({ length: 4 }, () => pictureParagraph(notes.repeat(3))).join(''),
    )
    await openDocument(bytes, async (page, file) => {
      const model = body(page).locator('[data-model-viewport]')
      await expect(model).toHaveAttribute('aria-busy', 'false')
      await body(page).evaluate((scroller) => {
        scroller.scrollTop = (scroller.scrollHeight / 3) * 2
      })
      const image = body(page).locator('img.doc-inline-img:visible, img.doc-protected-img:visible')
      await image.scrollIntoViewIfNeeded()
      await image.click()
      const pickWrap = async (name: string) => {
        await page.locator('.rb-wrap-dd').click()
        await page.getByText(name, { exact: true }).last().click()
      }
      const choose = async (name: string, mode: string) => {
        await pickWrap(name)
        if (inline) {
          await expect(image.locator('..')).toHaveClass(/doc-inline-img-anchor/)
          const matches = mode === 'behind' ? expect(image) : expect(image).not
          await matches.toHaveClass(/doc-inline-img--behind/)
        } else {
          await expect(
            image.locator('xpath=ancestor::div[@data-doc-protected="image"]'),
          ).toHaveClass(new RegExp('img-wrap-' + mode))
        }
        await expect(body(page).locator('[data-native-paint-pending]')).toHaveCount(0)
      }
      const layers = () =>
        image.evaluate((img) => {
          const picture = img.closest('.doc-img-wrap, .doc-inline-img-anchor')!
          const rect = img.getBoundingClientRect()
          let pictureAbove = 0
          let textAbove = 0
          for (const paragraph of img.closest('.ProseMirror')!.querySelectorAll(':scope > p')) {
            if (!paragraph.textContent?.startsWith('The imaginary observatory')) continue
            const walker = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT)
            const range = document.createRange()
            for (
              let text = walker.nextNode() as Text | null;
              text;
              text = walker.nextNode() as Text | null
            ) {
              for (let i = 0; i < text.length; i++) {
                if (/\s/u.test(text.data[i])) continue
                range.setStart(text, i)
                range.setEnd(text, i + 1)
                const glyph = range.getBoundingClientRect()
                const x = glyph.left + glyph.width / 2
                const y = glyph.top + glyph.height / 2
                if (x <= rect.left || x >= rect.right || y <= rect.top || y >= rect.bottom) continue
                const stack = document.elementsFromPoint(x, y)
                const drawing = stack.findIndex((element) => picture.contains(element))
                const textBlock = stack.findIndex((element) => paragraph.contains(element))
                if (drawing < 0 || textBlock < 0) continue
                if (drawing < textBlock) pictureAbove++
                else textAbove++
              }
            }
          }
          return { pictureAbove, textAbove }
        })
      const expectLayer = async (top: 'pictureAbove' | 'textAbove') => {
        const bottom = top === 'pictureAbove' ? 'textAbove' : 'pictureAbove'
        await expect
          .poll(async () => {
            const painted = await layers()
            return { overlaps: painted[top] > 20, wrongLayer: painted[bottom] }
          })
          .toEqual({ overlaps: true, wrongLayer: 0 })
      }

      await pickWrap('Square · picture right')
      await expect(model).toHaveCount(0)
      await expect(body(page).locator('[data-native-paint-pending]')).toHaveCount(0)
      await choose('Behind Text', 'behind')
      const behind = await pictureGeometry(image)
      await expectLayer('textAbove')
      await choose('In Front of Text', 'front')
      await expectLayer('pictureAbove')
      const front = await pictureGeometry(image)
      expect(Math.abs(front.x - behind.x)).toBeLessThanOrEqual(1)
      expect(Math.abs(front.y - behind.y)).toBeLessThanOrEqual(1)
      expect(front).toMatchObject({ width: behind.width, height: behind.height })
      expect(front.visible).toBeGreaterThan(0.95)
      expect(await savedXml(page, file)).toMatch(/<wp:anchor\b[^>]*behindDoc="0"/)
      await choose('Behind Text', 'behind')
      await expectLayer('textAbove')
      expect(await savedXml(page, file)).toMatch(/<wp:anchor\b[^>]*behindDoc="1"/)
    })
  })
}
