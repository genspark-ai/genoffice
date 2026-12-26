import {
  test,
  expect,
  _electron as electron,
  type ElectronApplication,
  type Page,
} from '@playwright/test'
import { mkdtemp, rm, writeFile } from 'node:fs/promises'
import { createRequire } from 'node:module'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import JSZip from 'jszip'
import { holdEvaluations } from './helpers'

/**
 * What counts as a double-click on a shape. The canvas takes any two clicks on one shape
 * within 400 ms for one, however far apart; the system also looks at where they are.
 *
 * The box has its text on the first line, and most of it is empty: a click there selects it.
 */

const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
async function buildPptx(path: string): Promise<void> {
  const slide =
    `<?xml version="1.0"?><p:sld ${P} ${R} ${A}><p:cSld><p:spTree>` +
    '<p:nvGrpSpPr/><p:grpSpPr/>' +
    '<p:sp><p:nvSpPr><p:cNvPr id="4" name="Box"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
    '<p:spPr><a:xfrm><a:off x="2514600" y="1143000"/><a:ext cx="4114800" cy="2857500"/></a:xfrm>' +
    '<a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="DDEBF7"/></a:solidFill></p:spPr>' +
    '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1800">' +
    '<a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:latin typeface="Arial"/></a:rPr>' +
    '<a:t>Opening words</a:t></a:r></a:p></p:txBody></p:sp>' +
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
}

async function openDeck(): Promise<Deck> {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-double-click-'))
  const pptx = join(dir, 'deck.pptx')
  await buildPptx(pptx)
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
  return { app, page, dir }
}

async function closeDeck({ app, dir }: Deck): Promise<void> {
  // closing would wait on the unsaved-changes prompt
  app.process().kill('SIGKILL')
  await rm(dir, { recursive: true, force: true }).catch(() => {})
}

/** Where a place of the slide is on the screen, by its share of the slide's width and height */
async function placeOf(page: Page, x: number, y: number): Promise<{ x: number; y: number }> {
  const slide = (await page.locator('.stage-rel').first().boundingBox())!
  return { x: slide.x + slide.width * x, y: slide.y + slide.height * y }
}

const selected = (page: Page) => page.evaluate(() => window.getSelection()?.toString().trim())

test('two quick clicks far apart in one box select it; typing then replaces its text', async () => {
  test.setTimeout(120_000)
  const deck = await openDeck()
  const { page } = deck
  try {
    const editor = page.locator('.slide-text-editor')
    const left = await placeOf(page, 0.35, 0.5)
    const right = await placeOf(page, 0.65, 0.7)
    // pressed and let go in the page, for the time between them not to depend on the driver
    const apart = await page.evaluate(
      async ([left, right]) => {
        const click = ({ x, y }: { x: number; y: number }) => {
          const at = document.elementFromPoint(x, y)!
          for (const type of ['mousedown', 'mouseup', 'click'])
            at.dispatchEvent(
              new MouseEvent(type, { bubbles: true, clientX: x, clientY: y, detail: 1 }),
            )
        }
        const start = performance.now()
        click(left!)
        await new Promise((done) => setTimeout(done, 50))
        click(right!)
        return performance.now() - start
      },
      [left, right],
    )
    expect(apart).toBeLessThan(400)
    // an edit opened by the clicks would be there by now
    await page.waitForTimeout(300)
    await expect(editor).toHaveCount(0)
    await page.keyboard.type('new')
    await expect(editor).toHaveText('new')
  } finally {
    await closeDeck(deck)
  }
})

test('a double-click opens the text: on a word with the word selected, beside it with the caret in it', async () => {
  test.setTimeout(120_000)
  const deck = await openDeck()
  const { page } = deck
  try {
    const editor = page.locator('.slide-text-editor')
    const empty = await placeOf(page, 0.5, 0.6)
    await page.mouse.dblclick(empty.x, empty.y)
    await expect(editor).toBeFocused()
    expect(await selected(page)).toBe('')
    const words = await editor.evaluate((root) => {
      const texts = document.createTreeWalker(root, NodeFilter.SHOW_TEXT)
      for (let n = texts.nextNode(); n; n = texts.nextNode()) {
        const from = n.textContent!.indexOf('words')
        if (from < 0) continue
        const word = document.createRange()
        word.setStart(n, from)
        word.setEnd(n, from + 5)
        const { x, y, width, height } = word.getBoundingClientRect()
        return { x: x + width / 2, y: y + height / 2 }
      }
      return null
    })
    await page.keyboard.press('Escape')
    await expect(editor).toHaveCount(0)
    await page.keyboard.press('Escape')
    // past the double-click time
    await page.waitForTimeout(600)
    await page.mouse.dblclick(words!.x, words!.y)
    await expect(editor).toBeFocused()
    await expect.poll(() => selected(page)).toBe('words')
  } finally {
    await closeDeck(deck)
  }
})

test('a double tap opens the text', async () => {
  test.setTimeout(120_000)
  const deck = await openDeck()
  const { page } = deck
  try {
    const editor = page.locator('.slide-text-editor')
    const empty = await placeOf(page, 0.5, 0.6)
    const cdp = await page.context().newCDPSession(page)
    const tap = async () => {
      await cdp.send('Input.dispatchTouchEvent', { type: 'touchStart', touchPoints: [empty] })
      await cdp.send('Input.dispatchTouchEvent', { type: 'touchEnd', touchPoints: [] })
    }
    await tap()
    await page.waitForTimeout(600)
    await expect(editor).toHaveCount(0)
    await tap()
    await tap()
    await expect(editor).toBeFocused()
  } finally {
    await closeDeck(deck)
  }
})
