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
import { holdEvaluations, reveal } from './helpers'

declare global {
  interface Window {
    slidesApi: SlidesApi
  }
}

/**
 * Text editing next to the ribbon's panels:
 * - a superscript run keeps its size however often the text is edited;
 * - a press on a panel button's icon does not end the text edit;
 * - Escape with a menu open closes that menu and nothing under it;
 * - the bullet library (Paragraph ▸ Bullets ⌄) stays inside a short window and scrolls.
 *
 * The rectangle is centred on the slide so a click at the stage centre selects it.
 */

const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

const SQUARED =
  '<a:p><a:r><a:rPr lang="en-US" sz="2000"/><a:t>x</a:t></a:r>' +
  '<a:r><a:rPr lang="en-US" sz="2000" baseline="30000"/><a:t>2</a:t></a:r></a:p>'
const EMPTY = '<a:p><a:endParaRPr lang="en-US"/></a:p>'

async function buildPptx(path: string, paragraph: string): Promise<void> {
  const slide =
    `<?xml version="1.0"?><p:sld ${P} ${R} ${A}><p:cSld><p:spTree>` +
    '<p:nvGrpSpPr/><p:grpSpPr/>' +
    '<p:sp><p:nvSpPr><p:cNvPr id="4" name="Box"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
    '<p:spPr><a:xfrm><a:off x="2514600" y="1143000"/><a:ext cx="4114800" cy="2857500"/></a:xfrm>' +
    '<a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></p:spPr>' +
    `<p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/>${paragraph}</p:txBody>` +
    '</p:sp></p:spTree></p:cSld></p:sld>'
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

async function openDeck(
  paragraph: string,
  size?: { width: number; height: number },
): Promise<Deck> {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-edit-panels-'))
  const pptx = join(dir, 'deck.pptx')
  await buildPptx(pptx, paragraph)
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
  if (size) {
    await app.evaluate(({ BrowserWindow }, bounds) => {
      for (const w of BrowserWindow.getAllWindows()) w.setBounds(bounds)
    }, size)
  }
  await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
  return { app, page, dir, pptx }
}

async function closeDeck({ app, dir }: Deck): Promise<void> {
  // a deck left unsaved by a failed case asks before closing, and nobody answers
  const proc = app.process()
  await Promise.race([app.close().catch(() => {}), new Promise((r) => setTimeout(r, 5_000))])
  proc.kill('SIGKILL')
  await rm(dir, { recursive: true, force: true }).catch(() => {})
}

const savedSlideXml = async (pptx: string): Promise<string> => {
  const zip = await JSZip.loadAsync(await readFile(pptx))
  return zip.file('ppt/slides/slide1.xml')!.async('string')
}

const boxText = (page: Page) =>
  page.evaluate(async () => {
    const node = (await window.slidesApi.getRenderSlides())?.[0]?.nodes[0]
    return (node?.text?.lines ?? []).map((l) => l.runs.map((r) => r.text).join('')).join('\n')
  })

/** Home ▸ Paragraph: its controls sit in two rows, on the band or, in a narrow window, under the group's one button */
const paragraphGroup = async (page: Page) => {
  const group = page.locator('.ribbon-body [data-ribbon-group="paragraph"]')
  await reveal(group.locator('button[aria-label="Line Spacing"]'))
  return group
}

test('a superscript run keeps its size through two text edits', async () => {
  test.setTimeout(180_000)
  const deck = await openDeck(SQUARED)
  const { page, pptx } = deck
  try {
    const stage = page.locator('.stage-wrap').first()
    const editor = page.locator('.slide-text-editor')
    let text = 'x2'
    // the shape stays selected through a commit: F2 reopens its text with the caret at the end
    await stage.click()
    for (const typed of ['a', 'b']) {
      await page.keyboard.press('F2')
      await expect(editor).toBeFocused()
      await page.keyboard.type(typed)
      text += typed
      await stage.click({ position: { x: 5, y: 5 } })
      await expect(editor).toHaveCount(0)
      // the commit lands before the next edit opens on it
      await expect.poll(() => boxText(page)).toBe(text)
    }
    await page.evaluate(() => window.slidesApi.save())
    const runProps = (await savedSlideXml(pptx)).match(/<a:rPr[^>]*>/g) ?? []
    expect(runProps.some((rPr) => rPr.includes('baseline="30000"'))).toBe(true)
    for (const rPr of runProps) expect(rPr).toContain('sz="2000"')
  } finally {
    await closeDeck(deck)
  }
})

test('a press on the icon of a Paragraph band button leaves the text edit open', async () => {
  test.setTimeout(180_000)
  const deck = await openDeck(EMPTY)
  const { page } = deck
  try {
    const stage = page.locator('.stage-wrap').first()
    await stage.click()
    await page.keyboard.type('abc')
    const editor = page.locator('.slide-text-editor')
    await expect(editor).toBeFocused()

    const group = await paragraphGroup(page)
    const icon = group.locator('button[aria-label="Line Spacing"] svg').first()
    await icon.scrollIntoViewIfNeeded()
    const box = (await icon.boundingBox())!
    await page.mouse.move(box.x + box.width / 2, box.y + box.height / 2)
    await page.mouse.down()
    await page.mouse.up()

    // a commit would take the editor away a moment after the press
    await page.waitForTimeout(500)
    await expect(editor).toHaveCount(1)
    await expect(editor).toHaveText('abc')
    await page.keyboard.press('Escape')
    await stage.click({ position: { x: 5, y: 5 } })
    await expect(editor).toHaveCount(0)
    await page.evaluate(() => window.slidesApi.save())
  } finally {
    await closeDeck(deck)
  }
})

test('Escape with a ribbon menu open closes that menu and leaves the text edit alone', async () => {
  test.setTimeout(180_000)
  const deck = await openDeck(EMPTY)
  const { page } = deck
  try {
    const stage = page.locator('.stage-wrap').first()
    await stage.click()
    await page.keyboard.type('abc')
    const editor = page.locator('.slide-text-editor')
    await expect(editor).toBeFocused()

    const group = await paragraphGroup(page)
    const spacing = group.locator('button[aria-label="Line Spacing"]')
    await spacing.scrollIntoViewIfNeeded()
    const box = (await spacing.boundingBox())!
    await page.mouse.move(box.x + box.width / 2, box.y + box.height / 2)
    await page.mouse.down()
    await page.mouse.up()
    const menu = group.locator('.rb-drop.rb-menu')
    await expect(menu).toBeVisible()

    // the menu opened from the band closes; there is no panel under it any more
    await page.keyboard.press('Escape')
    await expect(menu).toHaveCount(0)
    await expect(spacing).toBeVisible()
    // an Escape that reached the editor would have ended the edit a moment later
    await page.waitForTimeout(500)
    await expect(editor).toHaveCount(1)
    await expect(editor).toHaveText('abc')

    await stage.click({ position: { x: 5, y: 5 } })
    await expect(editor).toHaveCount(0)
    await expect.poll(() => boxText(page)).toBe('abc')
    await page.evaluate(() => window.slidesApi.save())
  } finally {
    await closeDeck(deck)
  }
})

test('the bullet library stays inside a short window and scrolls to its last control', async () => {
  test.setTimeout(180_000)
  const deck = await openDeck(EMPTY, { width: 1100, height: 700 })
  const { page } = deck
  try {
    await page.locator('.stage-wrap').first().click()
    const group = await paragraphGroup(page)
    const caret = group.locator('.rb-isplit-caret[aria-label="Bullets"]')
    await caret.scrollIntoViewIfNeeded()
    await caret.click()
    const panel = page.locator('.rb-drop.rb-para-drop.rb-list-drop')
    await expect(panel).toBeVisible()
    const viewport = await page.evaluate(() => ({ w: window.innerWidth, h: window.innerHeight }))
    const frame = (await panel.boundingBox())!
    expect(frame.y + frame.height).toBeLessThanOrEqual(viewport.h)
    expect(frame.x + frame.width).toBeLessThanOrEqual(viewport.w)

    const last = panel.locator('button').last()
    await last.scrollIntoViewIfNeeded()
    const lastBox = (await last.boundingBox())!
    expect(lastBox.y + lastBox.height).toBeLessThanOrEqual(viewport.h)
    expect(lastBox.y + lastBox.height).toBeLessThanOrEqual(frame.y + frame.height)
  } finally {
    await closeDeck(deck)
  }
})
