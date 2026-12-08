import {
  test,
  expect,
  _electron as electron,
  type ElectronApplication,
  type Page,
} from '@playwright/test'
import { mkdtemp, writeFile, rm } from 'node:fs/promises'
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
 * Picking a shape fill from Home while typing in the shape, as PowerPoint
 * behaves: the fill lands, the caret stays in the text, and what was typed
 * before and after the pick is one text.
 *
 * The rectangle is centred on the slide so a click at the stage centre selects
 * it without canvas coordinate arithmetic.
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
    '<a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></p:spPr>' +
    '<p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody>' +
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

async function openDeck(
  size = { width: 1700, height: 950 },
  /** a `navigator.platform` to lay the ribbon out for, e.g. the one with the menu bar hidden */
  platform?: string,
): Promise<{ app: ElectronApplication; page: Page; dir: string }> {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-style-pick-'))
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
  // the default is wide enough for Home to show its Drawing group unfolded
  await app.evaluate(({ BrowserWindow }, bounds) => {
    for (const w of BrowserWindow.getAllWindows()) w.setBounds(bounds)
  }, size)
  await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
  if (platform) {
    await app.context().addInitScript((value) => {
      Object.defineProperty(navigator, 'platform', { get: () => value })
    }, platform)
    await page.reload()
    await expect(page.locator('.ribbon-tab-file')).toBeVisible({ timeout: 30_000 })
    await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
  }
  return { app, page, dir }
}

/**
 * The ribbon has two layouts: with the menu bar (macOS) and without it, where
 * Home also carries Slide Show, Format Pane and Find and the row starts with
 * File. Off macOS the second is the native one; on macOS it is forced.
 */
const LAYOUTS: ReadonlyArray<{ name: string; platform?: string }> =
  process.platform === 'darwin'
    ? [{ name: 'with the menu bar' }, { name: 'menu bar hidden', platform: 'Win32' }]
    : [{ name: 'menu bar hidden' }]

const boxOf = (page: Page) =>
  page.evaluate(async () => {
    const node = (await window.slidesApi.getRenderSlides())?.[0]?.nodes[0]
    const text = (node?.text?.lines ?? [])
      .map((line) => line.runs.map((run) => run.text).join(''))
      .join('\n')
    return {
      text,
      fill: node && 'fill' in node ? node.fill : undefined,
      stroke: node && 'stroke' in node ? node.stroke : undefined,
    }
  })

/**
 * A Home shape control, whatever the window width: on a narrow window Home
 * folds its Drawing group into one button, and the control sits in its dropdown.
 */
async function openShapeControl(page: Page, label: string): Promise<void> {
  const control = page.locator(`.ribbon-body button[aria-label="${label}"]`).first()
  const folded = page
    .locator('.ribbon-body [data-rbgroup="drawing"] button.rb-big')
    .filter({ hasText: 'Drawing' })
  await expect(control.or(folded).first()).toBeVisible({ timeout: 15_000 })
  if (!(await control.isVisible())) await folded.click({ timeout: 15_000 })
  await control.click({ timeout: 15_000 })
}

test('a shape fill picked from Home while typing leaves the reader in the same text', async () => {
  test.setTimeout(180_000)
  const { app, page, dir } = await openDeck()
  try {
    const box = () => boxOf(page)

    const stage = page.locator('.stage-wrap').first()
    await stage.click()
    await page.keyboard.type('abc')
    const editor = page.locator('.slide-text-editor')
    await expect(editor).toBeFocused()

    const pick = { timeout: 15_000 }
    await openShapeControl(page, 'Shape Fill')
    await page.locator('.gcp-standard-row .gcp-swatch').nth(3).click(pick)

    await expect.poll(async () => (await box()).fill).not.toMatchObject({ color: '#4472C4' })
    await expect(editor).toBeFocused()
    await expect(editor).toHaveText('abc')
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-style-pick-editing.png' })

    await page.keyboard.type('def')
    await stage.click({ position: { x: 5, y: 5 } })
    await expect(editor).toHaveCount(0)
    await expect.poll(async () => (await box()).text).toBe('abcdef')
    expect((await box()).fill).toMatchObject({ kind: 'solid' })
    expect((await box()).fill).not.toMatchObject({ color: '#4472C4' })
    // an unsaved deck asks before closing, and nobody answers
    await page.evaluate(() => window.slidesApi.save())
  } finally {
    // a failed step leaves the deck unsaved: quitting would ask about it and hide the failure
    app.process().kill('SIGKILL')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})

test('a quick style and an outline picked while typing leave the caret where it was', async () => {
  test.setTimeout(180_000)
  const { app, page, dir } = await openDeck()
  try {
    const stage = page.locator('.stage-wrap').first()
    await stage.click()
    await page.keyboard.type('ab')
    // the caret between the two letters: a pick that took the focus would bring it back at the end
    await page.keyboard.press('ArrowLeft')
    const editor = page.locator('.slide-text-editor')
    await expect(editor).toBeFocused()
    const pick = { timeout: 15_000 }

    await openShapeControl(page, 'Quick Styles')
    await page.locator('.ctx-style-cell').nth(5).click(pick)
    await expect.poll(async () => (await boxOf(page)).fill).not.toMatchObject({ color: '#4472C4' })
    await expect(editor).toBeFocused()
    await page.keyboard.type('c')

    await openShapeControl(page, 'Shape Outline')
    await page.locator('.rb-drop.rb-menu button', { hasText: /^3 pt$/ }).click(pick)
    await expect.poll(async () => (await boxOf(page)).stroke).toMatchObject({ widthPt: 3 })
    await expect(editor).toBeFocused()
    await page.keyboard.type('d')

    await openShapeControl(page, 'Shape Outline')
    await page.locator('.rb-drop.rb-menu button', { hasText: 'No Outline' }).click(pick)
    await expect.poll(async () => (await boxOf(page)).stroke).toBeFalsy()
    await expect(editor).toBeFocused()
    await expect(editor).toHaveText('acdb')
    await page.keyboard.type('e')

    await stage.click({ position: { x: 5, y: 5 } })
    await expect(editor).toHaveCount(0)
    await expect.poll(async () => (await boxOf(page)).text).toBe('acdeb')
    await page.evaluate(() => window.slidesApi.save())
  } finally {
    app.process().kill('SIGKILL')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})

for (const layout of LAYOUTS) {
  test(`in a narrow window Home does not scroll sideways, and its folded Font group works while typing (${layout.name})`, async () => {
    test.setTimeout(180_000)
    const { app, page, dir } = await openDeck({ width: 1100, height: 800 }, layout.platform)
    try {
      const band = page.locator('.ribbon-body')
      const fontFold = page.locator('.ribbon-body [data-rbgroup="font"] button.rb-big')
      const bold = page.locator('.ribbon-body button[aria-label="Bold"]')
      await expect(fontFold.or(bold).first()).toBeVisible({ timeout: 15_000 })
      // a display smaller than the fold order covers leaves nothing to assert here
      const width = await page.evaluate(() => window.innerWidth)
      if (width >= 900) {
        await expect
          .poll(() => band.evaluate((el) => el.scrollWidth - el.clientWidth))
          .toBeLessThanOrEqual(0)
      }

      const stage = page.locator('.stage-wrap').first()
      await stage.click()
      await page.keyboard.type('ab')
      const editor = page.locator('.slide-text-editor')
      await expect(editor).toBeFocused()
      await page.keyboard.press('Shift+ArrowLeft')

      if (!(await bold.isVisible())) {
        await fontFold.click({ timeout: 15_000 })
        const panel = page.locator('.rb-collapse-panel')
        await expect(panel).toBeVisible()
        const box = (await panel.boundingBox())!
        expect(box.x).toBeGreaterThanOrEqual(0)
        expect(box.x + box.width).toBeLessThanOrEqual(width)
        await expect(editor).toBeFocused()
      }
      await bold.click({ timeout: 15_000 })
      await expect(editor).toBeFocused()
      await expect(editor.locator('b, strong, [style*="font-weight"]')).toHaveText('b')

      // a font name and a size typed into the folded group's own fields
      const fontName = page.locator('.ribbon-body input.rb-font-input')
      await fontName.click()
      await page.keyboard.type('Georgia')
      await expect(fontName).toHaveValue('Georgia')
      await page.keyboard.press('Enter')
      const fontSize = page.locator('.ribbon-body input.rb-size-input:not(.rb-font-input)')
      await fontSize.click()
      await page.keyboard.type('40')
      await page.keyboard.press('Enter')
      await expect(editor.locator('[style*="Georgia"], font[face*="Georgia"]')).toHaveText('b')
      await expect(editor.locator('[style*="Georgia"] [style*="font-size"]')).toHaveText('b')

      // the open Font panel hangs over the top of the stage: leave by its bottom corner
      const stageBox = (await stage.boundingBox())!
      await stage.click({ position: { x: 5, y: stageBox.height - 5 } })
      await expect(editor).toHaveCount(0)
      await expect.poll(async () => (await boxOf(page)).text).toBe('ab')
      await page.evaluate(() => window.slidesApi.save())
    } finally {
      app.process().kill('SIGKILL')
      await rm(dir, { recursive: true, force: true }).catch(() => {})
    }
  })
}

for (const layout of LAYOUTS) {
  test(`at the minimum window width no tab scrolls sideways, and the AI group folds into one button (${layout.name})`, async () => {
    test.setTimeout(180_000)
    const { app, page, dir } = await openDeck({ width: 720, height: 700 }, layout.platform)
    try {
      const band = page.locator('.ribbon-body')
      const aiFold = page.locator(
        '.ribbon-body [data-rbgroup="ai"] > .ribbon-group-items > .rb-drop-wrap > button.rb-big',
      )
      await expect(aiFold).toBeVisible({ timeout: 15_000 })
      const width = await page.evaluate(() => window.innerWidth)
      expect(width).toBeLessThanOrEqual(760)

      // the tabs that switch the band: File, where there is one, opens a menu instead
      const strip = page.locator('.ribbon-tab-scroller .ribbon-tab')
      const tabs = await strip.allTextContents()
      expect(tabs[0]?.trim()).toBe('Home')
      for (const name of [...tabs.slice(1), tabs[0]!]) {
        const tab = strip.filter({ hasText: new RegExp(`^${name.trim()}$`) })
        await tab.click()
        await expect(tab).toHaveClass(/active/)
        // the strip scrolls by whole pixels: a hairline of the label may stay under its edge
        await expect(tab).toBeInViewport({ ratio: 0.95 })
        await expect
          .poll(() => band.evaluate((el) => el.scrollWidth - el.clientWidth), { message: name })
          .toBeLessThanOrEqual(0)
      }
      await expect(strip.first()).toHaveClass(/active/)

      await page.locator('.stage-wrap').first().click()
      await page.keyboard.type('ab')
      const editor = page.locator('.slide-text-editor')
      await expect(editor).toBeFocused()

      await aiFold.click()
      const panel = page.locator('.ribbon-body [data-rbgroup="ai"] .rb-collapse-panel')
      await expect(panel).toBeVisible()
      await expect(editor).toBeFocused()
      const box = (await panel.boundingBox())!
      expect(box.x).toBeGreaterThanOrEqual(0)
      expect(box.x + box.width).toBeLessThanOrEqual(width)
      await expect(panel.locator('button')).toHaveText([
        'Genspark AI',
        'AI Beautify',
        'AI Fact Check',
        'AI Image',
      ])
      await expect(panel.locator('button', { hasText: 'AI Beautify' })).toBeEnabled()
      // a pick closes the folded group, as a menu does
      await panel.locator('button', { hasText: 'Genspark AI' }).click()
      await expect(panel).toHaveCount(0)
    } finally {
      app.process().kill('SIGKILL')
      await rm(dir, { recursive: true, force: true }).catch(() => {})
    }
  })
}
