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
 * Three things PowerPoint has in these places: Edit › Paste Special… (the
 * clipboard as one chosen format), the Animation Painter (one object's
 * animations given to the next object clicked) and Preview on the Transitions
 * tab. Every step goes through the application menu or a control reached at
 * any window width.
 */

const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

const box = (id: number, name: string, x: number): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
  `<p:spPr><a:xfrm><a:off x="${x}" y="1143000"/><a:ext cx="2743200" cy="2286000"/></a:xfrm>` +
  '<a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></p:spPr>' +
  '<p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody>' +
  '</p:sp>'

async function buildPptx(path: string, transition = ''): Promise<void> {
  const slide =
    `<?xml version="1.0"?><p:sld ${P} ${R} ${A}><p:cSld><p:spTree>` +
    '<p:nvGrpSpPr/><p:grpSpPr/>' +
    box(4, 'Left box', 1143000) +
    box(5, 'Right box', 4572000) +
    `</p:spTree></p:cSld>${transition}</p:sld>`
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
  transition = '',
): Promise<{ app: ElectronApplication; page: Page; dir: string }> {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-paste-painter-'))
  const pptx = join(dir, 'deck.pptx')
  await buildPptx(pptx, transition)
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

async function closeDeck(app: ElectronApplication, page: Page, dir: string): Promise<void> {
  // an unsaved deck asks before closing, and nobody answers
  await page.evaluate(() => window.slidesApi.save()).catch(() => {})
  await app.close().catch(() => {})
  await rm(dir, { recursive: true, force: true }).catch(() => {})
}

/** clicks an item of the application menu, wherever it is nested under `top` */
const clickMenu = (app: ElectronApplication, top: string, label: string): Promise<string> =>
  app.evaluate(
    ({ Menu }, [top, label]) => {
      type Item = Electron.MenuItem
      const find = (items: Item[]): Item | undefined => {
        for (const item of items) {
          if (item.label === label) return item
          const nested = item.submenu && find(item.submenu.items)
          if (nested) return nested
        }
        return undefined
      }
      const menu = Menu.getApplicationMenu()?.items.find((item) => item.label === top)
      const item = find(menu?.submenu?.items ?? [])
      if (!item) return 'missing'
      if (!item.enabled) return 'disabled'
      item.click()
      return 'clicked'
    },
    [top, label] as const,
  )

const nodeTypes = (page: Page): Promise<string[]> =>
  page.evaluate(async () =>
    ((await window.slidesApi.getRenderSlides())?.[0]?.nodes ?? []).map((node) => node.type),
  )

const nodeText = (page: Page, index: number): Promise<string> =>
  page.evaluate(async (index) => {
    const node = (await window.slidesApi.getRenderSlides())?.[0]?.nodes[index]
    const lines = node && 'text' in node ? (node.text?.lines ?? []) : []
    return lines.map((line) => line.runs.map((run) => run.text).join('')).join('\n')
  }, index)

const animations = (page: Page): Promise<string[]> =>
  page.evaluate(async () =>
    (await window.slidesApi.getAnimations(0)).map((a) => `${a.targetName}:${a.effect}`),
  )

/**
 * Clicks the middle of the slide's nth object. The stage is the slide plus an
 * equal margin on every side; the click waits until the stage has stopped
 * moving and nothing (an open ribbon panel) lies over the point.
 */
async function clickObject(page: Page, index: number): Promise<void> {
  const locate = () =>
    page.evaluate(async (index) => {
      const slide = (await window.slidesApi.getRenderSlides())?.[0]
      const stage = [...document.querySelectorAll('.stage-wrap .konvajs-content')]
        .map((el) => el.getBoundingClientRect())
        .sort((a, b) => b.width - a.width)[0]
      const node = slide?.nodes[index]
      if (!slide || !stage || !node) return null
      const scale = (stage.width - stage.height) / (slide.widthPx - slide.heightPx)
      const margin = (stage.width - scale * slide.widthPx) / 2
      const x = Math.round(stage.x + margin + (node.box.x + node.box.w / 2) * scale)
      const y = Math.round(stage.y + margin + (node.box.y + node.box.h / 2) * scale)
      const hit = document.elementFromPoint(x, y)
      return { x, y, onStage: hit?.tagName === 'CANVAS' && !!hit.closest('.stage-wrap') }
    }, index)
  let at = await locate()
  await expect
    .poll(
      async () => {
        const before = at
        at = await locate()
        return !!at && at.onStage && at.x === before?.x && at.y === before?.y
      },
      { timeout: 15_000 },
    )
    .toBe(true)
  await page.mouse.click(at!.x, at!.y)
}

/**
 * Selects the nth object through its Selection Pane row (rows run front to
 * back), so the selection is a state to wait for and not the luck of a click
 * on a canvas that may still be settling.
 */
async function selectObject(app: ElectronApplication, page: Page, index: number): Promise<void> {
  const rows = page.locator('.selection-pane-row')
  if ((await rows.count()) === 0) {
    expect(await clickMenu(app, 'Arrange', 'Selection Pane…')).toBe('clicked')
    await expect(rows.first()).toBeVisible()
  }
  const count = (await nodeTypes(page)).length
  await expect(rows).toHaveCount(count)
  const row = rows.nth(count - 1 - index)
  await row.click({ timeout: 15_000 })
  await expect(row).toHaveClass(/selected/)
  await expect(page.locator('.selection-pane-row.selected')).toHaveCount(1)
  await expect(page.locator('.slide-text-editor')).toHaveCount(0)
  // the pane row keeps the keyboard; typing reaches the object once it lets go
  await row.blur()
}

const openTab = (page: Page, name: string): Promise<void> =>
  page
    .locator('.ribbon-tab')
    .filter({ hasText: new RegExp(`^${name}$`) })
    .click({ timeout: 15_000 })

/** closes the panel of a folded ribbon group, which would lie over the slide */
async function closeFoldedPanel(page: Page, group: string): Promise<void> {
  const panel = page.locator('.ribbon-body .rb-collapse-panel')
  if (await panel.isVisible())
    await page.locator(`.ribbon-body [data-rbgroup="${group}"] button.rb-big`).first().click()
  await expect(panel).toHaveCount(0)
}

/** a ribbon control that a narrow window may have folded into its group's one button */
async function ribbonControl(page: Page, group: string, label: RegExp) {
  const control = page.locator('.ribbon-body button').filter({ hasText: label }).first()
  const folded = page.locator(`.ribbon-body [data-rbgroup="${group}"] button.rb-big`).first()
  await expect(control.or(folded).first()).toBeVisible({ timeout: 15_000 })
  if (!(await control.isVisible())) await folded.click({ timeout: 15_000 })
  return control
}

const pasteFormats = (page: Page) => page.locator('.paste-special-list [role="option"]')

/** Enter belongs to the list only once the dialog has given it the focus, a frame after it is drawn */
async function pressEnterInList(page: Page): Promise<void> {
  await expect(page.locator('.paste-special-list')).toBeFocused()
  await page.keyboard.press('Enter')
}

/** an Entrance effect from the gallery's drop-down: the ribbon itself shows only the first few */
async function pickEntrance(page: Page, name: string): Promise<void> {
  const more = page.locator('.ribbon-body button[data-anim-more="entr"]')
  const folded = page.locator('.ribbon-body [data-rbgroup="animEntr"] button.rb-big').first()
  await expect(more.or(folded).first()).toBeVisible({ timeout: 15_000 })
  if (!(await more.isVisible())) await folded.click({ timeout: 15_000 })
  await more.click({ timeout: 15_000 })
  await page
    .locator('[data-anim-gallery="entr"] button')
    .filter({ hasText: new RegExp(`^${name}$`) })
    .click({ timeout: 15_000 })
}

test('Paste Special pastes a copied object as an object or as a picture, and text into the text being edited', async () => {
  test.setTimeout(180_000)
  const { app, page, dir } = await openDeck()
  try {
    await selectObject(app, page, 0)
    expect(await clickMenu(app, 'Edit', 'Copy')).toBe('clicked')
    const clipboardNow = () => page.evaluate(() => window.slidesApi.clipboardContents())
    await expect.poll(clipboardNow, { timeout: 15_000 }).toMatchObject({ source: 'elements' })
    // the picture of the copy reaches the clipboard a moment after the objects do
    await expect.poll(clipboardNow, { timeout: 15_000 }).toMatchObject({ image: true })

    expect(await clickMenu(app, 'Edit', 'Paste Special…')).toBe('clicked')
    await expect(pasteFormats(page)).toHaveText(['GenOffice Slides Object', 'Picture (PNG)'])
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-paste-special.png' })
    await pasteFormats(page).filter({ hasText: 'Picture (PNG)' }).click()
    await page.locator('.modal-actions button.primary').click()
    await expect.poll(() => nodeTypes(page)).toEqual(['shape', 'shape', 'picture'])

    expect(await clickMenu(app, 'Edit', 'Paste Special…')).toBe('clicked')
    await expect(pasteFormats(page).first()).toHaveClass(/picked/)
    await pressEnterInList(page)
    await expect.poll(() => nodeTypes(page)).toEqual(['shape', 'shape', 'picture', 'shape'])

    // the pasted copy lies on top, clear of the picture in the middle of the slide
    await selectObject(app, page, 3)
    await page.keyboard.type('xy')
    const editor = page.locator('.slide-text-editor')
    await expect(editor).toBeFocused()
    // objects are still what the clipboard holds: they land on the slide, the typed text is kept
    expect(await clickMenu(app, 'Edit', 'Paste Special…')).toBe('clicked')
    await expect(pasteFormats(page)).toHaveText(['GenOffice Slides Object', 'Picture (PNG)'])
    await pressEnterInList(page)
    await expect
      .poll(() => nodeTypes(page))
      .toEqual(['shape', 'shape', 'picture', 'shape', 'shape'])
    await expect(editor).toHaveCount(0)
    expect(await nodeText(page, 3)).toBe('xy')

    await app.evaluate(({ clipboard }) => clipboard.writeText('plain'))
    await selectObject(app, page, 4)
    await page.keyboard.type('ab')
    await expect(editor).toBeFocused()
    expect(await clickMenu(app, 'Edit', 'Paste Special…')).toBe('clicked')
    await expect(pasteFormats(page)).toHaveText(['HTML Format', 'Unformatted Text'])
    await expect(editor).toHaveCount(1)
    await pasteFormats(page).filter({ hasText: 'Unformatted Text' }).click()
    await page.locator('.modal-actions button.primary').click()
    await expect(editor).toHaveText('abplain')
    await expect(editor).toBeFocused()
  } finally {
    await closeDeck(app, page, dir)
  }
})

test("the Animation Painter gives one object's animations to the next object clicked, once", async () => {
  test.setTimeout(180_000)
  const { app, page, dir } = await openDeck()
  try {
    await selectObject(app, page, 0)
    await openTab(page, 'Animations')
    const painter = () => ribbonControl(page, 'animAdvanced', /^Animation Painter$/)
    await expect(await painter()).toBeDisabled()
    await pickEntrance(page, 'Fade')
    await expect.poll(() => animations(page)).toEqual(['Left box:fade'])

    // the pick let go of the shape: the painter picks up from a selected object
    await expect(await painter()).toBeDisabled()
    await selectObject(app, page, 0)
    await expect(await painter()).toBeEnabled()
    await (await painter()).click()
    await expect(await painter()).toHaveClass(/active/)
    await closeFoldedPanel(page, 'animAdvanced')
    // a click the canvas was not ready for leaves the painter on: try again, a click with it off only selects
    await expect(async () => {
      await clickObject(page, 1)
      await expect
        .poll(() => animations(page), { timeout: 2_000 })
        .toEqual(['Left box:fade', 'Right box:fade'])
    }).toPass({ timeout: 20_000 })
    await expect(await painter()).not.toHaveClass(/active/)
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-animation-painter.png' })

    // the painter is used up: another click only selects
    await clickObject(page, 0)
    await expect.poll(() => animations(page)).toEqual(['Left box:fade', 'Right box:fade'])

    expect(await clickMenu(app, 'Edit', 'Undo')).toBe('clicked')
    await expect.poll(() => animations(page)).toEqual(['Left box:fade'])
  } finally {
    await closeDeck(app, page, dir)
  }
})

test("Preview on the Transitions tab replays the slide's transition, and is off for a slide without one", async () => {
  test.setTimeout(180_000)
  const { app, page, dir } = await openDeck('<p:transition><p:push dir="l"/></p:transition>')
  try {
    await openTab(page, 'Transitions')
    const preview = page.locator('.ribbon-body button').filter({ hasText: /^Preview$/ })
    const playing = page.locator('.stage-rel[data-transition-preview]')
    await expect(preview).toBeEnabled()
    await expect(playing).toHaveCount(0)
    await preview.click()
    await expect(page.locator('.stage-rel[data-transition-preview="push"]')).toHaveCount(1)

    await page
      .locator('.ribbon-body button')
      .filter({ hasText: /^None$/ })
      .click()
    await expect(preview).toBeDisabled()
  } finally {
    await closeDeck(app, page, dir)
  }
})
