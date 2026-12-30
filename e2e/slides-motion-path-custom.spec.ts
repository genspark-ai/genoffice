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
import { holdEvaluations, revealInGroup } from './helpers'

declare global {
  interface Window {
    slidesApi: SlidesApi
  }
}

/**
 * Path Animation > Custom and what Effect Options does to a path of one's own:
 * - Draw Line and Draw Freeform are drawn on the slide for the selected object and saved
 *   as custom paths;
 * - in Edit Points, Delete takes the picked point out of the path, not the object off the slide;
 * - Origin > Locked keeps the path where it is on the slide when its object is moved, in one
 *   undo step with the move.
 * Positions are worked out from the slide's own box, so the window's width does not matter.
 */

const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const SLIDE_W = 9144000
const SLIDE_H = 5143500
const BOX = { x: 457200, y: 2286000, cx: 3657600, cy: 914400 }
/** the middle of the object, in fractions of the slide: where a path's 0,0 is */
const MID = { x: (BOX.x + BOX.cx / 2) / SLIDE_W, y: (BOX.y + BOX.cy / 2) / SLIDE_H }

const SHAPE =
  '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Mover"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
  `<p:spPr><a:xfrm><a:off x="${BOX.x}" y="${BOX.y}"/><a:ext cx="${BOX.cx}" cy="${BOX.cy}"/></a:xfrm>` +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></p:spPr>' +
  '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>'

async function buildPptx(path: string): Promise<void> {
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
    `<?xml version="1.0"?><p:presentation ${P} ${R} ${A}><p:sldIdLst>` +
      '<p:sldId id="256" r:id="rId1"/></p:sldIdLst>' +
      `<p:sldSz cx="${SLIDE_W}" cy="${SLIDE_H}"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`,
  )
  zip.file(
    'ppt/_rels/presentation.xml.rels',
    `<?xml version="1.0"?><Relationships xmlns="${RELS}">` +
      `<Relationship Id="rId1" Type="${OFFICE_DOC}/slide" Target="slides/slide1.xml"/>` +
      '</Relationships>',
  )
  zip.file(
    'ppt/slides/slide1.xml',
    `<?xml version="1.0"?><p:sld ${P} ${R} ${A}><p:cSld><p:spTree>` +
      '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
      `<p:grpSpPr/>${SHAPE}</p:spTree></p:cSld></p:sld>`,
  )
  await writeFile(path, await zip.generateAsync({ type: 'nodebuffer' }))
}

async function openDeck(): Promise<{
  app: ElectronApplication
  page: Page
  dir: string
  pptx: string
}> {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-path-custom-'))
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
  // the deck itself is open, not only the window
  await expect
    .poll(() => page.evaluate(async () => (await window.slidesApi.getRenderSlides())?.length), {
      timeout: 30_000,
    })
    .toBe(1)
  return { app, page, dir, pptx }
}

/** a deck left unsaved asks before closing, and nobody answers: the process is ended instead */
async function endDeck(app: ElectronApplication, dir: string): Promise<void> {
  app.process().kill('SIGKILL')
  await rm(dir, { recursive: true, force: true }).catch(() => {})
}

const clickMenu = (app: ElectronApplication, top: string, label: string): Promise<boolean> =>
  app.evaluate(
    ({ Menu }, [top, label]) => {
      const menu = Menu.getApplicationMenu()?.items.find((item) => item.label === top)
      const item = menu?.submenu?.items.find((entry) => entry.label === label)
      item?.click()
      return !!item
    },
    [top, label] as const,
  )

/** a point given as fractions of the slide, in window coordinates */
async function slidePoint(page: Page, fx: number, fy: number): Promise<[number, number]> {
  const r = await page.evaluate(async () => {
    const slide = (await window.slidesApi.getRenderSlides())?.[0]
    const stage = [...document.querySelectorAll('.stage-wrap .konvajs-content')]
      .map((el) => el.getBoundingClientRect())
      .sort((a, b) => b.width - a.width)[0]!
    // the stage is the slide plus an equal margin on every side
    const scale = (stage.width - stage.height) / (slide!.widthPx - slide!.heightPx)
    const margin = (stage.width - scale * slide!.widthPx) / 2
    return {
      x: stage.x + margin,
      y: stage.y + margin,
      w: slide!.widthPx * scale,
      h: slide!.heightPx * scale,
    }
  })
  return [r.x + fx * r.w, r.y + fy * r.h]
}

const openTab = (page: Page, name: string): Promise<void> =>
  page
    .locator('.ribbon-tab')
    .filter({ hasText: new RegExp(`^${name}$`) })
    .click({ timeout: 15_000 })

/** a ribbon control that a narrow window may have folded into its group's one button */
async function ribbonControl(page: Page, group: string, label: RegExp) {
  const control = page
    .locator('.ribbon-body button:not(.rb-group-fold)')
    .filter({ hasText: label })
    .first()
  const folded = page
    .locator(`.ribbon-body [data-ribbon-group="${group}"] button.rb-group-fold`)
    .first()
  await revealInGroup(control.first(), folded.first())
  return control
}

async function drag(page: Page, from: [number, number], to: [number, number]): Promise<void> {
  await page.mouse.move(...from)
  await page.mouse.down()
  for (let i = 1; i <= 8; i++) {
    await page.mouse.move(
      from[0] + ((to[0] - from[0]) * i) / 8,
      from[1] + ((to[1] - from[1]) * i) / 8,
    )
  }
  await page.mouse.up()
}

/** the numbers of the n-th effect's path, to the hundredth of the slide a pointer can be told to */
const pathOf = (page: Page, index: number): Promise<number[]> =>
  page.evaluate(async (index) => {
    const path = (await window.slidesApi.getAnimations(0))[index]?.motionPath ?? ''
    return (path.match(/-?\d+(?:\.\d+)?/g) ?? []).map((v) => Math.round(Number(v) * 100) / 100)
  }, index)

const moverTop = (page: Page): Promise<number> =>
  page.evaluate(async () => {
    const slide = (await window.slidesApi.getRenderSlides())![0]!
    return slide.nodes.find((n) => !n.decoration)!.box.y / slide.heightPx
  })

/** Path Animation > Custom > one of the drawing tools; the slide then waits for the path */
async function pickDrawTool(page: Page, kind: string): Promise<void> {
  await page.locator('.ribbon-body button[data-anim-more="path"]').click({ timeout: 15_000 })
  const drop = page.locator('[data-anim-gallery="path"]')
  await expect(drop.locator('button[data-anim-path-draw]')).toHaveText([
    'Draw Curve',
    'Draw Freeform',
    'Draw Line',
    'Draw Scribble',
  ])
  await drop.locator(`button[data-anim-path-draw="${kind}"]`).click({ timeout: 15_000 })
  await expect(drop).toHaveCount(0)
  await expect
    .poll(() =>
      page.evaluate(() =>
        [...document.querySelectorAll<HTMLElement>('.stage-wrap .konvajs-content')].some(
          (el) => el.parentElement?.style.cursor === 'crosshair',
        ),
      ),
    )
    .toBe(true)
}

/** Effect Options with its menu open; an entry closes the menu when it is picked */
async function effectOptions(page: Page) {
  const options = await ribbonControl(page, 'animAdvanced', /^Effect Options$/)
  await options.click({ timeout: 15_000 })
  const menu = page.locator('[data-anim-effect-options]')
  await expect(menu).toHaveCount(1)
  return { options, menu }
}

test('a Line and a Freeform path are drawn on the slide, the point menu closes and opens the path and smooths a point, a point is deleted, a locked path stays put when its object moves, and the file holds them as PowerPoint writes drawn paths', async () => {
  test.setTimeout(240_000)
  const { app, page, dir, pptx } = await openDeck()
  try {
    const formatTab = page.locator('.ribbon-tab').filter({ hasText: /Format$/ })
    await expect(async () => {
      await page.mouse.click(...(await slidePoint(page, MID.x, MID.y)))
      await expect(formatTab).toHaveCount(1, { timeout: 1_000 })
    }).toPass({ timeout: 20_000 })
    await openTab(page, 'Animations')
    // a new effect is played once where it is applied; the slide is worked on after that
    const preview = page.locator('.anim-preview-overlay')

    // Line for the selected object, as PowerPoint keeps it: where it was drawn until the Animation
    // Pane has been shown, from the object's centre after that
    const drawLine = async (drawn: number[], kept: number[]): Promise<void> => {
      await pickDrawTool(page, 'line')
      await drag(
        page,
        await slidePoint(page, MID.x + drawn[0]!, MID.y + drawn[1]!),
        await slidePoint(page, MID.x + drawn[2]!, MID.y + drawn[3]!),
      )
      await expect.poll(() => pathOf(page, 0)).toEqual(kept)
      await expect(preview).toHaveCount(0, { timeout: 30_000 })
    }
    const first = [0.3, -0.3, 0.5, -0.2]
    await drawLine(first, first)
    // the new effect is the selection and the object is let go of: a path drawn now replaces
    // that effect and stays where it was drawn
    await expect(formatTab).toHaveCount(0)
    const line = [0.3, -0.25, 0.5, -0.15]
    await drawLine(line, line)
    expect(await page.evaluate(async () => (await window.slidesApi.getAnimations(0)).length)).toBe(
      1,
    )
    const pane = await ribbonControl(page, 'animAdvanced', /^Animation Pane$/)
    await pane.click({ timeout: 15_000 })
    await expect(page.locator('.anim-pane')).toHaveCount(1)
    await pane.click({ timeout: 15_000 })
    await expect(page.locator('.anim-pane')).toHaveCount(0)
    // with the object selected again the next path is a new effect
    await expect(async () => {
      await page.mouse.click(...(await slidePoint(page, MID.x, MID.y)))
      await expect(formatTab).toHaveCount(1, { timeout: 1_000 })
    }).toPass({ timeout: 20_000 })

    // Freeform: a corner at every click, the first at the object's centre; the double-click is the last one
    const corners = [
      [0, 0],
      [0.1, 0.2],
      [0.3, 0.1],
      [0.4, 0.2],
    ] as const
    const at = (i: number, dx = 0, dy = 0): Promise<[number, number]> =>
      slidePoint(page, MID.x + corners[i]![0] + dx, MID.y + corners[i]![1] + dy)
    await pickDrawTool(page, 'freeform')
    for (const i of [0, 1, 2]) await page.mouse.click(...(await at(i, 0.2, 0.1)))
    await page.mouse.dblclick(...(await at(3, 0.2, 0.1)))
    await expect.poll(() => pathOf(page, 1)).toEqual(corners.flat())
    await expect(preview).toHaveCount(0, { timeout: 30_000 })
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-motion-path-freeform.png' })

    // Edit Points: a right-click on a point opens PowerPoint's menu
    let { menu } = await effectOptions(page)
    await menu.locator('button[data-anim-path-edit]').click({ timeout: 15_000 })
    const rows = page.locator('.ctx-menu .ctx-item')
    const row = (label: string) => page.locator('.ctx-menu .ctx-item', { hasText: label })
    const closed = (): Promise<boolean> =>
      page.evaluate(async () =>
        /Z$/.test((await window.slidesApi.getAnimations(0))[1]?.motionPath ?? ''),
      )
    await page.mouse.click(...(await at(1)), { button: 'right' })
    await expect(rows).toHaveText([
      'Add Point',
      'Delete Point',
      'Open Path',
      'Close Path',
      'Smooth Point',
      'Straight Point',
      'Corner Point',
      'Exit Edit Point',
    ])
    await expect(row('Open Path')).toBeDisabled()
    await expect(row('Corner Point')).toHaveClass(/ctx-checked/)
    await row('Close Path').click({ timeout: 15_000 })
    await expect.poll(closed).toBe(true)
    await page.mouse.click(...(await at(1)), { button: 'right' })
    await expect(row('Close Path')).toBeDisabled()
    await row('Open Path').click({ timeout: 15_000 })
    await expect.poll(closed).toBe(false)
    await expect.poll(() => pathOf(page, 1)).toEqual(corners.flat())
    // Exit Edit Point leaves Edit Points; Effect Options turns it on again
    await page.mouse.click(...(await at(1)), { button: 'right' })
    await row('Exit Edit Point').click({ timeout: 15_000 })
    ;({ menu } = await effectOptions(page))
    await expect(menu.locator('button[data-anim-path-edit]')).not.toHaveClass(/active/)
    await menu.locator('button[data-anim-path-edit]').click({ timeout: 15_000 })

    // Delete takes the picked corner out and leaves the object on the slide
    await page.mouse.click(...(await at(1)))
    await page.keyboard.press('Delete')
    await expect.poll(() => pathOf(page, 1)).toEqual([corners[0], corners[2], corners[3]].flat())
    // Smooth Point bends the runs on both sides of the middle corner; it is then the checked row
    await page.mouse.click(...(await at(2)), { button: 'right' })
    await row('Smooth Point').click({ timeout: 15_000 })
    await expect
      .poll(() =>
        page.evaluate(async () =>
          ((await window.slidesApi.getAnimations(0))[1]?.motionPath ?? '').replace(/[^MLCZ]/g, ''),
        ),
      )
      .toBe('MCC')
    await page.mouse.click(...(await at(2)), { button: 'right' })
    await expect(row('Smooth Point')).toHaveClass(/ctx-checked/)
    await row('Smooth Point').click({ timeout: 15_000 })
    await expect(page.locator('.ctx-menu')).toHaveCount(0)
    const kept = await pathOf(page, 1)
    expect(kept).toHaveLength(14)
    expect(
      await page.evaluate(
        async () =>
          (await window.slidesApi.getRenderSlides())![0]!.nodes.filter((n) => !n.decoration).length,
      ),
    ).toBe(1)
    ;({ menu } = await effectOptions(page))
    await expect(menu.locator('button[data-anim-path-edit]')).toHaveClass(/active/)
    await menu.locator('button[data-anim-path-edit]').click({ timeout: 15_000 })

    // Origin: Unlocked until Locked is picked
    ;({ menu } = await effectOptions(page))
    await expect(menu.locator('button[data-anim-path-origin]')).toHaveText(['Locked', 'Unlocked'])
    await expect(menu.locator('button[data-anim-path-origin="unlocked"]')).toHaveClass(/active/)
    await menu.locator('button[data-anim-path-origin="locked"]').click({ timeout: 15_000 })
    await expect
      .poll(() =>
        page.evaluate(async () => (await window.slidesApi.getAnimations(0))[1]?.pathLocked),
      )
      .toBe(true)

    // the object goes up; the locked path stays on the slide, the unlocked Line goes with the object
    const top = await moverTop(page)
    await drag(page, await slidePoint(page, 0.1, MID.y), await slidePoint(page, 0.1, MID.y - 0.2))
    await expect.poll(() => moverTop(page)).toBeLessThan(top - 0.1)
    const moved = top - (await moverTop(page))
    await expect
      .poll(async () => {
        const now = await pathOf(page, 1)
        return now.every((v, i) => Math.abs(v - (kept[i]! + (i % 2 ? moved : 0))) < 0.011)
      })
      .toBe(true)
    expect(await pathOf(page, 0)).toEqual(line)

    expect((await page.evaluate(() => window.slidesApi.save())).ok).toBe(true)
    const xml = await (
      await JSZip.loadAsync(await readFile(pptx))
    )
      .file('ppt/slides/slide1.xml')!
      .async('string')
    // as PowerPoint writes a drawn path: eased, a space after the last point, a type for every point
    expect(
      xml.match(/presetID="0" presetClass="path" presetSubtype="0" accel="50000" decel="50000"/g),
    ).toHaveLength(2)
    const motions = [
      ...xml.matchAll(
        /<p:animMotion origin="layout" path="([^"]*)" pathEditMode="(\w+)" ptsTypes="(A*)">/g,
      ),
    ]
    expect(motions.map((m) => [m[2], m[3]])).toEqual([
      ['relative', 'AA'],
      ['fixed', 'AAA'],
    ])
    expect(motions[0]![1]).toMatch(/^M -?[\d.]+ -?[\d.]+ L -?[\d.]+ -?[\d.]+ $/)
    expect(motions[1]![1]).toMatch(/^M -?[\d.]+ -?[\d.]+ (?:C (?:-?[\d.]+ ){6}){2}$/)

    // the move and what it did to the locked path are one step
    expect(await clickMenu(app, 'Edit', 'Undo')).toBe(true)
    await expect.poll(async () => Math.abs((await moverTop(page)) - top)).toBeLessThan(0.005)
    await expect.poll(() => pathOf(page, 1)).toEqual(kept)
  } finally {
    await endDeck(app, dir)
  }
})

test('a click on a path picks it, its end and start markers are dragged without Edit Points, and one undo takes a drag back (genoffice#3520)', async () => {
  test.setTimeout(180_000)
  const { app, page, dir } = await openDeck()
  try {
    const formatTab = page.locator('.ribbon-tab').filter({ hasText: /Format$/ })
    const selectMover = () =>
      expect(async () => {
        await page.mouse.click(...(await slidePoint(page, MID.x, MID.y)))
        await expect(formatTab).toHaveCount(1, { timeout: 1_000 })
      }).toPass({ timeout: 20_000 })
    const preview = page.locator('.anim-preview-overlay')
    const at = (dx: number, dy: number): Promise<[number, number]> =>
      slidePoint(page, MID.x + dx, MID.y + dy)
    const drawLine = async (index: number, line: number[]): Promise<void> => {
      await selectMover()
      await pickDrawTool(page, 'line')
      await drag(page, await at(line[0]!, line[1]!), await at(line[2]!, line[3]!))
      await expect.poll(() => pathOf(page, index)).toEqual(line)
      await expect(preview).toHaveCount(0, { timeout: 30_000 })
    }
    await selectMover()
    await openTab(page, 'Animations')
    const upper = [0.1, -0.3, 0.3, -0.3]
    const lower = [0.1, 0.3, 0.3, 0.3]
    await drawLine(0, upper)
    await drawLine(1, lower)
    // the second path's effect is the selection: both paths are on the slide, the first one plain
    await expect(formatTab).toHaveCount(0)

    // a click on the first path picks its effect: its end marker is then the one dragged
    await page.mouse.click(...(await at(0.2, -0.3)))
    await drag(page, await at(0.3, -0.3), await at(0.4, -0.1))
    await expect.poll(() => pathOf(page, 0)).toEqual([0.1, -0.3, 0.4, -0.1])
    expect(await pathOf(page, 1)).toEqual(lower)
    await expect(formatTab).toHaveCount(0)

    // the start marker moves the start and leaves the end
    await drag(page, await at(0.1, -0.3), await at(0.05, -0.2))
    await expect.poll(() => pathOf(page, 0)).toEqual([0.05, -0.2, 0.4, -0.1])
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-motion-path-end-markers.png' })

    expect(await clickMenu(app, 'Edit', 'Undo')).toBe(true)
    await expect.poll(() => pathOf(page, 0)).toEqual([0.1, -0.3, 0.4, -0.1])

    // the other path is picked the same way and stretched from its own end
    await page.mouse.click(...(await at(0.2, 0.3)))
    await drag(page, await at(0.3, 0.3), await at(0.3, 0.2))
    await expect.poll(() => pathOf(page, 1)).toEqual([0.1, 0.3, 0.3, 0.2])
    expect(await pathOf(page, 0)).toEqual([0.1, -0.3, 0.4, -0.1])
    expect(await page.evaluate(async () => (await window.slidesApi.getAnimations(0)).length)).toBe(
      2,
    )
  } finally {
    await endDeck(app, dir)
  }
})
