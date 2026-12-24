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
 * Arrange as PowerPoint has it: Align to Slide / Align Selected Objects, the
 * cascading Align submenu of Home > Arrange, Lock, the Selection Pane's lock
 * column and row dragging, Reorder Objects, and Grid and Guides kept in the file.
 */

const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const SLIDE_W = 9144000
const SLIDE_H = 5143500

const box = (id: number, name: string, x: number, y: number): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
  `<p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="1371600" cy="914400"/></a:xfrm>` +
  '<a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></p:spPr>' +
  '<p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody>' +
  '</p:sp>'

async function buildPptx(path: string): Promise<void> {
  const slide =
    `<?xml version="1.0"?><p:sld ${P} ${R} ${A}><p:cSld><p:spTree>` +
    '<p:nvGrpSpPr/><p:grpSpPr/>' +
    box(4, 'Back box', 914400, 914400) +
    box(5, 'Middle box', 1600200, 1371600) +
    box(6, 'Far box', 5486400, 3200400) +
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
      `<p:sldSz cx="${SLIDE_W}" cy="${SLIDE_H}"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`,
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

async function launch(dir: string, pptx: string): Promise<ElectronApplication> {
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
  return app
}

/** clicks a menu bar item by its path of labels; false when it is missing or greyed out */
const menuClick = (app: ElectronApplication, path: string[]): Promise<boolean> =>
  app.evaluate(({ Menu }, labels) => {
    let items = Menu.getApplicationMenu()?.items ?? []
    let item: Electron.MenuItem | undefined
    for (const label of labels) {
      item = items.find((entry) => entry.label === label)
      items = item?.submenu?.items ?? []
    }
    if (!item?.enabled) return false
    item.click()
    return true
  }, path)

const menuChecked = (app: ElectronApplication, path: string[]): Promise<boolean | undefined> =>
  app.evaluate(({ Menu }, labels) => {
    let items = Menu.getApplicationMenu()?.items ?? []
    let item: Electron.MenuItem | undefined
    for (const label of labels) {
      item = items.find((entry) => entry.label === label)
      items = item?.submenu?.items ?? []
    }
    return item?.checked
  }, path)

interface Placed {
  name: string
  x: number
  y: number
  w: number
  h: number
  locked: boolean
}

/** the slide's objects back to front, with boxes as fractions of the slide */
const placed = (page: Page): Promise<Placed[]> =>
  page.evaluate(async () => {
    const slide = (await window.slidesApi.getRenderSlides())?.[0]
    const rows = await window.slidesApi.listObjects(0)
    if (!slide) return []
    return slide.nodes.map((node) => {
      const row = rows.find((r) => r.sourceId === node.sourceId)
      return {
        name: row?.name ?? '',
        x: node.box.x / slide.widthPx,
        y: node.box.y / slide.heightPx,
        w: node.box.w / slide.widthPx,
        h: node.box.h / slide.heightPx,
        locked: !!node.locked,
      }
    })
  })

const named = async (page: Page, name: string): Promise<Placed> =>
  (await placed(page)).find((p) => p.name === name)!

/** a point of the slide (fractions of its width and height) in window coordinates */
async function slidePoint(page: Page, fx: number, fy: number): Promise<[number, number]> {
  const r = await page.evaluate(async () => {
    const slide = (await window.slidesApi.getRenderSlides())?.[0]
    const content = document.querySelector('.stage-wrap .konvajs-content')!
    const b = content.getBoundingClientRect()
    // the stage carries the same bleed ring on every side of the slide
    const k = b.width / (slide!.widthPx + 320)
    return { x: b.x + 160 * k, y: b.y + 160 * k, w: slide!.widthPx * k, h: slide!.heightPx * k }
  })
  return [r.x + fx * r.w, r.y + fy * r.h]
}

const centreOf = async (page: Page, name: string): Promise<[number, number]> => {
  const p = await named(page, name)
  return slidePoint(page, p.x + p.w / 2, p.y + p.h / 2)
}

async function openPane(app: ElectronApplication, page: Page): Promise<void> {
  if (await page.locator('.selection-pane').isVisible()) return
  expect(await menuClick(app, ['Arrange', 'Selection Pane…'])).toBe(true)
  await expect(page.locator('.selection-pane')).toBeVisible()
}

const row = (page: Page, name: string) =>
  page.locator('.selection-pane-row', { hasText: name }).first()

const ALIGN = ['Arrange', 'Align or Distribute']
const near = (a: number, b: number): boolean => Math.abs(a - b) < 0.004

test('align to slide or to the selection, the Align submenu, Lock, and the Selection Pane', async () => {
  test.setTimeout(300_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-arrange-'))
  const pptx = join(dir, 'deck.pptx')
  await buildPptx(pptx)

  const app = await launch(dir, pptx)
  try {
    const page = await app.firstWindow()
    await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
    await openPane(app, page)
    await expect(page.locator('.selection-pane-row .selection-pane-name')).toHaveText([
      'Far box',
      'Middle box',
      'Back box',
    ])

    // one object: only Align to Slide, and Align Left puts it on the slide's left edge
    await row(page, 'Far box').click()
    await expect.poll(() => menuChecked(app, [...ALIGN, 'Align to Slide'])).toBe(true)
    expect(await menuClick(app, [...ALIGN, 'Align Selected Objects'])).toBe(false)
    expect(await menuClick(app, [...ALIGN, 'Align Left'])).toBe(true)
    await expect.poll(async () => near((await named(page, 'Far box')).x, 0)).toBe(true)

    // two objects align to each other until Align to Slide is picked
    await row(page, 'Back box').click()
    await row(page, 'Middle box').click({ modifiers: ['Shift'] })
    await expect.poll(() => menuChecked(app, [...ALIGN, 'Align Selected Objects'])).toBe(true)
    const middleBefore = await named(page, 'Middle box')
    expect(await menuClick(app, [...ALIGN, 'Align Right'])).toBe(true)
    await expect
      .poll(async () => near((await named(page, 'Back box')).x, middleBefore.x))
      .toBe(true)
    expect(near((await named(page, 'Middle box')).x, middleBefore.x)).toBe(true)

    expect(await menuClick(app, [...ALIGN, 'Align to Slide'])).toBe(true)
    await expect.poll(() => menuChecked(app, [...ALIGN, 'Align to Slide'])).toBe(true)
    expect(await menuClick(app, [...ALIGN, 'Align Right'])).toBe(true)
    await expect
      .poll(async () => {
        const p = await named(page, 'Back box')
        return near(p.x + p.w, 1)
      })
      .toBe(true)

    // Home > Arrange > Align is a submenu: pointer opens it, it stays inside the window
    const home = page.locator('.ribbon-tab', { hasText: /^Home$/ }).first()
    if (!(await home.evaluate((el) => el.classList.contains('active')))) await home.click()
    const arrange = page.locator('.rb-big:not(.rb-group-fold)', { hasText: 'Arrange' }).first()
    if (!(await arrange.isVisible())) {
      await page.locator('[data-ribbon-group="drawing"] > .rb-group-fold').click()
    }
    await arrange.click()
    const alignRow = page.locator('.rb-arrange-menu .rb-sub-trigger', { hasText: 'Align' })
    await expect(alignRow).toBeVisible()
    await alignRow.hover()
    const submenu = page.locator('.rb-submenu')
    await expect(submenu).toBeVisible()
    await expect(submenu.locator('[data-cmd="align-to-slide"]')).toHaveAttribute(
      'aria-checked',
      'true',
    )
    const fits = await submenu.evaluate((el) => {
      const r = el.getBoundingClientRect()
      return r.left >= 0 && r.top >= 0 && r.right <= innerWidth && r.bottom <= innerHeight
    })
    expect(fits).toBe(true)
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-arrange-align-submenu.png' })

    // keyboard: ArrowRight enters the submenu, ArrowLeft returns to its row
    await alignRow.focus()
    await page.keyboard.press('ArrowRight')
    await expect(submenu.locator('[data-cmd="align-objects:left"]')).toBeFocused()
    await page.keyboard.press('ArrowDown')
    await expect(submenu.locator('[data-cmd="align-objects:center-h"]')).toBeFocused()
    await page.keyboard.press('ArrowLeft')
    await expect(alignRow).toBeFocused()
    await expect(submenu).toBeHidden()

    // the pointer never left the row, so a click reopens it
    await alignRow.click()
    await submenu.locator('[data-cmd="align-objects:top"]').click()
    await expect(page.locator('.rb-arrange-menu')).toBeHidden()
    await expect.poll(async () => near((await named(page, 'Back box')).y, 0)).toBe(true)
    expect(near((await named(page, 'Middle box')).y, 0)).toBe(true)

    // Lock from the pane: the object keeps its place under a drag, an unlocked one moves
    await row(page, 'Far box').locator('.selection-pane-lock').click()
    await expect(row(page, 'Far box').locator('.selection-pane-lock')).toHaveAttribute(
      'aria-pressed',
      'true',
    )
    await expect.poll(async () => (await named(page, 'Far box')).locked).toBe(true)
    const drag = async (name: string): Promise<void> => {
      const [x, y] = await centreOf(page, name)
      await page.mouse.click(x, y)
      await page.mouse.move(x, y)
      await page.mouse.down()
      // left and down: the boxes sit at the slide's right edge, and one dragged off it cannot be clicked later
      await page.mouse.move(x - 40, y + 30, { steps: 6 })
      await page.mouse.move(x - 90, y + 60, { steps: 6 })
      await page.mouse.up()
    }
    const lockedAt = await named(page, 'Far box')
    await drag('Far box')
    const middleAt = await named(page, 'Middle box')
    await drag('Middle box')
    await expect
      .poll(async () => (await named(page, 'Middle box')).x < middleAt.x - 0.02)
      .toBe(true)
    const lockedNow = await named(page, 'Far box')
    expect([lockedNow.x, lockedNow.y]).toEqual([lockedAt.x, lockedAt.y])

    // dragging a pane row changes the stacking order
    await row(page, 'Back box').dragTo(row(page, 'Far box'), { targetPosition: { x: 40, y: 3 } })
    await expect(page.locator('.selection-pane-row .selection-pane-name')).toHaveText([
      'Back box',
      'Far box',
      'Middle box',
    ])

    // Reorder Objects: the layered view, driven from the keyboard
    // the box sits under the pane
    await page.locator('.selection-pane .ai-header-btn').click()
    await expect(page.locator('.selection-pane')).toBeHidden()
    // the dragged box is still selected: a click would start editing its text.
    // The canvas refits once the pane is gone, so the point is taken again until the menu is the box's
    const reorder = page.locator('.ctx-item', { hasText: /^Reorder Objects$/ })
    await expect
      .poll(async () => {
        if (await reorder.isVisible()) return true
        await page.keyboard.press('Escape')
        const [mx, my] = await centreOf(page, 'Middle box')
        await page.mouse.click(mx, my, { button: 'right' })
        return reorder.isVisible()
      })
      .toBe(true)
    await reorder.click()
    await expect(page.locator('.reorder-view')).toBeVisible()
    await expect(page.locator('.reorder-layer')).toHaveCount(3)
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-reorder-objects.png' })
    await expect(page.locator('.reorder-layer.active')).toBeFocused()
    // the picked object is at the back: two steps forward bring it to the front
    await page.keyboard.press('Shift+ArrowRight')
    await page.keyboard.press('Shift+ArrowRight')
    await page.keyboard.press('Enter')
    await expect(page.locator('.reorder-view')).toBeHidden()
    await openPane(app, page)
    await expect(page.locator('.selection-pane-row .selection-pane-name')).toHaveText([
      'Middle box',
      'Back box',
      'Far box',
    ])

    await page.evaluate(() => window.slidesApi.save())
    const saved = await JSZip.loadAsync(await readFile(pptx))
    const xml = await saved.file('ppt/slides/slide1.xml')!.async('string')
    const shapeOf = (name: string): string =>
      xml.split('<p:sp>').find((part) => part.includes(`name="${name}"`)) ?? ''
    expect(shapeOf('Far box')).toMatch(/<a:spLocks [^>]*noMove="1"[^>]*noResize="1"/)
    expect(shapeOf('Middle box')).not.toContain('noMove')
    expect([...xml.matchAll(/name="(\w+ box)"/g)].map((m) => m[1])).toEqual([
      'Far box',
      'Back box',
      'Middle box',
    ])
  } finally {
    // a failed step leaves the deck edited, and a graceful close would wait on the save prompt
    const exited = new Promise((done) => app.process().once('exit', done))
    app.process().kill('SIGKILL')
    await exited
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})

test('guides and grid: added, deleted, set up, and kept in the file', async () => {
  test.setTimeout(300_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-guides-'))
  const pptx = join(dir, 'deck.pptx')
  await buildPptx(pptx)
  const GRID = ['View', 'Grid and Guides']

  let app = await launch(dir, pptx)
  try {
    let page = await app.firstWindow()
    await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
    await expect(page.locator('.guide-line')).toHaveCount(0)

    const gridSubmenu = async (at: [number, number]) => {
      await page.mouse.click(at[0], at[1], { button: 'right' })
      await page.locator('.ctx-item', { hasText: 'Grid and Guides' }).hover()
      const sub = page.locator('.ctx-submenu')
      await expect(sub).toBeVisible()
      return sub
    }
    const empty = await slidePoint(page, 0.9, 0.2)
    const sub = await gridSubmenu(empty)
    await expect(sub.locator('.ctx-item')).toHaveText([
      'Add Vertical Guide',
      'Add Horizontal Guide',
      'Delete',
      'Smart Guides',
      'Guides',
      'Gridlines',
      'Snap to Grid',
      'Grid Options…',
    ])
    await expect(sub.locator('.ctx-item', { hasText: /^Delete$/ })).toBeDisabled()
    await sub.locator('.ctx-item', { hasText: 'Add Vertical Guide' }).click()
    // the guides show: the two a deck starts with and the new one
    await expect(page.locator('.guide-line.guide-v')).toHaveCount(2)
    await expect(page.locator('.guide-line.guide-h')).toHaveCount(1)
    await expect.poll(() => menuChecked(app, [...GRID, 'Guides'])).toBe(true)

    await (
      await gridSubmenu(empty)
    )
      .locator('.ctx-item', { hasText: 'Add Horizontal Guide' })
      .click()
    await expect(page.locator('.guide-line.guide-h')).toHaveCount(2)

    // Delete is for the guide that was right-clicked
    const guide = await page.locator('.guide-line.guide-h').last().boundingBox()
    const onGuide: [number, number] = [guide!.x + 30, guide!.y + guide!.height / 2]
    // a guide has a menu of its own, as PowerPoint's
    await page.mouse.click(onGuide[0], onGuide[1], { button: 'right' })
    await expect(
      page.locator('.ctx-menu').first().locator('> .ctx-item, > .ctx-sub-host > .ctx-item'),
    ).toHaveText(['Add Vertical Guide', 'Add Horizontal Guide', /^Color/, 'Delete'])
    await page.locator('.ctx-item', { hasText: /^Delete$/ }).click()
    await expect(page.locator('.guide-line.guide-h')).toHaveCount(1)
    await expect(page.locator('.guide-line.guide-v')).toHaveCount(2)

    // menu bar: Smart Guides is on by default, Snap to Grid is switched on
    expect(await menuChecked(app, [...GRID, 'Smart Guides'])).toBe(true)
    expect(await menuChecked(app, [...GRID, 'Snap to Grid'])).toBe(false)
    expect(await menuClick(app, [...GRID, 'Snap to Grid'])).toBe(true)
    await expect.poll(() => menuChecked(app, [...GRID, 'Snap to Grid'])).toBe(true)

    // Grid Options: show the grid
    expect(await menuClick(app, [...GRID, 'Grid Options…'])).toBe(true)
    const dialog = page.locator('.grid-options-dlg')
    await expect(dialog).toBeVisible()
    await expect(dialog.locator('h2')).toHaveText('Grid and Guides')
    const boxes = dialog.locator('input[type="checkbox"]')
    await expect(dialog.locator('label.dlg-check')).toHaveText([
      'Snap objects to grid',
      'Display grid on screen',
      'Display drawing guides on screen',
      'Display smart guides when shapes are aligned',
    ])
    // the dialog opens on what is on now: snap, guides and smart guides
    await expect(boxes.nth(0)).toBeChecked()
    await expect(boxes.nth(1)).not.toBeChecked()
    await expect(boxes.nth(2)).toBeChecked()
    await expect(boxes.nth(3)).toBeChecked()
    await boxes.nth(1).check()
    await boxes.nth(3).uncheck()
    await expect(dialog.locator('.modal-actions button')).toHaveText([
      'Set as Default',
      'Cancel',
      'OK',
    ])
    // Set as Default keeps this snap and spacing for new blank presentations
    const spacing = dialog.locator('.grid-options-spacing input')
    const shownSpacing = await spacing.inputValue()
    await spacing.fill(String(Number(shownSpacing) * 2))
    const setDefault = dialog.locator('button[name="grid-set-default"]')
    await setDefault.click()
    await expect(setDefault).toBeDisabled()
    await spacing.fill(shownSpacing)
    await expect(setDefault).toBeEnabled()
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-grid-options.png' })
    await dialog.locator('button.primary').click()
    await expect(dialog).toBeHidden()
    await expect(page.locator('.grid-overlay')).toBeVisible()
    await expect.poll(() => menuChecked(app, [...GRID, 'Gridlines'])).toBe(true)
    await expect.poll(() => menuChecked(app, [...GRID, 'Smart Guides'])).toBe(false)
    await expect.poll(() => menuChecked(app, [...GRID, 'Guides'])).toBe(true)

    await page.evaluate(() => window.slidesApi.save())
    const saved = await JSZip.loadAsync(await readFile(pptx))
    const pres = await saved.file('ppt/presentation.xml')!.async('string')
    const list = /<p15:sldGuideLst\b[\s\S]*?<\/p15:sldGuideLst>/.exec(pres)?.[0] ?? ''
    expect(list.match(/<p15:guide\b/g)).toHaveLength(3)
    expect(list.match(/orient="horz"/g)).toHaveLength(1)
    // the centre guides sit at half the slide, in eighths of a point
    expect(list).toContain(`pos="${Math.round(SLIDE_W / 2 / 1587.5)}"`)
    expect(list).toContain(`pos="${Math.round(SLIDE_H / 2 / 1587.5)}"`)
    const view = await saved.file('ppt/viewProps.xml')!.async('string')
    expect(/<p:cSldViewPr\b[^>]*>/.exec(view)?.[0]).toMatch(/snapToGrid="1"/)
    // Guides on/off is the app's, as in PowerPoint; the slide view lists the guides themselves
    expect(view).not.toContain('showGuides')
    expect(/<p:guideLst>[\s\S]*?<\/p:guideLst>/.exec(view)?.[0].match(/<p:guide\b/g)).toHaveLength(
      3,
    )
    expect(list.match(/<p15:clr><a:srgbClr val="A4A3A4"\/><\/p15:clr>/g)).toHaveLength(3)
    const types = await saved.file('[Content_Types].xml')!.async('string')
    expect(types).toContain('/ppt/viewProps.xml')
    await app.close().catch(() => {})

    app = await launch(dir, pptx)
    page = await app.firstWindow()
    await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
    await expect(page.locator('.guide-line.guide-v')).toHaveCount(2)
    await expect(page.locator('.guide-line.guide-h')).toHaveCount(1)
    await expect.poll(() => menuChecked(app, [...GRID, 'Snap to Grid'])).toBe(true)
    await expect.poll(() => menuChecked(app, [...GRID, 'Guides'])).toBe(true)

    // a new blank presentation starts with the default set above, and is not dirty for it
    const here = await page.evaluate(() => window.slidesApi.getViewSettings())
    const [fresh] = await Promise.all([
      app.waitForEvent('window'),
      menuClick(app, ['File', 'New Presentation']),
    ])
    await expect(fresh.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
    const blank = await fresh.evaluate(() => window.slidesApi.getViewSettings())
    expect(blank?.snapToGrid).toBe(true)
    // twice this deck's spacing, as typed in the dialog's unit
    expect(Math.abs(blank!.gridSpacingEmu / here!.gridSpacingEmu - 2)).toBeLessThan(0.1)
    expect(await fresh.evaluate(() => window.slidesApi.isDirty())).toBe(false)
  } finally {
    await app.close().catch(() => {})
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})
