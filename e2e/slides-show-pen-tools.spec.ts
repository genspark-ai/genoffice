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
 * The pen tools of a running show: Pointer Options in the show's right-click
 * menu, ink that stays on its slide for the rest of the show, a stroke eraser,
 * and the question at the end whether the ink is kept in the deck.
 */

const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

const box = (id: number, name: string, x: number): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
  `<p:spPr><a:xfrm><a:off x="${x}" y="1143000"/><a:ext cx="1828800" cy="1371600"/></a:xfrm>` +
  '<a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></p:spPr>' +
  '<p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody>' +
  '</p:sp>'

const slideXml = (boxes: string): string =>
  `<?xml version="1.0"?><p:sld ${P} ${R} ${A}><p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>` +
  `${boxes}</p:spTree></p:cSld></p:sld>`

async function buildPptx(path: string): Promise<void> {
  const slides = [
    slideXml(box(4, 'One', 457200)),
    slideXml(box(4, 'Two', 457200)),
    slideXml(box(4, 'Three', 457200)),
  ]
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>' +
      slides
        .map(
          (_, i) =>
            `<Override PartName="/ppt/slides/slide${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`,
        )
        .join('') +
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
      slides.map((_, i) => `<p:sldId id="${256 + i}" r:id="rId${i + 1}"/>`).join('') +
      '</p:sldIdLst><p:sldSz cx="9144000" cy="5143500"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>',
  )
  zip.file(
    'ppt/_rels/presentation.xml.rels',
    `<?xml version="1.0"?><Relationships xmlns="${RELS}">` +
      slides
        .map(
          (_, i) =>
            `<Relationship Id="rId${i + 1}" Type="${OFFICE_DOC}/slide" Target="slides/slide${i + 1}.xml"/>`,
        )
        .join('') +
      '</Relationships>',
  )
  slides.forEach((xml, i) => zip.file(`ppt/slides/slide${i + 1}.xml`, xml))
  await writeFile(path, await zip.generateAsync({ type: 'nodebuffer' }))
}

async function launch(
  dir: string,
  pptx: string,
): Promise<{ app: ElectronApplication; page: Page }> {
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
  return { app, page }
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

const mod = process.platform === 'darwin' ? 'Meta' : 'Control'

/** whether ink is drawn at a point of the slide (0..1), on the ink layer inside `within` */
const inkAt = (page: Page, within: string, x: number, y: number): Promise<boolean> =>
  page.evaluate(
    ([within, x, y]) => {
      const canvas = document.querySelector<HTMLCanvasElement>(`${within} .ink-layer canvas`)
      if (!canvas) return false
      const data = canvas
        .getContext('2d')!
        .getImageData(Math.round(x * canvas.width), Math.round(y * canvas.height), 1, 1).data
      return data[3]! > 0
    },
    [within, x, y] as const,
  )

/**
 * Waits until the slide inside `within` has stopped changing size: a show lays
 * out again when its window finishes growing to the screen, and a drag begun
 * before that would land beside the points it was aimed at.
 */
async function settled(page: Page, within: string): Promise<void> {
  let last = ''
  await expect
    .poll(async () => {
      const box = JSON.stringify(await page.locator(`${within} .ink-layer`).boundingBox())
      const same = box === last
      last = box
      return same
    })
    .toBe(true)
}

/** drags across the slide inside `within`, from and to points given as 0..1 of the slide */
async function drag(
  page: Page,
  within: string,
  from: [number, number],
  to: [number, number],
): Promise<void> {
  const box = (await page.locator(`${within} .ink-layer`).boundingBox())!
  const at = ([x, y]: [number, number]) => [box.x + x * box.width, box.y + y * box.height] as const
  await page.mouse.move(...at(from))
  await page.mouse.down()
  await page.mouse.move(...at([(from[0] + to[0]) / 2, (from[1] + to[1]) / 2]), { steps: 4 })
  await page.mouse.move(...at(to), { steps: 4 })
  await page.mouse.up()
}

const inkNodes = (page: Page): Promise<number[]> =>
  page.evaluate(async () =>
    ((await window.slidesApi.getRenderSlides()) ?? []).map(
      // kept ink is an ink object, as PowerPoint stores it
      (slide) => slide.nodes.filter((n) => n.type === 'picture' && !!n.ink).length,
    ),
  )

test('a show draws with the pen, keeps the ink on its slide, erases a stroke, and keeps or discards it at the end', async () => {
  test.setTimeout(240_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-show-pen-'))
  const pptx = join(dir, 'deck.pptx')
  await buildPptx(pptx)
  const show = '.slideshow'
  const pick = { timeout: 15_000 }

  const { app, page } = await launch(dir, pptx)
  try {
    expect(await clickMenu(app, 'Slide Show', 'Play from Start')).toBe('clicked')
    const counter = page.locator('.slideshow .ss-counter')
    await expect(counter).toHaveText('1 / 3', { timeout: 15_000 })

    /** opens the show's menu and its Pointer Options flyout */
    const pointerOptions = async () => {
      await page.locator(show).click({ button: 'right', position: { x: 40, y: 40 } })
      const top = page.locator('.ctx-menu').first()
      await top
        .locator(':scope > .ctx-sub-host > .ctx-item', { hasText: /^Pointer Options/ })
        .hover()
      return top.locator(':scope > .ctx-sub-host > .ctx-submenu')
    }
    const rowsOf = (menu: ReturnType<typeof page.locator>) =>
      menu.locator(':scope > .ctx-item, :scope > .ctx-sub-host > .ctx-item')

    // the menu's rows, as PowerPoint's show has them
    let options = await pointerOptions()
    await expect(rowsOf(page.locator('.ctx-menu').first())).toHaveText([
      'Next',
      'Previous',
      'Last Viewed',
      /^By Title/,
      /^Custom show/,
      /^Screen/,
      /^Pointer Options/,
      'Use Presenter View',
      'Keep Slides Updated',
      'Update Slides',
      'End Show',
    ])
    for (const off of ['Keep Slides Updated', 'Update Slides'])
      await expect(
        rowsOf(page.locator('.ctx-menu').first()).filter({ hasText: off }),
      ).toBeDisabled()
    await expect(rowsOf(options)).toHaveText([
      'Automatic',
      'Hidden',
      'Visible',
      'Pen',
      'Laser Pointer',
      'Highlighter',
      'Eraser',
      /^Erase Pen/,
      /^Pen Color/,
      /^Laser Color/,
    ])
    await expect(options.locator(':scope > .ctx-item', { hasText: /^Eraser$/ })).toBeDisabled()
    // Pen Color opens inside Pointer Options
    await rowsOf(options)
      .filter({ hasText: /^Pen Color/ })
      .hover()
    const colours = options.locator('.ctx-submenu .ctx-item')
    await expect(colours).toHaveText([
      'Black',
      'White',
      'Red',
      'Green',
      'Blue',
      'Cyan',
      'Magenta',
      'Yellow',
      'Grey',
      'Reset',
    ])
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-show-pointer-options.png' })
    await colours.filter({ hasText: 'Blue' }).click(pick)
    await expect(page.locator('.ctx-menu')).toHaveCount(0)

    await page.keyboard.press(`${mod}+p`)
    await settled(page, show)
    await drag(page, show, [0.3, 0.7], [0.7, 0.7])
    await expect.poll(() => inkAt(page, show, 0.5, 0.7)).toBe(true)
    // drawing does not move the show on
    await expect(counter).toHaveText('1 / 3')

    // the ink belongs to its slide: gone on the next, back on return
    await page.keyboard.press('ArrowRight')
    await expect(counter).toHaveText('2 / 3')
    expect(await inkAt(page, show, 0.5, 0.7)).toBe(false)
    await drag(page, show, [0.3, 0.8], [0.7, 0.8])
    await expect.poll(() => inkAt(page, show, 0.5, 0.8)).toBe(true)
    await page.keyboard.press('ArrowLeft')
    await expect(counter).toHaveText('1 / 3')
    await expect.poll(() => inkAt(page, show, 0.5, 0.7)).toBe(true)

    // the eraser, from the menu alone, takes the whole stroke it touches
    await drag(page, show, [0.3, 0.6], [0.7, 0.6])
    await expect.poll(() => inkAt(page, show, 0.5, 0.6)).toBe(true)
    options = await pointerOptions()
    await options.locator(':scope > .ctx-item', { hasText: /^Eraser$/ }).click(pick)
    await drag(page, show, [0.4, 0.55], [0.4, 0.65])
    await expect.poll(() => inkAt(page, show, 0.6, 0.6)).toBe(false)
    expect(await inkAt(page, show, 0.5, 0.7)).toBe(true)
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-show-pen-ink.png' })

    // one Esc puts the pointer back and asks about the ink, with the show still up
    await page.keyboard.press('Escape')
    const keep = page.locator('.modal.keep-ink-dlg')
    await expect(keep).toContainText('Want to keep your ink annotations?')
    await expect(keep.getByRole('button')).toHaveText(['Discard', 'Keep'])
    await expect(counter).toHaveText('1 / 3')
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-show-keep-ink.png' })
    expect(await inkNodes(page)).toEqual([0, 0, 0])
    await keep.getByRole('button', { name: 'Keep' }).click(pick)
    await expect(page.locator(show)).toHaveCount(0)
    await expect.poll(() => inkNodes(page)).toEqual([1, 1, 0])

    // kept in one step
    await page.keyboard.press(`${mod}+z`)
    await expect.poll(() => inkNodes(page)).toEqual([0, 0, 0])

    // Esc on the question discards: the show ends and the deck is as it was
    expect(await clickMenu(app, 'Slide Show', 'Play from Start')).toBe('clicked')
    await expect(counter).toHaveText('1 / 3', { timeout: 15_000 })
    await page.keyboard.press(`${mod}+p`)
    await settled(page, show)
    await drag(page, show, [0.3, 0.7], [0.7, 0.7])
    await expect.poll(() => inkAt(page, show, 0.5, 0.7)).toBe(true)
    await page.keyboard.press('Escape')
    await expect(keep).toBeVisible()
    await page.keyboard.press('Escape')
    await expect(page.locator(show)).toHaveCount(0)
    await expect(keep).toHaveCount(0)
    expect(await inkNodes(page)).toEqual([0, 0, 0])

    // a show with no ink ends on one Esc
    expect(await clickMenu(app, 'Slide Show', 'Play from Start')).toBe('clicked')
    await expect(counter).toHaveText('1 / 3', { timeout: 15_000 })
    await page.keyboard.press(`${mod}+p`)
    await page.keyboard.press('Escape')
    await expect(page.locator(show)).toHaveCount(0)
    await expect(keep).toHaveCount(0)

    // a press that never moved is a dot of ink: drawn, asked about and kept
    expect(await clickMenu(app, 'Slide Show', 'Play from Start')).toBe('clicked')
    await expect(counter).toHaveText('1 / 3', { timeout: 15_000 })
    await page.keyboard.press(`${mod}+p`)
    await settled(page, show)
    const layer = (await page.locator(`${show} .ink-layer`).boundingBox())!
    await page.mouse.click(layer.x + layer.width * 0.5, layer.y + layer.height * 0.75)
    await expect.poll(() => inkAt(page, show, 0.5, 0.75)).toBe(true)
    await page.keyboard.press('Escape')
    await expect(keep).toBeVisible()
    await keep.getByRole('button', { name: 'Keep' }).click(pick)
    await expect(page.locator(show)).toHaveCount(0)
    await expect.poll(() => inkNodes(page)).toEqual([1, 0, 0])
    await page.keyboard.press(`${mod}+z`)
    await expect.poll(() => inkNodes(page)).toEqual([0, 0, 0])

    // Presenter View: the same tools on its slide pane, and the same question at the end
    expect(await clickMenu(app, 'Slide Show', 'Presenter View')).toBe('clicked')
    const pane = '.pv-stagebox'
    await expect(page.locator(pane)).toBeVisible({ timeout: 15_000 })
    await page.getByRole('button', { name: 'Highlighter' }).click(pick)
    await settled(page, pane)
    await drag(page, pane, [0.3, 0.7], [0.7, 0.7])
    await expect.poll(() => inkAt(page, pane, 0.5, 0.7)).toBe(true)
    await page.getByRole('button', { name: 'Eraser' }).click(pick)
    await drag(page, pane, [0.5, 0.65], [0.5, 0.75])
    await expect.poll(() => inkAt(page, pane, 0.6, 0.7)).toBe(false)
    await page.keyboard.press(`${mod}+p`)
    await expect(page.getByRole('group', { name: 'Pen Color' })).toBeVisible()
    await page.getByRole('button', { name: 'Blue' }).click(pick)
    await drag(page, pane, [0.3, 0.8], [0.7, 0.8])
    await expect.poll(() => inkAt(page, pane, 0.5, 0.8)).toBe(true)
    await page.getByRole('button', { name: 'Highlighter' }).click(pick)
    await drag(page, pane, [0.3, 0.6], [0.7, 0.6])
    await expect.poll(() => inkAt(page, pane, 0.5, 0.6)).toBe(true)
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-presenter-pen-tools.png' })
    await page.keyboard.press('Escape')
    await expect(keep).toBeVisible()
    await expect(page.locator(pane)).toBeVisible()
    await keep.getByRole('button', { name: 'Keep' }).click(pick)
    await expect(page.locator(pane)).toHaveCount(0)
    // an ink object per tool, the highlighter's under the pen's though it was drawn last
    await expect.poll(() => inkNodes(page)).toEqual([2, 0, 0])
    const tools = await page.evaluate(async () =>
      ((await window.slidesApi.getRenderSlides()) ?? [])[0]!.nodes.flatMap((n) =>
        n.type === 'picture' && n.ink ? [n.ink.map((t) => !!t.highlighter)] : [],
      ),
    )
    expect(tools).toEqual([[true], [false]])
  } finally {
    app.process().kill('SIGKILL')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})

test('while the show asks about its ink nothing moves it: not a key, a click or the slide timing', async () => {
  test.setTimeout(240_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-show-pen-'))
  const pptx = join(dir, 'deck.pptx')
  await buildPptx(pptx)
  const show = '.slideshow'

  const { app, page } = await launch(dir, pptx)
  try {
    // slide 1 moves on by itself after four seconds
    expect(
      await page.evaluate(() =>
        window.slidesApi.setTransitionOptions({ slideIndex: 0, advanceMs: 4000 }),
      ),
    ).toBe(true)
    expect(await clickMenu(app, 'Slide Show', 'Play from Start')).toBe('clicked')
    const counter = page.locator('.slideshow .ss-counter')
    await expect(counter).toHaveText('1 / 3', { timeout: 15_000 })
    await page.keyboard.press(`${mod}+p`)
    await settled(page, show)
    await drag(page, show, [0.3, 0.7], [0.7, 0.7])
    await expect.poll(() => inkAt(page, show, 0.5, 0.7)).toBe(true)
    await page.keyboard.press('Escape')
    const keep = page.locator('.modal.keep-ink-dlg')
    await expect(keep).toBeVisible()
    await expect(counter).toHaveText('1 / 3')

    await page.keyboard.press('ArrowRight')
    await page.keyboard.press('End')
    await page.mouse.click(20, 20)
    // longer than the slide's own time: its timer would have turned the page by now
    await page.waitForTimeout(4500)
    await expect(counter).toHaveText('1 / 3')
    await expect(keep).toBeVisible()
    expect(await inkAt(page, show, 0.5, 0.7)).toBe(true)

    await keep.getByRole('button', { name: 'Keep' }).click({ timeout: 15_000 })
    await expect(page.locator(show)).toHaveCount(0)
    await expect.poll(() => inkNodes(page)).toEqual([1, 0, 0])
  } finally {
    app.process().kill('SIGKILL')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})
