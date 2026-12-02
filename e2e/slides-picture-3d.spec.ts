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
import type { PictureRenderNode } from '../packages/pptx-render/src'
import type { SlidesApi } from '../apps/slides/src/shared/ipc'
import { holdEvaluations } from './helpers'

declare global {
  interface Window {
    slidesApi: SlidesApi
  }
}

/**
 * A picture under a 3-D camera: it is drawn through the camera in the show, stays
 * selectable by its flat frame, and takes a picture style that carries 3-D.
 *
 * The picture is one flat blue on a white slide, so a sampled point is either.
 */

const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const PNG = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAgAAAAGCAIAAABxZ0isAAAAFUlEQVR42mNUcFjAgA0wMeAA9JAAAJeaAQyHBUNIAAAAAElFTkSuQmCC',
  'base64',
)
const CAMERAS = ['isometricTopUp', 'perspectiveRelaxed']

async function buildPptx(path: string): Promise<void> {
  const slide = (camera: string) =>
    `<?xml version="1.0"?><p:sld ${P} ${R} ${A}><p:cSld><p:spTree>` +
    '<p:nvGrpSpPr/><p:grpSpPr/>' +
    '<p:pic><p:nvPicPr><p:cNvPr id="4" name="Photo"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>' +
    '<p:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>' +
    '<p:spPr><a:xfrm><a:off x="2514600" y="1143000"/><a:ext cx="4114800" cy="2857500"/></a:xfrm>' +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
    `<a:scene3d><a:camera prst="${camera}"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>` +
    '</p:spPr></p:pic></p:spTree></p:cSld></p:sld>'
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Default Extension="png" ContentType="image/png"/>' +
      '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>' +
      CAMERAS.map(
        (_, i) =>
          `<Override PartName="/ppt/slides/slide${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`,
      ).join('') +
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
      CAMERAS.map((_, i) => `<p:sldId id="${256 + i}" r:id="rId${i + 1}"/>`).join('') +
      '</p:sldIdLst><p:sldSz cx="9144000" cy="5143500"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>',
  )
  zip.file(
    'ppt/_rels/presentation.xml.rels',
    `<?xml version="1.0"?><Relationships xmlns="${RELS}">` +
      CAMERAS.map(
        (_, i) =>
          `<Relationship Id="rId${i + 1}" Type="${OFFICE_DOC}/slide" Target="slides/slide${i + 1}.xml"/>`,
      ).join('') +
      '</Relationships>',
  )
  CAMERAS.forEach((camera, i) => {
    zip.file(`ppt/slides/slide${i + 1}.xml`, slide(camera))
    zip.file(
      `ppt/slides/_rels/slide${i + 1}.xml.rels`,
      `<?xml version="1.0"?><Relationships xmlns="${RELS}">` +
        `<Relationship Id="rId1" Type="${OFFICE_DOC}/image" Target="../media/image1.png"/>` +
        '</Relationships>',
    )
  })
  zip.file('ppt/media/image1.png', PNG)
  await writeFile(path, await zip.generateAsync({ type: 'nodebuffer' }))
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

const picture = (page: Page, slideIndex: number): Promise<PictureRenderNode> =>
  page.evaluate(
    async (i) => (await window.slidesApi.getRenderSlides())![i]!.nodes[0] as never,
    slideIndex,
  )

/** a point of the picture frame, which both slides have in the same place (fractions of the flat frame), on the edit stage, in window px */
const onStage = (page: Page, fx: number, fy: number) =>
  page.evaluate(
    async ([fx, fy]) => {
      const slide = (await window.slidesApi.getRenderSlides())![0]!
      const stage = [...document.querySelectorAll('.stage-wrap .konvajs-content')]
        .map((el) => el.getBoundingClientRect())
        .sort((a, b) => b.width - a.width)[0]!
      // the stage is the slide plus an equal margin on every side
      const scale = (stage.width - stage.height) / (slide.widthPx - slide.heightPx)
      const margin = (stage.width - scale * slide.widthPx) / 2
      const { box } = slide.nodes[0]!
      return {
        x: stage.x + margin + (box.x + box.w * fx!) * scale,
        y: stage.y + margin + (box.y + box.h * fy!) * scale,
      }
    },
    [fx, fy] as const,
  )

/** whether the running show has the picture's blue at a point of the slide (render px) */
const blueInShow = (page: Page, slideIndex: number, x: number, y: number) =>
  page.evaluate(
    async ([i, x, y]) => {
      const slide = (await window.slidesApi.getRenderSlides())![i!]!
      const canvas = document.querySelector<HTMLCanvasElement>('.slideshow canvas')!
      const rect = canvas.getBoundingClientRect()
      const k = (rect.width / slide.widthPx) * (canvas.width / rect.width)
      const [r, , b, a] = canvas.getContext('2d')!.getImageData(x! * k, y! * k, 1, 1).data
      return a! > 200 && b! > r! + 60
    },
    [slideIndex, x, y] as const,
  )

const project = (m: number[], x: number, y: number): [number, number] => {
  const d = m[6]! * x + m[7]! * y + m[8]!
  return [(m[0]! * x + m[1]! * y + m[2]!) / d, (m[3]! * x + m[4]! * y + m[5]!) / d]
}

async function openPictureControl(page: Page, group: string, label: string): Promise<void> {
  const control = page.locator(`.ribbon-body button[aria-label="${label}"]`).first()
  const folded = page.locator(
    `.ribbon-body [data-rbgroup="${group}"] > .ribbon-group-items > .rb-drop-wrap > button.rb-big`,
  )
  await expect(control.or(folded).first()).toBeVisible({ timeout: 15_000 })
  if (!(await control.isVisible())) await folded.first().click({ timeout: 15_000 })
  await control.click({ timeout: 15_000 })
}

test('a picture under a 3-D camera is drawn through it, selected by its flat frame, and takes a 3-D picture style', async () => {
  test.setTimeout(240_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-picture-3d-'))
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
  try {
    const page = await app.firstWindow()
    await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
    const pick = { timeout: 15_000 }

    const tilted = await picture(page, 0)
    const receding = await picture(page, 1)
    expect(tilted.projection?.affine).toBe(true)
    expect(receding.projection?.affine).toBe(false)
    // the frame itself is where the file puts it
    expect(tilted.box.w / tilted.box.h).toBeCloseTo(4114800 / 2857500, 2)
    expect(tilted.box.rotationDeg).toBe(0)

    // the show: blue where the camera puts the picture, white in the corner of the flat frame it left
    expect(await clickMenu(app, 'Slide Show', 'Play from Start')).toBe('clicked')
    const counter = page.locator('.slideshow .ss-counter')
    await expect(counter).toHaveText('1 / 2', pick)
    const at = (node: PictureRenderNode, fx: number, fy: number): [number, number] => {
      const [x, y] = project(node.projection!.matrix, node.box.w * fx, node.box.h * fy)
      return [node.box.x + x, node.box.y + y]
    }
    const flat = (node: PictureRenderNode, fx: number, fy: number): [number, number] => [
      node.box.x + node.box.w * fx,
      node.box.y + node.box.h * fy,
    ]
    await expect.poll(() => blueInShow(page, 0, ...at(tilted, 0.5, 0.5)), pick).toBe(true)
    for (const [fx, fy] of [
      [0.1, 0.1],
      [0.9, 0.1],
      [0.9, 0.9],
      [0.1, 0.9],
    ] as const) {
      expect(await blueInShow(page, 0, ...at(tilted, fx, fy)), `drawn ${fx},${fy}`).toBe(true)
    }
    expect(await blueInShow(page, 0, ...flat(tilted, 0.04, 0.04))).toBe(false)
    expect(await blueInShow(page, 0, ...flat(tilted, 0.96, 0.96))).toBe(false)

    await page.keyboard.press('ArrowRight')
    await expect(counter).toHaveText('2 / 2', pick)
    await expect.poll(() => blueInShow(page, 1, ...at(receding, 0.5, 0.5)), pick).toBe(true)
    expect(await blueInShow(page, 1, ...at(receding, 0.05, 0.1))).toBe(true)
    expect(await blueInShow(page, 1, ...at(receding, 0.95, 0.9))).toBe(true)
    // the far edge is shorter than the near one
    const width = (fy: number) => at(receding, 1, fy)[0] - at(receding, 0, fy)[0]
    expect(width(0)).toBeLessThan(width(1) * 0.95)
    expect(await blueInShow(page, 1, ...flat(receding, 0.02, 0.03))).toBe(false)
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-picture-3d-show.png' })
    await page.keyboard.press('Escape')

    // a click in the corner of the flat frame, where nothing of the picture is drawn, selects it
    const formatTab = page.locator('.ribbon-tab.active')
    await expect(async () => {
      const corner = await onStage(page, 0.04, 0.04)
      await page.mouse.click(corner.x, corner.y)
      await expect(formatTab).toHaveText('Picture Format', { timeout: 1_000 })
    }).toPass({ timeout: 20_000 })

    await openPictureControl(page, 'picStyles', 'Quick Styles')
    await page.locator('[aria-label="Metal Frame"]').click(pick)
    // the editor stays on the slide the show ended on, and both slides have the picture in the same place
    const bevelled = async () => {
      for (const i of [0, 1]) if ((await picture(page, i)).projection?.veils.length) return i
      return -1
    }
    await expect.poll(bevelled, pick).toBeGreaterThanOrEqual(0)
    const styled = await bevelled()
    await page.evaluate(() => window.slidesApi.save())
    const zip = await JSZip.loadAsync(await readFile(pptx))
    const xml = await zip.file(`ppt/slides/slide${styled + 1}.xml`)!.async('string')
    expect(xml).toContain('<a:camera prst="perspectiveFront" fov="5400000"/>')
    expect(xml).toContain(
      '<a:sp3d extrusionH="25400"><a:bevelT w="304800" h="152400" prst="hardEdge"/>' +
        '<a:extrusionClr><a:srgbClr val="000000"/></a:extrusionClr></a:sp3d>',
    )
    expect(xml).not.toContain(CAMERAS[styled]!)
    const other = await zip.file(`ppt/slides/slide${2 - styled}.xml`)!.async('string')
    expect(other).toContain(CAMERAS[1 - styled]!)
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-picture-3d-style.png' })
  } finally {
    // an unsaved deck asks before closing, and nobody answers
    app.process().kill('SIGKILL')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})
