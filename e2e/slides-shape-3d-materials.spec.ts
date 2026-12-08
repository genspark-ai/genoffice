import { test, expect, _electron as electron, type ElectronApplication } from '@playwright/test'
import { mkdtemp, writeFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { createRequire } from 'node:module'
import JSZip from 'jszip'
import type { ShapeRenderNode } from '../packages/pptx-render/src'
import type { SlidesApi } from '../apps/slides/src/shared/ipc'
import { holdEvaluations } from './helpers'

declare global {
  interface Window {
    slidesApi: SlidesApi
  }
}

/**
 * A 3-D shape of the clear material lets what lies behind it show, and the strips of a
 * round bevel run smoothly from one into the next.
 *
 * A small red rectangle lies behind the middle of a clear blue box on a white slide. A clear
 * rectangle with a black shadow shows the shadow through its face, as PowerPoint draws it.
 * Under isometricTopUp a shadow at 45 degrees lies level with the shape, to its right.
 */

const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

const shape = (id: number, box: number[], color: string, threeD: string) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Shape ${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
  `<p:spPr><a:xfrm><a:off x="${box[0]}" y="${box[1]}"/><a:ext cx="${box[2]}" cy="${box[3]}"/></a:xfrm>` +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
  `<a:solidFill><a:srgbClr val="${color}"/></a:solidFill><a:ln><a:noFill/></a:ln>${threeD}</p:spPr></p:sp>`

async function buildPptx(path: string): Promise<void> {
  const rig = '<a:lightRig rig="threePt" dir="t"/>'
  const slide =
    `<?xml version="1.0"?><p:sld ${P} ${R} ${A}><p:cSld><p:spTree>` +
    '<p:nvGrpSpPr/><p:grpSpPr/>' +
    shape(2, [2743200, 1600200, 457200, 342900], 'FF0000', '') +
    shape(
      3,
      [1143000, 685800, 3657600, 2171700],
      '4472C4',
      `<a:scene3d><a:camera prst="isometricLeftDown"/>${rig}</a:scene3d>` +
        '<a:sp3d extrusionH="457200" prstMaterial="clear"/>',
    ) +
    shape(
      4,
      [5943600, 3200400, 2286000, 1371600],
      '4472C4',
      `<a:scene3d><a:camera prst="orthographicFront"/>${rig}</a:scene3d>` +
        '<a:sp3d><a:bevelT w="190500" h="190500"/></a:sp3d>',
    ) +
    shape(
      5,
      [5943600, 457200, 1828800, 1143000],
      '4472C4',
      '<a:effectLst><a:outerShdw blurRad="0" dist="381000" dir="2700000" algn="ctr" rotWithShape="0">' +
        '<a:srgbClr val="000000"/></a:outerShdw></a:effectLst>' +
        `<a:scene3d><a:camera prst="orthographicFront"/>${rig}</a:scene3d>` +
        '<a:sp3d prstMaterial="clear"/>',
    ) +
    shape(
      6,
      [1371600, 3429000, 1828800, 1097280],
      '4472C4',
      '<a:effectLst><a:outerShdw blurRad="0" dist="304800" dir="2700000" algn="ctr" rotWithShape="0">' +
        '<a:srgbClr val="000000"/></a:outerShdw></a:effectLst>' +
        `<a:scene3d><a:camera prst="isometricTopUp"/>${rig}</a:scene3d><a:sp3d/>`,
    ) +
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
    `<?xml version="1.0"?><p:presentation ${P} ${R} ${A}><p:sldIdLst>` +
      '<p:sldId id="256" r:id="rId1"/>' +
      '</p:sldIdLst><p:sldSz cx="9144000" cy="5143500"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>',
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

test('a clear 3-D shape shows what is behind it; a round bevel is lit smoothly', async () => {
  test.setTimeout(180_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-shape-3d-materials-'))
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
    const nodes = await page.evaluate(
      async () => (await window.slidesApi.getRenderSlides())![0]!.nodes as never,
    )
    const [, box, bevelled, shadowed, tilted] = nodes as ShapeRenderNode[]

    // every face of the clear box is see-through, the strips of the bevel carry a blend
    const filled = box!.extrusion!.faces.filter((f) => f.color !== 'transparent')
    expect(filled.length).toBe(3)
    for (const f of filled) {
      expect(f.color).toMatch(/^#[0-9a-f]{8}$/i)
      const alpha = parseInt(f.color.slice(7), 16) / 255
      expect(alpha).toBeGreaterThan(0.44)
      expect(alpha).toBeLessThan(0.52)
    }
    const strips = bevelled!.extrusion!.faces.filter((f) => f.blend)
    expect(strips.length).toBeGreaterThanOrEqual(16)

    expect(await clickMenu(app, 'Slide Show', 'Play from Start')).toBe('clicked')
    await expect(page.locator('.slideshow .ss-counter')).toHaveText('1 / 1', pick)
    const green = (fx: number, fy: number, of = box!) =>
      page.evaluate(
        async ([x, y]) => {
          const slide = (await window.slidesApi.getRenderSlides())![0]!
          const canvas = document.querySelector<HTMLCanvasElement>('.slideshow canvas')!
          const rect = canvas.getBoundingClientRect()
          const k = (rect.width / slide.widthPx) * (canvas.width / rect.width)
          return canvas.getContext('2d')!.getImageData(x! * k, y! * k, 1, 1).data[1]!
        },
        [of.box.x + of.box.w * fx, of.box.y + of.box.h * fy] as const,
      )
    // the middle of the face lies over the red rectangle, a quarter further down over the page:
    // red comes through the one, white through the other
    await expect.poll(() => green(0.5, 0.5), pick).toBeLessThan(100)
    expect(await green(0.5, 0.75)).toBeGreaterThan(160)
    // the shadow lies under the whole clear face, not only beside it: dark where it is behind
    // the face and beside it, light in the corner of the face it does not reach
    expect(await green(0.5, 0.5, shadowed)).toBeLessThan(60)
    expect(await green(1.05, 0.9, shadowed)).toBeLessThan(30)
    expect(await green(0.05, 0.08, shadowed)).toBeGreaterThan(200)
    // the offset is taken in the tilted shape's own plane: the shadow is dark beside the right
    // corner and leaves the page white under the bottom one
    expect(tilted!.extrusion!.shadowPlaced).toBe(true)
    expect(await green(1.15, 0.364, tilted)).toBeLessThan(30)
    expect(await green(0.47, 1.167, tilted)).toBeGreaterThan(200)
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-shape-3d-materials.png' })
    await page.keyboard.press('Escape')
  } finally {
    app.process().kill('SIGKILL')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})
