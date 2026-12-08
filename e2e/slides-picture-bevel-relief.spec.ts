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
 * A picture's bevel is relief: each side of it is lit for the way it leans and, under a
 * camera, the face stands above the outline. And a picture in a turned, flipped group is
 * cropped where it is drawn.
 *
 * The picture is one flat blue on a white slide, so the light on a point is its brightness.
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
const BEVEL = 304800
const FRAME = [2514600, 1143000, 4114800, 2857500] as const

const pic = (name: string, box: readonly number[], extra = '') =>
  `<p:pic><p:nvPicPr><p:cNvPr id="${name.length + 3}" name="${name}"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>` +
  '<p:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>' +
  `<p:spPr><a:xfrm><a:off x="${box[0]}" y="${box[1]}"/><a:ext cx="${box[2]}" cy="${box[3]}"/></a:xfrm>` +
  `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${extra}</p:spPr></p:pic>`

const bevelled = (camera: string) =>
  pic(
    'Photo',
    FRAME,
    `<a:scene3d><a:camera prst="${camera}"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>` +
      `<a:sp3d><a:bevelT w="${BEVEL}" h="${BEVEL}" prst="circle"/></a:sp3d>`,
  )

// a group in the middle of the slide, turned a quarter and flipped left-right
const GROUP = [3429000, 2114550, 2286000, 914400] as const
const INSIDE = [3429000, 2114550, 1828800, 914400] as const
const turnedGroup =
  '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="20" name="Album"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
  `<p:grpSpPr><a:xfrm rot="5400000" flipH="1"><a:off x="${GROUP[0]}" y="${GROUP[1]}"/><a:ext cx="${GROUP[2]}" cy="${GROUP[3]}"/>` +
  `<a:chOff x="${GROUP[0]}" y="${GROUP[1]}"/><a:chExt cx="${GROUP[2]}" cy="${GROUP[3]}"/></a:xfrm></p:grpSpPr>` +
  pic('Inside', INSIDE) +
  '<p:sp><p:nvSpPr><p:cNvPr id="22" name="Tag"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
  '<p:spPr><a:xfrm><a:off x="5257800" y="2114550"/><a:ext cx="457200" cy="914400"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="C00000"/></a:solidFill></p:spPr></p:sp>' +
  '</p:grpSp>'

async function buildPptx(path: string, bodies: string[]): Promise<void> {
  const zip = new JSZip()
  const each = (make: (n: number) => string) => bodies.map((_, i) => make(i + 1)).join('')
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Default Extension="png" ContentType="image/png"/>' +
      '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>' +
      each(
        (n) =>
          `<Override PartName="/ppt/slides/slide${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`,
      ) +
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
      each((n) => `<p:sldId id="${255 + n}" r:id="rId${n}"/>`) +
      '</p:sldIdLst><p:sldSz cx="9144000" cy="5143500"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>',
  )
  zip.file(
    'ppt/_rels/presentation.xml.rels',
    `<?xml version="1.0"?><Relationships xmlns="${RELS}">` +
      each(
        (n) =>
          `<Relationship Id="rId${n}" Type="${OFFICE_DOC}/slide" Target="slides/slide${n}.xml"/>`,
      ) +
      '</Relationships>',
  )
  bodies.forEach((body, i) => {
    zip.file(
      `ppt/slides/slide${i + 1}.xml`,
      `<?xml version="1.0"?><p:sld ${P} ${R} ${A}><p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>` +
        `${body}</p:spTree></p:cSld></p:sld>`,
    )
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

async function openDeck(bodies: string[]) {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-bevel-'))
  const pptx = join(dir, 'deck.pptx')
  await buildPptx(pptx, bodies)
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
  return { app, page, dir, pptx }
}

const finish = async (app: ElectronApplication, dir: string) => {
  // an unsaved deck asks before closing, and nobody answers
  app.process().kill('SIGKILL')
  await rm(dir, { recursive: true, force: true }).catch(() => {})
}

const clickMenu = (app: ElectronApplication, path: string[]): Promise<string> =>
  app.evaluate(({ Menu }, path) => {
    let items = Menu.getApplicationMenu()?.items ?? []
    let item: Electron.MenuItem | undefined
    for (const label of path) {
      item = items.find((candidate) => candidate.label === label)
      if (!item) return `missing ${label}`
      items = item.submenu?.items ?? []
    }
    if (!item!.enabled) return 'disabled'
    item!.click()
    return 'clicked'
  }, path)

const pick = { timeout: 15_000 }

const picture = (page: Page, slideIndex: number): Promise<PictureRenderNode> =>
  page.evaluate(
    async (i) => (await window.slidesApi.getRenderSlides())![i]!.nodes[0] as never,
    slideIndex,
  )

/** the colour the running show has at a point of the slide (render px), as [r, g, b, a] */
const inShow = (page: Page, slideIndex: number, x: number, y: number): Promise<number[]> =>
  page.evaluate(
    async ([i, x, y]) => {
      const slide = (await window.slidesApi.getRenderSlides())![i!]!
      const canvas = document.querySelector<HTMLCanvasElement>('.slideshow canvas')!
      const k = canvas.width / slide.widthPx
      return [...canvas.getContext('2d')!.getImageData(x! * k, y! * k, 1, 1).data]
    },
    [slideIndex, x, y] as const,
  )
const light = (c: number[]) => c[0]! + c[1]! + c[2]!
const same = (a: number[], b: number[]) => a.every((v, i) => Math.abs(v - b[i]!) <= 2)
const isBlue = (c: number[]) => c[3]! > 200 && c[2]! > c[0]! + 60

const project = (m: number[], x: number, y: number): [number, number] => {
  const d = m[6]! * x + m[7]! * y + m[8]!
  return [(m[0]! * x + m[1]! * y + m[2]!) / d, (m[3]! * x + m[4]! * y + m[5]!) / d]
}

test('the bevel of a picture is lit side by side straight on, and stands as relief under a camera', async () => {
  test.setTimeout(180_000)
  const { app, page, dir } = await openDeck([
    bevelled('orthographicFront'),
    bevelled('isometricTopUp'),
    pic('Photo', FRAME),
  ])
  try {
    const front = await picture(page, 0)
    const tilted = await picture(page, 1)
    const plain = await picture(page, 2)
    // straight on the picture stays where it is; under the camera its face has a plane of its own
    expect(front.projection?.relief?.faces.length).toBeGreaterThan(0)
    expect(front.projection?.relief?.cap).toBeUndefined()
    expect(tilted.projection?.relief?.cap).toBeDefined()
    expect(plain.projection).toBeUndefined()

    expect(await clickMenu(app, ['Slide Show', 'Play from Start'])).toBe('clicked')
    const counter = page.locator('.slideshow .ss-counter')
    await expect(counter).toHaveText('1 / 3', pick)
    const { box } = front
    const bw = (BEVEL / FRAME[2]) * box.w
    const at = (fx: number, dy: number): [number, number] => [
      box.x + box.w * fx,
      dy >= 0 ? box.y + dy : box.y + box.h + dy,
    ]
    await expect
      .poll(async () => isBlue(await inShow(page, 0, ...at(0.5, box.h / 2))), pick)
      .toBe(true)
    const face = await inShow(page, 0, ...at(0.5, box.h / 2))
    // the face is one colour all over; the top of the bevel is lighter than it, the bottom darker
    expect(same(await inShow(page, 0, ...at(0.3, box.h * 0.4)), face)).toBe(true)
    const top = await inShow(page, 0, ...at(0.5, bw * 0.6))
    // (a quarter in from the outline: nearer the face the fill light leaves a highlight, at
    // the outline the light from behind does)
    const bottom = await inShow(page, 0, ...at(0.5, -bw * 0.25))
    expect(light(top)).toBeGreaterThan(light(face) + 6)
    expect(light(bottom)).toBeLessThan(light(face) - 20)
    expect(isBlue(bottom)).toBe(true)
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-picture-bevel-front.png' })

    // under the camera the face is drawn on its own plane, a bevel height above the outline's
    await page.keyboard.press('ArrowRight')
    await expect(counter).toHaveText('2 / 3', pick)
    const cap = tilted.projection!.relief!.cap!.plane
    const on = (m: number[], fx: number, fy: number): [number, number] => {
      const [x, y] = project(m, tilted.box.w * fx, tilted.box.h * fy)
      return [tilted.box.x + x, tilted.box.y + y]
    }
    await expect
      .poll(async () => isBlue(await inShow(page, 1, ...on(cap, 0.5, 0.5))), pick)
      .toBe(true)
    const raised = await inShow(page, 1, ...on(cap, 0.5, 0.5))
    // the same light as straight on, less the highlight that met the eye there
    expect(
      raised.every((v, i) => v <= face[i]! + 2 && v >= face[i]! - 10),
      `face ${raised} against ${face}`,
    ).toBe(true)
    const rim = tilted.projection!.matrix
    const lift = Math.hypot(
      on(cap, 0.5, 0.5)[0] - on(rim, 0.5, 0.5)[0],
      on(cap, 0.5, 0.5)[1] - on(rim, 0.5, 0.5)[1],
    )
    expect(lift).toBeGreaterThan(bw * 0.3)
    // the outline's corners are still the picture: the strips run down to them
    for (const [fx, fy] of [
      [0.02, 0.5],
      [0.98, 0.5],
      [0.5, 0.98],
    ] as const)
      expect(isBlue(await inShow(page, 1, ...on(rim, fx, fy))), `rim ${fx},${fy}`).toBe(true)
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-picture-bevel-tilted.png' })

    // a picture with no bevel is the flat picture, edge to edge
    await page.keyboard.press('ArrowRight')
    await expect(counter).toHaveText('3 / 3', pick)
    const flat = (fx: number, fy: number): [number, number] => [
      plain.box.x + plain.box.w * fx,
      plain.box.y + plain.box.h * fy,
    ]
    await expect.poll(async () => isBlue(await inShow(page, 2, ...flat(0.5, 0.5))), pick).toBe(true)
    // the bevelled picture's face is lit by the rig: brighter than the bitmap itself
    const unlit = await inShow(page, 2, ...flat(0.5, 0.5))
    expect(light(face), `face ${face} against ${unlit}`).toBeGreaterThan(light(unlit) + 6)
    expect(light(raised)).toBeGreaterThan(light(unlit))
    expect(await inShow(page, 2, ...flat(0.5, 0.02))).toEqual(
      await inShow(page, 2, ...flat(0.5, 0.5)),
    )
    expect(await inShow(page, 2, ...flat(0.5, 0.98))).toEqual(
      await inShow(page, 2, ...flat(0.5, 0.5)),
    )
  } finally {
    await finish(app, dir)
  }
})

/** a point of the slide (EMU) in window coordinates */
async function slidePoint(page: Page, x: number, y: number): Promise<[number, number]> {
  const r = await page.evaluate(async () => {
    const slide = (await window.slidesApi.getRenderSlides())?.[0]
    const content = document.querySelector('.stage-wrap .konvajs-content')!
    const b = content.getBoundingClientRect()
    // the stage carries the same bleed ring on every side of the slide
    const k = b.width / (slide!.widthPx + 320)
    return { x: b.x + 160 * k, y: b.y + 160 * k, w: slide!.widthPx * k, h: slide!.heightPx * k }
  })
  return [r.x + (x / 9144000) * r.w, r.y + (y / 5143500) * r.h]
}

test('a picture in a turned and flipped group is cropped where it is drawn, and the group stays as it is', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck([turnedGroup])
  try {
    // the group turns a quarter about its centre and is mirrored: the picture, left of the
    // centre in the group, is drawn below it on the slide
    const centre = [GROUP[0] + GROUP[2] / 2, GROUP[1] + GROUP[3] / 2] as const
    const drawn = [centre[0], centre[1] + (centre[0] - (INSIDE[0] + INSIDE[2] / 2))] as const
    await page.mouse.dblclick(...(await slidePoint(page, ...drawn)))
    const format = page.locator('.ribbon-tab').filter({ hasText: /^Picture Format$/ })
    await expect(format).toBeVisible(pick)
    await page.waitForTimeout(400)
    if (!(await format.evaluate((el) => el.classList.contains('active')))) await format.click(pick)

    const crop = page.locator('.rb-pic-crop')
    await page.locator('.ribbon-body button[aria-label="Crop"]').first().click(pick)
    await expect(crop).toBeVisible(pick)
    await expect(crop.getByRole('button', { name: 'Crop', exact: true })).toBeEnabled()
    await crop.getByRole('button', { name: /^Aspect Ratio/ }).click(pick)
    await crop.getByRole('button', { name: '1:1', exact: true }).click(pick)

    const saved = async () => {
      expect((await page.evaluate(() => window.slidesApi.save())).ok).toBe(true)
      const zip = await JSZip.loadAsync(await readFile(pptx))
      const xml = await zip.file('ppt/slides/slide1.xml')!.async('string')
      const at = xml.indexOf('name="Inside"')
      const inside = xml.slice(xml.lastIndexOf('<p:pic>', at), xml.indexOf('</p:pic>', at))
      const rect = /<a:srcRect\b([^>]*)\/>/.exec(inside)?.[1]
      const side = (k: string) =>
        Math.round(Number(new RegExp(`\\b${k}="(-?\\d+)"`).exec(rect ?? '')?.[1] ?? 0) / 1000)
      const ext = /<a:ext cx="(\d+)" cy="(\d+)"\/>/.exec(inside)!
      const off = /<a:off x="(\d+)" y="(\d+)"\/>/.exec(inside)!
      return {
        crop: rect === undefined ? null : [side('l'), side('t'), side('r'), side('b')],
        frame: [off[1], off[2], ext[1], ext[2]].map(Number),
        group: /<p:grpSpPr><a:xfrm([^>]*)>/.exec(xml)?.[1],
      }
    }
    // the 2:1 picture loses a quarter each side, in its own axes: the square in the middle
    // of its frame inside the group, whose turn and flip are untouched
    await expect.poll(saved).toEqual({
      crop: [25, 0, 25, 0],
      frame: [INSIDE[0] + INSIDE[2] / 4, INSIDE[1], INSIDE[2] / 2, INSIDE[3]],
      group: ' rot="5400000" flipH="1"',
    })

    // the crop handles stay up on the picture as it is drawn: the frame is the square about
    // the same point of the slide, shown through the group's turn
    await expect(page.locator('.crop-overlay')).toHaveCount(1, pick)
    await expect(page.locator('.crop-overlay .crop-turned')).toHaveAttribute(
      'style',
      /matrix\(/,
      pick,
    )
    const frame = (await page.locator('.crop-frame').boundingBox())!
    const want = await slidePoint(page, ...drawn)
    expect(Math.abs(frame.x + frame.width / 2 - want[0])).toBeLessThan(4)
    expect(Math.abs(frame.y + frame.height / 2 - want[1])).toBeLessThan(4)
    expect(Math.abs(frame.width - frame.height)).toBeLessThan(4)
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-crop-in-turned-group.png' })
    await page.keyboard.press('Escape')

    expect(await clickMenu(app, ['Edit', 'Undo'])).toBe('clicked')
    await expect
      .poll(saved)
      .toEqual({ crop: null, frame: [...INSIDE], group: ' rot="5400000" flipH="1"' })
  } finally {
    await finish(app, dir)
  }
})

test('double-clicking a picture opens Picture Format and the Format pane, as PowerPoint does', async () => {
  test.setTimeout(120_000)
  const { app, page, dir } = await openDeck([pic('Photo', FRAME)])
  try {
    const centre = [FRAME[0] + FRAME[2] / 2, FRAME[1] + FRAME[3] / 2] as const
    const pane = page.locator('.format-pane')
    const format = page.locator('.ribbon-tab').filter({ hasText: /^Picture Format$/ })

    // selecting the picture offers the tab and leaves the pane closed
    await page.mouse.click(...(await slidePoint(page, ...centre)))
    await expect(format).toBeVisible(pick)
    await expect(pane).toHaveCount(0)

    await page
      .locator('.ribbon-tab')
      .filter({ hasText: /^Home$/ })
      .click(pick)
    await page.mouse.dblclick(...(await slidePoint(page, ...centre)))
    await expect(format).toHaveClass(/active/, pick)
    await expect(pane).toBeVisible(pick)
  } finally {
    await finish(app, dir)
  }
})
