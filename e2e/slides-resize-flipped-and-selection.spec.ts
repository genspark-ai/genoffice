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
 * Sizing by the handles shows the layout the release keeps: a shape flipped left to right
 * stays flipped and unturned, and the objects of a selection are laid out again while the
 * button is still down. The whole drag is one undo step, and Escape leaves nothing behind.
 */

const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

const shape = (id: number, name: string, prst: string, flip: string, y: number): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
  `<p:spPr><a:xfrm${flip}><a:off x="1371600" y="${y}"/><a:ext cx="3200400" cy="914400"/></a:xfrm>` +
  `<a:prstGeom prst="${prst}"/><a:solidFill><a:srgbClr val="DDEBF7"/></a:solidFill></p:spPr>` +
  '<p:txBody><a:bodyPr anchor="t"/><a:lstStyle/><a:p><a:pPr algn="l"/><a:r><a:rPr lang="en-US" sz="2400">' +
  `<a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:rPr><a:t>${name} one two three four five six</a:t></a:r></a:p></p:txBody>` +
  '</p:sp>'

async function buildPptx(path: string, shapes: string): Promise<void> {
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
  zip.file(
    'ppt/slides/slide1.xml',
    `<?xml version="1.0"?><p:sld ${P} ${R} ${A}><p:cSld><p:bg><p:bgPr><a:solidFill>` +
      '<a:srgbClr val="FFFFFF"/></a:solidFill><a:effectLst/></p:bgPr></p:bg><p:spTree>' +
      `<p:nvGrpSpPr/><p:grpSpPr/>${shapes}</p:spTree></p:cSld></p:sld>`,
  )
  await writeFile(path, await zip.generateAsync({ type: 'nodebuffer' }))
}

async function openDeck(
  shapes: string,
): Promise<{ app: ElectronApplication; page: Page; dir: string; pptx: string }> {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-resize-flip-'))
  const pptx = join(dir, 'deck.pptx')
  await buildPptx(pptx, shapes)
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

interface Box {
  x: number
  y: number
  w: number
  h: number
  rotationDeg: number
  flipH?: boolean
}

const boxes = (page: Page): Promise<Box[]> =>
  page.evaluate(async () => {
    const slide = (await window.slidesApi.getRenderSlides())?.[0]
    return (slide?.nodes ?? []).map(({ box }) => ({
      x: box.x,
      y: box.y,
      w: box.w,
      h: box.h,
      rotationDeg: box.rotationDeg,
      flipH: !!box.flipH,
    }))
  })

/** slide px to window px; the stage is the slide plus an equal margin on every side */
async function toWindow(page: Page): Promise<(x: number, y: number) => [number, number]> {
  const at = await page.evaluate(async () => {
    const slide = (await window.slidesApi.getRenderSlides())?.[0]
    const stage = [...document.querySelectorAll('.stage-wrap .konvajs-content')]
      .map((el) => el.getBoundingClientRect())
      .sort((a, b) => b.width - a.width)[0]
    if (!slide || !stage) return null
    const scale = (stage.width - stage.height) / (slide.widthPx - slide.heightPx)
    const margin = (stage.width - scale * slide.widthPx) / 2
    return { x: stage.x + margin, y: stage.y + margin, scale }
  })
  expect(at).not.toBeNull()
  return (x, y) => [at!.x + x * at!.scale, at!.y + y * at!.scale]
}

/** presses on a handle, drags it and leaves the button down */
async function dragHandle(page: Page, from: [number, number], dx: number, dy: number) {
  await page.mouse.move(...from)
  await page.mouse.down()
  for (let i = 1; i <= 10; i++) {
    await page.mouse.move(from[0] + (dx * i) / 10, from[1] + (dy * i) / 10)
    await page.waitForTimeout(30)
  }
}

test('a fractional rotation survives a handle resize and save', async () => {
  // Keep the press on the shape. Clicking text opens an editor over the handles.
  const { app, page, dir, pptx } = await openDeck(
    shape(4, 'Tilted', 'rect', ' rot="1344000"', 1371600).replace(/<p:txBody>.*?<\/p:txBody>/, ''),
  )
  try {
    const [start] = await boxes(page)
    expect(start.rotationDeg).toBeCloseTo(22.4, 6)
    const pt = await toWindow(page)
    const theta = (start.rotationDeg * Math.PI) / 180
    const along = (fraction: number) =>
      pt(
        start.x + start.w / 2 + fraction * start.w * Math.cos(theta),
        start.y + start.h / 2 + fraction * start.w * Math.sin(theta),
      )
    await expect(async () => {
      await page.mouse.click(...along(0.3))
      await expect(page.locator('.ribbon')).toContainText('Shape Format', { timeout: 1_500 })
    }).toPass({ timeout: 20_000 })
    await dragHandle(page, along(0.5), 90 * Math.cos(theta), 90 * Math.sin(theta))
    await expect.poll(async () => (await boxes(page))[0].w).toBeGreaterThan(start.w + 20)
    expect((await boxes(page))[0].rotationDeg).toBeCloseTo(22.4, 6)
    await page.mouse.up()
    await expect.poll(async () => (await boxes(page))[0].rotationDeg).toBeCloseTo(22.4, 6)
    expect((await page.evaluate(() => window.slidesApi.save())).ok).toBe(true)
    const zip = await JSZip.loadAsync(await readFile(pptx))
    const xml = await zip.file('ppt/slides/slide1.xml')!.async('string')
    const xfrm = /<a:xfrm\b[\s\S]*?<\/a:xfrm>/.exec(xml.slice(xml.indexOf('name="Tilted"')))![0]
    expect(xfrm).toContain('rot="1344000"')
    expect(Number(/<a:ext\b[^>]*\bcx="(\d+)"/.exec(xfrm)?.[1])).toBeGreaterThan(3200400)
  } finally {
    app.process().kill('SIGKILL')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})

test('a shape flipped left to right is sized by its handle without being turned', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck(
    shape(4, 'Arrow', 'rightArrow', ' flipH="1"', 1371600),
  )
  try {
    const [start] = await boxes(page)
    const pt = await toWindow(page)
    await expect(async () => {
      await page.mouse.click(...pt(start.x + start.w * 0.9, start.y + start.h / 2))
      await expect(page.locator('.ribbon')).toContainText('Shape Format', { timeout: 1_500 })
    }).toPass({ timeout: 20_000 })

    await dragHandle(page, pt(start.x + start.w, start.y + start.h / 2), 90, 0)
    // laid out at the new width while the button is down, as an unflipped shape is
    await expect.poll(async () => (await boxes(page))[0].w).toBeGreaterThan(start.w + 20)
    await page.mouse.up()
    await expect
      .poll(async () => (await boxes(page))[0])
      .toMatchObject({ x: start.x, y: start.y, h: start.h, rotationDeg: 0, flipH: true })
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-resize-flipped.png' })

    expect((await page.evaluate(() => window.slidesApi.save())).ok).toBe(true)
    const zip = await JSZip.loadAsync(await readFile(pptx))
    const xml = await zip.file('ppt/slides/slide1.xml')!.async('string')
    const xfrm = /<a:xfrm[^>]*>/.exec(xml.slice(xml.indexOf('name="Arrow"')))![0]
    expect(xfrm).toContain('flipH="1"')
    expect(xfrm).not.toMatch(/\brot="[^0]/)
  } finally {
    app.process().kill('SIGKILL')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})

test('the objects of a selection are laid out again while it is sized, in one undo step', async () => {
  test.setTimeout(180_000)
  const { app, page, dir } = await openDeck(
    shape(4, 'First', 'rect', '', 685800) + shape(5, 'Second', 'rect', '', 2514600),
  )
  try {
    const start = await boxes(page)
    const pt = await toWindow(page)
    const right = start[1].x + start[1].w
    const bottom = start[1].y + start[1].h
    const selectBoth = async () => {
      await page.mouse.move(...pt(start[0].x - 40, start[0].y - 40))
      await page.mouse.down()
      await page.mouse.move(...pt(right / 2, bottom / 2), { steps: 4 })
      await page.mouse.move(...pt(right + 40, bottom + 40), { steps: 4 })
      await page.mouse.up()
    }
    await expect(async () => {
      await selectBoth()
      await expect(page.locator('.ribbon')).toContainText('Shape Format', { timeout: 1_500 })
    }).toPass({ timeout: 20_000 })

    await dragHandle(page, pt(right, bottom), 120, 90)
    await expect
      .poll(async () => (await boxes(page)).map((b) => b.w > start[0].w + 20))
      .toEqual([true, true])
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-resize-selection-held.png' })
    const held = await boxes(page)
    await page.mouse.up()
    // the release keeps the sizes the held frame showed
    await expect
      .poll(async () => (await boxes(page)).map((b) => Math.round(b.w - held[0].w)))
      .toEqual([0, 0])
    const sized = await boxes(page)
    expect(sized[1].y).toBeGreaterThan(start[1].y + 20)

    expect(await page.evaluate(async () => !!(await window.slidesApi.undo()))).toBe(true)
    expect(await boxes(page)).toEqual(start)
    expect(await page.evaluate(async () => !!(await window.slidesApi.redo()))).toBe(true)
    expect(await boxes(page)).toEqual(sized)

    // Escape with the button down takes the frames back and leaves no undo step of its own
    await dragHandle(page, pt(sized[1].x + sized[1].w, sized[1].y + sized[1].h), -80, -60)
    await expect.poll(async () => (await boxes(page))[0].w).toBeLessThan(sized[0].w - 20)
    await page.keyboard.press('Escape')
    await page.mouse.up()
    await expect.poll(() => boxes(page)).toEqual(sized)
    expect(await page.evaluate(async () => !!(await window.slidesApi.undo()))).toBe(true)
    expect(await boxes(page)).toEqual(start)
  } finally {
    app.process().kill('SIGKILL')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})
