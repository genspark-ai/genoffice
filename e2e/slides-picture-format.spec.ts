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
 * Picture Format: a correction, a recolor, a picture style and Reset Picture,
 * each read back from the saved file.
 *
 * The picture is centred on the slide so a click at the stage centre selects it.
 */

const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const PNG = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAQAAAADCAIAAAA7ljmRAAAAMElEQVR42mM8YaOhUSHi80buza48hoqKil+/fomIiGwJWMD0KCDlTZ2ekVHPm54bAE1bEfKeOzooAAAAAElFTkSuQmCC',
  'base64',
)

async function buildPptx(path: string): Promise<void> {
  const slide =
    `<?xml version="1.0"?><p:sld ${P} ${R} ${A}><p:cSld><p:spTree>` +
    '<p:nvGrpSpPr/><p:grpSpPr/>' +
    '<p:pic><p:nvPicPr><p:cNvPr id="4" name="Photo"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>' +
    '<p:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>' +
    '<p:spPr><a:xfrm><a:off x="2514600" y="1143000"/><a:ext cx="4114800" cy="2857500"/></a:xfrm>' +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>' +
    '</p:spTree></p:cSld></p:sld>'
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Default Extension="png" ContentType="image/png"/>' +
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
  zip.file(
    'ppt/slides/_rels/slide1.xml.rels',
    `<?xml version="1.0"?><Relationships xmlns="${RELS}">` +
      `<Relationship Id="rId1" Type="${OFFICE_DOC}/image" Target="../media/image1.png"/>` +
      '</Relationships>',
  )
  zip.file('ppt/media/image1.png', PNG)
  await writeFile(path, await zip.generateAsync({ type: 'nodebuffer' }))
}

async function openDeck(): Promise<{
  app: ElectronApplication
  page: Page
  dir: string
  pptx: string
}> {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-picture-format-'))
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
  return { app, page, dir, pptx }
}

const pictureXml = async (page: Page, pptx: string): Promise<string> => {
  await page.evaluate(() => window.slidesApi.save())
  const zip = await JSZip.loadAsync(await readFile(pptx))
  const xml = await zip.file('ppt/slides/slide1.xml')!.async('string')
  return /<p:pic>[\s\S]*<\/p:pic>/.exec(xml)![0]
}

/**
 * A Picture Format control, whatever the window width: a narrow window folds
 * the tab's groups into one button each, and the control sits in its dropdown.
 */
async function openPictureControl(page: Page, group: string, label: string): Promise<void> {
  const control = page.locator(`.ribbon-body button[aria-label="${label}"]`).first()
  const folded = page.locator(`.ribbon-body [data-ribbon-group="${group}"] > button.rb-group-fold`)
  await revealInGroup(control.first(), folded.first())
  await control.click({ timeout: 15_000 })
}

test('Picture Format corrects, recolors, styles and resets a picture, and the file says so', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck()
  try {
    const pick = { timeout: 15_000 }
    const selectPicture = async () => {
      await page.locator('.stage-wrap').first().click()
      await expect(page.locator('.ribbon-tab.active')).toHaveText('Picture Format', pick)
    }
    await selectPicture()

    await openPictureControl(page, 'picAdjust', 'Corrections')
    await page.locator('[aria-label="Brightness: +20% Contrast: -20%"]').click(pick)
    await expect
      .poll(() => pictureXml(page, pptx))
      .toContain('<a:lum bright="20000" contrast="-20000"/>')

    await openPictureControl(page, 'picAdjust', 'Color')
    await page.locator('[aria-label="Grayscale"]').click(pick)
    await expect.poll(() => pictureXml(page, pptx)).toContain('<a:grayscl/>')
    await openPictureControl(page, 'picAdjust', 'Color')
    // the two-tone rows carry the theme colour's name; this bare deck has no theme to name
    await page.locator('[aria-label$="Accent color 2 Dark"]').click(pick)
    let xml = await pictureXml(page, pptx)
    expect(xml).toContain('<a:prstClr val="black"/><a:schemeClr val="accent2">')
    expect(xml).not.toContain('grayscl')
    expect(xml).toContain('<a:lum bright="20000" contrast="-20000"/>')

    await openPictureControl(page, 'picStyles', 'Quick Styles')
    await page.locator('[aria-label="Rounded Diagonal Corner, White"]').click(pick)
    xml = await pictureXml(page, pptx)
    expect(xml).toContain('<a:prstGeom prst="round2DiagRect">')
    expect(xml).toContain('<a:ln w="88900" cap="sq"><a:solidFill><a:srgbClr val="FFFFFF"/>')
    expect(xml).toContain('<a:outerShdw')

    // the picture keeps the selection across each change
    await expect(page.locator('.ribbon-tab.active')).toHaveText('Picture Format')
    await openPictureControl(page, 'picAdjust', 'Reset Picture')
    await page.locator('.rb-drop .rb-menu button', { hasText: /^Reset Picture$/ }).click(pick)
    xml = await pictureXml(page, pptx)
    expect(xml).toContain('<a:blip r:embed="rId1"/>')
    expect(xml).toContain('<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>')
    expect(xml).not.toMatch(/a:lum|a:duotone|a:ln|a:effectLst/)
    expect(xml).toContain('<a:ext cx="4114800" cy="2857500"/>')

    await openPictureControl(page, 'picAdjust', 'Reset Picture')
    await page.locator('.rb-drop .rb-menu button', { hasText: 'Reset Picture & Size' }).click(pick)
    // the 4x3 image gives the frame its own proportions back at the same width
    await expect.poll(() => pictureXml(page, pptx)).toContain('<a:ext cx="4114800" cy="3086100"/>')
  } finally {
    // an unsaved deck asks before closing, and nobody answers
    app.process().kill('SIGKILL')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})

/** frame size and crop of the picture as saved; the frame goes through view pixels, so sizes are read to the nearest 1000 EMU */
const frameOf = (xml: string) => {
  const ext = /<a:ext cx="(\d+)" cy="(\d+)"\/>/.exec(xml)!
  const crop = /<a:srcRect\b([^>]*)\/>/.exec(xml)?.[1] ?? ''
  const side = (name: string) => Number(new RegExp(` ${name}="(-?\\d+)"`).exec(crop)?.[1] ?? 0)
  const near = (v: string) => Math.round(Number(v) / 1000)
  return {
    cx: near(ext[1]!),
    cy: near(ext[2]!),
    // crop sides in whole percent
    crop: (['l', 't', 'r', 'b'] as const).map((k) => Math.round(side(k) / 1000)),
  }
}

const mediaNames = async (pptx: string): Promise<string[]> =>
  Object.keys((await JSZip.loadAsync(await readFile(pptx))).files)
    .filter((n) => n.startsWith('ppt/media/') && !n.endsWith('/'))
    .sort()

test('Color, Artistic Effects, Transparency and Change Picture follow PowerPoint, and the file keeps the picture before its effects', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck()
  try {
    const pick = { timeout: 15_000 }
    await page.locator('.stage-wrap').first().click()
    await expect(page.locator('.ribbon-tab.active')).toHaveText('Picture Format', pick)

    // Color: the three sections, seven saturations and tones, then the three entries below
    await openPictureControl(page, 'picAdjust', 'Color')
    const color = page.locator('.rb-pic-color')
    await expect(color.locator('.rb-drop-title')).toHaveText([
      'Color Saturation',
      'Color Tone',
      'Recolor',
    ])
    await expect(color.locator('[aria-label^="Saturation: "]')).toHaveCount(7)
    await expect(color.locator('[aria-label^="Temperature: "]')).toHaveCount(7)
    await expect(color.locator('[aria-label="Saturation: 100%"]')).toHaveAttribute(
      'aria-pressed',
      'true',
    )
    await expect(color.getByText('Set Transparent Color')).toBeVisible()
    await expect(color.getByText('Picture Color Options…')).toBeVisible()
    await color.locator('[aria-label="Saturation: 200%"]').click(pick)
    await expect.poll(() => pictureXml(page, pptx)).toContain('<a14:saturation sat="200000"/>')
    // the one that shows has the effect applied; the image as it was is named by the app's own
    // extension, and the layer carries the effects alone (PowerPoint drops a layer that is not JPEG XR)
    let xml = await pictureXml(page, pptx)
    expect(xml).toContain('<a14:imgLayer><a14:imgEffect>')
    expect(xml).toMatch(/<go:original [^>]*r:embed="rId\d+"\/>/)
    expect(await mediaNames(pptx)).toHaveLength(2)

    await openPictureControl(page, 'picAdjust', 'Color')
    await expect(page.locator('[aria-label="Saturation: 200%"]')).toHaveAttribute(
      'aria-pressed',
      'true',
      pick,
    )
    await page.locator('[aria-label="Temperature: 4700 K"]').click(pick)
    await expect
      .poll(() => pictureXml(page, pptx))
      .toContain('<a14:colorTemperature colorTemp="4700"/>')
    expect(await pictureXml(page, pptx)).toContain('<a14:saturation sat="200000"/>')

    await openPictureControl(page, 'picAdjust', 'Artistic Effects')
    await expect(page.locator('.rb-pic-artistic .rb-pic-cell')).toHaveCount(23)
    await page.locator('[aria-label="Pencil Grayscale"]').click(pick)
    await expect.poll(() => pictureXml(page, pptx)).toContain('<a14:artisticPencilGrayscale/>')
    // still two images: each pick replaces the one before it
    expect(await mediaNames(pptx)).toHaveLength(2)

    await openPictureControl(page, 'picAdjust', 'Transparency')
    await expect(page.locator('.rb-pic-transparency .rb-pic-cell')).toHaveCount(7)
    await page.locator('[aria-label="Transparency: 30%"]').click(pick)
    await expect.poll(() => pictureXml(page, pptx)).toContain('<a:alphaModFix amt="70000"/>')

    await openPictureControl(page, 'picAdjust', 'Change Picture')
    await expect(page.locator('.rb-drop .rb-menu button')).toHaveText([
      'From a File…',
      'From Clipboard…',
    ])
    // closed by its own button: the open menu lies over Reset Picture below it
    await page.locator('.ribbon-body button[aria-label="Change Picture"]').first().click(pick)
    await expect(page.getByText('From Clipboard…')).toBeHidden(pick)

    // Reset Picture: the first image shows again and the baked one is gone
    await openPictureControl(page, 'picAdjust', 'Reset Picture')
    await page.locator('.rb-drop .rb-menu button', { hasText: /^Reset Picture$/ }).click(pick)
    await expect.poll(() => pictureXml(page, pptx)).not.toContain('imgProps')
    xml = await pictureXml(page, pptx)
    expect(xml).not.toContain('alphaModFix')
    expect(await mediaNames(pptx)).toEqual(['ppt/media/image1.png'])

    // undo brings the effects back, with their images
    await page.evaluate(() => window.slidesApi.undo())
    await expect.poll(() => pictureXml(page, pptx)).toContain('<a14:artisticPencilGrayscale/>')
  } finally {
    app.process().kill('SIGKILL')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})

test("Crop ▾ has PowerPoint's items; Aspect Ratio, Fit, Reset and Crop to Shape write the crop and the frame; Fit keeps the handles", async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck()
  try {
    const pick = { timeout: 15_000 }
    await page.locator('.stage-wrap').first().click()
    await expect(page.locator('.ribbon-tab.active')).toHaveText('Picture Format', pick)
    const crop = page.locator('.rb-pic-crop')
    // the Size group never folds, so Crop is on the tab at any window width
    const openCrop = async () => {
      await page.locator('.ribbon-body button[aria-label="Crop"]').first().click(pick)
      await expect(crop).toBeVisible(pick)
    }
    await openCrop()
    // the rows in PowerPoint's order; the two submenus are rows that open a flyout
    await expect(crop.locator(':scope > button, :scope > .rb-sub-host > button')).toHaveText([
      'Crop',
      'Auto Crop',
      /^Crop to Shape/,
      /^Aspect Ratio/,
      'Fill',
      'Fit',
      'Reset',
    ])
    await expect(crop.getByRole('button', { name: 'Reset', exact: true })).toBeDisabled()

    // 1:1 on the 4114800 x 2857500 frame: a centred square, the sides cropped evenly
    await crop.getByRole('button', { name: /^Aspect Ratio/ }).click(pick)
    await expect(crop.getByRole('menu', { name: 'Aspect Ratio' }).locator('button')).toHaveCount(12)
    await crop.getByRole('button', { name: '1:1', exact: true }).click(pick)
    await expect
      .poll(async () => frameOf(await pictureXml(page, pptx)))
      .toEqual({ cx: 2858, cy: 2858, crop: [15, 0, 15, 0] })
    // the crop handles stay up, as in PowerPoint
    await expect(page.locator('.crop-overlay')).toBeVisible(pick)

    // Fit: the whole 4:3 image inside the square frame, which stays empty above and below
    await page.keyboard.press('Escape')
    await openCrop()
    await crop.getByRole('button', { name: 'Fit', exact: true }).click(pick)
    await expect
      .poll(async () => frameOf(await pictureXml(page, pptx)))
      .toEqual({ cx: 2858, cy: 2858, crop: [0, -17, 0, -17] })
    // the handles stay up after Fit too; leaving them as they are adds no undo step
    await expect(page.locator('.crop-overlay')).toBeVisible(pick)
    await page.keyboard.press('Enter')
    await expect(page.locator('.crop-overlay')).toBeHidden(pick)
    await page.evaluate(() => window.slidesApi.undo())
    expect(frameOf(await pictureXml(page, pptx)).crop).toEqual([15, 0, 15, 0])
    await page.evaluate(() => window.slidesApi.redo())
    expect(frameOf(await pictureXml(page, pptx)).crop).toEqual([0, -17, 0, -17])

    await openCrop()
    await crop.getByRole('button', { name: 'Reset', exact: true }).click(pick)
    await expect.poll(() => pictureXml(page, pptx)).not.toContain('a:srcRect')

    await openCrop()
    await crop.getByRole('button', { name: /^Crop to Shape/ }).click(pick)
    await crop.locator('[data-prst="ellipse"]').click(pick)
    await expect.poll(() => pictureXml(page, pptx)).toContain('<a:prstGeom prst="ellipse">')
    await expect(page.locator('.ribbon-tab.active')).toHaveText('Picture Format')
  } finally {
    app.process().kill('SIGKILL')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})

test('Picture Quality ▾ opens Compress Pictures; Picture Border is No Outline, colours, Weight and Dashes', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck()
  try {
    const pick = { timeout: 15_000 }
    await page.locator('.stage-wrap').first().click()
    await expect(page.locator('.ribbon-tab.active')).toHaveText('Picture Format', pick)

    await openPictureControl(page, 'picStyles', 'Picture Border')
    const border = page.locator('.rb-pic-border')
    await expect(border.getByText('No Outline')).toBeVisible(pick)
    await expect(border.locator('.rb-drop-title')).toHaveText(['Weight', 'Dashes'])
    await border.getByRole('button', { name: '3 pt', exact: true }).click(pick)
    await expect.poll(() => pictureXml(page, pptx)).toContain('<a:ln w="38100"')
    await openPictureControl(page, 'picStyles', 'Picture Border')
    await border.getByText('No Outline').click(pick)
    // no outline is an explicit line with no fill
    await expect.poll(() => pictureXml(page, pptx)).toMatch(/<a:ln\b[^>]*><a:noFill\/><\/a:ln>/)

    // Picture Quality is a dropdown; Upscale Picture is not offered
    await openPictureControl(page, 'picAdjust', 'Picture Quality')
    const quality = page.locator('.ribbon-body .rb-drop .rb-menu button')
    await expect(quality).toHaveText(['Compress Pictures…'], pick)
    await quality.first().click(pick)
    const dialog = page.getByRole('dialog', { name: 'Compress Pictures' })
    await expect(dialog).toBeVisible(pick)
    const ppi = dialog.getByRole('button', { name: 'Picture Quality', exact: true })
    await expect(ppi).toHaveAttribute('data-value', '0')
    await ppi.click(pick)
    await expect(dialog.getByRole('option')).toHaveText([
      'High Fidelity (Maximum ppi)',
      'HD (330 ppi)',
      'Print (220 ppi)',
      'On-screen (150 ppi)',
      'Email (96 ppi)',
      'Use Original Quality',
    ])
    await dialog.getByRole('option').first().click(pick)
    await expect(ppi).toHaveAttribute('data-value', '0')
    await expect(
      dialog.getByText('Compress pictures to reduce the size of this file.'),
    ).toBeVisible()
    await expect(dialog.locator('h3')).toHaveText(['Compression Options'])
    await expect(dialog.getByRole('radiogroup', { name: 'Apply to' })).toBeVisible()
    await expect(dialog.getByLabel('Delete cropped areas of pictures')).toBeChecked()
    await expect(dialog.getByLabel('All pictures in this file')).toBeChecked()
    // a 4x3 pixel image has nothing to give up
    await dialog.getByRole('button', { name: 'OK' }).click(pick)
    await expect(dialog).toBeHidden(pick)
    expect(await mediaNames(pptx)).toEqual(['ppt/media/image1.png'])
  } finally {
    app.process().kill('SIGKILL')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})
