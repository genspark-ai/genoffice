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
 * Shape Format: a shape effect, alt text and a text outline on one shape, each
 * read back from the saved file.
 *
 * The shape is centred on the slide so a click at the stage centre selects it.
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
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
    '<a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></p:spPr>' +
    '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="3200"/>' +
    '<a:t>Outlined</a:t></a:r></a:p></p:txBody></p:sp>' +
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

async function openDeck(): Promise<{
  app: ElectronApplication
  page: Page
  dir: string
  pptx: string
}> {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-shape-format-'))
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

const shapeXml = async (page: Page, pptx: string): Promise<string> => {
  await page.evaluate(() => window.slidesApi.save())
  const zip = await JSZip.loadAsync(await readFile(pptx))
  const xml = await zip.file('ppt/slides/slide1.xml')!.async('string')
  return /<p:sp>[\s\S]*<\/p:sp>/.exec(xml)![0]
}

/**
 * A Shape Format control, whatever the window width: a narrow window folds
 * the tab's groups into one button each, and the control sits in its dropdown.
 */
async function openShapeControl(page: Page, group: string, label: string): Promise<void> {
  const control = page.locator(`.ribbon-body button[aria-label="${label}"]`).first()
  const folded = page.locator(
    `.ribbon-body [data-rbgroup="${group}"] > .ribbon-group-items > .rb-drop-wrap > button.rb-big`,
  )
  await expect(control.or(folded).first()).toBeVisible({ timeout: 15_000 })
  if (!(await control.isVisible())) await folded.first().click({ timeout: 15_000 })
  await control.click({ timeout: 15_000 })
}

test('Shape Format gives a shape a shadow, alt text and a text outline, and the file says so', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck()
  try {
    const pick = { timeout: 15_000 }
    await page.locator('.stage-wrap').first().click()
    await page.locator('.ribbon-tab', { hasText: /^Shape Format$/ }).click(pick)

    // a second click on Edit Shape dismisses the gallery it opened; it does not reopen the menu
    const editShape = page.locator('.ribbon-body button[aria-label="Edit Shape"]')
    await editShape.click(pick)
    await page.locator('.rb-drop.rb-menu button', { hasText: /^Change Shape$/ }).click(pick)
    await expect(page.locator('.ribbon-body .rb-drop')).toHaveCount(1)
    await editShape.click(pick)
    await expect(page.locator('.ribbon-body .rb-drop')).toHaveCount(0)

    await openShapeControl(page, 'shpStyles', 'Shape Effects')
    await page.locator('.rb-pic-effects .rb-sub-trigger', { hasText: 'Shadow' }).click(pick)
    await page.locator('.rb-pic-effects button', { hasText: /^Offset: Bottom Right$/ }).click(pick)
    await expect.poll(() => shapeXml(page, pptx)).toContain('<a:outerShdw')

    // the shape keeps the selection, so the next control acts on it too
    await page.locator('.ribbon-body button', { hasText: /^Alt Text$/ }).click(pick)
    await page.locator('.rb-pic-alt textarea').fill('A blue box & its label')
    await page.locator('.rb-pic-alt button.primary').click(pick)
    await expect
      .poll(() => shapeXml(page, pptx))
      .toMatch(/<p:cNvPr id="4" name="Box" descr="A blue box &amp; its label"/)

    await openShapeControl(page, 'shpWordArt', 'Text Outline')
    await page.locator('.rb-drop .rb-menu button', { hasText: /^2\.25 pt$/ }).click(pick)
    const xml = await shapeXml(page, pptx)
    expect(xml).toMatch(/<a:rPr[^>]*><a:ln w="28575"><a:solidFill><a:srgbClr val="000000"\/>/)
    expect(xml).toContain('<a:outerShdw')
    expect(xml).toContain('descr="A blue box &amp; its label"')

    await openShapeControl(page, 'shpWordArt', 'Text Outline')
    await page.locator('.rb-drop .rb-menu button', { hasText: /^No Outline$/ }).click(pick)
    await expect.poll(() => shapeXml(page, pptx)).not.toMatch(/<a:rPr[^>]*><a:ln /)
  } finally {
    // an unsaved deck asks before closing, and nobody answers
    app.process().kill('SIGKILL')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})
