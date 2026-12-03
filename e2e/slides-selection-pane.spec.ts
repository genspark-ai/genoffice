import { test, expect, _electron as electron, type ElectronApplication } from '@playwright/test'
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
 * The Selection Pane, as PowerPoint has it: the slide's objects frontmost
 * first, and an eye per row. A hidden object is not drawn, stays in the file
 * with hidden="1", and is still listed, hidden, after the deck is reopened.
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

async function buildPptx(path: string): Promise<void> {
  const slide =
    `<?xml version="1.0"?><p:sld ${P} ${R} ${A}><p:cSld><p:spTree>` +
    '<p:nvGrpSpPr/><p:grpSpPr/>' +
    box(4, 'Back box', 1143000) +
    box(5, 'Front box', 4572000) +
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

test('the Selection Pane hides an object; it stays hidden in the file and after reopening', async () => {
  test.setTimeout(240_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-selection-pane-'))
  const pptx = join(dir, 'deck.pptx')
  await buildPptx(pptx)
  const pick = { timeout: 15_000 }

  let app = await launch(dir, pptx)
  try {
    let page = await app.firstWindow()
    await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
    const drawn = (): Promise<number> =>
      page.evaluate(async () => (await window.slidesApi.getRenderSlides())?.[0]?.nodes.length ?? 0)
    // Through the Arrange menu: Home folds its Arrange button away in a narrow window
    const openPane = async (): Promise<void> => {
      const clicked = await app.evaluate(({ Menu }) => {
        const arrange = Menu.getApplicationMenu()?.items.find((item) => item.label === 'Arrange')
        const item = arrange?.submenu?.items.find((entry) => entry.label === 'Selection Pane…')
        item?.click()
        return !!item
      })
      expect(clicked).toBe(true)
      await expect(page.locator('.selection-pane')).toBeVisible()
    }
    const rowNames = () => page.locator('.selection-pane-row .selection-pane-name')
    const frontRow = () => page.locator('.selection-pane-row', { hasText: 'Front box' })

    await openPane()
    await expect(rowNames()).toHaveText(['Front box', 'Back box'])
    expect(await drawn()).toBe(2)

    await frontRow().click(pick)
    await expect(frontRow()).toHaveClass(/selected/)

    await frontRow().locator('.selection-pane-eye').click(pick)
    await expect(frontRow()).toHaveClass(/is-hidden/)
    await expect.poll(drawn).toBe(1)
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-selection-pane-hidden.png' })

    await page.evaluate(() => window.slidesApi.save())
    const saved = await JSZip.loadAsync(await readFile(pptx))
    const xml = await saved.file('ppt/slides/slide1.xml')!.async('string')
    expect(/<p:cNvPr\b[^>]*name="Front box"[^>]*>/.exec(xml)?.[0]).toContain('hidden="1"')
    expect(/<p:cNvPr\b[^>]*name="Back box"[^>]*>/.exec(xml)?.[0]).not.toContain('hidden=')
    await app.close().catch(() => {})

    app = await launch(dir, pptx)
    page = await app.firstWindow()
    await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
    expect(await drawn()).toBe(1)
    await openPane()
    await expect(rowNames()).toHaveText(['Front box', 'Back box'])
    await expect(frontRow()).toHaveClass(/is-hidden/)

    await frontRow().locator('.selection-pane-eye').click(pick)
    await expect(frontRow()).not.toHaveClass(/is-hidden/)
    await expect.poll(drawn).toBe(2)
    // an unsaved deck asks before closing, and nobody answers
    await page.evaluate(() => window.slidesApi.save())
  } finally {
    await app.close().catch(() => {})
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})
