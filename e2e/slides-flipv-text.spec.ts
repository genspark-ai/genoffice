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
 * Text in a shape flipped top to bottom is upside down, as PowerPoint draws it: turned
 * half-way round, not mirrored. It is typed where it stands, the editor turned with it;
 * a shape flipped left to right keeps its text as it reads. The flip stays in the file.
 */

const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

const box = (id: number, name: string, x: number, flip: string): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
  `<p:spPr><a:xfrm${flip}><a:off x="${x}" y="1143000"/><a:ext cx="2286000" cy="1828800"/></a:xfrm>` +
  '<a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="DDEBF7"/></a:solidFill></p:spPr>' +
  '<p:txBody><a:bodyPr anchor="t"/><a:lstStyle/><a:p><a:pPr algn="l"/><a:r><a:rPr lang="en-US" sz="2400">' +
  `<a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:rPr><a:t>${name}</a:t></a:r></a:p></p:txBody>` +
  '</p:sp>'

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
    `<?xml version="1.0"?><p:sld ${P} ${R} ${A}><p:cSld><p:spTree>` +
      '<p:nvGrpSpPr/><p:grpSpPr/>' +
      box(4, 'Plain', 457200, '') +
      box(5, 'Across', 3200400, ' flipH="1"') +
      box(6, 'Down', 5943600, ' flipV="1"') +
      '</p:spTree></p:cSld></p:sld>',
  )
  await writeFile(path, await zip.generateAsync({ type: 'nodebuffer' }))
}

async function openDeck(): Promise<{
  app: ElectronApplication
  page: Page
  dir: string
  pptx: string
}> {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-flipv-text-'))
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

/** the middle of the slide's nth object; the stage is the slide plus an equal margin on every side */
async function objectCentre(page: Page, index: number): Promise<[number, number]> {
  const at = await page.evaluate(async (index) => {
    const slide = (await window.slidesApi.getRenderSlides())?.[0]
    const stage = [...document.querySelectorAll('.stage-wrap .konvajs-content')]
      .map((el) => el.getBoundingClientRect())
      .sort((a, b) => b.width - a.width)[0]
    const node = slide?.nodes[index]
    if (!slide || !stage || !node) return null
    const scale = (stage.width - stage.height) / (slide.widthPx - slide.heightPx)
    const margin = (stage.width - scale * slide.widthPx) / 2
    return {
      x: stage.x + margin + (node.box.x + node.box.w / 2) * scale,
      y: stage.y + margin + (node.box.y + node.box.h / 2) * scale,
    }
  }, index)
  expect(at).not.toBeNull()
  return [at!.x, at!.y]
}

/** opens the nth object's text and gives the turn of the editor's frame: [cos, sin] */
async function editorTurn(page: Page, index: number): Promise<number[]> {
  const editor = page.locator('.slide-text-editor')
  // the stage may still be settling into the window when the deck opens
  await expect(async () => {
    if (!(await editor.count())) await page.mouse.dblclick(...(await objectCentre(page, index)))
    await expect(editor).toHaveCount(1, { timeout: 1_500 })
  }).toPass({ timeout: 20_000 })
  return editor.evaluate((el) => {
    const m = new DOMMatrixReadOnly(getComputedStyle(el.parentElement!).transform)
    // + 0: a rounded-down sine may be a negative zero
    return [Math.round(m.a) + 0, Math.round(m.b) + 0]
  })
}

test('text in a shape flipped top to bottom is typed upside down where it stands; a shape flipped left to right keeps its text upright', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck()
  try {
    const editor = page.locator('.slide-text-editor')
    for (const [index, turn] of [
      [0, [1, 0]],
      [1, [1, 0]],
      [2, [-1, 0]],
    ] as const) {
      expect(await editorTurn(page, index)).toEqual(turn)
      if (index === 2) {
        await page.keyboard.type('!', { delay: 40 })
        await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-flipv-text-edit.png' })
      }
      await page.keyboard.press('Escape')
      await expect(editor).toHaveCount(0)
    }
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-flipv-text.png' })

    expect((await page.evaluate(() => window.slidesApi.save())).ok).toBe(true)
    const zip = await JSZip.loadAsync(await readFile(pptx))
    const xml = await zip.file('ppt/slides/slide1.xml')!.async('string')
    const shape = (name: string) => {
      const from = xml.indexOf(`name="${name}"`)
      return xml.slice(from, xml.indexOf('</p:sp>', from))
    }
    expect(shape('Down')).toMatch(/<a:xfrm[^>]*\bflipV="1"/)
    expect(shape('Down')).toContain('!')
    expect(shape('Across')).toMatch(/<a:xfrm[^>]*\bflipH="1"/)
    expect(shape('Across')).toContain('<a:t>Across</a:t>')
    expect(shape('Plain')).toContain('<a:t>Plain</a:t>')
  } finally {
    app.process().kill('SIGKILL')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})
