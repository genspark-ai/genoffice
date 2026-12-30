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
import { PNG } from 'pngjs'
import type { SlidesApi } from '../apps/slides/src/shared/ipc'
import { holdEvaluations } from './helpers'

declare global {
  interface Window {
    slidesApi: SlidesApi
  }
}

/**
 * genoffice#3520: bullets and numbers of right-to-left paragraphs while their text is edited.
 * A box holds an Arabic bulleted paragraph (rtl set), an Arabic numbered one (direction read
 * from its text) and an English bulleted one. The bullets are green and the text orange, so
 * each can be found in a screenshot: every bullet must be where the slide drew it before
 * the edit began, and every line of text must start there. Where a line ends is left to the
 * font, which the slide and the editor do not always share for Arabic.
 */

const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const SLIDE_W = 9144000
const SLIDE_H = 5143500
const BOX = { x: 1371600, y: 914400, cx: 6400800, cy: 3200400 }
const ARABIC_ONE =
  '\u0627\u0644\u0628\u0646\u062f \u0627\u0644\u0623\u0648\u0644 \u0641\u064a \u0627\u0644\u0642\u0627\u0626\u0645\u0629'
const ARABIC_TWO = '\u0627\u0644\u0628\u0646\u062f \u0627\u0644\u062b\u0627\u0646\u064a'

// the space keeps the rows apart whatever font draws the Arabic
const SPACE_AND_BULLET_COLOR =
  '<a:spcBef><a:spcPts val="2400"/></a:spcBef><a:buClr><a:srgbClr val="00C000"/></a:buClr>'
const run = (text: string, lang: string): string =>
  `<a:r><a:rPr lang="${lang}" sz="2800"><a:solidFill><a:srgbClr val="FF8000"/></a:solidFill></a:rPr>` +
  `<a:t>${text}</a:t></a:r>`
const PARAGRAPHS =
  `<a:p><a:pPr marL="457200" indent="-457200" algn="r" rtl="1">${SPACE_AND_BULLET_COLOR}` +
  `<a:buFont typeface="Arial"/><a:buChar char="&#8226;"/></a:pPr>${run(ARABIC_ONE, 'ar-SA')}</a:p>` +
  `<a:p><a:pPr marL="457200" indent="-457200">${SPACE_AND_BULLET_COLOR}` +
  `<a:buFont typeface="+mj-lt"/><a:buAutoNum type="arabicPeriod"/></a:pPr>${run(ARABIC_TWO, 'ar-SA')}</a:p>` +
  `<a:p><a:pPr marL="457200" indent="-457200">${SPACE_AND_BULLET_COLOR}` +
  `<a:buFont typeface="Arial"/><a:buChar char="&#8226;"/></a:pPr>${run('Third item', 'en-US')}</a:p>`

const SHAPE =
  '<p:sp><p:nvSpPr><p:cNvPr id="2" name="List"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>' +
  `<p:spPr><a:xfrm><a:off x="${BOX.x}" y="${BOX.y}"/><a:ext cx="${BOX.cx}" cy="${BOX.cy}"/></a:xfrm>` +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>' +
  '<p:txBody><a:bodyPr wrap="square" lIns="274320" tIns="182880" rIns="274320" bIns="182880" anchor="t"/>' +
  `<a:lstStyle/>${PARAGRAPHS}</p:txBody></p:sp>`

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
    `<?xml version="1.0"?><p:presentation ${P} ${R} ${A}><p:sldIdLst>` +
      '<p:sldId id="256" r:id="rId1"/></p:sldIdLst>' +
      `<p:sldSz cx="${SLIDE_W}" cy="${SLIDE_H}"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`,
  )
  zip.file(
    'ppt/_rels/presentation.xml.rels',
    `<?xml version="1.0"?><Relationships xmlns="${RELS}">` +
      `<Relationship Id="rId1" Type="${OFFICE_DOC}/slide" Target="slides/slide1.xml"/>` +
      '</Relationships>',
  )
  zip.file(
    'ppt/slides/slide1.xml',
    `<?xml version="1.0" encoding="UTF-8"?><p:sld ${P} ${R} ${A}><p:cSld><p:spTree>` +
      '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
      `<p:grpSpPr/>${SHAPE}</p:spTree></p:cSld></p:sld>`,
  )
  await writeFile(path, await zip.generateAsync({ type: 'nodebuffer' }))
}

async function openDeck(): Promise<{ app: ElectronApplication; page: Page; dir: string }> {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-rtl-bullets-'))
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
  await expect
    .poll(() => page.evaluate(async () => (await window.slidesApi.getRenderSlides())?.length), {
      timeout: 30_000,
    })
    .toBe(1)
  return { app, page, dir }
}

/** a deck left unsaved asks before closing, and nobody answers: the process is ended instead */
async function endDeck(app: ElectronApplication, dir: string): Promise<void> {
  app.process().kill('SIGKILL')
  await rm(dir, { recursive: true, force: true }).catch(() => {})
}

interface Rect {
  x: number
  y: number
  width: number
  height: number
}

/** the box of the list on the page (CSS px), a little inside its edges so that no frame is in it */
async function listRect(page: Page): Promise<Rect> {
  const r = await page.evaluate(async () => {
    const slide = (await window.slidesApi.getRenderSlides())![0]!
    const stage = [...document.querySelectorAll('.stage-wrap .konvajs-content')]
      .map((el) => el.getBoundingClientRect())
      .sort((a, b) => b.width - a.width)[0]!
    // the stage is the slide plus an equal margin on every side
    const scale = (stage.width - stage.height) / (slide.widthPx - slide.heightPx)
    const margin = (stage.width - scale * slide.widthPx) / 2
    return { x: stage.x + margin, y: stage.y + margin, w: slide.widthPx * scale }
  })
  const k = r.w / SLIDE_W
  const inset = 6
  return {
    x: Math.round(r.x + BOX.x * k) + inset,
    y: Math.round(r.y + BOX.y * k) + inset,
    width: Math.round(BOX.cx * k) - 2 * inset,
    height: Math.round(BOX.cy * k) - 2 * inset,
  }
}

interface Mark {
  top: number
  left: number
  right: number
}

/**
 * The bullets (green) and the lines of text (orange) in a picture of the list, top to
 * bottom: for each run of rows that holds the colour, the columns it spans.
 */
function marksOf(png: Buffer): { bullets: Mark[]; text: Mark[] } {
  const img = PNG.sync.read(png)
  const find = (is: (r: number, g: number, b: number) => boolean): Mark[] => {
    const out: Mark[] = []
    let open: Mark | null = null
    let empty = 0
    for (let y = 0; y < img.height; y++) {
      let left = -1
      let right = -1
      for (let x = 0; x < img.width; x++) {
        const i = (y * img.width + x) * 4
        if (!is(img.data[i]!, img.data[i + 1]!, img.data[i + 2]!)) continue
        if (left < 0) left = x
        right = x
      }
      if (left < 0) {
        // a gap of a few rows is still the same glyph row (dots over letters)
        if (open && ++empty > 6) open = null
        continue
      }
      empty = 0
      if (!open) out.push((open = { top: y, left, right }))
      open.left = Math.min(open.left, left)
      open.right = Math.max(open.right, right)
    }
    return out
  }
  return {
    bullets: find((r, g, b) => g - r > 70 && g - b > 70),
    text: find((r, g, b) => r > 200 && g > 90 && g < 180 && b < 80),
  }
}

test('bullets and numbers of right-to-left paragraphs stay where they are when their text is edited', async () => {
  test.setTimeout(120_000)
  const { app, page, dir } = await openDeck()
  try {
    const clip = await listRect(page)
    const shot = (name: string): Promise<Buffer> =>
      page.screenshot({
        clip,
        scale: 'css',
        path: `e2e/artifacts/screenshots/slides-rtl-bullets-${name}.png`,
      })
    await page.mouse.move(clip.x + clip.width + 60, clip.y + clip.height + 60)
    const viewed = marksOf(await shot('viewed'))
    expect(viewed.bullets).toHaveLength(3)
    expect(viewed.text).toHaveLength(3)
    // the slide itself: the Arabic paragraphs carry their bullet right of the text, the English one left
    for (const i of [0, 1]) expect(viewed.bullets[i]!.left).toBeGreaterThan(viewed.text[i]!.right)
    expect(viewed.bullets[2]!.right).toBeLessThan(viewed.text[2]!.left)

    // the text is edited: a double-click below the last line, where no word is picked
    const editor = page.locator('.slide-text-editor')
    await expect(async () => {
      await page.mouse.dblclick(clip.x + clip.width / 2, clip.y + clip.height - 20)
      await expect(editor).toHaveCount(1, { timeout: 1_000 })
    }).toPass({ timeout: 20_000 })
    await expect(editor.locator('> div[data-bullet-text]')).toHaveCount(3)
    await page.mouse.move(clip.x + clip.width + 60, clip.y + clip.height + 60)
    const edited = marksOf(await shot('edited'))
    expect(edited.bullets).toHaveLength(3)
    expect(edited.text).toHaveLength(3)

    // the bullets keep their side of the text while it is edited
    for (const i of [0, 1]) expect(edited.bullets[i]!.left).toBeGreaterThan(edited.text[i]!.right)
    expect(edited.bullets[2]!.right).toBeLessThan(edited.text[2]!.left)

    // On Linux the slide and the editor draw text in faces of different heights, and the slide
    // spaces Arabic words wider: there only the columns of the bullets and of the Latin line
    // are compared.
    const sameFaces = process.platform !== 'linux'
    const near = (a: Mark, b: Mark, what: string, edges: ('left' | 'right')[]): void => {
      for (const edge of edges)
        expect(Math.abs(a[edge] - b[edge]), `${what}: ${edge} edge`).toBeLessThanOrEqual(3)
      if (sameFaces) expect(Math.abs(a.top - b.top), `${what}: top`).toBeLessThanOrEqual(3)
    }
    for (const i of [0, 1, 2]) {
      near(edited.bullets[i]!, viewed.bullets[i]!, `bullet ${i + 1}`, ['left', 'right'])
      if (i === 2) near(edited.text[i]!, viewed.text[i]!, `text ${i + 1}`, ['left'])
      else if (sameFaces) near(edited.text[i]!, viewed.text[i]!, `text ${i + 1}`, ['right'])
    }
  } finally {
    await endDeck(app, dir)
  }
})
