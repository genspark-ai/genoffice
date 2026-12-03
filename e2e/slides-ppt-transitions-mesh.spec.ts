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
import { holdEvaluations } from './helpers'

/**
 * Page Curl, Honeycomb, Fracture and Glitter in the show: each is drawn as its own effect
 * (a page turning over the spine, cells over black, shards, sequins turning from one side),
 * starts on the slide left and ends on the slide entered.
 */

const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const BLUE = '4472C4'
const ORANGE = 'ED7D31'

const transition = (effect: string): string => {
  const ns = effect.startsWith('<p15:') ? 'p15' : 'p14'
  const uri = `http://schemas.microsoft.com/office/powerpoint/${ns === 'p15' ? '2012' : '2010'}/main`
  return (
    '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
    `<mc:Choice xmlns:${ns}="${uri}" Requires="${ns}">` +
    '<p:transition spd="slow" xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" p14:dur="3000">' +
    `${effect}</p:transition></mc:Choice>` +
    '<mc:Fallback><p:transition spd="slow"><p:fade/></p:transition></mc:Fallback></mc:AlternateContent>'
  )
}

const slideXml = (color: string, effect: string | null): string =>
  `<?xml version="1.0"?><p:sld ${P} ${R} ${A}><p:cSld><p:spTree>` +
  '<p:nvGrpSpPr/><p:grpSpPr/>' +
  '<p:sp><p:nvSpPr><p:cNvPr id="4" name="Box"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
  '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="9144000" cy="5143500"/></a:xfrm>' +
  `<a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></p:spPr>` +
  '</p:sp></p:spTree></p:cSld>' +
  (effect ? transition(effect) : '') +
  '</p:sld>'

const SLIDES: Array<[color: string, effect: string | null]> = [
  [BLUE, null],
  [ORANGE, '<p15:prstTrans prst="pageCurlDouble"/>'],
  [BLUE, '<p14:honeycomb/>'],
  [ORANGE, '<p15:prstTrans prst="fracture"/>'],
  [BLUE, '<p14:glitter pattern="hexagon"/>'],
]

async function buildPptx(path: string): Promise<void> {
  const zip = new JSZip()
  const n = SLIDES.map((_, i) => i + 1)
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>' +
      n
        .map(
          (i) =>
            `<Override PartName="/ppt/slides/slide${i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`,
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
      n.map((i) => `<p:sldId id="${255 + i}" r:id="rId${i}"/>`).join('') +
      '</p:sldIdLst><p:sldSz cx="9144000" cy="5143500"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>',
  )
  zip.file(
    'ppt/_rels/presentation.xml.rels',
    `<?xml version="1.0"?><Relationships xmlns="${RELS}">` +
      n
        .map(
          (i) =>
            `<Relationship Id="rId${i}" Type="${OFFICE_DOC}/slide" Target="slides/slide${i}.xml"/>`,
        )
        .join('') +
      '</Relationships>',
  )
  SLIDES.forEach(([color, effect], i) =>
    zip.file(`ppt/slides/slide${i + 1}.xml`, slideXml(color, effect)),
  )
  await writeFile(path, await zip.generateAsync({ type: 'nodebuffer' }))
}

interface Seen {
  black: number
  blue: number
  orange: number
  /** the share of each colour that lies in the left half of the frame */
  blueLeft: number
  orangeLeft: number
}

/**
 * Follows the transition canvas of `kind` from its first frame until it is taken away, and
 * returns what each frame held: the share of black, blue and orange in a small copy of it,
 * and how much of each colour is in its left half.
 */
const watchTransition = (page: Page, kind: string): Promise<Seen[]> =>
  page.evaluate(
    (kind) =>
      new Promise<Seen[]>((done) => {
        const small = document.createElement('canvas')
        small.width = 64
        small.height = 36
        const ctx = small.getContext('2d', { willReadFrequently: true })!
        const frames: Seen[] = []
        const until = performance.now() + 30_000
        let appeared = false
        const tick = () => {
          const canvas = document.querySelector<HTMLCanvasElement>(
            `.slideshow canvas.ss-transition[data-transition="${kind}"]`,
          )
          if (!canvas) {
            if (appeared || performance.now() > until) return done(frames)
            requestAnimationFrame(tick)
            return
          }
          appeared = true
          ctx.clearRect(0, 0, 64, 36)
          ctx.drawImage(canvas, 0, 0, 64, 36)
          const px = ctx.getImageData(0, 0, 64, 36).data
          const seen = { black: 0, blue: 0, orange: 0, blueLeft: 0, orangeLeft: 0 }
          for (let i = 0; i < px.length; i += 4) {
            const [r, g, b, a] = [px[i]!, px[i + 1]!, px[i + 2]!, px[i + 3]!]
            const left = (i / 4) % 64 < 32
            if (a < 200) continue
            if (r < 40 && g < 40 && b < 40) seen.black++
            else if (b > r + 60) {
              seen.blue++
              if (left) seen.blueLeft++
            } else if (r > b + 80 && g < r - 40) {
              seen.orange++
              if (left) seen.orangeLeft++
            }
          }
          const all = px.length / 4
          frames.push({
            black: seen.black / all,
            blue: seen.blue / all,
            orange: seen.orange / all,
            blueLeft: seen.blueLeft / Math.max(1, seen.blue),
            orangeLeft: seen.orangeLeft / Math.max(1, seen.orange),
          })
          requestAnimationFrame(tick)
        }
        requestAnimationFrame(tick)
      }),
    kind,
  )

/** the colours of the slide the show is on, once nothing is laid over it */
const shownSlide = (page: Page): Promise<Pick<Seen, 'black' | 'blue' | 'orange'>> =>
  page.evaluate(() => {
    const layers = [
      ...document.querySelectorAll<HTMLCanvasElement>(
        '.slideshow .ss-frame .konvajs-content canvas',
      ),
    ]
    const small = document.createElement('canvas')
    small.width = 64
    small.height = 36
    const ctx = small.getContext('2d')!
    for (const layer of layers) if (layer.width && layer.height) ctx.drawImage(layer, 0, 0, 64, 36)
    const px = ctx.getImageData(0, 0, 64, 36).data
    const seen = { black: 0, blue: 0, orange: 0 }
    for (let i = 0; i < px.length; i += 4) {
      const [r, g, b, a] = [px[i]!, px[i + 1]!, px[i + 2]!, px[i + 3]!]
      if (a < 200) continue
      if (r < 40 && g < 40 && b < 40) seen.black++
      else if (b > r + 60) seen.blue++
      else if (r > b + 80 && g < r - 40) seen.orange++
    }
    const all = px.length / 4
    return { black: seen.black / all, blue: seen.blue / all, orange: seen.orange / all }
  })

test('Page Curl, Honeycomb, Fracture and Glitter each play as their own effect and end on the slide entered', async () => {
  test.setTimeout(240_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-transitions-mesh-'))
  const pptx = join(dir, 'deck.pptx')
  await buildPptx(pptx)
  const require = createRequire(resolve('apps/slides/package.json'))
  const { ELECTRON_RUN_AS_NODE: _node, ...env } = process.env
  const app: ElectronApplication = await electron.launch({
    executablePath: require('electron'),
    args: [
      ...(process.platform === 'linux' ? ['--no-sandbox', '--disable-gpu'] : []),
      resolve('apps/slides'),
      pptx,
    ],
    env: { ...env, GENOFFICE_USER_DATA: join(dir, 'user-data'), GENOFFICE_LANG: 'en' },
  })
  try {
    holdEvaluations(app)
    const page = await app.firstWindow()
    await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
    const started = await app.evaluate(({ Menu }) => {
      type Item = Electron.MenuItem
      const find = (items: Item[]): Item | undefined => {
        for (const item of items) {
          if (item.label === 'Play from Start') return item
          const nested = item.submenu && find(item.submenu.items)
          if (nested) return nested
        }
        return undefined
      }
      const show = Menu.getApplicationMenu()?.items.find((item) => item.label === 'Slide Show')
      const item = find(show?.submenu?.items ?? [])
      item?.click()
      return Boolean(item?.enabled)
    })
    expect(started).toBe(true)
    const counter = page.locator('.slideshow .ss-counter')
    await expect(counter).toHaveText(`1 / ${SLIDES.length}`, { timeout: 15_000 })
    // the box fills the slide
    await expect
      .poll(async () => (await shownSlide(page)).blue, { timeout: 15_000 })
      .toBeGreaterThan(0.9)

    const turns: Array<[kind: string, entered: 'blue' | 'orange', left: 'blue' | 'orange']> = [
      ['pageCurl', 'orange', 'blue'],
      ['honeycomb', 'blue', 'orange'],
      ['fracture', 'orange', 'blue'],
      ['glitter', 'blue', 'orange'],
    ]
    for (const [i, [kind, entered, left]] of turns.entries()) {
      const watching = watchTransition(page, kind)
      await page.keyboard.press('ArrowRight')
      const frames = await watching
      await expect(counter).toHaveText(`${i + 2} / ${SLIDES.length}`)
      expect(frames.length, `${kind} frames`).toBeGreaterThan(5)
      // it opens on the slide left, whole
      expect(frames[0]![left], `${kind} starts on the slide left`).toBeGreaterThan(0.9)
      expect(frames[0]![entered]).toBeLessThan(0.02)
      const firstEntered = frames.findIndex((f) => f[entered] > 0.05)
      expect(firstEntered, `${kind} shows the slide entered`).toBeGreaterThan(0)
      const both = frames.filter((f) => f[left] > 0.1 && f[entered] > 0.1)
      const side = `${entered}Left` as 'blueLeft' | 'orangeLeft'
      if (kind === 'honeycomb') {
        // the cells of the slide left shrink away over black before those of the next grow
        expect(frames.some((f) => f.black > 0.5)).toBe(true)
        expect(both).toHaveLength(0)
        const darkest = frames.reduce((k, f, n) => (f.black > frames[k]!.black ? n : k), 0)
        expect(frames.slice(0, darkest).every((f) => f[entered] < 0.02)).toBe(true)
        expect(frames.slice(darkest + 1).every((f) => f[left] < 0.02)).toBe(true)
      } else {
        expect(both.length, `${kind} frames with both slides`).toBeGreaterThan(0)
        expect(frames.every((f) => f.black < 0.2)).toBe(true)
      }
      // the right-hand page turns over the spine: the slide entered shows on the right first
      if (kind === 'pageCurl') expect(frames[firstEntered]![side]).toBeLessThan(0.2)
      // sequins turn from the left
      if (kind === 'glitter') expect(frames[firstEntered]![side]).toBeGreaterThan(0.8)
      // shards scatter from the middle: both halves open at once
      if (kind === 'fracture') {
        expect(both[0]![side]).toBeGreaterThan(0.25)
        expect(both[0]![side]).toBeLessThan(0.75)
      }

      await expect(page.locator('.slideshow canvas.ss-transition')).toHaveCount(0)
      const rest = await shownSlide(page)
      expect(rest[entered], `${kind} ends on the slide entered`).toBeGreaterThan(0.9)
      expect(rest[left]).toBe(0)
    }
  } finally {
    app.process().kill('SIGKILL')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})
