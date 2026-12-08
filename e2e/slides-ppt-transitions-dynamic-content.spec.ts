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
 * Dynamic Content in the show: Pan and Conveyor move what is on the slides and leave the
 * background where it is. Every pixel is read at a fraction of the transition canvas, so
 * the size of the window does not matter.
 */

const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const GREEN = '70AD47'
const BLUE = '4472C4'
const ORANGE = 'ED7D31'

const transition = (effect: string): string =>
  '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
  '<mc:Choice xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" Requires="p14">' +
  `<p:transition spd="slow" p14:dur="2500">${effect}</p:transition></mc:Choice>` +
  '<mc:Fallback><p:transition spd="slow"><p:fade/></p:transition></mc:Fallback></mc:AlternateContent>'

/** One box over a green background: across the left of the slide's middle, or the right. */
const slideXml = (color: string, x: number, effect: string | null): string =>
  `<?xml version="1.0"?><p:sld ${P} ${R} ${A}><p:cSld>` +
  `<p:bg><p:bgPr><a:solidFill><a:srgbClr val="${GREEN}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>` +
  '<p:spTree><p:nvGrpSpPr/><p:grpSpPr/>' +
  '<p:sp><p:nvSpPr><p:cNvPr id="4" name="Box"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
  `<p:spPr><a:xfrm><a:off x="${x}" y="1543050"/><a:ext cx="2743200" cy="2057400"/></a:xfrm>` +
  `<a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></p:spPr>` +
  '</p:sp></p:spTree></p:cSld>' +
  (effect ? transition(effect) : '') +
  '</p:sld>'

const LEFT = 914400
const RIGHT = 5486400
const SLIDES = [
  slideXml(BLUE, LEFT, null),
  slideXml(ORANGE, RIGHT, '<p14:pan dir="u"/>'),
  slideXml(BLUE, LEFT, '<p14:conveyor dir="l"/>'),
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
  SLIDES.forEach((xml, i) => zip.file(`ppt/slides/slide${i + 1}.xml`, xml))
  await writeFile(path, await zip.generateAsync({ type: 'nodebuffer' }))
}

type Colour = 'green' | 'blue' | 'orange' | 'other'

interface Seen {
  /** above and below the boxes, in the middle of the slide: no box ever passes there */
  background: [Colour, Colour]
  /** the middle of the box on the left, and of the one on the right */
  left: Colour
  right: Colour
}

/** Follows the transition canvas of `kind` from its first frame until it is taken away. */
const watchTransition = (page: Page, kind: string): Promise<Seen[]> =>
  page.evaluate(
    (kind) =>
      new Promise<Seen[]>((done) => {
        const copy = document.createElement('canvas')
        const ctx = copy.getContext('2d', { willReadFrequently: true })!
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
          copy.width = canvas.width
          copy.height = canvas.height
          ctx.drawImage(canvas, 0, 0)
          const at = (fx: number, fy: number): Colour => {
            const [r, g, b] = ctx.getImageData(
              Math.round(fx * canvas.width),
              Math.round(fy * canvas.height),
              1,
              1,
            ).data
            if (g! > r! + 40 && g! > b! + 40) return 'green'
            if (b! > r! + 60) return 'blue'
            if (r! > b! + 80 && r! > g! + 40) return 'orange'
            return 'other'
          }
          frames.push({
            background: [at(0.5, 0.06), at(0.5, 0.94)],
            left: at(0.25, 0.5),
            right: at(0.75, 0.5),
          })
          requestAnimationFrame(tick)
        }
        requestAnimationFrame(tick)
      }),
    kind,
  )

test('Pan and Conveyor move the boxes and leave the background where it is', async () => {
  test.setTimeout(240_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-transitions-dynamic-'))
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
    await expect(counter).toHaveText('1 / 3', { timeout: 15_000 })

    const turns: Array<[kind: string, from: 'left' | 'right', to: 'left' | 'right']> = [
      ['pan', 'left', 'right'],
      ['conveyor', 'right', 'left'],
    ]
    for (const [i, [kind, from, to]] of turns.entries()) {
      // the slide left has to be on the stage before it is snapshotted
      await expect(page.locator('.slideshow canvas.ss-transition')).toHaveCount(0)
      await page.waitForTimeout(300)
      const watching = watchTransition(page, kind)
      await page.keyboard.press('ArrowRight')
      const frames = await watching
      await expect(counter).toHaveText(`${i + 2} / 3`)
      expect(frames.length, `${kind} frames`).toBeGreaterThan(5)
      for (const [n, f] of frames.entries())
        expect(f.background, `${kind} frame ${n} background`).toEqual(['green', 'green'])
      // the box of the slide left is in its place first and gone later; the other one arrives
      const leaving = frames.map((f) => f[from])
      const entering = frames.map((f) => f[to])
      expect(leaving[0], `${kind} starts on the slide left`).not.toBe('green')
      expect(leaving.lastIndexOf('green'), `${kind} takes the box away`).toBeGreaterThan(0)
      expect(entering[0]).toBe('green')
      expect(entering.at(-1), `${kind} brings the box in`).not.toBe('green')
    }
  } finally {
    app.process().kill('SIGKILL')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})
