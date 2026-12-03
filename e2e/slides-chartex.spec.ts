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
 * Insert > Chart offers the kinds of the 2014 chart extension (Treemap,
 * Sunburst, Histogram, Pareto, Box and Whisker, Waterfall, Funnel). Each is
 * inserted through the application menu, which is there at every window
 * width, drawn on the slide, and saved as a chartEx part with its style parts.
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

interface Deck {
  app: ElectronApplication
  page: Page
  dir: string
  pptx: string
}

async function openDeck(): Promise<Deck> {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-chartex-'))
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

// an unsaved deck asks before closing, and nobody answers: end the process instead
async function killDeck({ app, dir }: Deck): Promise<void> {
  app.process().kill('SIGKILL')
  await rm(dir, { recursive: true, force: true }).catch(() => {})
}

const clickMenu = (app: ElectronApplication, path: string[]): Promise<boolean> =>
  app.evaluate(({ Menu }, labels) => {
    let items = Menu.getApplicationMenu()?.items ?? []
    let item: (typeof items)[number] | undefined
    for (const label of labels) {
      item = items.find((entry) => entry.label === label)
      items = item?.submenu?.items ?? []
    }
    if (!item?.enabled) return false
    item.click()
    return true
  }, path)

/** how many bars each chart on the slide is drawn with */
const chartBars = (page: Page): Promise<number[]> =>
  page.evaluate(async () => {
    const nodes = (await window.slidesApi.getRenderSlides())?.[0]?.nodes ?? []
    return nodes.flatMap((node) => (node.type === 'chart' ? [node.bars.length] : []))
  })

for (const size of [null, { width: 1100, height: 800 }]) {
  test(`Insert > Chart adds a Waterfall and a Treemap; both are drawn and saved as chartEx parts (${size ? 'narrow window' : 'default window'})`, async () => {
    test.setTimeout(180_000)
    const deck = await openDeck()
    const { app, page } = deck
    try {
      if (size)
        await app.evaluate(({ BrowserWindow }, bounds) => {
          for (const win of BrowserWindow.getAllWindows()) win.setBounds(bounds)
        }, size)
      expect(await clickMenu(app, ['Insert', 'Chart', 'Waterfall'])).toBe(true)
      // five sample points, one column each
      await expect.poll(() => chartBars(page)).toEqual([5])
      expect(await clickMenu(app, ['Insert', 'Chart', 'Treemap'])).toBe(true)
      await expect.poll(() => chartBars(page)).toEqual([5, 6])

      await page.evaluate(() => window.slidesApi.save())
      const zip = await JSZip.loadAsync(await readFile(deck.pptx))
      const part = (name: string) => zip.file(name)!.async('string')
      expect(await part('ppt/charts/chartEx1.xml')).toContain('<cx:series layoutId="waterfall">')
      expect(await part('ppt/charts/chartEx2.xml')).toContain('<cx:series layoutId="treemap">')
      for (const n of [1, 2]) {
        expect(zip.file(`ppt/charts/styleEx${n}.xml`)).not.toBeNull()
        expect(zip.file(`ppt/charts/colorsEx${n}.xml`)).not.toBeNull()
      }
      const types = await part('[Content_Types].xml')
      expect(types.match(/application\/vnd\.ms-office\.chartex\+xml/g)).toHaveLength(2)
      const slide = await part('ppt/slides/slide1.xml')
      expect(slide.match(/Requires="cx1"/g)).toHaveLength(2)
      expect(slide.match(/descr="aislides-chart"/g)).toHaveLength(2)
    } finally {
      await killDeck(deck)
    }
  })
}
