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
import type { SlidesApi } from '../apps/slides/src/shared/ipc'
import { holdEvaluations } from './helpers'

declare global {
  interface Window {
    slidesApi: SlidesApi
  }
}

/**
 * Presenter View and Rehearse Timings play what the full-screen show plays:
 * the slides Set Up Show names, round again when it loops, and an effect on a
 * trigger when its object is clicked.
 */

const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

const box = (id: number, name: string, x: number): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
  `<p:spPr><a:xfrm><a:off x="${x}" y="1143000"/><a:ext cx="1828800" cy="1371600"/></a:xfrm>` +
  '<a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></p:spPr>' +
  '<p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody>' +
  '</p:sp>'

const slideXml = (boxes: string): string =>
  `<?xml version="1.0"?><p:sld ${P} ${R} ${A}><p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>` +
  `${boxes}</p:spTree></p:cSld></p:sld>`

async function buildPptx(path: string): Promise<void> {
  const slides = [
    slideXml(box(4, 'Button', 457200) + box(5, 'Answer', 6858000)),
    slideXml(box(4, 'Two', 457200)),
    slideXml(box(4, 'Three', 457200)),
  ]
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>' +
      slides
        .map(
          (_, i) =>
            `<Override PartName="/ppt/slides/slide${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`,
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
      slides.map((_, i) => `<p:sldId id="${256 + i}" r:id="rId${i + 1}"/>`).join('') +
      '</p:sldIdLst><p:sldSz cx="9144000" cy="5143500"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>',
  )
  zip.file(
    'ppt/_rels/presentation.xml.rels',
    `<?xml version="1.0"?><Relationships xmlns="${RELS}">` +
      slides
        .map(
          (_, i) =>
            `<Relationship Id="rId${i + 1}" Type="${OFFICE_DOC}/slide" Target="slides/slide${i + 1}.xml"/>`,
        )
        .join('') +
      '</Relationships>',
  )
  slides.forEach((xml, i) => zip.file(`ppt/slides/slide${i + 1}.xml`, xml))
  await writeFile(path, await zip.generateAsync({ type: 'nodebuffer' }))
}

async function launch(
  dir: string,
  pptx: string,
): Promise<{ app: ElectronApplication; page: Page }> {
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
  return { app, page }
}

/** clicks an item of the application menu, wherever it is nested under `top` */
const clickMenu = (app: ElectronApplication, top: string, label: string): Promise<string> =>
  app.evaluate(
    ({ Menu }, [top, label]) => {
      type Item = Electron.MenuItem
      const find = (items: Item[]): Item | undefined => {
        for (const item of items) {
          if (item.label === label) return item
          const nested = item.submenu && find(item.submenu.items)
          if (nested) return nested
        }
        return undefined
      }
      const menu = Menu.getApplicationMenu()?.items.find((item) => item.label === top)
      const item = find(menu?.submenu?.items ?? [])
      if (!item) return 'missing'
      if (!item.enabled) return 'disabled'
      item.click()
      return 'clicked'
    },
    [top, label] as const,
  )

/** where slide 1's nth object sits on the stage `within` holds, and whether it is drawn there */
async function onStage(
  page: Page,
  within: string,
  index: number,
): Promise<{ x: number; y: number; drawn: boolean }> {
  const at = await page.evaluate(
    async ([within, index]) => {
      const slide = (await window.slidesApi.getRenderSlides())?.[0]
      const canvas = document.querySelector<HTMLCanvasElement>(`${within} canvas`)
      const node = slide?.nodes[index]
      if (!slide || !canvas || !node) return null
      const rect = canvas.getBoundingClientRect()
      const scale = rect.width / slide.widthPx
      const x = (node.box.x + node.box.w / 2) * scale
      const y = (node.box.y + node.box.h / 2) * scale
      const ratio = canvas.width / rect.width
      const [r, , b, a] = canvas.getContext('2d')!.getImageData(x * ratio, y * ratio, 1, 1).data
      // the boxes are blue on a white slide
      return { x: rect.x + x, y: rect.y + y, drawn: a! > 200 && b! > r! + 60 }
    },
    [within, index] as const,
  )
  expect(at).not.toBeNull()
  return at!
}

/**
 * A click on slide 1's nth object on the stage `within` holds. Presenter View
 * can still be growing to the full screen when its stage first shows, so the
 * place is read and the click sent in one step: a place read earlier may no
 * longer be on the object.
 */
async function clickOnStage(page: Page, within: string, index: number): Promise<void> {
  const sent = await page.evaluate(
    async ([within, index]) => {
      const slide = (await window.slidesApi.getRenderSlides())?.[0]
      const stage = document.querySelector<HTMLElement>(within)
      const canvas = stage?.querySelector('canvas')
      const node = slide?.nodes[index]
      if (!slide || !stage || !canvas || !node) return false
      const rect = canvas.getBoundingClientRect()
      const scale = rect.width / slide.widthPx
      return stage.dispatchEvent(
        new MouseEvent('click', {
          bubbles: true,
          cancelable: true,
          clientX: rect.x + (node.box.x + node.box.w / 2) * scale,
          clientY: rect.y + (node.box.y + node.box.h / 2) * scale,
        }),
      )
    },
    [within, index] as const,
  )
  expect(sent).toBe(true)
}

test('Presenter View and a rehearsal play the range Set Up Show names; the presenter loops and takes a trigger click', async () => {
  test.setTimeout(240_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-show-setup-'))
  const pptx = join(dir, 'deck.pptx')
  await buildPptx(pptx)
  const [BUTTON, ANSWER] = [0, 1]

  const { app, page } = await launch(dir, pptx)
  try {
    const triggered = await page.evaluate(async () => {
      const [button, answer] = (await window.slidesApi.getRenderSlides())![0]!.nodes
      return window.slidesApi.setAnimations({
        slideIndex: 0,
        items: [
          {
            sourceId: answer!.sourceId,
            effect: 'fade',
            trigger: 'onClick',
            durationMs: 100,
            delayMs: 0,
            triggerId: button!.sourceId,
          },
        ],
      })
    })
    expect(triggered).toBe(true)

    expect(await clickMenu(app, 'Slide Show', 'Set Up Show…')).toBe('clicked')
    const setup = page.locator('.modal.setup-show-dlg')
    await expect(setup).toBeVisible()
    await setup.getByRole('checkbox', { name: /^Loop continuously/ }).check()
    await setup.getByRole('radio', { name: 'From' }).check()
    await setup.getByRole('spinbutton', { name: 'From' }).fill('1')
    await setup.getByRole('spinbutton', { name: 'To' }).fill('2')
    await setup.getByRole('button', { name: 'OK' }).click()
    await expect(setup).toHaveCount(0)
    await expect
      .poll(() => page.evaluate(async () => (await window.slidesApi.getShowSetup())?.range))
      .toEqual({ start: 1, end: 2 })

    expect(await clickMenu(app, 'Slide Show', 'Presenter View')).toBe('clicked')
    const stage = '.pv-stagebox'
    await expect(page.locator(stage)).toBeVisible({ timeout: 15_000 })
    await expect(page.getByText('Slide 1 of 2')).toBeVisible()
    const drawn = (index: number) => async () => (await onStage(page, stage, index)).drawn
    await expect.poll(drawn(BUTTON)).toBe(true)
    // the slide's effects are loaded once the triggered shape waits hidden
    await expect.poll(drawn(ANSWER)).toBe(false)
    // on a black screen the click lifts the screen, and the trigger under it waits
    await page.keyboard.press('b')
    await expect(page.locator('.pv-black')).toBeVisible()
    await clickOnStage(page, stage, BUTTON)
    await expect(page.locator('.pv-black')).toHaveCount(0)
    expect(await drawn(ANSWER)()).toBe(false)
    await expect(page.getByText('Slide 1 of 2')).toBeVisible()
    await clickOnStage(page, stage, BUTTON)
    await expect.poll(drawn(ANSWER)).toBe(true)
    await expect(page.getByText('Slide 1 of 2')).toBeVisible()
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-presenter-trigger.png' })

    // two slides in the range, and round again
    await page.keyboard.press('ArrowRight')
    await expect(page.getByText('Slide 2 of 2')).toBeVisible()
    await page.keyboard.press('ArrowRight')
    await expect(page.getByText('Slide 1 of 2')).toBeVisible()
    await page.keyboard.press('Escape')
    await expect(page.locator(stage)).toHaveCount(0)

    expect(await clickMenu(app, 'Slide Show', 'Rehearse Timings')).toBe('clicked')
    await expect(page.locator('.slideshow .ss-counter')).toHaveText('1 / 2', { timeout: 15_000 })
    await expect(page.locator('.slideshow .ss-rehearse')).toBeVisible()
  } finally {
    app.process().kill('SIGKILL')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})
