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
 * A custom show lives in the deck as PowerPoint keeps it (p:custShowLst), so
 * it comes back with the file, and Set Up Show can name it as the slides the
 * show plays.
 */

const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const SLIDES = [1, 2, 3]

async function buildPptx(path: string): Promise<void> {
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>' +
      SLIDES.map(
        (n) =>
          `<Override PartName="/ppt/slides/slide${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`,
      ).join('') +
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
      SLIDES.map((n) => `<p:sldId id="${255 + n}" r:id="rId${n}"/>`).join('') +
      '</p:sldIdLst><p:sldSz cx="9144000" cy="5143500"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>',
  )
  zip.file(
    'ppt/_rels/presentation.xml.rels',
    `<?xml version="1.0"?><Relationships xmlns="${RELS}">` +
      SLIDES.map(
        (n) =>
          `<Relationship Id="rId${n}" Type="${OFFICE_DOC}/slide" Target="slides/slide${n}.xml"/>`,
      ).join('') +
      '</Relationships>',
  )
  for (const n of SLIDES) {
    zip.file(
      `ppt/slides/slide${n}.xml`,
      `<?xml version="1.0"?><p:sld ${P} ${R} ${A}><p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>` +
        `<p:sp><p:nvSpPr><p:cNvPr id="4" name="Box ${n}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
        '<p:spPr><a:xfrm><a:off x="1143000" y="1143000"/><a:ext cx="2743200" cy="2286000"/></a:xfrm>' +
        '<a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></p:spPr>' +
        `<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Slide ${n}</a:t></a:r></a:p></p:txBody>` +
        '</p:sp></p:spTree></p:cSld></p:sld>',
    )
  }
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

test('a custom show is saved in the deck, and Set Up Show plays it', async () => {
  test.setTimeout(240_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-custom-show-'))
  const pptx = join(dir, 'deck.pptx')
  await buildPptx(pptx)
  const pick = { timeout: 15_000 }

  let { app, page } = await launch(dir, pptx)
  try {
    expect(await clickMenu(app, 'Slide Show', 'Custom Shows…')).toBe('clicked')
    const shows = page.locator('.modal.csd')
    await expect(shows).toBeVisible()
    await shows.getByRole('button', { name: 'New' }).click(pick)
    // the order the slides are ticked in is the order the show plays them
    await shows.locator('.csd-page', { hasText: 'Slide 3' }).locator('input').check(pick)
    await shows.locator('.csd-page', { hasText: 'Slide 1' }).locator('input').check(pick)
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-custom-shows-dialog.png' })
    await shows.getByRole('button', { name: 'Close' }).click(pick)
    await expect(shows).toHaveCount(0)

    const stored = () => page.evaluate(() => window.slidesApi.getCustomShows())
    await expect.poll(stored).toEqual([{ id: 0, name: 'Custom Show 1', slideIndexes: [2, 0] }])

    expect(await clickMenu(app, 'Slide Show', 'Set Up Show…')).toBe('clicked')
    const setup = page.locator('.modal.setup-show-dlg')
    await expect(setup).toBeVisible()
    await setup.getByRole('radio', { name: 'Custom show:' }).check(pick)
    await expect(setup.getByRole('combobox', { name: 'Custom show:' })).toHaveValue('0')
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-set-up-show-custom.png' })
    await setup.getByRole('button', { name: 'OK' }).click(pick)
    await expect(setup).toHaveCount(0)
    await expect
      .poll(() => page.evaluate(async () => (await window.slidesApi.getShowSetup())?.customShow))
      .toBe(0)

    expect((await page.evaluate(() => window.slidesApi.save())).ok).toBe(true)
    const zip = await JSZip.loadAsync(await readFile(pptx))
    expect(await zip.file('ppt/presentation.xml')!.async('string')).toContain(
      '<p:custShowLst><p:custShow name="Custom Show 1" id="0"><p:sldLst>' +
        '<p:sld r:id="rId3"/><p:sld r:id="rId1"/></p:sldLst></p:custShow></p:custShowLst>',
    )
    expect(await zip.file('ppt/presProps.xml')!.async('string')).toContain('<p:custShow id="0"/>')

    // the show runs the custom show's two slides, slide 3 first: leaving it there lands on slide 3
    expect(await clickMenu(app, 'Slide Show', 'Play from Start')).toBe('clicked')
    const counter = page.locator('.slideshow .ss-counter')
    await expect(counter).toHaveText('1 / 2', { timeout: 15_000 })
    await page.keyboard.press('Escape')
    await expect(page.locator('.slideshow')).toHaveCount(0)
    await expect(page.locator('.thumb').nth(2)).toHaveClass(/active/)
    app.process().kill('SIGKILL')

    ;({ app, page } = await launch(dir, pptx))
    await expect.poll(stored).toEqual([{ id: 0, name: 'Custom Show 1', slideIndexes: [2, 0] }])
    expect(await clickMenu(app, 'Slide Show', 'Set Up Show…')).toBe('clicked')
    const reopened = page.locator('.modal.setup-show-dlg')
    await expect(reopened.getByRole('radio', { name: 'Custom show:' })).toBeChecked()
    await expect(
      reopened.getByRole('combobox', { name: 'Custom show:' }).locator('option:checked'),
    ).toHaveText('Custom Show 1')
  } finally {
    app.process().kill('SIGKILL')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})
