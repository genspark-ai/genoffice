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
 * View > Notes Page and Slide Show > Set Up Show…, where PowerPoint has them.
 * Both are reached through the application menu, so the cases hold at any
 * window width.
 */

const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const SLIDES = [1, 2, 3]

const slideXml = (n: number): string =>
  `<?xml version="1.0"?><p:sld ${P} ${R} ${A}><p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>` +
  `<p:sp><p:nvSpPr><p:cNvPr id="4" name="Label"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
  '<p:spPr><a:xfrm><a:off x="1143000" y="1143000"/><a:ext cx="4572000" cy="1143000"/></a:xfrm>' +
  '<a:prstGeom prst="rect"/></p:spPr>' +
  `<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Slide ${n}</a:t></a:r></a:p></p:txBody>` +
  '</p:sp></p:spTree></p:cSld></p:sld>'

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
  for (const n of SLIDES) zip.file(`ppt/slides/slide${n}.xml`, slideXml(n))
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

/** A failed case leaves the deck unsaved, and closing would wait on the prompt: end the process. */
const shut = (app: ElectronApplication): void => {
  app.process().kill('SIGKILL')
}

const clickMenu = (app: ElectronApplication, top: string, label: string): Promise<boolean> =>
  app.evaluate(
    ({ Menu }, [top, label]) => {
      const menu = Menu.getApplicationMenu()?.items.find((item) => item.label === top)
      const item = menu?.submenu?.items.find((entry) => entry.label === label)
      item?.click()
      return !!item
    },
    [top, label] as const,
  )

const partsText = async (pptx: string, dir: string): Promise<string> => {
  const zip = await JSZip.loadAsync(await readFile(pptx))
  const parts = Object.values(zip.files).filter((f) => !f.dir && f.name.startsWith(dir))
  return (await Promise.all(parts.map((f) => f.async('string')))).join('\n')
}

test("Notes Page shows a slide over its notes; what is typed there becomes that slide's notes", async () => {
  test.setTimeout(240_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-notes-page-'))
  const pptx = join(dir, 'deck.pptx')
  await buildPptx(pptx)
  const app = await launch(dir, pptx)
  try {
    const page = await app.firstWindow()
    await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
    const notes = page.locator('.notes-page-text')

    expect(await clickMenu(app, 'View', 'Notes Page')).toBe(true)
    await expect(page.locator('.notes-page')).toBeVisible()
    // a portrait page: the slide across the top, the notes under it
    const sheet = (await page.locator('.notes-page').boundingBox())!
    const slide = (await page.locator('.notes-page-slide').boundingBox())!
    const text = (await notes.boundingBox())!
    expect(sheet.height).toBeGreaterThan(sheet.width)
    expect(text.y).toBeGreaterThan(slide.y + slide.height)

    await notes.click()
    await page.keyboard.type('alpha notes')
    await page.keyboard.press('PageDown')
    await expect(notes).toHaveValue('')
    // the box takes no typing until the page's own notes have arrived
    await expect(notes).toBeEditable()
    await notes.click()
    await page.keyboard.type('beta notes')
    await page.keyboard.press('PageUp')
    await expect(notes).toHaveValue('alpha notes')
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-notes-page.png' })

    expect(await clickMenu(app, 'View', 'Normal')).toBe(true)
    await expect(page.locator('.notes-page')).toHaveCount(0)
    await expect.poll(() => page.evaluate(() => window.slidesApi.getNotes(1))).toBe('beta notes')
    expect(await page.evaluate(() => window.slidesApi.getNotes(0))).toBe('alpha notes')

    await page.evaluate(() => window.slidesApi.save())
    const saved = await partsText(pptx, 'ppt/notesSlides/')
    expect(saved).toContain('alpha notes')
    expect(saved).toContain('beta notes')
  } finally {
    shut(app)
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})

test('Set Up Show is saved in the file, and the show plays the range it names in a loop', async () => {
  test.setTimeout(240_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-set-up-show-'))
  const pptx = join(dir, 'deck.pptx')
  await buildPptx(pptx)
  let app = await launch(dir, pptx)
  try {
    let page = await app.firstWindow()
    await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
    // a deck without a custom show plays its range as a speaker's full-screen show
    const setup = {
      loop: true,
      showNarration: true,
      showAnimation: true,
      useTimings: false,
      customShow: null,
      type: 'speaker',
    }

    expect(await clickMenu(app, 'Slide Show', 'Set Up Show…')).toBe(true)
    const dialog = page.locator('.setup-show-dlg')
    await expect(dialog).toBeVisible()
    await dialog.locator('input[type="checkbox"]').first().check()
    await dialog.locator('input[name="setup-slides"]').nth(1).check()
    const range = dialog.locator('.setup-show-range input[type="number"]')
    await range.nth(0).fill('2')
    await range.nth(1).fill('7')
    await expect(dialog.locator('button.primary')).toBeDisabled()
    await range.nth(1).fill('3')
    await dialog.locator('input[name="setup-advance"]').first().check()
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-set-up-show.png' })
    await dialog.locator('button.primary').click()
    await expect(dialog).toHaveCount(0)
    await expect
      .poll(() => page.evaluate(() => window.slidesApi.getShowSetup()))
      .toEqual({ ...setup, range: { start: 2, end: 3 } })

    await page.evaluate(() => window.slidesApi.save())
    const props = await partsText(pptx, 'ppt/presProps.xml')
    expect(/<p:showPr\b[^>]*>/.exec(props)?.[0]).toContain('loop="1"')
    expect(/<p:showPr\b[^>]*>/.exec(props)?.[0]).toContain('useTimings="0"')
    expect(props).toContain('<p:sldRg st="2" end="3"/>')

    expect(await clickMenu(app, 'Slide Show', 'Play from Start')).toBe(true)
    const counter = page.locator('.ss-counter')
    await expect(counter).toHaveText('1 / 2', { timeout: 20_000 })
    await page.keyboard.press('ArrowRight')
    await expect(counter).toHaveText('2 / 2')
    // past the last slide of the range the show starts over instead of ending
    await page.keyboard.press('ArrowRight')
    await expect(counter).toHaveText('1 / 2')
    await expect(page.locator('.ss-end')).toHaveCount(0)
    await page.keyboard.press('Escape')
    await expect(counter).toHaveCount(0)

    // a saved timing is left alone while slides advance manually, and followed once timings are used
    await page.evaluate(() =>
      window.slidesApi.setAdvanceTimes({ times: [{ slideIndex: 1, ms: 400 }] }),
    )
    expect(await clickMenu(app, 'Slide Show', 'Play from Start')).toBe(true)
    await expect(counter).toHaveText('1 / 2', { timeout: 20_000 })
    await page.waitForTimeout(1_500)
    await expect(counter).toHaveText('1 / 2')
    await page.keyboard.press('Escape')
    await expect(counter).toHaveCount(0)
    // through the dialog, as the app's own copy of the setup follows it
    const change = async (pick: () => Promise<void>): Promise<void> => {
      expect(await clickMenu(app, 'Slide Show', 'Set Up Show…')).toBe(true)
      await expect(dialog).toBeVisible()
      await pick()
      await dialog.locator('button.primary').click()
      await expect(dialog).toHaveCount(0)
    }
    await change(() => dialog.locator('input[name="setup-advance"]').nth(1).check())
    expect(await clickMenu(app, 'Slide Show', 'Play from Start')).toBe(true)
    await expect(counter).toHaveText('2 / 2', { timeout: 20_000 })
    await page.keyboard.press('Escape')
    await expect(counter).toHaveCount(0)

    // a click animation takes one press of its own, unless the show runs without animation
    await page.evaluate(async () => {
      const label = (await window.slidesApi.getRenderSlides())![1]!.nodes[0]!
      await window.slidesApi.setAnimations({
        slideIndex: 1,
        items: [
          {
            sourceId: label.sourceId,
            effect: 'fade',
            trigger: 'onClick',
            durationMs: 100,
            delayMs: 0,
          },
        ],
      })
    })
    const pressesToSecondSlide = async (): Promise<number> => {
      expect(await clickMenu(app, 'Slide Show', 'Play from Start')).toBe(true)
      await expect(counter).toHaveText('1 / 2', { timeout: 20_000 })
      await page.waitForTimeout(600)
      let presses = 0
      while ((await counter.textContent()) === '1 / 2' && presses < 4) {
        await page.keyboard.press('ArrowRight')
        presses += 1
        await page.waitForTimeout(500)
      }
      await page.keyboard.press('Escape')
      await expect(counter).toHaveCount(0)
      return presses
    }
    await change(() => dialog.locator('input[name="setup-advance"]').first().check())
    expect(await pressesToSecondSlide()).toBe(2)
    await change(() => dialog.locator('input[type="checkbox"]').nth(2).check())
    expect(await pressesToSecondSlide()).toBe(1)
    // an unsaved deck asks before closing, and nobody answers
    await page.evaluate(() => window.slidesApi.save())
    await app.close().catch(() => {})

    app = await launch(dir, pptx)
    page = await app.firstWindow()
    await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
    expect(await page.evaluate(() => window.slidesApi.getShowSetup())).toEqual({
      ...setup,
      showAnimation: false,
      range: { start: 2, end: 3 },
    })
  } finally {
    shut(app)
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})
