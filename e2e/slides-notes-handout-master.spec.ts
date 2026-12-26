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
import { ensurePageMaster, openPptx, savePptx, setSlideNotes } from '@genoffice/pptx-engine'
import type { SlidesApi } from '../apps/slides/src/shared/ipc'
import { holdEvaluations } from './helpers'

declare global {
  interface Window {
    slidesApi: SlidesApi
  }
}

/**
 * View > Master > Notes Master and Handout Master. Everything is started from
 * the application menu, so the cases hold at any window width; each runs at a
 * narrow and at a wide window.
 */

const FIXTURE = resolve('packages/pptx-engine/tests/fixtures/01_standard_business.pptx')
const NOTES = 'ppt/notesMasters/notesMaster1.xml'
const HANDOUT = 'ppt/handoutMasters/handoutMaster1.xml'
const SIZES = [
  { width: 1100, height: 800 },
  { width: 1600, height: 950 },
]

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
    timeout: 60_000,
  })
  holdEvaluations(app)
  return app
}

/** An unsaved deck would hold the close on its prompt: end the process tree. */
const shut = (app: ElectronApplication): void => {
  try {
    app.process().kill('SIGKILL')
  } catch {
    // already gone
  }
}

const resize = (app: ElectronApplication, size: { width: number; height: number }) =>
  app.evaluate(({ BrowserWindow }, size) => {
    for (const w of BrowserWindow.getAllWindows()) w.setBounds({ x: 0, y: 0, ...size })
  }, size)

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

/** the middle of the slide's first text object; the stage is the slide plus an equal margin on every side */
const firstTextAt = (page: Page): Promise<{ x: number; y: number }> =>
  page.evaluate(async () => {
    const slide = (await window.slidesApi.getRenderSlides())![0]!
    const stage = [...document.querySelectorAll('.stage-wrap .konvajs-content')]
      .map((el) => el.getBoundingClientRect())
      .sort((a, b) => b.width - a.width)[0]!
    const node = slide.nodes.find((n) => 'text' in n && n.text)!
    const scale = (stage.width - stage.height) / (slide.widthPx - slide.heightPx)
    const margin = (stage.width - scale * slide.widthPx) / 2
    return {
      x: stage.x + margin + (node.box.x + node.box.w / 2) * scale,
      y: stage.y + margin + (node.box.y + node.box.h / 2) * scale,
    }
  })

const zipOf = async (pptx: string) => JSZip.loadAsync(await readFile(pptx))
const part = async (pptx: string, path: string) => (await zipOf(pptx)).file(path)?.async('string')

for (const size of SIZES) {
  test(`Notes Master at ${size.width} wide: looking changes nothing; edits reach the file, the Notes Page view and notes printing`, async () => {
    test.setTimeout(240_000)
    const dir = await mkdtemp(join(tmpdir(), 'genoffice-notes-master-'))
    const pptx = join(dir, 'deck.pptx')
    await writeFile(pptx, await readFile(FIXTURE))
    const app = await launch(dir, pptx)
    try {
      const page = await app.firstWindow()
      await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
      await resize(app, size)

      // the three masters sit under View > Master in PowerPoint's order
      const labels = await app.evaluate(({ Menu }) => {
        const view = Menu.getApplicationMenu()?.items.find((item) => item.label === 'View')
        const master = view?.submenu?.items.find((item) => item.label === 'Master')
        return master?.submenu?.items.map((item) => item.label)
      })
      expect(labels).toEqual(['Slide Master', 'Handout Master', 'Notes Master'])

      await expect.poll(() => clickMenu(app, 'View', 'Notes Master')).toBe('clicked')
      const view = page.locator('.master-view[data-master="notes"]')
      await expect(view).toBeVisible()
      await expect(view.locator('.master-bar-title')).toHaveText('Notes Master')
      const boxes = view.locator('.master-placeholder')
      await expect(boxes).toHaveText([
        'Header',
        'Slide Image',
        'Footer',
        'Date',
        'Body',
        'Page Number',
      ])
      for (let i = 0; i < 6; i++) await expect(boxes.nth(i).locator('input')).toBeChecked()
      // every placeholder is outlined; the ones without text of their own carry their name
      await expect(view.locator('.master-ph-mark')).toHaveCount(6)
      await expect(view.locator('.master-ph-mark').filter({ hasText: /./ })).toHaveText([
        'Header',
        'Slide Image',
        'Footer',
      ])

      // only looking: the deck has no notes master and is not dirty
      await view.locator('.master-close-btn').click()
      await expect(view).toHaveCount(0)
      expect(await page.evaluate(() => window.slidesApi.isDirty())).toBe(false)
      const fromMaster = () =>
        page.evaluate(() => window.slidesApi.notesPageFrames().then((info) => info?.fromMaster))
      expect(await fromMaster()).toBe(false)

      await expect.poll(() => clickMenu(app, 'View', 'Notes Master')).toBe('clicked')
      await expect(view).toBeVisible()
      await boxes.nth(2).locator('input').click()
      await expect(boxes.nth(2).locator('input')).not.toBeChecked()
      await expect(boxes.nth(1).locator('input')).toBeChecked()
      // undo is refused while a master is open, so the view and the file cannot part ways
      expect(await page.evaluate(() => window.slidesApi.undo())).toBeNull()
      await expect(boxes.nth(2).locator('input')).not.toBeChecked()
      // the notes placeholder moves down and narrows
      const moved = await page.evaluate(async () => {
        const slide = (await window.slidesApi.masterOpen('ppt/notesMasters/notesMaster1.xml'))!
        const body = slide.nodes.find((n) => 'placeholder' in n && n.placeholder === 'body')!
        const r = await window.slidesApi.masterEditTransform({
          sourceId: body.sourceId,
          xPx: slide.widthPx * 0.25,
          yPx: slide.heightPx * 0.6,
          wPx: slide.widthPx * 0.5,
          hPx: slide.heightPx * 0.3,
          rotationDeg: 0,
          fitWidthPx: slide.widthPx,
        })
        return !!r
      })
      expect(moved).toBe(true)
      await page.screenshot({
        path: `e2e/artifacts/screenshots/slides-notes-master-${size.width}.png`,
      })
      await view.locator('.master-close-btn').click()
      await expect(view).toHaveCount(0)

      // the Notes Page view puts the notes where the master has them
      await expect.poll(() => clickMenu(app, 'View', 'Notes Page')).toBe('clicked')
      const sheet = page.locator('.notes-page')
      await expect(sheet).toBeVisible()
      await expect
        .poll(async () => {
          const pageBox = (await sheet.boundingBox())!
          const notes = (await page.locator('.notes-page-text').boundingBox())!
          return [
            Math.round(((notes.x - pageBox.x) / pageBox.width) * 100),
            Math.round(((notes.y - pageBox.y) / pageBox.height) * 100),
            Math.round((notes.width / pageBox.width) * 100),
          ]
        })
        .toEqual([25, 60, 50])
      await page.screenshot({
        path: `e2e/artifacts/screenshots/slides-notes-page-after-master-${size.width}.png`,
      })

      // and so does a printed notes page
      await expect.poll(() => clickMenu(app, 'File', 'Print…')).toBe('clicked')
      await page
        .locator('.print-dialog')
        .getByRole('button', { name: 'Layout', exact: true })
        .click()
      await page.getByRole('option', { name: 'Notes', exact: true }).click()
      const frame = page.locator('.print-preview-pane iframe')
      await expect(frame).toBeVisible({ timeout: 60_000 })
      await expect
        .poll(async () => (await frame.getAttribute('srcdoc')) ?? '')
        .toContain(
          '.page.notes .note { position: absolute; left: 25%; top: 60%; width: 50%; height: 30%;',
        )
      await page.keyboard.press('Escape')

      await page.evaluate(() => window.slidesApi.save())
      const master = (await part(pptx, NOTES))!
      expect(master).not.toContain('type="ftr"')
      expect(master).toContain('type="sldImg"')
      expect(master).toContain('<p:notesStyle>')
      expect(await part(pptx, 'ppt/presentation.xml')).toMatch(
        /<\/p:sldMasterIdLst><p:notesMasterIdLst><p:notesMasterId r:id="rId\d+"\/><\/p:notesMasterIdLst>/,
      )
      expect(await part(pptx, HANDOUT)).toBeUndefined()
      await writeFile(`e2e/artifacts/slides-notes-master-${size.width}.pptx`, await readFile(pptx))

      // undoing both edits takes the master away again
      await expect.poll(() => clickMenu(app, 'View', 'Normal')).toBe('clicked')
      expect(await clickMenu(app, 'Edit', 'Undo')).toBe('clicked')
      expect(await clickMenu(app, 'Edit', 'Undo')).toBe('clicked')
      await expect.poll(fromMaster).toBe(false)
      await page.evaluate(() => window.slidesApi.save())
      expect(await part(pptx, NOTES)).toBeUndefined()
      expect(await part(pptx, 'ppt/presentation.xml')).not.toContain('notesMasterIdLst')
      // and redoing brings it back as it was saved
      expect(await clickMenu(app, 'Edit', 'Redo')).toBe('clicked')
      expect(await clickMenu(app, 'Edit', 'Redo')).toBe('clicked')
      await expect.poll(fromMaster).toBe(true)
      await page.evaluate(() => window.slidesApi.save())
      expect(await part(pptx, NOTES)).toBe(master)

      // undone again, the master is pending once more: the next edit writes it and lands
      expect(await clickMenu(app, 'Edit', 'Undo')).toBe('clicked')
      expect(await clickMenu(app, 'Edit', 'Undo')).toBe('clicked')
      await expect.poll(fromMaster).toBe(false)
      await expect.poll(() => clickMenu(app, 'View', 'Notes Master')).toBe('clicked')
      await expect(boxes.nth(3).locator('input')).toBeChecked()
      await expect(boxes.nth(2).locator('input')).toBeChecked()
      await boxes.nth(3).locator('input').click()
      await expect(boxes.nth(3).locator('input')).not.toBeChecked()
      await view.locator('.master-close-btn').click()
      await page.evaluate(() => window.slidesApi.save())
      const again = (await part(pptx, NOTES))!
      expect(again).not.toContain('type="dt"')
      expect(again).toContain('type="ftr"')
    } finally {
      shut(app)
      await rm(dir, { recursive: true, force: true }).catch(() => {})
    }
  })
}

test('Handout Master: four placeholders; a deck that has a notes master keeps it byte for byte', async () => {
  test.setTimeout(240_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-handout-master-'))
  const pptx = join(dir, 'deck.pptx')
  const opened = await openPptx(await readFile(FIXTURE))
  ensurePageMaster(opened.archive, 'notes')
  await writeFile(pptx, await savePptx(opened))
  const notesBefore = await part(pptx, NOTES)
  const app = await launch(dir, pptx)
  try {
    const page = await app.firstWindow()
    await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
    await resize(app, SIZES[0]!)

    // text being typed is committed before the master view opens over it
    const editor = page.locator('.slide-text-editor')
    await expect(async () => {
      const at = await firstTextAt(page)
      await page.mouse.dblclick(at.x, at.y)
      await expect(editor).toBeFocused({ timeout: 1_000 })
    }).toPass({ timeout: 20_000 })
    await page.keyboard.type('Typed first ')
    await expect.poll(() => clickMenu(app, 'View', 'Handout Master')).toBe('clicked')
    const view = page.locator('.master-view[data-master="handout"]')
    await expect(view).toBeVisible()
    await expect(editor).toHaveCount(0)
    await expect(view.locator('.master-bar-title')).toHaveText('Handout Master')
    const boxes = view.locator('.master-placeholder')
    await expect(boxes).toHaveText(['Header', 'Footer', 'Date', 'Page Number'])
    await boxes.nth(2).locator('input').click()
    await expect(boxes.nth(2).locator('input')).not.toBeChecked()
    await boxes.nth(2).locator('input').click()
    await expect(boxes.nth(2).locator('input')).toBeChecked()
    await boxes.nth(0).locator('input').click()
    await expect(boxes.nth(0).locator('input')).not.toBeChecked()
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-handout-master.png' })
    await view.locator('.master-close-btn').click()
    await expect(view).toHaveCount(0)

    // the notes master the deck came with opens as it is, with nothing pending
    await expect.poll(() => clickMenu(app, 'View', 'Notes Master')).toBe('clicked')
    const notesView = page.locator('.master-view[data-master="notes"]')
    await expect(notesView.locator('.master-placeholder input:checked')).toHaveCount(6)
    await notesView.locator('.master-close-btn').click()

    await page.evaluate(() => window.slidesApi.save())
    const handout = (await part(pptx, HANDOUT))!
    expect(handout).not.toContain('type="hdr"')
    expect(handout).toContain('type="dt"')
    expect(handout).toContain('type="ftr"')
    expect(handout).toContain('type="sldNum"')
    expect(await part(pptx, NOTES)).toBe(notesBefore)
    expect(await part(pptx, 'ppt/presentation.xml')).toMatch(
      /<\/p:notesMasterIdLst><p:handoutMasterIdLst><p:handoutMasterId r:id="rId\d+"\/><\/p:handoutMasterIdLst>/,
    )
    expect(await part(pptx, 'ppt/slides/slide1.xml')).toContain('Typed first')
    await writeFile('e2e/artifacts/slides-handout-master.pptx', await readFile(pptx))
  } finally {
    shut(app)
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})

const checkedMasters = (app: ElectronApplication): Promise<string[]> =>
  app.evaluate(({ Menu }) => {
    const view = Menu.getApplicationMenu()?.items.find((item) => item.label === 'View')
    const master = view?.submenu?.items.find((item) => item.label === 'Master')
    return (master?.submenu?.items ?? []).filter((item) => item.checked).map((item) => item.label)
  })

test('the Master items switch between the three masters; text being typed in one is kept', async () => {
  test.setTimeout(240_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-master-switch-'))
  const pptx = join(dir, 'deck.pptx')
  await writeFile(pptx, await readFile(FIXTURE))
  const app = await launch(dir, pptx)
  try {
    const page = await app.firstWindow()
    await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
    await resize(app, SIZES[0]!)
    expect(await checkedMasters(app)).toEqual([])

    await expect.poll(() => clickMenu(app, 'View', 'Notes Master')).toBe('clicked')
    const notes = page.locator('.master-view[data-master="notes"]')
    await expect(notes).toBeVisible()
    await expect.poll(() => checkedMasters(app)).toEqual(['Notes Master'])
    // picking the open one again leaves it open and checked
    expect(await clickMenu(app, 'View', 'Notes Master')).toBe('clicked')
    await expect(notes).toBeVisible()
    await expect.poll(() => checkedMasters(app)).toEqual(['Notes Master'])

    // type in the header, then switch without leaving the text
    const header = notes.locator('.master-ph-mark', { hasText: 'Header' })
    const editor = page.locator('.slide-text-editor')
    await expect(async () => {
      const box = (await header.boundingBox())!
      await page.mouse.dblclick(box.x + box.width / 2, box.y + box.height / 2)
      await expect(editor).toBeFocused({ timeout: 1_000 })
    }).toPass({ timeout: 20_000 })
    await page.keyboard.type('Quarterly review')
    expect(await clickMenu(app, 'View', 'Handout Master')).toBe('clicked')
    const handout = page.locator('.master-view[data-master="handout"]')
    await expect(handout).toBeVisible()
    await expect(notes).toHaveCount(0)
    await expect.poll(() => checkedMasters(app)).toEqual(['Handout Master'])

    expect(await clickMenu(app, 'View', 'Slide Master')).toBe('clicked')
    const slideMaster = page.locator('.master-view[data-master="slide"]')
    await expect(slideMaster).toBeVisible()
    await expect(slideMaster.locator('.master-thumb').first()).toBeVisible()
    await expect.poll(() => checkedMasters(app)).toEqual(['Slide Master'])
    // the slide master is drawn at the slide's size again, not the notes page's
    const stage = (await slideMaster.locator('.stage-rel').boundingBox())!
    expect(stage.width).toBeGreaterThan(stage.height)

    expect(await clickMenu(app, 'View', 'Notes Master')).toBe('clicked')
    await expect(notes).toBeVisible()
    // the header now has its text, so its mark carries no name
    await expect(notes.locator('.master-ph-mark').filter({ hasText: /./ })).toHaveText([
      'Slide Image',
      'Footer',
    ])
    await notes.locator('.master-close-btn').click()
    await expect(notes).toHaveCount(0)
    await expect.poll(() => checkedMasters(app)).toEqual([])
    // other commands are live again
    expect(await clickMenu(app, 'View', 'Notes Page')).toBe('clicked')

    await page.evaluate(() => window.slidesApi.save())
    expect(await part(pptx, NOTES)).toContain('<a:t>Quarterly review</a:t>')
    // only the notes master was edited: the handout master was looked at, not written
    expect(await part(pptx, HANDOUT)).toBeUndefined()
  } finally {
    shut(app)
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})

const NOTES_FURNITURE =
  '<p:sp><p:nvSpPr><p:cNvPr id="14" name="Header Placeholder 3"/><p:cNvSpPr/><p:nvPr><p:ph type="hdr" sz="quarter"/></p:nvPr></p:nvSpPr>' +
  '<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Board pack</a:t></a:r></a:p></p:txBody></p:sp>' +
  '<p:sp><p:nvSpPr><p:cNvPr id="15" name="Footer Placeholder 4"/><p:cNvSpPr/><p:nvPr><p:ph type="ftr" sz="quarter" idx="4"/></p:nvPr></p:nvSpPr>' +
  '<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Internal</a:t></a:r></a:p></p:txBody></p:sp>' +
  '<p:sp><p:nvSpPr><p:cNvPr id="16" name="Slide Number Placeholder 5"/><p:cNvSpPr/><p:nvPr><p:ph type="sldNum" sz="quarter" idx="5"/></p:nvPr></p:nvSpPr>' +
  '<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:fld id="{0F3A7B1C-1111-4222-8333-444455556666}" type="slidenum"><a:rPr lang="en-US"/><a:t>9</a:t></a:fld></a:p></p:txBody></p:sp>'

for (const size of SIZES) {
  test(`notes header, footer and page number at ${size.width} wide: on the Notes Page view and on printed notes, both ways up`, async () => {
    test.setTimeout(240_000)
    const dir = await mkdtemp(join(tmpdir(), 'genoffice-notes-furniture-'))
    const pptx = join(dir, 'deck.pptx')
    const opened = await openPptx(await readFile(FIXTURE))
    setSlideNotes(opened, 1, 'second slide note')
    const notesSlide = 'ppt/notesSlides/notesSlide1.xml'
    opened.archive.entries.set(
      notesSlide,
      Buffer.from(
        opened.archive
          .readText(notesSlide)!
          .replace('</p:spTree>', `${NOTES_FURNITURE}</p:spTree>`),
      ),
    )
    await writeFile(pptx, await savePptx(opened))
    const app = await launch(dir, pptx)
    try {
      const page = await app.firstWindow()
      await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
      await resize(app, size)
      await expect.poll(() => clickMenu(app, 'View', 'Notes Page')).toBe('clicked')
      const sheet = page.locator('.notes-page')
      await expect(sheet).toBeVisible()
      // the first slide has no notes slide, so nothing to show
      await expect(sheet.locator('.notes-page-furniture')).toHaveCount(0)
      await page.keyboard.press('PageDown')
      const furniture = sheet.locator('.notes-page-furniture')
      await expect(furniture).toHaveText(['Board pack', 'Internal', '2'])
      // where the master has them: header top left, footer bottom left, number bottom right
      const at = async (kind: string) => {
        const pageBox = (await sheet.boundingBox())!
        const box = (await sheet.locator(`[data-ph="${kind}"]`).boundingBox())!
        return [
          Math.round(((box.x - pageBox.x) / pageBox.width) * 100),
          Math.round(((box.y - pageBox.y) / pageBox.height) * 100),
        ]
      }
      expect(await at('hdr')).toEqual([0, 0])
      expect(await at('ftr')).toEqual([0, 95])
      expect(await at('sldNum')).toEqual([57, 95])
      await page.screenshot({
        path: `e2e/artifacts/screenshots/slides-notes-page-furniture-${size.width}.png`,
      })

      await expect.poll(() => clickMenu(app, 'File', 'Print…')).toBe('clicked')
      await page
        .locator('.print-dialog')
        .getByRole('button', { name: 'Layout', exact: true })
        .click()
      await page.getByRole('option', { name: 'Notes', exact: true }).click()
      const frame = page.locator('.print-preview-pane iframe')
      await expect(frame).toBeVisible({ timeout: 60_000 })
      const doc = async () => (await frame.getAttribute('srcdoc')) ?? ''
      await expect.poll(doc).toContain('align-items: flex-end; text-align: left;">Internal</div>')
      const portrait = await doc()
      expect(portrait).toContain('>Board pack</div>')
      expect(portrait).toContain('text-align: right;">2</div>')
      expect(portrait.match(/class="pf"/g)).toHaveLength(3)
      expect(portrait).toMatch(
        /\.page\.notes \.sheet \{ position: absolute; left: 0in; top: 0\.\d+in;/,
      )
      // landscape paper: the master's page upright in the middle of the sheet
      await page.locator('label.print-radio', { hasText: 'Landscape' }).click()
      await expect
        .poll(doc)
        .toMatch(/\.page\.notes \.sheet \{ position: absolute; left: 2\.\d+in; top: 0in;/)
      expect((await doc()).match(/class="pf"/g)).toHaveLength(3)
      await page.screenshot({
        path: `e2e/artifacts/screenshots/slides-notes-print-landscape-${size.width}.png`,
      })
      await page.keyboard.press('Escape')
      expect(await page.evaluate(() => window.slidesApi.isDirty())).toBe(false)
    } finally {
      shut(app)
      await rm(dir, { recursive: true, force: true }).catch(() => {})
    }
  })
}

test('Handout Master: Slides Per Page and Handout Orientation reach the file, the notes master and the print dialog', async () => {
  test.setTimeout(240_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-handout-setup-'))
  const pptx = join(dir, 'deck.pptx')
  const opened = await openPptx(await readFile(FIXTURE))
  ensurePageMaster(opened.archive, 'notes')
  await writeFile(pptx, await savePptx(opened))
  const app = await launch(dir, pptx)
  try {
    const page = await app.firstWindow()
    await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
    await resize(app, SIZES[0]!)
    await expect.poll(() => clickMenu(app, 'View', 'Handout Master')).toBe('clicked')
    const view = page.locator('.master-view[data-master="handout"]')
    await expect(view).toBeVisible()
    const setup = view.locator('.master-page-setup select')
    await expect(setup).toHaveCount(1)
    await expect(setup.nth(0)).toHaveValue('portrait')
    // Slides Per Page is PowerPoint's six toggle buttons, 6 Slides on
    const picks = view.locator('.master-handout-picks button')
    const pickOn = () => view.locator('.master-handout-picks button[aria-checked="true"]')
    await expect(picks).toHaveText([
      '2 Slides',
      '3 Slides',
      '4 Slides',
      '6 Slides',
      '9 Slides',
      'Slide Outline',
    ])
    await expect(pickOn()).toHaveText(['6 Slides'])
    await expect(view.locator('.master-close-btn')).toHaveText('Close Master')
    await expect(view.locator('.master-handout-slide')).toHaveCount(6)
    await expect(view.locator('.master-ph-mark').filter({ hasText: /./ })).toHaveText([
      'Header',
      'Footer',
    ])
    const upright = (await view.locator('.stage-rel').boundingBox())!
    expect(upright.height).toBeGreaterThan(upright.width)
    // looking at the controls writes nothing
    expect(await page.evaluate(() => window.slidesApi.isDirty())).toBe(false)

    // Slide Outline: one area of text and no slide images
    await picks.nth(5).click()
    await expect(pickOn()).toHaveText(['Slide Outline'])
    await expect(view.locator('.master-handout-slide')).toHaveCount(1)
    await picks.nth(2).click()
    await expect(pickOn()).toHaveText(['4 Slides'])
    await expect(view.locator('.master-handout-slide')).toHaveCount(4)
    // the count is the session's: the deck is as it was
    expect(await page.evaluate(() => window.slidesApi.isDirty())).toBe(false)
    await setup.nth(0).selectOption('landscape')
    await expect
      .poll(async () => {
        const box = (await view.locator('.stage-rel').boundingBox())!
        return box.width > box.height
      })
      .toBe(true)
    // the placeholders keep their corners on the turned page
    await expect(view.locator('.master-placeholder input:checked')).toHaveCount(4)
    await expect(view.locator('.master-ph-mark')).toHaveCount(4)
    // Compress Pictures is offered here as in Slide Master view
    await view.locator('.master-tool[aria-label="Compress Pictures…"]').click()
    await expect(page.locator('.rb-pic-compress')).toBeVisible()
    await page.keyboard.press('Escape')
    await expect(page.locator('.rb-pic-compress')).toHaveCount(0)
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-handout-master-setup.png' })
    // at the narrowest window the bar still shows every control and Close Master
    await resize(app, { width: 720, height: 800 })
    if ((await page.evaluate(() => window.innerWidth)) <= 760) {
      await expect
        .poll(() => view.locator('.master-bar').evaluate((el) => el.scrollWidth - el.clientWidth))
        .toBeLessThanOrEqual(0)
      const close = (await view.locator('.master-close-btn').boundingBox())!
      expect(close.x + close.width).toBeLessThanOrEqual(720)
      const lastPick = (await picks.nth(5).boundingBox())!
      expect(lastPick.x + lastPick.width).toBeLessThanOrEqual(close.x)
    }
    await resize(app, SIZES[0]!)
    await view.locator('.master-close-btn').click()
    await expect(view).toHaveCount(0)

    // the notes page turned with it
    await expect.poll(() => clickMenu(app, 'View', 'Notes Page')).toBe('clicked')
    await expect
      .poll(async () => {
        const box = (await page.locator('.notes-page').boundingBox())!
        return box.width > box.height
      })
      .toBe(true)

    // the print dialog starts from this session's handout setup
    await expect.poll(() => clickMenu(app, 'File', 'Print…')).toBe('clicked')
    await expect(
      page.locator('.print-dialog').getByRole('button', { name: 'Layout', exact: true }),
    ).toHaveText('Handouts (4 slides per page)', { timeout: 60_000 })
    await expect(
      page.locator('label.print-radio', { hasText: 'Landscape' }).locator('input'),
    ).toBeChecked()
    await page.keyboard.press('Escape')

    await page.evaluate(() => window.slidesApi.save())
    // Slides Per Page is the session's, as in PowerPoint: nothing about it is written
    expect((await part(pptx, 'ppt/presProps.xml')) ?? '').not.toContain('prnPr')
    expect(await part(pptx, 'ppt/presentation.xml')).toMatch(
      /<p:notesSz cx="9144000" cy="6858000"\/>/,
    )
    const master = (await part(pptx, NOTES))!
    expect(master).toContain('type="sldImg"')
    for (const m of master.matchAll(
      /<a:off x="(\d+)" y="(\d+)"\/><a:ext cx="(\d+)" cy="(\d+)"\/>/g,
    )) {
      expect(Number(m[1]) + Number(m[3])).toBeLessThanOrEqual(9144000)
      expect(Number(m[2]) + Number(m[4])).toBeLessThanOrEqual(6858000)
    }
    // the handout master the deck did not have was never edited, so it is not written
    expect(await part(pptx, HANDOUT)).toBeUndefined()
    await writeFile('e2e/artifacts/slides-handout-setup.pptx', await readFile(pptx))

    // turning the page is the one change the file took: one undo step
    await expect.poll(() => clickMenu(app, 'View', 'Normal')).toBe('clicked')
    expect(await clickMenu(app, 'Edit', 'Undo')).toBe('clicked')
    await expect
      .poll(() => page.evaluate(() => window.slidesApi.handoutSetup()))
      .toEqual({ slidesPerPage: null, orientation: 'portrait' })

    // the pick belongs to this deck's session: another deck in the same window starts at 6 again,
    // and its print dialog from its own file, as PowerPoint does per file
    const other = join(dir, 'other.pptx')
    await writeFile(other, await readFile(FIXTURE))
    await app.evaluate(({ app }, path) => {
      app.emit('open-file', { preventDefault() {} }, path)
    }, other)
    await expect(page.locator('.status-bar')).toContainText('other.pptx')
    await expect.poll(() => clickMenu(app, 'View', 'Handout Master')).toBe('clicked')
    await expect(view).toBeVisible()
    await expect(pickOn()).toHaveText(['6 Slides'])
    await expect(setup.nth(0)).toHaveValue('portrait')
    await expect(view.locator('.master-handout-slide')).toHaveCount(6)
    await view.locator('.master-close-btn').click()
    await expect.poll(() => clickMenu(app, 'File', 'Print…')).toBe('clicked')
    await expect(
      page.locator('.print-dialog').getByRole('button', { name: 'Layout', exact: true }),
    ).toHaveText('Slides', { timeout: 60_000 })
    await page.keyboard.press('Escape')
  } finally {
    shut(app)
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})

// The ribbon has two layouts: with the menu bar (macOS) and without it, where the
// row starts with File. Off macOS the second is the native one; on macOS it is forced.
const LAYOUTS: ReadonlyArray<{ name: string; platform?: string }> =
  process.platform === 'darwin'
    ? [{ name: 'with the menu bar' }, { name: 'menu bar hidden', platform: 'Win32' }]
    : [{ name: 'menu bar hidden' }]

for (const layout of LAYOUTS) {
  test(`View tab, ${layout.name}: the three master buttons in their own group, which stays on the band at every width`, async () => {
    test.setTimeout(240_000)
    const dir = await mkdtemp(join(tmpdir(), 'genoffice-master-ribbon-'))
    const pptx = join(dir, 'deck.pptx')
    await writeFile(pptx, await readFile(FIXTURE))
    const app = await launch(dir, pptx)
    try {
      const page = await app.firstWindow()
      await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
      if (layout.platform) {
        await app.context().addInitScript((value) => {
          Object.defineProperty(navigator, 'platform', { get: () => value })
        }, layout.platform)
        await page.reload()
        await expect(page.locator('.ribbon-tab-file')).toBeVisible({ timeout: 30_000 })
        await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
      }
      const band = page.locator('[data-ribbon-body]')
      const group = band.locator('[data-ribbon-group="viewMaster"]')
      await page.locator('.ribbon-tab', { hasText: /^View$/ }).click()
      for (const width of [720, 1100, 1600]) {
        await resize(app, { width, height: 800 })
        // a display narrower than the window asked for leaves nothing to assert
        if ((await page.evaluate(() => window.innerWidth)) < width - 40) continue
        // no group folds into a button: the group is on the band itself
        await expect
          .poll(() => group.evaluate((el) => el.getBoundingClientRect().width), {
            message: `${width}`,
          })
          .toBeGreaterThan(0)
        // the band fits, or it scrolls with the arrow showing at the edge that hides commands
        await expect
          .poll(
            async () =>
              (await band.evaluate((el) => el.scrollWidth - el.clientWidth)) > 1 ===
              (await page.locator('.ribbon-edge-end').isVisible()),
            { message: `${width}` },
          )
          .toBe(true)
        await page.screenshot({
          path: `e2e/artifacts/screenshots/slides-view-tab-${width}${layout.platform ? '-file' : ''}.png`,
        })
      }
      // at full width the buttons are PowerPoint's three, in its order, and each opens its master
      await expect(group.locator('button.rb-big:not(.rb-group-fold)')).toHaveText([
        'Slide Master',
        'Handout Master',
        'Notes Master',
      ])
      await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-view-tab-masters.png' })
      for (const [label, kind] of [
        ['Handout Master', 'handout'],
        ['Notes Master', 'notes'],
        ['Slide Master', 'slide'],
      ] as const) {
        await group.locator('button.rb-big:not(.rb-group-fold)', { hasText: label }).click()
        const view = page.locator(`.master-view[data-master="${kind}"]`)
        await expect(view).toBeVisible()
        await view.locator('.master-close-btn').click()
        await expect(view).toHaveCount(0)
      }
      expect(await page.evaluate(() => window.slidesApi.isDirty())).toBe(false)
    } finally {
      shut(app)
      await rm(dir, { recursive: true, force: true }).catch(() => {})
    }
  })
}
