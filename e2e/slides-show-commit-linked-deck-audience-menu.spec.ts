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
 * Things a show does as PowerPoint's: it starts from the text being typed
 * once that text is committed, it plays a presentation a link leads to and
 * comes back (a kiosk show after a click on its end screen), and the audience
 * window of Presenter View has the show's right-click menu.
 */

const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

const BOX = [457200, 457200, 3657600, 914400] as const

/** a text box at BOX; `link` makes a click on it lead to a slide of another presentation */
const box = (name: string, text: string, link = '', fill = '4472C4'): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="4" name="${name}">${link}</p:cNvPr><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
  `<p:spPr><a:xfrm><a:off x="${BOX[0]}" y="${BOX[1]}"/><a:ext cx="${BOX[2]}" cy="${BOX[3]}"/></a:xfrm>` +
  `<a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="${fill}"/></a:solidFill></p:spPr>` +
  `<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>${text}</a:t></a:r></a:p></p:txBody>` +
  '</p:sp>'

async function buildPptx(
  path: string,
  bodies: string[],
  slide1Rels = '',
  /** speaker notes by slide; '' for none */
  notes: string[] = [],
): Promise<void> {
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>' +
      bodies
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
      bodies.map((_, i) => `<p:sldId id="${256 + i}" r:id="rId${i + 1}"/>`).join('') +
      '</p:sldIdLst><p:sldSz cx="9144000" cy="5143500"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>',
  )
  zip.file(
    'ppt/_rels/presentation.xml.rels',
    `<?xml version="1.0"?><Relationships xmlns="${RELS}">` +
      bodies
        .map(
          (_, i) =>
            `<Relationship Id="rId${i + 1}" Type="${OFFICE_DOC}/slide" Target="slides/slide${i + 1}.xml"/>`,
        )
        .join('') +
      '</Relationships>',
  )
  bodies.forEach((body, i) =>
    zip.file(
      `ppt/slides/slide${i + 1}.xml`,
      `<?xml version="1.0"?><p:sld ${P} ${R} ${A}><p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>` +
        `${body}</p:spTree></p:cSld></p:sld>`,
    ),
  )
  bodies.forEach((_, i) => {
    const note = notes[i]
    const rels =
      (i === 0 ? slide1Rels : '') +
      (note
        ? `<Relationship Id="rIdN" Type="${OFFICE_DOC}/notesSlide" Target="../notesSlides/notesSlide${i + 1}.xml"/>`
        : '')
    if (rels) {
      zip.file(
        `ppt/slides/_rels/slide${i + 1}.xml.rels`,
        `<?xml version="1.0"?><Relationships xmlns="${RELS}">${rels}</Relationships>`,
      )
    }
    if (!note) return
    zip.file(
      `ppt/notesSlides/notesSlide${i + 1}.xml`,
      `<?xml version="1.0"?><p:notes ${P} ${R} ${A}><p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>` +
        '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>' +
        `<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>${note}</a:t></a:r></a:p></p:txBody>` +
        '</p:sp></p:spTree></p:cSld></p:notes>',
    )
  })
  await writeFile(path, await zip.generateAsync({ type: 'nodebuffer' }))
}

/** Rewrites the XML parts of a file `edit` changes (null leaves one as it is) and adds `more`. */
async function patchPptx(
  path: string,
  edit: (name: string, xml: string) => string | null,
  more: Record<string, string> = {},
): Promise<void> {
  const zip = await JSZip.loadAsync(await readFile(path))
  for (const [name, entry] of Object.entries(zip.files)) {
    if (entry.dir) continue
    const xml = await entry.async('string')
    const next = edit(name, xml)
    if (next != null && next !== xml) zip.file(name, next)
  }
  for (const [name, xml] of Object.entries(more)) zip.file(name, xml)
  await writeFile(path, await zip.generateAsync({ type: 'nodebuffer' }))
}

async function launch(
  dir: string,
  pptx: string,
  more: Record<string, string> = {},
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
    env: { ...env, GENOFFICE_USER_DATA: join(dir, 'user-data'), GENOFFICE_LANG: 'en', ...more },
  })
  holdEvaluations(app)
  const page = await app.firstWindow()
  // the deck is open once its slide is drawn
  await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
  return { app, page }
}

const finish = async (app: ElectronApplication, dir: string) => {
  // an unsaved deck asks before closing, and nobody answers
  app.process().kill('SIGKILL')
  await rm(dir, { recursive: true, force: true }).catch(() => {})
}

const clickMenu = (app: ElectronApplication, path: string[]): Promise<string> =>
  app.evaluate(({ Menu }, path) => {
    let items = Menu.getApplicationMenu()?.items ?? []
    let item: Electron.MenuItem | undefined
    for (const label of path) {
      item = items.find((candidate) => candidate.label === label)
      if (!item) return `missing ${label}`
      items = item.submenu?.items ?? []
    }
    if (!item!.enabled) return 'disabled'
    item!.click()
    return 'clicked'
  }, path)

/** a point of the slide (fractions of its width and height) in window coordinates */
async function slidePoint(page: Page, fx: number, fy: number): Promise<[number, number]> {
  const r = await page.evaluate(async () => {
    const slide = (await window.slidesApi.getRenderSlides())?.[0]
    const content = document.querySelector('.stage-wrap .konvajs-content')!
    const b = content.getBoundingClientRect()
    // the stage carries the same bleed ring on every side of the slide
    const k = b.width / (slide!.widthPx + 320)
    return { x: b.x + 160 * k, y: b.y + 160 * k, w: slide!.widthPx * k, h: slide!.heightPx * k }
  })
  return [r.x + fx * r.w, r.y + fy * r.h]
}

const BOX_CENTRE: [number, number] = [
  (BOX[0] + BOX[2] / 2) / 9144000,
  (BOX[1] + BOX[3] / 2) / 5143500,
]

const slideText = async (page: Page, pptx: string): Promise<string> => {
  expect((await page.evaluate(() => window.slidesApi.save())).ok).toBe(true)
  const zip = await JSZip.loadAsync(await readFile(pptx))
  const xml = await zip.file('ppt/slides/slide1.xml')!.async('string')
  return [...xml.matchAll(/<a:t>([^<]*)<\/a:t>/g)].map((m) => m[1]).join('')
}

const pick = { timeout: 15_000 }
const mod = process.platform === 'darwin' ? 'Meta' : 'Control'

test('a show started while text is being typed commits the text first: it is on the slide shown, and one undo takes it back', async () => {
  test.setTimeout(180_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-show-commit-'))
  const pptx = join(dir, 'deck.pptx')
  await buildPptx(pptx, [box('Plain', 'abcd'), box('Second', 'two')])
  const { app, page } = await launch(dir, pptx)
  try {
    const editor = page.locator('.slide-text-editor')
    const show = page.locator('.slideshow')
    const counter = page.locator('.slideshow .ss-counter')
    const edit = async () => {
      await page.keyboard.press('Escape')
      await page.mouse.click(...(await slidePoint(page, 0.8, 0.8)))
      await page.keyboard.press('Tab')
      // F2 puts the caret after the text
      await page.keyboard.press('F2')
      await expect(editor).toBeFocused(pick)
    }

    // the chord of Play from Current Slide, as the menu bar sends it
    await edit()
    await page.keyboard.type('XY')
    await app.evaluate(({ BrowserWindow }) =>
      BrowserWindow.getAllWindows()[0]?.webContents.send(
        'slides:menu',
        'play-from-current',
        '',
        true,
      ),
    )
    await expect(counter).toHaveText('1 / 2', pick)
    await expect(editor).toHaveCount(0)
    expect(await slideText(page, pptx)).toBe('abcdXY')
    await page.keyboard.press('Escape')
    await expect(show).toHaveCount(0)
    // the show ends back in the text edit it was started from
    await expect(editor).toBeFocused(pick)
    await expect(editor).toHaveText('abcdXY')
    await page.keyboard.press('Escape')
    await expect(editor).toHaveCount(0)
    // the typed text is one step of the history
    await page.keyboard.press(`${mod}+z`)
    await expect.poll(() => slideText(page, pptx)).toBe('abcd')

    // F5, the key the show starts with on every platform
    await edit()
    await page.keyboard.type('Q')
    await page.keyboard.press('F5')
    await expect(counter).toHaveText('1 / 2', pick)
    expect(await slideText(page, pptx)).toBe('abcdQ')
    await page.keyboard.press('Escape')
    await expect(show).toHaveCount(0)
    await expect(editor).toBeFocused(pick)

    // the ribbon's From Current Slide, clicked with the text still open
    await edit()
    await page.keyboard.type('R')
    expect(await clickMenu(app, ['Slide Show', 'Play from Current Slide'])).toBe('clicked')
    await expect(counter).toHaveText('1 / 2', pick)
    expect(await slideText(page, pptx)).toBe('abcdQR')
  } finally {
    await finish(app, dir)
  }
})

test('a link to a slide of another presentation plays that presentation in the show, comes back after its end screen or on Esc, and keeps its ink in that file', async () => {
  test.setTimeout(180_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-show-linked-'))
  const pptx = join(dir, 'deck.pptx')
  const other = join(dir, 'other.pptx')
  await buildPptx(
    pptx,
    [
      box(
        'Button',
        'go',
        '<a:hlinkClick r:id="rId1" action="ppaction://hlinkpres?slideindex=2&amp;slidetitle=Two"/>',
      ),
      box('Second', 'two'),
    ],
    `<Relationship Id="rId1" Type="${OFFICE_DOC}/hyperlink" Target="other.pptx#257,2,Two" TargetMode="External"/>`,
  )
  await buildPptx(other, [box('A', 'one'), box('B', 'two'), box('C', 'three')])
  const { app, page } = await launch(dir, pptx)
  try {
    // the question and the hand-off to another app are the host's: stub them
    await app.evaluate(({ dialog, shell }) => {
      const scope = globalThis as { __answer?: number; __asked?: string[]; __opened?: string[] }
      scope.__answer = 1
      scope.__asked = []
      scope.__opened = []
      dialog.showMessageBox = (async (...args: unknown[]) => {
        const options = args[args.length - 1] as { message: string; detail?: string }
        scope.__asked!.push(`${options.message}|${options.detail ?? ''}`)
        return { response: scope.__answer, checkboxChecked: false }
      }) as never
      shell.openPath = async (path: string) => {
        scope.__opened!.push(path)
        return ''
      }
    })
    const asked = () => app.evaluate(() => (globalThis as { __asked?: string[] }).__asked ?? [])
    const answer = (n: number) =>
      app.evaluate((_electron, n) => {
        ;(globalThis as { __answer?: number }).__answer = n
      }, n)

    expect(await clickMenu(app, ['Slide Show', 'Play from Start'])).toBe('clicked')
    const shows = page.locator('.slideshow')
    const counter = page.locator('.slideshow .ss-counter')
    await expect(counter).toHaveText('1 / 2', pick)
    // the show reads every slide's actions as it opens
    await page.waitForTimeout(800)
    const clickButton = async () => {
      const stage = (await page.locator('.slideshow .ss-frame > div').first().boundingBox())!
      await page.mouse.click(
        stage.x + stage.width * BOX_CENTRE[0],
        stage.y + stage.height * BOX_CENTRE[1],
      )
    }

    // No to the question: nothing opens and the show stays
    await clickButton()
    await expect.poll(async () => (await asked()).length).toBe(1)
    expect((await asked())[0]).toContain('other.pptx')
    await expect(shows).toHaveCount(1)
    await expect(counter).toHaveText('1 / 2')

    // Yes: the presentation plays over the show, from the slide the link names
    await answer(0)
    await clickButton()
    await expect(shows).toHaveCount(2, pick)
    await expect(counter.last()).toHaveText('2 / 3')
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-show-linked-deck.png' })
    // its keys are its own; past its last slide comes its end screen, and the next key is back where the link was
    await page.keyboard.press('ArrowRight')
    await expect(counter.last()).toHaveText('3 / 3')
    await page.keyboard.press('ArrowRight')
    await expect(shows.last().locator('.ss-end')).toHaveText('End of slide show, click to exit.')
    await expect(shows).toHaveCount(2)
    await page.keyboard.press('ArrowRight')
    await expect(shows).toHaveCount(1)
    await expect(counter).toHaveText('1 / 2')

    // Esc leaves the linked presentation only
    await clickButton()
    await expect(shows).toHaveCount(2, pick)
    await page.keyboard.press('Escape')
    await expect(shows).toHaveCount(1)
    await expect(counter).toHaveText('1 / 2')

    // ink drawn on the linked presentation is asked about; Keep asks to save that file
    const inkParts = async () =>
      Object.keys((await JSZip.loadAsync(await readFile(other))).files).filter((n) =>
        /^ppt\/ink\/[^/]+$/.test(n),
      )
    const draw = async () => {
      await page.keyboard.press(`${mod}+p`)
      const layer = shows.last().locator('.ink-layer')
      let last = ''
      await expect
        .poll(async () => {
          const now = JSON.stringify(await layer.boundingBox())
          const same = now === last
          last = now
          return same
        })
        .toBe(true)
      const b = (await layer.boundingBox())!
      for (const y of [0.3, 0.6]) {
        await page.mouse.move(b.x + b.width * 0.3, b.y + b.height * y)
        await page.mouse.down()
        await page.mouse.move(b.x + b.width * 0.6, b.y + b.height * y, { steps: 5 })
        await page.mouse.up()
      }
    }
    const keep = page.locator('.modal.keep-ink-dlg')
    await clickButton()
    await expect(shows).toHaveCount(2, pick)
    await draw()
    await page.keyboard.press('Escape')
    await expect(keep).toContainText('Want to keep your ink annotations?')
    // Cancel on the save question: the linked presentation stays up, nothing written
    const before = (await asked()).length
    await answer(2)
    await keep.getByRole('button', { name: 'Keep' }).click(pick)
    await expect.poll(async () => (await asked()).length).toBe(before + 1)
    // PowerPoint's question: one sentence with the file's path, no second line
    expect((await asked()).at(-1)).toBe(`Want to save your changes to ${other}?|`)
    await expect(keep).toHaveCount(0)
    await expect(shows).toHaveCount(2)
    expect(await inkParts()).toEqual([])
    // Save: both strokes go into the file as one ink object, and the show is back
    await page.keyboard.press('Escape')
    await expect(keep).toBeVisible()
    await answer(0)
    await keep.getByRole('button', { name: 'Keep' }).click(pick)
    await expect(shows).toHaveCount(1, pick)
    await expect.poll(inkParts).toEqual(['ppt/ink/ink1.xml'])
    const inkml = await (
      await JSZip.loadAsync(await readFile(other))
    )
      .file('ppt/ink/ink1.xml')!
      .async('string')
    expect(inkml.match(/<inkml:trace\b/g)).toHaveLength(2)
    // the calling deck was not drawn on
    expect(await page.evaluate(() => window.slidesApi.isDirty?.())).toBe(false)
    await expect(counter).toHaveText('1 / 2')

    // Esc on the ink question discards and goes back
    await clickButton()
    await expect(shows).toHaveCount(2, pick)
    await draw()
    await page.keyboard.press('Escape')
    await expect(keep).toBeVisible()
    await page.keyboard.press('Escape')
    await expect(shows).toHaveCount(1)
    expect(await inkParts()).toEqual(['ppt/ink/ink1.xml'])

    // the show goes on with its own slides
    await page.keyboard.press('ArrowRight')
    await expect(counter).toHaveText('2 / 2')
    await page.keyboard.press('Escape')
    await expect(shows).toHaveCount(0)
    // nothing was handed to another app
    expect(await app.evaluate(() => (globalThis as { __opened?: string[] }).__opened)).toEqual([])

    // Use Presenter View picked in the linked presentation: Presenter View goes on with it, at its slide
    expect(await clickMenu(app, ['Slide Show', 'Play from Start'])).toBe('clicked')
    await expect(counter).toHaveText('1 / 2', pick)
    await page.waitForTimeout(800)
    await clickButton()
    await expect(shows).toHaveCount(2, pick)
    await page.keyboard.press('ArrowRight')
    await expect(counter.last()).toHaveText('3 / 3')
    // ink drawn on it first is asked about on the way, and Keep saves it into that file
    await draw()
    await shows.last().click({ button: 'right', position: { x: 40, y: 40 } })
    await page
      .locator('.ctx-menu')
      .first()
      .getByText('Use Presenter View', { exact: true })
      .click(pick)
    await expect(keep).toBeVisible()
    await answer(0)
    await keep.getByRole('button', { name: 'Keep' }).click(pick)
    const views = page.locator('.presenter')
    const label = page.locator('.pv-nav-label')
    await expect(views).toHaveCount(2, pick)
    await expect(shows).toHaveCount(0)
    await expect(label.last()).toHaveText('Slide 3 of 3')
    await expect(views.last().locator('.pv-film-item')).toHaveCount(3)
    await expect.poll(async () => (await inkParts()).length).toBe(2)
    // the kept ink is on the slide Presenter View goes on with: red strokes on a white slide
    const inkDrawn = () =>
      page.evaluate(() => {
        const stage = [...document.querySelectorAll('.presenter .pv-stagebox')].pop()
        for (const canvas of stage?.querySelectorAll('canvas') ?? []) {
          if (canvas.closest('.ink-layer')) continue
          const { width: w, height: h } = canvas
          const { data } = canvas
            .getContext('2d')!
            .getImageData(
              Math.round(w * 0.35),
              Math.round(h * 0.27),
              Math.round(w * 0.2),
              Math.round(h * 0.06),
            )
          for (let i = 0; i < data.length; i += 4) {
            if (data[i + 3]! > 100 && data[i]! - data[i + 1]! > 60 && data[i]! - data[i + 2]! > 60)
              return true
          }
        }
        return false
      })
    await expect.poll(inkDrawn, pick).toBe(true)
    // Esc leaves the linked presentation: Presenter View is on the link's slide, and moves on
    await page.keyboard.press('Escape')
    await expect(views).toHaveCount(1)
    await expect(label).toHaveText('Slide 1 of 2')
    await page.keyboard.press('ArrowRight')
    await expect(label).toHaveText('Slide 2 of 2')
    await page.keyboard.press('Escape')
    await expect(views).toHaveCount(0)
    expect(await app.evaluate(() => (globalThis as { __opened?: string[] }).__opened)).toEqual([])
  } finally {
    await finish(app, dir)
  }
})

test('a kiosk show plays a presentation it links to as a kiosk too, and its end screen stays until a click goes back to the link', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-show-kiosk-linked-'))
  const pptx = join(dir, 'deck.pptx')
  const other = join(dir, 'other.pptx')
  await buildPptx(
    pptx,
    [
      box(
        'Button',
        'go',
        '<a:hlinkClick r:id="rId1" action="ppaction://hlinkpres?slideindex=1&amp;slidetitle=One"/>',
      ),
      box('Second', 'two'),
    ],
    `<Relationship Id="rId1" Type="${OFFICE_DOC}/hyperlink" Target="other.pptx#256,1,One" TargetMode="External"/>`,
  )
  await buildPptx(other, [box('A', 'one'), box('B', 'two')])
  await patchPptx(
    pptx,
    (name, xml) => {
      if (name === '[Content_Types].xml')
        return xml.replace(
          '</Types>',
          '<Override PartName="/ppt/presProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presProps+xml"/></Types>',
        )
      if (name === 'ppt/_rels/presentation.xml.rels')
        return xml.replace(
          '</Relationships>',
          `<Relationship Id="rIdProps" Type="${OFFICE_DOC}/presProps" Target="presProps.xml"/></Relationships>`,
        )
      return null
    },
    {
      'ppt/presProps.xml': `<?xml version="1.0"?><p:presentationPr ${P} ${R} ${A}><p:showPr loop="1"><p:kiosk/></p:showPr></p:presentationPr>`,
    },
  )
  // the linked presentation moves on by its timings
  await patchPptx(other, (name, xml) =>
    /^ppt\/slides\/slide\d+\.xml$/.test(name)
      ? xml.replace('</p:cSld>', '</p:cSld><p:transition advTm="700"/>')
      : xml,
  )
  const { app, page } = await launch(dir, pptx)
  try {
    await app.evaluate(({ dialog }) => {
      dialog.showMessageBox = (async () => ({ response: 0, checkboxChecked: false })) as never
    })
    expect(await clickMenu(app, ['Slide Show', 'Play from Start'])).toBe('clicked')
    const shows = page.locator('.slideshow')
    const counter = page.locator('.slideshow .ss-counter')
    await expect(counter).toHaveText('1 / 2', pick)
    await page.waitForTimeout(800)
    const stage = (await page.locator('.slideshow .ss-frame > div').first().boundingBox())!
    await page.mouse.click(
      stage.x + stage.width * BOX_CENTRE[0],
      stage.y + stage.height * BOX_CENTRE[1],
    )
    await expect(shows).toHaveCount(2, pick)
    // its timings run it to its end screen, which stays: it neither goes back by itself nor starts over
    const end = shows.last().locator('.ss-end')
    await expect(end).toBeVisible(pick)
    await page.waitForTimeout(2500)
    await expect(end).toBeVisible()
    await expect(shows).toHaveCount(2)
    // no key moves it, and right-click opens no menu
    await page.keyboard.press('ArrowRight')
    await expect(shows).toHaveCount(2)
    await shows.last().click({ button: 'right', position: { x: 40, y: 40 } })
    await expect(page.locator('.ctx-menu')).toHaveCount(0)
    await expect(shows).toHaveCount(2)

    // a click goes back to the link's slide; Esc there ends the show
    await shows.last().click({ position: { x: 40, y: 40 } })
    await expect(shows).toHaveCount(1)
    await expect(counter).toHaveText('1 / 2')
    await page.keyboard.press('Escape')
    await expect(shows).toHaveCount(0)
  } finally {
    await finish(app, dir)
  }
})

test('the audience window of Presenter View has the show menu on right-click, and the presenter carries out what is picked', async () => {
  test.setTimeout(180_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-show-audience-'))
  const pptx = join(dir, 'deck.pptx')
  await buildPptx(pptx, [box('A', 'one'), box('B', 'two'), box('C', 'three')])
  // Presenter View opens its audience window on a second display; here it shares the only one
  const { app, page } = await launch(dir, pptx, { GENOFFICE_E2E_AUDIENCE: '1' })
  try {
    const opened = app.waitForEvent('window')
    expect(await clickMenu(app, ['Slide Show', 'Presenter View'])).toBe('clicked')
    await expect(page.locator('.pv-stagebox')).toBeVisible(pick)
    const audience = await opened
    const stage = audience.locator('.slideshow .ss-stagebox')
    await expect(stage).toBeVisible({ timeout: 30_000 })
    /** the presenter's place in the show, from its film strip */
    const position = () =>
      page.evaluate(() =>
        [...document.querySelectorAll('.pv-film-item')].findIndex((item) =>
          item.classList.contains('pv-film-cur'),
        ),
      )
    const menu = audience.locator('.ctx-menu').first()
    const rows = menu.locator(':scope > .ctx-item, :scope > .ctx-sub-host > .ctx-item')
    const openMenu = async () => {
      await audience.locator('.slideshow').click({ button: 'right', position: { x: 60, y: 60 } })
      await expect(menu).toBeVisible(pick)
    }
    const flyout = async (label: RegExp) => {
      await menu.locator(':scope > .ctx-sub-host > .ctx-item', { hasText: label }).hover()
      return menu.locator(':scope > .ctx-sub-host > .ctx-submenu').filter({ visible: true })
    }

    await openMenu()
    await expect(rows).toHaveText([
      'Next',
      'Previous',
      'Last Viewed',
      /^By Title/,
      /^Custom show/,
      /^Screen/,
      /^Pointer Options/,
      'Swap Displays',
      'Use Slide Show',
      'Keep Slides Updated',
      'Update Slides',
      'End Show',
    ])
    await expect(rows.filter({ hasText: 'Previous' })).toBeDisabled()
    await expect(rows.filter({ hasText: 'Swap Displays' })).toBeEnabled()
    await expect(rows.filter({ hasText: 'Use Slide Show' })).toBeEnabled()
    await expect(rows.filter({ hasText: 'Keep Slides Updated' })).toBeDisabled()
    await expect(rows.filter({ hasText: 'Update Slides' })).toBeDisabled()
    // Pointer Options as in the show itself
    let options = await flyout(/^Pointer Options/)
    const optionRows = () =>
      options.locator(':scope > .ctx-item, :scope > .ctx-sub-host > .ctx-item')
    await expect(optionRows()).toHaveText([
      'Automatic',
      'Hidden',
      'Visible',
      'Pen',
      'Laser Pointer',
      'Highlighter',
      'Eraser',
      /^Erase Pen/,
      /^Pen Color/,
      /^Laser Color/,
    ])
    await audience.screenshot({ path: 'e2e/artifacts/screenshots/slides-audience-show-menu.png' })
    // Hidden and Visible are about this window's own arrow
    await options.locator(':scope > .ctx-item', { hasText: /^Hidden$/ }).click(pick)
    await expect(audience.locator('.slideshow')).toHaveClass(/ss-pointer-hidden/, pick)
    await expect(page.locator('.pv-stagebox')).not.toHaveClass(/pv-tool-/)
    await openMenu()
    options = await flyout(/^Pointer Options/)
    await expect(options.locator(':scope > .ctx-item.ctx-checked')).toHaveText(['Hidden'])
    await options.locator(':scope > .ctx-item', { hasText: /^Visible$/ }).click(pick)
    await expect(audience.locator('.slideshow')).not.toHaveClass(/ss-pointer-hidden/, pick)
    // Laser Color is the presenter's to keep: the pick is checked when the menu opens again
    const laserColours = async () => {
      await openMenu()
      options = await flyout(/^Pointer Options/)
      await optionRows()
        .filter({ hasText: /^Laser Color/ })
        .hover()
      return options.locator('.ctx-submenu .ctx-item')
    }
    let colours = await laserColours()
    await expect(colours).toHaveText(['Red', 'Green', 'Blue', 'Reset'])
    await expect(options.locator('.ctx-submenu .ctx-checked')).toHaveText(['Red'])
    await colours.filter({ hasText: 'Green' }).click(pick)
    colours = await laserColours()
    await expect(options.locator('.ctx-submenu .ctx-checked')).toHaveText(['Green'], pick)
    await audience.keyboard.press('Escape')
    await expect(audience.locator('.ctx-menu')).toHaveCount(0)

    await openMenu()
    options = await flyout(/^Pointer Options/)
    await options.locator(':scope > .ctx-item', { hasText: /^Pen$/ }).click(pick)
    await expect(audience.locator('.ctx-menu')).toHaveCount(0)
    await expect(page.locator('.pv-stagebox')).toHaveClass(/pv-tool-pen/)
    // the right button only opened the menu: the show did not move
    expect(await position()).toBe(0)

    await openMenu()
    await rows.filter({ hasText: 'Next' }).click(pick)
    await expect.poll(position).toBe(1)

    await openMenu()
    const titles = await flyout(/^By Title/)
    await titles.locator('.ctx-item').nth(2).click(pick)
    await expect.poll(position).toBe(2)

    await openMenu()
    await expect(rows.filter({ hasText: 'Last Viewed' })).toBeEnabled()
    await rows.filter({ hasText: 'Last Viewed' }).click(pick)
    await expect.poll(position).toBe(1)

    await openMenu()
    const screen = await flyout(/^Screen/)
    await screen.locator('.ctx-item', { hasText: 'Black Screen' }).click(pick)
    await expect(audience.locator('.ss-black')).toBeVisible(pick)

    await openMenu()
    await rows.filter({ hasText: 'End Show' }).click(pick)
    await expect(page.locator('.pv-stagebox')).toHaveCount(0, pick)
  } finally {
    await finish(app, dir)
  }
})

test("Presenter View plays a presentation a link leads to in both of its windows, with that presentation's notes and counter, and comes back to the link's slide", async () => {
  test.setTimeout(240_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-presenter-linked-'))
  const pptx = join(dir, 'deck.pptx')
  const other = join(dir, 'other.pptx')
  const [BLUE, RED, GREEN, PURPLE] = ['4472c4', 'c00000', '00b050', '7030a0'] as const
  await buildPptx(
    pptx,
    [
      box(
        'Button',
        'go',
        '<a:hlinkClick r:id="rId1" action="ppaction://hlinkpres?slideindex=2&amp;slidetitle=Two"/>',
      ),
      box('Second', 'two'),
    ],
    `<Relationship Id="rId1" Type="${OFFICE_DOC}/hyperlink" Target="other.pptx#257,2,Two" TargetMode="External"/>`,
  )
  await buildPptx(
    other,
    [box('A', 'one', '', RED), box('B', 'two', '', GREEN), box('C', 'three', '', PURPLE)],
    '',
    ['', 'notes of two', ''],
  )
  const { app, page } = await launch(dir, pptx, { GENOFFICE_E2E_AUDIENCE: '1' })
  try {
    await app.evaluate(({ dialog, shell }) => {
      const scope = globalThis as { __answer?: number; __asked?: string[]; __opened?: string[] }
      scope.__answer = 0
      scope.__asked = []
      scope.__opened = []
      dialog.showMessageBox = (async (...args: unknown[]) => {
        const options = args[args.length - 1] as { message: string; detail?: string }
        scope.__asked!.push(`${options.message}|${options.detail ?? ''}`)
        return { response: scope.__answer, checkboxChecked: false }
      }) as never
      shell.openPath = async (path: string) => {
        scope.__opened!.push(path)
        return ''
      }
    })
    const asked = () => app.evaluate(() => (globalThis as { __asked?: string[] }).__asked ?? [])

    const opened = app.waitForEvent('window')
    expect(await clickMenu(app, ['Slide Show', 'Presenter View'])).toBe('clicked')
    const views = page.locator('.presenter')
    const label = page.locator('.pv-nav-label')
    const notes = page.locator('.pv-notes')
    await expect(label).toHaveText('Slide 1 of 2', pick)
    await expect(notes).toHaveText('(No notes)', pick)
    const audience = await opened
    const stage = audience.locator('.slideshow .ss-stagebox')
    await expect(stage).toBeVisible({ timeout: 30_000 })
    /** the fill under the middle of the box on the audience's slide */
    const shown = () =>
      audience.evaluate(([fx, fy]) => {
        const layers = [
          ...document.querySelectorAll<HTMLCanvasElement>('.ss-stagebox .ss-frame canvas'),
        ].reverse()
        for (const layer of layers) {
          const at = [Math.round(layer.width * fx!), Math.round(layer.height * fy!)] as const
          const px = layer.getContext('2d')!.getImageData(at[0], at[1], 1, 1).data
          if (px[3])
            return [px[0], px[1], px[2]].map((v) => v!.toString(16).padStart(2, '0')).join('')
        }
        return ''
      }, BOX_CENTRE)
    await expect.poll(shown, pick).toBe(BLUE)
    // the presenter reads every slide's actions as it opens
    await page.waitForTimeout(800)

    // a click on the link in the audience window: the linked presentation is up in both windows
    const box0 = (await stage.boundingBox())!
    await audience.mouse.click(
      box0.x + box0.width * BOX_CENTRE[0],
      box0.y + box0.height * BOX_CENTRE[1],
    )
    await expect(views).toHaveCount(2, pick)
    expect((await asked())[0]).toContain('other.pptx')
    await expect(label.last()).toHaveText('Slide 2 of 3')
    await expect(notes.last()).toHaveText('notes of two')
    await expect(views.last().locator('.pv-film-item')).toHaveCount(3)
    await expect.poll(shown, pick).toBe(GREEN)
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-presenter-linked-deck.png' })

    // a key in the audience window moves the linked presentation, not the one underneath
    await audience.keyboard.press('ArrowRight')
    await expect(label.last()).toHaveText('Slide 3 of 3')
    await expect(notes.last()).toHaveText('(No notes)')
    await expect.poll(shown, pick).toBe(PURPLE)
    await expect(label.first()).toHaveText('Slide 1 of 2')
    // past its last slide its end screen, in both windows; the next key is back at the link's slide
    await page.keyboard.press('ArrowRight')
    await expect(views.last().locator('.pv-end')).toBeVisible()
    await expect(audience.locator('.ss-end')).toBeVisible(pick)
    await expect(views).toHaveCount(2)
    await page.keyboard.press('ArrowRight')
    await expect(views).toHaveCount(1)
    await expect(label).toHaveText('Slide 1 of 2')
    await expect(notes).toHaveText('(No notes)')
    await expect(audience.locator('.ss-end')).toHaveCount(0, pick)
    await expect.poll(shown, pick).toBe(BLUE)

    // the same link from the presenter's own pane; Esc leaves the linked presentation only
    const clickPane = async () => {
      const pane = (await page.locator('.pv-stagebox').first().boundingBox())!
      await page.mouse.click(
        pane.x + pane.width * BOX_CENTRE[0],
        pane.y + pane.height * BOX_CENTRE[1],
      )
      await expect(views).toHaveCount(2, pick)
      await expect.poll(shown, pick).toBe(GREEN)
    }
    await clickPane()
    await page.keyboard.press('Escape')
    await expect(views).toHaveCount(1)
    await expect(page.locator('.pv-stagebox')).toHaveCount(1)
    await expect.poll(shown, pick).toBe(BLUE)

    // ink drawn on the linked presentation: Keep, then Save writes it into that file
    await clickPane()
    await views.last().locator('.pv-tool-btn').first().click()
    const pane = (await page.locator('.pv-stagebox').last().boundingBox())!
    for (const y of [0.3, 0.6]) {
      await page.mouse.move(pane.x + pane.width * 0.3, pane.y + pane.height * y)
      await page.mouse.down()
      await page.mouse.move(pane.x + pane.width * 0.6, pane.y + pane.height * y, { steps: 5 })
      await page.mouse.up()
    }
    await page.keyboard.press('Escape')
    const keep = page.locator('.modal.keep-ink-dlg')
    await expect(keep).toContainText('Want to keep your ink annotations?')
    await expect(views).toHaveCount(2)
    const before = (await asked()).length
    await keep.getByRole('button', { name: 'Keep' }).click(pick)
    await expect(views).toHaveCount(1, pick)
    expect((await asked()).slice(before).join()).toContain('other.pptx')
    const parts = Object.keys((await JSZip.loadAsync(await readFile(other))).files)
    expect(parts.filter((n) => /^ppt\/ink\/[^/]+$/.test(n))).toEqual(['ppt/ink/ink1.xml'])
    expect(await page.evaluate(() => window.slidesApi.isDirty?.())).toBe(false)
    await expect.poll(shown, pick).toBe(BLUE)

    // the calling show goes on with its own slides, and ends as it did
    await page.keyboard.press('ArrowRight')
    await expect(label).toHaveText('Slide 2 of 2')
    await page.keyboard.press('Escape')
    await expect(views).toHaveCount(0, pick)
    expect(await app.evaluate(() => (globalThis as { __opened?: string[] }).__opened)).toEqual([])
  } finally {
    await finish(app, dir)
  }
})
