import {
  test,
  expect,
  _electron as electron,
  type ElectronApplication,
  type Page,
} from '@playwright/test'
import { copyFile, mkdtemp, readFile, writeFile, rm } from 'node:fs/promises'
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
 * Shapes inside a group take the paragraph controls, Align Text and Action
 * Settings; a date field stays a field through a text edit and is one unit in
 * the editor; Reuse Slides asks for a file again with its pane open; Rotate or
 * Flip greys whole while text is typed. Commands are started from the
 * application menu or sent as the ribbon sends them, so the window's width
 * does not matter.
 */

const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const FIELD_ID = '{B5C3E2A1-7D4F-4E1B-9A60-3F2C8D10E955}'

const Y = 228600
const W = 1828800
const H = 914400
const SLIDE_W = 9144000
const SLIDE_H = 5143500

// boxes sit in the top band; their text is at the top, so the lower half is plain fill
const box = (id: number, name: string, x: number, body: string, w = W): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
  `<p:spPr><a:xfrm><a:off x="${x}" y="${Y}"/><a:ext cx="${w}" cy="${H}"/></a:xfrm>` +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
  '<a:solidFill><a:srgbClr val="DDEBF7"/></a:solidFill></p:spPr>' +
  `<p:txBody><a:bodyPr anchor="t"/><a:lstStyle/><a:p>${body}</a:p></p:txBody></p:sp>`

const run = (text: string): string => `<a:r><a:rPr lang="en-US" sz="1800"/><a:t>${text}</a:t></a:r>`

const ALPHA_X = 457200
const BETA_X = 2743200
const GROUP =
  '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="10" name="Pair"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
  `<p:grpSpPr><a:xfrm><a:off x="${ALPHA_X}" y="${Y}"/><a:ext cx="${BETA_X + W - ALPHA_X}" cy="${H}"/>` +
  `<a:chOff x="${ALPHA_X}" y="${Y}"/><a:chExt cx="${BETA_X + W - ALPHA_X}" cy="${H}"/></a:xfrm></p:grpSpPr>` +
  box(11, 'Alpha', ALPHA_X, run('Alpha')) +
  box(12, 'Beta', BETA_X, run('Beta')) +
  '</p:grpSp>'

const DATED = box(
  4,
  'Dated',
  ALPHA_X,
  run('Printed ') +
    `<a:fld id="${FIELD_ID}" type="datetime1"><a:rPr lang="en-US" sz="1800"/><a:t>1/3/2020</a:t></a:fld>`,
  2 * W,
)

const slideXml = (shapes: string): string =>
  `<?xml version="1.0"?><p:sld ${P} ${R} ${A}><p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>` +
  `${shapes}</p:spTree></p:cSld></p:sld>`

async function buildPptx(path: string, slides: string[]): Promise<void> {
  const zip = new JSZip()
  const numbers = slides.map((_, i) => i + 1)
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>' +
      numbers
        .map(
          (n) =>
            `<Override PartName="/ppt/slides/slide${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`,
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
      numbers.map((n) => `<p:sldId id="${255 + n}" r:id="rId${n}"/>`).join('') +
      `</p:sldIdLst><p:sldSz cx="${SLIDE_W}" cy="${SLIDE_H}"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`,
  )
  zip.file(
    'ppt/_rels/presentation.xml.rels',
    `<?xml version="1.0"?><Relationships xmlns="${RELS}">` +
      numbers
        .map(
          (n) =>
            `<Relationship Id="rId${n}" Type="${OFFICE_DOC}/slide" Target="slides/slide${n}.xml"/>`,
        )
        .join('') +
      '</Relationships>',
  )
  slides.forEach((shapes, i) => zip.file(`ppt/slides/slide${i + 1}.xml`, slideXml(shapes)))
  await writeFile(path, await zip.generateAsync({ type: 'nodebuffer' }))
}

/** opens a deck built from the given slides, or a copy of the file at that path */
async function open(
  name: string,
  slides: string[] | string,
): Promise<{ app: ElectronApplication; page: Page; dir: string; pptx: string }> {
  const dir = await mkdtemp(join(tmpdir(), `genoffice-${name}-`))
  const pptx = join(dir, 'deck.pptx')
  if (typeof slides === 'string') await copyFile(slides, pptx)
  else await buildPptx(pptx, slides)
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

async function close(app: ElectronApplication, dir: string): Promise<void> {
  app.process().kill('SIGKILL')
  await rm(dir, { recursive: true, force: true }).catch(() => {})
}

/** an item of the application menu by the labels leading to it: clicked, or why not */
const clickMenu = (app: ElectronApplication, path: string[]): Promise<string> =>
  app.evaluate(({ Menu }, path) => {
    let items = Menu.getApplicationMenu()?.items ?? []
    let item: Electron.MenuItem | undefined
    for (const label of path) {
      item = items.find((entry) => entry.label === label)
      if (!item) return `missing ${label}`
      items = item.submenu?.items ?? []
    }
    if (!item!.enabled) return 'disabled'
    item!.click()
    return 'clicked'
  }, path)

const menuEnabled = (app: ElectronApplication, path: string[]): Promise<boolean | null> =>
  app.evaluate(({ Menu }, path) => {
    let items = Menu.getApplicationMenu()?.items ?? []
    let item: Electron.MenuItem | undefined
    for (const label of path) {
      item = items.find((entry) => entry.label === label)
      if (!item) return null
      items = item.submenu?.items ?? []
    }
    return item!.enabled
  }, path)

/** a command as the ribbon sends it: the same handler the menu bar runs */
const sendCommand = (app: ElectronApplication, cmd: string, payload: string): Promise<void> =>
  app.evaluate(
    ({ BrowserWindow }, [cmd, payload]) => {
      BrowserWindow.getAllWindows()[0]?.webContents.send('slides:menu', cmd, payload, false)
    },
    [cmd, payload] as const,
  )

const pickFile = (app: ElectronApplication, path: string): Promise<void> =>
  app.evaluate(({ dialog }, picked) => {
    dialog.showOpenDialog = (async () => ({ canceled: false, filePaths: [picked] })) as never
  }, path)

/** a point of the slide, given in EMU, in window coordinates */
async function slidePoint(page: Page, x: number, y: number): Promise<[number, number]> {
  const r = await page.evaluate(async () => {
    const slide = (await window.slidesApi.getRenderSlides())?.[0]
    const content = document.querySelector('.stage-wrap .konvajs-content')!
    const b = content.getBoundingClientRect()
    // the stage carries the same bleed ring on every side of the slide
    const k = b.width / (slide!.widthPx + 320)
    return { x: b.x + 160 * k, y: b.y + 160 * k, w: slide!.widthPx * k, h: slide!.heightPx * k }
  })
  return [r.x + (x / SLIDE_W) * r.w, r.y + (y / SLIDE_H) * r.h]
}

// the lower half of a box: fill, clear of its text
const fillOf = (x: number, w = W): [number, number] => [x + w / 2, Y + H * 0.75]

interface Member {
  text: string
  anchor: string
  align: string
}

/** the two shapes of the group as the main process now holds them */
const members = (page: Page): Promise<Member[]> =>
  page.evaluate(async () => {
    const slide = (await window.slidesApi.getRenderSlides())?.[0]
    const group = slide?.nodes.find((n) => n.type === 'group')
    if (group?.type !== 'group') return []
    return group.children.map((child) => {
      const text = child.type === 'shape' || child.type === 'text' ? child.text : undefined
      return {
        text: (text?.lines ?? []).flatMap((l) => l.runs.map((r) => r.text)).join(''),
        anchor: text?.anchor ?? '',
        align: text?.lines[0]?.align ?? 'left',
      }
    })
  })

/** the text of every object of the first slide, run by run */
const slideText = (page: Page): Promise<string> =>
  page.evaluate(async () => {
    const slide = (await window.slidesApi.getRenderSlides())?.[0]
    return (slide?.nodes ?? [])
      .map((n) =>
        n.type === 'shape' || n.type === 'text'
          ? (n.text?.lines ?? []).flatMap((l) => l.runs.map((r) => r.text)).join('')
          : '',
      )
      .join('|')
  })

const slide1 = async (pptx: string): Promise<string> =>
  (await JSZip.loadAsync(await readFile(pptx))).file('ppt/slides/slide1.xml')!.async('string')

const count = (xml: string, re: RegExp): number => xml.match(re)?.length ?? 0

test('a selected group and a shape picked inside it take paragraph alignment, Align Text and Action Settings', async () => {
  test.setTimeout(240_000)
  const { app, page, dir, pptx } = await open('group-members', [GROUP, ''])
  try {
    // the whole group: every member with text is centred and anchored to the bottom
    await page.mouse.click(...(await slidePoint(page, ...fillOf(ALPHA_X))))
    await expect.poll(() => clickMenu(app, ['Format', 'Alignment', 'Center'])).toBe('clicked')
    await expect
      .poll(async () => (await members(page)).map((m) => m.align))
      .toEqual(['center', 'center'])
    await sendCommand(app, 'text-anchor', 'bottom')
    await expect
      .poll(async () => (await members(page)).map((m) => m.anchor))
      .toEqual(['bottom', 'bottom'])

    // a double-click goes into the group and picks the shape under it
    await page.waitForTimeout(700)
    await page.mouse.dblclick(...(await slidePoint(page, BETA_X + W / 2, Y + H * 0.3)))
    await page.waitForTimeout(500)
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-group-member-picked.png' })
    // a double-click that went on to open the shape's text: Esc leaves the shape picked
    if (await page.locator('.slide-text-editor').count()) {
      await page.keyboard.press('Escape')
      await expect(page.locator('.slide-text-editor')).toHaveCount(0)
    }
    await expect.poll(() => clickMenu(app, ['Format', 'Alignment', 'Align Right'])).toBe('clicked')
    await expect
      .poll(async () => (await members(page)).map((m) => m.align))
      .toEqual(['center', 'right'])

    expect(await clickMenu(app, ['Insert', 'Action Settings…'])).toBe('clicked')
    const dialog = page.getByRole('dialog', { name: 'Action Settings' })
    await expect(dialog).toBeVisible()
    await expect(dialog.getByRole('radio', { name: 'None' })).toBeChecked()
    await dialog.getByRole('radio', { name: 'Hyperlink to:' }).check()
    await page.locator('.action-settings-dlg .gs-dd-btn').first().click()
    await page.locator('.gs-dd-pop .gs-dd-item', { hasText: 'Last Slide' }).first().click()
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-group-member-action.png' })
    await dialog.getByRole('button', { name: 'OK' }).click()
    await expect(dialog).toHaveCount(0)
    await expect
      .poll(() => page.evaluate(async () => (await window.slidesApi.getSlideActions(0)).length))
      .toBe(1)

    // the shape is still the one picked inside the group: Align Text reaches it alone
    // the window may not have taken the slide the action came back with yet: a command
    // sent before that names the old ids and does nothing, so it is sent until it lands
    await expect
      .poll(async () => {
        await sendCommand(app, 'text-anchor', 'middle')
        return (await members(page)).map((m) => m.anchor)
      })
      .toEqual(['bottom', 'middle'])
    // and the dialog opens again with what the shape now has
    expect(await clickMenu(app, ['Insert', 'Action Settings…'])).toBe('clicked')
    await expect(dialog.getByRole('radio', { name: 'Hyperlink to:' })).toBeChecked()
    await dialog.getByRole('button', { name: 'Cancel' }).click()

    expect((await page.evaluate(() => window.slidesApi.save())).ok).toBe(true)
    const xml = await slide1(pptx)
    expect(xml).toMatch(
      /name="Beta"[^>]*><a:hlinkClick [^>]*action="ppaction:\/\/hlinkshowjump\?jump=lastslide"\/>/,
    )
    expect(count(xml, /<a:hlinkClick\b/g)).toBe(1)
    expect(count(xml, /algn="ctr"/g)).toBe(1)
    expect(count(xml, /algn="r"/g)).toBe(1)
    expect(count(xml, /<a:bodyPr\b[^>]*anchor="b"/g)).toBe(1)
    expect(count(xml, /<a:bodyPr\b[^>]*anchor="ctr"/g)).toBe(1)
  } finally {
    await close(app, dir)
  }
})

/**
 * Opens the selected dated box for typing, the caret right after its field. F2
 * rather than a double-click: a third click in a row lands on the editor's frame
 * and closes it again.
 */
async function editAfterField(page: Page): Promise<void> {
  await page.keyboard.press('F2')
  await expect(page.locator('.slide-text-editor')).toHaveCount(1)
  const field = page.locator('.slide-text-editor [data-field]')
  await expect(field).toHaveCount(1)
  await page.evaluate(() => {
    const field = document.querySelector('.slide-text-editor [data-field]')!
    const range = document.createRange()
    range.setStartAfter(field)
    range.collapse(true)
    const selection = window.getSelection()!
    selection.removeAllRanges()
    selection.addRange(range)
  })
}

test('a date field left alone in a text edit stays the same field; Rotate or Flip greys while typing', async () => {
  test.setTimeout(240_000)
  const { app, page, dir, pptx } = await open('field-kept', [DATED])
  try {
    const rotate = ['Arrange', 'Rotate or Flip']
    await expect.poll(() => menuEnabled(app, rotate)).toBe(false)
    await page.mouse.click(...(await slidePoint(page, ...fillOf(ALPHA_X, 2 * W))))
    await expect.poll(() => menuEnabled(app, rotate)).toBe(true)

    await editAfterField(page)
    // typing: nothing under Rotate or Flip can be picked, so its title is grey too
    await expect.poll(() => menuEnabled(app, rotate)).toBe(false)
    expect(await menuEnabled(app, ['Arrange', 'Rotate or Flip', 'More Rotation Options…'])).toBe(
      false,
    )
    // the field is one unit that shows the date now, not the one the file cached
    const field = page.locator('.slide-text-editor [data-field]')
    await expect(field).toHaveAttribute('contenteditable', 'false')
    await expect(field).toHaveText(/^\d{1,2}\/\d{1,2}\/\d{4}$/)
    await expect(field).not.toHaveText('1/3/2020')
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-field-in-editor.png' })

    await page.keyboard.type(' sharp')
    await expect(field).toHaveText(/^\d{1,2}\/\d{1,2}\/\d{4}$/)
    await page.keyboard.press('Escape')
    await expect(page.locator('.slide-text-editor')).toHaveCount(0)
    await expect.poll(() => slideText(page)).toMatch(/^Printed \d{1,2}\/\d{1,2}\/\d{4} sharp$/)
    await expect.poll(() => menuEnabled(app, rotate)).toBe(true)

    expect((await page.evaluate(() => window.slidesApi.save())).ok).toBe(true)
    const xml = await slide1(pptx)
    // same id and type, the cached text untouched, the typed text a plain run after it
    expect(xml).toContain(`<a:fld id="${FIELD_ID}" type="datetime1">`)
    expect(count(xml, /<a:fld\b/g)).toBe(1)
    expect(xml).toMatch(/<a:t>1\/3\/2020<\/a:t><\/a:fld><a:r>.*?<a:t> sharp<\/a:t><\/a:r>/)
  } finally {
    await close(app, dir)
  }
})

test('Backspace after a field in the editor takes the whole field', async () => {
  test.setTimeout(240_000)
  const { app, page, dir, pptx } = await open('field-deleted', [DATED])
  try {
    await page.mouse.click(...(await slidePoint(page, ...fillOf(ALPHA_X, 2 * W))))
    await editAfterField(page)
    const field = page.locator('.slide-text-editor [data-field]')
    await page.keyboard.press('Backspace')
    await expect(field).toHaveCount(0)
    await expect(page.locator('.slide-text-editor')).toHaveText('Printed')
    await page.keyboard.press('Escape')
    await expect(page.locator('.slide-text-editor')).toHaveCount(0)
    // the layout drops a space that ends a line
    await expect.poll(() => slideText(page)).toBe('Printed')

    expect((await page.evaluate(() => window.slidesApi.save())).ok).toBe(true)
    const xml = await slide1(pptx)
    expect(xml).not.toContain('<a:fld')
    expect(xml).toMatch(/<a:t>Printed ?<\/a:t>/)
  } finally {
    await close(app, dir)
  }
})

const FIXTURES = resolve('packages/pptx-engine/tests/fixtures')

const slideCount = async (pptx: string): Promise<number> =>
  Object.keys((await JSZip.loadAsync(await readFile(pptx))).files).filter((name) =>
    /^ppt\/slides\/slide\d+\.xml$/.test(name),
  ).length

test('Reuse Slides asks for a file again while its pane is open', async () => {
  test.setTimeout(240_000)
  // real decks: a page is copied with its layout and master, into a deck that has them
  const first = join(FIXTURES, '01_standard_business.pptx')
  const { app, page, dir } = await open('reuse-again', first)
  try {
    const second = join(FIXTURES, '05_unicode_cjk_emoji.pptx')
    const counts = [await slideCount(first), await slideCount(second)]
    expect(counts[0]).not.toBe(counts[1])
    const thumbs = page.locator('.reuse-pane .reuse-thumb')

    await pickFile(app, first)
    expect(await clickMenu(app, ['Insert', 'Slides From', 'Reuse Slides…'])).toBe('clicked')
    await expect(thumbs).toHaveCount(counts[0]!)

    // the pane is open: the command picks another file and the pane lists that one
    await pickFile(app, second)
    await expect
      .poll(() => clickMenu(app, ['Insert', 'Slides From', 'Reuse Slides…']))
      .toBe('clicked')
    await expect(thumbs).toHaveCount(counts[1]!)
    await expect(page.locator('.reuse-pane')).toHaveCount(1)

    // a cancelled pick leaves the pane on the file it shows, still able to insert
    await app.evaluate(({ dialog }) => {
      dialog.showOpenDialog = (async () => ({ canceled: true, filePaths: [] })) as never
    })
    expect(await clickMenu(app, ['Insert', 'Slides From', 'Reuse Slides…'])).toBe('clicked')
    await page.waitForTimeout(500)
    await expect(thumbs).toHaveCount(counts[1]!)
    const slides = (): Promise<number> =>
      page.evaluate(async () => (await window.slidesApi.getRenderSlides())?.length ?? 0)
    await thumbs.first().click()
    await expect.poll(slides).toBe(counts[0]! + 1)
  } finally {
    await close(app, dir)
  }
})
