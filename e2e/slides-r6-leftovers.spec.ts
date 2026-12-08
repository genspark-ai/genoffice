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
import { pathToFileURL } from 'node:url'
import JSZip from 'jszip'
import type { SlidesApi } from '../apps/slides/src/shared/ipc'
import { holdEvaluations } from './helpers'

declare global {
  interface Window {
    slidesApi: SlidesApi
  }
}

/**
 * Smaller PowerPoint behaviours: Tab inside a paragraph, the crop commands on
 * several pictures, one member of a group in the Selection Pane, Action
 * Settings links to another presentation and to a file, and Insert > Object's
 * dialog with a new object whose edits come back.
 */

const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const PNG = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAQAAAADCAIAAAA7ljmRAAAAMElEQVR42mM8YaOhUSHi80buza48hoqKil+/fomIiGwJWMD0KCDlTZ2ekVHPm54bAE1bEfKeOzooAAAAAElFTkSuQmCC',
  'base64',
)

const xfrm = (x: number, y: number, cx: number, cy: number) =>
  `<a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>`

const pic = (id: number, name: string, box: [number, number, number, number]) =>
  `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="${name}"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>` +
  '<p:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>' +
  `<p:spPr>${xfrm(...box)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`

const shape = (
  id: number,
  name: string,
  box: [number, number, number, number],
  opts: { text?: string; nv?: string; txBox?: boolean } = {},
) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr${opts.txBox ? ' txBox="1"' : ''}/>` +
  `<p:nvPr>${opts.nv ?? ''}</p:nvPr></p:nvSpPr>` +
  `<p:spPr>${xfrm(...box)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>` +
  `${opts.text ? '' : '<a:solidFill><a:srgbClr val="4472C4"/></a:solidFill>'}</p:spPr>` +
  (opts.text
    ? `<p:txBody><a:bodyPr wrap="square"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1800"/><a:t>${opts.text}</a:t></a:r></a:p></p:txBody>`
    : '') +
  '</p:sp>'

const group = (id: number, name: string, inner: string) =>
  `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
  '<p:grpSpPr><a:xfrm><a:off x="6400800" y="457200"/><a:ext cx="2286000" cy="914400"/>' +
  '<a:chOff x="6400800" y="457200"/><a:chExt cx="2286000" cy="914400"/></a:xfrm></p:grpSpPr>' +
  `${inner}</p:grpSp>`

const KINDS = {
  pictures:
    pic(4, 'Photo A', [457200, 457200, 2743200, 1371600]) +
    pic(5, 'Photo B', [3657600, 457200, 1371600, 2057400]),
  text:
    shape(6, 'Plain', [457200, 457200, 3657600, 685800], { text: 'abcd', txBox: true }) +
    shape(7, 'Body', [457200, 2286000, 3657600, 685800], {
      text: 'item',
      nv: '<p:ph type="body" idx="1"/>',
    }),
  group: group(
    8,
    'Team',
    shape(9, 'One', [6400800, 457200, 914400, 914400]) +
      shape(10, 'Two', [7772400, 457200, 914400, 914400]),
  ),
  box: shape(4, 'Button', [457200, 457200, 1828800, 914400]),
  groupedPicture: group(
    8,
    'Album',
    pic(9, 'Inside', [6400800, 457200, 1828800, 914400]) +
      shape(10, 'Tag', [8229600, 457200, 457200, 914400]),
  ),
}

async function buildPptx(path: string, kind: keyof typeof KINDS): Promise<void> {
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Default Extension="png" ContentType="image/png"/>' +
      '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>' +
      [1, 2]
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
    `<?xml version="1.0"?><p:presentation ${P} ${R} ${A}>` +
      '<p:sldIdLst><p:sldId id="256" r:id="rId1"/><p:sldId id="257" r:id="rId2"/></p:sldIdLst>' +
      '<p:sldSz cx="9144000" cy="5143500"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>',
  )
  zip.file(
    'ppt/_rels/presentation.xml.rels',
    `<?xml version="1.0"?><Relationships xmlns="${RELS}">` +
      [1, 2]
        .map(
          (n) =>
            `<Relationship Id="rId${n}" Type="${OFFICE_DOC}/slide" Target="slides/slide${n}.xml"/>`,
        )
        .join('') +
      '</Relationships>',
  )
  const slide = (body: string) =>
    `<?xml version="1.0"?><p:sld ${P} ${R} ${A}><p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>` +
    `${body}</p:spTree></p:cSld></p:sld>`
  zip.file('ppt/slides/slide1.xml', slide(KINDS[kind]))
  zip.file('ppt/slides/slide2.xml', slide(shape(4, 'Second', [457200, 457200, 914400, 914400])))
  zip.file(
    'ppt/slides/_rels/slide1.xml.rels',
    `<?xml version="1.0"?><Relationships xmlns="${RELS}">` +
      `<Relationship Id="rId1" Type="${OFFICE_DOC}/image" Target="../media/image1.png"/>` +
      '</Relationships>',
  )
  zip.file('ppt/media/image1.png', PNG)
  await writeFile(path, await zip.generateAsync({ type: 'nodebuffer' }))
}

async function openDeck(kind: keyof typeof KINDS): Promise<{
  app: ElectronApplication
  page: Page
  dir: string
  pptx: string
}> {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-r6-'))
  const pptx = join(dir, 'deck.pptx')
  await buildPptx(pptx, kind)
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

/** the centre of an EMU box of the 9144000 x 5143500 slide, as fractions */
const centreOf = (x: number, y: number, cx: number, cy: number): [number, number] => [
  (x + cx / 2) / 9144000,
  (y + cy / 2) / 5143500,
]

const savedSlide = async (page: Page, pptx: string): Promise<string> => {
  expect((await page.evaluate(() => window.slidesApi.save())).ok).toBe(true)
  const zip = await JSZip.loadAsync(await readFile(pptx))
  return zip.file('ppt/slides/slide1.xml')!.async('string')
}

/** the object with this name, cut out of the slide */
const objectXml = (xml: string, name: string): string => {
  const at = xml.indexOf(`name="${name}"`)
  const start = Math.max(xml.lastIndexOf('<p:sp>', at), xml.lastIndexOf('<p:pic>', at))
  const end = xml.indexOf(xml.startsWith('<p:pic>', start) ? '</p:pic>' : '</p:sp>', at)
  return xml.slice(start, end)
}

const pick = { timeout: 15_000 }

test('Tab inside a paragraph types a tab; at the start it moves the level of a body placeholder paragraph', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck('text')
  try {
    const editor = page.locator('.slide-text-editor')
    // a click on the blank part of the slide, then Tab walks the objects back to front
    const select = async (nth: number) => {
      await page.keyboard.press('Escape')
      await page.mouse.click(...(await slidePoint(page, 0.8, 0.8)))
      for (let i = 0; i < nth; i++) await page.keyboard.press('Tab')
    }
    const left = async (n: number) => {
      for (let i = 0; i < n; i++) await page.keyboard.press('ArrowLeft')
    }

    await select(1)
    await page.keyboard.press('F2')
    await expect(editor).toBeFocused(pick)
    // F2 puts the caret after "abcd"
    await left(2)
    await page.keyboard.press('Tab')
    // the start of a paragraph of a plain text box: a tab too
    await left(3)
    await page.keyboard.press('Tab')
    await page.keyboard.press('F2')
    await expect(editor).toHaveCount(0)

    await select(2)
    await page.keyboard.press('F2')
    await expect(editor).toBeFocused(pick)
    await left(2)
    await page.keyboard.press('Tab')
    await left(3)
    await page.keyboard.press('Tab')
    await page.keyboard.press('F2')
    await expect(editor).toHaveCount(0)

    const text = (xml: string) =>
      [...xml.matchAll(/<a:t>([^<]*)<\/a:t>/g)].map((m) => m[1]).join('')
    await expect
      .poll(async () => text(objectXml(await savedSlide(page, pptx), 'Plain')))
      .toBe('\tab\tcd')
    const body = objectXml(await savedSlide(page, pptx), 'Body')
    expect(text(body)).toBe('it\tem')
    expect(body).toMatch(/<a:pPr[^>]*\blvl="1"/)
    expect(objectXml(await savedSlide(page, pptx), 'Plain')).not.toMatch(/\blvl="/)
  } finally {
    await finish(app, dir)
  }
})

test('Aspect Ratio and Reset crop every selected picture in one undo step; the crop handles stay for one picture', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck('pictures')
  try {
    await page.mouse.click(
      ...(await slidePoint(page, ...centreOf(457200, 457200, 2743200, 1371600))),
    )
    await page.keyboard.down('Shift')
    await page.mouse.click(
      ...(await slidePoint(page, ...centreOf(3657600, 457200, 1371600, 2057400))),
    )
    await page.keyboard.up('Shift')
    // a click on the tab that is already up would fold the ribbon away
    const format = page.locator('.ribbon-tab').filter({ hasText: /^Picture Format$/ })
    await expect(format).toBeVisible(pick)
    await page.waitForTimeout(400)
    if (!(await format.evaluate((el) => el.classList.contains('active')))) await format.click(pick)

    const crop = page.locator('.rb-pic-crop')
    const openCrop = async () => {
      await page.locator('.ribbon-body button[aria-label="Crop"]').first().click(pick)
      await expect(crop).toBeVisible(pick)
    }
    const crops = async () => {
      const xml = await savedSlide(page, pptx)
      return ['Photo A', 'Photo B'].map((name) => {
        const rect = /<a:srcRect\b([^>]*)\/>/.exec(objectXml(xml, name))?.[1]
        if (rect === undefined) return null
        const side = (k: string) =>
          Math.round(Number(new RegExp(`\\b${k}="(-?\\d+)"`).exec(rect)?.[1] ?? 0) / 1000)
        return [side('l'), side('t'), side('r'), side('b')]
      })
    }

    await openCrop()
    // the handles belong to one picture; the other commands reach both
    await expect(crop.getByRole('button', { name: 'Crop', exact: true })).toBeDisabled()
    await expect(crop.getByRole('button', { name: 'Fill', exact: true })).toBeEnabled()
    await expect(crop.getByRole('button', { name: 'Fit', exact: true })).toBeEnabled()
    await crop.getByRole('button', { name: /^Aspect Ratio/ }).click(pick)
    await crop.getByRole('button', { name: '1:1', exact: true }).click(pick)
    // the 2:1 picture loses a quarter each side, the 2:3 one a sixth top and bottom
    await expect.poll(crops).toEqual([
      [25, 0, 25, 0],
      [0, 17, 0, 17],
    ])
    await expect(page.locator('.crop-overlay')).toHaveCount(0)

    expect(await clickMenu(app, ['Edit', 'Undo'])).toBe('clicked')
    await expect.poll(crops).toEqual([null, null])
    expect(await clickMenu(app, ['Edit', 'Redo'])).toBe('clicked')
    await expect.poll(crops).toEqual([
      [25, 0, 25, 0],
      [0, 17, 0, 17],
    ])
  } finally {
    await finish(app, dir)
  }
})

test('a picture inside a group is cropped where it stands: Aspect Ratio from the ribbon, the crop in the file, one undo', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck('groupedPicture')
  try {
    const at = await slidePoint(page, ...centreOf(6400800, 457200, 1828800, 914400))
    // a double-click goes into the group and takes the member under it
    await page.mouse.dblclick(...at)
    const format = page.locator('.ribbon-tab').filter({ hasText: /^Picture Format$/ })
    await expect(format).toBeVisible(pick)
    await page.waitForTimeout(400)
    if (!(await format.evaluate((el) => el.classList.contains('active')))) await format.click(pick)

    const crop = page.locator('.rb-pic-crop')
    await page.locator('.ribbon-body button[aria-label="Crop"]').first().click(pick)
    await expect(crop).toBeVisible(pick)
    await crop.getByRole('button', { name: /^Aspect Ratio/ }).click(pick)
    await crop.getByRole('button', { name: '1:1', exact: true }).click(pick)

    const inside = async () => {
      const xml = objectXml(await savedSlide(page, pptx), 'Inside')
      const rect = /<a:srcRect\b([^>]*)\/>/.exec(xml)?.[1]
      const side = (k: string) =>
        Math.round(Number(new RegExp(`\\b${k}="(-?\\d+)"`).exec(rect ?? '')?.[1] ?? 0) / 1000)
      const ext = /<a:ext cx="(\d+)" cy="(\d+)"\/>/.exec(xml)!
      const off = /<a:off x="(\d+)" y="(\d+)"\/>/.exec(xml)!
      return {
        crop: rect === undefined ? null : [side('l'), side('t'), side('r'), side('b')],
        frame: [off[1], off[2], ext[1], ext[2]].map((v) => Math.round(Number(v) / 9144)),
      }
    }
    // the 2:1 picture loses a quarter each side and its frame becomes the square in the middle
    await expect.poll(inside).toEqual({ crop: [25, 0, 25, 0], frame: [750, 50, 100, 100] })
    // one picture: the crop handles stay up, on the member, with the group still entered
    await expect(page.locator('.crop-overlay')).toHaveCount(1, pick)
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-crop-in-group.png' })
    await page.keyboard.press('Escape')
    const xml = await savedSlide(page, pptx)
    expect(xml).toContain('name="Album"')
    expect(objectXml(xml, 'Tag')).toContain('<a:off x="8229600" y="457200"/>')

    expect(await clickMenu(app, ['Edit', 'Undo'])).toBe('clicked')
    await expect.poll(inside).toEqual({ crop: null, frame: [700, 50, 200, 100] })
  } finally {
    await finish(app, dir)
  }
})

test('one member of a group is locked, renamed, hidden and moved from the Selection Pane', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck('group')
  try {
    expect(await clickMenu(app, ['Arrange', 'Selection Pane…'])).toBe('clicked')
    const pane = page.locator('.selection-pane')
    await expect(pane).toBeVisible(pick)
    const row = (name: string) => pane.locator('.selection-pane-row', { hasText: name }).first()
    const names = pane.locator('.selection-pane-row .selection-pane-name')
    await row('Team').getByRole('button', { name: 'Expand group' }).click(pick)
    // frontmost first, the members under their group
    await expect(names).toHaveText(['Team', 'Two', 'One'])

    await row('One').locator('.selection-pane-lock').click(pick)
    await expect(row('One').locator('.selection-pane-lock')).toHaveAttribute('aria-pressed', 'true')
    await expect(row('Two').locator('.selection-pane-lock')).toHaveAttribute(
      'aria-pressed',
      'false',
    )
    await expect(row('Team').locator('.selection-pane-lock')).toHaveAttribute(
      'aria-pressed',
      'false',
    )
    let xml = await savedSlide(page, pptx)
    expect(objectXml(xml, 'One')).toMatch(/<a:spLocks [^>]*noMove="1"/)
    expect(objectXml(xml, 'Two')).not.toContain('noMove')
    expect(xml).not.toMatch(/<a:grpSpLocks [^>]*noMove/)

    await row('Two').dblclick(pick)
    const input = pane.locator('.selection-pane-input')
    await expect(input).toBeFocused(pick)
    await input.fill('Second')
    await input.press('Enter')
    await expect(names).toHaveText(['Team', 'Second', 'One'])

    // the lower row dragged above the upper one: it comes to the front of the group
    await row('One').dragTo(row('Second'), { targetPosition: { x: 60, y: 3 } })
    await expect(names).toHaveText(['Team', 'One', 'Second'])
    xml = await savedSlide(page, pptx)
    expect(xml.indexOf('name="Second"')).toBeLessThan(xml.indexOf('name="One"'))
    expect(xml.indexOf('name="Team"')).toBeLessThan(xml.indexOf('name="Second"'))

    await row('Second').locator('.selection-pane-eye').click(pick)
    await expect(row('Second').locator('.selection-pane-eye')).toHaveAttribute(
      'aria-pressed',
      'true',
    )
    // hidden on the slide, still in the file and in the pane
    await expect(names).toHaveText(['Team', 'One', 'Second'])
    xml = await savedSlide(page, pptx)
    expect(xml).toMatch(/<p:cNvPr id="10" name="Second" hidden="1"\/>/)
    const members = () =>
      page.evaluate(async () => {
        const slide = (await window.slidesApi.getRenderSlides())?.[0]
        const group = slide?.nodes.find((n) => n.type === 'group')
        return group?.type === 'group' ? group.children.map((c) => !!c.locked) : null
      })
    await expect.poll(members).toEqual([true])
    await row('Second').locator('.selection-pane-eye').click(pick)
    await expect.poll(members).toEqual([false, true])

    // every step is one undo step: back to the two free members in the file's order
    for (let i = 0; i < 5; i++) expect(await clickMenu(app, ['Edit', 'Undo'])).toBe('clicked')
    await expect(names).toHaveText(['Team', 'Two', 'One'])
    await expect.poll(members).toEqual([false, false])
  } finally {
    await finish(app, dir)
  }
})

test('Action Settings links to a slide of another presentation and to a file, and the show asks before it opens the file or plays the presentation', async () => {
  test.setTimeout(240_000)
  const { app, page, dir, pptx } = await openDeck('box')
  try {
    const other = join(dir, 'Other deck.pptx')
    const notes = join(dir, 'notes.txt')
    await buildPptx(other, 'box')
    await writeFile(notes, 'notes')
    // the file dialog, the question and the hand-off to another app are the host's: stub them
    await app.evaluate(
      ({ dialog, shell }, files) => {
        const scope = globalThis as { __picks?: string[]; __asked?: string[]; __opened?: string[] }
        scope.__picks = files
        scope.__asked = []
        scope.__opened = []
        dialog.showOpenDialog = (async () => ({
          canceled: false,
          filePaths: [scope.__picks!.shift()],
        })) as never
        dialog.showMessageBox = (async (...args: unknown[]) => {
          const options = args[args.length - 1] as { message: string; detail?: string }
          scope.__asked!.push(`${options.message}|${options.detail ?? ''}`)
          return { response: 0, checkboxChecked: false }
        }) as never
        shell.openPath = async (path: string) => {
          scope.__opened!.push(path)
          return ''
        }
      },
      [other, notes],
    )

    const button = centreOf(457200, 457200, 1828800, 914400)
    await page.mouse.click(...(await slidePoint(page, ...button)))
    await expect.poll(() => clickMenu(app, ['Insert', 'Action Settings…'])).toBe('clicked')
    const dialog = page.getByRole('dialog', { name: 'Action Settings' })
    await expect(dialog).toBeVisible(pick)
    const pickFrom = async (label: string) => {
      await page.locator('.action-settings-dlg .gs-dd-btn').first().click(pick)
      await page.locator('.gs-dd-pop .gs-dd-item', { hasText: label }).first().click(pick)
    }
    await dialog.getByRole('radio', { name: 'Hyperlink to:' }).check()
    // PowerPoint's list ends with the two entries that leave the deck
    await page.locator('.action-settings-dlg .gs-dd-btn').first().click(pick)
    await expect(page.locator('.gs-dd-pop .gs-dd-item').last()).toHaveText('Other File…')
    await page
      .locator('.gs-dd-pop .gs-dd-item', { hasText: 'Other PowerPoint Presentation…' })
      .click(pick)
    const slides = page.getByRole('dialog', { name: 'Hyperlink to Slide' })
    await expect(slides.getByRole('option')).toHaveCount(2, pick)
    await slides.getByRole('option').nth(1).click(pick)
    await slides.getByRole('button', { name: 'OK' }).click(pick)
    await expect(slides).toHaveCount(0)
    await expect(dialog.locator('.action-show-name')).toHaveText('Other deck.pptx')
    await expect(dialog.locator('.action-show-return')).toContainText('Slide 2')

    await dialog.getByRole('tab', { name: 'Mouse Over' }).click(pick)
    await dialog.getByRole('radio', { name: 'Hyperlink to:' }).check()
    await pickFrom('Other File…')
    await expect(dialog.locator('.action-show-name')).toHaveText('notes.txt')
    await dialog.getByRole('button', { name: 'OK' }).click(pick)
    await expect(dialog).toHaveCount(0)

    const xml = await savedSlide(page, pptx)
    const zip = await JSZip.loadAsync(await readFile(pptx))
    const rels = await zip.file('ppt/slides/_rels/slide1.xml.rels')!.async('string')
    expect(xml).toMatch(
      /<a:hlinkClick [^>]*r:id="rId\d+" action="ppaction:\/\/hlinkpres\?slideindex=2&amp;slidetitle=[^"]*"\/>/,
    )
    // a link to a file carries no action: the relationship says where
    expect(xml).toMatch(/<a:hlinkHover xmlns:r="[^"]+" r:id="rId\d+"\/>/)
    const deckUrl = pathToFileURL(other).href
    expect(rels).toContain(`Target="${deckUrl}#257,2,`)
    expect(rels).toContain(`Target="${pathToFileURL(notes).href}" TargetMode="External"`)

    // read back as the two kinds, not as web addresses
    await expect
      .poll(() => page.evaluate(async () => (await window.slidesApi.getSlideActions(0))[0]))
      .toMatchObject({
        click: { link: { kind: 'presentation', target: deckUrl, slide: 2, slideId: 257 } },
        hover: { link: { kind: 'file', target: pathToFileURL(notes).href } },
      })
    expect(await page.evaluate(() => window.slidesApi.getSlideLinks(0))).toEqual([])

    expect(await clickMenu(app, ['Slide Show', 'Play from Start'])).toBe('clicked')
    await expect(page.locator('.slideshow .ss-counter')).toHaveText('1 / 2', pick)
    // the show reads every slide's actions as it opens
    await page.waitForTimeout(800)
    const stage = (await page.locator('.slideshow .ss-frame > div').first().boundingBox())!
    const opened = () => app.evaluate(() => (globalThis as { __opened?: string[] }).__opened ?? [])
    const over: [number, number] = [
      stage.x + stage.width * button[0],
      stage.y + stage.height * button[1],
    ]
    // the pointer coming over the box follows the mouse-over link, the click its own
    await page.mouse.move(stage.x + stage.width * 0.8, stage.y + stage.height * 0.8)
    await page.mouse.move(...over, { steps: 6 })
    await expect.poll(opened).toEqual([notes])
    await page.mouse.click(...over)
    // the presentation plays in the show from the slide the link names, after the same question
    await expect(page.locator('.slideshow')).toHaveCount(2, pick)
    await expect(page.locator('.slideshow .ss-counter').last()).toHaveText('2 / 2')
    const asked = await app.evaluate(() => (globalThis as { __asked?: string[] }).__asked ?? [])
    expect(asked.some((q) => q.includes('Other deck.pptx') && q.includes(other))).toBe(true)
    expect(await opened()).toEqual([notes])
    // Esc comes back to the show, which is where it was
    await page.keyboard.press('Escape')
    await expect(page.locator('.slideshow')).toHaveCount(1)
    await expect(page.locator('.slideshow .ss-counter')).toHaveText('1 / 2')
  } finally {
    await finish(app, dir)
  }
})

test('Insert > Object makes a new object from the dialog, and what its app saves comes back into the deck', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck('box')
  try {
    await app.evaluate(({ shell }) => {
      const scope = globalThis as { __opened?: string[] }
      scope.__opened = []
      shell.openPath = async (path: string) => {
        scope.__opened!.push(path)
        return ''
      }
    })
    expect(await clickMenu(app, ['Insert', 'Object…'])).toBe('clicked')
    const dialog = page.getByRole('dialog', { name: 'Insert Object' })
    await expect(dialog).toBeVisible(pick)
    await expect(dialog.getByRole('option')).toHaveText([
      'Microsoft Excel Worksheet',
      'Microsoft PowerPoint Presentation',
      'Microsoft Word Document',
    ])
    await expect(dialog.getByRole('button', { name: 'From File…' })).toBeVisible()
    await dialog.getByRole('option', { name: 'Microsoft Word Document' }).click(pick)
    await dialog.getByRole('button', { name: 'OK' }).click(pick)
    await expect(dialog).toHaveCount(0)

    // the new object opens in its app at once, as a copy on disk
    const opened = () => app.evaluate(() => (globalThis as { __opened?: string[] }).__opened ?? [])
    await expect.poll(opened, pick).toHaveLength(1)
    const copy = (await opened())[0]!
    expect(copy.endsWith('Document.docx')).toBe(true)
    const blank = await JSZip.loadAsync(await readFile(copy))
    expect(blank.file('word/document.xml')).not.toBeNull()

    const embedded = async () => {
      expect((await page.evaluate(() => window.slidesApi.save())).ok).toBe(true)
      const zip = await JSZip.loadAsync(await readFile(pptx))
      const part = zip.file('ppt/embeddings/Microsoft_Word_Document.docx')
      return part ? Buffer.from(await part.async('uint8array')).toString('latin1') : null
    }
    expect(await embedded()).toContain('word/document.xml')
    // the other app saves: the object now holds what it wrote
    const edited = Buffer.concat([
      Buffer.from([0x50, 0x4b, 3, 4]),
      Buffer.from(' edited elsewhere'),
    ])
    await writeFile(copy, edited)
    await expect.poll(embedded, { timeout: 20_000 }).toBe(edited.toString('latin1'))
    const xml = await savedSlide(page, pptx)
    expect(xml).toMatch(/<p:oleObj [^>]*showAsIcon="1"[^>]* progId="Word\.Document\.12">/)
  } finally {
    await finish(app, dir)
  }
})
