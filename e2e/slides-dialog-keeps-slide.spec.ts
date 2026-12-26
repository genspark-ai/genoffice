/**
 * A dialog over a selected shape: with the focus on its Cancel button, or on the page after a
 * press beside it, Delete, the arrows and letters leave the shape alone, and so does the
 * application menu.
 */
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

const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

async function buildPptx(path: string): Promise<void> {
  const slide =
    `<?xml version="1.0"?><p:sld ${P} ${R} ${A}><p:cSld><p:spTree>` +
    '<p:nvGrpSpPr/><p:grpSpPr/>' +
    '<p:sp><p:nvSpPr><p:cNvPr id="4" name="Box"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
    '<p:spPr><a:xfrm><a:off x="2514600" y="1143000"/><a:ext cx="4114800" cy="2857500"/></a:xfrm>' +
    '<a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></p:spPr>' +
    '<p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p>' +
    '<a:r><a:rPr lang="en-US"/><a:t>Old</a:t></a:r>' +
    '</a:p></p:txBody>' +
    '</p:sp></p:spTree></p:cSld></p:sld>'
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
}

async function openDeck(): Promise<Deck> {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-dialog-slide-'))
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
    env: {
      ...env,
      GENOFFICE_USER_DATA: join(dir, 'user-data'),
      GENOFFICE_LANG: 'en',
    },
  })
  holdEvaluations(app)
  const page = await app.firstWindow()
  await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
  return { app, page, dir }
}

// an unsaved deck asks before closing, and nobody answers: save first
async function closeDeck({ app, page, dir }: Deck): Promise<void> {
  await page.evaluate(() => window.slidesApi.save()).catch(() => {})
  await app.close().catch(() => {})
  await rm(dir, { recursive: true, force: true }).catch(() => {})
}

/** the menu item at `path`, clicked when it is enabled; false when it is missing or greyed out */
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

/** the shapes of the slide: where they are and what they say */
const shapes = (page: Page) =>
  page.evaluate(async () =>
    ((await window.slidesApi.getRenderSlides())?.[0]?.nodes ?? []).map((node) => ({
      box: node.box,
      text: 'text' in node ? node.text?.lines.map((l) => l.runs.map((r) => r.text).join('')) : null,
    })),
  )

test('Delete, the arrows and letters behind an open dialog leave the shape alone', async () => {
  test.setTimeout(180_000)
  const deck = await openDeck()
  const { app, page } = deck
  try {
    const before = await shapes(page)
    expect(before).toHaveLength(1)
    // the click at the stage centre selects the box
    await page.locator('.stage-wrap').first().click()

    await expect.poll(() => clickMenu(app, ['Format', 'Font…'])).toBe(true)
    const dialog = page.locator('.modal')
    await expect(dialog).toBeVisible()
    const cancel = dialog.getByRole('button', { name: 'Cancel', exact: true })
    for (const at of ['Cancel', 'a blank spot']) {
      if (at === 'Cancel') await cancel.focus()
      else {
        await page.mouse.click(8, 300)
        await expect(cancel).not.toBeFocused()
      }
      await expect(dialog).toBeVisible()
      for (const key of ['Delete', 'Backspace', 'ArrowRight', 'ArrowDown', 'x']) {
        await page.keyboard.press(key)
        await page.waitForTimeout(300)
        expect(await shapes(page), `${key} on ${at}`).toEqual(before)
        await expect(page.locator('.slide-text-editor')).toHaveCount(0)
      }
    }
    expect(await clickMenu(app, ['Edit', 'Duplicate'])).toBe(true)
    await page.waitForTimeout(500)
    expect(await shapes(page), 'Duplicate').toEqual(before)

    // with the dialog closed the shape is still selected and takes the keys again
    await page.keyboard.press('Escape')
    await expect(dialog).toHaveCount(0)
    await page.keyboard.press('ArrowRight')
    await expect.poll(async () => (await shapes(page))[0]!.box.x).toBeGreaterThan(before[0]!.box.x)
    await page.keyboard.press('Delete')
    await expect.poll(() => shapes(page)).toEqual([])
  } finally {
    await closeDeck(deck)
  }
})
