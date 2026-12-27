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
 * Three dialogs PowerPoint has in its menu bar: View > Zoom > Zoom…,
 * Insert > Symbol… and Format > Replace Fonts…. Each is opened through the
 * application menu, which is there at every window width.
 *
 * The box is centred on the slide so a click at the stage centre selects it.
 */

const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

const GEORGIA = '<a:latin typeface="Georgia"/><a:ea typeface="Georgia"/>'

async function buildPptx(path: string): Promise<void> {
  const slide =
    `<?xml version="1.0"?><p:sld ${P} ${R} ${A}><p:cSld><p:spTree>` +
    '<p:nvGrpSpPr/><p:grpSpPr/>' +
    '<p:sp><p:nvSpPr><p:cNvPr id="4" name="Box"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
    '<p:spPr><a:xfrm><a:off x="2514600" y="1143000"/><a:ext cx="4114800" cy="2857500"/></a:xfrm>' +
    '<a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></p:spPr>' +
    '<p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p>' +
    `<a:r><a:rPr lang="en-US">${GEORGIA}</a:rPr><a:t>Old</a:t></a:r>` +
    '<a:r><a:rPr lang="en-US"><a:latin typeface="Verdana"/></a:rPr><a:t> kept</a:t></a:r>' +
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
  pptx: string
}

async function openDeck(): Promise<Deck> {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-ppt-dialogs-'))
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
      // on macOS Insert > Symbol… would otherwise open the system Character Viewer
      GENOFFICE_E2E: '1',
    },
  })
  holdEvaluations(app)
  const page = await app.firstWindow()
  await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
  return { app, page, dir, pptx }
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

const boxText = (page: Page): Promise<string> =>
  page.evaluate(async () => {
    const node = (await window.slidesApi.getRenderSlides())?.[0]?.nodes[0]
    return (node?.text?.lines ?? [])
      .map((line) => line.runs.map((run) => run.text).join(''))
      .join('\n')
  })

test('View > Zoom > Zoom… sets a listed percent, a typed one, and Fit', async () => {
  test.setTimeout(180_000)
  const deck = await openDeck()
  const { app, page } = deck
  try {
    const value = page.locator('.zoom-value')
    const dialog = page.locator('.view-zoom-dlg')
    const open = async (): Promise<void> => {
      expect(await clickMenu(app, ['View', 'Zoom', 'Zoom…'])).toBe(true)
      await expect(dialog).toBeVisible()
      // the dialog takes the keyboard one effect after it is drawn: a key sent before that misses it
      await expect(dialog.locator(':focus')).toHaveCount(1)
    }

    await open()
    await expect(dialog.getByRole('radio', { name: 'Fit' })).toBeChecked()
    await dialog.getByRole('radio', { name: '200%' }).check()
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-view-zoom-dialog.png' })
    await dialog.getByRole('button', { name: 'OK' }).click()
    await expect(dialog).toHaveCount(0)
    await expect(value).toHaveText('200%')

    await open()
    await expect(dialog.getByRole('radio', { name: '200%' })).toBeChecked()
    const percent = dialog.getByRole('textbox')
    await percent.fill('999')
    await expect(dialog.getByRole('button', { name: 'OK' })).toBeDisabled()
    await percent.fill('75')
    await percent.press('Enter')
    await expect(value).toHaveText('75%')

    await open()
    await dialog.getByRole('radio', { name: 'Fit' }).check()
    await dialog.getByRole('button', { name: 'OK' }).click()
    // read after the Fit, not at launch, and once it holds still: the fitted
    // value moves by a percent while the window and its scrollbars settle
    await expect(value).not.toHaveText('75%')
    let fitted = ''
    await expect
      .poll(async () => {
        const before = fitted
        fitted = (await value.textContent()) ?? ''
        return fitted === before
      })
      .toBe(true)

    await open()
    await page.keyboard.press('Escape')
    await expect(dialog).toHaveCount(0)
    await expect(value).toHaveText(fitted)
  } finally {
    await closeDeck(deck)
  }
})

test('Insert > Symbol… types the picked character at the caret and keeps the text edit open', async () => {
  test.setTimeout(180_000)
  const deck = await openDeck()
  const { app, page } = deck
  try {
    const symbolMenu = ['Insert', 'Symbol…']
    // no caret, nowhere to insert: the item is greyed out
    await expect.poll(() => clickMenu(app, symbolMenu)).toBe(false)

    await page.locator('.stage-wrap').first().click()
    await page.keyboard.type('ab')
    const editor = page.locator('.slide-text-editor')
    await expect(editor).toBeFocused()

    await expect.poll(() => clickMenu(app, symbolMenu)).toBe(true)
    const dialog = page.locator('.symbol-dlg')
    await expect(dialog).toBeVisible()
    await expect(editor).toHaveText('ab')

    await dialog.getByRole('button', { name: 'Subset' }).click()
    await dialog.getByRole('option', { name: 'Greek' }).click()
    await dialog.getByRole('button', { name: 'Ω', exact: true }).click()
    await dialog.getByRole('button', { name: 'Insert' }).click()
    await expect(editor).toHaveText('abΩ')
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-symbol-dialog.png' })

    // a double-click inserts too, after the one before
    await dialog.getByRole('button', { name: 'Subset' }).click()
    await dialog.getByRole('option', { name: 'Arrows' }).click()
    await dialog.getByRole('button', { name: '→', exact: true }).dblclick()
    await expect(editor).toHaveText('abΩ→')
    await expect(dialog.locator('.symbol-recent .symbol-cell')).toHaveText(['→', 'Ω'])

    await dialog.getByRole('button', { name: 'Close' }).click()
    await expect(dialog).toHaveCount(0)
    await expect(editor).toBeFocused()
    await page.keyboard.type('c')
    await page
      .locator('.stage-wrap')
      .first()
      .click({ position: { x: 5, y: 5 } })
    await expect(editor).toHaveCount(0)
    await expect.poll(() => boxText(page)).toBe('abΩ→c')
  } finally {
    await closeDeck(deck)
  }
})

test('Format > Replace Fonts… swaps one font for another in the file, in one step that Undo takes back', async () => {
  test.setTimeout(180_000)
  const deck = await openDeck()
  const { app, page, pptx } = deck
  try {
    const slideXml = async (): Promise<string> => {
      await page.evaluate(() => window.slidesApi.save())
      const saved = await JSZip.loadAsync(await readFile(pptx))
      return saved.file('ppt/slides/slide1.xml')!.async('string')
    }
    const used = (): Promise<string[]> =>
      page.evaluate(() => window.slidesApi.listReplaceableFonts())
    expect(await used()).toEqual(['Georgia', 'Verdana'])

    expect(await clickMenu(app, ['Format', 'Replace Fonts…'])).toBe(true)
    const dialog = page.getByRole('dialog', { name: 'Replace Font' })
    await expect(dialog).toBeVisible()
    const from = dialog.getByRole('button', { name: 'Replace', exact: true }).first()
    const to = dialog.getByRole('button', { name: 'With', exact: true })
    await expect(from).toHaveText('Georgia')
    await from.click()
    await expect(dialog.getByRole('option')).toHaveText(['Georgia', 'Verdana'])
    await from.click()
    // whichever font the machine offers first: the list depends on what is installed
    await expect(to).not.toHaveText('')
    const target = await to.textContent()
    expect(target).not.toBe('Georgia')
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-replace-fonts-dialog.png' })

    await dialog.locator('.modal-actions button.primary').click()
    await expect.poll(used).not.toContain('Georgia')
    // the dialog stays open on the fonts that are left
    await expect(from).not.toHaveText('Georgia')
    await dialog.getByRole('button', { name: 'Close' }).click()
    await expect(dialog).toHaveCount(0)

    const replaced = await slideXml()
    expect(replaced).toContain(`<a:latin typeface="${target}"/><a:ea typeface="${target}"/>`)
    expect(replaced).not.toContain('Georgia')
    expect(replaced).toContain('<a:latin typeface="Verdana"/>')
    expect(await boxText(page)).toBe('Old kept')

    expect(await clickMenu(app, ['Edit', 'Undo'])).toBe(true)
    await expect.poll(used).toEqual(['Georgia', 'Verdana'])
    expect(await slideXml()).toContain(GEORGIA)
  } finally {
    await closeDeck(deck)
  }
})
