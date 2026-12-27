import {
  test,
  expect,
  _electron as electron,
  type ElectronApplication,
  type Page,
} from '@playwright/test'
import { existsSync } from 'node:fs'
import { mkdir, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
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
 * The File and Tools menus as PowerPoint for Mac has them: Properties, Rename…,
 * Move…, Always Open Read-Only, New from Template…, Set Proofing Language…,
 * AutoCorrect Options…, Thesaurus… and Translate….
 *
 * Everything is reached through the application menu or the right-click menu,
 * which are the same at every window width. The box is centred on the slide so
 * a click at the stage centre selects it without canvas coordinate arithmetic.
 */

const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const TEMPLATE_TYPE =
  'application/vnd.openxmlformats-officedocument.presentationml.template.main+xml'

async function buildPptx(path: string): Promise<void> {
  const slide =
    `<?xml version="1.0"?><p:sld ${P} ${R} ${A}><p:cSld><p:spTree>` +
    '<p:nvGrpSpPr/><p:grpSpPr/>' +
    '<p:sp><p:nvSpPr><p:cNvPr id="4" name="Box"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
    '<p:spPr><a:xfrm><a:off x="2514600" y="1143000"/><a:ext cx="4114800" cy="2857500"/></a:xfrm>' +
    '<a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="DDEBF7"/></a:solidFill></p:spPr>' +
    '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1800">' +
    '<a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:latin typeface="Arial"/></a:rPr>' +
    '<a:t>Opening words</a:t></a:r></a:p></p:txBody></p:sp>' +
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

async function launch(dir: string, pptx: string): Promise<Deck> {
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

async function openDeck(): Promise<Deck> {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-file-tools-'))
  const pptx = join(dir, 'deck.pptx')
  await buildPptx(pptx)
  return launch(dir, pptx)
}

function kill(app: ElectronApplication): void {
  // closing would wait on the unsaved-changes prompt when a case failed before it saved
  try {
    app.process().kill('SIGKILL')
  } catch {
    // already gone
  }
}

async function closeDeck({ app, dir }: Deck): Promise<void> {
  kill(app)
  await rm(dir, { recursive: true, force: true }).catch(() => {})
}

interface MenuItemState {
  enabled: boolean
  checked: boolean
}

const menuItem = (app: ElectronApplication, top: string, label: string) =>
  app.evaluate(
    ({ Menu }, [top, label]): MenuItemState | null => {
      const menu = Menu.getApplicationMenu()?.items.find((item) => item.label === top)
      const item = menu?.submenu?.items.find((entry) => entry.label === label)
      return item ? { enabled: item.enabled, checked: item.checked } : null
    },
    [top, label] as const,
  )

/** <top> ▸ <label> in the application menu; the item must be live */
async function clickMenu(app: ElectronApplication, top: string, label: string): Promise<void> {
  await expect
    .poll(() =>
      app.evaluate(
        ({ Menu }, [top, label]) => {
          const menu = Menu.getApplicationMenu()?.items.find((item) => item.label === top)
          const item = menu?.submenu?.items.find((entry) => entry.label === label)
          if (!item?.enabled) return false
          item.click()
          return true
        },
        [top, label] as const,
      ),
    )
    .toBe(true)
}

const answerSave = (app: ElectronApplication, path: string): Promise<void> =>
  app.evaluate(({ dialog }, filePath) => {
    dialog.showSaveDialog = (async () => ({ canceled: false, filePath })) as never
  }, path)

const answerOpen = (app: ElectronApplication, path: string): Promise<void> =>
  app.evaluate(({ dialog }, picked) => {
    dialog.showOpenDialog = (async () => ({ canceled: false, filePaths: [picked] })) as never
  }, path)

async function part(pptx: string, name: string): Promise<string | null> {
  const zip = await JSZip.loadAsync(await readFile(pptx))
  return (await zip.file(name)?.async('string')) ?? null
}

const save = (page: Page) => page.evaluate(() => window.slidesApi.save())
const ok = (page: Page) => page.locator('.modal .modal-actions button.primary').click()
const boxText = (page: Page) =>
  page.evaluate(async () => {
    const node = (await window.slidesApi.getRenderSlides())?.[0]?.nodes[0]
    const lines = node && 'text' in node ? (node.text?.lines ?? []) : []
    return lines
      .flatMap((line) => line.runs)
      .filter((run) => !run.isBullet)
      .map((run) => run.text)
      .join('')
  })

/** select one word of the text being typed */
const selectTyped = (page: Page, word: string) =>
  page.evaluate((word) => {
    const root = document.querySelector('.slide-text-editor')!
    const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT)
    const texts: Text[] = []
    for (let n = walker.nextNode(); n; n = walker.nextNode()) texts.push(n as Text)
    const from = texts
      .map((t) => t.data)
      .join('')
      .indexOf(word)
    const at = (offset: number, end: boolean): [Text, number] => {
      let seen = 0
      for (const t of texts) {
        if (offset < seen + t.data.length || (end && offset === seen + t.data.length))
          return [t, offset - seen]
        seen += t.data.length
      }
      throw new Error(`"${word}" is not in the text being typed`)
    }
    const range = document.createRange()
    range.setStart(...at(from, false))
    range.setEnd(...at(from + word.length, true))
    const selection = window.getSelection()!
    selection.removeAllRanges()
    selection.addRange(range)
  }, word)

test('File > Properties writes summary and custom properties; Rename… and Move… take the file along', async () => {
  test.setTimeout(180_000)
  const deck = await openDeck()
  const { app, page, dir } = deck
  try {
    const modal = page.locator('.modal')

    expect(await menuItem(app, 'File', 'Properties')).toMatchObject({ enabled: true })
    await clickMenu(app, 'File', 'Properties')
    await expect(modal.locator('h2')).toHaveText('Properties')
    await expect(modal.getByRole('tab')).toHaveText([
      'General',
      'Summary',
      'Statistics',
      'Content',
      'Custom',
    ])
    await modal.locator('input[name="core.title"]').fill('Quarterly <review>')
    await modal.locator('input[name="app.company"]').fill('Acme')
    await modal.getByRole('tab', { name: 'Custom' }).click()
    await modal.locator('input[name="custom-name"]').fill('Reviewed')
    await modal.getByRole('button', { name: 'Type', exact: true }).click()
    await modal.getByRole('option', { name: 'Yes or no', exact: true }).click()
    await modal.locator('button[name="custom-add"]').click()
    await modal.locator('input[name="custom-name"]').fill('Copies')
    await modal.getByRole('button', { name: 'Type', exact: true }).click()
    await modal.getByRole('option', { name: 'Number', exact: true }).click()
    await modal.locator('input[name="custom-value"]').fill('12')
    await modal.locator('button[name="custom-add"]').click()
    await expect(modal.locator('.props-custom-list [role="option"]')).toHaveCount(2)
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-properties.png' })
    await ok(page)
    await expect(modal).toHaveCount(0)

    await save(page)
    expect(await part(deck.pptx, 'docProps/core.xml')).toContain(
      '<dc:title>Quarterly &lt;review&gt;</dc:title>',
    )
    expect(await part(deck.pptx, 'docProps/app.xml')).toContain('<Company>Acme</Company>')
    const custom = (await part(deck.pptx, 'docProps/custom.xml'))!
    expect(custom).toMatch(/name="Reviewed"><vt:bool>true<\/vt:bool>/)
    expect(custom).toMatch(/name="Copies"><vt:i4>12<\/vt:i4>/)
    expect(await part(deck.pptx, '[Content_Types].xml')).toContain('/docProps/custom.xml')
    expect(await part(deck.pptx, '_rels/.rels')).toContain('Target="docProps/custom.xml"')

    // the dialog opens on what the file now says, and Undo takes the properties back
    await clickMenu(app, 'File', 'Properties')
    await expect(modal.locator('input[name="core.title"]')).toHaveValue('Quarterly <review>')
    await modal.locator('.modal-actions button').first().click()
    await page.evaluate(() => window.slidesApi.undo())
    expect(
      (await page.evaluate(() => window.slidesApi.getProperties()))?.core.title,
    ).toBeUndefined()
    await page.evaluate(() => window.slidesApi.redo())
    expect((await page.evaluate(() => window.slidesApi.getProperties()))?.core.title).toBe(
      'Quarterly <review>',
    )

    // Rename…: a name already taken is refused, another one moves the file within its folder
    await writeFile(join(dir, 'taken.pptx'), 'x')
    await clickMenu(app, 'File', 'Rename…')
    const name = modal.locator('input[name="file-name"]')
    await expect(name).toHaveValue('deck')
    await name.fill('taken')
    await ok(page)
    await expect(modal.locator('.dlg-error')).toHaveText('A file with that name already exists')
    await name.fill('renamed')
    await ok(page)
    await expect(modal).toHaveCount(0)
    const renamed = join(dir, 'renamed.pptx')
    expect(existsSync(renamed)).toBe(true)
    expect(existsSync(deck.pptx)).toBe(false)

    // the next save goes to the renamed file
    await page.evaluate(() => window.slidesApi.setProperties({ core: { subject: 'After rename' } }))
    await save(page)
    expect(await part(renamed, 'docProps/core.xml')).toContain('After rename')
    expect(existsSync(deck.pptx)).toBe(false)

    // Move…: the file goes to the picked folder under its own name
    const sub = join(dir, 'archive')
    await mkdir(sub)
    await answerOpen(app, sub)
    await clickMenu(app, 'File', 'Move…')
    await expect.poll(() => existsSync(join(sub, 'renamed.pptx'))).toBe(true)
    expect(existsSync(renamed)).toBe(false)
    await page.evaluate(() => window.slidesApi.setProperties({ core: { subject: 'After move' } }))
    await save(page)
    expect(await part(join(sub, 'renamed.pptx'), 'docProps/core.xml')).toContain('After move')
  } finally {
    await closeDeck(deck)
  }
})

test('Always Open Read-Only is kept in the file, asked on opening, and Edit Anyway lifts it', async () => {
  test.setTimeout(240_000)
  const deck = await openDeck()
  const { dir, pptx } = deck
  let app = deck.app
  try {
    await clickMenu(app, 'File', 'Always Open Read-Only')
    await expect
      .poll(async () => (await menuItem(app, 'File', 'Always Open Read-Only'))?.checked)
      .toBe(true)
    await save(deck.page)
    const props = (await part(pptx, 'ppt/presProps.xml'))!
    expect(props).toContain('<p:ext uri="{1BD7E111-0CB8-44D6-8891-C1BB2F81B7CC}">')
    expect(props).toMatch(/<p1710:readonlyRecommended [^>]*val="1"\/>/)
    expect(await part(pptx, '[Content_Types].xml')).toContain('/ppt/presProps.xml')
    kill(app)

    // opened again, the file asks; Yes opens it read-only
    const again = await launch(dir, pptx)
    app = again.app
    const page = again.page
    const prompt = page.locator('.read-only-prompt')
    await expect(prompt).toBeVisible()
    await expect(prompt).toContainText('open "deck.pptx" as read-only')
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-read-only-prompt.png' })
    await prompt.locator('button[name="read-only-yes"]').click()
    const bar = page.locator('.read-only-bar')
    await expect(bar).toBeVisible()
    await expect(page.locator('.stage-zoom-box')).toHaveAttribute('inert', '')
    await expect(page.locator('.notes-pane, .notes-pull-zone').first()).toHaveAttribute('inert', '')
    await expect.poll(async () => (await menuItem(app, 'Insert', 'New Slide'))?.enabled).toBe(false)

    // nothing changes the deck while it is read-only, whatever path the edit takes
    expect(
      await page.evaluate(() => window.slidesApi.setProperties({ core: { title: 'no' } })),
    ).toBe(false)
    // by coordinates: the locked slide takes no pointer input, so there is no element to wait on
    const stageBox = (await page.locator('.stage-wrap').first().boundingBox())!
    await page.mouse.dblclick(stageBox.x + stageBox.width / 2, stageBox.y + stageBox.height / 2)
    await page.keyboard.type('typed while read-only')
    await expect(page.locator('.slide-text-editor')).toHaveCount(0)
    expect(await boxText(page)).toBe('Opening words')
    expect(await page.evaluate(() => window.slidesApi.isDirty())).toBe(false)
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-read-only-bar.png' })

    // zoomed in, the locked slide still scrolls both ways, and stays locked
    const wrap = page.locator('.stage-wrap').first()
    const scroll = () =>
      wrap.evaluate((el) => ({
        x: el.scrollLeft,
        y: el.scrollTop,
        wide: el.scrollWidth > el.clientWidth,
        tall: el.scrollHeight > el.clientHeight,
      }))
    await page.mouse.move(stageBox.x + stageBox.width / 2, stageBox.y + stageBox.height / 2)
    await page.keyboard.down('Control')
    for (let i = 0; i < 4; i++) {
      await page.mouse.wheel(0, -300)
      await page.waitForTimeout(400)
    }
    await page.keyboard.up('Control')
    await expect(wrap).not.toHaveClass(/stage-fits-viewport/)
    await expect.poll(scroll, { timeout: 10_000 }).toMatchObject({ wide: true, tall: true })
    await wrap.evaluate((el) => el.scrollTo(0, 0))
    await page.waitForTimeout(400)
    await page.mouse.wheel(120, 160)
    await expect.poll(async () => (await scroll()).y, { timeout: 10_000 }).toBeGreaterThan(0)
    await expect.poll(async () => (await scroll()).x, { timeout: 10_000 }).toBeGreaterThan(0)
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-read-only-zoomed.png' })
    await page.mouse.dblclick(stageBox.x + stageBox.width / 2, stageBox.y + stageBox.height / 2)
    await expect(page.locator('.slide-text-editor')).toHaveCount(0)
    expect(await page.evaluate(() => window.slidesApi.isDirty())).toBe(false)

    // Edit Anyway: the deck is editable again, and the mark can be taken off
    await bar.locator('button[name="edit-anyway"]').click()
    await expect(bar).toHaveCount(0)
    await expect(page.locator('.stage-zoom-box')).not.toHaveAttribute('inert', '')
    expect(
      await page.evaluate(() => window.slidesApi.setProperties({ core: { title: 'yes' } })),
    ).toBe(true)
    await clickMenu(app, 'File', 'Always Open Read-Only')
    await expect
      .poll(async () => (await menuItem(app, 'File', 'Always Open Read-Only'))?.checked)
      .toBe(false)
    await save(page)
    expect(await part(pptx, 'ppt/presProps.xml')).not.toContain('readonlyRecommended')
  } finally {
    kill(app)
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})

test('Tools: Set Proofing Language, AutoCorrect as you type, and the Thesaurus on a picked word', async () => {
  test.setTimeout(240_000)
  const deck = await openDeck()
  const { app, page } = deck
  try {
    const modal = page.locator('.modal')
    const editor = page.locator('.slide-text-editor')
    const stage = page.locator('.stage-wrap').first()

    // with nothing selected the dialog marks the slide or the document, not a selection
    const scopes = modal.locator('input[name="proofing-scope"]')
    await expect
      .poll(() => menuItem(app, 'Tools', 'Set Proofing Language…'))
      .toMatchObject({ enabled: true })
    await clickMenu(app, 'Tools', 'Set Proofing Language…')
    // Selected Text is not offered at all, as in PowerPoint
    await expect(modal.locator('.language-scope label')).toHaveText(['Document', 'Slide'])
    await expect(scopes.nth(1)).toBeChecked()
    await expect(
      modal.locator('label', { hasText: 'Do not check spelling or grammar' }),
    ).toBeVisible()
    await page.keyboard.press('Escape')
    await expect(modal).toHaveCount(0)

    await stage.click()
    await clickMenu(app, 'Tools', 'Set Proofing Language…')
    await expect(modal.locator('h2')).toHaveText('Language')
    await expect(modal.locator('.language-scope label')).toHaveText([
      'Document',
      'Slide',
      'Selected Text',
    ])
    await expect(scopes.nth(2)).toBeChecked()
    const list = modal.locator('select[name="proofing-language"]')
    await expect(list).toHaveValue('en-US')
    await list.selectOption('fr-FR')
    await modal.locator('input[name="no-proof"]').check()
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-proofing-language.png' })
    await ok(page)
    await expect(modal).toHaveCount(0)
    await save(page)
    let xml = (await part(deck.pptx, 'ppt/slides/slide1.xml'))!
    expect(xml).toMatch(/<a:rPr[^>]*\blang="fr-FR"/)
    expect(xml).toMatch(/<a:rPr[^>]*\bnoProof="1"/)
    expect(xml).toContain('Opening words')

    // typing replaces the text; AutoCorrect fixes what PowerPoint's defaults fix
    await page.keyboard.type('THe (c) is due monday, ')
    await expect(editor).toBeFocused()
    await expect(editor).toHaveText('The \u00a9 is due Monday, ')

    // one word of it is marked as another language, without leaving the edit
    await selectTyped(page, 'Monday')
    await clickMenu(app, 'Tools', 'Set Proofing Language…')
    await expect(list).toBeVisible()
    await list.selectOption('de-DE')
    await ok(page)
    await expect(editor).toBeFocused()
    await page.keyboard.press('Escape')
    await expect(editor).toHaveCount(0)
    await save(page)
    xml = (await part(deck.pptx, 'ppt/slides/slide1.xml'))!
    const monday = xml.split('<a:r>').find((run) => run.includes('<a:t>Monday</a:t>')) ?? ''
    expect(monday).toMatch(/<a:rPr[^>]*\blang="de-DE"/)
    expect(xml.split('<a:r>').filter((run) => /\blang="fr-FR"/.test(run)).length).toBeGreaterThan(0)

    // Slide: every run of the slide, as one undo step; then Document
    const langs = async () => {
      await save(page)
      const now = (await part(deck.pptx, 'ppt/slides/slide1.xml'))!
      return [...new Set([...now.matchAll(/<a:rPr[^>]*\blang="([^"]+)"/g)].map((m) => m[1]))].sort()
    }
    expect(await langs()).toEqual(['de-DE', 'fr-FR'])
    await clickMenu(app, 'Tools', 'Set Proofing Language…')
    await scopes.nth(1).check()
    await list.selectOption('ja-JP')
    await ok(page)
    await expect(modal).toHaveCount(0)
    await expect.poll(langs).toEqual(['ja-JP'])
    await page.evaluate(() => window.slidesApi.undo())
    await expect.poll(langs).toEqual(['de-DE', 'fr-FR'])
    await clickMenu(app, 'Tools', 'Set Proofing Language…')
    await scopes.nth(0).check()
    await list.selectOption('ko-KR')
    await ok(page)
    await expect(modal).toHaveCount(0)
    await expect.poll(langs).toEqual(['ko-KR'])
    // text being typed, not left: Slide commits it and marks it with the rest
    await stage.dblclick()
    await expect(editor).toBeFocused()
    await page.keyboard.press('ControlOrMeta+a')
    await page.keyboard.type('Typed and not left')
    await clickMenu(app, 'Tools', 'Set Proofing Language…')
    await scopes.nth(1).check()
    await list.selectOption('it-IT')
    await ok(page)
    await expect(modal).toHaveCount(0)
    await expect.poll(langs).toEqual(['it-IT'])
    const typed = (await part(deck.pptx, 'ppt/slides/slide1.xml'))!
    const typedRun = typed.split('<a:r>').find((run) => run.includes('Typed and not left')) ?? ''
    expect(typedRun).toMatch(/<a:rPr[^>]*\blang="it-IT"/)
    await page.keyboard.press('Escape')
    await page.keyboard.press('Escape')
    await expect(editor).toHaveCount(0)
    expect((await part(deck.pptx, 'ppt/slides/slide1.xml'))!).toContain('Typed and not left')
    await expect.poll(langs).toEqual(['it-IT'])

    // reopened on the document, the dialog shows what it now has
    await clickMenu(app, 'Tools', 'Set Proofing Language…')
    await scopes.nth(0).check()
    await expect(list).toHaveValue('it-IT')
    await page.keyboard.press('Escape')
    await expect(modal).toHaveCount(0)

    // AutoCorrect Options…: an entry added to the list is replaced as the word ends
    await clickMenu(app, 'Tools', 'AutoCorrect Options…')
    await expect(modal.locator('h2')).toHaveText('AutoCorrect Options')
    await expect(modal.locator('input[name="twoInitialCaps"]')).toBeChecked()
    await modal.locator('input[name="ac-replace"]').fill('brb')
    await modal.locator('input[name="ac-with"]').fill('be right back')
    await modal.locator('button[name="ac-add"]').click()
    await expect(
      modal.locator('.autocorrect-list [role="option"]', { hasText: 'brb' }),
    ).toBeVisible()
    await modal.locator('input[name="twoInitialCaps"]').uncheck()
    await ok(page)
    await expect(modal).toHaveCount(0)

    // deselect, then select: typing on the selected box replaces its text
    await page.keyboard.press('Escape')
    await stage.click()
    await page.keyboard.type('brb, THe quick fox')
    await expect(editor).toHaveText('be right back, THe quick fox')

    // Thesaurus…: the pane beside the slide looks the picked word up; the edit stays open
    const pane = page.locator('.thesaurus-pane')
    await selectTyped(page, 'quick')
    await clickMenu(app, 'Tools', 'Thesaurus…')
    await expect(pane.locator('.ai-panel-title')).toHaveText('Thesaurus')
    await expect(modal).toHaveCount(0)
    await expect(pane.locator('input[name="thesaurus-word"]')).toHaveValue('quick')
    await expect(editor).toHaveCount(1)
    const fast = pane.locator('.thesaurus-word[data-word="fast"]').first()
    await expect(fast).toBeVisible()
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-thesaurus.png' })
    // a row's right-click menu copies or inserts the word; a click does not replace the text
    await fast.click({ button: 'right' })
    await expect(page.locator('.ctx-item')).toHaveText(['Copy "fast"', 'Insert "fast"'])
    await page.locator('.ctx-item', { hasText: 'Insert "fast"' }).click()
    await expect(editor).toBeFocused()
    await expect(editor).toHaveText('be right back, THe fast fox')
    await expect(pane).toBeVisible()
    await pane.locator('button[aria-label="Close Thesaurus"]').click()
    await expect(pane).toHaveCount(0)
    await expect(editor).toBeFocused()

    // the right-click menu of the text being typed has both entries where PowerPoint has them
    await selectTyped(page, 'fox')
    await editor.click({ button: 'right' })
    const items = page.locator('.ctx-item')
    await expect(items.filter({ hasText: /^Thesaurus…$/ })).toBeVisible()
    await items.filter({ hasText: /^Translate…$/ }).click()
    await expect(modal.getByRole('button', { name: 'Translate to', exact: true })).toBeVisible()
    await modal.locator('.modal-actions button').first().click()
    await expect(modal).toHaveCount(0)

    await page.keyboard.press('Escape')
    await save(page)
    expect(await part(deck.pptx, 'ppt/slides/slide1.xml')).toContain('be right back, THe fast fox')
  } finally {
    await closeDeck(deck)
  }
})

test('the Thesaurus pane from each entry, AutoFormat As You Type, Exceptions, the notes and the Content tab', async () => {
  test.setTimeout(240_000)
  const deck = await openDeck()
  const { app, page } = deck
  try {
    const modal = page.locator('.modal')
    const editor = page.locator('.slide-text-editor')
    const stage = page.locator('.stage-wrap').first()
    const pane = page.locator('.thesaurus-pane')
    const word = pane.locator('input[name="thesaurus-word"]')
    const fits = () =>
      page.evaluate(() => document.documentElement.scrollWidth <= window.innerWidth)

    // the dialog has PowerPoint's two tabs; Exceptions… edits both lists and Cancel drops the edit
    await clickMenu(app, 'Tools', 'AutoCorrect Options…')
    await expect(modal.getByRole('tab')).toHaveText(['AutoCorrect', 'AutoFormat As You Type'])
    await expect(modal.locator('[role="tabpanel"]:not([hidden]) label.dlg-check')).toHaveText([
      'Capitalize first letter of sentences',
      'Capitalize names of days',
      'Correct TWo INitial CApitals',
      'Replace text as you type',
    ])
    await modal.locator('input[name="capitalize"]').check()
    await modal.locator('button[name="ac-exceptions"]').click()
    const exceptions = page.locator('.modal.ac-exceptions')
    await expect(exceptions.locator('h2')).toHaveText('AutoCorrect Exceptions')
    // Escape answers the dialog on top only: the box ticked underneath is still there
    await page.keyboard.press('Escape')
    await expect(exceptions).toHaveCount(0)
    await expect(modal.locator('h2')).toHaveText('AutoCorrect Options')
    await expect(modal.locator('input[name="capitalize"]')).toBeChecked()
    await modal.locator('button[name="ac-exceptions"]').click()
    await expect(exceptions).toBeVisible()
    await expect(exceptions.getByRole('tab')).toHaveText(['FirstLetter', 'INitial CAps'])
    await expect(exceptions.locator('label')).toHaveText("Don't capitalize after")
    await exceptions.locator('input[name="ac-exception"]').fill('corp.')
    await exceptions.locator('button[name="ac-exception-add"]').click()
    await exceptions.getByRole('tab', { name: 'INitial CAps' }).click()
    await expect(exceptions.locator('label')).toHaveText("Don't correct")
    await exceptions.locator('input[name="ac-exception"]').fill('THz')
    await exceptions.locator('button[name="ac-exception-add"]').click()
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-autocorrect-exceptions.png' })
    await exceptions.locator('button[name="ac-exception-ok"]').click()
    await expect(exceptions).toHaveCount(0)
    await modal.locator('button[name="ac-exceptions"]').click()
    await exceptions.getByRole('tab', { name: 'INitial CAps' }).click()
    await expect(exceptions.getByRole('option', { name: 'THz', exact: true })).toBeVisible()
    await exceptions.locator('input[name="ac-exception"]').fill('IDs')
    await exceptions.locator('button[name="ac-exception-delete"]').click()
    await exceptions.locator('.modal-actions button').first().click()
    await expect(exceptions).toHaveCount(0)
    await modal.getByRole('tab', { name: 'AutoFormat As You Type' }).click()
    await expect(modal.locator('[role="tabpanel"]:not([hidden]) label.dlg-check')).toHaveText([
      'Internet and network paths with hyperlinks',
      'Straight quotes with smart quotes',
    ])
    await expect(modal.locator('input[name="smartQuotes"]')).toBeChecked()
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-autoformat.png' })
    await ok(page)
    await expect(modal).toHaveCount(0)

    // typing: quotes curl, an address becomes a link, the lists just edited are honoured
    await stage.click()
    await page.keyboard.type('Acme Corp. said "it\'s 5 THz" at www.example.com now. IDs ok')
    await expect(editor).toHaveText('Acme Corp. said “it’s 5 THz” at www.example.com now. IDs ok')
    await expect(editor.locator('a')).toHaveText('www.example.com')
    await page.keyboard.press('Escape')
    await expect(editor).toHaveCount(0)
    await save(page)
    const slideXml = (await part(deck.pptx, 'ppt/slides/slide1.xml'))!
    expect(slideXml).toContain('<a:t>www.example.com</a:t>')
    expect(slideXml).toMatch(/<a:hlinkClick [^>]*r:id="/)
    expect(await part(deck.pptx, 'ppt/slides/_rels/slide1.xml.rels')).toContain(
      'Target="http://www.example.com"',
    )
    expect(slideXml).not.toContain('www.example.com now')
    expect(slideXml).toContain(' now. IDs ok')

    // a switch that is off leaves the keystroke alone
    await clickMenu(app, 'Tools', 'AutoCorrect Options…')
    await modal.getByRole('tab', { name: 'AutoFormat As You Type' }).click()
    await modal.locator('input[name="smartQuotes"]').uncheck()
    await modal.locator('input[name="hyperlinks"]').uncheck()
    await ok(page)
    await expect(modal).toHaveCount(0)

    // the notes are autocorrected as the slide text is, in the pane and on the notes page
    const notes = page.locator('.notes-pane textarea')
    await notes.click()
    await page.keyboard.type('a "plan" (c) THe end at www.example.com ')
    await expect(notes).toHaveValue('A "plan" \u00a9 The end at www.example.com ')
    await notes.fill('')
    await page.keyboard.type('on monday')
    await page.keyboard.type(' ')
    await expect(notes).toHaveValue('On Monday ')
    await page.keyboard.press('ControlOrMeta+z')
    await expect(notes).toHaveValue('On monday')
    await page.keyboard.press('ControlOrMeta+ArrowDown')
    await page.keyboard.type(' ')
    await expect(notes).toHaveValue('On Monday ')
    await stage.click()
    await save(page)
    expect(await part(deck.pptx, 'ppt/notesSlides/notesSlide1.xml')).toContain('On Monday')
    await clickMenu(app, 'View', 'Notes Page')
    const pageNotes = page.locator('.notes-page-text')
    await pageNotes.click()
    await page.keyboard.press('ControlOrMeta+ArrowDown')
    await page.keyboard.type(' THe end')
    await page.keyboard.type(' ')
    await expect(pageNotes).toHaveValue(/ The end $/)

    // the pane opens beside the notes page too, and Insert has nothing to act on there
    await clickMenu(app, 'Tools', 'Thesaurus…')
    await expect(pane).toBeVisible()
    await expect(word).toHaveValue('')
    await expect(pane.locator('.thesaurus-footer span')).toHaveText('English (United States)')
    await expect(pane.locator('button[name="thesaurus-back"]')).toBeDisabled()
    await word.fill('quick')
    await word.press('Enter')
    const heads = pane.locator('.thesaurus-head .thesaurus-word')
    await expect(heads.first()).toHaveText(/^\S.* \((n|v|adj|adv)\.\)$/)
    const rows = pane.locator('.thesaurus-sense').first().locator('.thesaurus-word')
    const open = await rows.count()
    expect(open).toBeGreaterThan(1)
    await pane.locator('.thesaurus-head button[aria-expanded]').first().click()
    await expect(rows).toHaveCount(1)
    await pane.locator('.thesaurus-head button[aria-expanded]').first().click()
    await expect(rows).toHaveCount(open)
    await pane.locator('.thesaurus-word[data-word="fast"]').first().click()
    await expect(word).toHaveValue('fast')
    await pane.locator('button[name="thesaurus-back"]').click()
    await expect(word).toHaveValue('quick')
    await expect(pane.locator('button[name="thesaurus-back"]')).toBeDisabled()
    await pane.locator('.thesaurus-word[data-word="fast"]').first().click({ button: 'right' })
    await expect(page.locator('.ctx-item', { hasText: 'Insert "fast"' })).toBeDisabled()
    await page.keyboard.press('Escape')
    await word.fill('zzzz')
    await word.press('Enter')
    await expect(pane.locator('.thesaurus-empty')).toContainText('No results')
    expect(await fits()).toBe(true)

    // back on the slide: the Review button and the right-click row open the same pane on the word
    await clickMenu(app, 'View', 'Normal')
    await expect(pane).toBeVisible()
    await stage.dblclick()
    await expect(editor).toBeFocused()
    await page.keyboard.press('ControlOrMeta+a')
    await page.keyboard.type('a quick fox in a cell')
    await selectTyped(page, 'quick')
    await page
      .locator('.ribbon-tab')
      .filter({ hasText: /^Review$/ })
      .click()
    await expect(editor).toHaveCount(1)
    await page
      .locator('.ribbon-body button:not(.rb-group-fold)', { hasText: /^Thesaurus$/ })
      .click()
    await expect(word).toHaveValue('quick')
    await expect(editor).toHaveCount(1)
    await selectTyped(page, 'fox')
    // on the selection itself: a right-click elsewhere in the text would move the caret there
    const picked = await page.evaluate(() => {
      const r = window.getSelection()!.getRangeAt(0).getBoundingClientRect()
      return { x: r.x + r.width / 2, y: r.y + r.height / 2 }
    })
    await page.mouse.click(picked.x, picked.y, { button: 'right' })
    await page
      .locator('.ctx-item')
      .filter({ hasText: /^Thesaurus…$/ })
      .click()
    await expect(word).toHaveValue('fox')
    await expect(editor).toHaveCount(1)
    await expect(pane.locator('button[name="thesaurus-back"]')).toBeDisabled()
    // the selection moved in the text since the pane opened: Insert goes where it is now
    await editor.evaluate((el: HTMLElement) => el.focus())
    await selectTyped(page, 'cell')
    // the field is reached without a press, as with the keyboard
    await word.fill('quick')
    await word.press('Enter')
    await pane.locator('.thesaurus-word[data-word="fast"]').first().click({ button: 'right' })
    await page.locator('.ctx-item', { hasText: 'Insert "fast"' }).click()
    await expect(editor).toHaveText('a quick fox in a fast')
    for (const width of [720, 1500]) {
      await app.evaluate(({ BrowserWindow }, w) => {
        BrowserWindow.getAllWindows()[0]!.setContentSize(w, 800)
      }, width)
      await expect
        .poll(() => page.evaluate(() => window.innerWidth), { timeout: 10_000 })
        .toBe(width)
      await expect(pane).toBeVisible()
      await expect.poll(fits, { timeout: 10_000 }).toBe(true)
      const box = (await pane.boundingBox())!
      expect(box.x + box.width).toBeLessThanOrEqual(width)
      await page.screenshot({ path: `e2e/artifacts/screenshots/slides-thesaurus-${width}.png` })
    }
    await app.evaluate(({ BrowserWindow }) => {
      BrowserWindow.getAllWindows()[0]!.setContentSize(1100, 800)
    })
    // another pane takes the place beside the slide; opening the Thesaurus takes it back
    await page.keyboard.press('Escape')
    await page.keyboard.press('Escape')
    await expect(editor).toHaveCount(0)
    await clickMenu(app, 'Tools', 'Thesaurus…')
    await expect(pane).toBeVisible()
    await clickMenu(app, 'Arrange', 'Selection Pane…')
    await expect(page.locator('.selection-pane')).toBeVisible()
    await expect(pane).toHaveCount(0)
    await clickMenu(app, 'Tools', 'Thesaurus…')
    await expect(pane).toBeVisible()
    await expect(page.locator('.selection-pane')).toHaveCount(0)
    await page.evaluate(() => window.slidesApi.save())
    expect(await part(deck.pptx, 'ppt/slides/slide1.xml')).toContain('a quick fox in a fast')

    // Properties: the Content tab lists what the deck holds; Hyperlink base goes to app.xml
    await clickMenu(app, 'File', 'Properties')
    await modal.getByRole('tab', { name: 'Content' }).click()
    const groups = modal.locator('[role="tabpanel"]:not([hidden]) [role="group"]')
    await expect(modal.locator('.props-contents-label')).toHaveText('Document contents')
    await expect(groups.locator('.props-contents-heading')).toHaveText([
      'Fonts Used',
      'Theme',
      'Slide Titles',
    ])
    await expect(groups.nth(0).locator('.props-contents-entry')).toHaveText(['Arial'])
    await expect(groups.nth(2).locator('.props-contents-entry')).toHaveText([
      'PowerPoint Presentation',
    ])
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-properties-content.png' })
    await modal.getByRole('tab', { name: 'Summary' }).click()
    await expect(modal.locator('[role="tabpanel"]:not([hidden]) .dlg-label')).toHaveText([
      'Title',
      'Subject',
      'Author',
      'Manager',
      'Company',
      'Category',
      'Keywords',
      'Comments',
      'Hyperlink base',
    ])
    await modal.locator('input[name="app.hyperlinkBase"]').fill('https://example.com/docs/')
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-properties-summary.png' })
    await ok(page)
    await expect(modal).toHaveCount(0)
    await save(page)
    const appXml = (await part(deck.pptx, 'docProps/app.xml'))!
    expect(appXml).toContain('<HyperlinkBase>https://example.com/docs/</HyperlinkBase>')
    expect(appXml).toContain(
      '<vt:variant><vt:lpstr>Slide Titles</vt:lpstr></vt:variant><vt:variant><vt:i4>1</vt:i4></vt:variant>',
    )
    expect(appXml).toContain(
      '<vt:lpstr>Arial</vt:lpstr><vt:lpstr>PowerPoint Presentation</vt:lpstr>',
    )
    expect((await page.evaluate(() => window.slidesApi.getProperties()))?.app.hyperlinkBase).toBe(
      'https://example.com/docs/',
    )
  } finally {
    await closeDeck(deck)
  }
})

test("New from Template… lists the templates folder with each template's preview", async () => {
  test.setTimeout(180_000)
  const deck = await openDeck()
  const { app, page } = deck
  try {
    const userData = await app.evaluate(({ app }) => app.getPath('userData'))
    const potx = join(userData, 'Templates', 'Brand.potx')
    await answerSave(app, potx)
    await clickMenu(app, 'File', 'Save as Template…')
    await expect.poll(() => existsSync(potx), { timeout: 30_000 }).toBe(true)
    await expect
      .poll(() => part(potx, '[Content_Types].xml').catch(() => null))
      .toContain(TEMPLATE_TYPE)
    // the deck had no preview picture: the template gets the first slide as one
    const zip = await JSZip.loadAsync(await readFile(potx))
    expect(zip.file('docProps/thumbnail.jpeg')).not.toBeNull()
    expect(await part(potx, '_rels/.rels')).toContain('Target="docProps/thumbnail.jpeg"')
    expect(await part(deck.pptx, '_rels/.rels')).not.toContain('thumbnail')

    await page.evaluate(() =>
      window.slidesApi.setProperties({ core: { title: 'Not in template' } }),
    )
    await clickMenu(app, 'File', 'New from Template…')
    const gallery = page.locator('.template-gallery-dlg')
    await expect(gallery.locator('h2')).toHaveText('New from Template')
    const tile = gallery.locator('[data-template="Brand.potx"]')
    await expect(tile).toBeVisible()
    await expect(tile.locator('.template-name')).toHaveText('Brand')
    await expect(tile.locator('img')).toBeVisible()
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-template-gallery.png' })
    await gallery.locator('.modal-actions button.primary').click()
    await expect(gallery).toHaveCount(0)

    // the new deck is untitled: it has no file to rename, and none of the old deck's edits
    await expect.poll(async () => (await menuItem(app, 'File', 'Rename…'))?.enabled).toBe(false)
    expect(await boxText(page)).toBe('Opening words')
    expect(
      (await page.evaluate(() => window.slidesApi.getProperties()))?.core.title,
    ).toBeUndefined()
    expect(await part(potx, '[Content_Types].xml')).toContain(TEMPLATE_TYPE)
  } finally {
    await closeDeck(deck)
  }
})
