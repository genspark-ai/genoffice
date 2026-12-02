/**
 * Page setup applied to "This point forward" puts a section break at the caret
 * and changes the sections after it. Between two paragraphs of the file the two
 * are one step of the undo history: Undo takes the break out and puts the
 * settings back, Redo makes both again, and nothing is written to the file
 * until the document is saved. In front of a paragraph made in this session
 * the break is still saved at once.
 */
import { test, expect, type ElectronApplication, type Locator, type Page } from '@playwright/test'
import JSZip from 'jszip'
import { mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'
import { docxWith, para, saveFromMenu } from './docs-objects-fixture'

const VIDEO_DIR = 'docs-point-forward-undo'
const SECT_PR =
  '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>' +
  '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>' +
  '<w:cols w:space="720"/></w:sectPr>'

const menuEnabled = (app: ElectronApplication, path: string[]) =>
  app.evaluate(({ Menu }, path) => {
    let items = Menu.getApplicationMenu()?.items
    let item: Electron.MenuItem | undefined
    for (const label of path) {
      item = items?.find(
        (candidate) =>
          candidate.label === label ||
          // Undo and Redo name the step they would take
          (/^(?:Undo|Redo)$/.test(label) && candidate.label.startsWith(`${label} `)),
      )
      items = item?.submenu?.items
    }
    return item?.enabled === true
  }, path)

/** clicks a menu bar item once the renderer has told the menu it is available */
async function clickMenu(app: ElectronApplication, path: string[]) {
  const click = () =>
    app.evaluate(({ Menu }, path) => {
      let items = Menu.getApplicationMenu()?.items
      let item: Electron.MenuItem | undefined
      for (const label of path) {
        item = items?.find(
          (candidate) =>
            candidate.label === label ||
            // Undo and Redo name the step they would take
            (/^(?:Undo|Redo)$/.test(label) && candidate.label.startsWith(`${label} `)),
        )
        items = item?.submenu?.items
      }
      if (!item?.enabled) return false
      item.click()
      return true
    }, path)
  await expect.poll(click, { timeout: 15_000 }).toBe(true)
}

async function caretIn(paragraph: Locator) {
  await paragraph.click()
  await paragraph.page().keyboard.press('End')
}

type EditorWindow = { __aidocs: { editor: import('@tiptap/core').Editor } }

/** puts the caret at the end of the paragraph whose text is `text`; returns the text of the paragraph it is in */
const caretAtEndOf = (page: Page, text: string) =>
  page.evaluate((text) => {
    const { editor } = (window as unknown as EditorWindow).__aidocs
    let end = -1
    editor.state.doc.forEach((node, pos) => {
      if (end < 0 && node.isTextblock && node.textContent === text) end = pos + node.nodeSize - 1
    })
    if (end < 0) throw new Error(`no paragraph reads ${text}`)
    editor.chain().focus().setTextSelection(end).run()
    return editor.state.selection.$head.parent.textContent
  }, text)

const documentXml = async (docPath: string) =>
  (await JSZip.loadAsync(readFileSync(docPath))).file('word/document.xml')?.async('string') ?? ''

const sectPrs = async (docPath: string) =>
  (await documentXml(docPath)).match(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/g) ?? []

async function openDoc(texts: string[]) {
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-point-forward-undo-')))
  const docPath = join(dir, 'forward.docx')
  writeFileSync(docPath, await docxWith(texts.map(para).join('') + SECT_PR))
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: VIDEO_DIR,
    openFile: docPath,
  })
  const page = await waitForPageWithUrl(launched.app, '://docs/')
  const paragraph = (text: string) => page.locator('.doc-page p', { hasText: text }).first()
  await expect(paragraph(texts[0]!)).toBeVisible({ timeout: 30_000 })
  // an open ends by putting the caret at the start: a caret placed before that is moved away
  await page.waitForFunction(
    () => (window as unknown as Partial<EditorWindow>).__aidocs?.editor?.view.hasFocus() === true,
    undefined,
    { timeout: 30_000 },
  )
  return { dir, docPath, launched, app: launched.app, page, paragraph }
}

const breaksOnPage = (page: Page) => page.locator('.doc-page .doc-protected-sectbreak')

/** the columns of each section of the saved file, and whether it starts on the same page */
const columnsSaved = async (docPath: string) =>
  (await sectPrs(docPath)).map(
    (sectPr) =>
      `${/<w:cols\b[^>]*w:num="(\d+)"/.exec(sectPr)?.[1] ?? '1'}` +
      (/<w:type w:val="continuous"\/>/.test(sectPr) ? ' continuous' : ''),
  )
const SPLIT_IN_TWO = ['1', '2 continuous']

test('Columns for This point forward is one undo step: the break and the columns go, and come back', async () => {
  test.setTimeout(180_000)
  const { dir, docPath, launched, app, page, paragraph } = await openDoc([
    'apple',
    'banana',
    'cherry',
  ])
  try {
    // an edit made before, to be still undoable afterwards
    await caretIn(paragraph('cherry'))
    await page.keyboard.type(' pie')
    const widthOf = (text: string) =>
      paragraph(text).evaluate((el) => el.getBoundingClientRect().width)
    /** which of the paragraphs after the first are set in a column narrower than its line */
    const narrow = async () => {
      const full = await widthOf('apple')
      const rest = await Promise.all(['banana', 'cherry'].map(widthOf))
      return rest.map((w) => w < full * 0.6)
    }
    expect(await narrow()).toEqual([false, false])

    await caretIn(paragraph('apple'))
    await clickMenu(app, ['Format', 'Columns…'])
    const dialog = page.locator('.columns-dialog')
    await dialog.locator('input[name="columns"]').nth(1).check()
    await dialog.locator('select[name="applyTo"]').selectOption('forward')
    await dialog.locator('button.primary').click()
    await expect(dialog).toBeHidden()
    // the paragraph with the caret keeps its one column; everything after the break is in two
    await expect(breaksOnPage(page)).toHaveCount(1)
    await expect.poll(narrow).toEqual([true, true])
    await page.screenshot({ path: test.info().outputPath('forward-applied.png') })
    // the file is as it was opened: the change waits for a save like any other edit
    expect(await sectPrs(docPath)).toHaveLength(1)

    await clickMenu(app, ['Edit', 'Undo'])
    await expect(breaksOnPage(page)).toHaveCount(0)
    await expect.poll(narrow).toEqual([false, false])
    await expect(paragraph('cherry pie')).toBeVisible()
    // what was typed before is still there to undo
    expect(await menuEnabled(app, ['Edit', 'Undo'])).toBe(true)
    await page.screenshot({ path: test.info().outputPath('forward-undone.png') })

    await clickMenu(app, ['Edit', 'Redo'])
    await expect(breaksOnPage(page)).toHaveCount(1)
    await expect.poll(narrow).toEqual([true, true])

    await saveFromMenu(app)
    await expect.poll(() => columnsSaved(docPath), { timeout: 30_000 }).toEqual(SPLIT_IN_TWO)
    const xml = await documentXml(docPath)
    const at = (needle: string) => xml.indexOf(needle)
    expect(at('>apple<')).toBeLessThan(at('<w:sectPr'))
    expect(at('<w:sectPr')).toBeLessThan(at('>banana<'))
    // the file read again draws the same sections
    await expect.poll(narrow).toEqual([true, true])
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    rmSync(dir, { recursive: true, force: true })
  }
})

test('between the halves of a paragraph split by Enter the break is saved at once, as before', async () => {
  test.setTimeout(180_000)
  const { dir, docPath, launched, app, page, paragraph } = await openDoc([
    'apple',
    'banana',
    'cherry',
  ])
  try {
    // both halves of a paragraph split in this session keep the place it had in the file.
    // Enter splits at the editor's selection, which takes a click or End only a task later
    expect(await caretAtEndOf(page, 'apple')).toBe('apple')
    await page.keyboard.press('Enter')
    await page.keyboard.type('apricot')
    await expect(paragraph('apricot')).toBeVisible()
    expect(await page.locator('.doc-page p').allTextContents()).toEqual(
      expect.arrayContaining(['apple', 'apricot']),
    )
    expect(await caretAtEndOf(page, 'apple')).toBe('apple')
    await clickMenu(app, ['Format', 'Columns…'])
    const dialog = page.locator('.columns-dialog')
    await dialog.locator('input[name="columns"]').nth(1).check()
    await dialog.locator('select[name="applyTo"]').selectOption('forward')
    await dialog.locator('button.primary').click()
    await expect(dialog).toBeHidden()
    await expect.poll(() => columnsSaved(docPath), { timeout: 30_000 }).toEqual(SPLIT_IN_TWO)
    const xml = await documentXml(docPath)
    const at = (needle: string) => xml.indexOf(needle)
    expect(at('>apple<')).toBeLessThan(at('<w:sectPr'))
    expect(at('<w:sectPr')).toBeLessThan(at('>apricot<'))
    // once the file is read again every paragraph after the break is in two columns
    const widthOf = (text: string) =>
      paragraph(text).evaluate((el) => el.getBoundingClientRect().width)
    await expect
      .poll(async () => {
        const full = await widthOf('apple')
        const rest = await Promise.all(['apricot', 'banana', 'cherry'].map(widthOf))
        return rest.map((w) => w < full * 0.6)
      })
      .toEqual([true, true, true])
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    rmSync(dir, { recursive: true, force: true })
  }
})

test('Document margins for This point forward undo to the one section the file has', async () => {
  test.setTimeout(180_000)
  const { dir, docPath, launched, app, page, paragraph } = await openDoc([
    'apple',
    'banana',
    'cherry',
  ])
  try {
    const gaps = page.locator('.doc-page .page-gap')
    /** how far the paragraph starts to the right of the first one */
    const indent = async (text: string) => {
      const [first, own] = await Promise.all(
        ['apple', text].map((t) => paragraph(t).evaluate((el) => el.getBoundingClientRect().left)),
      )
      return Math.round(own! - first!)
    }
    await expect(gaps).toHaveCount(0)
    expect(await indent('banana')).toBe(0)

    await caretIn(paragraph('apple'))
    await clickMenu(app, ['Format', 'Document…'])
    const dialog = page.locator('.doc-dialog:not(.borders-shading-dialog)')
    const left = dialog.getByLabel('Left', { exact: true })
    await left.fill('144pt')
    await left.blur()
    await dialog.locator('select[name="applyTo"]').selectOption('forward')
    await dialog.locator('button.primary').click()
    await expect(dialog).toBeHidden()
    // the section after the break starts on a page of its own, with the wider margin
    await expect(gaps).toHaveCount(1)
    await expect.poll(() => indent('banana')).toBeGreaterThan(40)

    await clickMenu(app, ['Edit', 'Undo'])
    await expect(gaps).toHaveCount(0)
    await expect(breaksOnPage(page)).toHaveCount(0)
    await expect.poll(() => indent('banana')).toBe(0)
    await expect.poll(() => menuEnabled(app, ['Edit', 'Redo'])).toBe(true)

    // an edit after the undo, then a save: one section, the margin the file came with
    await caretIn(paragraph('cherry'))
    await page.keyboard.type(' pie')
    await saveFromMenu(app)
    await expect
      .poll(async () => (await documentXml(docPath)).replace(/<[^>]+>/g, ''), { timeout: 30_000 })
      .toContain('cherry pie')
    const saved = await sectPrs(docPath)
    expect(saved).toHaveLength(1)
    expect(/<w:pgMar\b[^>]* w:left="(\d+)"/.exec(saved[0]!)?.[1]).toBe('1440')
    expect(saved[0]).not.toMatch(/<w:type\b/)
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    rmSync(dir, { recursive: true, force: true })
  }
})
