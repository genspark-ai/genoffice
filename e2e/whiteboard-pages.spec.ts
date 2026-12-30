import { test, expect, type Page } from '@playwright/test'
import { mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

const box = (id: string, type: string, text: string) => ({
  id,
  type,
  x: 100,
  y: 100,
  width: 160,
  height: 100,
  color: '#bfdbfe',
  text,
})

async function closeAi(board: Page) {
  const ai = board.locator('button[aria-label="Genspark"][aria-pressed="true"]')
  if (await ai.count()) await ai.click()
}

// one more rectangle, drawn clear of the palettes
async function drawRectangle(board: Page) {
  await board.locator('.tools button[aria-label="Shapes"]').click()
  await board
    .locator('.popup-shapes')
    .getByRole('button', { name: 'Rectangle', exact: true })
    .click()
  await board.mouse.move(420, 260)
  await board.mouse.down()
  await board.mouse.move(540, 340, { steps: 4 })
  await board.mouse.up()
  // drawn, it waits for its words
  await expect(board.locator('.text-editor')).toBeFocused()
  await board.keyboard.press('Escape')
}

test('a board shows one page at a time, and its pages are added, renamed, deleted and saved', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-pages-'))
  const source = join(dir, 'pages.board')
  await writeFile(
    source,
    JSON.stringify({
      format: 'genoffice-whiteboard',
      version: 2,
      title: 'pages',
      pages: [
        { id: 'p1', shapes: [box('a', 'rectangle', 'First')] },
        { id: 'p2', name: 'Notes', shapes: [box('b', 'ellipse', 'Second')] },
      ],
    }),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-pages',
    openFile: source,
  })
  try {
    const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
    const shapes = board.locator('[data-shape]')
    const tabs = board.locator('nav.page-tabs button.page-tab[role="tab"]')
    const menu = board.locator('.page-menu')
    const item = (name: string) => menu.getByRole('menuitem', { name })
    await expect(shapes).toHaveCount(1)
    await closeAi(board)

    await expect(board.locator('[data-shape="a"]')).toHaveCount(1)
    await expect(tabs).toHaveText(['Page 1', 'Notes'])
    await expect(tabs.nth(0)).toHaveAttribute('aria-selected', 'true')
    await expect(tabs.nth(1)).toHaveAttribute('aria-selected', 'false')

    await tabs.nth(1).click()
    await expect(tabs.nth(1)).toHaveAttribute('aria-selected', 'true')
    await expect(board.locator('[data-shape="b"]')).toHaveCount(1)
    await expect(shapes).toHaveCount(1)
    await expect(board.locator('.page-label')).toHaveText('2 / 2')

    // a new page comes after the one on screen, empty and shown
    await board.locator('nav.page-tabs .page-add').click()
    await expect(tabs).toHaveText(['Page 1', 'Notes', 'Page 3'])
    await expect(tabs.nth(2)).toHaveAttribute('aria-selected', 'true')
    await expect(shapes).toHaveCount(0)
    await drawRectangle(board)
    await expect(shapes).toHaveCount(1)

    await tabs.nth(2).dblclick()
    const name = board.locator('input.page-tab-name')
    await name.fill('Extra')
    await name.press('Enter')
    await expect(tabs).toHaveText(['Page 1', 'Notes', 'Extra'])

    // the title row's buttons: a key pressed with a page tab in focus is not the board's
    const undo = board.locator('.board-header button[aria-label="Undo"]')
    const redo = board.locator('.board-header button[aria-label="Redo"]')
    await undo.click()
    await expect(tabs).toHaveText(['Page 1', 'Notes', 'Page 3'])
    await undo.click()
    await expect(shapes).toHaveCount(0)
    await undo.click()
    await expect(tabs).toHaveText(['Page 1', 'Notes'])
    await expect(tabs.nth(1)).toHaveAttribute('aria-selected', 'true')
    await expect(board.locator('[data-shape="b"]')).toHaveCount(1)

    await redo.click()
    await expect(tabs).toHaveCount(3)
    await redo.click()
    await expect(shapes).toHaveCount(1)
    await redo.click()
    await expect(tabs).toHaveText(['Page 1', 'Notes', 'Extra'])
    await expect(tabs.nth(2)).toHaveAttribute('aria-selected', 'true')

    await tabs.nth(0).click({ button: 'right' })
    await expect(menu).toBeVisible()
    await expect(item('Rename page')).toBeEnabled()
    await expect(item('Move earlier')).toBeDisabled()
    await item('Delete page').click()
    await expect(menu).toBeHidden()
    await expect(tabs).toHaveText(['Notes', 'Extra'])
    await expect(tabs.nth(0)).toHaveAttribute('aria-selected', 'true')
    await expect(board.locator('[data-shape="b"]')).toHaveCount(1)
    await expect(shapes).toHaveCount(1)

    await board.keyboard.press('ControlOrMeta+s')
    await expect
      .poll(
        async () => {
          const saved = JSON.parse(await readFile(source, 'utf8'))
          return [
            saved.version,
            saved.pages.map((page: { name?: string; shapes: { type: string }[] }) => [
              page.name,
              page.shapes.map((shape) => shape.type),
            ]),
          ]
        },
        { timeout: 15_000 },
      )
      .toEqual([
        2,
        [
          ['Notes', ['ellipse']],
          ['Extra', ['rectangle']],
        ],
      ])
    expect(JSON.parse(await readFile(source, 'utf8')).pages[0].shapes[0].id).toBe('b')
  } finally {
    await closeAndSaveVideo(launched, 'whiteboard-pages')
  }
})

test('a board saved before boards had pages opens as one page and saves with pages', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-pages-v1-'))
  const source = join(dir, 'old.whiteboard')
  await writeFile(
    source,
    JSON.stringify({
      format: 'genoffice-whiteboard',
      version: 1,
      title: 'old',
      shapes: [box('a', 'rectangle', 'First'), { ...box('b', 'ellipse', 'Second'), y: 300 }],
    }),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-pages-v1',
    openFile: source,
  })
  try {
    const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
    const shapes = board.locator('[data-shape]')
    const tabs = board.locator('nav.page-tabs button.page-tab[role="tab"]')
    const menu = board.locator('.page-menu')
    await expect(shapes).toHaveCount(2)
    await closeAi(board)
    await expect(tabs).toHaveText(['Page 1'])
    await expect(tabs.nth(0)).toHaveAttribute('aria-selected', 'true')
    await expect(board.locator('.page-label')).toHaveCount(0)

    // the last page stays
    await tabs.nth(0).click({ button: 'right' })
    await expect(menu.getByRole('menuitem', { name: 'Delete page' })).toBeDisabled()
    await board.keyboard.press('Escape')
    await expect(menu).toBeHidden()

    await drawRectangle(board)
    await expect(shapes).toHaveCount(3)
    await board.keyboard.press('ControlOrMeta+s')
    await expect
      .poll(
        async () => {
          const saved = JSON.parse(await readFile(source, 'utf8'))
          return [saved.version, saved.pages?.length, saved.pages?.[0].shapes.length]
        },
        { timeout: 15_000 },
      )
      .toEqual([2, 1, 3])
  } finally {
    await closeAndSaveVideo(launched, 'whiteboard-pages-v1')
  }
})

test('undo and redo show the page the change was made on', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-pages-undo-'))
  const source = join(dir, 'undo.board')
  await writeFile(
    source,
    JSON.stringify({
      format: 'genoffice-whiteboard',
      version: 2,
      title: 'undo',
      pages: [
        { id: 'p1', shapes: [box('a', 'rectangle', 'First')] },
        { id: 'p2', shapes: [box('b', 'ellipse', 'Second')] },
      ],
    }),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-pages-undo',
    openFile: source,
  })
  try {
    const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
    const shapes = board.locator('[data-shape]')
    const tabs = board.locator('nav.page-tabs button.page-tab[role="tab"]')
    await expect(shapes).toHaveCount(1)
    await closeAi(board)
    await drawRectangle(board)
    await expect(shapes).toHaveCount(2)

    await tabs.nth(1).click()
    await expect(tabs.nth(1)).toHaveAttribute('aria-selected', 'true')
    await expect(shapes).toHaveCount(1)

    await board.locator('svg.board-surface, .workspace svg').first().focus()
    await board.keyboard.press('ControlOrMeta+z')
    await expect(tabs.nth(0)).toHaveAttribute('aria-selected', 'true')
    await expect(shapes).toHaveCount(1)

    await board.keyboard.press('ControlOrMeta+Shift+z')
    await expect(tabs.nth(0)).toHaveAttribute('aria-selected', 'true')
    await expect(shapes).toHaveCount(2)

    // Escape leaves the name as it was
    await tabs.nth(1).dblclick()
    const name = board.locator('input.page-tab-name')
    await name.fill('Dropped')
    await name.press('Escape')
    await expect(name).toHaveCount(0)
    await expect(tabs.nth(1)).not.toHaveText('Dropped')

    // a deleted page comes back on undo, and redo shows the page shown after the delete
    await tabs.nth(1).click({ button: 'right' })
    await board.locator('.page-menu').getByRole('menuitem', { name: 'Delete page' }).click()
    await expect(tabs).toHaveCount(1)
    await board.locator('svg.board-surface, .workspace svg').first().focus()
    await board.keyboard.press('ControlOrMeta+z')
    await expect(tabs).toHaveCount(2)
    await expect(tabs.nth(1)).toHaveAttribute('aria-selected', 'true')
    await board.keyboard.press('ControlOrMeta+Shift+z')
    await expect(tabs).toHaveCount(1)
    await expect(shapes).toHaveCount(2)
  } finally {
    await closeAndSaveVideo(launched, 'whiteboard-pages-undo')
  }
})

test('a page tab dropped on another takes its place', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-pages-move-'))
  const source = join(dir, 'move.board')
  await writeFile(
    source,
    JSON.stringify({
      format: 'genoffice-whiteboard',
      version: 2,
      title: 'move',
      pages: ['A', 'B', 'C', 'D'].map((name) => ({ id: name, name, shapes: [] })),
    }),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-pages-move',
    openFile: source,
  })
  try {
    const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
    const tabs = board.locator('nav.page-tabs button.page-tab[role="tab"]')
    await expect(tabs).toHaveText(['A', 'B', 'C', 'D'])
    await closeAi(board)

    await tabs.nth(0).dragTo(tabs.nth(2))
    await expect(tabs).toHaveText(['B', 'C', 'A', 'D'])
    await tabs.nth(3).dragTo(tabs.nth(0))
    await expect(tabs).toHaveText(['D', 'B', 'C', 'A'])
  } finally {
    await closeAndSaveVideo(launched, 'whiteboard-pages-move')
  }
})

test('an object links to another page, and its mark turns the board to it', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-whiteboard-pages-link-'))
  const source = join(dir, 'link.board')
  await writeFile(
    source,
    JSON.stringify({
      format: 'genoffice-whiteboard',
      version: 2,
      title: 'link',
      pages: [
        { id: 'p1', shapes: [box('a', 'rectangle', 'First')] },
        { id: 'p2', name: 'Details', shapes: [box('b', 'ellipse', 'Second')] },
      ],
    }),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'whiteboard-pages-link',
    openFile: source,
  })
  try {
    const board = await waitForPageWithUrl(launched.app, '://whiteboard/')
    const tabs = board.locator('nav.page-tabs button.page-tab[role="tab"]')
    await expect(tabs).toHaveCount(2)
    await closeAi(board)
    const mark = board.locator('[data-link="a"]')
    const panel = board.locator('.popup-link')

    await board.locator('[data-shape="a"] rect').first().click()
    await board.locator('.selection-tools button[aria-label="Link"]').click()
    const pages = panel.getByRole('button', { name: 'Go to page' })
    const choices = panel.getByRole('option')
    await pages.click()
    await expect(choices).toHaveText(['—', 'Page 1', 'Details'])
    await choices.nth(2).click()
    await expect(mark).toHaveCount(1)
    await expect(panel.getByLabel('Link address')).toHaveValue('')
    await expect
      .poll(async () => {
        await board.keyboard.press('ControlOrMeta+s')
        return JSON.parse(await readFile(source, 'utf8')).pages[0].shapes[0].link
      })
      .toBe('#page=p2')

    await mark.click()
    await expect(tabs.nth(1)).toHaveAttribute('aria-selected', 'true')
    // the panel was for the object left behind
    await expect(panel).toHaveCount(0)
    await expect(board.locator('[data-shape="b"]')).toHaveCount(1)

    // with the page gone the mark is gone too, and comes back when the delete is undone
    await tabs.nth(1).click({ button: 'right' })
    await board.locator('.page-menu').getByRole('menuitem', { name: 'Delete page' }).click()
    await expect(tabs).toHaveCount(1)
    await expect(mark).toHaveCount(0)
    // the link is still the object's, and the panel shows it as one that can be taken away
    await board.locator('[data-shape="a"] rect').first().click()
    await board.locator('.selection-tools button[aria-label="Link"]').click()
    await expect(pages).toHaveText('?')
    await pages.click()
    await expect(choices).toHaveText(['—', 'Page 1', '?'])
    await pages.click()
    await expect(panel.getByRole('button', { name: 'Open link' })).toBeDisabled()
    await board.locator('.popup-link').getByRole('button', { name: 'Close panel' }).click()
    await board.locator('svg.board-surface, .workspace svg').first().focus()
    await board.keyboard.press('ControlOrMeta+z')
    await expect(tabs).toHaveCount(2)
    await tabs.nth(0).click()
    await expect(mark).toHaveCount(1)

    // the choice of no page takes the link away
    await board.locator('[data-shape="a"] rect').first().click()
    await board.locator('.selection-tools button[aria-label="Link"]').click()
    await expect(pages).toHaveText('Details')
    await pages.click()
    await choices.first().click()
    await expect(mark).toHaveCount(0)
  } finally {
    await closeAndSaveVideo(launched, 'whiteboard-pages-link')
  }
})
