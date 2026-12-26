import { test, expect, type ElectronApplication, type Page } from '@playwright/test'
import { mkdtemp, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { PDFDocument } from 'pdf-lib'
import { docxWith, para } from './docs-objects-fixture'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl, type LaunchedApp } from './helpers'
import { pressCell } from './sheets-grid'

/**
 * The Find and Replace keys while a dialog is open: nothing may happen. No find window opens
 * behind or over the dialog, the dialog and what was typed in it stay, and so does the focus.
 * Once the dialogs are closed the same key opens Find.
 *
 * Whiteboard has Find but no dialog of its own, so it has no case here.
 */

// sheets-grid asks the grid engine where a cell is; exposed only under this env var
process.env.GENOFFICE_DEBUG_HOOKS = '1'

const FIND_KEY = 'ControlOrMeta+f'
const MAC = process.platform === 'darwin'

interface Ctx {
  app: ElectronApplication
  page: Page
}

interface Case {
  name: string
  /** opens the dialog the way a user does */
  open: (ctx: Ctx) => Promise<void>
  /** the top dialog's accessible name */
  top: string | RegExp
  /** typed into the field that has the focus */
  type?: string
  /** how many dialogs are open then */
  dialogs?: number
  /** a floating window that leaves the focus in the document */
  focusStaysBehind?: boolean
}

interface Editor {
  name: string
  url: string
  /** the document to open, or the card on the home screen that makes a new one */
  file?: (dir: string) => Promise<string>
  card?: string
  ready: (page: Page) => Promise<void>
  /** the find window or bar, and its first field */
  find: string
  findField: string
  replaceKeys: string[]
  /** Find and Replace in the application menu, where an accelerator would pass the page by */
  menu?: string[][]
  /** puts the focus where the editor listens, after the dialogs are closed */
  focusDocument: (page: Page) => Promise<void>
  cases: Case[]
}

const button = (page: Page, name: string) => page.getByRole('button', { name, exact: true }).first()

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

const fromMenu =
  (...path: string[]) =>
  async ({ app }: Ctx): Promise<void> => {
    expect(await clickMenu(app, path), path.join(' > ')).toBe(true)
  }

/** the middle of a word on screen */
async function wordAt(page: Page, scope: string, word: string): Promise<{ x: number; y: number }> {
  const at = await page.evaluate(
    ([root, text]) => {
      const walker = document.createTreeWalker(document.querySelector(root!)!, NodeFilter.SHOW_TEXT)
      for (let node = walker.nextNode(); node; node = walker.nextNode()) {
        const start = node.textContent?.indexOf(text!) ?? -1
        if (start < 0) continue
        const range = document.createRange()
        range.setStart(node, start)
        range.setEnd(node, start + text!.length)
        const box = range.getBoundingClientRect()
        if (box.width) return { x: box.left + box.width / 2, y: box.top + box.height / 2 }
      }
      return null
    },
    [scope, word],
  )
  if (!at) throw new Error(`"${word}" is not on screen`)
  return at
}

async function hideFromAi(page: Page, scope: string, item: string): Promise<void> {
  // a press within 500 ms of the last one on the same spot counts as a triple click
  await page.waitForTimeout(600)
  const at = await wordAt(page, scope, '13800138000')
  await page.mouse.dblclick(at.x, at.y)
  await page.mouse.click(at.x, at.y, { button: 'right' })
  await page.locator(item).first().click()
}

let gridRow = 6
/**
 * A cell, and the moment the grid needs to take the keyboard. Never the same cell twice in a
 * row: two quick presses are a double click, which edits the cell, and Find is off while editing.
 */
async function pressGrid(page: Page): Promise<void> {
  gridRow = gridRow === 6 ? 9 : 6
  await pressCell(page, gridRow, 3)
  await page.waitForTimeout(400)
}

/** a button of PDF's Pages tab; a press on the tab that is already open would fold the ribbon */
async function pdfPages(page: Page, name: string): Promise<void> {
  if (!(await button(page, name).isVisible()))
    await page.getByText('Pages', { exact: true }).first().click()
  await button(page, name).click()
}

async function pickPicture(page: Page, tool: string): Promise<void> {
  await page.locator('.rb-view', { hasText: 'Preview' }).click()
  await expect(async () => {
    await page.frameLocator('.preview-frame').locator('img').click({ timeout: 2_000 })
    await page.locator(`.hx-float-btn[aria-label="${tool}"]`).click({ timeout: 2_000 })
  }).toPass({ timeout: 15_000 })
  // once the picture is in, the dialog moves the focus from Cancel to its own control
  await expect(page.locator('.gs-imgdlg-btn.primary')).toBeEnabled()
  await expect(page.locator('.gs-imgdlg-btn').first()).not.toBeFocused()
}

/** a drawn picture, so that the crop and cutout dialogs have pixels to work on */
const PICTURE =
  'data:image/svg+xml;base64,' +
  Buffer.from(
    '<svg xmlns="http://www.w3.org/2000/svg" width="320" height="200"><rect width="320" height="200" fill="#eee"/><circle cx="160" cy="100" r="60" fill="#c53"/></svg>',
  ).toString('base64')

const EDITORS: Editor[] = [
  {
    name: 'Docs',
    url: '://docs/',
    file: async (dir) => {
      const path = join(dir, 'letter.docx')
      await writeFile(
        path,
        await docxWith(para('Phone: 13800138000') + para('A plain paragraph of the letter')),
      )
      return path
    },
    ready: async (page) => {
      await expect(
        page.locator('.doc-page p', { hasText: 'A plain paragraph' }).first(),
      ).toBeVisible({ timeout: 30_000 })
      // the document takes the focus once more when its spelling is first checked
      await page.waitForTimeout(1_500)
    },
    find: '.find-panel',
    findField: '.find-panel input',
    // Go To is a tab of the same window
    replaceKeys: MAC ? ['Control+h', 'Meta+Shift+h', 'Meta+Alt+g'] : ['Control+h', 'Control+g'],
    menu: [
      ['Edit', 'Find', 'Find…'],
      ['Edit', 'Find', 'Replace…'],
      ['Edit', 'Find', 'Go To…'],
    ],
    focusDocument: (page) =>
      page.locator('.doc-page p', { hasText: 'A plain paragraph' }).first().click(),
    cases: [
      {
        name: 'Font, a tab focused',
        open: ({ page }) => page.keyboard.press('ControlOrMeta+d'),
        top: 'Font',
      },
      {
        name: 'Paragraph from the menu',
        open: fromMenu('Format', 'Paragraph…'),
        top: 'Paragraph',
      },
      {
        name: 'Link, text field',
        open: ({ page }) => page.keyboard.press('ControlOrMeta+k'),
        top: 'Insert Hyperlink',
        type: 'https://example.com',
      },
      {
        name: 'Bookmark from the menu, text field',
        open: fromMenu('Insert', 'Bookmark…'),
        top: 'Bookmark',
        type: 'Zeta',
      },
      {
        name: 'Print',
        open: fromMenu('File', 'Print…'),
        top: 'Print',
      },
      {
        name: 'Hide the selection from AI, text field',
        open: ({ page }) =>
          hideFromAi(
            page,
            '.doc-page[contenteditable="true"]',
            '.ctx-menu .ctx-item:has-text("Hide the selection from AI")',
          ),
        top: /Hide the selection/,
        type: 'client phone',
      },
    ],
  },
  {
    name: 'Sheets',
    url: '://sheets/',
    card: 'AI Sheets',
    ready: async (page) => {
      await page.waitForFunction(() => document.body.textContent?.includes('Sheet1'), null, {
        timeout: 30_000,
      })
      await page.waitForTimeout(1_500)
    },
    find: '.find-replace-panel:not(.spelling-dlg)',
    findField: '.find-replace-panel input',
    replaceKeys: MAC ? ['Control+h', 'Meta+Shift+h'] : ['Control+h'],
    focusDocument: pressGrid,
    cases: [
      {
        name: 'Format Cells, a tab focused',
        open: ({ page }) => page.keyboard.press('ControlOrMeta+1'),
        top: 'Format Cells',
      },
      {
        name: 'Go To, text field',
        open: ({ page }) => page.keyboard.press('Control+g'),
        top: 'Go To',
        type: 'B7',
      },
      {
        name: 'Goal Seek from the ribbon, text field',
        open: async ({ page }) => {
          await button(page, 'Data').click()
          await page.getByRole('button', { name: 'What-If Analysis' }).first().click()
          await page.getByText('Goal Seek', { exact: false }).last().click()
          await page.getByRole('dialog', { name: 'Goal Seek' }).locator('input').first().click()
          await page.keyboard.press('ControlOrMeta+a')
        },
        top: 'Goal Seek',
        type: 'D9',
      },
      {
        name: 'Function Arguments, a window without a mask',
        open: async ({ page }) => {
          await page.keyboard.press('Shift+F3')
          const insert = page.locator('.insert-function-dialog')
          await insert.locator('input').first().fill('SUM')
          await insert
            .locator('.fn-row')
            .filter({ has: page.locator('strong', { hasText: /^SUM$/ }) })
            .first()
            .click()
          await insert.locator('.modal-actions .primary').click()
          await page.locator('#fn-arg-0').click()
        },
        top: 'Function Arguments',
        type: 'A1:A3',
      },
      {
        name: 'Spelling, the focus still in the grid',
        open: async ({ page }) => {
          await button(page, 'Review').click()
          await page.getByRole('button', { name: 'Spelling' }).first().click()
          await expect(page.locator('.spelling-dlg')).toBeVisible()
          await pressGrid(page)
        },
        top: 'Spelling',
        focusStaysBehind: true,
      },
      {
        name: 'Page Setup over Print',
        open: async ({ app, page }) => {
          await fromMenu('File', 'Print…')({ app, page })
          const print = page.getByRole('dialog', { name: 'Print', exact: true })
          await print.getByRole('button', { name: /^Page Setup/ }).click()
        },
        top: /./,
        dialogs: 2,
      },
    ],
  },
  {
    name: 'Slides',
    url: '://slides/',
    card: 'AI Slides',
    ready: async (page) => {
      await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
      await page.waitForTimeout(800)
    },
    find: '.find-panel',
    findField: '.find-panel input',
    // Replace has no key in the page: only the menu carries one
    replaceKeys: [],
    menu: [
      ['Edit', 'Find', 'Find…'],
      ['Edit', 'Find', 'Replace…'],
    ],
    focusDocument: (page) =>
      page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur()),
    cases: [
      {
        name: 'Zoom from the menu, a radio button focused',
        open: fromMenu('View', 'Zoom', 'Zoom…'),
        top: 'Zoom',
      },
      {
        name: 'Insert Table, number field',
        open: async (ctx) => {
          await fromMenu('Insert', 'Table…')(ctx)
          await ctx.page.locator('.modal input').first().click()
          await ctx.page.keyboard.press('ControlOrMeta+a')
        },
        top: /Table/,
        type: '7',
      },
      {
        name: 'Header and Footer from the menu',
        open: fromMenu('Insert', 'Header and Footer…'),
        top: /Header/,
      },
      {
        name: 'Replace Fonts from the menu',
        open: fromMenu('Format', 'Replace Fonts…'),
        top: /Replace Font/,
      },
      {
        name: 'Exceptions over AutoCorrect, text field',
        open: async (ctx) => {
          await fromMenu('Tools', 'AutoCorrect Options…')(ctx)
          await ctx.page.getByRole('button', { name: /^Exceptions/ }).click()
          await ctx.page.locator('input[name="ac-exception"]').click()
        },
        top: /Exceptions/,
        type: 'approx',
        dialogs: 2,
      },
    ],
  },
  {
    name: 'PDF',
    url: '://pdf/',
    file: async (dir) => {
      const doc = await PDFDocument.create()
      for (let i = 0; i < 3; i++) doc.addPage([400, 600])
      const path = join(dir, 'three.pdf')
      await writeFile(path, await doc.save({ useObjectStreams: false }))
      return path
    },
    ready: async (page) => {
      await expect(page.locator('.pdf-thumb')).toHaveCount(3)
    },
    find: '.pdf-search-input',
    findField: '.pdf-search-input',
    // PDF has no Replace
    replaceKeys: [],
    focusDocument: (page) =>
      page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur()),
    cases: [
      {
        name: 'Extract page, text field',
        open: async ({ page }) => {
          await pdfPages(page, 'Extract page')
          await page.locator('.modal input').first().click()
          await page.keyboard.press('ControlOrMeta+a')
        },
        top: /Extract/,
        type: '2-3',
      },
      {
        name: 'Page size from the ribbon, a button focused',
        open: async ({ page }) => {
          await pdfPages(page, 'Page size')
        },
        top: 'Page size',
      },
      {
        name: 'Bates numbering, text field',
        open: async ({ page }) => {
          await pdfPages(page, 'Bates')
          await page.getByLabel('Prefix', { exact: true }).click()
        },
        top: 'Bates numbering',
        type: 'ABC',
      },
      {
        name: 'Merge pages from the ribbon',
        open: async ({ page }) => {
          await pdfPages(page, 'Merge pages')
        },
        top: 'Merge pages',
      },
      {
        name: 'Page Setup over Print',
        open: async ({ page }) => {
          await page.keyboard.press('ControlOrMeta+p')
          await page.getByRole('button', { name: /^Page Setup/ }).click()
        },
        top: /Page Setup/,
        dialogs: 2,
      },
    ],
  },
  {
    name: 'Markdown',
    url: '://markdown/',
    file: async (dir) => {
      const path = join(dir, 'note.md')
      await writeFile(path, '# Notes\n\nPhone: 13800138000\n\nA plain paragraph.\n')
      return path
    },
    ready: async (page) => {
      await expect(page.locator('.doc-editor')).toContainText('plain paragraph')
      await page.waitForTimeout(500)
    },
    find: '.find-panel',
    findField: '.find-panel input',
    replaceKeys: ['Control+h'],
    focusDocument: (page) => page.locator('.doc-editor p').last().click(),
    cases: [
      {
        name: 'Link, text field',
        open: ({ page }) => page.keyboard.press('ControlOrMeta+k'),
        top: 'Link',
        type: 'https://example.com',
      },
      {
        name: 'Image host settings from the ribbon, a list button focused',
        open: ({ page }) => button(page, 'Image host settings').click(),
        top: 'Image host settings',
      },
      {
        name: 'Image host settings, text field',
        open: async ({ page }) => {
          await button(page, 'Image host settings').click()
          await page.locator('.image-host-dialog input').first().click()
        },
        top: 'Image host settings',
        type: 'https://host.example',
      },
      {
        name: 'Hide the selection from AI, text field',
        open: async ({ page }) => {
          const toggle = page.getByLabel('Right-click a selection to hide it from the model')
          if (!(await toggle.getAttribute('class'))?.includes('active')) await toggle.click()
          await hideFromAi(page, '.doc-editor', '.redact-menu-item')
        },
        top: /Hide the selection/,
        type: 'client phone',
      },
      {
        name: 'Graph view, which fills the window',
        open: async ({ page }) => {
          await button(page, 'Graph view').click()
          await page.locator('.graph-close').focus()
        },
        top: /Graph/,
      },
    ],
  },
  {
    // HTML has these three dialogs and no more
    name: 'HTML',
    url: '://html/',
    file: async (dir) => {
      const path = join(dir, 'page.html')
      await writeFile(
        path,
        `<!doctype html><html><head><title>t</title></head><body>\n<p>Call 13800138000 now</p>\n<img src="${PICTURE}" width="320" height="200">\n</body></html>\n`,
      )
      return path
    },
    ready: async (page) => {
      await expect(page.frameLocator('.preview-frame').locator('img')).toBeVisible()
      await page.waitForTimeout(500)
    },
    find: '.find-panel',
    findField: '.find-panel input',
    replaceKeys: ['Control+h'],
    // the preview keeps the key to itself when it has the focus
    focusDocument: (page) =>
      page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur()),
    cases: [
      {
        name: 'Crop, a button focused',
        open: ({ page }) => pickPicture(page, 'Crop'),
        top: 'Crop',
      },
      {
        name: 'Remove Background, the slider focused',
        open: ({ page }) => pickPicture(page, 'Remove Background'),
        top: 'Remove Background',
      },
      {
        name: 'Hide the selection from AI, text field',
        open: async ({ page }) => {
          await page.locator('.rb-view', { hasText: 'Source' }).click()
          await hideFromAi(page, '.cm-content', '.source-ctx-item')
        },
        top: /Hide the selection/,
        type: 'client phone',
      },
    ],
  },
]

/** What must not change: the open dialogs, what their fields hold, and where the focus is. */
const snapshot = (page: Page) =>
  page.evaluate(() => {
    const name = (dialog: Element): string => {
      const by = dialog.getAttribute('aria-labelledby')
      const title = by
        ? document.getElementById(by)?.textContent
        : dialog.getAttribute('aria-label')
      return (title ?? dialog.querySelector('h2')?.textContent ?? '').trim()
    }
    const dialogs = [...document.querySelectorAll('[role="dialog"]')].filter((dialog) => {
      const box = dialog.getBoundingClientRect()
      return box.width > 0 && dialog.checkVisibility({ visibilityProperty: true })
    })
    const holder = document.activeElement?.closest('[role="dialog"]')
    return {
      dialogs: dialogs.map((dialog) => ({
        name: name(dialog),
        values: [...dialog.querySelectorAll('input, textarea, select')].map((field) =>
          field instanceof HTMLInputElement && /checkbox|radio/.test(field.type)
            ? String(field.checked)
            : (field as HTMLInputElement).value,
        ),
      })),
      focusIn: holder ? name(holder) : 'document',
      sameFocus: document.activeElement?.hasAttribute('data-find-key-focus') ?? false,
    }
  })

const markFocus = (page: Page) =>
  page.evaluate(() => {
    document
      .querySelectorAll('[data-find-key-focus]')
      .forEach((element) => element.removeAttribute('data-find-key-focus'))
    document.activeElement?.setAttribute('data-find-key-focus', '')
  })

async function closeAll(page: Page): Promise<void> {
  await expect(async () => {
    const open = page.locator(
      '[role="dialog"]:visible, .find-panel:visible, .pdf-search-input:visible',
    )
    if ((await open.count()) > 0) {
      const top = open.last()
      const cross = top.locator('.fr-close, .find-close').first()
      if (await cross.isVisible()) await cross.click({ timeout: 1_000 })
      else {
        const field = top.locator('input, button').first()
        await ((await field.count()) > 0 ? field : top).focus({ timeout: 1_000 })
        await page.keyboard.press('Escape')
      }
      await page.waitForTimeout(150)
    }
    expect(await open.count()).toBe(0)
  }).toPass({ timeout: 15_000 })
}

for (const editor of EDITORS) {
  test.describe(editor.name, () => {
    let launched: LaunchedApp
    let page: Page

    test.beforeAll(async () => {
      test.setTimeout(120_000)
      const dir = await mkdtemp(join(tmpdir(), 'genoffice-find-key-'))
      launched = await launchShell({
        onboardingSeen: true,
        settings: { lang: 'en', defaultSaveDir: dir },
        videoDir: 'dialogs-find-key',
        openFile: await editor.file?.(dir),
      })
      // nothing may reach a printer from the print dialogs
      await launched.app.evaluate(({ app, ipcMain }, documents) => {
        app.setPath('documents', documents)
        for (const channel of [
          'docs:print',
          'pdf:print',
          'pdf:print-file',
          'pdf:print-imposed',
          'docs:print-pdf-buffer',
        ]) {
          ipcMain.removeHandler(channel)
          ipcMain.handle(channel, () => ({ ok: false, canceled: true }))
        }
      }, dir)
      if (editor.card)
        await launched.page.locator('.quick-card', { hasText: editor.card }).first().click()
      page = await waitForPageWithUrl(launched.app, editor.url)
      await editor.ready(page)
    })

    test.afterAll(async () => {
      if (launched) await closeAndSaveVideo(launched, `dialogs-find-key-${editor.name}`)
    })

    test.afterEach(() => closeAll(page))

    const findOpens = async (): Promise<void> => {
      await editor.focusDocument(page)
      await page.keyboard.press(FIND_KEY)
      await expect(page.locator(editor.find)).toHaveCount(1)
      await expect(page.locator(editor.findField).first()).toBeFocused()
    }

    for (const item of editor.cases) {
      test(`${item.name}: the find keys do nothing`, async () => {
        await editor.focusDocument(page)
        await item.open({ app: launched.app, page })
        const count = item.dialogs ?? 1
        await expect.poll(async () => (await snapshot(page)).dialogs.length).toBe(count)
        if (!item.focusStaysBehind)
          await expect
            .poll(async () => (await snapshot(page)).focusIn, { message: 'focus in the dialog' })
            .toMatch(item.top)
        if (item.type) await page.keyboard.type(item.type)
        // a print preview goes on filling its page counter after the dialog is up
        await expect(async () => {
          const first = await snapshot(page)
          await page.waitForTimeout(700)
          expect(await snapshot(page)).toEqual(first)
        }).toPass({ timeout: 20_000 })
        await markFocus(page)
        const before = await snapshot(page)
        const top = before.dialogs.find((dialog) =>
          typeof item.top === 'string' ? dialog.name === item.top : item.top.test(dialog.name),
        )
        expect(top, JSON.stringify(before)).toBeDefined()
        if (item.type)
          expect(before.dialogs.flatMap((dialog) => dialog.values)).toContain(item.type)

        const unchanged = async (what: string): Promise<void> => {
          // Find opens a frame or two after the key where it opens at all
          await page.waitForTimeout(400)
          expect(await page.locator(editor.find).count(), `${what}: find windows`).toBe(0)
          expect(await snapshot(page), what).toEqual(before)
        }
        for (const key of [FIND_KEY, ...editor.replaceKeys]) {
          await page.keyboard.press(key)
          await unchanged(key)
        }
        for (const path of editor.menu ?? []) {
          await clickMenu(launched.app, path)
          await unchanged(`menu ${path.join(' > ')}`)
        }

        await closeAll(page)
        await findOpens()
      })
    }

    test('Find itself stays, once, with its field focused', async () => {
      await findOpens()
      await page.keyboard.type('needle')
      for (const key of [FIND_KEY, FIND_KEY]) {
        await page.keyboard.press(key)
        await page.waitForTimeout(400)
        await expect(page.locator(editor.find)).toHaveCount(1)
        await expect(page.locator(editor.findField).first()).toBeFocused()
        await expect(page.locator(editor.findField).first()).toHaveValue('needle')
      }
    })
  })
}

test('only Docs and Slides have Find in the application menu', async () => {
  test.setTimeout(240_000)
  for (const editor of EDITORS) {
    const dir = await mkdtemp(join(tmpdir(), 'genoffice-find-menu-'))
    const launched = await launchShell({
      onboardingSeen: true,
      settings: { lang: 'en', defaultSaveDir: dir },
      videoDir: 'dialogs-find-menu',
      openFile: await editor.file?.(dir),
    })
    try {
      await launched.app.evaluate(({ app }, documents) => app.setPath('documents', documents), dir)
      if (editor.card)
        await launched.page.locator('.quick-card', { hasText: editor.card }).first().click()
      await editor.ready(await waitForPageWithUrl(launched.app, editor.url))
      const keys = await launched.app.evaluate(({ Menu }) => {
        const found: string[] = []
        const walk = (items: Electron.MenuItem[]): void => {
          for (const item of items) {
            if (item.submenu) walk(item.submenu.items)
            else if (/^(CmdOrCtrl|Cmd|Command|Ctrl|Control)\+F$/i.test(String(item.accelerator)))
              found.push(item.label)
          }
        }
        walk(Menu.getApplicationMenu()?.items ?? [])
        return found
      })
      // on Windows and Linux Slides leaves the key to the page as well
      const inMenu = editor.name === 'Docs' || (editor.menu && MAC)
      expect(keys, editor.name).toEqual(inMenu ? ['Find…'] : [])
    } finally {
      await closeAndSaveVideo(launched, `dialogs-find-menu-${editor.name}`)
    }
  }
})
