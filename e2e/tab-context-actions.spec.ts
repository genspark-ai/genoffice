import { test, expect, type Locator, type Page } from '@playwright/test'
import { mkdir, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { basename, join } from 'node:path'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'
import type { TabsApi } from '../apps/shell/src/shared/tabs-api'
import type { HtmlApi } from '../apps/html/src/shared/ipc'

test('tab context menu saves current edits from a background tab, and the tab shows the whole file name', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-tab-context-'))
  const source = join(dir, 'notes.md')
  const target = join(dir, 'notes-copy.md')
  await writeFile(source, '# Context menu\n\nOriginal paragraph.\n')
  const launched = await launchShell({
    onboardingSeen: true,
    openFile: source,
    videoDir: 'tab-context-actions',
  })
  const { app } = launched
  try {
    const home = await waitForPageWithUrl(app, 'shell/out')
    const editor = await waitForPageWithUrl(app, '://markdown/')
    await expect(editor.locator('.doc-editor h1')).toHaveText('Context menu')
    const content = editor.locator('[contenteditable="true"]').first()
    await content.click()
    await content.press('ControlOrMeta+End')
    await content.press('Enter')
    await content.pressSequentially('Unsaved context-menu edit.')

    // The tab shows the whole file name and has no tooltip of its own: what a
    // tab cannot show is on its hover card (the last test of this file)
    const tabItem = home.locator('.tab-bar .tab-item:not(.tab-home)').first()
    await expect(tabItem.locator('.tab-title')).toHaveText('notes.md')
    await expect(tabItem).not.toHaveAttribute('title')

    const tabId = await home.evaluate(async () => {
      const api = (window as unknown as { aiOfficeTabs: TabsApi }).aiOfficeTabs
      const tab = (await api.list()).find((item) => item.kind === 'markdown')!
      await api.activate('home')
      return tab.id
    })

    await app.evaluate(({ Menu, dialog }, path) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: path })
      Menu.prototype.popup = function () {
        ;(globalThis as typeof globalThis & { __tabContextMenu?: Electron.Menu }).__tabContextMenu =
          this
      }
    }, target)

    await home.evaluate(
      (id) => (window as unknown as { aiOfficeTabs: TabsApi }).aiOfficeTabs.showTabMenu(id, 20, 20),
      tabId,
    )

    const entries = await app.evaluate(() => {
      const menu = (globalThis as typeof globalThis & { __tabContextMenu?: Electron.Menu })
        .__tabContextMenu!
      return menu.items
        .filter((item) => item.type !== 'separator' && item.enabled)
        .map((item) => item.label)
    })
    expect(entries).toEqual(
      expect.arrayContaining([
        'Save',
        'Save As…',
        'Print…',
        'Rename',
        'Copy path',
        'Copy file name',
      ]),
    )

    await app.evaluate(({ BrowserWindow }) => {
      const menu = (globalThis as typeof globalThis & { __tabContextMenu?: Electron.Menu })
        .__tabContextMenu!
      const saveAs = menu.getMenuItemById('saveAs')!
      saveAs.click(undefined as never, BrowserWindow.getFocusedWindow()!, undefined as never)
    })

    await expect
      .poll(() => readFile(target, 'utf8').catch(() => ''))
      .toContain('Unsaved context-menu edit.')

    const active = await home.evaluate(async () =>
      (await (window as unknown as { aiOfficeTabs: TabsApi }).aiOfficeTabs.list()).find(
        (item) => item.active,
      ),
    )
    expect(active?.id).toBe(tabId)
    expect(active?.filePath).toBe(target)
  } finally {
    await closeAndSaveVideo(launched, 'tab-context-actions')
    await rm(dir, { recursive: true, force: true })
  }
})

test('Present tab has no enabled Save, Save As or Print commands', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-tab-present-'))
  const source = join(dir, 'preview.html')
  await writeFile(source, '<!doctype html><html><body><h1>Present preview</h1></body></html>')
  const launched = await launchShell({
    onboardingSeen: true,
    openFile: source,
    videoDir: 'tab-present-menu',
  })
  try {
    const home = await waitForPageWithUrl(launched.app, 'shell/out')
    const editor = await waitForPageWithUrl(launched.app, '://html/')
    await editor.evaluate(() =>
      (window as unknown as { htmlApi: HtmlApi }).htmlApi.presentInNewTab('Preview'),
    )
    await expect
      .poll(async () =>
        home.evaluate(
          async () =>
            (await (window as unknown as { aiOfficeTabs: TabsApi }).aiOfficeTabs.list()).filter(
              (tab) => tab.kind === 'html',
            ).length,
        ),
      )
      .toBe(2)
    const previewId = await home.evaluate(
      async () =>
        (await (window as unknown as { aiOfficeTabs: TabsApi }).aiOfficeTabs.list()).find(
          (tab) => tab.active && tab.kind === 'html',
        )!.id,
    )
    await launched.app.evaluate(({ Menu }) => {
      Menu.prototype.popup = function () {
        ;(globalThis as typeof globalThis & { __tabContextMenu?: Electron.Menu }).__tabContextMenu =
          this
      }
    })
    await home.evaluate(
      (id) => (window as unknown as { aiOfficeTabs: TabsApi }).aiOfficeTabs.showTabMenu(id, 20, 20),
      previewId,
    )
    const commands = await launched.app.evaluate(() => {
      const menu = (globalThis as typeof globalThis & { __tabContextMenu?: Electron.Menu })
        .__tabContextMenu!
      return ['save', 'saveAs', 'print', 'close'].map((id) => ({
        id,
        enabled: menu.getMenuItemById(id)!.enabled,
      }))
    })
    expect(commands).toEqual([
      { id: 'save', enabled: false },
      { id: 'saveAs', enabled: false },
      { id: 'print', enabled: false },
      { id: 'close', enabled: true },
    ])
  } finally {
    await closeAndSaveVideo(launched, 'tab-present-menu')
    await rm(dir, { recursive: true, force: true })
  }
})

/** the tab of a file, whatever part of its name the strip has room for */
const tabOfFile = async (page: Page, path: string): Promise<Locator> => {
  const id = await page.evaluate(async (filePath) => {
    const api = (window as unknown as { aiOfficeTabs: TabsApi }).aiOfficeTabs
    return (await api.list()).find((tab) => tab.filePath === filePath)!.id
  }, path)
  return page.locator(`.tab-item[data-tab-id="${id}"]`)
}

/** bring the pointer in from outside the strip and let it rest on a tab */
const restOn = async (page: Page, tab: Locator): Promise<void> => {
  const box = (await tab.boundingBox())!
  await page.mouse.move(box.x + box.width / 2, box.y + 300)
  await page.mouse.move(box.x + box.width / 2 - 4, box.y + box.height / 2)
  await page.mouse.move(box.x + box.width / 2, box.y + box.height / 2)
}

test('hover card has the whole name of a tab, and the folder only for same-named files', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-tab-card-'))
  const longName = 'Quarterly product plan and roadmap review minutes, final draft.md'
  const long = join(dir, longName)
  const first = join(dir, 'notes.md')
  const second = join(dir, 'archive', 'notes.md')
  await mkdir(join(dir, 'archive'))
  for (const path of [long, first, second]) await writeFile(path, '# Hover card\n')
  const launched = await launchShell({
    onboardingSeen: true,
    openFile: long,
    videoDir: 'tab-hover-card',
  })
  const { app } = launched
  try {
    const home = await waitForPageWithUrl(app, 'shell/out/renderer/index.html')
    const docTabs = home.locator('.tab-bar .tab-item:not(.tab-home)')
    await expect(docTabs).toHaveCount(1)
    // A card is shown only over the window in use. Under a test runner the
    // window may be neither on screen nor focused, so it is told that it is.
    await app.evaluate(({ BrowserWindow }) => {
      for (const win of BrowserWindow.getAllWindows()) {
        if (win.getParentWindow()) continue
        win.isVisible = () => true
        win.isFocused = () => true
        win.isMinimized = () => false
      }
    })

    // a name too long for its tab is cut on the strip, at a whole character
    const longTab = await tabOfFile(home, long)
    const cut = (await longTab.locator('.tab-title').textContent()) ?? ''
    expect(cut).not.toBe(longName)
    expect(cut.endsWith('…')).toBe(true)
    expect(longName.startsWith(cut.slice(0, -1))).toBe(true)
    await expect(longTab).not.toHaveAttribute('title')

    // the card has all of it, and no folder: no other tab has this name
    await restOn(home, longTab)
    const card = await waitForPageWithUrl(app, 'tab-card.html')
    const cardName = card.locator('.tab-card-title')
    const cardFolder = card.locator('.tab-card-folder')
    await expect(cardName).toHaveText(longName)
    await expect(cardFolder).toHaveJSProperty('hidden', true)

    // two files of one name: each card says which folder its file is in
    for (const path of [first, second])
      await home.evaluate((p) => window.aiOffice.openPath(p), path)
    await expect(docTabs).toHaveCount(3)
    await restOn(home, await tabOfFile(home, first))
    await expect(cardName).toHaveText('notes.md')
    await expect(cardFolder).toHaveJSProperty('hidden', false)
    await expect(card.locator('.tab-card-folder-name')).toHaveText(basename(dir))
    await restOn(home, await tabOfFile(home, second))
    await expect(card.locator('.tab-card-folder-name')).toHaveText('archive')
    await expect(cardName).toHaveText('notes.md')

    // and the one that shares its name with nothing still has none
    await restOn(home, longTab)
    await expect(cardName).toHaveText(longName)
    await expect(cardFolder).toHaveJSProperty('hidden', true)
  } finally {
    await closeAndSaveVideo(launched, 'tab-hover-card')
    await rm(dir, { recursive: true, force: true })
  }
})
