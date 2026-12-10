/**
 * Closing the shell window clears every tab's view while a Docs tab stays the
 * active one. A menu-state report the Docs renderer sends during the close
 * still reaches the main process, which must not throw on it (genoffice#3138).
 */
import { test, expect } from '@playwright/test'
import { mkdtempSync, readdirSync, realpathSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

interface MainGlobals {
  mainErrors: string[]
}

interface DocsWindow {
  desktop: { reportCommandState(state: { checked: string[]; disabled: string[] }): void }
}

test('closing the window over a saved Docs tab raises no main-process error', async () => {
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-close-docs-')))
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'shell-close-window-docs-command-state',
    settings: { defaultSaveDir: dir },
  })
  const { app, page } = launched
  try {
    await app.evaluate(({ BrowserWindow }) => {
      const g = globalThis as unknown as MainGlobals
      g.mainErrors = []
      process.on('uncaughtException', (error) => g.mainErrors.push(String(error?.stack ?? error)))
      // keeps the app alive on Linux/Windows, where closing the last window quits
      new BrowserWindow({ show: false })
    })
    await page.locator('.quick-card').first().click()
    const docs = await waitForPageWithUrl(app, '://docs/')
    const body = docs.locator('.doc-page').first()
    await expect(body).toBeVisible({ timeout: 30_000 })
    await body.click()
    await docs.keyboard.type('hello world')
    await docs.keyboard.press(process.platform === 'darwin' ? 'Meta+S' : 'Control+S')
    await expect
      .poll(() => readdirSync(dir).filter((name) => name.endsWith('.docx')).length)
      .toBe(1)

    await docs.evaluate(() => {
      const desktop = (window as unknown as DocsWindow).desktop
      setInterval(() => desktop.reportCommandState({ checked: [], disabled: [] }), 1)
    })
    await docs.waitForTimeout(200)
    await app.evaluate(({ BrowserWindow }) => {
      for (const win of BrowserWindow.getAllWindows()) {
        if (win.isVisible()) win.close()
      }
    })
    await expect
      .poll(() =>
        app.evaluate(
          ({ BrowserWindow }) => BrowserWindow.getAllWindows().filter((w) => w.isVisible()).length,
        ),
      )
      .toBe(0)
    await new Promise((resolve) => setTimeout(resolve, 1500))

    const errors = await app.evaluate(() => (globalThis as unknown as MainGlobals).mainErrors)
    expect(errors).toEqual([])
  } finally {
    await closeAndSaveVideo(launched, 'shell-close-window-docs-command-state')
  }
})
