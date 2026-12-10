import { expect, test } from '@playwright/test'
import { resolve } from 'node:path'
import { blankDrawDoc } from '../apps/draw/src/shared/doc'

test('Draw.io inserts editable LaTeX and exposes the page typesetting state', async ({ page }) => {
  const { preview } = await import('vite')
  const server = await preview({
    configFile: false,
    root: resolve(__dirname, '../apps/draw'),
    build: { outDir: 'out/renderer' },
    preview: { host: '127.0.0.1', port: 0 },
  })
  try {
    const address = server.httpServer.address()
    if (!address || typeof address === 'string') throw new Error('Draw renderer has no port')
    const snapshot = { doc: blankDrawDoc('Equation test'), language: 'en', theme: 'light' }
    await page.addInitScript((initial) => {
      Object.assign(window, {
        draw: {
          load: async () => initial,
          update: () => {},
          onTheme: () => () => {},
          onSaved: () => () => {},
          onSaveRequested: () => () => {},
        },
      })
    }, snapshot)
    await page.goto(`http://127.0.0.1:${address.port}`)
    const editor = page.frameLocator('iframe[title="draw.io canvas"]')
    await expect(editor.getByRole('button', { name: 'Insert rectangle' })).toBeEnabled()

    const insertMenu = page.getByRole('button', { name: 'Insert', exact: true })
    await insertMenu.click()
    // The old implementation toggled math on an empty canvas and opened no input.
    await page.getByRole('menuitem', { name: /^Equation/ }).click()
    const input = editor.getByRole('textbox', { name: 'LaTeX formula' })
    await expect(input).toBeVisible({ timeout: 4000 })
    const insert = editor.getByRole('button', { name: 'Insert', exact: true })
    await input.fill('\\frac{1}')
    await expect(editor.getByText('Check the LaTeX syntax.')).toBeVisible()
    await expect(insert).toBeDisabled()
    await input.fill('\\frac{1}{2}')
    await expect(editor.locator('.go-equation-preview mjx-container svg')).toBeVisible()
    await insert.click()

    const renderedFormula = editor.locator('.geDiagramContainer mjx-container svg')
    await expect(renderedFormula).toBeVisible()
    const view = page.getByRole('button', { name: 'View', exact: true })
    await view.click()
    const math = page.getByRole('menuitemcheckbox', { name: 'Mathematical typesetting' })
    await expect(math).toHaveAttribute('aria-checked', 'true')
    await math.click()
    await expect(renderedFormula).toHaveCount(0)
    await view.click()
    await expect(math).toHaveAttribute('aria-checked', 'false')
    await page.keyboard.press('Escape')

    await insertMenu.click()
    await page.getByRole('menuitem', { name: /^Equation/ }).click()
    await expect(input).toHaveValue('\\frac{1}{2}')
    await input.fill('x^2')
    await insert.click()
    await expect(editor.locator('.geDiagramContainer [data-mml-node="msup"]')).toBeVisible()
    await editor.getByRole('button', { name: 'Undo', exact: true }).click()
    await expect(renderedFormula).toHaveCount(0)
  } finally {
    await page.close()
    await new Promise<void>((done) => server.httpServer.close(() => done()))
  }
})
