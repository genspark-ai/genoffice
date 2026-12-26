import { test, expect } from '@playwright/test'
import { copyFile, mkdtemp, readFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import JSZip from 'jszip'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl, screenshotPath } from './helpers'

const FIXTURE = resolve(__dirname, '../apps/sheets/fixtures/generated/compatibility-basic.xlsx')

async function pageMargins(archive: string): Promise<string> {
  const zip = await JSZip.loadAsync(await readFile(archive))
  const xml = (await zip.file('xl/worksheets/sheet1.xml')?.async('string')) ?? ''
  return /<pageMargins\b[^>]*>/.exec(xml)?.[0] ?? ''
}

test.describe('sheets: Custom Margins', () => {
  test('typed margins and header/footer distances are saved and shown again', async () => {
    test.setTimeout(120_000)
    const scratch = await mkdtemp(join(tmpdir(), 'genoffice-custom-margins-'))
    const workbook = join(scratch, 'margins.xlsx')
    await copyFile(FIXTURE, workbook)
    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'sheets-custom-margins',
      openFile: workbook,
      settings: { measurementUnit: 'in' },
    })
    try {
      const sheets = await waitForPageWithUrl(launched.app, '://sheets/')
      await sheets.getByRole('button', { name: 'Page Layout' }).click()

      const openDialog = async (): Promise<void> => {
        await sheets.locator('button[aria-label="Margins"]').click()
        await sheets.getByRole('listbox').getByText('Custom Margins…').click()
        await expect(sheets.getByRole('dialog', { name: 'Margins' })).toBeVisible()
      }
      const field = (edge: string) => sheets.locator(`input[data-margin-edge="${edge}"]`)

      await openDialog()
      await sheets.screenshot({ path: screenshotPath('sheets-custom-margins-dialog') })
      const typed = {
        top: '1.5',
        header: '0.6',
        left: '1.25',
        right: '0.4',
        bottom: '2',
        footer: '0.8',
      }
      // The workbook goes on mounting behind the dialog and must not take the focus for its
      // cells: a margin typed meanwhile, as fast as a person types, stays in its field.
      await field('left').click()
      await sheets.keyboard.press('ControlOrMeta+a')
      await sheets.keyboard.type('1.2345678901234', { delay: 100 })
      await expect(field('left')).toHaveValue('1.2345678901234')
      for (const [edge, value] of Object.entries(typed)) await field(edge).fill(value)
      await sheets
        .getByRole('dialog', { name: 'Margins' })
        .getByRole('button', { name: 'OK' })
        .click()
      await expect(sheets.getByRole('dialog', { name: 'Margins' })).toBeHidden()

      await openDialog()
      for (const [edge, value] of Object.entries(typed))
        await expect(field(edge)).toHaveValue(value)
      await field('top').fill('9')
      await sheets
        .getByRole('dialog', { name: 'Margins' })
        .getByRole('button', { name: 'OK' })
        .click()
      await expect(sheets.getByRole('alert')).toBeVisible()
      await sheets.keyboard.press('Escape')

      await launched.app.evaluate(({ webContents }) => {
        const wc = webContents.getAllWebContents().find((w) => w.getURL().includes('://sheets/'))
        wc?.send('menu:action', 'save')
      })
      await expect(async () => {
        const margins = await pageMargins(workbook)
        for (const [edge, value] of Object.entries(typed)) {
          expect(margins).toContain(`${edge}="${value}"`)
        }
      }).toPass({ timeout: 20_000 })
    } finally {
      await closeAndSaveVideo(launched, 'sheets-custom-margins')
    }
  })
})
