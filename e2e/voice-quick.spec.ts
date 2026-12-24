import { test, expect, type Page } from '@playwright/test'
import { mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { PDFDocument } from 'pdf-lib'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl, type LaunchedApp } from './helpers'

/**
 * Plain spoken commands run without the model: none is set up here, so a command
 * that reached one would end in an error instead of moving the document.
 */

const DOC = resolve(__dirname, 'assets/justify-pagegap-fr.docx')
const NEXT_PAGE = '下一页。' // public-hygiene: fixture
const TO_TOP = '回到顶部' // public-hygiene: fixture
const BOLD_NEXT_TITLE = '下一页的标题加粗' // public-hygiene: fixture
const UNDO = '撤销' // public-hygiene: fixture
const BOOK = resolve(__dirname, '../apps/sheets/fixtures/generated/compatibility-basic.xlsx')

interface Logged {
  kind: string
  said: string
  quick?: boolean
  error?: string
  reply: string
  timing?: { firstAction?: number }
}

/** Voice control on, without the account of whoever runs the tests. */
async function signedOut(): Promise<Record<string, string>> {
  const auth = await mkdtemp(join(tmpdir(), 'genoffice-voice-auth-'))
  return {
    GENOFFICE_VOICE_CONTROL: '1',
    GENOFFICE_AUTH_DIR: auth,
    GSK_API_KEY: '',
    GENOFFICE_DEBUG_HOOKS: '1',
  }
}

async function logged(launched: LaunchedApp): Promise<Logged[]> {
  const text = await readFile(join(launched.userDataDir, 'voice-log.jsonl'), 'utf8').catch(() => '')
  return text
    .split('\n')
    .filter(Boolean)
    .map((line) => JSON.parse(line) as Logged)
    .filter((entry) => entry.kind === 'command')
}

async function command(launched: LaunchedApp, voice: Page, text: string): Promise<Logged> {
  const before = (await logged(launched)).length
  await launched.app.evaluate(({ app, BrowserWindow }) => {
    const main = BrowserWindow.getAllWindows().find(
      (w) => !w.webContents.getURL().includes('voice.html'),
    )
    // another application's window in front leaves the command to the model
    main?.moveTop()
    app.focus({ steal: true })
  })
  await voice.locator('#text').fill(text)
  await voice.locator('#text').press('Enter')
  await expect
    .poll(async () => (await logged(launched)).length, { timeout: 30_000 })
    .toBe(before + 1)
  const entry = (await logged(launched)).at(-1)!
  return entry
}

test.describe('voice commands that need no model', () => {
  test('a PDF turns its pages', async () => {
    test.setTimeout(120_000)
    const dir = await mkdtemp(join(tmpdir(), 'genoffice-voice-pdf-'))
    const pdfPath = join(dir, 'five.pdf')
    const doc = await PDFDocument.create()
    for (let n = 0; n < 5; n++) doc.addPage([400, 600])
    await writeFile(pdfPath, await doc.save())
    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'voice-quick-pdf',
      openFile: pdfPath,
      env: await signedOut(),
    })
    try {
      const page = await waitForPageWithUrl(launched.app, '://pdf/')
      await expect(page.locator('.pdf-thumb')).toHaveCount(5)
      const voice = await waitForPageWithUrl(launched.app, 'voice.html')
      expect(await command(launched, voice, NEXT_PAGE)).toMatchObject({
        quick: true,
        reply: 'Showing page 2 of 5',
      })
      expect(await command(launched, voice, 'Go to page 4.')).toMatchObject({
        quick: true,
        reply: 'Showing page 4 of 5',
      })
      expect(await command(launched, voice, TO_TOP)).toMatchObject({
        quick: true,
        reply: 'Showing page 1 of 5',
      })
      expect((await command(launched, voice, BOLD_NEXT_TITLE)).quick).toBeUndefined()
    } finally {
      await closeAndSaveVideo(launched, 'voice-quick-pdf')
    }
  })

  test('notes kept in mind do not hold up a page turn, and the home page is one command', async () => {
    test.setTimeout(120_000)
    const dir = await mkdtemp(join(tmpdir(), 'genoffice-voice-pdf-'))
    const pdfPath = join(dir, 'five.pdf')
    const doc = await PDFDocument.create()
    for (let n = 0; n < 5; n++) doc.addPage([400, 600])
    await writeFile(pdfPath, await doc.save())
    const userDataDir = await mkdtemp(join(tmpdir(), 'genoffice-e2e-'))
    await writeFile(
      join(userDataDir, 'voice-preferences.json'),
      JSON.stringify({ notes: 'Call me Lin.' }),
    )
    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'voice-quick-notes',
      openFile: pdfPath,
      userDataDir,
      env: await signedOut(),
    })
    try {
      const page = await waitForPageWithUrl(launched.app, '://pdf/')
      await expect(page.locator('.pdf-thumb')).toHaveCount(5)
      const voice = await waitForPageWithUrl(launched.app, 'voice.html')
      expect(await command(launched, voice, 'Next page, please.')).toMatchObject({
        quick: true,
        reply: 'Showing page 2 of 5',
      })
      expect(await command(launched, voice, 'Again')).toMatchObject({
        quick: true,
        reply: 'Showing page 3 of 5',
      })
      expect(await command(launched, voice, 'Seite 5')).toMatchObject({
        quick: true,
        reply: 'Showing page 5 of 5',
      })
      // a place gone to is not a step: nothing to take once more
      expect((await command(launched, voice, 'Again')).quick).toBeUndefined()
      expect(await command(launched, voice, 'Back to home.')).toMatchObject({
        quick: true,
        reply: 'Showing the home page',
      })
      // the home page is in front now: there is no page to turn
      expect((await command(launched, voice, 'Next page, please.')).quick).toBeUndefined()
    } finally {
      await closeAndSaveVideo(launched, 'voice-quick-notes')
    }
  })

  test('undo takes back one step in a Word document', async () => {
    test.setTimeout(120_000)
    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'voice-quick-docs',
      openFile: DOC,
      env: await signedOut(),
    })
    try {
      const page = await waitForPageWithUrl(launched.app, '://docs/')
      const text = page.locator('.ProseMirror').first()
      await expect(text).toBeVisible()
      await text.locator('p').first().click()
      await page.keyboard.type('zqxj')
      await expect(text).toContainText('zqxj')
      const voice = await waitForPageWithUrl(launched.app, 'voice.html')
      expect(await command(launched, voice, UNDO)).toMatchObject({ quick: true })
      await expect(text).not.toContainText('zqxj')
    } finally {
      await closeAndSaveVideo(launched, 'voice-quick-docs')
    }
  })

  test('undo and redo take one step in a workbook', async () => {
    test.setTimeout(120_000)
    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'voice-quick-sheets',
      openFile: BOOK,
      env: await signedOut(),
    })
    try {
      const page = await waitForPageWithUrl(launched.app, '://sheets/')
      const typed = (): Promise<boolean> =>
        page.evaluate(() => {
          interface Sheet {
            getRange(a1: string): { getValues(): unknown[][] }
          }
          const { univerAPI } = (
            window as unknown as {
              __genofficeDebug: {
                univerAPI: { getActiveWorkbook(): { getActiveSheet(): Sheet } }
              }
            }
          ).__genofficeDebug
          const cells = univerAPI.getActiveWorkbook().getActiveSheet().getRange('A1:H30')
          return cells.getValues().flat().includes('zqxj')
        })
      await page.waitForFunction(() => document.body.textContent?.includes('Sheet1'))
      await page.waitForTimeout(1_500)
      const grid = await page.evaluate(() => {
        for (const canvas of document.querySelectorAll('canvas')) {
          const rect = canvas.getBoundingClientRect()
          if (rect.width > 500 && rect.height > 300) return { x: rect.x, y: rect.y }
        }
        return null
      })
      if (!grid) throw new Error('worksheet canvas not found')
      await page.mouse.dblclick(grid.x + 46 + 88 * 2 + 40, grid.y + 24 + 20 * 11 + 10)
      await page.waitForTimeout(400)
      await page.keyboard.insertText('zqxj')
      await page.keyboard.press('Enter')
      await expect.poll(typed).toBe(true)
      const voice = await waitForPageWithUrl(launched.app, 'voice.html')
      expect(await command(launched, voice, UNDO)).toMatchObject({ quick: true })
      await expect.poll(typed).toBe(false)
      expect(await command(launched, voice, 'redo')).toMatchObject({ quick: true })
      await expect.poll(typed).toBe(true)
    } finally {
      await closeAndSaveVideo(launched, 'voice-quick-sheets')
    }
  })
})
