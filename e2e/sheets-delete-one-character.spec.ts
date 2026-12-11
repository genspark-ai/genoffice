/**
 * genspark-ai/genoffice#3166: in a cell editor, Backspace and Delete remove one
 * character, also in Arabic, where Univer lays a word out as one shaped glyph
 * and used to delete the whole word.
 */
import { test, expect, type Page } from '@playwright/test'
import { copyFile, mkdtemp } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

process.env.GENOFFICE_DEBUG_HOOKS = '1'

const FIXTURE = resolve(__dirname, '../apps/sheets/fixtures/generated/compatibility-basic.xlsx')
const ARABIC = 'مرحبا' // مرحبا

/** the cell editor's text, without its paragraph end */
const editorText = (page: Page) =>
  page.evaluate(() => {
    const api = (window as unknown as { __genofficeDebug: { univerAPI: any } }).__genofficeDebug
      .univerAPI
    const body = api.getUniverDoc('__INTERNAL_EDITOR__DOCS_NORMAL')?.getSnapshot()?.body
    return String(body?.dataStream ?? '').replace(/\r\n$/, '')
  })

test('Backspace and Delete remove one character in an Arabic word', async () => {
  test.setTimeout(180_000)
  const scratch = await mkdtemp(join(tmpdir(), 'genoffice-delete-char-'))
  const workbook = join(scratch, 'delete.xlsx')
  await copyFile(FIXTURE, workbook)
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'sheets-delete-one-character',
    openFile: workbook,
  })
  try {
    const sheets = await waitForPageWithUrl(launched.app, '://sheets/')
    await sheets.waitForFunction(() => document.body.textContent?.includes('Sheet1'), null, {
      timeout: 30_000,
    })
    await sheets.waitForTimeout(1_500)
    const grid = await sheets.evaluate(() => {
      for (const canvas of document.querySelectorAll('canvas')) {
        const rect = canvas.getBoundingClientRect()
        if (rect.width > 500 && rect.height > 300) return { x: rect.x, y: rect.y }
      }
      return null
    })
    if (!grid) throw new Error('worksheet canvas not found')
    /** start editing column C of `row` (0-based) and type `text` */
    const edit = async (row: number, text: string) => {
      await sheets.mouse.dblclick(grid.x + 46 + 88 * 2 + 40, grid.y + 24 + 20 * row + 10)
      await sheets.waitForTimeout(400)
      await sheets.keyboard.insertText(text)
      await expect.poll(() => editorText(sheets)).toBe(text)
    }

    // Backspace after an Arabic word removes its last letter only
    await edit(2, ARABIC)
    await sheets.keyboard.press('Backspace')
    await expect.poll(() => editorText(sheets)).toBe(ARABIC.slice(0, 4))
    await sheets.keyboard.press('Backspace')
    await expect.poll(() => editorText(sheets)).toBe(ARABIC.slice(0, 3))
    await sheets.keyboard.press('Escape')

    // Latin text is unchanged: one character per Backspace
    await edit(3, 'hello')
    await sheets.keyboard.press('Backspace')
    await expect.poll(() => editorText(sheets)).toBe('hell')
    await sheets.keyboard.press('Escape')

    // Delete removes the letter after the caret, not the rest of the word
    await edit(4, `x${ARABIC}`)
    for (let i = 0; i < 6; i++) await sheets.keyboard.press('ArrowLeft')
    await sheets.keyboard.press('ArrowRight')
    await sheets.keyboard.press('Delete')
    await expect.poll(() => editorText(sheets)).toBe(`x${ARABIC.slice(1)}`)
    await sheets.keyboard.press('Escape')
  } finally {
    await closeAndSaveVideo(launched, 'sheets-delete-one-character')
  }
})
