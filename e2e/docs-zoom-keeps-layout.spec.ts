/**
 * Zooming scales the page layout, it does not lay the document out again: the
 * pass count stays, the page counter follows the view, and an edit made at the
 * new zoom paginates as before.
 */
import { test, expect } from '@playwright/test'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

const POLL = { timeout: 15_000, intervals: [250, 500, 1000] }

test('a zoom change keeps the pagination pass and the page counter', async () => {
  test.setTimeout(120_000)
  const launched = await launchShell({ onboardingSeen: true, videoDir: 'docs-zoom-keeps-layout' })
  const { app, page } = launched
  try {
    await page.locator('.quick-card').first().click()
    const editor = await waitForPageWithUrl(app, '://docs/')
    const docPage = editor.locator('.doc-page').first()
    await editor.locator('.doc-page[contenteditable="true"]').waitFor()
    await docPage.click()
    for (const text of ['One', 'Two', 'Three']) {
      await editor.keyboard.type(text, { delay: 10 })
      await editor.keyboard.press('ControlOrMeta+Enter')
    }
    await editor.keyboard.type('Four', { delay: 10 })
    const counter = editor.locator('.status-page')
    await expect(counter).toContainText('4', POLL)

    const passes = () =>
      editor.evaluate(
        () => (window as unknown as { __pageDebug?: { passGen?: number } }).__pageDebug?.passGen,
      )
    // the passes the typing asked for have all run: on a busy machine the last one starts late,
    // so the count has to hold for a second
    let settled = await passes()
    await expect
      .poll(async () => {
        const before = await passes()
        await editor.waitForTimeout(1_000)
        settled = await passes()
        return settled === before
      }, POLL)
      .toBe(true)
    expect(settled).toBeGreaterThan(0)

    const zoomIn = editor.locator('.zoom-btn').nth(1)
    for (let i = 0; i < 3; i++) await zoomIn.click()
    await expect(editor.locator('.zoom-value')).toHaveText('130%')
    await editor.waitForTimeout(1_500)
    expect(await passes()).toBe(settled)

    // the counter reads the page in view at the new zoom
    const scroller = editor.locator('.editor-scroll')
    await scroller.evaluate((el) => (el.scrollTop = el.scrollHeight))
    await expect(counter).toHaveText(/\b4\D+4\b/, POLL)

    // an edit at this zoom still paginates
    await docPage.click()
    await editor.keyboard.press('ControlOrMeta+End')
    await editor.keyboard.press('ControlOrMeta+Enter')
    await editor.keyboard.type('Five', { delay: 10 })
    await expect.poll(passes, POLL).toBeGreaterThan(settled!)
    await scroller.evaluate((el) => (el.scrollTop = el.scrollHeight))
    await expect(counter).toHaveText(/\b5\D+5\b/, POLL)
  } finally {
    await closeAndSaveVideo(launched, 'docs-zoom-keeps-layout')
  }
})
