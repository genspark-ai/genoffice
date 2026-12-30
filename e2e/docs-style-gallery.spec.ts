import { test, expect } from '@playwright/test'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

/**
 * Home > Styles follows Word for Mac: the Styles button drops down the Quick
 * Style gallery (a new document lists Word's 16 built-in quick styles in
 * uiPriority order, Heading 3 appears once used, cards apply paragraph /
 * character styles by id and close the menu), and the Styles Pane button
 * opens a searchable pane that applies too.
 */

const WORD_GALLERY = [
  'Normal',
  'No Spacing',
  'Heading 1',
  'Heading 2',
  'Title',
  'Subtitle',
  'Subtle Emphasis',
  'Emphasis',
  'Intense Emphasis',
  'Strong',
  'Quote',
  'Intense Quote',
  'Subtle Reference',
  'Intense Reference',
  'Book Title',
  'List Paragraph',
]

interface AidocsWindow {
  __aidocs?: {
    editor?: {
      getAttributes: (name: string) => Record<string, unknown>
      isActive: (name: string, attrs?: Record<string, unknown>) => boolean
    }
  }
}

test.describe('docs quick style gallery', () => {
  test('lists Word’s set in order, applies by id and opens the Styles pane', async () => {
    test.setTimeout(120_000)
    const launched = await launchShell({ onboardingSeen: true, videoDir: 'docs-style-gallery' })
    const { app, page } = launched
    try {
      await expect(page.locator('.quick-card').first()).toContainText('AI Docs')
      await page.locator('.quick-card').first().click()
      const editorPage = await waitForPageWithUrl(app, '://docs/')
      await editorPage.waitForFunction(
        () => Boolean((window as unknown as AidocsWindow).__aidocs?.editor),
        undefined,
        { timeout: 30_000 },
      )
      const paraAttrs = () =>
        editorPage.evaluate(() =>
          (window as unknown as AidocsWindow).__aidocs!.editor!.getAttributes('docParagraph'),
        )
      const gallery = editorPage.locator('.style-gallery-menu')
      const openGallery = async () => {
        if ((await gallery.count()) === 0) await editorPage.locator('.rb-styles-gallery').click()
        return gallery
      }
      await expect((await openGallery()).locator('.style-card-label')).toHaveText(WORD_GALLERY)
      await editorPage.locator('.rb-styles-gallery').click()
      await expect(gallery).toHaveCount(0)

      await editorPage.locator('.doc-page').click()
      await editorPage.keyboard.type('Gallery text', { delay: 10 })
      await (await openGallery()).locator('.style-card[data-style-id="Title"]').click()
      // applying a card closes the menu
      await expect(gallery).toHaveCount(0)
      expect((await paraAttrs()).styleId).toBe('Title')
      await expect((await openGallery()).locator('.style-card[data-style-id="Title"]')).toHaveClass(
        /active/,
      )
      await editorPage.locator('.rb-styles-gallery').click()

      // Heading 3 is semiHidden until used: the Opt+Cmd+3 shortcut brings it in after Heading 2
      await editorPage.keyboard.press('Alt+ControlOrMeta+Digit3')
      await expect((await openGallery()).locator('.style-card-label').nth(4)).toHaveText(
        'Heading 3',
      )
      await editorPage.locator('.rb-styles-gallery').click()
      expect(
        await editorPage.evaluate(() =>
          (window as unknown as AidocsWindow).__aidocs!.editor!.isActive('docHeading', {
            level: 3,
          }),
        ),
      ).toBe(true)

      await editorPage.keyboard.press('ControlOrMeta+a')
      await (await openGallery()).locator('.style-card[data-style-id="Strong"]').click()
      expect(
        (
          await editorPage.evaluate(() =>
            (window as unknown as AidocsWindow).__aidocs!.editor!.getAttributes('docTextStyle'),
          )
        ).styleId,
      ).toBe('Strong')

      await editorPage.locator('.rb-styles-pane').click()
      const pane = editorPage.locator('.styles-pane')
      await expect(pane).toBeVisible()
      // Word for Mac: the current style on top, Clear Formatting heads the list
      await expect(pane.locator('.styles-pane-current')).toContainText('Strong')
      await expect(pane.locator('.styles-pane-clear')).toBeVisible()
      await expect(pane.locator('.style-pane-card')).toHaveCount(17)
      // Select All: every run carrying the current (character) style
      await editorPage.keyboard.press('ArrowRight')
      await pane.locator('.styles-pane-actions button', { hasText: 'Select All' }).click()
      await expect(editorPage.locator('.status-bar')).toContainText(/1 instance/)
      await pane.locator('.styles-pane-search').fill('quo')
      await expect(pane.locator('.style-pane-card')).toHaveCount(2)
      await pane.locator('.style-pane-card[data-style-id="Quote"]').click()
      expect((await paraAttrs()).styleId).toBe('Quote')
      // applying a style focuses the editor on the next frame (TipTap's focus()
      // uses requestAnimationFrame); a fill() racing that frame loses its Delete
      // to the editor and the search keeps "quo"
      await expect
        .poll(() =>
          editorPage.evaluate(() => document.activeElement?.closest('.ProseMirror') !== null),
        )
        .toBe(true)
      await pane.locator('.styles-pane-search').fill('')
      await expect(pane.locator('.styles-pane-search')).toHaveValue('')
      await pane.locator('.styles-pane-foot .gs-dd-btn').click()
      await editorPage.locator('.gs-dd-item', { hasText: 'All styles' }).click()
      // count() reads once, and the list re-renders when the filter clears — the
      // read could still see the two filtered cards above. Poll for the value.
      await expect.poll(() => pane.locator('.style-pane-card').count()).toBeGreaterThan(20)
      await pane.locator('.pfp-close').click()
      await expect(pane).toHaveCount(0)
    } finally {
      await closeAndSaveVideo(launched, 'docs-style-gallery')
    }
  })

  // Word's Quick Style gallery cards open the same Modify / Update / New Style
  // menu on right-click as the Styles pane (genoffice#3435).
  test('opens Modify… from a right-clicked Quick Style card', async () => {
    test.setTimeout(120_000)
    const launched = await launchShell({ onboardingSeen: true, videoDir: 'docs-style-gallery' })
    const { app, page } = launched
    try {
      await page.locator('.quick-card').first().click()
      const editorPage = await waitForPageWithUrl(app, '://docs/')
      await editorPage.waitForFunction(
        () => Boolean((window as unknown as AidocsWindow).__aidocs?.editor),
        undefined,
        { timeout: 30_000 },
      )
      const gallery = editorPage.locator('.style-gallery-menu')
      if ((await gallery.count()) === 0) await editorPage.locator('.rb-styles-gallery').click()
      await gallery.locator('.style-card[data-style-id="Title"]').click({ button: 'right' })
      const menu = editorPage.locator('.ctx-menu[role="menu"]')
      await expect(menu).toBeVisible()
      await expect(menu.locator('.ctx-label', { hasText: 'Modify…' })).toBeVisible()
      await expect(editorPage.locator('.styles-pane')).toHaveCount(0)
    } finally {
      await closeAndSaveVideo(launched, 'docs-style-gallery')
    }
  })
})
