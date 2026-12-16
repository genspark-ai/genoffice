/**
 * Opening a PowerPoint 97-2003 deck in Slides: after the convert prompt, the
 * page converts it to .pptx in a worker started for that file and opens the
 * new deck.
 */
import { test, expect } from '@playwright/test'
import { copyFileSync, mkdtempSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, ROOT } from './helpers'

test('a hosted .ppt converts to .pptx and opens', async () => {
  test.setTimeout(120_000)
  // a copy: the converted .pptx is saved beside the deck
  const ppt = join(mkdtempSync(join(tmpdir(), 'genoffice-ppt-e2e-')), 'legacy-sample.ppt')
  copyFileSync(join(ROOT, 'packages/ppt2pptx/tests/fixtures/legacy-sample.ppt'), ppt)
  const launched = await launchShell({ openFile: ppt })
  try {
    const { page } = launched
    await page
      .getByRole('button', { name: /^Convert/ })
      .first()
      .click({ timeout: 60_000 })
    await expect(page).toHaveTitle(/legacy-sample\.pptx/, { timeout: 60_000 })
    await expect(page.getByText('Slide 1 of 2')).toBeVisible()
  } finally {
    await closeAndSaveVideo(launched, 'slides-open-legacy-ppt')
  }
})
