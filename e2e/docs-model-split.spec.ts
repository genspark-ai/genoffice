import { mkdir, mkdtemp, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { expect, test } from '@playwright/test'
import { buildDocx } from '../packages/docx-engine/tests/helpers/build-docx'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'

test('paged View > Split mirrors the entire document and keeps its own scroll position', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'docs-model-split-'))
  const source = join(dir, 'split.docx')
  const body = Array.from({ length: 144 }, (_, i) => {
    const pageBreak = i && i % 12 === 0 ? '<w:pPr><w:pageBreakBefore/></w:pPr>' : ''
    return `<w:p>${pageBreak}<w:r><w:t>Paragraph ${i + 1}</w:t></w:r></w:p>`
  }).join('')
  await writeFile(
    source,
    await buildDocx({
      bodyXml:
        body +
        '<w:p><w:r><w:rPr><w:b/><w:color w:val="185399"/></w:rPr><w:t>Remote ending \u4e2d\u6587</w:t></w:r></w:p>',
    }),
  )
  const userDataDir = join(dir, 'profile')
  await mkdir(userDataDir)
  const launched = await launchShell({
    userDataDir,
    onboardingSeen: true,
    recordVideo: false,
    videoDir: 'docs-model-split',
  })
  try {
    await launched.app.context().addInitScript(() => {
      if (location.hostname === 'docs')
        sessionStorage.setItem('foraoffice.docs.modelViewport', 'isolated')
    })
    await launched.page.evaluate(
      (file) =>
        (
          window as unknown as { aiOffice: { openPath(path: string): Promise<void> } }
        ).aiOffice.openPath(file),
      source,
    )
    const page = await waitForPageWithUrl(launched.app, '://docs/index')
    const surface = page.locator('[data-model-viewport][aria-busy="false"]')
    const first = surface
      .locator('[contenteditable=true] p')
      .getByText('Paragraph 1', { exact: true })
    await expect(first).toBeVisible()
    await expect(surface.getByText('Remote ending', { exact: false })).toHaveCount(0)
    await page.getByRole('button', { name: 'View', exact: true }).click()
    const splitButton = page.getByRole('button', { name: 'Split', exact: true })
    await splitButton.click()
    const pane = page.locator('.split-pane-scroll')
    await expect(pane).toBeVisible()
    const copy = pane.locator('.split-doc')
    const last = copy.locator('p').filter({ hasText: 'Remote ending' })
    await expect(last).toContainText('Remote ending \u4e2d\u6587')
    const remoteText = last.getByText('\u4e2d\u6587', { exact: true })
    await expect(remoteText).toHaveCSS('font-weight', '700')
    await expect(remoteText).toHaveCSS('color', 'rgb(24, 83, 153)')
    expect(await remoteText.evaluate((el) => (el as HTMLElement).isContentEditable)).toBe(false)
    const main = page.locator('.editor-scroll')
    const mainTop = await main.evaluate((el) => el.scrollTop)
    await pane.evaluate((el) => {
      el.scrollTop = el.scrollHeight
    })
    await expect(remoteText).toBeInViewport()
    const splitTop = await pane.evaluate((el) => el.scrollTop)
    expect(splitTop).toBeGreaterThan(0)
    expect(await main.evaluate((el) => el.scrollTop)).toBe(mainTop)
    await first.click()
    // macOS End scrolls the document; the line-end command moves the caret.
    await page.keyboard.press(process.platform === 'darwin' ? 'Meta+ArrowRight' : 'End')
    await page.keyboard.insertText(' revised')
    await expect(copy.locator('p').first()).toHaveText('Paragraph 1 revised')
    await expect(remoteText).toBeInViewport()
    expect(await pane.evaluate((el) => el.scrollTop)).toBe(splitTop)
    await page.locator('.split-pane-close').click()
    await expect(pane).toHaveCount(0)
    await expect(surface.locator('[contenteditable=true] p').first()).toHaveText(
      'Paragraph 1 revised',
    )
    expect(await main.evaluate((el) => el.scrollTop)).toBe(mainTop)
  } finally {
    await closeAndSaveVideo(launched, 'docs-model-split')
    await rm(dir, { recursive: true, force: true })
  }
})
