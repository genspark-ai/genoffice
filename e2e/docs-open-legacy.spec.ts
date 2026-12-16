/**
 * Opening a Word 97-2003 or Hancom file in Docs: the page converts it to .docx
 * in a worker started for that file, and shows the result as a new .docx. A
 * file the converter cannot read ends on the could-not-open alert, with the
 * page still working.
 */
import { test, expect } from '@playwright/test'
import { mkdtempSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, ROOT } from './helpers'

test('a hosted .doc opens in Docs as a new .docx', async () => {
  test.setTimeout(120_000)
  const launched = await launchShell({
    openFile: join(ROOT, 'packages/doc2docx/tests/fixtures/rich.doc'),
  })
  try {
    const { page } = launched
    await expect(page).toHaveTitle(/rich\.docx/, { timeout: 60_000 })
    const editor = page.locator('.ProseMirror').first()
    await expect(editor).not.toBeEmpty()
    // the converted text is the document's own: it can be edited
    await editor.click()
    await page.keyboard.press('Control+End')
    await page.keyboard.type(' edited')
    await expect(editor).toContainText('edited')
  } finally {
    await closeAndSaveVideo(launched, 'docs-open-legacy-doc')
  }
})

test('an unreadable .hwp ends on the could-not-open alert after loading the converter', async () => {
  test.setTimeout(120_000)
  const dir = mkdtempSync(join(tmpdir(), 'genoffice-hwp-e2e-'))
  const hwp = join(dir, 'broken.hwp')
  // the HWP 3 signature sends it through the rhwp wasm, which the worker loads itself
  writeFileSync(
    hwp,
    Buffer.concat([Buffer.from('HWP Document File V3.00 \x1a', 'latin1'), Buffer.alloc(4096, 7)]),
  )
  const launched = await launchShell({ app: 'docs' })
  try {
    const { page } = launched
    const wasm: number[] = []
    page.context().on('requestfinished', (request) => {
      if (/rhwp_bg-[^/]*\.wasm$/.test(request.url()))
        void request.response().then((r) => wasm.push(r?.status() ?? 0))
    })
    const pk = (launched.app as unknown as { adoptDocument(path: string): string }).adoptDocument(
      hwp,
    )
    const alert = page.waitForEvent('dialog', { timeout: 90_000 })
    await page.goto(`${page.url().split('?')[0]}?document=${encodeURIComponent(pk)}`)
    const dialog = await alert
    expect(dialog.message()).toContain('broken.hwp')
    await dialog.accept()
    await expect.poll(() => wasm).toEqual([200])
  } finally {
    await closeAndSaveVideo(launched, 'docs-open-legacy-hwp')
  }
})
