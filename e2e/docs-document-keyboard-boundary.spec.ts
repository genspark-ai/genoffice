import { mkdir, mkdtemp, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { expect, test, type Page } from '@playwright/test'
import type { Editor } from '@tiptap/core'
import { buildDocx, IMAGE_PARAGRAPH_XML } from '../packages/docx-engine/tests/helpers/build-docx'
import { closeAndSaveVideo, launchShell } from './helpers'

async function selectAndDeleteToEnd(page: Page) {
  const first = page
    .locator('.editor-scroll .ProseMirror p')
    .filter({ hasText: /^Origin$/ })
    .first()
  const mac = process.platform === 'darwin'
  await first.click()
  await page.keyboard.press(mac ? 'Meta+ArrowLeft' : 'Home')
  const snapshot = () =>
    page.evaluate(() => {
      const { doc, selection } = (window as unknown as { __aidocs: { editor: Editor } }).__aidocs
        .editor.state
      return { anchor: selection.anchor, head: selection.head, content: doc.toString() }
    })
  await expect.poll(async () => (await snapshot()).head).toBe(1)
  const initial = await snapshot()
  await page.keyboard.press(mac ? 'Meta+Shift+ArrowDown' : 'Control+Shift+End')
  await expect.poll(async () => (await snapshot()).head).toBeGreaterThan(initial.anchor)
  const selection = await snapshot()
  await page.keyboard.press('Delete')
  await expect.poll(async () => (await snapshot()).content).not.toBe(initial.content)
  const remaining = (await snapshot()).content
  await page.keyboard.press(mac ? 'Meta+z' : 'Control+z')
  await expect.poll(async () => (await snapshot()).content).toBe(initial.content)
  await page.keyboard.press(mac ? 'Meta+Shift+ArrowUp' : 'Control+Shift+Home')
  await expect.poll(async () => (await snapshot()).head).toBe(initial.head)
  await expect(page.locator('.editor-scroll .ProseMirror-focused')).toBeVisible()
  return {
    anchor: selection.anchor,
    head: selection.head,
    remaining,
    home: (await snapshot()).head,
  }
}

test('document End preserves the same terminal content as the native Docs editor', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'docs-keyboard-boundary-'))
  const userDataDir = join(dir, 'profile')
  await mkdir(userDataDir)
  const launched = await launchShell({
    userDataDir,
    onboardingSeen: true,
    recordVideo: false,
    videoDir: 'docs-keyboard-boundary',
  })
  try {
    const contexts = launched.app.context()
    const original = '<w:p><w:r><w:t>Origin</w:t></w:r></w:p>'
    const previousPage =
      '<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>Next page</w:t></w:r></w:p>'
    const endings = [
      '<w:p><w:r><w:t>Last text</w:t></w:r></w:p>',
      '<w:p><w:r><w:t>Before the final break</w:t><w:br/></w:r></w:p>',
      ...['page', 'column'].map(
        (type) =>
          `<w:p><w:r><w:rPr><w:b/></w:rPr><w:br w:type="${type}"/></w:r></w:p>` +
          IMAGE_PARAGRAPH_XML,
      ),
    ]
    const native: Awaited<ReturnType<typeof selectAndDeleteToEnd>>[] = []
    for (const mode of ['native', 'paged']) {
      if (mode === 'paged') {
        await contexts.addInitScript(() => {
          if (location.hostname === 'docs')
            sessionStorage.setItem('foraoffice.docs.modelViewport', 'isolated')
        })
      }
      for (const [index, ending] of endings.entries()) {
        const file = join(dir, `${mode}-${index}.docx`)
        await writeFile(
          file,
          await buildDocx({ bodyXml: original + previousPage + ending, withImage: true }),
        )
        const previous = new Set(contexts.pages())
        await launched.page.evaluate(
          (file) =>
            (
              window as unknown as { aiOffice: { openPath(path: string): Promise<void> } }
            ).aiOffice.openPath(file),
          file,
        )
        const docs = () =>
          contexts
            .pages()
            .find((page) => !previous.has(page) && page.url().includes('://docs/index'))
        await expect.poll(() => !!docs()).toBe(true)
        const page = docs()!
        await expect(page.locator('.editor-scroll .ProseMirror').first()).toBeVisible()
        if (mode === 'paged')
          await expect(page.locator('[data-model-viewport]')).toHaveAttribute('aria-busy', 'false')
        const result = await test.step(`${mode} terminal fixture ${index}`, () =>
          selectAndDeleteToEnd(page))
        if (mode === 'native') native.push(result)
        else expect(result).toEqual(native[index])
      }
    }
  } finally {
    await closeAndSaveVideo(launched, 'docs-keyboard-boundary')
    await rm(dir, { recursive: true, force: true })
  }
})
