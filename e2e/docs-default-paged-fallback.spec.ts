import { copyFile, mkdir, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { expect, test } from '@playwright/test'
import type { Editor } from '@tiptap/core'
import { parseDocx } from '../packages/docx-engine/src'
import JSZip from 'jszip'
import { buildDocx } from '../packages/docx-engine/tests/helpers/build-docx'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'

type DocsWindow = Window & { __aidocs: { editor: Editor; save(): Promise<unknown> } }

test('the assigned desktop tab keeps an early edit through the complete layout and save', async () => {
  test.setTimeout(90_000)
  const dir = await mkdtemp(join(tmpdir(), 'docs-queued-open-'))
  const file = join(dir, 'fixture-v1.docx')
  await copyFile(join(__dirname, '../benchmarks/docs/fixture-v1.docx'), file)
  const userDataDir = join(dir, 'profile')
  await mkdir(userDataDir)
  const launched = await launchShell({
    userDataDir,
    onboardingSeen: true,
    recordVideo: false,
    videoDir: 'docs-queued-open',
  })
  try {
    await launched.page.evaluate(
      (path) =>
        (
          window as unknown as { aiOffice: { openPath(path: string): Promise<void> } }
        ).aiOffice.openPath(path),
      file,
    )
    const page = await waitForPageWithUrl(launched.app, '://docs/')
    const paper = page.locator('[data-model-viewport]')
    const paragraph = paper.locator('.ProseMirror p').filter({ hasText: 'FVP1-EDIT-START' })
    await expect(paragraph.first()).toBeVisible()
    const point = await paragraph.first().evaluate((el) => {
      const range = document.createRange()
      range.selectNodeContents(el)
      const last = [...range.getClientRects()].filter((rect) => rect.width > 0).at(-1)!
      return { x: last.right - 0.25, y: (last.top + last.bottom) / 2 }
    })
    await page.mouse.click(point.x, point.y)
    const caret = () =>
      page.evaluate(() => {
        const { $head } = (window as DocsWindow).__aidocs.editor.state.selection
        return { text: $head.parent.textContent, offset: $head.parentOffset }
      })
    await expect.poll(async () => (await caret()).text).toContain('FVP1-EDIT-START')
    await expect(paper).toHaveAttribute('aria-busy', 'true')
    const position = await caret()
    const expected =
      position.text.slice(0, position.offset) + 'x' + position.text.slice(position.offset)
    await page.keyboard.insertText('x')
    await expect(
      paper.locator('.ProseMirror p').filter({ hasText: expected }).first(),
    ).toBeVisible()
    await expect(paper).toHaveAttribute('aria-busy', 'false', { timeout: 45_000 })
    expect(
      await page.evaluate(() => (window as DocsWindow).__aidocs.editor.state.doc.textContent),
    ).toContain('FVP1-FINAL')
    await page.evaluate(() => (window as DocsWindow).__aidocs.save())
    const saved = await parseDocx(new Uint8Array(await readFile(file)))
    expect(saved.blocks.map((block) => block.runs?.map((run) => run.text).join(''))).toContain(
      expected,
    )
    expect(
      saved.blocks.some((block) => block.runs?.some((run) => run.text.includes('FVP1-FINAL'))),
    ).toBe(true)
  } finally {
    await closeAndSaveVideo(launched, 'docs-queued-open')
    await rm(dir, { recursive: true, force: true })
  }
})

for (const scenario of ['stories', 'dense page', 'ink'] as const) {
  test(`default large document keeps native editing on ${scenario}`, async () => {
    test.setTimeout(120_000)
    const dir = await mkdtemp(join(tmpdir(), 'docs-native-handoff-'))
    const path = join(dir, 'handoff.docx')
    const run = (text: string) => `<w:r><w:t>${text}</w:t></w:r>`
    const paragraph = (text: string, breakBefore = false) =>
      `<w:p>${breakBefore ? '<w:pPr><w:pageBreakBefore/></w:pPr>' : ''}${run(text)}</w:p>`
    const pages = ['Start here', 'Second', 'Third', 'Fourth', 'Fifth', 'Sixth']
    // Authored hidden text puts this compact fixture over the existing lite threshold.
    // A final paper of short exact-height paragraphs exceeds the editable window.
    const hidden = `<w:r><w:rPr><w:vanish/></w:rPr><w:t>${'x'.repeat(445_000)}</w:t></w:r>`
    const dense = Array.from(
      { length: 80 },
      (_, i) =>
        `<w:p><w:pPr>${i ? '' : '<w:pageBreakBefore/>'}<w:spacing w:line="24" w:lineRule="exact" w:before="0" w:after="0"/></w:pPr><w:r><w:rPr><w:sz w:val="2"/></w:rPr><w:t>Short ${i}</w:t></w:r></w:p>`,
    ).join('')
    await writeFile(
      path,
      await buildDocx({
        bodyXml:
          pages.map((text, i) => paragraph(text, i > 0)).join('') +
          dense +
          `<w:p><w:pPr><w:pageBreakBefore/></w:pPr>${run('Last')}${hidden}</w:p>`,
        sectPrXml:
          '<w:sectPr><w:pgSz w:w="10000" w:h="32000"/><w:pgMar w:top="900" w:bottom="900" w:left="900" w:right="900" w:header="360" w:footer="360"/></w:sectPr>',
        headerXml: paragraph('Authored header'),
        footerXml: paragraph('Authored footer'),
      }),
    )
    const userDataDir = join(dir, 'profile')
    await mkdir(userDataDir)
    const launched = await launchShell({
      userDataDir,
      onboardingSeen: true,
      recordVideo: false,
      videoDir: 'docs-native-handoff',
    })
    try {
      await launched.page.evaluate(
        (file) =>
          (
            window as unknown as { aiOffice: { openPath(path: string): Promise<void> } }
          ).aiOffice.openPath(file),
        path,
      )
      const page = await waitForPageWithUrl(launched.app, '://docs/')

      const paged = page.locator('.page-wrap[data-model-viewport][aria-busy="false"]')
      await expect(
        paged.locator('.ProseMirror p').filter({ hasText: 'Start here' }).first(),
      ).toBeVisible({ timeout: 45_000 })
      const owner = await page.evaluateHandle(() => (window as DocsWindow).__aidocs.editor)
      if (scenario === 'stories') {
        await page.locator('.editor-scroll').evaluate((el) => {
          el.scrollTop = el.scrollHeight / 7 + 100
        })
        const header = paged.locator('.page-hf-header[data-hf-page-idx="1"]')
        await header.dblclick()
        const native = page.locator('.page-wrap:not([data-model-viewport])')
        const nativeHeader = native.locator('.page-hf-header[data-hf-page-idx="1"] .page-hf-editor')
        await expect(nativeHeader).toBeVisible()
        await page.keyboard.press('End')
        await page.keyboard.insertText(' header edit')
        await page.getByRole('button', { name: 'Close Header and Footer' }).click()
        await native.locator('.page-hf-footer[data-hf-page-idx="1"]').dblclick()
        const nativeFooter = native.locator('.page-hf-footer[data-hf-page-idx="1"] .page-hf-editor')
        await expect(nativeFooter).toBeVisible()
        await page.keyboard.press('End')
        await page.keyboard.insertText(' footer edit')
        await page.getByRole('button', { name: 'Close Header and Footer' }).click()
      } else if (scenario === 'ink') {
        await page.getByRole('button', { name: 'Draw', exact: true }).first().click()
        await page
          .locator('.rb-big')
          .filter({ hasText: /^Draw$/ })
          .click()
        const native = page.locator('.page-wrap:not([data-model-viewport])')
        const overlay = native.locator('.ink-overlay.ink-active')
        await expect(overlay).toBeVisible()
        const anchor = native.locator('.ProseMirror.doc-page > p').first()
        await anchor.scrollIntoViewIfNeeded()
        const box = (await anchor.boundingBox())!
        await page.mouse.move(box.x + 16, box.y + 6)
        await page.mouse.down()
        await page.mouse.move(box.x + 40, box.y + 12, { steps: 5 })
        await page.mouse.up()
        await expect(overlay.locator('svg path').first()).toBeAttached()
      } else {
        await paged.locator('.ProseMirror p').filter({ hasText: 'Start here' }).first().click()
        await page.keyboard.insertText('EDIT')
        const savedSelection = await page.evaluate(() =>
          (window as DocsWindow).__aidocs.editor.state.selection.toJSON(),
        )
        await expect(paged).toHaveCount(1)
        await page
          .locator('.editor-scroll')
          .evaluate((el) => el.scrollTo(0, el.scrollHeight * 0.78))
        const native = page.locator('.page-wrap:not([data-model-viewport]) .ProseMirror.doc-page')
        await expect(native.locator('p').filter({ hasText: 'Short 79' })).toHaveCount(1, {
          timeout: 30_000,
        })
        expect(
          await page.evaluate(() =>
            (window as DocsWindow).__aidocs.editor.state.selection.toJSON(),
          ),
        ).toEqual(savedSelection)
        const first = native.locator(':scope > p').first()
        await expect(first).toContainText('EDIT')
        await expect
          .poll(() => page.evaluate(() => (window as DocsWindow).__aidocs.editor.view.hasFocus()))
          .toBe(true)
        await page.keyboard.press('Control+z')
        await expect(first).not.toContainText('EDIT')
        await page.keyboard.press('Control+y')
        await expect(first).toContainText('EDIT')
      }
      expect(
        await page.evaluate(
          (original) => (window as DocsWindow).__aidocs.editor === original,
          owner,
        ),
      ).toBe(true)
      await page.evaluate(() => (window as DocsWindow).__aidocs.save())
      const zip = await JSZip.loadAsync(await readFile(path))
      if (scenario === 'stories') {
        expect(await zip.file('word/header1.xml')!.async('string')).toContain('header edit')
        expect(await zip.file('word/footer1.xml')!.async('string')).toContain('footer edit')
      } else if (scenario === 'ink') {
        expect(await zip.file('word/document.xml')!.async('string')).toContain('aidocs-ink')
        await page.evaluate(
          (file) =>
            (
              window as DocsWindow & { __aidocs: { openPath(path: string): Promise<unknown> } }
            ).__aidocs.openPath(file),
          path,
        )
        await expect
          .poll(() =>
            page.evaluate((original) => (window as DocsWindow).__aidocs.editor !== original, owner),
          )
          .toBe(true)
        await expect(
          page.locator('.page-wrap:not([data-model-viewport]) .ink-overlay svg path').first(),
        ).toBeAttached()
      } else {
        expect(await zip.file('word/document.xml')!.async('string')).toContain('EDIT')
      }
    } finally {
      await closeAndSaveVideo(launched, 'docs-native-handoff')
      await rm(dir, { recursive: true, force: true })
    }
  })
}
