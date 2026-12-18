import { mkdir, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { expect, test } from '@playwright/test'
import JSZip from 'jszip'
import { generateTocFieldXml } from '../packages/docx-engine/src/generate'
import { buildDocx } from '../packages/docx-engine/tests/helpers/build-docx'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'

for (const paged of [false, true]) {
  test(`${paged ? 'paged' : 'native'} DOCX save uses the bookmarked duplicate heading for the TOC`, async () => {
    const dir = await mkdtemp(join(tmpdir(), 'docs-save-toc-'))
    const source = join(dir, 'fields.docx')
    const title = 'Remote chapter'
    const entry = { level: 1, text: title, pageNo: 19 }
    const toc = generateTocFieldXml([entry, entry])
      .map((line, index) =>
        index
          ? line.replace(
              `<w:r><w:rPr><w:noProof/></w:rPr><w:t xml:space="preserve">${title}</w:t></w:r>`,
              `<w:hyperlink w:anchor="Chapter"><w:r><w:t>${title}</w:t></w:r></w:hyperlink>`,
            )
          : line,
      )
      .join('')
      .replaceAll(
        '<w:r><w:rPr><w:noProof/></w:rPr><w:t>19</w:t></w:r>',
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGEREF Chapter </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>19</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>',
      )
    await writeFile(
      source,
      await buildDocx({
        bodyXml:
          '<w:p><w:r><w:t>Editable text</w:t></w:r></w:p>' +
          toc +
          `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>${title}</w:t></w:r></w:p>` +
          Array.from(
            { length: 4 },
            (_, i) =>
              `<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>Page ${i + 2}</w:t></w:r></w:p>`,
          ).join('') +
          `<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:pageBreakBefore/></w:pPr><w:bookmarkStart w:id="1" w:name="Chapter"/><w:r><w:t>${title}</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>`,
        sectPrExtra: '<w:pgNumType w:fmt="upperRoman" w:start="3"/>',
      }),
    )
    const stored = async () => {
      const zip = await JSZip.loadAsync(await readFile(source))
      const xml = await zip.file('word/document.xml')!.async('string')
      return [...xml.matchAll(/PAGEREF Chapter[^]*?<w:t(?: [^>]*)?>([^<]+)<\/w:t>/g)].map(
        (m) => m[1],
      )
    }
    const userDataDir = join(dir, 'profile')
    await mkdir(userDataDir)
    const launched = await launchShell({
      userDataDir,
      onboardingSeen: true,
      recordVideo: false,
      videoDir: 'docs-save-toc',
    })
    try {
      if (paged)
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
      const first = page
        .locator(
          paged
            ? '[data-model-viewport][aria-busy="false"] [contenteditable=true] p'
            : '.editor-scroll .ProseMirror[contenteditable=true] p',
        )
        .filter({ hasText: 'Editable text' })
      await expect(first).toBeVisible()
      const save = () =>
        page.evaluate(() =>
          (window as unknown as { __aidocs: { save(): Promise<boolean> } }).__aidocs.save(),
        )
      expect(await save()).toBe(true)
      expect(await stored()).toEqual(['19', '19'])
      await first.click()
      await page.keyboard.press('End')
      await page.keyboard.insertText(' edited')
      // The native editor refreshes its live fields in the layout pass.
      if (!paged)
        await expect(page.locator('.editor-scroll .doc-toc-page')).toHaveText(['VIII', 'VIII'])
      // Paged saving may begin while this revision's pagination is still debounced.
      expect(await save()).toBe(true)
      expect(await stored()).toEqual(['VIII', 'VIII'])
      await expect(first).toHaveText('Editable text edited')
      await first.click()
      await page.keyboard.press('ControlOrMeta+z')
      await expect(first).toHaveText('Editable text')
    } finally {
      await closeAndSaveVideo(launched, 'docs-save-toc')
      await rm(dir, { recursive: true, force: true })
    }
  })
}
