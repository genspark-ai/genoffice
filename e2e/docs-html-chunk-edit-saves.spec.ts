/**
 * A document whose body is one HTML chunk (w:altChunk) opens as the content
 * the chunk converts to. An edit used to be written after the chunk, which
 * still held the old text: the file showed both on the next open. The edit
 * now saves into the content itself and the chunk is gone from the file.
 */
import { test, expect, type Page } from '@playwright/test'
import JSZip from 'jszip'
import { mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'
import { saveFromMenu } from './docs-objects-fixture'

const VIDEO_DIR = 'docs-html-chunk-edit-saves'
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const PKG = 'http://schemas.openxmlformats.org/package/2006'

async function chunkDocx(html: string): Promise<Buffer> {
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="${PKG}/content-types">` +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="html" ContentType="text/html"/>' +
      '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
  )
  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="${PKG}/relationships">` +
      `<Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`,
  )
  zip.file(
    'word/_rels/document.xml.rels',
    `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="${PKG}/relationships">` +
      `<Relationship Id="htmlChunk" Type="${R}/aFChunk" Target="content.html"/></Relationships>`,
  )
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W}" xmlns:r="${R}">` +
      '<w:body><w:altChunk r:id="htmlChunk"/><w:p></w:p><w:sectPr><w:pgSz w:w="11906" w:h="16838"/>' +
      '<w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720"/></w:sectPr></w:body></w:document>',
  )
  zip.file('word/content.html', html)
  return zip.generateAsync({ type: 'nodebuffer' })
}

async function savedBody(docPath: string) {
  const zip = await JSZip.loadAsync(readFileSync(docPath))
  const xml = (await zip.file('word/document.xml')?.async('string')) ?? ''
  const text = (para: string) =>
    [...para.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)].map((m) => m[1]).join('')
  return {
    chunk: xml.includes('<w:altChunk'),
    text: xml.split('</w:p>').map(text).filter(Boolean),
  }
}

/** every editor on the page: what its state holds, what it draws, and where the keys go */
const editorsNow = (page: Page) =>
  page.evaluate(() => {
    type Root = HTMLElement & {
      pmViewDesc?: { node?: { content: { size: number }; textBetween(...a: unknown[]): string } }
    }
    const active = document.activeElement
    return JSON.stringify({
      focus: active ? `${active.tagName}.${String(active.className)}` : null,
      pageFocused: document.hasFocus(),
      editors: [...document.querySelectorAll<Root>('.ProseMirror')].map((root) => {
        const doc = root.pmViewDesc?.node
        return {
          focused: root === active || root.contains(active),
          state: doc?.textBetween(0, doc.content.size, '|'),
          drawn: [...root.querySelectorAll('p')].map((p) => p.textContent).join('|'),
        }
      }),
    })
  })

type EditorWindow = {
  __aidocs?: {
    editor?: {
      view: { hasFocus(): boolean }
      state: {
        selection: {
          empty: boolean
          $from: { parentOffset: number; parent: { textContent: string } }
        }
      }
    }
  }
}

/** the open ends by focusing the page a frame or more after the text shows; keys sent before that are lost */
const opened = (page: Page) =>
  page.waitForFunction(
    () => (window as unknown as EditorWindow).__aidocs?.editor?.view.hasFocus() === true,
    undefined,
    { timeout: 30_000 },
  )

/** the text before the caret, as the editor's state has it: a key acts there, not where the page draws it */
const beforeCaret = (page: Page) =>
  page.evaluate(() => {
    const selection = (window as unknown as EditorWindow).__aidocs?.editor?.state.selection
    if (!selection?.empty) return null
    return selection.$from.parent.textContent.slice(0, selection.$from.parentOffset)
  })

test('an edit in a document that is one HTML chunk is saved into its content', async () => {
  test.setTimeout(120_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-html-chunk-')))
  const docPath = join(dir, 'chunk.docx')
  writeFileSync(
    docPath,
    await chunkDocx(
      '<!DOCTYPE html><html><head><meta charset="utf-8"></head><body>' +
        '<p>Quarterly revenue rose</p><p>Closing remark</p></body></html>',
    ),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: VIDEO_DIR,
    openFile: docPath,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://docs/')
    const first = page.locator('.doc-page p', { hasText: 'Quarterly revenue rose' }).first()
    await expect(first).toBeVisible({ timeout: 60_000 })
    await opened(page)
    await first.click()
    await page.keyboard.press('End')
    await expect.poll(() => beforeCaret(page)).toBe('Quarterly revenue rose')
    for (let i = 0; i < 'rose'.length; i++) await page.keyboard.press('Backspace')
    await page.keyboard.type('grew')
    // the save reads the editor model; wait for the committed text so the
    // keystrokes cannot race the save on a loaded runner
    await expect(page.locator('.doc-page p', { hasText: 'Quarterly revenue grew' })).toHaveCount(1)
    await saveFromMenu(launched.app)
    await expect
      .poll(() => savedBody(docPath), { timeout: 30_000 })
      .toEqual({ chunk: false, text: ['Quarterly revenue grew', 'Closing remark'] })
      .catch(async (err: Error) => {
        // the file alone does not tell a key that missed the page from a save that missed the key
        throw new Error(`${err.message}\nEditors: ${await editorsNow(page).catch(String)}`)
      })
    await expect(page.locator('.doc-page p', { hasText: 'Quarterly revenue' })).toHaveCount(1)
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    rmSync(dir, { recursive: true, force: true })
  }
})
