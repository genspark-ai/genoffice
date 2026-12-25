/**
 * Export systems write an HTML page under a .doc name, and Word opens it by
 * its content. The Word 97-2003 reader used to reject it and nothing opened;
 * it now converts as the HTML it is, and a web archive (MHTML), as wiki
 * exports write, as the page and pictures it packs. RTF saved under the name
 * opens through the RTF reader. Content with no reader yet (Word 2003 XML) is
 * named in the error instead of "cannot be read".
 */
import { test, expect } from '@playwright/test'
import { existsSync, mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { createServer } from 'node:http'
import type { AddressInfo } from 'node:net'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { pathToFileURL } from 'node:url'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

const VIDEO_DIR = 'docs-doc-html-content'

const RECORD_HTML =
  '<html><head><meta http-equiv="Content-Type" content="text/html; charset=utf-8" /></head><body>' +
  '<p style="text-align:center"><b>Hotline record form</b></p>' +
  '<table cellspacing="0" border="1" cellpadding="0"><tr><td style="width:80pt">Caller</td>' +
  '<td style="width:160pt">Received 09:56</td></tr><tr><td colspan="2">Handle as soon as possible</td></tr>' +
  '</table></body></html>'

const ARCHIVE =
  'Message-ID: <1.2.3@host>\r\nSubject: Exported page\r\nMIME-Version: 1.0\r\n' +
  'Content-Type: multipart/related;\r\n\tboundary="----=_Part_1"\r\n\r\n' +
  '------=_Part_1\r\nContent-Type: text/html; charset=UTF-8\r\n' +
  'Content-Transfer-Encoding: quoted-printable\r\nContent-Location: file:///C:/exported.html\r\n\r\n' +
  '<html><body><h1>Meeting notes</h1><p>Caf=C3=A9 budget approved, a long line the writer broke with a soft =\r\n' +
  'return</p></body></html>\r\n------=_Part_1--\r\n'

const LETTER_RTF =
  '{\\rtf1\\ansi{\\fonttbl{\\f0 Arial;}}\\f0 A letter to {\\b Ada}\\par' +
  '\\trowd\\cellx2400\\cellx4800\\intbl Due date\\cell 12 May\\cell\\row\\pard Kind regards\\par}'

const WORD_XML =
  '<?xml version="1.0"?><?mso-application progid="Word.Document"?>' +
  '<w:wordDocument xmlns:w="http://schemas.microsoft.com/office/word/2003/wordml">' +
  '<w:body><w:p><w:r><w:t>Old export</w:t></w:r></w:p></w:body></w:wordDocument>'

test('a .doc that holds an HTML page, a web archive or RTF opens as that content, and Word 2003 XML is named', async () => {
  test.setTimeout(300_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-doc-html-')))
  const htmlDoc = join(dir, 'record.doc')
  const rtfDoc = join(dir, 'letter.doc')
  const archiveDoc = join(dir, 'notes.doc')
  writeFileSync(htmlDoc, RECORD_HTML)
  writeFileSync(archiveDoc, ARCHIVE)
  const xmlDoc = join(dir, 'export.doc')
  writeFileSync(rtfDoc, LETTER_RTF)
  writeFileSync(xmlDoc, WORD_XML)
  const launched = await launchShell({ onboardingSeen: true, videoDir: VIDEO_DIR })
  const { app, page } = launched
  try {
    await app.evaluate(({ dialog }) => {
      const state = globalThis as unknown as { importBoxes?: string[] }
      state.importBoxes = []
      dialog.showMessageBox = (async (...args: unknown[]) => {
        const options = args[args.length - 1] as { type?: string; detail?: string }
        state.importBoxes!.push(`${options.type ?? ''}: ${options.detail ?? ''}`)
        return { response: 0, checkboxChecked: false }
      }) as typeof dialog.showMessageBox
      dialog.showSaveDialog = (async (...args: unknown[]) => {
        const options = args[args.length - 1] as { defaultPath?: string }
        return { canceled: false, filePath: options.defaultPath }
      }) as typeof dialog.showSaveDialog
    })
    const boxes = () =>
      app.evaluate(() => (globalThis as unknown as { importBoxes?: string[] }).importBoxes ?? [])

    await page.evaluate((path) => window.aiOffice.openPath(path), htmlDoc)
    const editor = await waitForPageWithUrl(app, '://docs/')
    await expect(
      editor.locator('.doc-page', { hasText: 'Hotline record form' }).first(),
    ).toBeVisible({ timeout: 90_000 })
    await expect(editor.locator('.doc-page td', { hasText: 'Received 09:56' })).toHaveCount(1)
    await expect(
      editor.locator('.doc-page td', { hasText: 'Handle as soon as possible' }),
    ).toHaveCount(1)
    expect(readFileSync(join(dir, 'record.docx')).subarray(0, 2).toString('latin1')).toBe('PK')
    expect(readFileSync(htmlDoc, 'utf8')).toBe(RECORD_HTML)
    expect((await boxes()).filter((box) => box.startsWith('error:'))).toEqual([])

    await page.evaluate((path) => window.aiOffice.openPath(path), archiveDoc)
    // text only: an archive's pictures are covered by the unpacker's unit tests
    const archiveShown = async (): Promise<string> => {
      for (const tab of app.windows()) {
        const shown = tab.locator('.doc-page', {
          hasText: 'Caf\u00e9 budget approved, a long line the writer broke with a soft return',
        })
        if ((await shown.count().catch(() => 0)) > 0) return 'shown'
      }
      return `not shown; boxes: ${JSON.stringify(await boxes())}`
    }
    await expect.poll(archiveShown, { timeout: 150_000 }).toBe('shown')
    expect(readFileSync(join(dir, 'notes.docx')).subarray(0, 2).toString('latin1')).toBe('PK')
    expect((await boxes()).filter((box) => box.startsWith('error:'))).toEqual([])

    await page.evaluate((path) => window.aiOffice.openPath(path), rtfDoc)
    await expect
      .poll(
        async () => {
          for (const tab of app.windows()) {
            const shown = tab.locator('.doc-page', { hasText: 'A letter to Ada' })
            if ((await shown.count().catch(() => 0)) > 0) {
              return tab.locator('.doc-page td', { hasText: '12 May' }).count()
            }
          }
          return -1
        },
        { timeout: 90_000 },
      )
      .toBe(1)
    expect(readFileSync(join(dir, 'letter.docx')).subarray(0, 2).toString('latin1')).toBe('PK')
    expect(readFileSync(rtfDoc, 'utf8')).toBe(LETTER_RTF)
    expect((await boxes()).filter((box) => box.startsWith('error:'))).toEqual([])

    await page.evaluate((path) => window.aiOffice.openPath(path), xmlDoc)
    await expect
      .poll(async () => (await boxes()).find((box) => box.startsWith('error:')), {
        timeout: 60_000,
      })
      .toContain('export.doc: holds Word 2003 XML content')
    expect(existsSync(join(dir, 'export.docx'))).toBe(false)
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    rmSync(dir, { recursive: true, force: true })
  }
})

test('a page under a .doc name is laid out, not run: no script, no frame, no file of the reader, no refresh', async () => {
  test.setTimeout(240_000)
  const asked: string[] = []
  const server = createServer((request, response) => {
    asked.push(request.url ?? '')
    response.setHeader('content-type', 'text/html')
    response.end('<p>Somewhere else</p>')
  })
  await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', resolve))
  const origin = `http://127.0.0.1:${(server.address() as AddressInfo).port}`
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-doc-inert-')))
  const scripted = join(dir, 'scripted.doc')
  const refreshing = join(dir, 'refreshing.doc')
  const localSheet = join(dir, 'local.css')
  writeFileSync(localSheet, 'p { display: none }')
  writeFileSync(
    scripted,
    // a style sheet on the reader's own disk that would hide the text if it were read
    `<html><head><link rel="stylesheet" href="${pathToFileURL(localSheet).href}">` +
      `<script>fetch('${origin}/script');` +
      "document.addEventListener('DOMContentLoaded',()=>{document.body.innerHTML='<p>Rewritten by the page</p>'})" +
      `</script></head><body onload="fetch('${origin}/onload')"><p>Budget as it was sent</p>` +
      `<img src="missing.png" onerror="fetch('${origin}/onerror')"><iframe src="${origin}/frame"></iframe>` +
      '</body></html>',
  )
  writeFileSync(
    refreshing,
    `<html><head><META content='0;url=${origin}/refreshed' HTTP-EQUIV = Refresh></head>` +
      '<body><p>Minutes as they were sent</p></body></html>',
  )
  const launched = await launchShell({ onboardingSeen: true, videoDir: VIDEO_DIR })
  const { app, page } = launched
  try {
    await app.evaluate(({ dialog }) => {
      // "Convert this .doc document?"
      dialog.showMessageBox = (async () => ({
        response: 0,
        checkboxChecked: false,
      })) as typeof dialog.showMessageBox
      dialog.showSaveDialog = (async (...args: unknown[]) => {
        const options = args[args.length - 1] as { defaultPath?: string }
        return { canceled: false, filePath: options.defaultPath }
      }) as typeof dialog.showSaveDialog
    })
    const shown = (text: string) => async (): Promise<boolean> => {
      for (const tab of app.windows()) {
        const found = tab.locator('.doc-page', { hasText: text })
        if ((await found.count().catch(() => 0)) > 0) return true
      }
      return false
    }
    await page.evaluate((path) => window.aiOffice.openPath(path), scripted)
    await expect.poll(shown('Budget as it was sent'), { timeout: 120_000 }).toBe(true)
    expect(await shown('Rewritten by the page')()).toBe(false)

    await page.evaluate((path) => window.aiOffice.openPath(path), refreshing)
    await expect.poll(shown('Minutes as they were sent'), { timeout: 90_000 }).toBe(true)
    expect(await shown('Somewhere else')()).toBe(false)
    expect(asked).toEqual([])
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    server.close()
    rmSync(dir, { recursive: true, force: true })
  }
})
