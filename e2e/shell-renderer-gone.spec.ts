/**
 * A document renderer that dies (out of memory, a crash, killed by the OS)
 * used to leave its tab blank, as if the file never opened. The shell now
 * records the loss under userData, says what happened, and on Reopen closes
 * the dead tab and opens the file again through the regular open path.
 */
import { test, expect } from '@playwright/test'
import JSZip from 'jszip'
import { mkdir, readdir, readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { launchShell, waitForPageWithUrl } from './helpers'

async function docx(text: string): Promise<Buffer> {
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
  )
  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
  )
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:body></w:document>`,
  )
  return zip.generateAsync({ type: 'nodebuffer' })
}

test('a document whose renderer dies is reported and reopened, not left blank', async () => {
  const dir = test.info().outputPath('files')
  await mkdir(dir, { recursive: true })
  const docPath = join(dir, 'gone.docx')
  await writeFile(docPath, await docx('Renderer gone marker'))
  const userDataDir = test.info().outputPath('userdata')
  await mkdir(userDataDir, { recursive: true })

  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'shell-renderer-gone',
    openFile: docPath,
    userDataDir,
  })
  try {
    const first = await waitForPageWithUrl(launched.app, '://docs/')
    await expect(first.locator('.ProseMirror')).toContainText('Renderer gone marker', {
      timeout: 30_000,
    })

    // the native prompt answers Reopen and keeps what it was shown
    await launched.app.evaluate(({ dialog }) => {
      const g = globalThis as unknown as { __goneAsked?: unknown[] }
      g.__goneAsked = []
      dialog.showMessageBox = (async (...args: unknown[]) => {
        g.__goneAsked!.push(args[args.length - 1])
        return { response: 0, checkboxChecked: false }
      }) as typeof dialog.showMessageBox
    })
    const firstId = await launched.app.evaluate(({ webContents }) => {
      const wc = webContents.getAllWebContents().find((w) => w.getURL().includes('://docs/'))!
      const id = wc.id
      wc.forcefullyCrashRenderer()
      return id
    })

    // the prompt named the document and the reason
    await expect
      .poll(() =>
        launched.app.evaluate(
          () => (globalThis as unknown as { __goneAsked?: unknown[] }).__goneAsked?.length ?? 0,
        ),
      )
      .toBe(1)
    const asked = (await launched.app.evaluate(
      () => (globalThis as unknown as { __goneAsked: unknown[] }).__goneAsked[0],
    )) as { detail: string; buttons: string[] }
    expect(asked.detail).toContain('gone.docx')
    expect(asked.buttons).toEqual(['Reopen', 'Close Document'])

    // a fresh renderer shows the same document again
    await expect
      .poll(
        () =>
          launched.app.evaluate(
            ({ webContents }, id) =>
              webContents
                .getAllWebContents()
                .filter((w) => !w.isDestroyed() && w.getURL().includes('://docs/') && w.id !== id)
                .length,
            firstId,
          ),
        { timeout: 30_000 },
      )
      .toBe(1)
    const pages = launched.app.windows().filter((p) => p.url().includes('://docs/'))
    const again = pages[pages.length - 1]!
    await expect(again.locator('.ProseMirror')).toContainText('Renderer gone marker', {
      timeout: 30_000,
    })

    // and the loss is on record
    const records = (await readdir(userDataDir)).filter((f) => f.startsWith('renderer-gone-'))
    expect(records).toHaveLength(1)
    const record = JSON.parse(await readFile(join(userDataDir, records[0]!), 'utf8')) as {
      reason: string
      document: { kind: string; filePath: string }
    }
    expect(record.document.kind).toBe('docs')
    expect(record.document.filePath).toContain('gone.docx')
    expect(record.reason).not.toBe('clean-exit')
  } finally {
    await launched.app.close()
  }
})
