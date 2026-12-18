import { mkdir, mkdtemp, readFile, readdir, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { expect, test, type ElectronApplication, type Page } from '@playwright/test'
import { generateTocFieldXml } from '../packages/docx-engine/src/generate'
import { buildDocx } from '../packages/docx-engine/tests/helpers/build-docx'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'

interface OutputWindow extends Window {
  __aidocs: {
    exportHtmlTo(): Promise<boolean>
    editor: { commands: { undo(): boolean; redo(): boolean } }
  }
  __openPagePreview(): void
  __exportPdf(): Promise<boolean>
  __exportImages(): Promise<boolean>
}

async function checkRepeatedPrint(
  app: ElectronApplication,
  page: Page,
  count: number,
  labels?: string[],
) {
  const { getDocument } = await import('pdfjs-dist/legacy/build/pdf.mjs')
  const previewPages = page.locator('.pagination-preview .pv-page')
  await app.evaluate(({ webContents }, url) => {
    const docs = webContents.getAllWebContents().find((wc) => wc.getURL() === url)!
    // Print the renderer's selected sheets to a file on CI without a printer.
    docs.print = (_options, callback) => {
      void (async () => {
        const active = await docs.executeJavaScript(
          "Array.from(document.querySelectorAll('.pagination-preview .pv-page:has(> .pv-sheet)'), p => Number(p.dataset.pvPage))",
        )
        Reflect.set(globalThis, 'testMountedPrintPages', active)
        return docs.printToPDF({
          pageSize: 'A4',
          printBackground: true,
          margins: { top: 0, bottom: 0, left: 0, right: 0 },
        })
      })().then(
        (bytes) => {
          Reflect.set(globalThis, 'testPrintedPdf', bytes.toString('base64'))
          callback?.(true, '')
        },
        (error) => callback?.(false, String(error)),
      )
    }
  }, page.url())
  const grouped = process.platform === 'win32' && count > 10
  if (grouped) {
    await app.evaluate(({ ipcMain, webContents }, url) => {
      const docs = webContents.getAllWebContents().find((wc) => wc.getURL() === url)!
      const capture = docs.printToPDF.bind(docs)
      const paper = { widthTwips: 11906, heightTwips: 16838 }
      ipcMain.removeHandler('docs:get-print-paper')
      ipcMain.handle('docs:get-print-paper', () => paper)
      const mounted: number[][] = []
      docs.printToPDF = async (options) => {
        const batch = await docs.executeJavaScript(
          "Array.from(document.querySelectorAll('.pagination-preview .pv-page:not(.pv-print-skip):has(> .pv-sheet)'), p => Number(p.dataset.pvPage))",
        )
        if (Reflect.get(globalThis, 'pausePhysicalBatch')) {
          Reflect.deleteProperty(globalThis, 'pausePhysicalBatch')
          await new Promise<void>((resolve) =>
            Reflect.set(globalThis, 'releasePhysicalBatch', resolve),
          )
        }
        mounted.push(batch)
        return capture(options)
      }
      ipcMain.removeHandler('docs:print-pdf-parts')
      ipcMain.handle('docs:print-pdf-parts', (_event, parts, job, capturedPaper) => {
        Reflect.set(globalThis, 'testPrinterJob', {
          parts,
          job,
          paper: capturedPaper,
          mounted: mounted.splice(-parts.length),
        })
        return { ok: true }
      })
    }, page.url())
  }
  for (const job of count > 10
    ? [
        'cancel',
        'current',
        'sparse',
        'range',
        ...(grouped ? ['cancel-batch', 'long-sparse'] : []),
        'all',
      ]
    : ['cancel', 'range', 'all']) {
    await app.evaluate(({ webContents }, url) => {
      webContents
        .getAllWebContents()
        .find((wc) => wc.getURL() === url)!
        .send('menu:command', 'print')
    }, page.url())
    const dialog = page.locator('.print-dialog')
    await expect(dialog.locator('.print-preview-zoom > .pv-page')).toHaveCount(1)
    await expect(page.locator('.pagination-preview')).toHaveCount(1)
    await expect(previewPages).toHaveCount(count)
    const activePages = page.locator('.pagination-preview .pv-page:has(> .pv-sheet)')
    if (count > 10) {
      await expect(activePages).toHaveCount(1)
      await expect(activePages).toHaveAttribute('data-pv-page', '0')
      if (job === 'current' || job === 'cancel') {
        await dialog.locator('.print-preview-nav button').last().click()
        await expect(dialog.locator('.print-preview-zoom > .pv-page')).toHaveAttribute(
          'data-pv-page',
          '1',
        )
        await expect(activePages).toHaveCount(1)
        await expect(activePages).toHaveAttribute('data-pv-page', '1')
      }
    }
    if (job === 'cancel') {
      await page.keyboard.press('Escape')
    } else {
      if (job === 'current') {
        await dialog.locator('input[name=print-range]').nth(1).check()
      } else if (job === 'range' || job === 'sparse' || job === 'long-sparse') {
        await dialog.locator('input[name=print-range]').nth(2).check()
        await dialog
          .locator('.print-range-input')
          .fill(job === 'sparse' ? `1,${count}` : job === 'long-sparse' ? `1,3-${count}` : '2-3')
      }
      if (job === 'cancel-batch') {
        await app.evaluate(() => Reflect.set(globalThis, 'pausePhysicalBatch', true))
      }
      await dialog.locator('.modal-actions button.primary').click()
      if (job === 'cancel-batch') {
        await expect
          .poll(() => app.evaluate(() => typeof Reflect.get(globalThis, 'releasePhysicalBatch')))
          .toBe('function')
        await expect(activePages).toHaveCount(10)
        await expect(dialog.locator('.modal-actions button').first()).toBeEnabled()
        await page.keyboard.press('Escape')
        await app.evaluate(() => Reflect.get(globalThis, 'releasePhysicalBatch')())
      }
    }
    await expect(dialog).toHaveCount(0)
    await expect(page.locator('.pagination-preview')).toHaveCount(0)
    if (job === 'cancel-batch') {
      expect(await app.evaluate(() => Reflect.has(globalThis, 'testPrinterJob'))).toBe(false)
    } else if (job !== 'cancel') {
      const all = Array.from({ length: count }, (_, i) => i)
      const indices =
        job === 'current'
          ? [1]
          : job === 'range'
            ? [1, 2]
            : job === 'sparse'
              ? [0, count - 1]
              : job === 'long-sparse'
                ? all.filter((i) => i !== 1)
                : all
      let encoded: string[]
      if (grouped && indices.length > 10) {
        const result = await app.evaluate(
          () =>
            Reflect.get(globalThis, 'testPrinterJob') as {
              parts: string[]
              mounted: number[][]
              job: { deviceName: string }
              paper: { widthTwips: number; heightTwips: number }
            },
        )
        expect(result.mounted).toEqual([indices.slice(0, 10), indices.slice(10)])
        expect(result.paper).toEqual({ widthTwips: 11906, heightTwips: 16838 })
        expect(result.job.deviceName).toBe('')
        encoded = result.parts
      } else {
        encoded = [await app.evaluate(() => Reflect.get(globalThis, 'testPrintedPdf') as string)]
        if (count > 10)
          expect(
            await app.evaluate(() => Reflect.get(globalThis, 'testMountedPrintPages')),
          ).toEqual(indices)
      }
      let pageIndex = 0
      for (const part of encoded) {
        const printed = getDocument({ data: new Uint8Array(Buffer.from(part, 'base64')) })
        try {
          const pdf = await printed.promise
          for (let i = 1; i <= pdf.numPages; i++) {
            if (count > 10) {
              const sheet = await pdf.getPage(i)
              const content = await sheet.getTextContent()
              expect(
                content.items.flatMap((item) => ('str' in item ? [item.str] : [])).join(''),
              ).toContain(labels![indices[pageIndex]])
              if (grouped && indices.length > 10) {
                expect(Math.abs(sheet.view[2] - 595.3)).toBeLessThan(1)
                expect(Math.abs(sheet.view[3] - 841.9)).toBeLessThan(1)
              }
            }
            pageIndex++
          }
        } finally {
          await printed.destroy()
        }
      }
      expect(pageIndex).toBe(indices.length)
    }
  }
}

test('repeated default-editor print jobs release their sheets', async () => {
  const source = join(__dirname, '../apps/docs/tests/pagination-corpus/docx/07-page-breaks.docx')
  const launched = await launchShell({
    openFile: source,
    onboardingSeen: true,
    videoDir: 'docs-default-output',
    recordVideo: false,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://docs/index')
    const body = page.locator('.editor-scroll')
    await body.evaluate((el) => {
      el.scrollTop = el.scrollHeight
    })
    await expect(body.locator('.doc-page').filter({ hasText: '第三页' }).last()).toBeVisible()
    await body.evaluate((el) => {
      el.scrollTop = 0
    })
    await checkRepeatedPrint(launched.app, page, 3)
  } finally {
    await closeAndSaveVideo(launched, 'docs-default-output')
    await rm(launched.userDataDir, { recursive: true, force: true })
  }
})

test('print navigation yields its sheets to export and pending print preparation can be canceled', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'docs-print-ownership-'))
  const source = join(dir, 'print.docx')
  await writeFile(
    source,
    await buildDocx({
      bodyXml: Array.from(
        { length: 12 },
        (_, i) =>
          `<w:p>${i ? '<w:pPr><w:pageBreakBefore/></w:pPr>' : ''}<w:r><w:t>Print sheet ${i + 1}</w:t></w:r>${i === 11 ? '<w:ins w:id="1" w:author="Reviewer"><w:r><w:t>Frozen inserted text</w:t></w:r></w:ins>' : ''}</w:p>`,
      ).join(''),
    }),
  )
  const userDataDir = join(dir, 'profile')
  await mkdir(userDataDir)
  const launched = await launchShell({
    userDataDir,
    openFile: source,
    onboardingSeen: true,
    recordVideo: false,
    videoDir: 'docs-print-ownership',
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://docs/index')
    await expect(page.locator('.status-page')).toContainText('of 12')
    const body = page.locator('.editor-scroll')
    await body.evaluate((el) => {
      el.scrollTop = el.scrollHeight
    })
    await expect(
      body.locator('.doc-page').filter({ hasText: 'Print sheet 12' }).last(),
    ).toBeVisible()
    await body.evaluate((el) => {
      el.scrollTop = 0
    })
    await expect(page.locator('.status-page')).toHaveText('Page 1 of 12')
    const canvas = body.locator('[data-model-viewport] > div').first()
    const canvasHeight = () => canvas.evaluate((el: HTMLElement) => el.style.height)
    const dialog = page.locator('.print-dialog')
    const active = page.locator('.pagination-preview .pv-page:has(> .pv-sheet)')
    const open = async () => {
      await launched.app.evaluate(({ webContents }, url) => {
        webContents
          .getAllWebContents()
          .find((wc) => wc.getURL() === url)!
          .send('menu:command', 'print')
      }, page.url())
      await expect(dialog.locator('.print-preview-zoom .pv-sheet')).toHaveCount(1)
    }
    await open()
    const next = dialog.locator('.print-preview-nav button').last()
    const browsing = String(Number(await active.getAttribute('data-pv-page')) + 1)
    await next.click()
    await expect(active).toHaveAttribute('data-pv-page', browsing)
    await launched.app.evaluate(
      ({ webContents, dialog, ipcMain }, { url, filePath }) => {
        // Exercise the direct native route when the driver paper is unavailable.
        ipcMain.removeHandler('docs:get-print-paper')
        ipcMain.handle('docs:get-print-paper', () => null)
        const docs = webContents.getAllWebContents().find((wc) => wc.getURL() === url)!
        dialog.showSaveDialog = async () => {
          await new Promise<void>((resolve) => Reflect.set(globalThis, 'finishPdfSave', resolve))
          return { canceled: false, filePath }
        }
        const capture = docs.printToPDF.bind(docs)
        let pause = true
        docs.printToPDF = async (options) => {
          if (pause) {
            pause = false
            await new Promise<void>((resolve) =>
              Reflect.set(globalThis, 'releasePrintChunk', resolve),
            )
          }
          return capture(options)
        }
        Reflect.set(globalThis, 'nativePrints', 0)
        docs.print = (_opts, callback) => {
          Reflect.set(
            globalThis,
            'nativePrints',
            Number(Reflect.get(globalThis, 'nativePrints')) + 1,
          )
          Reflect.set(globalThis, 'finishNativePrint', () => callback?.(true, ''))
        }
      },
      { url: page.url(), filePath: join(dir, 'out.pdf') },
    )
    const exporting = page.evaluate(() => (window as OutputWindow).__exportPdf())
    await expect(active).toHaveCount(10)
    await expect(next).toBeDisabled()
    await next.evaluate((button: HTMLButtonElement) => button.click())
    await expect(active).toHaveCount(10)
    await expect
      .poll(() => launched.app.evaluate(() => typeof Reflect.get(globalThis, 'releasePrintChunk')))
      .toBe('function')
    const invalidateCoveredCanvas = async (marker: string) => {
      await expect(page.locator('.app[data-pv-exporting]')).toHaveCount(1)
      const previousHeight = await canvasHeight()
      expect(parseFloat(previousHeight)).toBeGreaterThan(0)
      await page.evaluate(async (text) => {
        const editor = Reflect.get(window, '__aidocs').editor
        editor.commands.insertContentAt(editor.state.doc.content.size, {
          type: 'docParagraph',
          attrs: { pageBreakBefore: true },
          content: [{ type: 'text', text }],
        })
        Reflect.get(window, '__setRevisionDisplay')('original')
        document.fonts.dispatchEvent(new Event('loadingdone'))
        // Let the live editor's edit and font debounces expire while the real
        // capture is paused. The print source already owns its frozen sheets.
        await new Promise((resolve) => setTimeout(resolve, 900))
      }, marker)
      return {
        layoutUnchanged: (await canvasHeight()) === previousHeight,
        parked: (await page.locator('.app[data-pv-exporting]').count()) === 1,
      }
    }
    const expectResumedCanvas = async (marker: string, total: number) => {
      await expect(page.locator('.status-page')).toHaveText(new RegExp(`of ${total}$`))
      expect(
        await page.evaluate(() => Reflect.get(window, '__aidocs').editor.state.doc.textContent),
      ).toContain(marker)
    }
    const duringPrint = await invalidateCoveredCanvas('Edited during print capture.')
    await launched.app.evaluate(() => Reflect.get(globalThis, 'releasePrintChunk')())
    await expect
      .poll(() => launched.app.evaluate(() => typeof Reflect.get(globalThis, 'finishPdfSave')))
      .toBe('function')
    await expect(dialog.locator('.modal-actions button').first()).toBeDisabled()
    await page.keyboard.press('Escape')
    await expect(dialog).toBeVisible()
    await launched.app.evaluate(() => Reflect.get(globalThis, 'finishPdfSave')())
    expect(await exporting).toBe(true)
    expect(duringPrint).toEqual({ layoutUnchanged: true, parked: true })
    await expectResumedCanvas('Edited during print capture.', 13)
    await expect(page.locator('.app')).toHaveClass(/rev-display-original/)
    await expect(next).toBeEnabled()
    await expect(active).toHaveAttribute('data-pv-page', browsing)
    await expect(dialog.locator('.print-preview-zoom > .pv-page')).toHaveAttribute(
      'data-pv-page',
      browsing,
    )
    const { getDocument } = await import('pdfjs-dist/legacy/build/pdf.mjs')
    const task = getDocument({ data: new Uint8Array(await readFile(join(dir, 'out.pdf'))) })
    try {
      const pdf = await task.promise
      expect(pdf.numPages).toBe(12)
      for (let i = 1; i <= 12; i++) {
        const text = await (await pdf.getPage(i)).getTextContent()
        const content = text.items.flatMap((item) => ('str' in item ? [item.str] : [])).join('')
        expect(content).toContain(`Print sheet ${i}`)
        expect(content).not.toContain('Edited during print capture.')
        if (i === 12) expect(content).toContain('Frozen inserted text')
      }
    } finally {
      await task.destroy()
    }
    const stallImage = () =>
      page.locator('.pagination-preview .pv-scroll').evaluate(async (root) => {
        // Expose an unresolved image to the real print readiness listener.
        const img = new Image()
        const loaded = new Promise<void>((resolve) => {
          img.onload = () => resolve()
        })
        img.className = 'stalled-print-fixture'
        root.append(img)
        img.src =
          'data:image/svg+xml,<svg xmlns="http://www.w3.org/2000/svg" width="1" height="1"/>'
        await loaded
        Object.defineProperty(img, 'complete', { value: false })
      })
    // Reopen against the edited document before stalling its current preview.
    await dialog.locator('.modal-actions button').first().click()
    await open()
    if ((await active.getAttribute('data-pv-page')) !== browsing) await next.click()
    await stallImage()
    const canceledExport = page.evaluate(() => (window as OutputWindow).__exportPdf())
    // The capture is still suspended if an intermediate assertion fails.
    void canceledExport.catch(() => {})
    await expect(active).toHaveCount(10)
    const beforeCancel = await invalidateCoveredCanvas('Edited before cancellation.')
    await expect(dialog.locator('.modal-actions button').first()).toBeEnabled()
    await page.keyboard.press('Escape')
    expect(await canceledExport).toBe(false)
    expect(beforeCancel).toEqual({ layoutUnchanged: true, parked: true })
    await expectResumedCanvas('Edited before cancellation.', 14)
    await page.locator('.stalled-print-fixture').evaluate((img) => {
      img.remove()
      img.dispatchEvent(new Event('error'))
    })
    await expect(dialog.locator('.print-preview-zoom > .pv-page')).toHaveAttribute(
      'data-pv-page',
      browsing,
    )
    await dialog.locator('.modal-actions button').first().click()
    for (const action of ['cancel', 'escape', 'backdrop']) {
      await open()
      await stallImage()
      await dialog.locator('.modal-actions button.primary').click()
      await expect(active).toHaveCount(14)
      await expect(dialog.locator('.modal-actions button.primary')).toBeDisabled()
      const cancel = dialog.locator('.modal-actions button').first()
      await expect(cancel).toBeEnabled()
      if (action === 'cancel') await cancel.click()
      else if (action === 'escape') await page.keyboard.press('Escape')
      else
        await page.locator('.modal-backdrop:has(.print-dialog)').click({ position: { x: 2, y: 2 } })
      await expect(dialog).toHaveCount(0)
      await expect(page.locator('.pagination-preview')).toHaveCount(0)
    }
    expect(await launched.app.evaluate(() => Reflect.get(globalThis, 'nativePrints'))).toBe(0)
    await open()
    await dialog.locator('.modal-actions button.primary').click()
    await expect(dialog.locator('.modal-actions button').first()).toBeDisabled()
    await page.keyboard.press('Escape')
    await expect(dialog).toBeVisible()
    expect(await launched.app.evaluate(() => Reflect.get(globalThis, 'nativePrints'))).toBe(1)
    await launched.app.evaluate(() => Reflect.get(globalThis, 'finishNativePrint')())
    await expect(dialog).toHaveCount(0)
  } finally {
    await closeAndSaveVideo(launched, 'docs-print-ownership')
    await rm(dir, { recursive: true, force: true, maxRetries: 8, retryDelay: 100 })
  }
})

test('full document output includes offscreen pages and unsaved edits in the paged editor', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'docs-viewport-output-'))
  const source = join(dir, 'pages.docx')
  const labels = [
    'Alpha',
    'Bravo',
    'Charlie',
    'Delta',
    'Echo',
    'Foxtrot',
    'Golf',
    'Hotel',
    'India',
    'Juliet',
    'Kilo',
    'Lima',
  ]
  const file = await buildDocx({
    bodyXml: labels
      .map((label, i) => {
        let run = `<w:r><w:t>${label}</w:t></w:r>`
        if (i === 1) run = `<w:hyperlink w:anchor="LastPage">${run}</w:hyperlink>`
        if (i === labels.length - 1)
          run = `<w:bookmarkStart w:id="1" w:name="LastPage"/>${run}<w:bookmarkEnd w:id="1"/>`
        return `<w:p>${i ? '<w:pPr><w:pageBreakBefore/></w:pPr>' : ''}${run}</w:p>`
      })
      .join(''),
  })
  await writeFile(source, file)
  const userDataDir = join(dir, 'profile')
  await mkdir(userDataDir)
  const launched = await launchShell({
    userDataDir,
    onboardingSeen: true,
    videoDir: 'docs-viewport-output',
    recordVideo: false,
  })
  try {
    await launched.app.context().addInitScript(() => {
      if (location.hostname === 'docs')
        sessionStorage.setItem('foraoffice.docs.modelViewport', 'isolated')
    })
    await launched.page.evaluate(
      (p) =>
        (
          window as unknown as { aiOffice: { openPath(path: string): Promise<void> } }
        ).aiOffice.openPath(p),
      source,
    )
    const page = await waitForPageWithUrl(launched.app, '://docs/index')
    const surface = page.locator('[data-model-viewport][aria-busy="false"]')
    const first = surface.locator('[contenteditable=true] p', { hasText: 'Alpha' }).first()
    await first.click()
    await page.keyboard.press('Home')
    await page.keyboard.insertText('Unsaved ')
    await expect(first).toContainText('Unsaved Alpha')
    await expect(surface.locator('[contenteditable=true] p', { hasText: 'Echo' })).toHaveCount(0)

    await launched.app.evaluate(
      ({ dialog }, paths) => {
        dialog.showSaveDialog = async (_parent, opts) => ({
          canceled: false,
          filePath: String(opts?.defaultPath).endsWith('.html') ? paths.html : paths.pdf,
        })
        dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [paths.dir] })
      },
      { dir, html: join(dir, 'out.html'), pdf: join(dir, 'out.pdf') },
    )
    expect(await page.evaluate(() => (window as OutputWindow).__aidocs.exportHtmlTo())).toBe(true)
    const html = await readFile(join(dir, 'out.html'), 'utf8')
    // The default exporter serializes the editor root's computed line-break.
    // Read the declaration verbatim because Chromium computes a legacy value
    // on editing hosts that its unprefixed CSS parser does not accept as input.
    const rootLineBreak = await page.evaluate((raw) => {
      const style = new DOMParser()
        .parseFromString(raw, 'text/html')
        .querySelector('.doc')
        ?.getAttribute('style')
      return /(?:^|;)line-break:([^;]+)/.exec(style ?? '')?.[1] ?? 'auto'
    }, html)
    expect(rootLineBreak).toBe(
      await first.evaluate((el) => getComputedStyle(el.closest('.ProseMirror')!).lineBreak),
    )
    const paragraphs = await page.evaluate(
      (raw) =>
        Array.from(
          new DOMParser().parseFromString(raw, 'text/html').querySelectorAll('p'),
          (p) => p.textContent,
        ),
      html,
    )
    const expected = ['Unsaved Alpha', ...labels.slice(1)]
    expect.soft(paragraphs).toEqual(expected)

    // A background export mounts only the active group. Its PDF link crosses
    // the group boundary, so its source and destination never coexist on paper.
    const groups = await page.evaluate(async () => {
      const mounted: string[] = []
      const observer = new MutationObserver(() => {
        const pages = Array.from(
          document.querySelectorAll<HTMLElement>('.pagination-preview .pv-page:has(> .pv-sheet)'),
          (el) => el.dataset.pvPage,
        ).join(',')
        if (pages && mounted.at(-1) !== pages) mounted.push(pages)
      })
      observer.observe(document.body, { subtree: true, childList: true })
      try {
        return { ok: await (window as OutputWindow).__exportPdf(), mounted }
      } finally {
        observer.disconnect()
      }
    })
    expect(groups).toEqual({ ok: true, mounted: ['0,1,2,3,4,5,6,7,8,9', '10,11'] })
    const { getDocument } = await import('pdfjs-dist/legacy/build/pdf.mjs')
    const groupedTask = getDocument({ data: new Uint8Array(await readFile(join(dir, 'out.pdf'))) })
    try {
      const pdf = await groupedTask.promise
      expect(pdf.numPages).toBe(labels.length)
      const links = (await (await pdf.getPage(2)).getAnnotations()).filter(
        (a) => a.subtype === 'Link',
      )
      expect(links).toHaveLength(1)
      expect(await pdf.getPageIndex(links[0].dest[0])).toBe(labels.length - 1)
    } finally {
      await groupedTask.destroy()
    }

    // Independent exports must pick up host edits made while a frozen preview is visible.
    expect(
      await page.evaluate(() => (window as OutputWindow).__aidocs.editor.commands.undo()),
    ).toBe(true)
    await page.evaluate(() => (window as OutputWindow).__openPagePreview())
    const previewPages = page.locator('.pagination-preview .pv-page')
    await expect(previewPages).toHaveCount(labels.length)
    await expect(previewPages.first()).not.toContainText('Unsaved')
    expect(
      await page.evaluate(() => (window as OutputWindow).__aidocs.editor.commands.redo()),
    ).toBe(true)
    // A frozen preview can defer settling the live pagination. The visible
    // editing surface should still show the committed redo immediately.
    await expect(
      page.locator('[data-model-viewport] [contenteditable=true] p', { hasText: 'Alpha' }).first(),
    ).toHaveText('Unsaved Alpha')
    await expect(previewPages.first()).not.toContainText('Unsaved')
    expect(await page.evaluate(() => (window as OutputWindow).__exportPdf())).toBe(true)
    const task = getDocument({ data: new Uint8Array(await readFile(join(dir, 'out.pdf'))) })
    const pdf = await task.promise
    try {
      expect(pdf.numPages).toBe(expected.length)
      for (const [i, label] of expected.entries()) {
        const text = await (await pdf.getPage(i + 1)).getTextContent()
        expect(
          text.items
            .flatMap((item) => ('str' in item ? [item.str] : []))
            .join('')
            .replace(/\s/g, ''),
        ).toContain(label.replace(/\s/g, ''))
      }
    } finally {
      await task.destroy()
    }
    expect(await page.evaluate(() => (window as OutputWindow).__exportImages())).toBe(true)
    expect((await readdir(dir)).filter((name) => name.endsWith('.png'))).toHaveLength(
      expected.length,
    )
    await page.keyboard.press('Escape')
    await expect(previewPages).toHaveCount(0)
    await checkRepeatedPrint(launched.app, page, labels.length, labels)
    expect(
      await page.evaluate(() => (window as OutputWindow).__aidocs.editor.commands.undo()),
    ).toBe(true)
    await expect(first).toHaveText('Alpha')
    expect(new Uint8Array(await readFile(source))).toEqual(file)
  } finally {
    await closeAndSaveVideo(launched, 'docs-viewport-output')
    await rm(dir, { recursive: true, force: true })
  }
})

// The isolated editor measures in another renderer. Make its completed one-page
// layout disagree with the actual output layout in a small, deterministic fixture.
for (const authored of [true, false]) {
  test(`${authored ? 'paged' : 'default'} TOC uses the pages printed for this revision`, async () => {
    const dir = await mkdtemp(join(tmpdir(), 'docs-output-toc-'))
    const source = join(dir, 'toc.docx')
    const path = join(dir, 'pages.pdf')
    const title = 'Output destination'
    const fieldXml = generateTocFieldXml([{ level: 1, text: title, pageNo: 19 }]).join('')
    // Default mode's bookmark field can update its displayed page independently
    // of the untitled bookmark's stored TOC result in the model.
    const toc = authored
      ? fieldXml
      : fieldXml.replace(
          `<w:t xml:space="preserve">${title}</w:t></w:r>`,
          `<w:t xml:space="preserve">${title}</w:t></w:r><w:hyperlink w:anchor="OutputTarget"><w:r><w:t/></w:r></w:hyperlink>`,
        )
    const table = (content: string) =>
      `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/></w:tcPr>${content}</w:tc></w:tr></w:tbl>`
    const nested = table(table('<w:p><w:r><w:t>Cell value</w:t></w:r></w:p>') + '<w:p/>')
    await writeFile(
      source,
      await buildDocx({
        bodyXml:
          toc +
          (authored ? '' : nested) +
          Array.from(
            { length: 6 },
            (_, i) =>
              `<w:p><w:r><w:t>Spacer ${i}${i === 3 ? '\u4e2d\uff0c\u6587\u3002' : ''}</w:t></w:r></w:p>`,
          ).join('') +
          (authored
            ? `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>${title}</w:t></w:r></w:p>`
            : '<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:bookmarkStart w:id="1" w:name="OutputTarget"/><w:r><w:t>Bookmarked item</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>') +
          '<w:p><w:r><w:t>ENDMARKER</w:t></w:r></w:p>',
      }),
    )
    const userDataDir = join(dir, 'profile')
    await mkdir(userDataDir)
    const launched = await launchShell({
      userDataDir,
      onboardingSeen: true,
      recordVideo: false,
      videoDir: 'docs-output-toc',
    })
    try {
      if (authored)
        await launched.app.context().addInitScript(() => {
          if (location.hostname === 'docs')
            sessionStorage.setItem('foraoffice.docs.modelViewport', 'isolated')
        })
      await launched.page.evaluate(
        (p) =>
          (
            window as unknown as { aiOffice: { openPath(p: string): Promise<void> } }
          ).aiOffice.openPath(p),
        source,
      )
      const page = await waitForPageWithUrl(launched.app, '://docs/index')
      const viewport = page.locator(
        authored ? '[data-model-viewport][aria-busy="false"]' : '.editor-scroll',
      )
      await expect(viewport.locator('.doc-toc-page').first()).toHaveText('19')
      const htmlPath = join(dir, 'document.html')
      await launched.app.evaluate(
        ({ dialog }, files) => {
          dialog.showSaveDialog = async (_window, opts) => ({
            canceled: false,
            filePath: String(opts?.defaultPath).endsWith('.html') ? files.htmlPath : files.path,
          })
        },
        { htmlPath, path },
      )
      const htmlToc = async () => {
        const capture = await page.evaluate(async () => {
          const computed = window.getComputedStyle
          const roots = new Set<Element>()
          let peak = 0
          window.getComputedStyle = function (el, pseudo) {
            if (
              el.matches('.ProseMirror.measuring-natural') &&
              el.closest('[data-model-measure]')
            ) {
              roots.add(el)
              peak = Math.max(
                peak,
                document.querySelectorAll('[data-model-measure] .ProseMirror').length,
              )
            }
            return computed.call(window, el, pseudo)
          }
          try {
            return {
              ok: await (window as OutputWindow).__aidocs.exportHtmlTo(),
              roots: roots.size,
              peak,
            }
          } finally {
            window.getComputedStyle = computed
          }
        })
        expect(capture.ok).toBe(true)
        expect(capture.peak).toBe(1)
        expect(capture.roots).toBeGreaterThanOrEqual(authored ? 2 : 1)
        return page.evaluate(
          async (source) => {
            const frame = document.createElement('iframe')
            frame.style.cssText = 'position:fixed;left:-10000px;width:1100px;height:760px'
            const ready = new Promise<void>((resolve) =>
              frame.addEventListener('load', () => resolve(), { once: true }),
            )
            frame.srcdoc = source
            document.body.append(frame)
            try {
              await ready
              const body = frame.contentDocument!.body
              const title = [...body.querySelectorAll('span')].find(
                (el) => !el.childElementCount && el.textContent === 'Output destination',
              )!
              const line = title.nextElementSibling!.firstElementChild!
              const dots = line.firstElementChild!
              const number = dots.nextElementSibling!
              const a = title.getBoundingClientRect(),
                b = number.getBoundingClientRect()
              return {
                buffered: body.textContent?.includes('Cell value buffered'),
                display: number.textContent,
                gap: dots.getBoundingClientRect().width,
                overflow: frame.contentWindow!.getComputedStyle(dots).overflowX,
                sameLine: a.top < b.bottom && b.top < a.bottom,
              }
            } finally {
              frame.remove()
            }
          },
          await readFile(htmlPath, 'utf8'),
        )
      }
      const storedToc = () =>
        page.evaluate(() => {
          const editor = (
            window as unknown as {
              __aidocs: {
                editor: {
                  getJSON(): {
                    content: { attrs?: { fieldDisplay?: { kind?: string; right?: string } } }[]
                  }
                }
              }
            }
          ).__aidocs.editor
          return editor
            .getJSON()
            .content.map((n) => n.attrs?.fieldDisplay)
            .find((f) => f?.kind === 'tocLine')?.right
        })
      if (authored)
        await page.addStyleTag({
          content: `
      [data-model-measure] p:is([data-idx="1"],[data-idx="2"],[data-idx="3"],[data-idx="4"],[data-idx="5"],[data-idx="6"]),
      .pagination-preview p:is([data-idx="1"],[data-idx="2"],[data-idx="3"],[data-idx="4"],[data-idx="5"],[data-idx="6"]) { min-height: 240px }
    `,
        })
      const { getDocument } = await import('pdfjs-dist/legacy/build/pdf.mjs')
      for (const dirty of [false, true]) {
        if (dirty && !authored) {
          const cell = viewport.locator('.doc-nested-table td[contenteditable=true]').first()
          await cell.focus()
          // Place the caret explicitly. End scrolls on macOS without moving this cell's caret.
          await cell.evaluate((element) => {
            const walker = document.createTreeWalker(element, NodeFilter.SHOW_TEXT)
            for (let node = walker.nextNode(); node; node = walker.nextNode()) {
              if (node.textContent !== 'Cell value') continue
              const end = node.textContent.length
              document.getSelection()!.setBaseAndExtent(node, end, node, end)
              document.dispatchEvent(new Event('selectionchange'))
              return
            }
            throw new Error('Missing nested cell fixture text')
          })
          await expect
            .poll(() =>
              cell.evaluate((element) => {
                const selected = element.ownerDocument.getSelection()
                return (
                  selected?.isCollapsed &&
                  selected.anchorNode?.textContent === 'Cell value' &&
                  selected.anchorOffset === 'Cell value'.length
                )
              }),
            )
            .toBe(true)
          await page.keyboard.insertText(' buffered')
          await expect(cell).toContainText('Cell value buffered')
          expect(
            await cell.evaluate(
              (el) => el === document.activeElement || el.contains(document.activeElement),
            ),
          ).toBe(true)
          expect(
            await page.evaluate(() =>
              JSON.stringify(
                (
                  window as unknown as { __aidocs: { editor: { getJSON(): unknown } } }
                ).__aidocs.editor.getJSON(),
              ).includes('Cell value buffered'),
            ),
          ).toBe(false)
        } else if (dirty) {
          const first = viewport
            .locator('[contenteditable=true] p', { hasText: 'Spacer 0' })
            .first()
          await first.click()
          await page.keyboard.press('End')
          await page.keyboard.insertText(' edited')
          await expect(viewport).toContainText('edited')
        }
        if (authored) {
          await expect(page.locator('.status-page')).toHaveText('Page 1 of 1')
          // The count is the same on both revisions. Wait for the live
          // field to reflect the edit before comparing it across export.
          await expect.poll(storedToc).toBe(dirty ? '1' : '19')
        }
        const before = await storedToc()
        const coldHtml = await htmlToc()
        expect(await storedToc()).toBe(before)
        if (!authored) expect(coldHtml.buffered).toBe(dirty)
        expect(await page.evaluate(() => (window as OutputWindow).__exportPdf())).toBe(true)
        const pdf = getDocument({ data: new Uint8Array(await readFile(path)) })
        try {
          const document = await pdf.promise
          expect(document.numPages).toBeGreaterThan(1)
          const texts: string[][] = []
          for (let i = 1; i <= document.numPages; i++) {
            const text = await (await document.getPage(i)).getTextContent()
            texts.push(text.items.flatMap((v) => ('str' in v ? [v.str.trim()] : [])))
          }
          const headingPage =
            texts.findIndex((lines) => lines.some((s) => s.includes('ENDMARKER'))) + 1
          expect(headingPage).toBeGreaterThan(1)
          expect(coldHtml.display).toBe(String(dirty ? headingPage : 19))
          expect(coldHtml.gap).toBeGreaterThan(24)
          expect(coldHtml.sameLine).toBe(true)
          expect(['clip', 'hidden']).toContain(coldHtml.overflow)
          expect(await htmlToc()).toEqual(coldHtml)
          expect(texts[0].join('')).toMatch(
            new RegExp(`Output destination\\.+${dirty ? headingPage : 19}(?:\\D|$)`),
          )
        } finally {
          await pdf.destroy()
        }
      }
      if (!authored) {
        await page.evaluate(() => (window as OutputWindow).__openPagePreview())
        const sheets = page.locator('.pagination-preview .pv-sheet')
        await expect(sheets.first()).toBeVisible()
        await page.evaluate(() => {
          const editor = (
            window as unknown as {
              __aidocs: {
                editor: {
                  state: { doc: { content: { size: number } } }
                  commands: { insertContentAt(pos: number, content: string): boolean }
                }
              }
            }
          ).__aidocs.editor
          editor.commands.insertContentAt(
            editor.state.doc.content.size,
            '<p>Revision after opening preview</p>',
          )
        })
        expect(await page.evaluate(() => (window as OutputWindow).__exportPdf())).toBe(true)
        await expect(sheets.last()).toContainText('Revision after opening preview')
        const capture = await sheets.first().elementHandle()
        expect(await page.evaluate(() => (window as OutputWindow).__exportPdf())).toBe(true)
        expect(
          await sheets.first().evaluate((sheet, previous) => sheet === previous, capture),
        ).toBe(true)
        const printed = getDocument({ data: new Uint8Array(await readFile(path)) })
        try {
          const document = await printed.promise
          const last = await (await document.getPage(document.numPages)).getTextContent()
          expect(last.items.flatMap((item) => ('str' in item ? item.str : [])).join('')).toContain(
            'Revision after opening preview',
          )
        } finally {
          await printed.destroy()
        }
      }
    } finally {
      await closeAndSaveVideo(launched, 'docs-output-toc')
      await rm(dir, { recursive: true, force: true, maxRetries: 8, retryDelay: 100 })
    }
  })
}
