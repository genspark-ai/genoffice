import { createHash } from 'node:crypto'
import { mkdir, mkdtemp, readFile, readdir, rename, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { expect, test } from '@playwright/test'
import { PNG } from 'pngjs'
import { inlinePictureDrawingXml } from '../packages/docx-engine/src/generate'
import { buildDocx } from '../packages/docx-engine/tests/helpers/build-docx'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'

function pixels(bytes: Buffer) {
  const { width, height, data } = PNG.sync.read(bytes)
  return { width, height, rgba: createHash('sha256').update(data).digest('hex') }
}

for (const authored of [false, true])
  test(`${authored ? 'paged' : 'default'} image export rasterizes mixed paper in isolated batches with the complete PDF's pixels`, async () => {
    const dir = await mkdtemp(join(tmpdir(), 'docs-raster-e2e-'))
    const source = join(dir, 'mixed.docx'),
      pdf = join(dir, 'reference.pdf')
    const portrait =
      '<w:sectPr><w:pgSz w:w="6120" w:h="7920"/><w:pgMar w:top="480" w:bottom="480" w:left="480" w:right="480"/></w:sectPr>'
    const landscape = portrait.replace(
      'w:w="6120" w:h="7920"',
      'w:w="7920" w:h="6120" w:orient="landscape"',
    )
    await writeFile(
      source,
      await buildDocx({
        bodyXml: Array.from(
          { length: 12 },
          (_, i) =>
            `<w:p><w:pPr>${i > 0 && i < 11 ? '<w:pageBreakBefore/>' : ''}${i === 10 ? portrait : ''}</w:pPr><w:r><w:rPr><w:color w:val="852580"/></w:rPr><w:t>Page ${i + 1} in color</w:t></w:r>${i === 11 ? `<w:r>${inlinePictureDrawingXml({ rId: 'rId10', docPrId: 1, widthPx: 37, heightPx: 22 })}</w:r>` : ''}</w:p>`,
        ).join(''),
        sectPrXml: landscape,
        withImage: true,
      }),
    )
    await mkdir(join(dir, 'profile'))
    const app = await launchShell({
      userDataDir: join(dir, 'profile'),
      onboardingSeen: true,
      recordVideo: false,
      videoDir: 'docs-image-raster',
    })
    try {
      if (authored)
        await app.app.context().addInitScript(() => {
          if (location.hostname === 'docs')
            sessionStorage.setItem('foraoffice.docs.modelViewport', 'isolated')
        })
      await app.page.evaluate((p) => Reflect.get(window, 'aiOffice').openPath(p), source)
      const editor = await waitForPageWithUrl(app.app, '://docs/index')
      await expect(
        editor
          .locator(
            authored ? '[data-model-viewport][aria-busy="false"]' : '.editor-scroll .ProseMirror',
          )
          .first(),
      ).toContainText('Page 1')
      await app.app.evaluate(
        ({ dialog, app }, paths) => {
          dialog.showSaveDialog = async () => ({ canceled: false, filePath: paths.pdf })
          dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [paths.dir] })
          const pids: number[] = []
          Reflect.set(globalThis, 'rasterPids', pids)
          app.on('web-contents-created', (_event, wc) =>
            wc.once('did-finish-load', () => {
              if (wc.getURL().includes('/image-raster.html')) pids.push(wc.getOSProcessId())
            }),
          )
        },
        { pdf, dir },
      )
      expect(await editor.evaluate(() => Reflect.get(window, '__exportPdf')())).toBe(true)
      expect(await editor.evaluate(() => Reflect.get(window, '__exportImages')())).toBe(true)
      const pids = await app.app.evaluate(
        ({ webContents }, url) => ({
          workers: Reflect.get(globalThis, 'rasterPids') as number[],
          editor: webContents
            .getAllWebContents()
            .find((w) => w.getURL() === url)!
            .getOSProcessId(),
          active: webContents
            .getAllWebContents()
            .filter((w) => w.getURL().includes('/image-raster.html')).length,
        }),
        editor.url(),
      )
      expect(pids.workers.length).toBeGreaterThan(1)
      expect(pids.workers).not.toContain(pids.editor)
      expect(pids.active).toBe(0)
      const names = (await readdir(dir)).filter((n) => n.endsWith('.png')).sort()
      expect(names).toEqual(
        Array.from({ length: 12 }, (_, i) => `mixed-${String(i + 1).padStart(2, '0')}.png`),
      )
      expect((await readdir(dir)).filter((n) => n.startsWith('.fora-images-'))).toEqual([])
      const reference = await app.app.evaluate(
        async ({ BrowserWindow }, args) => {
          const win = new BrowserWindow({
            show: false,
            webPreferences: {
              preload: args.preload,
              sandbox: true,
              contextIsolation: true,
              backgroundThrottling: false,
            },
          })
          try {
            const pages: string[] = []
            win.webContents.ipc.handle('docs:raster-input', () => ({
              data: Buffer.from(args.data, 'base64'),
              pages: args.count,
            }))
            win.webContents.ipc.handle(
              'docs:raster-page',
              (_event, page: number, bytes: Uint8Array) => {
                pages[page - 1] = Buffer.from(bytes).toString('base64')
              },
            )
            await win.loadURL(args.url)
            await win.webContents.executeJavaScript('window.rasterizeBatch()')
            return pages
          } finally {
            win.destroy()
          }
        },
        {
          preload: join(__dirname, '../apps/docs/out/preload/image-raster.js'),
          url: new URL('image-raster.html', editor.url()).href,
          count: names.length,
          data: (await readFile(pdf)).toString('base64'),
        },
      )
      for (const [i, name] of names.entries())
        expect(pixels(await readFile(join(dir, name)))).toEqual(
          pixels(Buffer.from(reference[i], 'base64')),
        )
      const firstPage = pixels(Buffer.from(reference[0], 'base64'))
      const lastPage = pixels(Buffer.from(reference[11], 'base64'))
      // 4.25 × 5.5 inches at the established 192 DPI, with Chromium's paper rounding.
      expect(Math.abs(firstPage.width - 816)).toBeLessThanOrEqual(2)
      expect(Math.abs(lastPage.width - 1056)).toBeLessThanOrEqual(2)
      expect(firstPage.width).toBe(lastPage.height)
      if (!authored) {
        // The regular shell removes a tab before its renderer is guaranteed to
        // die. Keep the WebContents alive to verify that teardown revokes grants.
        const marker = Buffer.from('pre-existing image')
        await writeFile(join(dir, names[0]), marker)
        const conflicting = join(dir, names[1])
        await rename(conflicting, conflicting + '.saved')
        await mkdir(conflicting)
        expect(await editor.evaluate(() => Reflect.get(window, '__exportImages')())).toBe(false)
        expect(await readFile(join(dir, names[0]))).toEqual(marker)
        expect((await readdir(dir)).some((name) => name.startsWith('.fora-images-'))).toBe(false)
        await rm(conflicting, { recursive: true })
        await rename(conflicting + '.saved', conflicting)
        const token = await editor.evaluate(
          async () => (await Reflect.get(window, 'desktop').pickExportImagesTarget()).pdfPath,
        )
        for (const stop of ['cancel', 'teardown']) {
          await expect(editor.locator('.pagination-preview')).toHaveCount(0)
          await app.app.evaluate(({ webContents }, url) => {
            const wc = webContents.getAllWebContents().find((w) => w.getURL() === url)!
            const print = wc.printToPDF.bind(wc)
            let n = 0
            wc.printToPDF = (options) => {
              if (++n !== 2) return print(options)
              wc.printToPDF = print
              return new Promise<Buffer>((_, reject) =>
                Reflect.set(globalThis, 'releaseDelayedRasterPrint', () =>
                  reject(new Error('Delayed print discarded')),
                ),
              )
            }
            Reflect.deleteProperty(globalThis, 'releaseDelayedRasterPrint')
          }, editor.url())
          const rendering = editor
            .evaluate(() => Reflect.get(window, '__exportImages')())
            .catch(() => false)
          await Promise.race([
            expect
              .poll(() =>
                app.app.evaluate(() => typeof Reflect.get(globalThis, 'releaseDelayedRasterPrint')),
              )
              .toBe('function'),
            rendering.then(async (result) => {
              throw new Error(
                `${stop} export settled early (${result}): ${await editor.locator('.status-bar').allTextContents()}`,
              )
            }),
          ])
          const stage = (await readdir(dir)).find((n) => n.startsWith('.fora-images-'))!
          expect((await readdir(join(dir, stage))).length).toBe(10)
          if (stop === 'cancel') await editor.keyboard.press('Escape')
          else {
            await app.app.evaluate(({ webContents }, url) => {
              const wc = webContents.getAllWebContents().find((w) => w.getURL() === url)!
              const close = wc.close.bind(wc)
              Reflect.set(globalThis, 'releaseRetainedRasterOwner', close)
              wc.close = () => {}
            }, editor.url())
            const closedId = await app.page.evaluate(async () => {
              const tabs = Reflect.get(window, 'aiOfficeTabs')
              const documentTab = (await tabs.list()).find(
                (tab: { kind: string }) => tab.kind === 'docs',
              )
              await tabs.close(documentTab.id)
              return documentTab.id as string
            })
            await expect
              .poll(() =>
                app.page.evaluate(
                  async (id) =>
                    (await Reflect.get(window, 'aiOfficeTabs').list()).some(
                      (tab: { id: string }) => tab.id === id,
                    ),
                  closedId,
                ),
              )
              .toBe(false)
            expect(
              await editor.evaluate(
                async (path) => (await Reflect.get(window, 'desktop').takeExportPdf(path, true)).ok,
                token,
              ),
            ).toBe(false)
          }
          await expect.poll(async () => (await readdir(dir)).includes(stage)).toBe(false)
          expect(await readFile(join(dir, names[0]))).toEqual(marker)
          await app.app.evaluate(() => Reflect.get(globalThis, 'releaseDelayedRasterPrint')())
          expect(await rendering).toBe(false)
        }
        await app.app.evaluate(() => Reflect.get(globalThis, 'releaseRetainedRasterOwner')())
      }
    } finally {
      await closeAndSaveVideo(app, 'docs-image-raster')
      await rm(dir, { recursive: true, force: true, maxRetries: 5, retryDelay: 100 })
    }
  })
