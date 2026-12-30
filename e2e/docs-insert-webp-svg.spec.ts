/**
 * A WebP and an SVG go into a document through Insert > Picture from File, a
 * drop and a paste, as a PNG does: the WebP as the PNG it is drawn again as,
 * the SVG shown as itself and saved next to its PNG. A picked file that is no
 * picture is said so. Checked on the page, in the saved file and after a
 * reopen (genoffice#3456, genoffice#3429).
 */
import { test, expect, type ElectronApplication, type Page } from '@playwright/test'
import JSZip from 'jszip'
import {
  copyFileSync,
  mkdtempSync,
  readFileSync,
  realpathSync,
  rmSync,
  writeFileSync,
} from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'
import { docxWith, para, rects, saveFromMenu } from './docs-objects-fixture'

/** a lossless 120 x 80 WebP: a red ellipse on a clear ground */
const WEBP =
  'UklGRroAAABXRUJQVlA4TK4AAAAvd8ATEA8wHoM8HvMf8HBc27aTEAxDSqCUXxqUZimWwNB8jeeYxxH9Z+C2kaIsH0PzieqvlU0Ksk7SEack4ZGHwx3DI7kvNax5uXmgwB7ekfCOEWgfjuQDJ6B/OJNPPCR84gnI/bX4UmPCl1ohS37dpHuCCemfYIOU1zkgw+/y5m/16md/9Zfp/9W/r9mw5GiuNHWaSU2s5lnTbi6oKeqRWmYOqqHmr9qt7v+VUgE='
const SVG =
  '<?xml version="1.0" encoding="UTF-8"?>\n<svg xmlns="http://www.w3.org/2000/svg" width="200" height="100" viewBox="0 0 200 100"><rect width="200" height="100" rx="12" fill="#1565c0"/><circle cx="50" cy="50" r="30" fill="#ffca28"/><rect x="150" y="10" width="1" height="80" fill="#fff"/></svg>\n'

const PICTURES = '.doc-page[contenteditable="true"] img.doc-inline-img'

const ready = (page: Page) =>
  page.waitForFunction(
    () => Boolean((window as unknown as { __aidocs?: { editor?: unknown } }).__aidocs?.editor),
    undefined,
    { timeout: 30_000 },
  )

const clickMenu = (app: ElectronApplication, path: string[]) =>
  app.evaluate(({ Menu }, trail) => {
    let items = Menu.getApplicationMenu()?.items ?? []
    let found: Electron.MenuItem | undefined
    for (const label of trail) {
      found = items.find((item) => item.label === label)
      items = found?.submenu?.items ?? []
    }
    found?.click()
  }, path)

/** the native picker answers with this file, whatever its filter lists */
const pickFile = (app: ElectronApplication, file: string) =>
  app.evaluate(({ dialog }, picked) => {
    dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [picked] })
  }, file)

const caretAtEndOf = async (page: Page, text: string) => {
  await page.locator('.doc-page p', { hasText: text }).first().click()
  await page.keyboard.press('End')
}

async function insertFromFile(app: ElectronApplication, page: Page, file: string, name: string) {
  await pickFile(app, file)
  await clickMenu(app, ['Insert', 'Pictures', 'Picture from File…'])
  const options = page.locator('.insert-picture-options-dialog')
  await expect(options).toContainText(name, { timeout: 15_000 })
  await options.locator('button[type="submit"]').click()
  await expect(options).toBeHidden()
}

type Bytes = { name: string; type: string; base64: string }

/** files handed to the page as a drop on the paragraph, or as a paste at the caret */
const handOver = (page: Page, how: 'drop' | 'paste', files: Bytes[], onText?: string) =>
  page.evaluate(
    ({ how, files, onText }) => {
      const dt = new DataTransfer()
      for (const { name, type, base64 } of files) {
        const bytes = Uint8Array.from(atob(base64), (ch) => ch.charCodeAt(0))
        dt.items.add(new File([bytes], name, { type }))
      }
      const editor = document.querySelector('.doc-page[contenteditable="true"]') as HTMLElement
      if (how === 'paste') {
        editor.dispatchEvent(
          new ClipboardEvent('paste', { bubbles: true, cancelable: true, clipboardData: dt }),
        )
        return
      }
      const target = [...editor.querySelectorAll('p')].find((p) => p.textContent === onText)!
      const box = target.getBoundingClientRect()
      const at = { clientX: box.right - 4, clientY: box.top + box.height / 2 }
      for (const type of ['dragenter', 'dragover', 'drop'])
        target.dispatchEvent(
          new DragEvent(type, { bubbles: true, cancelable: true, dataTransfer: dt, ...at }),
        )
    },
    { how, files, onText },
  )

const sources = (page: Page) =>
  page
    .locator(PICTURES)
    .evaluateAll((imgs) => imgs.map((img) => (img.getAttribute('src') ?? '').slice(0, 18)))

const sizes = async (page: Page) =>
  (await rects(page, PICTURES)).map((r) => [Math.round(r.width), Math.round(r.height)])

test('a WebP and an SVG are inserted from a file, by a drop and by a paste, and are saved as a PNG and as a PNG with its SVG', async () => {
  test.setTimeout(240_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-insert-webp-svg-')))
  const docPath = join(dir, 'pictures.docx')
  const webpPath = join(dir, 'photo.webp')
  const svgPath = join(dir, 'badge.svg')
  const textPath = join(dir, 'notes.txt')
  writeFileSync(docPath, await docxWith(para('One') + para('Two') + para('Three') + para('Four')))
  writeFileSync(webpPath, Buffer.from(WEBP, 'base64'))
  writeFileSync(svgPath, SVG)
  writeFileSync(textPath, 'no picture here')
  let launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'docs-insert-webp-svg',
    openFile: docPath,
  })
  try {
    const { app } = launched
    const page = await waitForPageWithUrl(app, '://docs/')
    await ready(page)
    await expect(page.locator('.doc-page p', { hasText: 'One' })).toBeVisible({ timeout: 30_000 })

    // Insert > Picture from File: the file dialog lists both formats
    await app.evaluate(({ dialog }) => {
      const seen = globalThis as unknown as { e2eFilters?: string[] }
      dialog.showOpenDialog = (async (...args: unknown[]) => {
        const options = args[args.length - 1] as Electron.OpenDialogOptions
        seen.e2eFilters = options.filters?.flatMap((filter) => filter.extensions)
        return { canceled: true, filePaths: [] }
      }) as typeof dialog.showOpenDialog
    })
    await caretAtEndOf(page, 'One')
    await clickMenu(app, ['Insert', 'Pictures', 'Picture from File…'])
    await expect
      .poll(() =>
        app.evaluate(() => (globalThis as unknown as { e2eFilters?: string[] }).e2eFilters),
      )
      .toEqual(expect.arrayContaining(['png', 'jpg', 'gif', 'webp', 'svg']))

    await caretAtEndOf(page, 'One')
    await insertFromFile(app, page, webpPath, 'photo.webp')
    await expect(page.locator(PICTURES)).toHaveCount(1)
    await caretAtEndOf(page, 'Two')
    await insertFromFile(app, page, svgPath, 'badge.svg')
    await expect(page.locator(PICTURES)).toHaveCount(2)
    expect(await sources(page)).toEqual(['data:image/png;bas', 'data:image/svg+xml'])
    await expect
      .poll(() => sizes(page))
      .toEqual([
        [120, 80],
        [200, 100],
      ])
    await page.screenshot({ path: test.info().outputPath('inserted-from-file.png') })

    // a file the system has no type for is taken as a possible picture while it is dragged
    await page.evaluate(() => {
      const dt = new DataTransfer()
      dt.items.add(new File(['x'], 'dragged.webp', { type: '' }))
      document
        .querySelector('.doc-page[contenteditable="true"] p')!
        .dispatchEvent(
          new DragEvent('dragover', { bubbles: true, cancelable: true, dataTransfer: dt }),
        )
    })
    await expect(page.locator('.editor-scroll')).toHaveClass(/image-drop-target/)

    // dropped on the page: the SVG with the type the system gives it, the WebP with none
    await handOver(
      page,
      'drop',
      [
        { name: 'dropped.webp', type: '', base64: WEBP },
        { name: 'dropped.svg', type: 'image/svg+xml', base64: Buffer.from(SVG).toString('base64') },
      ],
      'Three',
    )
    await expect(page.locator(PICTURES)).toHaveCount(4)
    await expect(page.locator('.editor-scroll')).not.toHaveClass(/image-drop-target/)

    // pasted as a copied file is, the WebP again with no type
    await caretAtEndOf(page, 'Four')
    await handOver(page, 'paste', [{ name: 'pasted.webp', type: '', base64: WEBP }])
    await expect(page.locator(PICTURES)).toHaveCount(5)
    await caretAtEndOf(page, 'Four')
    await handOver(page, 'paste', [
      { name: 'pasted.svg', type: 'image/svg+xml', base64: Buffer.from(SVG).toString('base64') },
    ])
    await expect(page.locator(PICTURES)).toHaveCount(6)
    expect((await sources(page)).filter((src) => src === 'data:image/svg+xml')).toHaveLength(3)
    await page.screenshot({
      path: test.info().outputPath('dropped-and-pasted.png'),
      fullPage: true,
    })

    // a file that is no picture, picked past the filter: nothing is asked, and it is said
    await pickFile(app, textPath)
    await clickMenu(app, ['Insert', 'Pictures', 'Picture from File…'])
    const toast = page.locator('.app-toast.error')
    await expect(toast).toContainText('Failed to load image')
    await expect(toast).toHaveCSS('opacity', '1')
    await expect(page.locator('.insert-picture-options-dialog')).toHaveCount(0)
    await expect(page.locator(PICTURES)).toHaveCount(6)
    await page.screenshot({ path: test.info().outputPath('not-a-picture-toast.png') })

    await saveFromMenu(app)
    const zipOf = async () => JSZip.loadAsync(readFileSync(docPath))
    await expect
      .poll(
        async () => Object.keys((await zipOf()).files).filter((n) => n.endsWith('.svg')).length,
        {
          timeout: 30_000,
        },
      )
      .toBeGreaterThan(0)
    copyFileSync(docPath, test.info().outputPath('saved.docx'))
    const zip = await zipOf()
    const media = Object.keys(zip.files).filter((name) => name.startsWith('word/media/'))
    expect(media.filter((name) => /\.webp$/i.test(name))).toEqual([])
    const types = await zip.file('[Content_Types].xml')!.async('string')
    expect(types).toMatch(/Extension="png"[^>]*ContentType="image\/png"/)
    expect(types).toMatch(/Extension="svg"[^>]*ContentType="image\/svg\+xml"/)
    const xml = await zip.file('word/document.xml')!.async('string')
    const rels = await zip.file('word/_rels/document.xml.rels')!.async('string')
    const targetOf = (rId: string) =>
      new RegExp(`<Relationship\\b[^>]*Id="${rId}"[^>]*Target="([^"]+)"`).exec(rels)?.[1] ??
      new RegExp(`<Relationship\\b[^>]*Target="([^"]+)"[^>]*Id="${rId}"`).exec(rels)?.[1]
    const blips = [...xml.matchAll(/<a:blip\b[^>]*r:embed="([^"]+)"[^>]*?(\/>|>.*?<\/a:blip>)/gs)]
    expect(blips).toHaveLength(6)
    const vectors: string[] = []
    for (const [, rId, rest] of blips) {
      const bitmap = targetOf(rId)
      expect(bitmap).toMatch(/^media\/.+\.png$/)
      // a real PNG, whatever the picture came from
      const head = (await zip.file(`word/${bitmap}`)!.async('nodebuffer')).subarray(0, 4)
      expect(head.toString('latin1')).toBe('\x89PNG')
      const svgRId = /svgBlip\b[^>]*r:embed="([^"]+)"/.exec(rest)?.[1]
      if (svgRId) vectors.push(targetOf(svgRId) ?? '')
    }
    // the three SVGs, each wired through the svgBlip extension to its own part
    expect(vectors).toHaveLength(3)
    for (const vector of vectors) {
      expect(vector).toMatch(/^media\/.+\.svg$/)
      expect(await zip.file(`word/${vector}`)!.async('string')).toBe(SVG)
    }
    expect(xml.match(/<wp:extent cx="1905000" cy="952500"/g)).toHaveLength(3)
    // the PNG beside the SVG is drawn from the vector at four times its size, not stretched
    // from a smaller bitmap: the one-unit line is four whole pixels with hard edges
    const fallback = targetOf(blips.find(([, , rest]) => rest.includes('svgBlip'))![1])!
    const fallbackUrl = `data:image/png;base64,${await zip.file(`word/${fallback}`)!.async('base64')}`
    const line = await page.evaluate(async (url) => {
      const img = new Image()
      img.src = url
      await img.decode()
      const canvas = document.createElement('canvas')
      canvas.width = img.naturalWidth
      canvas.height = img.naturalHeight
      const ctx = canvas.getContext('2d')!
      ctx.drawImage(img, 0, 0)
      const row = ctx.getImageData(598, 200, 8, 1).data
      return {
        size: [img.naturalWidth, img.naturalHeight],
        pixels: Array.from({ length: 8 }, (_, i) => [...row.slice(i * 4, i * 4 + 3)].join(',')),
      }
    }, fallbackUrl)
    expect(line.size).toEqual([800, 400])
    const [blue, white] = ['21,101,192', '255,255,255']
    expect(line.pixels).toEqual([blue, blue, white, white, white, white, blue, blue])
    expect(xml.match(/<wp:extent cx="1143000" cy="762000"/g)).toHaveLength(3)

    await closeAndSaveVideo(launched, 'docs-insert-webp-svg')
    launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'docs-insert-webp-svg',
      openFile: docPath,
    })
    const again = await waitForPageWithUrl(launched.app, '://docs/')
    await ready(again)
    await expect(again.locator(PICTURES)).toHaveCount(6, { timeout: 30_000 })
    expect((await sources(again)).filter((src) => src === 'data:image/svg+xml')).toHaveLength(3)
    const drawn = await again
      .locator(PICTURES)
      .evaluateAll((imgs) =>
        (imgs as HTMLImageElement[]).map((img) => img.complete && img.naturalWidth > 0),
      )
    expect(drawn).toEqual([true, true, true, true, true, true])
    await again.screenshot({ path: test.info().outputPath('reopened.png'), fullPage: true })
  } finally {
    await closeAndSaveVideo(launched, 'docs-insert-webp-svg')
    rmSync(dir, { recursive: true, force: true })
  }
})
