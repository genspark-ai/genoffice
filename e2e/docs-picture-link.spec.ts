/**
 * Insert Link on a selected picture links the picture, as Word does: the
 * picture stays where it is, the dialog has no text to display for it, shows
 * the address again and takes it off, one undo brings the picture back as it
 * was, and the link is in the file after a save and when the file is reopened.
 */
import { test, expect, type Page } from '@playwright/test'
import JSZip from 'jszip'
import { mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'
import { docxWith, para, pictureRun, rects, saveFromMenu } from './docs-objects-fixture'

const HLINK = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink'
const PICTURE = '.doc-page img.doc-inline-img'

/** a run holding one picture in the line of text, size in px */
const inLineRun = (id: number, w: number, h: number) =>
  `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">` +
  `<wp:extent cx="${w * 9525}" cy="${h * 9525}"/><wp:docPr id="${id}" name="Picture ${id}" descr="A logo"/>` +
  `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
  `<pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="Picture ${id}"/><pic:cNvPicPr/></pic:nvPicPr>` +
  `<pic:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
  `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${w * 9525}" cy="${h * 9525}"/></a:xfrm>` +
  `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>` +
  `</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`

const text = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`

const BODY =
  para('Intro') +
  `<w:p>${text('In line ')}${inLineRun(1, 120, 60)}${text(' after.')}</w:p>` +
  `<w:p>${pictureRun(2, 200, 0, 120, 60)}${text('Wrapped '.repeat(30))}</w:p>` +
  para('The end')

type LinkedPicture = { href: string | null; wrap: string | null; w: number; h: number }
type AidocsWindow = {
  __aidocs?: {
    editor?: {
      state: {
        doc: {
          textContent: string
          descendants: (
            fn: (node: { type: { name: string }; attrs: Record<string, unknown> }) => void,
          ) => void
        }
      }
    }
  }
}

/** every picture of the document as the editor holds it */
const pictures = (page: Page): Promise<LinkedPicture[]> =>
  page.evaluate(() => {
    const out: LinkedPicture[] = []
    ;(window as unknown as AidocsWindow).__aidocs?.editor?.state.doc.descendants((node) => {
      if (node.type.name !== 'docInlineImage') return
      const link = node.attrs.hlink as { href: string } | null
      out.push({
        href: link?.href ?? null,
        wrap: (node.attrs.wrap as string | null) ?? null,
        w: Number(node.attrs.widthPx),
        h: Number(node.attrs.heightPx),
      })
    })
    return out
  })

const docText = (page: Page) =>
  page.evaluate(
    () => (window as unknown as AidocsWindow).__aidocs?.editor?.state.doc.textContent ?? '',
  )

async function parts(docPath: string) {
  const zip = await JSZip.loadAsync(readFileSync(docPath))
  const xml = await zip.file('word/document.xml')!.async('string')
  const rels = await zip.file('word/_rels/document.xml.rels')!.async('string')
  const target = (rId: string) =>
    new RegExp(`<Relationship\\b[^>]*Id="${rId}"[^>]*Target="([^"]*)"`).exec(rels)?.[1] ?? null
  return {
    xml,
    /** where each a:hlinkClick of the document leads, in document order */
    clicks: [...xml.matchAll(/<a:hlinkClick\b[^>]*r:id="([^"]*)"/g)].map((m) => target(m[1]!)),
    hyperlinkRels: [...rels.matchAll(/<Relationship\b[^>]*>/g)].filter((m) => m[0].includes(HLINK))
      .length,
  }
}

test('a link on a selected picture stays on the picture, through undo, a save and a reopen', async () => {
  test.setTimeout(240_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-picture-link-')))
  const docPath = join(dir, 'pictures.docx')
  writeFileSync(docPath, await docxWith(BODY))
  const mod = process.platform === 'darwin' ? 'Meta' : 'Control'
  const open = async () => {
    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'docs-picture-link',
      openFile: docPath,
    })
    const page = await waitForPageWithUrl(launched.app, '://docs/')
    await expect(page.locator(PICTURE)).toHaveCount(2, { timeout: 60_000 })
    return { launched, app: launched.app, page }
  }
  let session = await open()
  try {
    let { app, page } = session
    const dialog = page.locator('.link-dialog')
    const menu = page.locator('.ctx-menu')
    const address = dialog.locator('input[name="linkAddress"]')
    const display = dialog.locator('input[name="linkText"]')
    const menuItem = (name: string) => menu.locator('.ctx-item', { hasText: name })
    const rightClick = async (index: number) => {
      await page.locator(PICTURE).nth(index).click({ button: 'right' })
      await menu.waitFor({ timeout: 15_000 })
    }
    const before = await pictures(page)
    const textBefore = await docText(page)
    const boxesBefore = await rects(page, PICTURE)
    expect(before.map((p) => p.href)).toEqual([null, null])
    expect(before[1]!.wrap).not.toBeNull()

    // the right-click menu of the picture in the line: the link goes on the picture
    await rightClick(0)
    await menuItem('Hyperlink…').click()
    await expect(dialog).toBeVisible()
    await expect(dialog.locator('h2')).toHaveText('Insert Hyperlink')
    // a picture has no text to display
    await expect(display).toBeDisabled()
    await expect(display).toHaveValue('')
    await expect(dialog.locator('.btn-primary')).toBeDisabled()
    await address.fill('https://example.com/in-line?a=1&b=2')
    await dialog.locator('.btn-primary').click()
    await expect(dialog).toBeHidden()
    await expect(page.locator(PICTURE)).toHaveCount(2)
    expect(await docText(page)).toBe(textBefore)
    expect(await pictures(page)).toEqual([
      { ...before[0]!, href: 'https://example.com/in-line?a=1&b=2' },
      before[1]!,
    ])
    // nothing on the page moved
    expect(await rects(page, PICTURE)).toEqual(boxesBefore)

    // one undo is the picture before the link, one redo the link again
    await page.keyboard.press(`${mod}+z`)
    await expect.poll(() => pictures(page)).toEqual(before)
    await page.keyboard.press(`${mod}+Shift+z`)
    await expect
      .poll(async () => (await pictures(page))[0]!.href)
      .toBe('https://example.com/in-line?a=1&b=2')

    // opened again on the linked picture, the dialog shows where it leads
    await rightClick(0)
    await expect(menuItem('Open Hyperlink')).toBeEnabled()
    await expect(menuItem('Remove Hyperlink')).toBeEnabled()
    await menuItem('Edit Hyperlink…').click()
    await expect(dialog.locator('h2')).toHaveText('Edit Hyperlink')
    await expect(address).toHaveValue('https://example.com/in-line?a=1&b=2')
    await expect(display).toBeDisabled()
    await expect(dialog.locator('button', { hasText: 'Remove Link' })).toBeVisible()
    await dialog.locator('button', { hasText: 'Cancel' }).click()
    await expect(dialog).toBeHidden()

    // the wrapped picture, through the keyboard shortcut
    await page.locator(PICTURE).nth(1).click()
    await page.keyboard.press(`${mod}+k`)
    await expect(dialog).toBeVisible()
    await expect(display).toBeDisabled()
    await address.fill('https://example.org/wrapped')
    await address.press('Enter')
    await expect(dialog).toBeHidden()
    const linked = await pictures(page)
    expect(linked).toEqual([
      { ...before[0]!, href: 'https://example.com/in-line?a=1&b=2' },
      { ...before[1]!, href: 'https://example.org/wrapped' },
    ])
    expect(await docText(page)).toBe(textBefore)
    expect(await rects(page, PICTURE)).toEqual(boxesBefore)

    // saved: the links are on the drawings, with one relationship each
    await saveFromMenu(app)
    await expect
      .poll(async () => (await parts(docPath)).clicks, { timeout: 30_000 })
      .toEqual(['https://example.com/in-line?a=1&amp;b=2', 'https://example.org/wrapped'])
    let saved = await parts(docPath)
    expect(saved.hyperlinkRels).toBe(2)
    expect(saved.xml).not.toContain('aidocs-hlink:')
    expect(saved.xml).not.toContain('<w:hyperlink')
    expect(saved.xml).toContain('descr="A logo"')
    expect(saved.xml).toContain('<wp:wrapSquare wrapText="bothSides"/>')

    // reopened: both pictures are there with their links
    await closeAndSaveVideo(session.launched)
    session = await open()
    ;({ app, page } = session)
    expect(await pictures(page)).toEqual(linked)
    expect(await docText(page)).toBe(textBefore)
    await page.locator(PICTURE).nth(1).click({ button: 'right' })
    await page.locator('.ctx-menu').waitFor({ timeout: 15_000 })
    await page.locator('.ctx-menu .ctx-item', { hasText: 'Edit Hyperlink…' }).click()
    await expect(page.locator('.link-dialog input[name="linkAddress"]')).toHaveValue(
      'https://example.org/wrapped',
    )
    // Remove Link takes the link off and leaves the picture
    await page.locator('.link-dialog button', { hasText: 'Remove Link' }).click()
    await expect(page.locator('.link-dialog')).toBeHidden()
    await expect(page.locator(PICTURE)).toHaveCount(2)
    expect((await pictures(page)).map((p) => p.href)).toEqual([
      'https://example.com/in-line?a=1&b=2',
      null,
    ])
    await saveFromMenu(app)
    await expect
      .poll(async () => (await parts(docPath)).clicks, { timeout: 30_000 })
      .toEqual(['https://example.com/in-line?a=1&amp;b=2'])
    saved = await parts(docPath)
    expect(saved.xml).toContain('<wp:wrapSquare wrapText="bothSides"/>')
  } finally {
    await closeAndSaveVideo(session.launched)
    rmSync(dir, { recursive: true, force: true })
  }
})
