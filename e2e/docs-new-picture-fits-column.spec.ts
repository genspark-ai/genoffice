/**
 * A picture that is new goes in no wider than the text column it lands in, as
 * in Word: on a page with one-inch margins, on a page with wider margins, in
 * one column of a two-column section and in a table cell, whether it comes
 * from the clipboard as a bitmap or inside HTML copied from another program.
 * The column is that of the place the picture takes: a selected block, the
 * gap beside a table, the end of a selection that runs across sections. HTML
 * that states one side of a picture or none gets the rest from the picture.
 * A picture a file already holds keeps the size the file states.
 */
import { test, expect, type ElectronApplication, type Page } from '@playwright/test'
import { mkdtempSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'
import { docxWith, para } from './docs-objects-fixture'

const emu = (px: number) => px * 9525

const picturePara = (w: number, h: number) =>
  `<w:p><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">` +
  `<wp:extent cx="${emu(w)}" cy="${emu(h)}"/><wp:docPr id="1" name="Picture 1"/>` +
  `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
  `<pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="Picture 1"/><pic:cNvPicPr/></pic:nvPicPr>` +
  `<pic:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
  `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm>` +
  `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>` +
  `</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`

const cell = (text: string, twips: number) =>
  `<w:tc><w:tcPr><w:tcW w:w="${twips}" w:type="dxa"/></w:tcPr>${para(text)}</w:tc>`
const table = (text: string, twips: number) =>
  `<w:tbl><w:tblPr><w:tblW w:w="${2 * twips}" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>` +
  `<w:tblGrid><w:gridCol w:w="${twips}"/><w:gridCol w:w="${twips}"/></w:tblGrid>` +
  `<w:tr>${cell(text, twips)}${cell('other', twips)}</w:tr></w:tbl>`

// A4: 11906 twips wide, 793.7 px
const sectPr = (side: number, cols = '') =>
  `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>` +
  `<w:pgMar w:top="1440" w:right="${side}" w:bottom="1440" w:left="${side}" w:header="708" w:footer="708" w:gutter="0"/>` +
  `${cols}</w:sectPr>`
const endSection = (xml: string) => `<w:p><w:pPr>${xml}</w:pPr></w:p>`

const indented = (text: string, left: number, right: number) =>
  `<w:p><w:pPr><w:ind w:left="${left}" w:right="${right}"/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`
const COLUMN_BREAK = '<w:p><w:r><w:br w:type="column"/></w:r></w:p>'
// 200 px and 353.7 px columns, 48 px apart
const UNEQUAL_COLUMNS =
  '<w:cols w:num="2" w:equalWidth="0"><w:col w:w="3000" w:space="720"/><w:col w:w="5306"/></w:cols>'

const BODY =
  para('inchspot') +
  indented('indentspot', 720, 720) +
  indented('outdentspot', -360, -360) +
  para('statedspot') +
  picturePara(700, 70) +
  table('cellspot', 3000) +
  endSection(sectPr(1440)) +
  para('widespot') +
  picturePara(100, 20) +
  table('widecell', 3000) +
  endSection(sectPr(2880)) +
  para('narrowspot') +
  indented('narrowindentspot', 360, 360) +
  COLUMN_BREAK +
  indented('broadindentspot', 720, 720) +
  indented('broadoutdentspot', -360, -360) +
  endSection(sectPr(1440, UNEQUAL_COLUMNS)) +
  para('columnspot') +
  indented('columnindentspot', 720, 720) +
  indented('columnoutdentspot', -360, -360) +
  picturePara(140, 20) +
  table('columncell', 1500) +
  sectPr(1440, '<w:cols w:num="2" w:space="720"/>')

type DocNode = {
  isTextblock: boolean
  textContent: string
  nodeSize: number
  type: { name: string }
  attrs: Record<string, unknown>
  firstChild: DocNode | null
}
type Doc = {
  descendants(visit: (node: DocNode, pos: number) => boolean): void
  forEach(visit: (node: DocNode, pos: number) => void): void
}
type EditorWindow = {
  __aidocs?: {
    editor?: {
      state: {
        doc: Doc
        selection: object
        tr: { setSelection(selection: unknown): unknown }
      }
      view: { dispatch(tr: unknown): void; nodeDOM(pos: number): Node | null }
      commands: { setTextSelection(pos: number): boolean; focus(): boolean }
    }
  }
}

/** the caret at the end of the paragraph that reads `text` */
const caretAt = (page: Page, text: string) =>
  page.evaluate((text) => {
    const editor = (window as unknown as EditorWindow).__aidocs!.editor!
    let at = -1
    editor.state.doc.descendants((node, pos) => {
      if (at < 0 && node.isTextblock && node.textContent === text) at = pos + node.nodeSize - 1
      return at < 0
    })
    if (at < 0) throw new Error(`no paragraph "${text}"`)
    editor.commands.setTextSelection(at)
    editor.commands.focus()
  }, text)

/**
 * Selects as the keyboard and mouse do, without the pointer: the picture that
 * is `width` px wide, alone in its paragraph, the gap in front of the table
 * that reads `text`, or the whole document.
 */
const select = (page: Page, what: { picture: number } | { gapBefore: string } | 'all') =>
  page.evaluate((what) => {
    const editor = (window as unknown as EditorWindow).__aidocs!.editor!
    const { doc } = editor.state
    let at = -1
    doc.forEach((node, pos) => {
      if (what === 'all' || at >= 0) return
      if ('picture' in what && node.firstChild?.attrs.widthPx === what.picture) at = pos + 1
      if ('gapBefore' in what && node.type.name === 'docTable')
        if (node.textContent.startsWith(what.gapBefore)) at = pos
    })
    if (what !== 'all' && at < 0) throw new Error(`nothing to select for ${JSON.stringify(what)}`)
    // Selection.fromJSON, reached from the caret's own class
    const Selection = Object.getPrototypeOf(editor.state.selection.constructor) as {
      fromJSON(doc: Doc, json: object): unknown
    }
    const json =
      what === 'all'
        ? { type: 'all' }
        : 'picture' in what
          ? { type: 'node', anchor: at }
          : { type: 'gapcursor', pos: at }
    editor.view.dispatch(editor.state.tr.setSelection(Selection.fromJSON(doc, json)))
    editor.commands.focus()
  }, what)

/** drawn widths of the document's pictures, in unzoomed px */
const pictureWidths = (page: Page) =>
  page.evaluate(() => {
    const paper = document.querySelector<HTMLElement>('.doc-page[contenteditable="true"]')!
    const zoom = paper.getBoundingClientRect().width / paper.offsetWidth
    return [...paper.querySelectorAll('img:not(.ProseMirror-separator)')]
      .map((img) => Math.round(img.getBoundingClientRect().width / zoom))
      .sort((a, b) => a - b)
  })

/**
 * The widths the page gives the paragraphs of the file's two small pictures,
 * one in each later section. A rebuilt document stands at the first section's
 * width until the layout pass has run.
 */
const sectionWidths = (page: Page) =>
  page.evaluate(() => {
    const editor = (window as unknown as EditorWindow).__aidocs!.editor!
    const widths: number[] = []
    editor.state.doc.forEach((node, pos) => {
      const width = node.firstChild?.attrs.widthPx
      if (width !== 100 && width !== 140) return
      widths.push((editor.view.nodeDOM(pos) as HTMLElement).offsetWidth)
    })
    return widths
  })
const SECTIONS_LAID_OUT = [410, 277]

const PASTE = process.platform === 'darwin' ? 'Meta+V' : 'Control+V'
const UNDO = process.platform === 'darwin' ? 'Meta+Z' : 'Control+Z'

/** pastes over the selection and returns the width of the picture that came in */
async function pastedWidth(page: Page): Promise<number> {
  const before = await pictureWidths(page)
  await page.keyboard.press(PASTE)
  await expect.poll(() => pictureWidths(page)).not.toEqual(before)
  const after = await pictureWidths(page)
  for (const width of before) if (after.includes(width)) after.splice(after.indexOf(width), 1)
  expect(after).toHaveLength(1)
  return after[0]
}

/** the model's size of the picture drawn `width` px wide */
const statedSize = (page: Page, width: number) =>
  page.evaluate((width) => {
    const editor = (window as unknown as EditorWindow).__aidocs!.editor!
    let size: unknown[] | null = null
    editor.state.doc.descendants((node) => {
      if (node.type.name === 'docInlineImage' && node.attrs.widthPx === width)
        size = [node.attrs.widthPx, node.attrs.heightPx]
      return true
    })
    return size
  }, width)

const copyBitmap = (app: ElectronApplication) =>
  app.evaluate(({ clipboard, nativeImage }) => {
    const pixels = Buffer.alloc(1300 * 130 * 4, 0)
    for (let i = 0; i < pixels.length; i += 4) pixels.set([0, 120, 220, 255], i)
    clipboard.clear()
    clipboard.writeImage(nativeImage.createFromBitmap(pixels, { width: 1300, height: 130 }))
  })

/** HTML from another program: a paragraph and a 1300 x 130 picture whose tag states `size` */
const copyHtmlStating = (app: ElectronApplication, size: string) =>
  app.evaluate(({ clipboard, nativeImage }, size) => {
    const pixels = Buffer.alloc(1300 * 130 * 4, 200)
    const src = nativeImage.createFromBitmap(pixels, { width: 1300, height: 130 }).toDataURL()
    clipboard.clear()
    clipboard.write({
      html: `<p>masthead</p><p><img src="${src}" ${size}></p>`,
      text: 'masthead',
    })
  }, size)

const copyHtml = (app: ElectronApplication) => copyHtmlStating(app, 'width="1300" height="130"')

test('a new picture goes in at the width of the column it lands in', async () => {
  test.setTimeout(150_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-picture-fit-')))
  const docPath = join(dir, 'columns.docx')
  writeFileSync(docPath, await docxWith(BODY))
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'docs-new-picture-fits-column',
    openFile: docPath,
  })
  const { app } = launched
  try {
    const page = await waitForPageWithUrl(app, '://docs/')
    await expect(
      page.locator('.doc-page[contenteditable="true"] img:not(.ProseMirror-separator)').first(),
    ).toBeAttached({
      timeout: 30_000,
    })
    await expect.poll(() => pictureWidths(page)).toHaveLength(3)
    // the file's own pictures keep their sizes, the one wider than its column too
    expect(await pictureWidths(page)).toEqual([100, 140, 700])

    // column widths: 793.7 px less the side margins; two columns share it less the 48 px between
    const spots: Array<[string, number, number]> = [
      ['inchspot', 600, 602],
      // the column, not the narrower line between the paragraph's indents
      ['indentspot', 600, 602],
      // nor the wider line of a paragraph that reaches into the margins
      ['outdentspot', 600, 602],
      ['widespot', 408, 410],
      ['columnspot', 275, 277],
      // a column gives an indented paragraph a narrower box, an outdented one a wider box
      ['columnindentspot', 275, 277],
      ['columnoutdentspot', 275, 277],
      ['narrowspot', 199, 200],
      ['narrowindentspot', 199, 200],
      ['broadindentspot', 352, 354],
      ['broadoutdentspot', 352, 354],
      ['cellspot', 170, 200],
    ]
    for (const copy of [copyBitmap, copyHtml]) {
      for (const [text, least, most] of spots) {
        // HTML pasted into a cell goes through the cell's own lanes
        if (copy === copyHtml && text === 'cellspot') continue
        await copy(app)
        await caretAt(page, text)
        const width = await pastedWidth(page)
        expect(width, `${copy.name} at ${text}`).toBeGreaterThanOrEqual(least)
        expect(width, `${copy.name} at ${text}`).toBeLessThanOrEqual(most)
      }
    }
    expect((await pictureWidths(page)).at(-1)).toBe(700)

    // the tag states one side or none: the picture's own 10:1 gives the rest
    for (const size of ['width="1300"', 'height="130"', 'style="width: 1300px"', '']) {
      await copyHtmlStating(app, size)
      await caretAt(page, 'statedspot')
      const width = await pastedWidth(page)
      expect(width, `<img ${size}>`).toBeGreaterThanOrEqual(600)
      expect(width, `<img ${size}>`).toBeLessThanOrEqual(602)
      expect(await statedSize(page, width), `<img ${size}>`).toEqual([width, 60])
      await page.keyboard.press(UNDO)
      await expect
        .poll(() =>
          caretAt(page, 'statedspot').then(
            () => true,
            () => false,
          ),
        )
        .toBe(true)
    }
    await page.screenshot({ path: test.info().outputPath('fitted-pictures.png') })

    // the caret is on no line of text: the column is that of the place the picture takes
    const places: Array<[Parameters<typeof select>[1], number, number]> = [
      [{ picture: 100 }, 408, 410],
      [{ gapBefore: 'widecell' }, 408, 410],
      [{ picture: 140 }, 275, 277],
      [{ gapBefore: 'columncell' }, 275, 277],
      // the section the document ends in is the one left
      ['all', 275, 277],
    ]
    for (const copy of [copyBitmap, copyHtml]) {
      for (const [place, least, most] of places) {
        await copy(app)
        await select(page, place)
        const width = await pastedWidth(page)
        const label = `${copy.name} over ${JSON.stringify(place)}`
        expect(width, label).toBeGreaterThanOrEqual(least)
        expect(width, label).toBeLessThanOrEqual(most)
        await page.keyboard.press(UNDO)
        await expect.poll(() => pictureWidths(page), { message: label }).toContain(700)
        // undoing the whole-document paste rebuilds every block: paste again once they are laid out
        await expect.poll(() => sectionWidths(page), { message: label }).toEqual(SECTIONS_LAID_OUT)
      }
    }
  } finally {
    await closeAndSaveVideo(launched, 'docs-new-picture-fits-column')
    rmSync(dir, { recursive: true, force: true })
  }
})
