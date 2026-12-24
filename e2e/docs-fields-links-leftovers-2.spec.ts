/**
 * Fields and links as Word has them, a second round of leftovers: a page code
 * typed between field braces in a header is the live page number; Edit >
 * Links… lists the INCLUDETEXT and LINK fields of a header, a footnote and a
 * text box, locks them, gives them another source and breaks them, and Undo
 * takes a change to the header's back; Update Now reads a linked BMP and
 * Change Picture takes a WebP from the clipboard, both kept as PNG; an index
 * page range whose bookmark opens and closes between paragraphs lists its
 * range; a SET whose bookmark closes behind the field sits in an editable
 * paragraph.
 */
import { test, expect, type ElectronApplication, type Page } from '@playwright/test'
import JSZip from 'jszip'
import { mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { pathToFileURL } from 'node:url'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'
import { docxWith, para, pictureRun, rects, saveFromMenu } from './docs-objects-fixture'

const VIDEO_DIR = 'docs-fields-links-leftovers-2'
const IS_MAC = process.platform === 'darwin'
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const PART = 'application/vnd.openxmlformats-officedocument.wordprocessingml'

const PAGE_SETUP =
  '<w:pgSz w:w="12240" w:h="15840"/>' +
  '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>'

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`
const fld = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`
const instr = (code: string) =>
  `<w:r><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r>`
const field = (code: string, result: string) =>
  fld('begin') + instr(code) + fld('separate') + result + fld('end')

/** clicks a menu bar item once the renderer has told the menu it is available */
async function clickMenu(app: ElectronApplication, path: string[]) {
  const click = () =>
    app.evaluate(({ Menu }, path) => {
      let items = Menu.getApplicationMenu()?.items
      let item: Electron.MenuItem | undefined
      for (const label of path) {
        item = items?.find((candidate) => candidate.label === label)
        items = item?.submenu?.items
      }
      if (!item?.enabled) return false
      item.click()
      return true
    }, path)
  await expect.poll(click, { timeout: 15_000 }).toBe(true)
}

const pickFile = (app: ElectronApplication, file: string) =>
  app.evaluate(({ dialog }, picked) => {
    dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [picked] })
  }, file)

const part = async (file: string, name: string): Promise<string> =>
  (await (await JSZip.loadAsync(readFileSync(file))).file(name)?.async('string')) ?? ''

const mediaOf = async (file: string): Promise<Array<{ name: string; base64: string }>> => {
  const zip = await JSZip.loadAsync(readFileSync(file))
  const names = Object.keys(zip.files).filter(
    (name) => name.startsWith('word/media/') && !zip.files[name]!.dir,
  )
  return Promise.all(
    names.map(async (name) => ({ name, base64: await zip.file(name)!.async('base64') })),
  )
}

/** adds parts to a package: their files, relationships of the document and content types */
async function withParts(
  docx: Buffer,
  parts: Array<{ name: string; xml: string; rel: string; type: string; id: string }>,
  moreRels = '',
): Promise<Buffer> {
  const zip = await JSZip.loadAsync(docx)
  const patch = async (path: string, close: string, add: string) =>
    zip.file(path, (await zip.file(path)!.async('string')).replace(close, add + close))
  for (const { name, xml } of parts) zip.file(`word/${name}`, xml)
  await patch(
    '[Content_Types].xml',
    '</Types>',
    parts
      .map((p) => `<Override PartName="/word/${p.name}" ContentType="${PART}.${p.type}+xml"/>`)
      .join(''),
  )
  await patch(
    'word/_rels/document.xml.rels',
    '</Relationships>',
    parts
      .map((p) => `<Relationship Id="${p.id}" Type="${REL}/${p.rel}" Target="${p.name}"/>`)
      .join('') + moreRels,
  )
  return zip.generateAsync({ type: 'nodebuffer' })
}

async function open(docPath: string) {
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: VIDEO_DIR,
    openFile: docPath,
  })
  const page = await waitForPageWithUrl(launched.app, '://docs/')
  await page.waitForFunction(
    () => Boolean((window as unknown as { __aidocs?: { editor?: unknown } }).__aidocs?.editor),
    undefined,
    { timeout: 30_000 },
  )
  return { launched, app: launched.app, page }
}

async function openLinks(app: ElectronApplication, page: Page) {
  await clickMenu(app, ['Edit', 'Links…'])
  const dialog = page.locator('.links-dialog')
  await expect(dialog).toBeVisible({ timeout: 15_000 })
  return dialog
}

test('a page code typed between field braces in a header is the live page number', async () => {
  test.skip(!IS_MAC, 'Cmd+F9 is a chord of Word for Mac; other platforms keep their own')
  test.setTimeout(180_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-header-braces-')))
  const docPath = join(dir, 'header.docx')
  const header = `<?xml version="1.0" encoding="UTF-8"?><w:hdr ${W} ${R}><w:p>${run('Sheet')}</w:p></w:hdr>`
  writeFileSync(
    docPath,
    await withParts(
      await docxWith(
        para('First sheet') +
          '<w:p><w:r><w:br w:type="page"/></w:r></w:p>' +
          para('Second sheet') +
          `<w:sectPr><w:headerReference w:type="default" r:id="rIdHdr"/>${PAGE_SETUP}</w:sectPr>`,
      ),
      [{ name: 'header1.xml', xml: header, rel: 'header', type: 'header', id: 'rIdHdr' }],
    ),
  )
  const { launched, app, page } = await open(docPath)
  try {
    const top = page.locator('.page-wrap > .page-hf-header')
    await expect(top).toContainText('Sheet', { timeout: 30_000 })
    await page.waitForTimeout(1500)
    await top.dblclick()
    const strip = top.locator('.page-hf-editor')
    await expect(strip).toBeVisible()
    await page.keyboard.press('End')
    await page.keyboard.type(' ')
    await page.keyboard.press('Meta+F9')
    await expect(strip.locator('.doc-field-code-open')).toHaveCount(1)
    await page.keyboard.type('PAGE')
    await page.keyboard.press('F9')
    await expect(strip.locator('.doc-field-code-open')).toHaveCount(0)
    await expect(strip.locator('.hf-field[data-hf-num="1"]')).toHaveCount(1)
    await page.getByRole('button', { name: 'Close Header and Footer' }).click()
    await expect(strip).toHaveCount(0)
    // each sheet shows its own number
    await expect(top).toContainText('Sheet 1')
    await expect(page.locator('.page-gap-hf.page-hf-header').first()).toContainText('Sheet 2')
    await saveFromMenu(app)
    await expect
      .poll(() => part(docPath, 'word/header1.xml'), { timeout: 30_000 })
      .toContain(' PAGE ')
    expect(await part(docPath, 'word/header1.xml')).not.toContain('w:dirty')
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    rmSync(dir, { recursive: true, force: true })
  }
})

test('link fields of a header, a footnote and a text box are listed under Edit > Links, locked, given another source and broken; Undo takes the header lock back', async () => {
  test.setTimeout(360_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-links-parts-')))
  const docPath = join(dir, 'host.docx')
  const otherPath = join(dir, 'other.docx')
  writeFileSync(otherPath, await docxWith(para('Other terms')))
  const include = (file: string) => `INCLUDETEXT "${join(dir, file)}" Clause`
  const sheet = `LINK Excel.Sheet.12 "${join(dir, 'book.xlsx')}" "Sheet1!R1C1" \\t`
  const header =
    `<?xml version="1.0" encoding="UTF-8"?><w:hdr ${W} ${R}>` +
    `<w:p>${run('Terms: ')}${field(include('terms.docx'), run('as agreed'))}</w:p></w:hdr>`
  const footnotes =
    `<?xml version="1.0" encoding="UTF-8"?><w:footnotes ${W}>` +
    '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>' +
    '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>' +
    `<w:footnote w:id="2"><w:p><w:r><w:footnoteRef/></w:r>${run(' Total ')}${field(sheet, run('42'))}</w:p></w:footnote>` +
    '</w:footnotes>'
  const boxed = `<w:txbxContent><w:p>${run('Boxed ')}${field(include('boxed.docx'), run('boxed terms'))}</w:p></w:txbxContent>`
  // a text box as Word writes it: the drawing, and the same content again as its fallback
  const textBox =
    '<w:p><w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
    '<mc:Choice Requires="wps"><w:drawing>' +
    '<wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="251659264" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
    '<wp:simplePos x="0" y="0"/>' +
    '<wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>' +
    '<wp:positionV relativeFrom="paragraph"><wp:posOffset>300000</wp:posOffset></wp:positionV>' +
    '<wp:extent cx="3000000" cy="1200000"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapTopAndBottom/>' +
    '<wp:docPr id="21" name="Text Box 21"/><wp:cNvGraphicFramePr/>' +
    '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
    '<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="3000000" cy="1200000"/></a:xfrm>' +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:ln w="9525"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></wps:spPr>' +
    `<wps:txbx>${boxed}</wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice>` +
    '<mc:Fallback><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" style="position:absolute;width:236pt;height:94pt">' +
    `<v:textbox>${boxed}</v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r></w:p>`
  writeFileSync(
    docPath,
    await withParts(
      await docxWith(
        para('Host first') +
          `<w:p>${run('Noted')}<w:r><w:footnoteReference w:id="2"/></w:r></w:p>` +
          textBox +
          para('Host last') +
          `<w:sectPr><w:headerReference w:type="default" r:id="rIdHdr"/>${PAGE_SETUP}</w:sectPr>`,
      ),
      [
        { name: 'header1.xml', xml: header, rel: 'header', type: 'header', id: 'rIdHdr' },
        { name: 'footnotes.xml', xml: footnotes, rel: 'footnotes', type: 'footnotes', id: 'rIdFn' },
      ],
    ),
  )
  const headerXml = () => part(docPath, 'word/header1.xml')
  const { launched, app, page } = await open(docPath)
  try {
    await expect(page.locator('.doc-page p', { hasText: 'Host last' })).toBeVisible({
      timeout: 30_000,
    })
    let dialog = await openLinks(app, page)
    let rows = dialog.locator('button.links-row')
    // the text box's field once, though the file holds it twice; then the header's, then the note's
    await expect(rows).toHaveCount(3)
    await expect(rows.nth(0)).toContainText('boxed.docx')
    await expect(rows.nth(1)).toContainText('terms.docx')
    await expect(rows.nth(1)).toContainText('Clause')
    await expect(rows.nth(2)).toContainText('book.xlsx')
    await page.screenshot({ path: test.info().outputPath('links-header-note-box.png') })

    // Locked on the header's field, written into the part with every other byte kept
    await rows.nth(1).click()
    const locked = dialog.locator('input[name="links-locked"]')
    await expect(locked).toBeEnabled()
    await locked.check()
    await expect(rows.nth(1)).toContainText('Locked')
    await dialog.locator('button[name="close"]').click()
    await saveFromMenu(app)
    await expect.poll(headerXml, { timeout: 30_000 }).toContain('w:fldLock="true"')
    expect(await headerXml()).toBe(
      header.replace('w:fldCharType="begin"/>', 'w:fldCharType="begin" w:fldLock="true"/>'),
    )

    // Undo takes the lock back, like a change to a link of the text
    await page.locator('.doc-page p', { hasText: 'Host first' }).click()
    await page.keyboard.press('ControlOrMeta+z')
    dialog = await openLinks(app, page)
    rows = dialog.locator('button.links-row')
    await expect(rows.nth(1)).toContainText('terms.docx')
    await expect(rows.nth(1)).not.toContainText('Locked')
    await dialog.locator('button[name="close"]').click()
    await saveFromMenu(app)
    await expect.poll(headerXml, { timeout: 30_000 }).toBe(header)

    // Change Source on the header's field, Break Link on the note's, Locked on the text box's
    dialog = await openLinks(app, page)
    rows = dialog.locator('button.links-row')
    await rows.nth(1).click()
    await pickFile(app, otherPath)
    await dialog.locator('button[name="change"]').click()
    await expect(rows.nth(1)).toContainText('other.docx')
    await rows.nth(2).click()
    page.once('dialog', (confirm) => void confirm.accept())
    await dialog.locator('button[name="break"]').click()
    await expect(rows).toHaveCount(2)
    await rows.nth(0).click()
    await dialog.locator('input[name="links-locked"]').check()
    await expect(rows.nth(0)).toContainText('Locked')
    await dialog.locator('button[name="close"]').click()
    await saveFromMenu(app)
    await expect.poll(headerXml, { timeout: 30_000 }).toContain('other.docx')
    expect(await headerXml()).toBe(
      header.replace(` ${include('terms.docx')} `, ` INCLUDETEXT "${otherPath}" Clause `),
    )
    // the note keeps what the field showed, without the field
    const notes = await part(docPath, 'word/footnotes.xml')
    expect(notes).not.toContain('LINK Excel')
    expect(notes).not.toContain('w:fldChar')
    expect(notes).toContain('>42<')
    // the drawing and its fallback copy are locked together
    const body = await part(docPath, 'word/document.xml')
    expect(body.match(/w:fldLock="true"/g)).toHaveLength(2)
    expect(body.match(/boxed\.docx/g)).toHaveLength(2)

    // read again from the file
    await closeAndSaveVideo(launched, VIDEO_DIR)
    const again = await open(docPath)
    try {
      await expect(again.page.locator('.doc-page p', { hasText: 'Host last' })).toBeVisible({
        timeout: 30_000,
      })
      const reopened = (await openLinks(again.app, again.page)).locator('button.links-row')
      await expect(reopened).toHaveCount(2)
      await expect(reopened.nth(0)).toContainText('boxed.docx')
      await expect(reopened.nth(0)).toContainText('Locked')
      await expect(reopened.nth(1)).toContainText('other.docx')
    } finally {
      await closeAndSaveVideo(again.launched, VIDEO_DIR)
    }
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR).catch(() => {})
    rmSync(dir, { recursive: true, force: true })
  }
})

/** a 24-bit BMP of one colour */
function bmp(width: number, height: number, [r, g, b]: [number, number, number]): Buffer {
  const row = Math.ceil((width * 3) / 4) * 4
  const out = Buffer.alloc(54 + row * height)
  out.write('BM')
  out.writeUInt32LE(out.length, 2)
  out.writeUInt32LE(54, 10)
  out.writeUInt32LE(40, 14)
  out.writeInt32LE(width, 18)
  out.writeInt32LE(height, 22)
  out.writeUInt16LE(1, 26)
  out.writeUInt16LE(24, 28)
  out.writeUInt32LE(row * height, 34)
  for (let y = 0; y < height; y++)
    for (let x = 0; x < width; x++) out.set([b, g, r], 54 + y * row + x * 3)
  return out
}

/** a picture in a line of text that is embedded and names an outside file, as Word writes one */
const linkedPicture = (id: number, linkId: string) =>
  `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="762000" cy="381000"/>` +
  `<wp:docPr id="${id}" name="Picture ${id}"/>` +
  '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
  `<pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="Picture ${id}"/><pic:cNvPicPr/></pic:nvPicPr>` +
  `<pic:blipFill><a:blip r:embed="rIdImg" r:link="${linkId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
  '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="762000" cy="381000"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>' +
  '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>'

test('Update Now reads a linked BMP, and Change Picture takes a WebP from the clipboard: both are kept as PNG', async () => {
  test.setTimeout(240_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-picture-formats-')))
  const docPath = join(dir, 'pictures.docx')
  const bmpPath = join(dir, 'logo.bmp')
  writeFileSync(bmpPath, bmp(40, 20, [220, 40, 40]))
  writeFileSync(
    docPath,
    await withParts(
      await docxWith(
        `<w:p>${run('Logo ')}${linkedPicture(11, 'rIdLogo')}</w:p>` +
          `<w:p>${pictureRun(1, 40, 10, 160, 120)}</w:p>` +
          ['Two', 'Three', 'Four', 'Five', 'Six'].map(para).join('') +
          `<w:sectPr>${PAGE_SETUP}</w:sectPr>`,
      ),
      [],
      `<Relationship Id="rIdLogo" Type="${REL}/image" Target="${pathToFileURL(bmpPath).href}" TargetMode="External"/>`,
    ),
  )
  const { launched, app, page } = await open(docPath)
  try {
    const inLine = page.locator('.doc-page img.doc-inline-img')
    await expect(inLine).toHaveCount(1, { timeout: 30_000 })
    const embedded = await inLine.getAttribute('src')
    const before = await mediaOf(docPath)

    const dialog = await openLinks(app, page)
    const rows = dialog.locator('button.links-row')
    await expect(rows).toHaveCount(1)
    await expect(rows.nth(0)).toContainText('logo.bmp')
    await rows.nth(0).click()
    await dialog.locator('button[name="update"]').click()
    await expect(rows.nth(0)).toContainText('Updated')
    await expect.poll(() => inLine.getAttribute('src')).not.toBe(embedded)
    expect(await inLine.getAttribute('src')).toMatch(/^data:image\/png;base64,/)
    await dialog.locator('button[name="close"]').click()

    // a WebP handed to the page as the clipboard's content: twice as wide as it is tall
    const block = '.doc-page[contenteditable="true"] .doc-protected img'
    const blockSrc = await page.locator(block).getAttribute('src')
    await page.evaluate(async () => {
      const canvas = document.createElement('canvas')
      canvas.width = 40
      canvas.height = 20
      const ctx = canvas.getContext('2d')!
      ctx.fillStyle = 'rgb(0, 120, 220)'
      ctx.fillRect(0, 0, 40, 20)
      const webp = await new Promise<Blob>((resolve) =>
        canvas.toBlob((blob) => resolve(blob!), 'image/webp'),
      )
      if (webp.type !== 'image/webp') throw new Error(`no WebP from the canvas: ${webp.type}`)
      const item = { types: ['image/webp'], getType: async () => webp }
      navigator.clipboard.read = async () => [item as unknown as ClipboardItem]
    })
    await page.locator(block).first().click({ button: 'right' })
    const menu = page.locator('.ctx-menu')
    await menu.waitFor({ timeout: 15_000 })
    await menu.locator('.ctx-item', { hasText: 'Change Picture' }).hover()
    const fromClipboard = menu.locator('.ctx-submenu .ctx-item', { hasText: 'From Clipboard' })
    await expect(fromClipboard).toBeEnabled()
    await fromClipboard.click()
    await expect.poll(() => page.locator(block).getAttribute('src')).not.toBe(blockSrc)
    expect(await page.locator(block).getAttribute('src')).toMatch(/^data:image\/png;base64,/)
    // the width stays, the height follows the new picture
    await expect
      .poll(async () => {
        const [at] = await rects(page, block)
        return at ? [Math.round(at.width), Math.round(at.height)] : []
      })
      .toEqual([160, 80])

    await saveFromMenu(app)
    await expect
      .poll(async () => (await mediaOf(docPath)).length, { timeout: 30_000 })
      .toBeGreaterThan(before.length)
    const media = await mediaOf(docPath)
    // PNG bytes under PNG names: nothing of the BMP or the WebP is stored as it came
    expect(media.every((m) => /\.png$/.test(m.name) && m.base64.startsWith('iVBOR'))).toBe(true)
    const xml = await part(docPath, 'word/document.xml')
    const rels = await part(docPath, 'word/_rels/document.xml.rels')
    const link = /<a:blip\b[^>]*\br:link="([^"]+)"/.exec(xml)?.[1]
    expect(new RegExp(`Id="${link}"[^>]*Target="([^"]*)"`).exec(rels)?.[1]).toBe(
      pathToFileURL(bmpPath).href,
    )
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    rmSync(dir, { recursive: true, force: true })
  }
})

test('an index page range whose bookmark opens and closes between paragraphs lists its range; a SET whose bookmark closes behind the field is in an editable paragraph', async () => {
  test.setTimeout(240_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-index-set-')))
  const docPath = join(dir, 'index.docx')
  const xe = (code: string) => fld('begin') + instr(code) + fld('end')
  const ranSet =
    field('SET Rate "5%"', `<w:bookmarkStart w:id="3" w:name="Rate"/>${run('5%')}`) +
    '<w:bookmarkEnd w:id="3"/>'
  writeFileSync(
    docPath,
    await docxWith(
      `<w:p>${run('Terms')}${ranSet}${run(' agreed')}</w:p>` +
        '<w:bookmarkStart w:id="1" w:name="Orchard"/>' +
        `<w:p>${run('Orchard notes')}${xe('XE "Apple"')}</w:p>` +
        '<w:p><w:r><w:br w:type="page"/></w:r></w:p>' +
        `<w:p>${run('More orchard notes')}${xe('XE "Orchards" \\r Orchard')}</w:p>` +
        // another bookmark stands between the last paragraph and the end of the range
        '<w:bookmarkStart w:id="2" w:name="Aside"/><w:bookmarkEnd w:id="2"/>' +
        '<w:bookmarkEnd w:id="1"/>' +
        para('Index goes here') +
        para('After the index') +
        `<w:sectPr>${PAGE_SETUP}<w:cols w:space="720"/></w:sectPr>`,
    ),
  )
  const { launched, app, page } = await open(docPath)
  try {
    const spot = page.locator('.doc-page p', { hasText: 'Index goes here' })
    await expect(spot).toBeVisible({ timeout: 30_000 })
    // the paragraph of the SET is text like any other, not a locked block
    const terms = page.locator('.doc-page p', { hasText: 'Terms' }).first()
    await expect(terms.locator('[data-instr-field^="SET Rate"]')).toHaveCount(1)
    await terms.click()
    await page.keyboard.press('Home')
    await page.keyboard.type('Our ')
    await expect(page.locator('.doc-page p', { hasText: 'Our Terms' })).toHaveCount(1)
    await saveFromMenu(app)
    await expect
      .poll(() => part(docPath, 'word/document.xml'), { timeout: 30_000 })
      .toContain('Our ')
    const saved = await part(docPath, 'word/document.xml')
    // rewritten with its bookmark around its result, once
    expect(saved).toMatch(
      / SET Rate (?:"|&quot;)5%(?:"|&quot;) <\/w:instrText><\/w:r><w:r><w:fldChar w:fldCharType="separate"\/><\/w:r><w:bookmarkStart w:id="(\d+)" w:name="Rate"\/><w:r>(?:<w:rPr>.*?<\/w:rPr>)?<w:t[^>]*>5%<\/w:t><\/w:r><w:bookmarkEnd w:id="\1"\/><w:r><w:fldChar w:fldCharType="end"\/>/,
    )
    expect(saved.match(/w:name="Rate"/g)).toHaveLength(1)

    const pageText = async () =>
      (await page.locator('main.editor-scroll .doc-page').allInnerTexts())
        .join('\n')
        .replace(/[ \t]+/g, ' ')
    await page.locator('.ribbon-tab', { hasText: /^References$/ }).click()
    await spot.click()
    await page.keyboard.press('End')
    await page
      .locator('[data-ribbon-body] button:is(.rb-big, .rb-small):not(.rb-group-fold)', {
        hasText: 'Insert Index',
      })
      .click()
    // from the page the bookmark opens on to the page it closes on
    await expect.poll(pageText, { timeout: 30_000 }).toMatch(/Orchards, 1–2/)
    expect(await pageText()).toMatch(/Apple, 1/)
    await page.screenshot({ path: test.info().outputPath('index-range-between-paragraphs.png') })
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    rmSync(dir, { recursive: true, force: true })
  }
})
