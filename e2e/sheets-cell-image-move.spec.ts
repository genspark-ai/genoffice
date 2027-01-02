import { test, expect } from '@playwright/test'
import { mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { crc32, deflateSync } from 'node:zlib'
import JSZip from 'jszip'
import type { Page } from '@playwright/test'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl, screenshotPath } from './helpers'
import { cellCentre } from './sheets-grid'

// the cell positions are read through Univer's Facade
process.env.GENOFFICE_DEBUG_HOOKS = '1'

const SIZE = 48
const MID = SIZE / 2 - 0.5
/// Three pictures that are told apart on sight.
const PICTURES = {
  'Green box': png([40, 140, 70], (x, y) => Math.max(Math.abs(x - MID), Math.abs(y - MID)) < 19),
  'Red disc': png([214, 45, 50], (x, y) => Math.hypot(x - MID, y - MID) < 22),
  'Blue wedge': png([35, 90, 200], (x, y) => y > 4 && y < 44 && Math.abs(x - MID) < (y - 4) / 2),
}
const NAMES = Object.keys(PICTURES) as (keyof typeof PICTURES)[]

function png(color: number[], inside: (x: number, y: number) => boolean): Buffer {
  const chunk = (type: string, data: Buffer): Buffer => {
    const body = Buffer.concat([Buffer.from(type), data])
    const out = Buffer.alloc(body.length + 8)
    out.writeUInt32BE(data.length, 0)
    body.copy(out, 4)
    out.writeUInt32BE(crc32(body), body.length + 4)
    return out
  }
  const header = Buffer.alloc(13)
  header.writeUInt32BE(SIZE, 0)
  header.writeUInt32BE(SIZE, 4)
  header.set([8, 6], 8) // 8-bit RGBA
  const rows = Array.from({ length: SIZE }, (_, y) => [
    0,
    ...Array.from({ length: SIZE }, (_, x) =>
      inside(x, y) ? [...color, 255] : [0, 0, 0, 0],
    ).flat(),
  ])
  return Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk('IHDR', header),
    chunk('IDAT', deflateSync(Buffer.from(rows.flat()))),
    chunk('IEND', Buffer.alloc(0)),
  ])
}

/// A stock list, A1:C4, with a picture placed in each cell of column B.
async function photoList(path: string): Promise<void> {
  const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
  const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const rich = 'http://schemas.microsoft.com/office/spreadsheetml/2017/richdata'
  const packaged = 'http://schemas.openxmlformats.org/package/2006'
  const xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
  const text = (at: string, value: string): string =>
    `<c r="${at}" t="inlineStr"><is><t>${value}</t></is></c>`
  const stock = [30, 10, 20]
  const rows = NAMES.map(
    (name, index) =>
      `<row r="${index + 2}" ht="45" customHeight="1">${text(`A${index + 2}`, name)}` +
      `<c r="B${index + 2}" t="e" vm="${index + 1}"><v>#VALUE!</v></c>` +
      `<c r="C${index + 2}"><v>${stock[index]}</v></c></row>`,
  )
  const each = (part: (index: number) => string): string => NAMES.map((_, i) => part(i)).join('')
  const relationships = (entries: [string, string][]): string =>
    `${xml}<Relationships xmlns="${packaged}/relationships">${entries
      .map(
        ([type, target], i) => `<Relationship Id="rId${i + 1}" Type="${type}" Target="${target}"/>`,
      )
      .join('')}</Relationships>`
  const spreadsheet = 'application/vnd.openxmlformats-officedocument.spreadsheetml'
  const overrides: [string, string][] = [
    ['/xl/workbook.xml', `${spreadsheet}.sheet.main+xml`],
    ['/xl/worksheets/sheet1.xml', `${spreadsheet}.worksheet+xml`],
    ['/xl/metadata.xml', `${spreadsheet}.sheetMetadata+xml`],
    ['/xl/richData/richValueRel.xml', 'application/vnd.ms-excel.richvaluerel+xml'],
    ['/xl/richData/rdrichvalue.xml', 'application/vnd.ms-excel.rdrichvalue+xml'],
    ['/xl/richData/rdrichvaluestructure.xml', 'application/vnd.ms-excel.rdrichvaluestructure+xml'],
  ]
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    `${xml}<Types xmlns="${packaged}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>${overrides
      .map(([part, type]) => `<Override PartName="${part}" ContentType="${type}"/>`)
      .join('')}</Types>`,
  )
  zip.file('_rels/.rels', relationships([[`${office}/officeDocument`, 'xl/workbook.xml']]))
  zip.file(
    'xl/workbook.xml',
    `${xml}<workbook xmlns="${main}" xmlns:r="${office}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
  )
  const microsoft = 'http://schemas.microsoft.com/office'
  zip.file(
    'xl/_rels/workbook.xml.rels',
    relationships([
      [`${office}/worksheet`, 'worksheets/sheet1.xml'],
      [`${office}/sheetMetadata`, 'metadata.xml'],
      [`${microsoft}/2022/10/relationships/richValueRel`, 'richData/richValueRel.xml'],
      [`${microsoft}/2017/06/relationships/rdRichValue`, 'richData/rdrichvalue.xml'],
      [
        `${microsoft}/2017/06/relationships/rdRichValueStructure`,
        'richData/rdrichvaluestructure.xml',
      ],
    ]),
  )
  zip.file(
    'xl/worksheets/sheet1.xml',
    `${xml}<worksheet xmlns="${main}"><cols><col min="1" max="3" width="14" customWidth="1"/></cols><sheetData><row r="1">${text('A1', 'Item')}${text('B1', 'Photo')}${text('C1', 'Stock')}</row>${rows.join('')}</sheetData></worksheet>`,
  )
  zip.file(
    'xl/metadata.xml',
    `${xml}<metadata xmlns="${main}" xmlns:xlrd="${rich}"><metadataTypes count="1"><metadataType name="XLRICHVALUE" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1"/></metadataTypes><futureMetadata name="XLRICHVALUE" count="3">${each((i) => `<bk><extLst><ext uri="{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}"><xlrd:rvb i="${i}"/></ext></extLst></bk>`)}</futureMetadata><valueMetadata count="3">${each((i) => `<bk><rc t="1" v="${i}"/></bk>`)}</valueMetadata></metadata>`,
  )
  zip.file(
    'xl/richData/richValueRel.xml',
    `${xml}<richValueRels xmlns="http://schemas.microsoft.com/office/spreadsheetml/2022/richvaluerel" xmlns:r="${office}">${each((i) => `<rel r:id="rId${i + 1}"/>`)}</richValueRels>`,
  )
  zip.file(
    'xl/richData/_rels/richValueRel.xml.rels',
    relationships(NAMES.map((_, i) => [`${office}/image`, `../media/image${i + 1}.png`])),
  )
  zip.file(
    'xl/richData/rdrichvalue.xml',
    `${xml}<rvData xmlns="${rich}" count="3">${each((i) => `<rv s="0"><v>${i}</v><v>5</v></rv>`)}</rvData>`,
  )
  zip.file(
    'xl/richData/rdrichvaluestructure.xml',
    `${xml}<rvStructures xmlns="${rich}" count="1"><s t="_localImage"><k n="_rvRel:LocalImageIdentifier" t="i"/><k n="CalcOrigin" t="i"/></s></rvStructures>`,
  )
  NAMES.forEach((name, i) => zip.file(`xl/media/image${i + 1}.png`, PICTURES[name]))
  await writeFile(path, await zip.generateAsync({ type: 'nodebuffer' }))
}

/// The pictures on screen, each by the cell it is drawn in.
async function shownPictures(page: Page): Promise<Record<string, string>> {
  const drawn = await page.locator('.xlsx-cell-image img').evaluateAll((images) =>
    images.map((image) => {
      const { x, y, width, height } = image.getBoundingClientRect()
      return { src: (image as HTMLImageElement).src, x: x + width / 2, y: y + height / 2 }
    }),
  )
  const shown: Record<string, string> = {}
  for (let row = 0; row < 8; row += 1) {
    for (let column = 0; column < 6; column += 1) {
      const centre = await cellCentre(page, row, column)
      const here = drawn.filter(
        ({ x, y }) => Math.abs(x - centre.x) < 10 && Math.abs(y - centre.y) < 5,
      )
      for (const { src } of here) {
        const name = NAMES.find((entry) => src.endsWith(PICTURES[entry].toString('base64')))
        shown[`${'ABCDEF'[column]}${row + 1}`] = name ?? 'unknown'
      }
    }
  }
  return shown
}

async function clickCell(page: Page, row: number, column: number): Promise<void> {
  const { x, y } = await cellCentre(page, row, column)
  await page.mouse.click(x, y)
}

/// The cells of the saved file that name a picture, and the one they name.
async function savedPictures(path: string): Promise<Record<string, string>> {
  const zip = await JSZip.loadAsync(await readFile(path))
  const sheet = await zip.file('xl/worksheets/sheet1.xml')!.async('string')
  const cells = sheet.matchAll(/<c r="([A-Z]+\d+)"[^>]*\bvm="(\d)"[^>]*><v>#VALUE!<\/v>/g)
  return Object.fromEntries([...cells].map(([, at, vm]) => [at, NAMES[Number(vm) - 1]]))
}

test('pictures in cells go with their row through a sort and with their cell through a cut, and are saved there (genoffice#3548)', async () => {
  const workbook = join(await mkdtemp(join(tmpdir(), 'genoffice-cell-image-move-')), 'list.xlsx')
  await photoList(workbook)
  const asOpened = { B2: 'Green box', B3: 'Red disc', B4: 'Blue wedge' }
  const byName = { B2: 'Blue wedge', B3: 'Green box', B4: 'Red disc' }
  const moved = { B2: 'Blue wedge', E3: 'Green box', B4: 'Red disc' }

  const first = await launchShell({
    onboardingSeen: true,
    videoDir: 'sheets-cell-image-move',
    openFile: workbook,
  })
  try {
    const sheets = await waitForPageWithUrl(first.app, '://sheets/')
    const shown = (expected: Record<string, string>): Promise<void> =>
      expect(async () => expect(await shownPictures(sheets)).toEqual(expected)).toPass({
        timeout: 15_000,
      })
    await shown(asOpened)

    await clickCell(sheets, 1, 0)
    for (const arrow of ['ArrowRight', 'ArrowRight', 'ArrowDown', 'ArrowDown']) {
      await sheets.keyboard.press(`Shift+${arrow}`)
    }
    await sheets.getByRole('button', { name: 'Data', exact: true }).click()
    await sheets.getByRole('button', { name: 'Sort A → Z', exact: true }).click()
    await shown(byName)
    await sheets.screenshot({ path: screenshotPath('sheets-cell-image-sorted') })

    await clickCell(sheets, 6, 4)
    await sheets.keyboard.press('ControlOrMeta+z')
    await shown(asOpened)
    await sheets.keyboard.press('ControlOrMeta+y')
    await shown(byName)

    await clickCell(sheets, 1, 1)
    await sheets.keyboard.press('ArrowDown')
    await first.app.evaluate(({ clipboard }) => clipboard.clear())
    await sheets.keyboard.press('ControlOrMeta+x')
    // pasted before the cut is on the clipboard, it would paste nothing
    await expect
      .poll(() => first.app.evaluate(({ clipboard }) => clipboard.availableFormats().length))
      .toBeGreaterThan(0)
    await clickCell(sheets, 2, 4)
    await sheets.keyboard.press('ControlOrMeta+v')
    await shown(moved)

    await first.app.evaluate(({ webContents }) => {
      const contents = webContents.getAllWebContents()
      contents.find((w) => w.getURL().includes('://sheets/'))?.send('menu:action', 'save')
    })
    await expect(async () => expect(await savedPictures(workbook)).toEqual(moved)).toPass({
      timeout: 20_000,
    })
  } finally {
    await closeAndSaveVideo(first, 'sheets-cell-image-move')
  }

  const second = await launchShell({
    onboardingSeen: true,
    videoDir: 'sheets-cell-image-move-reopen',
    openFile: workbook,
  })
  try {
    const sheets = await waitForPageWithUrl(second.app, '://sheets/')
    await expect(async () => expect(await shownPictures(sheets)).toEqual(moved)).toPass({
      timeout: 30_000,
    })

    // a new row above takes the pictures on screen down with it
    await sheets.evaluate(() => {
      interface Grid {
        getActiveWorkbook(): { getActiveSheet(): { insertRowBefore(row: number): void } }
      }
      const { univerAPI } = (window as unknown as { __genofficeDebug: { univerAPI: Grid } })
        .__genofficeDebug
      univerAPI.getActiveWorkbook().getActiveSheet().insertRowBefore(1)
    })
    const below = { B3: 'Blue wedge', E4: 'Green box', B5: 'Red disc' }
    await expect(async () => expect(await shownPictures(sheets)).toEqual(below)).toPass({
      timeout: 15_000,
    })
  } finally {
    await closeAndSaveVideo(second, 'sheets-cell-image-move-reopen')
  }
})
