import { test, expect, type ElectronApplication, type Page } from '@playwright/test'
import { mkdtemp, readdir, readFile, rm, stat, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { basename, join } from 'node:path'
import * as CFB from 'cfb'
import JSZip from 'jszip'
import { writePackageObject } from '../packages/compound-file/src/index'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

// the save step edits a cell through Univer's Facade
process.env.GENOFFICE_DEBUG_HOOKS = '1'

/**
 * Double-clicking an embedded object opens the file it holds, as Excel does
 * (genoffice#3339): an Office file in a GenOffice tab, any other file in the
 * system's app after a yes, a program never, and an object with nothing to
 * open says so.
 */

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships'
const XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'
const SHEET_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml'

interface Embedded {
  progId: string
  /** part under xl/embeddings; none for a linked object */
  part?: string
  rel?: 'package' | 'oleObject'
  bytes?: Uint8Array
}

async function workbook(text: string, objects: Embedded[] = []): Promise<Uint8Array> {
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.oleObject"/><Default Extension="xlsx" ContentType="${SHEET_TYPE}.sheet"/><Override PartName="/xl/workbook.xml" ContentType="${SHEET_TYPE}.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="${SHEET_TYPE}.worksheet+xml"/></Types>`,
  )
  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="${PKG_REL}"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
  )
  zip.file(
    'xl/workbook.xml',
    `<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="${MAIN}" xmlns:r="${REL}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
  )
  zip.file(
    'xl/_rels/workbook.xml.rels',
    `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="${PKG_REL}"><Relationship Id="rId1" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
  )
  const marker = (tag: string, row: number, col: number) =>
    `<${tag}><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></${tag}>`
  const records = objects.map((object, index) => {
    const source = object.part ? `r:id="rId${index + 1}"` : `link="[1]!''''"`
    const anchor = `<objectPr defaultSize="0"><anchor moveWithCells="1">${marker('from', 1 + index * 4, 1)}${marker('to', 4 + index * 4, 3)}</anchor></objectPr>`
    return `<oleObject progId="${object.progId}" shapeId="${1025 + index}" ${source}>${anchor}</oleObject>`
  })
  zip.file(
    'xl/worksheets/sheet1.xml',
    `<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="${MAIN}" xmlns:r="${REL}" xmlns:xdr="${XDR}"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>${text}</t></is></c></row></sheetData>${records.length ? `<oleObjects>${records.join('')}</oleObjects>` : ''}</worksheet>`,
  )
  const rels = objects.flatMap((object, index) =>
    object.part
      ? [
          `<Relationship Id="rId${index + 1}" Type="${REL}/${object.rel}" Target="../embeddings/${object.part}"/>`,
        ]
      : [],
  )
  if (rels.length) {
    zip.file(
      'xl/worksheets/_rels/sheet1.xml.rels',
      `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="${PKG_REL}">${rels.join('')}</Relationships>`,
    )
  }
  for (const object of objects) {
    if (object.part) zip.file(`xl/embeddings/${object.part}`, object.bytes!)
  }
  return zip.generateAsync({ type: 'uint8array' })
}

/** a compound file no application here knows how to open */
function equationObject(): Uint8Array {
  const cfb = CFB.utils.cfb_new()
  CFB.utils.cfb_add(cfb, 'Equation Native', Uint8Array.of(28, 0, 0, 0, 2, 0))
  return new Uint8Array(CFB.write(cfb, { type: 'buffer' }) as Uint8Array)
}

const text = (value: string) => new TextEncoder().encode(value)

interface Recorded {
  asked: string[]
  opened: string[]
  temp: string
}

const recorded = (app: ElectronApplication): Promise<Recorded> =>
  app.evaluate(({ app }) => {
    const scope = globalThis as { __asked?: string[]; __opened?: string[] }
    return { asked: scope.__asked ?? [], opened: scope.__opened ?? [], temp: app.getPath('temp') }
  })

const sheetsTabs = (app: ElectronApplication): Promise<number> =>
  app.evaluate(
    ({ webContents }) =>
      webContents.getAllWebContents().filter((wc) => wc.getURL().includes('://sheets/')).length,
  )

const object = (page: Page, serial: number) => page.locator(`[data-print-visual="ole-${serial}"]`)

test.describe('sheets: embedded objects', () => {
  test('double-click opens the embedded file, and says so when it cannot', async () => {
    test.setTimeout(180_000)
    const dir = await mkdtemp(join(tmpdir(), 'genoffice-sheets-object-'))
    const path = join(dir, 'embedded.xlsx')
    const inner = await workbook('inner sheet')
    const archive = writePackageObject({ fileName: 'C:\\Users\\me\\notes.zip', data: text('PK') })
    const program = writePackageObject({ fileName: '..\\..\\run.command', data: text('exit') })
    const equation = equationObject()
    await writeFile(
      path,
      await workbook('outer sheet', [
        { progId: 'Equation.3', part: 'oleObject1.bin', rel: 'oleObject', bytes: equation },
        { progId: 'Word.Document.12' },
        { progId: 'Package', part: 'oleObject2.bin', rel: 'oleObject', bytes: program },
        { progId: 'Package', part: 'oleObject3.bin', rel: 'oleObject', bytes: archive },
        {
          progId: 'Excel.Sheet.12',
          part: 'Microsoft_Excel_Worksheet1.xlsx',
          rel: 'package',
          bytes: inner,
        },
      ]),
    )

    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'sheets-open-embedded-object',
      openFile: path,
    })
    try {
      const { app } = launched
      const page = await waitForPageWithUrl(app, '://sheets/')
      await expect(page.locator('.xlsx-ole-placeholder')).toHaveCount(5, { timeout: 30_000 })
      await app.evaluate(({ dialog, shell }) => {
        const scope = globalThis as { __asked?: string[]; __opened?: string[] }
        scope.__asked = []
        scope.__opened = []
        dialog.showMessageBox = (async (...args: unknown[]) => {
          const options = args.at(-1) as { message: string; detail?: string }
          scope.__asked!.push(`${options.message} | ${options.detail ?? ''}`)
          return { response: 0, checkboxChecked: false }
        }) as typeof dialog.showMessageBox
        shell.openPath = async (opened: string) => {
          scope.__opened!.push(opened)
          return ''
        }
      })
      const toast = page.locator('.app-toast.show')

      await object(page, 1).dblclick()
      await expect(toast).toHaveText('This object cannot be opened here')

      await object(page, 2).dblclick()
      await expect(toast).toHaveText(
        'This object is linked to a file outside the workbook, so there is nothing to open here.',
      )

      await object(page, 3).dblclick()
      await expect
        .poll(async () => (await recorded(app)).asked)
        .toEqual([
          'This object holds a program or a script, which is not opened from a workbook. | run.command',
        ])
      expect((await recorded(app)).opened).toEqual([])

      // save: the objects stay in the file as they were, and still open
      await page.evaluate(() => {
        const debug = (window as unknown as Record<string, unknown>).__genofficeDebug as {
          univerAPI: {
            getActiveWorkbook(): {
              getActiveSheet(): { getRange(a1: string): { setValue(value: string): void } }
            }
          }
        }
        debug.univerAPI.getActiveWorkbook().getActiveSheet().getRange('F1').setValue('edited')
      })
      const before = (await stat(path)).mtimeMs
      await app.evaluate(({ webContents }) => {
        const wc = webContents.getAllWebContents().find((w) => w.getURL().includes('://sheets/'))
        wc?.send('menu:action', 'save')
      })
      await expect.poll(async () => (await stat(path)).mtimeMs).toBeGreaterThan(before)
      await expect(async () => {
        const saved = await JSZip.loadAsync(await readFile(path))
        const sheet = await saved.file('xl/worksheets/sheet1.xml')!.async('string')
        expect(sheet).toContain('edited')
        expect(sheet.match(/<oleObject /g)).toHaveLength(5)
        for (const [part, bytes] of [
          ['oleObject1.bin', equation],
          ['oleObject2.bin', program],
          ['oleObject3.bin', archive],
          ['Microsoft_Excel_Worksheet1.xlsx', inner],
        ] as const) {
          const kept = await saved.file(`xl/embeddings/${part}`)!.async('uint8array')
          expect(Buffer.from(kept).equals(Buffer.from(bytes)), part).toBe(true)
        }
      }).toPass({ timeout: 20_000 })
      await expect(page.locator('.xlsx-ole-placeholder')).toHaveCount(5)

      await object(page, 4).dblclick()
      await expect.poll(async () => (await recorded(app)).opened).toHaveLength(1)
      const after = await recorded(app)
      expect(after.asked[1]).toContain('Open “notes.zip”?')
      const copy = after.opened[0]!
      expect(copy.startsWith(join(after.temp, 'genoffice-embedded-objects'))).toBe(true)
      expect(basename(copy)).toBe('notes.zip')
      expect((await readFile(copy)).toString()).toBe('PK')

      expect(await sheetsTabs(app)).toBe(1)
      await object(page, 5).dblclick()
      await expect.poll(() => sheetsTabs(app)).toBe(2)
      const copies = join(after.temp, 'genoffice-embedded-objects')
      const sheets: string[] = []
      for (const folder of await readdir(copies)) {
        for (const name of await readdir(join(copies, folder)).catch(() => [])) {
          if (name === 'Worksheet.xlsx') sheets.push(join(copies, folder, name))
        }
      }
      const newest = (
        await Promise.all(sheets.map(async (file) => ({ file, at: (await stat(file)).mtimeMs })))
      ).sort((a, b) => b.at - a.at)[0]!
      expect(Buffer.from(await readFile(newest.file)).equals(Buffer.from(inner))).toBe(true)
      // nothing was asked for an Office file, and the system was not handed it
      const end = await recorded(app)
      expect(end.asked).toHaveLength(2)
      expect(end.opened).toHaveLength(1)
    } finally {
      await closeAndSaveVideo(launched, 'sheets-open-embedded-object')
      await rm(dir, { recursive: true, force: true }).catch(() => {})
      await rm(launched.userDataDir, { recursive: true, force: true }).catch(() => {})
    }
  })
})
