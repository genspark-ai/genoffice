import { mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { test, expect } from '@playwright/test'
import JSZip from 'jszip'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const RELATIONS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml'

/** A workbook with its name in A1. */
async function workbook(name: string): Promise<Buffer> {
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      `<Override PartName="/xl/workbook.xml" ContentType="${TYPE}.sheet.main+xml"/>` +
      `<Override PartName="/xl/worksheets/sheet1.xml" ContentType="${TYPE}.worksheet+xml"/></Types>`,
  )
  zip.file(
    '_rels/.rels',
    `<Relationships xmlns="${RELATIONS}"><Relationship Id="rId1" Type="${OFFICE}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
  )
  zip.file(
    'xl/workbook.xml',
    `<workbook xmlns="${MAIN}" xmlns:r="${OFFICE}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
  )
  zip.file(
    'xl/_rels/workbook.xml.rels',
    `<Relationships xmlns="${RELATIONS}"><Relationship Id="rId1" Type="${OFFICE}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
  )
  zip.file(
    'xl/worksheets/sheet1.xml',
    `<worksheet xmlns="${MAIN}"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>${name}</t></is></c></row></sheetData></worksheet>`,
  )
  return zip.generateAsync({ type: 'nodebuffer' })
}

interface Facade {
  getActiveWorkbook(): {
    getActiveSheet(): {
      getRange(a1: string): { getValue(): unknown; activate(): unknown }
    } | null
  } | null
}

const ANSWERS = ['Save', "Don't Save", 'Cancel'] as const

test('sheets: File > Open asks about unsaved edits before it replaces the workbook', async () => {
  test.setTimeout(120_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-sheets-open-'))
  const file = (name: string): string => join(dir, `${name}.xlsx`)
  for (const name of ['first', 'second']) await writeFile(file(name), await workbook(name))
  const first = await readFile(file('first'))

  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'sheets-open-asks-first',
    openFile: file('first'),
    env: { GENOFFICE_DEBUG_HOOKS: '1' },
  })
  try {
    const sheets = await waitForPageWithUrl(launched.app, '://sheets/')
    const cells = (): Promise<unknown[]> =>
      sheets.evaluate(() => {
        const debug = (window as unknown as { __genofficeDebug?: { univerAPI: Facade } })
          .__genofficeDebug
        const sheet = debug?.univerAPI.getActiveWorkbook()?.getActiveSheet()
        return ['A1', 'B1'].map((a1) => sheet?.getRange(a1).getValue() ?? null)
      })
    const shows = (...values: unknown[]): Promise<void> =>
      expect.poll(cells, { timeout: 30_000 }).toEqual(values)
    /** Leaves the text in the cell editor of B1. */
    const type = async (text: string): Promise<void> => {
      const grid = await sheets.evaluate(() => {
        const all = [...document.querySelectorAll('canvas')].map((c) => c.getBoundingClientRect())
        const { x, y } = all.find(({ width, height }) => width > 500 && height > 300)!
        return { x, y }
      })
      // the click gives the grid the keyboard
      await sheets.mouse.click(grid.x + 300, grid.y + 200)
      await sheets.evaluate(() => {
        const debug = (window as unknown as { __genofficeDebug: { univerAPI: Facade } })
          .__genofficeDebug
        debug.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getRange('B1').activate()
      })
      await sheets.keyboard.type(text, { delay: 40 })
    }
    /** Picks the file and answers the question, if there is one. */
    const open = async (name: string, answer: (typeof ANSWERS)[number]) => {
      const asked = await launched.app.evaluateHandle(
        ({ dialog, webContents }, [filePath, response]) => {
          const asked = { count: 0 }
          dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [filePath] })
          dialog.showMessageBox = async () => {
            asked.count += 1
            return { response, checkboxChecked: false }
          }
          const all = webContents.getAllWebContents()
          all.find((wc) => wc.getURL().includes('://sheets/'))?.send('menu:action', 'open')
          return asked
        },
        [file(name), ANSWERS.indexOf(answer)] as const,
      )
      return (): Promise<number> => asked.evaluate(({ count }) => count)
    }
    const shell = await waitForPageWithUrl(launched.app, 'shell/out')
    const tab = shell.locator('.tab-bar .tab-item:not(.tab-home)')

    const asks = async (name: string, answer: (typeof ANSWERS)[number]): Promise<void> => {
      const asked = await open(name, answer)
      await expect.poll(asked, { timeout: 15_000 }).toBe(1)
    }

    await shows('first', null)
    const asked = await open('second', 'Cancel')
    await shows('second', null)
    expect(await asked()).toBe(0)

    await type('kept')
    await asks('first', 'Cancel')
    await sheets.waitForTimeout(1_000)
    await shows('second', null)
    await expect(tab).toContainText('second.xlsx')

    // the text in the cell editor is saved, too
    await asks('first', 'Save')
    await shows('first', null)
    await expect(tab).toContainText('first.xlsx')

    await type('given up')
    await asks('second', "Don't Save")
    await shows('second', 'kept')
    expect(await readFile(file('first'))).toEqual(first)

    // the same file again: it is read after the save
    await type('changed')
    await asks('second', 'Save')
    await shows('second', 'changed')
  } finally {
    await closeAndSaveVideo(launched, 'sheets-open-asks-first')
  }
})
