/**
 * `<calcPr fullCalcOnLoad="1"/>` — the file declaring its own cached formula
 * results stale. The reader walks the zip's central directory and inflates the
 * single workbook part instead of loading the package.
 */
import { mkdtemp, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'

import JSZip from 'jszip'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'

import { readWorkbookCalcSettings } from '../src/main/workbook-calc-settings'

const WORKBOOK_HEAD =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
  '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>'

let dir = ''

async function writePackage(name: string, workbookXml: string, store = false): Promise<string> {
  const zip = new JSZip()
  // Parts around the workbook so its entry is not simply the first one.
  zip.file('[Content_Types].xml', '<Types/>')
  zip.file('xl/styles.xml', '<styleSheet/>')
  zip.file('xl/workbook.xml', workbookXml, store ? { compression: 'STORE' } : undefined)
  zip.file('xl/worksheets/sheet1.xml', '<worksheet/>')
  const path = join(dir, name)
  await writeFile(path, await zip.generateAsync({ type: 'nodebuffer' }))
  return path
}

beforeAll(async () => {
  dir = await mkdtemp(join(tmpdir(), 'calc-settings-'))
})

afterAll(async () => {
  await rm(dir, { recursive: true, force: true })
})

describe('readWorkbookCalcSettings', () => {
  it('reads the flag out of the workbook part', async () => {
    const path = await writePackage(
      'stale.xlsx',
      `${WORKBOOK_HEAD}<calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>`,
    )
    expect(await readWorkbookCalcSettings(path)).toEqual({ fullCalcOnLoad: true })
  })

  it('treats a missing calcPr as caches the file stands behind', async () => {
    const path = await writePackage('plain.xlsx', `${WORKBOOK_HEAD}</workbook>`)
    expect(await readWorkbookCalcSettings(path)).toEqual({ fullCalcOnLoad: false })
  })

  it('ignores an explicit zero', async () => {
    const path = await writePackage(
      'fresh.xlsx',
      `${WORKBOOK_HEAD}<calcPr calcId="191029" fullCalcOnLoad="0"/></workbook>`,
    )
    expect(await readWorkbookCalcSettings(path)).toEqual({ fullCalcOnLoad: false })
  })

  it('reads a stored (uncompressed) workbook part too', async () => {
    const path = await writePackage(
      'stored.xlsx',
      `${WORKBOOK_HEAD}<calcPr fullCalcOnLoad="true"/></workbook>`,
      true,
    )
    expect(await readWorkbookCalcSettings(path)).toEqual({ fullCalcOnLoad: true })
  })

  it('does not mistake another part for the workbook', async () => {
    const zip = new JSZip()
    zip.file('xl/workbook.xml', `${WORKBOOK_HEAD}</workbook>`)
    // A chart part that also carries a calcPr: only xl/workbook.xml counts.
    zip.file('xl/charts/chart1.xml', '<chart><calcPr fullCalcOnLoad="1"/></chart>')
    const path = join(dir, 'chart.xlsx')
    await writeFile(path, await zip.generateAsync({ type: 'nodebuffer' }))
    expect(await readWorkbookCalcSettings(path)).toEqual({ fullCalcOnLoad: false })
  })

  it('reports nothing for a file that is not a package', async () => {
    const path = join(dir, 'notes.txt')
    await writeFile(path, 'not a zip')
    expect(await readWorkbookCalcSettings(path)).toBeUndefined()
  })

  it('reports nothing for a path that does not exist', async () => {
    expect(await readWorkbookCalcSettings(join(dir, 'missing.xlsx'))).toBeUndefined()
  })
})
