import {
  test,
  expect,
  _electron as electron,
  type ElectronApplication,
  type Page,
} from '@playwright/test'
import { mkdtemp, readFile, writeFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { createRequire } from 'node:module'
import JSZip from 'jszip'
import type { SlidesApi } from '../apps/slides/src/shared/ipc'
import { holdEvaluations } from './helpers'

declare global {
  interface Window {
    slidesApi: SlidesApi
  }
}

/**
 * Rows and columns inserted into and deleted from a table that has a merged
 * cell, as PowerPoint works: a row or column put through the merged cell grows
 * it, and deleting the row or column that holds its text leaves the text in
 * what is left of it. Checked in the saved file.
 */

const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

const SLIDE = { cx: 9144000, cy: 5143500 }
const TABLE = { x: 1524000, y: 1143000, cols: [1016000, 2032000, 3048000], rowH: 571500 }

async function buildPptx(path: string): Promise<void> {
  const cell = (text: string, attrs = '') =>
    `<a:tc${attrs}><a:txBody><a:bodyPr/><a:lstStyle/><a:p>` +
    (text ? `<a:r><a:rPr lang="en-US"/><a:t>${text}</a:t></a:r>` : '<a:endParaRPr lang="en-US"/>') +
    '</a:p></a:txBody><a:tcPr/></a:tc>'
  const row = (cells: string) => `<a:tr h="${TABLE.rowH}">${cells}</a:tr>`
  // rows 0-1 of columns 0-1 are one merged cell
  const rows =
    row(
      cell('Head', ' rowSpan="2" gridSpan="2"') + cell('', ' rowSpan="2" hMerge="1"') + cell('a'),
    ) +
    row(cell('', ' gridSpan="2" vMerge="1"') + cell('', ' hMerge="1" vMerge="1"') + cell('b')) +
    row(cell('c') + cell('d') + cell('e'))
  const width = TABLE.cols.reduce((a, b) => a + b, 0)
  const slide =
    `<?xml version="1.0"?><p:sld ${P} ${R} ${A}><p:cSld><p:spTree>` +
    '<p:nvGrpSpPr/><p:grpSpPr/>' +
    '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="4" name="Table"/>' +
    '<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>' +
    `<p:xfrm><a:off x="${TABLE.x}" y="${TABLE.y}"/><a:ext cx="${width}" cy="${TABLE.rowH * 3}"/></p:xfrm>` +
    '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">' +
    `<a:tbl><a:tblPr/><a:tblGrid>${TABLE.cols.map((w) => `<a:gridCol w="${w}"/>`).join('')}</a:tblGrid>` +
    `${rows}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>` +
    '</p:spTree></p:cSld></p:sld>'
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>' +
      '<Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>' +
      '</Types>',
  )
  zip.file(
    '_rels/.rels',
    `<?xml version="1.0"?><Relationships xmlns="${RELS}">` +
      `<Relationship Id="rId1" Type="${OFFICE_DOC}/officeDocument" Target="ppt/presentation.xml"/>` +
      '</Relationships>',
  )
  zip.file(
    'ppt/presentation.xml',
    `<?xml version="1.0"?><p:presentation ${P} ${R} ${A}>` +
      '<p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst>' +
      `<p:sldSz cx="${SLIDE.cx}" cy="${SLIDE.cy}"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`,
  )
  zip.file(
    'ppt/_rels/presentation.xml.rels',
    `<?xml version="1.0"?><Relationships xmlns="${RELS}">` +
      `<Relationship Id="rId1" Type="${OFFICE_DOC}/slide" Target="slides/slide1.xml"/>` +
      '</Relationships>',
  )
  zip.file('ppt/slides/slide1.xml', slide)
  await writeFile(path, await zip.generateAsync({ type: 'nodebuffer' }))
}

async function openDeck(): Promise<{
  app: ElectronApplication
  page: Page
  dir: string
  pptx: string
}> {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-table-merged-'))
  const pptx = join(dir, 'deck.pptx')
  await buildPptx(pptx)
  const require = createRequire(resolve('apps/slides/package.json'))
  const { ELECTRON_RUN_AS_NODE: _node, ...env } = process.env
  const app = await electron.launch({
    executablePath: require('electron'),
    args: [
      ...(process.platform === 'linux' ? ['--no-sandbox', '--disable-gpu'] : []),
      resolve('apps/slides'),
      pptx,
    ],
    env: { ...env, GENOFFICE_USER_DATA: join(dir, 'user-data'), GENOFFICE_LANG: 'en' },
  })
  holdEvaluations(app)
  const page = await app.firstWindow()
  await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
  return { app, page, dir, pptx }
}

/** the centre of a cell on screen, from the slide's box and the table's place on it */
async function cellPoint(page: Page, row: number, col: number): Promise<[number, number]> {
  const box = (await page.locator('.stage-rel').first().boundingBox())!
  const left = TABLE.cols.slice(0, col).reduce((a, b) => a + b, 0)
  const x = (TABLE.x + left + TABLE.cols[col]! / 2) / SLIDE.cx
  const y = (TABLE.y + TABLE.rowH * (row + 0.5)) / SLIDE.cy
  return [box.x + x * box.width, box.y + y * box.height]
}

/**
 * A Table Layout control, whatever the window width: on a narrow window the
 * tab folds a group into one button, and the control sits in its dropdown.
 */
async function tableControl(page: Page, group: string, groupLabel: string, control: string) {
  const target = page.locator(`.ribbon-body ${control}`).first()
  const folded = page
    .locator(`.ribbon-body [data-rbgroup="${group}"] button.rb-big`)
    .filter({ hasText: new RegExp(`^${groupLabel}$`) })
  await expect(target.or(folded).first()).toBeVisible({ timeout: 15_000 })
  if (!(await target.isVisible())) await folded.click({ timeout: 15_000 })
  return target
}

const cellsOf = (page: Page) =>
  page.evaluate(async () => {
    const node = (await window.slidesApi.getRenderSlides())?.[0]?.nodes[0]
    return node?.type === 'table'
      ? node.cells.map((c) => `${c.row},${c.col}:${c.gridSpan ?? 1}x${c.rowSpan ?? 1}`)
      : []
  })

const cellTexts = (page: Page) =>
  page.evaluate(async () => {
    const node = (await window.slidesApi.getRenderSlides())?.[0]?.nodes[0]
    if (node?.type !== 'table') return {}
    return Object.fromEntries(
      node.cells.map((c) => [
        `${c.row},${c.col}`,
        (c.text?.lines ?? []).map((l) => l.runs.map((r) => r.text).join('')).join(''),
      ]),
    )
  })

/** a spot on the slide outside the table: a click there commits a cell and drops the selection */
async function emptySpot(page: Page): Promise<[number, number]> {
  const box = (await page.locator('.stage-rel').first().boundingBox())!
  return [box.x + box.width * 0.5, box.y + box.height * 0.93]
}

test('rows and columns are inserted and deleted through a merged cell', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck()
  const tab = page.locator('.ribbon-tab', { hasText: /^Table Layout$/ })
  const wait = { timeout: 15_000 }
  /** pick one cell of the unselected table and open Table Layout */
  const pickCell = async (row: number, col: number): Promise<void> => {
    await page.mouse.click(...(await emptySpot(page)))
    await expect(tab).toHaveCount(0)
    await page.mouse.click(...(await cellPoint(page, row, col)))
    await expect(tab).toBeVisible()
    await tab.click(wait)
  }
  const rowsCols = (control: string) => tableControl(page, 'tblRows', 'Rows & Columns', control)
  const insert = async (label: string): Promise<void> => {
    await (await rowsCols(`button.rb-big:has-text("${label}")`)).click(wait)
  }
  const remove = async (label: string): Promise<void> => {
    await (await rowsCols('button.rb-big:has-text("Delete")')).click(wait)
    await page.locator('.rb-menu button', { hasText: label }).click(wait)
  }
  try {
    await expect.poll(() => cellsOf(page)).toContain('0,0:2x2')

    // a row below row 0 runs through the merged cell: it grows to three rows
    await pickCell(0, 2)
    await insert('Insert Row Below')
    await expect.poll(() => cellsOf(page)).toContain('0,0:2x3')
    expect(await cellsOf(page)).toHaveLength(7)
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-table-merged-row.png' })

    // deleting the row that holds its text: the text stays in the two rows left
    await pickCell(0, 2)
    await remove('Delete Rows')
    await expect.poll(() => cellsOf(page)).toContain('0,0:2x2')
    expect(await cellTexts(page)).toMatchObject({
      '0,0': 'Head',
      '0,2': '',
      '1,2': 'b',
      '2,0': 'c',
    })

    // the same across: a column right of column 0, then column 0 deleted
    await pickCell(2, 0)
    await insert('Insert Column Right')
    await expect.poll(() => cellsOf(page)).toContain('0,0:3x2')
    await pickCell(2, 0)
    await remove('Delete Columns')
    await expect.poll(() => cellsOf(page)).toContain('0,0:2x2')
    expect(await cellTexts(page)).toMatchObject({
      '0,0': 'Head',
      '2,0': '',
      '2,1': 'd',
      '2,2': 'e',
    })
    expect(await cellsOf(page)).toHaveLength(6)

    await expect
      .poll(async () => {
        await page.evaluate(() => window.slidesApi.save())
        const zip = await JSZip.loadAsync(await readFile(pptx))
        const xml = await zip.file('ppt/slides/slide1.xml')!.async('string')
        return /<a:t>d<\/a:t>/.test(xml) && !/<a:t>[ac]<\/a:t>/.test(xml)
      })
      .toBe(true)
    const zip = await JSZip.loadAsync(await readFile(pptx))
    const xml = await zip.file('ppt/slides/slide1.xml')!.async('string')
    const rows = xml.match(/<a:tr[\s>][\s\S]*?<\/a:tr>/g) ?? []
    const cells = rows.map((tr) => tr.match(/<a:tc[\s>][\s\S]*?<\/a:tc>/g) ?? [])
    const open = (r: number, c: number) => /^<a:tc[^>]*>/.exec(cells[r]![c]!)![0]
    expect(cells.map((row) => row.length)).toEqual([3, 3, 3])
    expect(open(0, 0)).toContain('gridSpan="2"')
    expect(open(0, 0)).toContain('rowSpan="2"')
    expect(cells[0]![0]).toContain('<a:t>Head</a:t>')
    expect(open(0, 1)).toContain('hMerge="1"')
    expect(open(1, 0)).toContain('vMerge="1"')
    expect(open(1, 1)).toMatch(/(?=.*hMerge="1")(?=.*vMerge="1")/)
    expect(cells[2]!.map((tc) => /^<a:tc[^>]*>/.exec(tc)![0])).toEqual([
      '<a:tc>',
      '<a:tc>',
      '<a:tc>',
    ])
    expect([...xml.matchAll(/<a:gridCol w="(\d+)"/g)].map((m) => Number(m[1]))).toEqual(TABLE.cols)
    expect(/<a:ext cx="(\d+)" cy="(\d+)"/.exec(xml)!.slice(1).map(Number)).toEqual([
      TABLE.cols.reduce((a, b) => a + b, 0),
      TABLE.rowH * 3,
    ])
  } finally {
    app.process().kill('SIGKILL')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})
