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
 * Cells picked in a table, as PowerPoint works: a click in a cell picks it,
 * Shift+click extends to a rectangle, and Merge Cells, the Height field and
 * Distribute Columns act on what is picked with no cell editor open; a typed
 * character opens the picked cell, Bold goes to the picked cells only, and
 * Insert adds as many rows as are picked. Split Cells asks for columns and
 * rows on any cell; Text Direction and Align Text reach the picked cells.
 * Checked in the saved file.
 */

const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

const SLIDE = { cx: 9144000, cy: 5143500 }
const TABLE = { x: 1524000, y: 1143000, cols: [1016000, 2032000, 3048000], rowH: 571500 }

async function buildPptx(path: string): Promise<void> {
  const cell =
    '<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></a:txBody><a:tcPr/></a:tc>'
  const row = `<a:tr h="${TABLE.rowH}">${cell.repeat(3)}</a:tr>`
  const width = TABLE.cols.reduce((a, b) => a + b, 0)
  const slide =
    `<?xml version="1.0"?><p:sld ${P} ${R} ${A}><p:cSld><p:spTree>` +
    '<p:nvGrpSpPr/><p:grpSpPr/>' +
    '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="4" name="Table"/>' +
    '<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>' +
    `<p:xfrm><a:off x="${TABLE.x}" y="${TABLE.y}"/><a:ext cx="${width}" cy="${TABLE.rowH * 3}"/></p:xfrm>` +
    '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">' +
    `<a:tbl><a:tblPr/><a:tblGrid>${TABLE.cols.map((w) => `<a:gridCol w="${w}"/>`).join('')}</a:tblGrid>` +
    `${row.repeat(3)}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>` +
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
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-table-cells-'))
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

test('cells picked in a table are merged, sized and distributed from Table Layout', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck()
  const pick = { timeout: 15_000 }
  try {
    // one click on a cell selects the table and picks that cell
    await page.mouse.click(...(await cellPoint(page, 0, 0)))
    const tab = page.locator('.ribbon-tab', { hasText: /^Table Layout$/ })
    await expect(tab).toBeVisible()
    await tab.click(pick)
    await expect(page.locator('.ribbon-body button:has-text("Insert Row Above")')).toBeEnabled()
    await page.keyboard.down('Shift')
    await page.mouse.click(...(await cellPoint(page, 1, 1)))
    await page.keyboard.up('Shift')

    const merge = await tableControl(page, 'tblMerge', 'Merge', 'button:has-text("Merge Cells")')
    await expect(merge).toBeEnabled()
    await merge.click(pick)
    await expect.poll(() => cellsOf(page)).toContain('0,0:2x2')
    expect(await cellsOf(page)).toHaveLength(6)
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-table-cells-merged.png' })

    // the pick follows the arrow keys: down from the merged cell is the last row
    await page.keyboard.press('ArrowDown')
    const height = await tableControl(page, 'tblCellSize', 'Cell Size', 'input[aria-label="Row"]')
    await height.fill('1 in')
    await height.press('Enter')

    await page.locator('.ribbon-body button.rb-big', { hasText: /^Select$/ }).click(pick)
    await page.locator('.rb-menu button', { hasText: 'Select Table' }).click(pick)
    const distribute = await tableControl(
      page,
      'tblCellSize',
      'Cell Size',
      'button:has-text("Distribute Columns")',
    )
    await distribute.click(pick)

    await expect
      .poll(async () => {
        await page.evaluate(() => window.slidesApi.save())
        const zip = await JSZip.loadAsync(await readFile(pptx))
        const xml = await zip.file('ppt/slides/slide1.xml')!.async('string')
        return [...xml.matchAll(/<a:gridCol w="(\d+)"/g)].map((m) => m[1]).join(',')
      })
      .toBe('2032000,2032000,2032000')
    const zip = await JSZip.loadAsync(await readFile(pptx))
    const xml = await zip.file('ppt/slides/slide1.xml')!.async('string')
    const rows = xml.match(/<a:tr[\s>][\s\S]*?<\/a:tr>/g) ?? []
    const opens = rows.map((tr) => tr.match(/<a:tc(\s[^>]*)?>/g) ?? [])
    expect(opens[0]![0]).toContain('gridSpan="2"')
    expect(opens[0]![0]).toContain('rowSpan="2"')
    expect(opens[0]![1]).toContain('hMerge="1"')
    expect(opens[1]![0]).toContain('vMerge="1"')
    expect(opens[1]![1]).toContain('hMerge="1"')
    expect(opens[1]![1]).toContain('vMerge="1"')
    expect(opens[2]!.join('')).not.toMatch(/Merge|Span/)
    expect(rows.map((tr) => /<a:tr[^>]*\bh="(\d+)"/.exec(tr)?.[1])).toEqual([
      String(TABLE.rowH),
      String(TABLE.rowH),
      '914400',
    ])
  } finally {
    await app.close().catch(() => {})
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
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

test('a picked cell takes typing, Bold and Insert as PowerPoint gives them', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck()
  const tab = page.locator('.ribbon-tab', { hasText: /^Table Layout$/ })
  const editor = page.locator('.slide-text-editor')
  const mod = process.platform === 'darwin' ? 'Meta' : 'Control'
  /** one click on a cell of the unselected table, then type: the text lands in that cell */
  const typeInto = async (row: number, col: number, text: string): Promise<void> => {
    await page.mouse.click(...(await cellPoint(page, row, col)))
    await expect(tab).toBeVisible()
    await expect(editor).toHaveCount(0)
    await page.keyboard.type(text, { delay: 40 })
    await expect(editor).toHaveText(text)
    await page.mouse.click(...(await emptySpot(page)))
    await expect(tab).toHaveCount(0)
    await expect.poll(async () => (await cellTexts(page))[`${row},${col}`]).toBe(text)
  }
  try {
    await typeInto(0, 0, 'ab')
    await typeInto(0, 1, 'cd')
    await typeInto(1, 0, 'ef')
    // the first key replaces what the cell held
    await typeInto(1, 0, 'gh')

    // Bold with two cells picked reaches those two only
    await page.mouse.click(...(await cellPoint(page, 0, 0)))
    await expect(tab).toBeVisible()
    await page.keyboard.down('Shift')
    await page.mouse.click(...(await cellPoint(page, 0, 1)))
    await page.keyboard.up('Shift')
    await page.keyboard.press(`${mod}+b`)

    // the cell's right-click menu, as PowerPoint lists it
    await page.mouse.click(...(await cellPoint(page, 0, 0)), { button: 'right' })
    const menu = page.locator('.ctx-menu').first()
    const rows = menu.locator(':scope > .ctx-item, :scope > .ctx-sub-host > .ctx-item')
    await expect(rows).toHaveText([
      /^Cut/,
      /^Copy/,
      /^Paste/,
      'Font…',
      'Paragraph…',
      /^Insert/,
      /^Delete/,
      /^Select/,
      'Merge Cells',
      'Split Cells…',
      'Format Shape…',
      'Lock',
      'New Comment',
    ])
    await rows.filter({ hasText: /^Insert/ }).hover()
    await expect(page.locator('.ctx-submenu .ctx-item')).toHaveText([
      'Insert Columns to the Left',
      'Insert Columns to the Right',
      'Insert Rows Above',
      'Insert Rows Below',
    ])
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-table-cell-menu.png' })
    await page.keyboard.press('Escape')
    await expect(page.locator('.ctx-menu')).toHaveCount(0)

    // two rows picked: Insert Row Below adds two
    await page.mouse.click(...(await emptySpot(page)))
    await expect(tab).toHaveCount(0)
    await page.mouse.click(...(await cellPoint(page, 0, 2)))
    await expect(tab).toBeVisible()
    await page.keyboard.down('Shift')
    await page.mouse.click(...(await cellPoint(page, 1, 2)))
    await page.keyboard.up('Shift')
    await tab.click({ timeout: 15_000 })
    await page
      .locator('.ribbon-body button:has-text("Insert Row Below")')
      .click({ timeout: 15_000 })
    await expect.poll(async () => Object.keys(await cellTexts(page)).length).toBe(15)

    await expect
      .poll(async () => {
        await page.evaluate(() => window.slidesApi.save())
        const zip = await JSZip.loadAsync(await readFile(pptx))
        const xml = await zip.file('ppt/slides/slide1.xml')!.async('string')
        return (xml.match(/<a:tr[\s>]/g) ?? []).length
      })
      .toBe(5)
    const zip = await JSZip.loadAsync(await readFile(pptx))
    const xml = await zip.file('ppt/slides/slide1.xml')!.async('string')
    const cells = xml.match(/<a:tc[\s>][\s\S]*?<\/a:tc>/g) ?? []
    const boldOf = (text: string) => /\bb="1"/.test(cells.find((tc) => tc.includes(`>${text}<`))!)
    expect(boldOf('ab')).toBe(true)
    expect(boldOf('cd')).toBe(true)
    expect(boldOf('gh')).toBe(false)
    expect(cells.filter((tc) => /\bb="1"/.test(tc))).toHaveLength(2)
  } finally {
    app.process().kill('SIGKILL')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})

test('a show started while a cell is being typed in plays the typed text and ends back in that cell, the caret where it was', async () => {
  test.setTimeout(180_000)
  const { app, page, dir } = await openDeck()
  const editor = page.locator('.slide-text-editor')
  const show = page.locator('.slideshow')
  const wait = { timeout: 15_000 }
  try {
    await page.mouse.click(...(await cellPoint(page, 1, 1)))
    await page.keyboard.type('abcd', { delay: 40 })
    await expect(editor).toHaveText('abcd')
    await page.keyboard.press('ArrowLeft')
    await page.keyboard.press('F5')
    await expect(show).toBeVisible(wait)
    await expect(editor).toHaveCount(0)
    await expect.poll(async () => (await cellTexts(page))['1,1'], wait).toBe('abcd')
    await page.keyboard.press('Escape')
    await expect(show).toHaveCount(0)
    await expect(editor).toBeFocused(wait)
    await expect(editor).toHaveText('abcd')
    // the caret is back before the last letter (it is put there a moment after the editor opens)
    await page.waitForTimeout(800)
    await page.keyboard.type('X')
    await expect(editor).toHaveText('abcXd')
    await page.mouse.click(...(await emptySpot(page)))
    await expect.poll(async () => (await cellTexts(page))['1,1'], wait).toBe('abcXd')
  } finally {
    app.process().kill('SIGKILL')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})

test('Split Cells divides a plain cell; Text Direction, Align Text and View Gridlines act on the pick', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck()
  const pick = { timeout: 15_000 }
  const tab = page.locator('.ribbon-tab', { hasText: /^Table Layout$/ })
  const savedSlide = async (): Promise<string> => {
    await page.evaluate(() => window.slidesApi.save())
    const zip = await JSZip.loadAsync(await readFile(pptx))
    return zip.file('ppt/slides/slide1.xml')!.async('string')
  }
  try {
    await page.mouse.click(...(await cellPoint(page, 0, 0)))
    await expect(tab).toBeVisible()
    await tab.click(pick)

    // Split Cells is on for a cell that was never merged, and asks for 2 columns, 1 row
    const split = await tableControl(page, 'tblMerge', 'Merge', 'button:has-text("Split Cells")')
    await expect(split).toBeEnabled()
    await split.click(pick)
    const dialog = page.getByRole('dialog', { name: 'Split Cells' })
    await expect(dialog.getByLabel('Number of columns:')).toHaveValue('2')
    await expect(dialog.getByLabel('Number of rows:')).toHaveValue('1')
    await dialog.getByLabel('Number of rows:').fill('2')
    await dialog.getByRole('button', { name: 'Insert', exact: true }).click(pick)
    await expect(dialog).toHaveCount(0)
    await expect.poll(() => cellsOf(page)).toContain('1,0:1x1')
    // 2x2 pieces where the cell was; the other cells of its row and column span them
    expect(await cellsOf(page)).toEqual(
      expect.arrayContaining(['0,0:1x1', '0,1:1x1', '0,2:1x2', '2,0:2x1', '2,2:1x1']),
    )
    expect(await cellsOf(page)).toHaveLength(12)

    // the pick stayed on the first piece: turn its text, then centre it from Home
    const direction = await tableControl(
      page,
      'tblAlign',
      'Alignment',
      'button.rb-big:has-text("Text Direction")',
    )
    await direction.click(pick)
    const turn = page.locator('.rb-menu button', { hasText: 'Rotate all text 270°' })
    await expect(page.locator('.rb-menu button', { hasText: /^Horizontal$/ })).toHaveAttribute(
      'aria-checked',
      'true',
    )
    await turn.click(pick)
    await expect
      .poll(async () => {
        const node = (await page.evaluate(() => window.slidesApi.getRenderSlides()))?.[0]?.nodes[0]
        return node?.type === 'table' ? node.cells[0]?.text?.vert : undefined
      })
      .toBe('vert270')

    await page.locator('.ribbon-tab', { hasText: /^Home$/ }).click(pick)
    await page.locator('.ribbon-body button.rb-big', { hasText: /^Paragraph$/ }).click(pick)
    await page.locator('.ribbon-body button[aria-label="Align Text"]').click(pick)
    await page.locator('.rb-menu button', { hasText: /^Middle$/ }).click(pick)

    await tab.click(pick)
    const gridlines = page.locator('.ribbon-body button.rb-check', { hasText: 'View Gridlines' })
    await expect(gridlines).not.toHaveClass(/\bon\b/)
    await gridlines.click(pick)
    await expect(gridlines).toHaveClass(/\bon\b/)
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-table-split-direction.png' })

    await expect.poll(async () => (await savedSlide()).includes('vert="vert270"')).toBe(true)
    const xml = await savedSlide()
    expect(xml.match(/<a:gridCol /g)).toHaveLength(4)
    expect(xml.match(/<a:tr[\s>]/g)).toHaveLength(4)
    const first = /<a:tc[\s>][\s\S]*?<\/a:tc>/.exec(xml)![0]
    expect(first).toMatch(/<a:tcPr[^>]*\bvert="vert270"/)
    expect(first).toMatch(/<a:tcPr[^>]*\banchor="ctr"/)
    expect(xml.match(/\bvert="/g)).toHaveLength(1)
    expect(xml.match(/\banchor="ctr"/g)).toHaveLength(1)
    const widths = [...xml.matchAll(/<a:gridCol w="(\d+)"/g)].map((m) => Number(m[1]))
    expect(widths.reduce((a, b) => a + b, 0)).toBe(TABLE.cols.reduce((a, b) => a + b, 0))
    expect(widths[0]! + widths[1]!).toBe(TABLE.cols[0])
  } finally {
    app.process().kill('SIGKILL')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})
