/**
 * Format > Document > Document Grid > Drawing Grid: the grid a file carries
 * is shown and can be changed, View > Gridlines draws it, a dragged or drawn
 * shape snaps to it, and the grid is saved while the snap switch stays on
 * this computer. The grid starts over on every page.
 */
import { test, expect, type ElectronApplication, type Page } from '@playwright/test'
import JSZip from 'jszip'
import { mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl, type LaunchedApp } from './helpers'
import { docxWith, para, saveFromMenu, shapeParagraph } from './docs-objects-fixture'

const VIDEO_DIR = 'docs-drawing-grid'
const W_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const GRID =
  '<w:defaultTabStop w:val="720"/>' +
  '<w:drawingGridHorizontalSpacing w:val="360"/><w:drawingGridVerticalSpacing w:val="360"/>' +
  '<w:displayHorizontalDrawingGridEvery w:val="0"/><w:displayVerticalDrawingGridEvery w:val="2"/>' +
  '<w:characterSpacingControl w:val="doNotCompress"/>'

async function docxWithGrid(secondShape = false): Promise<Buffer> {
  const zip = await JSZip.loadAsync(
    await docxWith(
      para('First') +
        // a preset shape is moved by its body; a plain rectangle is a text box and takes the click
        shapeParagraph(1, 40, 30, 120, 60).replace('prst="rect"', 'prst="ellipse"') +
        para('Second') +
        para('Third') +
        // below the text, so the paragraphs above stay free to click
        (secondShape
          ? shapeParagraph(2, 300, 30, 80, 60).replace('prst="rect"', 'prst="ellipse"')
          : ''),
    ),
  )
  zip.file('word/settings.xml', `<?xml version="1.0"?><w:settings ${W_NS}>${GRID}</w:settings>`)
  const types = await zip.file('[Content_Types].xml')!.async('string')
  zip.file(
    '[Content_Types].xml',
    types.replace(
      '</Types>',
      '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/></Types>',
    ),
  )
  return zip.generateAsync({ type: 'nodebuffer' })
}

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

const part = async (docPath: string, name: string) =>
  (await JSZip.loadAsync(readFileSync(docPath))).file(name)?.async('string') ?? ''

const settingsXml = (docPath: string) => part(docPath, 'word/settings.xml')

async function openDocs(docPath: string, userDataDir?: string, shapes = 1) {
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: VIDEO_DIR,
    openFile: docPath,
    ...(userDataDir ? { userDataDir } : {}),
  })
  const page = await waitForPageWithUrl(launched.app, '://docs/')
  await expect(page.locator('.doc-page .doc-textbox')).toHaveCount(shapes, { timeout: 30_000 })
  return { launched, page }
}

async function close(launched: LaunchedApp, name: string, keepUserData = false) {
  await closeAndSaveVideo(launched, name)
  if (!keepUserData) rmSync(launched.userDataDir, { recursive: true, force: true })
}

async function openDrawingGrid(app: ElectronApplication, page: Page) {
  await page.locator('.doc-page p', { hasText: 'Third' }).click()
  await clickMenu(app, ['Format', 'Document…'])
  const documentDialog = page.locator('.doc-dialog')
  await documentDialog.getByRole('tab', { name: 'Document Grid' }).click()
  await documentDialog.getByRole('button', { name: 'Drawing Grid…' }).click()
  const dialog = page.locator('.draw-grid-dialog')
  await expect(dialog).toBeVisible()
  return { dialog, documentDialog }
}

/** the shape's corner in grid steps from the margin corner of the page, and the gridlines drawn */
const gridState = (page: Page, stepPx: number) =>
  page.evaluate((stepPx) => {
    const paper = document.querySelector('.doc-page') as HTMLElement
    const zoomEl = paper.closest('.doc-zoom')
    const zoom = zoomEl ? parseFloat(getComputedStyle(zoomEl).zoom || '1') || 1 : 1
    const style = getComputedStyle(paper)
    const rect = paper.getBoundingClientRect()
    const box = document.querySelector('.doc-page .doc-textbox')!.getBoundingClientRect()
    const steps = (client: number, edge: number, padding: string) =>
      (client - edge - parseFloat(padding) * zoom) / (stepPx * zoom)
    // Print Layout draws the lines on one layer per page beside the document
    const layer = document.querySelector('.page-wrap > .page-grids > .page-grid')
    return {
      x: steps(box.left, rect.left, style.paddingLeft),
      y: steps(box.top, rect.top, style.paddingTop),
      lines: layer ? getComputedStyle(layer).backgroundSize : '',
      columns: style.getPropertyValue('--docs-grid-columns').trim(),
    }
  }, stepPx)

const offGrid = (steps: number) => Math.abs(steps - Math.round(steps))

async function dragShape(page: Page, dx: number, dy: number) {
  const at = (await page.locator('.doc-page .doc-textbox').first().boundingBox())!
  const x = at.x + at.width / 2
  const y = at.y + at.height / 2
  await page.mouse.move(x, y)
  await page.mouse.down()
  await page.mouse.move(x + dx / 2, y + dy / 2, { steps: 4 })
  await page.mouse.move(x + dx, y + dy, { steps: 4 })
  await page.mouse.up()
}

test('Drawing Grid shows the grid of the file, changes it, and Gridlines draws it', async () => {
  test.setTimeout(240_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-drawing-grid-')))
  const docPath = join(dir, 'grid.docx')
  writeFileSync(docPath, await docxWithGrid())
  const first = await openDocs(docPath)
  try {
    const { launched, page } = first
    const { dialog, documentDialog } = await openDrawingGrid(launched.app, page)
    await expect(dialog.locator('input[name="hSpacing"]')).toHaveValue('18')
    await expect(dialog.locator('input[name="vSpacing"]')).toHaveValue('18')
    await expect(dialog.locator('input[name="snapToGrid"]')).not.toBeChecked()
    await expect(dialog.locator('input[name="displayGridlines"]')).not.toBeChecked()
    await expect(dialog.locator('input[name="verticalLines"]')).not.toBeChecked()
    await expect(dialog.locator('input[name="vEvery"]')).toBeDisabled()
    await expect(dialog.locator('input[name="hEvery"]')).toHaveValue('2')
    await expect(dialog.locator('input[name="useMargins"]')).toBeChecked()
    await expect(dialog.locator('input[name="hOrigin"]')).toBeDisabled()
    await page.screenshot({ path: test.info().outputPath('drawing-grid.png') })

    // a spacing out of range cannot be applied
    await dialog.locator('input[name="hSpacing"]').fill('0')
    await expect(dialog.locator('button.primary')).toBeDisabled()
    await dialog.locator('input[name="hSpacing"]').fill('24')
    await dialog.locator('input[name="verticalLines"]').check()
    await dialog.locator('input[name="vEvery"]').fill('1')
    await dialog.locator('input[name="displayGridlines"]').check()
    await dialog.locator('button.primary').click()
    await expect(dialog).toBeHidden()
    // its own OK applied it: the Document dialog is cancelled
    await documentDialog.getByRole('button', { name: 'Cancel' }).click()
    await expect(documentDialog).toBeHidden()

    // a vertical line every 24 pt, a horizontal one every 2 x 18 pt
    await expect.poll(async () => (await gridState(page, 32)).lines).toBe('32px 48px, 32px 48px')
    expect((await gridState(page, 32)).columns).toBe('')
    await page.screenshot({ path: test.info().outputPath('gridlines.png') })
    // View > Gridlines is the same switch
    await clickMenu(launched.app, ['View', 'Gridlines'])
    await expect.poll(async () => (await gridState(page, 32)).lines).toBe('')
    await clickMenu(launched.app, ['View', 'Gridlines'])
    await expect.poll(async () => (await gridState(page, 32)).lines).toBe('32px 48px, 32px 48px')

    await saveFromMenu(launched.app)
    await expect
      .poll(() => settingsXml(docPath), { timeout: 20_000 })
      .toContain(
        '<w:defaultTabStop w:val="720"/><w:drawingGridHorizontalSpacing w:val="480"/>' +
          '<w:drawingGridVerticalSpacing w:val="360"/>' +
          '<w:displayHorizontalDrawingGridEvery w:val="1"/>' +
          '<w:displayVerticalDrawingGridEvery w:val="2"/><w:characterSpacingControl',
      )
  } finally {
    await close(first.launched, 'drawing-grid-set')
  }

  const second = await openDocs(docPath)
  try {
    const { launched, page } = second
    const { dialog } = await openDrawingGrid(launched.app, page)
    await expect(dialog.locator('input[name="hSpacing"]')).toHaveValue('24')
    await expect(dialog.locator('input[name="vSpacing"]')).toHaveValue('18')
    await expect(dialog.locator('input[name="verticalLines"]')).toBeChecked()
    await expect(dialog.locator('input[name="vEvery"]')).toHaveValue('1')
    // an OK that changes nothing leaves the document clean and the file as it is
    await dialog.locator('button.primary').click()
    await expect(dialog).toBeHidden()
    const before = await settingsXml(docPath)
    expect(before).toContain('<w:drawingGridHorizontalSpacing w:val="480"/>')
  } finally {
    await close(second.launched, 'drawing-grid-reopen')
    rmSync(dir, { recursive: true, force: true })
  }
})

test('a dragged shape snaps to the drawing grid once Snap objects is on, and the switch survives a restart', async () => {
  test.setTimeout(300_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-drawing-grid-')))
  const docPath = join(dir, 'snap.docx')
  writeFileSync(docPath, await docxWithGrid())
  const first = await openDocs(docPath)
  let snapped = { x: 0, y: 0 }
  try {
    const { launched, page } = first
    // 18 pt = 24 px steps; the shape starts off the grid and a drag leaves it off
    await dragShape(page, 37, 21)
    await expect
      .poll(async () => {
        const at = await gridState(page, 24)
        return offGrid(at.x) > 0.02 || offGrid(at.y) > 0.02
      })
      .toBe(true)

    const { dialog, documentDialog } = await openDrawingGrid(launched.app, page)
    await dialog.locator('input[name="snapToGrid"]').check()
    await dialog.locator('button.primary').click()
    await documentDialog.getByRole('button', { name: 'Cancel' }).click()
    await expect(documentDialog).toBeHidden()

    const start = await gridState(page, 24)
    // a click selects the shape where it is, off the grid: only a drag snaps
    const shape = (await page.locator('.doc-page .doc-textbox').first().boundingBox())!
    await page.mouse.move(shape.x + shape.width / 2, shape.y + shape.height / 2)
    await page.mouse.down()
    await page.mouse.move(shape.x + shape.width / 2 + 1, shape.y + shape.height / 2 + 1)
    await page.mouse.up()
    await page.waitForTimeout(300)
    expect(await gridState(page, 24)).toEqual(start)
    await dragShape(page, 41, 53)
    await expect
      .poll(async () => {
        const at = await gridState(page, 24)
        return Math.max(offGrid(at.x), offGrid(at.y))
      })
      .toBeLessThan(0.03)
    snapped = await gridState(page, 24)
    expect(Math.abs(snapped.x - start.x - 41 / 24)).toBeLessThanOrEqual(0.55)
    expect(Math.abs(snapped.y - start.y - 53 / 24)).toBeLessThanOrEqual(0.55)
    await page.screenshot({ path: test.info().outputPath('snapped.png') })

    // a drawn text box starts and ends on grid points
    const insertTab = page.locator('.ribbon-tab', { hasText: /^Insert$/ })
    if (!(await insertTab.getAttribute('class'))?.includes('active')) await insertTab.click()
    await page.locator('.rb-big:not(.rb-group-fold)', { hasText: 'Text Box' }).click()
    await page.locator('.rb-textbox-menu button', { hasText: 'Draw Text Box' }).click()
    const paper = page.locator('.doc-page[contenteditable="true"]')
    await expect(paper).toHaveClass(/doc-shape-drawing/)
    const paperBox = (await paper.boundingBox())!
    const x0 = paperBox.x + 133
    const y0 = paperBox.y + 451
    await page.mouse.move(x0, y0)
    await page.mouse.down()
    await page.mouse.move(x0 + 60, y0 + 30, { steps: 4 })
    await page.mouse.move(x0 + 107, y0 + 67, { steps: 4 })
    await page.mouse.up()
    await expect(page.locator('.doc-page .doc-textbox')).toHaveCount(2)
    const drawn = () =>
      page.evaluate(() => {
        const page = document.querySelector('.doc-page') as HTMLElement
        const style = getComputedStyle(page)
        const rect = page.getBoundingClientRect()
        const boxes = Array.from(document.querySelectorAll('.doc-page .doc-textbox'))
        const box = boxes.map((el) => el.getBoundingClientRect()).sort((a, b) => b.top - a.top)[0]
        return [
          (box.left - rect.left - parseFloat(style.paddingLeft)) / 24,
          (box.top - rect.top - parseFloat(style.paddingTop)) / 24,
          box.width / 24,
          box.height / 24,
        ]
      })
    await expect.poll(async () => Math.max(...(await drawn()).map(offGrid))).toBeLessThan(0.05)
    // 133 -> 37 px into the text area -> the 48 px line; 107 px wide -> to the 144 px line
    expect((await drawn()).map(Math.round)).toEqual([2, 15, 4, 3])
    await page.locator('.doc-page p', { hasText: 'First' }).click()

    await saveFromMenu(launched.app)
    // the save has landed once the drawn box is in the file
    await expect
      .poll(async () => (await part(docPath, 'word/document.xml')).match(/<wp:anchor /g)?.length, {
        timeout: 20_000,
      })
      .toBe(2)
    // the snap switch is not part of the document
    expect(await settingsXml(docPath)).toContain(GRID)
  } finally {
    await close(first.launched, 'drawing-grid-snap', true)
  }

  const userDataDir = first.launched.userDataDir
  let second: Awaited<ReturnType<typeof openDocs>> | undefined
  try {
    second = await openDocs(docPath, userDataDir, 2)
    const { launched, page } = second
    // the saved position is the snapped one
    await expect
      .poll(async () => {
        const at = await gridState(page, 24)
        return Math.abs(at.x - snapped.x) + Math.abs(at.y - snapped.y)
      })
      .toBeLessThan(0.06)
    const { dialog, documentDialog } = await openDrawingGrid(launched.app, page)
    await expect(dialog.locator('input[name="snapToGrid"]')).toBeChecked()
    await dialog.getByRole('button', { name: 'Cancel' }).click()
    await documentDialog.getByRole('button', { name: 'Cancel' }).click()
    await dragShape(page, -50, 20)
    await expect
      .poll(async () => {
        const at = await gridState(page, 24)
        return Math.max(offGrid(at.x), offGrid(at.y))
      })
      .toBeLessThan(0.03)
    expect((await gridState(page, 24)).x).toBeLessThan(snapped.x - 1)
  } finally {
    if (second) await close(second.launched, 'drawing-grid-restart', true)
    rmSync(userDataDir, { recursive: true, force: true })
    rmSync(dir, { recursive: true, force: true })
  }
})

test('a handle drag snaps, the override key lets go, another object holds a moved shape, and Default… keeps the grid', async () => {
  test.setTimeout(300_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-drawing-grid-')))
  const docPath = join(dir, 'handles.docx')
  writeFileSync(docPath, await docxWithGrid(true))
  const session = await openDocs(docPath, undefined, 2)
  try {
    const { launched, page } = session
    /** the wider (dragged) or narrower shape: its sides in page px from the margin corner, and its centre on screen */
    const shape = (wide: boolean) =>
      page.evaluate((wide) => {
        const paper = document.querySelector('.doc-page') as HTMLElement
        const zoomEl = paper.closest('.doc-zoom')
        const zoom = zoomEl ? parseFloat(getComputedStyle(zoomEl).zoom || '1') || 1 : 1
        const style = getComputedStyle(paper)
        const rect = paper.getBoundingClientRect()
        const boxes = [...document.querySelectorAll('.doc-page .doc-textbox')]
          .map((el) => el.getBoundingClientRect())
          .sort((a, b) => a.width - b.width)
        const box = boxes[wide ? 1 : 0]
        const x = (client: number) => (client - rect.left) / zoom - parseFloat(style.paddingLeft)
        const y = (client: number) => (client - rect.top) / zoom - parseFloat(style.paddingTop)
        return {
          left: x(box.left),
          right: x(box.right),
          top: y(box.top),
          bottom: y(box.bottom),
          cx: box.left + box.width / 2,
          cy: box.top + box.height / 2,
        }
      }, wide)
    const sides = (index: number) => shape(index === 0)
    const drag = async (x: number, y: number, dx: number, dy: number, key?: string) => {
      await page.mouse.move(x, y)
      await page.mouse.down()
      if (key) await page.keyboard.down(key)
      await page.mouse.move(x + dx / 2, y + dy / 2, { steps: 4 })
      await page.mouse.move(x + dx, y + dy, { steps: 4 })
      await page.mouse.up()
      if (key) await page.keyboard.up(key)
    }
    const offStep = (px: number) => Math.abs(px / 24 - Math.round(px / 24)) * 24
    const setSnap = async (grid: boolean, objects: boolean) => {
      const { dialog, documentDialog } = await openDrawingGrid(launched.app, page)
      await dialog.locator('input[name="snapToGrid"]').setChecked(grid)
      await dialog.locator('input[name="snapToObjects"]').setChecked(objects)
      await dialog.locator('button.primary').click()
      await documentDialog.getByRole('button', { name: 'Cancel' }).click()
      await expect(documentDialog).toBeHidden()
    }
    const dragGrip = async (dx: number, dy: number, key?: string) => {
      const { cx, cy } = await shape(true)
      await page.mouse.move(cx, cy)
      await page.mouse.down()
      await page.mouse.move(cx + 1, cy + 1)
      await page.mouse.up()
      const grip = (await page
        .locator('.ProseMirror-selectednode .box-resize-handle')
        .boundingBox())!
      await drag(grip.x + grip.width / 2, grip.y + grip.height / 2, dx, dy, key)
    }

    // ---- To other objects: a side that comes near another object's side takes it ----
    await setSnap(false, true)
    const other = await sides(1)
    const before = await shape(true)
    // dropped 4 px right of the other shape and 3 px below its top
    await drag(before.cx, before.cy, other.right - before.left + 4, other.top - before.top + 3)
    await expect
      .poll(async () => Math.abs((await sides(0)).left - (await sides(1)).right))
      .toBeLessThan(1.2)
    expect(Math.abs((await sides(0)).top - (await sides(1)).top)).toBeLessThan(1.2)
    // it moved: the drag was not dropped
    expect((await sides(0)).left).toBeGreaterThan(before.left + 100)

    // ---- a handle drag takes the right and bottom sides to the grid ----
    await setSnap(true, true)
    const unsized = await sides(0)
    await dragGrip(37, 23)
    await expect
      .poll(async () => {
        const at = await sides(0)
        return Math.max(offStep(at.right), offStep(at.bottom))
      })
      .toBeLessThan(1.5)
    const sized = await sides(0)
    expect(Math.abs(sized.right - unsized.right - 37)).toBeLessThanOrEqual(13)
    expect(Math.abs(sized.bottom - unsized.bottom - 23)).toBeLessThanOrEqual(13)
    // the far sides stayed
    expect(Math.abs(sized.left - unsized.left)).toBeLessThan(1.2)
    expect(Math.abs(sized.top - unsized.top)).toBeLessThan(1.2)
    await page.screenshot({ path: test.info().outputPath('handle-snapped.png') })

    // ---- the override key held during the drag: the sides go where the pointer goes ----
    await dragGrip(13, 11, process.platform === 'darwin' ? 'Meta' : 'Alt')
    await expect.poll(async () => (await sides(0)).right - sized.right).toBeGreaterThan(11)
    const free = await sides(0)
    expect(Math.abs(free.right - sized.right - 13)).toBeLessThan(1.5)
    expect(Math.abs(free.bottom - sized.bottom - 11)).toBeLessThan(1.5)

    // ---- Default…: applied as OK is, and kept for new blank documents on this computer ----
    const { dialog, documentDialog } = await openDrawingGrid(launched.app, page)
    await expect(dialog.locator('input[name="snapToObjects"]')).toBeChecked()
    await dialog.locator('input[name="hSpacing"]').fill('24')
    await dialog.locator('button[name="default"]').click()
    await expect(dialog).toBeHidden()
    await documentDialog.getByRole('button', { name: 'Cancel' }).click()
    const kept = await page.evaluate(
      () => JSON.parse(localStorage.getItem('aidocs.designDefault') ?? '{}').drawingGrid,
    )
    expect(kept).toMatchObject({
      horizontalSpacing: 480,
      verticalSpacing: 360,
      displayHorizontalEvery: 0,
      displayVerticalEvery: 2,
    })
    await saveFromMenu(launched.app)
    await expect
      .poll(() => settingsXml(docPath), { timeout: 20_000 })
      .toContain('<w:drawingGridHorizontalSpacing w:val="480"/>')
  } finally {
    await close(session.launched, 'drawing-grid-handles')
    rmSync(dir, { recursive: true, force: true })
  }
})

const sectPr = (w: number, h: number, top: number, left: number, right: number) =>
  `<w:sectPr><w:pgSz w:w="${w}" w:h="${h}"${w > h ? ' w:orient="landscape"' : ''}/>` +
  `<w:pgMar w:top="${top}" w:right="${right}" w:bottom="1440" w:left="${left}" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>`

/** page 1, a second portrait page holding the shape, and a third with margins of its own, landscape or not */
async function docxWithPages(landscape: boolean): Promise<Buffer> {
  const zip = await JSZip.loadAsync(await docxWithGrid())
  const xml = await zip.file('word/document.xml')!.async('string')
  const body =
    para('First') +
    '<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>Second</w:t></w:r></w:p>' +
    para('More').repeat(9) +
    // above its paragraph: the placed paragraphs of a document with sections paint over a shape they
    // follow, and the band that opens page 3 pads the rest of page 2 and takes a press there
    shapeParagraph(1, 40, -100, 120, 60).replace('prst="rect"', 'prst="ellipse"') +
    para('More').repeat(3) +
    `<w:p><w:pPr>${sectPr(12240, 15840, 1440, 1440, 1440)}</w:pPr></w:p>` +
    para('Third') +
    (landscape ? sectPr(15840, 12240, 1080, 720, 1080) : sectPr(12240, 15840, 1080, 720, 1080))
  zip.file('word/document.xml', xml.replace(/<w:body>.*<\/w:body>/s, `<w:body>${body}</w:body>`))
  return zip.generateAsync({ type: 'nodebuffer' })
}

/** the bands between pages, the gridline layers and the shape, in client px; margins in page px */
const pagesState = (page: Page) =>
  page.evaluate(() => {
    const paper = document.querySelector('.page-wrap .ProseMirror.doc-page') as HTMLElement
    const zoomEl = paper.closest('.doc-zoom')
    const zoom = zoomEl ? parseFloat(getComputedStyle(zoomEl).zoom || '1') || 1 : 1
    const box = (el: Element) => {
      const r = el.getBoundingClientRect()
      return { left: r.left, top: r.top, right: r.right, bottom: r.bottom, width: r.width }
    }
    const gaps = [...paper.querySelectorAll<HTMLElement>('.page-gap:not(.page-gap-carry)')].map(
      (el) => ({
        ...box(el),
        mb: parseFloat(el.style.getPropertyValue('--gap-mb')),
        mt: parseFloat(el.style.getPropertyValue('--gap-mt')),
        ml: parseFloat(el.style.getPropertyValue('--gap-ml')),
      }),
    )
    const shape = document.querySelector('.doc-page .doc-textbox')
    return {
      zoom,
      paperLeft: paper.getBoundingClientRect().left,
      background: getComputedStyle(paper).backgroundImage,
      gaps,
      layers: [...document.querySelectorAll('.page-wrap > .page-grids > .page-grid')].map(box),
      shape: shape ? box(shape) : null,
    }
  })

type PagesState = Awaited<ReturnType<typeof pagesState>>

/** the shape's corner in 24 px steps from the margin corner of page 2, read off the band that opens the page */
const stepsOnPageTwo = (s: PagesState) => ({
  x: (s.shape!.left - s.paperLeft - s.gaps[0].ml * s.zoom) / (24 * s.zoom),
  y: (s.shape!.top - s.gaps[0].bottom) / (24 * s.zoom),
})

/** View > Gridlines on a three-page document: a layer per page from its own margin corner, none in the bands */
async function showPageGridlines(app: ElectronApplication, page: Page, landscape: boolean) {
  await expect.poll(async () => (await pagesState(page)).gaps.length).toBe(2)
  // gridlines off: no layer, nothing on the paper
  const off = await pagesState(page)
  expect(off.layers).toHaveLength(0)
  expect(off.background).toBe('none')

  await clickMenu(app, ['View', 'Gridlines'])
  await expect.poll(async () => (await pagesState(page)).layers.length).toBe(3)
  const on = await pagesState(page)
  // the paper itself carries no lines: they would run through the bands
  expect(on.background).toBe('none')
  const z = on.zoom
  const [l1, l2, l3] = on.layers
  const [g1, g2] = on.gaps
  // page 2 and page 3 start at their own margin corners
  expect(Math.abs(l2.top - g1.bottom)).toBeLessThan(1.5)
  expect(Math.abs(l2.left - (on.paperLeft + g1.ml * z))).toBeLessThan(1.5)
  expect(Math.abs(l3.top - g2.bottom)).toBeLessThan(1.5)
  expect(Math.abs(l3.left - (on.paperLeft + g2.ml * z))).toBeLessThan(1.5)
  // 8.5 in less two 1 in margins; page 3 less 0.5 in and 0.75 in of 11 in or 8.5 in
  expect(Math.abs(l1.width - 624 * z)).toBeLessThan(1.5)
  expect(Math.abs(l2.width - 624 * z)).toBeLessThan(1.5)
  expect(Math.abs(l3.width - (landscape ? 936 : 696) * z)).toBeLessThan(1.5)
  // page 1 sits where page 2 does, also when both are centred on a wider paper
  expect(Math.abs(l1.left - l2.left)).toBeLessThan(1.5)
  // page 3 has another left margin
  expect(Math.abs(l3.left - l2.left)).toBeGreaterThan(20)
  // no layer reaches into a band or into the margins on either side of it
  for (const g of [g1, g2])
    for (const l of on.layers)
      expect(l.bottom <= g.top + g.mb * z - 1 || l.top >= g.bottom - 0.5).toBe(true)
  await page.screenshot({ path: test.info().outputPath('gridlines-pages.png') })
  return z
}

/**
 * Drags the shape on page 2 with snapping on: it moves, and lands on whole
 * steps from page 2's margin corner and from the corner of page 2's layer.
 * A failure carries what the press hit, the zoom, both axes and the origin used.
 */
async function snapOnPageTwo(page: Page, z: number) {
  await page.locator('.doc-page .doc-textbox').first().scrollIntoViewIfNeeded()
  const before = await pagesState(page)
  const start = stepsOnPageTwo(before)
  expect(Math.max(offGrid(start.x), offGrid(start.y))).toBeGreaterThan(0.02)
  await page.evaluate(() => localStorage.setItem('aidocs.snapToDrawingGrid', '1'))
  // a point of the shape's body that nothing lies over, the centre first
  const { press, hit } = await page.evaluate((box) => {
    const seen: string[] = []
    for (const [fx, fy] of [0.5, 0.35, 0.65].flatMap((y) => [0.5, 0.3, 0.7].map((x) => [x, y]))) {
      const x = box.left + (box.right - box.left) * fx
      const y = box.top + (box.bottom - box.top) * fy
      const el = document.elementFromPoint(x, y)
      if (el?.closest('.doc-textbox')) return { press: { x, y }, hit: 'the shape' }
      seen.push(el ? `${el.tagName}.${String(el.getAttribute('class'))}` : 'nothing')
    }
    return { press: null, hit: seen.join(' | ') }
  }, before.shape!)
  expect(press, `the shape is covered by: ${hit}`).not.toBeNull()
  await page.mouse.move(press!.x, press!.y)
  await page.mouse.down()
  await page.mouse.move(press!.x + 20, press!.y + 26, { steps: 4 })
  await page.mouse.move(press!.x + 41, press!.y + 53, { steps: 4 })
  // the drop redraws the shape's block, and its place on the page comes back with the next
  // layout pass: until then a page centred on a wider paper shows it whole steps off
  type Laid = { __pageDebug?: unknown; __laidAtDrop?: unknown }
  await page.evaluate(() => {
    const w = window as unknown as Laid
    w.__laidAtDrop = w.__pageDebug
  })
  await page.mouse.up()
  await expect
    .poll(() =>
      page.evaluate(() => {
        const w = window as unknown as Laid
        return w.__pageDebug !== w.__laidAtDrop
      }),
    )
    .toBe(true)
  const seen = async () => {
    const now = await pagesState(page)
    const at = stepsOnPageTwo(now)
    return {
      at,
      text: JSON.stringify({
        zoom: z,
        press,
        hit,
        startSteps: start,
        steps: at,
        shapeBefore: before.shape,
        shape: now.shape,
        origin: { x: now.paperLeft + now.gaps[0].ml * z, y: now.gaps[0].bottom },
        layer: now.layers[1],
      }),
    }
  }
  await expect
    .poll(async () => {
      const { at, text } = await seen()
      return Math.abs(at.x - start.x) > 0.5 ? 'moved' : `not moved ${text}`
    })
    .toBe('moved')
  await expect
    .poll(async () => {
      const { at, text } = await seen()
      return offGrid(at.x) < 0.03 && offGrid(at.y) < 0.03 ? 'on the grid' : `off the grid ${text}`
    })
    .toBe('on the grid')
  const drawn = await pagesState(page)
  const snapped = stepsOnPageTwo(drawn)
  expect(Math.abs(snapped.x - start.x - 41 / z / 24)).toBeLessThanOrEqual(0.55)
  expect(Math.abs(snapped.y - start.y - 53 / z / 24)).toBeLessThanOrEqual(0.55)
  // on the lines drawn: the same count from the corner of page 2's layer
  expect(offGrid((drawn.shape!.left - drawn.layers[1].left) / (24 * z))).toBeLessThan(0.03)
  expect(offGrid((drawn.shape!.top - drawn.layers[1].top) / (24 * z))).toBeLessThan(0.03)
  return snapped
}

test('the grid starts over on every page where a landscape page widens the paper, and page 2 snaps to its own there', async () => {
  test.setTimeout(240_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-drawing-grid-')))
  const docPath = join(dir, 'landscape.docx')
  writeFileSync(docPath, await docxWithPages(true))
  const session = await openDocs(docPath)
  try {
    const z = await showPageGridlines(session.launched.app, session.page, true)
    await snapOnPageTwo(session.page, z)
    await session.page.screenshot({ path: test.info().outputPath('snapped-landscape.png') })
  } finally {
    await close(session.launched, 'drawing-grid-landscape')
    rmSync(dir, { recursive: true, force: true })
  }
})

test('a shape dragged on page 2 snaps to the grid of page 2, and is saved there', async () => {
  test.setTimeout(300_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-drawing-grid-')))
  const docPath = join(dir, 'pages.docx')
  writeFileSync(docPath, await docxWithPages(false))
  const first = await openDocs(docPath)
  let snapped = { x: 0, y: 0 }
  try {
    const { launched, page } = first
    const z = await showPageGridlines(launched.app, page, false)
    snapped = await snapOnPageTwo(page, z)
    await page.screenshot({ path: test.info().outputPath('snapped-page-2.png') })

    await clickMenu(launched.app, ['View', 'Gridlines'])
    await expect.poll(async () => (await pagesState(page)).layers.length).toBe(0)

    await page.locator('.doc-page p', { hasText: 'Second' }).click()
    await saveFromMenu(launched.app)
    const anchor = async () => {
      const xml = await part(docPath, 'word/document.xml')
      const offset = (axis: 'H' | 'V') => {
        const m = xml.match(
          new RegExp(
            `<wp:position${axis} relativeFrom="(\\w+)"><wp:posOffset>(-?\\d+)</wp:posOffset>`,
          ),
        )
        return m ? { from: m[1], px: Number(m[2]) / 9525 } : null
      }
      return { h: offset('H'), v: offset('V') }
    }
    // the saved offset is the snapped one: whole steps from the text column (the 1 in margin is 4 steps)
    await expect
      .poll(
        async () => {
          const h = (await anchor()).h
          return h && h.px !== 40 ? offGrid(h.px / 24) : 1
        },
        { timeout: 20_000 },
      )
      .toBeLessThan(0.03)
    const saved = await anchor()
    if (saved.v && saved.v.from !== 'paragraph' && saved.v.from !== 'line')
      expect(offGrid(saved.v.px / 24)).toBeLessThan(0.03)
  } finally {
    await close(first.launched, 'drawing-grid-pages')
  }

  const second = await openDocs(docPath)
  try {
    const { page } = second
    await expect.poll(async () => (await pagesState(page)).gaps.length).toBe(2)
    // reopened, the shape sits where it was dropped: on page 2's grid
    await expect
      .poll(async () => {
        const at = stepsOnPageTwo(await pagesState(page))
        return Math.abs(at.x - snapped.x) + Math.abs(at.y - snapped.y)
      })
      .toBeLessThan(0.06)
  } finally {
    await close(second.launched, 'drawing-grid-pages-reopen')
    rmSync(dir, { recursive: true, force: true })
  }
})
