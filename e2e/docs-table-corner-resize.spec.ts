/**
 * Word's bottom-right table handle: dragging it scales the whole table, and
 * the new width survives the commit even for an AutoFit-to-window table that
 * used to spring back to the full content width.
 */
import { test, expect } from '@playwright/test'
import { execFileSync } from 'node:child_process'
import { mkdtempSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import JSZip from 'jszip'
import type { Editor } from '@tiptap/core'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

function tableXml(rowCount?: number): string {
  const cell = (t: string) => `<w:tc><w:p><w:r><w:t>${t}</w:t></w:r></w:p></w:tc>`
  const content = rowCount
    ? Array.from({ length: rowCount }, (_, i) =>
        ['A', 'B', 'C'].map((column) => `Inventory row ${i + 1} ${column}`),
      )
    : [
        ['A', 'B', 'C'],
        ['D', 'E', 'F'],
      ]
  const height = rowCount ? '<w:trPr><w:trHeight w:val="360" w:hRule="atLeast"/></w:trPr>' : ''
  const rows = content.map((r) => `<w:tr>${height}${r.map(cell).join('')}</w:tr>`).join('')
  const border = (n: string) => `<w:${n} w:val="single" w:sz="4" w:space="0" w:color="auto"/>`
  const borders = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(border).join('')
  // 100% preferred width + autofit layout = Word's "AutoFit to Window"
  const layout = rowCount ? 'fixed' : 'autofit'
  const style = rowCount ? 'Inventory' : 'TableGrid'
  return `<w:tbl><w:tblPr><w:tblStyle w:val="${style}"/><w:tblLook w:firstRow="1"/><w:tblW w:w="5000" w:type="pct"/><w:tblLayout w:type="${layout}"/><w:tblBorders>${borders}</w:tblBorders></w:tblPr><w:tblGrid>${'<w:gridCol w:w="3120"/>'.repeat(3)}</w:tblGrid>${rows}</w:tbl>`
}

async function docx(rowCount?: number): Promise<Buffer> {
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>',
  )
  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
  )
  const p = (t: string) => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${p('before')}${tableXml(rowCount)}${p('after')}</w:body></w:document>`,
  )
  zip.file(
    'word/_rels/document.xml.rels',
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="styles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>',
  )
  zip.file(
    'word/styles.xml',
    '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="table" w:styleId="Inventory"><w:name w:val="Inventory"/><w:tblStylePr w:type="firstRow"><w:rPr><w:sz w:val="60"/></w:rPr></w:tblStylePr></w:style></w:styles>',
  )
  return zip.generateAsync({ type: 'nodebuffer' })
}

test('corner handle drag scales width and height and both stick', async () => {
  test.setTimeout(150_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-corner-resize-')))
  const docPath = join(dir, 'table.docx')
  writeFileSync(docPath, await docx())
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'docs-table-corner-resize',
    openFile: docPath,
  })
  const { app } = launched
  try {
    const page = await waitForPageWithUrl(app, '://docs/')
    const table = page.locator('.doc-page table.doc-table').first()
    await table.waitFor()
    await page.waitForTimeout(1000)

    const tableWidth = () =>
      page.evaluate(() => {
        const t = document.querySelector('.doc-page table.doc-table') as HTMLTableElement
        return Math.round(t.getBoundingClientRect().width)
      })
    const columnWidths = () =>
      page.evaluate(() => {
        const t = document.querySelector('.doc-page table.doc-table') as HTMLTableElement
        return Array.from(t.rows[0].cells).map((c) => c.getBoundingClientRect().width)
      })
    const tableHeight = () =>
      page.evaluate(() => {
        const t = document.querySelector('.doc-page table.doc-table') as HTMLTableElement
        return Math.round(t.getBoundingClientRect().height)
      })
    const before = await tableWidth()
    const heightBefore = await tableHeight()
    const columnsBefore = await columnWidths()
    const cell = await table.locator('td').first().boundingBox()
    if (!cell) throw new Error('no first cell')
    await page.mouse.move(cell.x + cell.width / 2, cell.y + cell.height / 2)
    const handle = page.locator('.doc-table-resize')
    await expect(handle).toBeVisible()
    const box = await handle.boundingBox()
    if (!box) throw new Error('no resize handle')
    const x = box.x + box.width / 2
    const y = box.y + box.height / 2
    await page.mouse.move(x, y)
    await page.mouse.down()
    for (let step = 1; step <= 10; step++) {
      // left and down: narrower but taller, like Word's corner handle
      await page.mouse.move(x - step * 20, y + step * 6)
      await page.waitForTimeout(30)
    }
    expect(await tableWidth()).toBe(before)
    expect(await tableHeight()).toBe(heightBefore)
    await expect(page.locator('.doc-drag-guide')).toHaveCSS('border-top-style', 'dashed')
    await page.mouse.up()
    await page.waitForTimeout(500)
    const after = await tableWidth()
    expect(after).toBeLessThan(before - 150)
    // the committed w:trHeight paints the dragged height, within a pixel per row
    expect(Math.abs((await tableHeight()) - (heightBefore + 60))).toBeLessThan(4)
    await page.screenshot({ path: join(dir, '..', 'corner-resize-after.png') })
    // every column scaled by the same factor (the content-autofit columns of
    // 'A' / 'B' / 'C' start out slightly unequal, so compare ratios, not widths)
    const widths = await columnWidths()
    const scale = after / before
    widths.forEach((w, i) => expect(Math.abs(w - columnsBefore[i] * scale)).toBeLessThan(3))
  } finally {
    await closeAndSaveVideo(launched)
    rmSync(dir, { recursive: true, force: true })
  }
})

test('corner drag changes all rows of a table across several pages', async () => {
  test.setTimeout(60_000)
  const rowCount = 72
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-corner-fragments-')))
  const docPath = join(dir, 'inventory.docx')
  writeFileSync(docPath, await docx(rowCount))
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'docs-table-corner-fragments',
    openFile: docPath,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://docs/')
    await expect(page.locator('[data-model-viewport]')).toHaveAttribute('aria-busy', 'false')
    const firstCell = page.locator('.doc-page table.doc-table td').first()
    await expect(firstCell).toHaveCSS('font-size', '40px')
    await page.getByText('Inventory row 1 A', { exact: true }).first().hover()
    await page.locator('.doc-table-handle:visible').click()
    const copied = await page.evaluate(() => {
      const clipboardData = new DataTransfer()
      document.activeElement?.dispatchEvent(
        new ClipboardEvent('copy', { bubbles: true, cancelable: true, clipboardData }),
      )
      return clipboardData.getData('text/plain')
    })
    expect(copied).toContain('Inventory row 1 A')
    expect(copied).toContain('Inventory row 72 C')
    await page.locator('.editor-scroll').evaluate((pane) => {
      pane.scrollTop = pane.scrollHeight
    })
    const table = page
      .locator('.doc-page table.doc-table')
      .filter({ hasText: 'Inventory row 72 C' })
      .last()
    const cell = table.getByText('Inventory row 72 C', { exact: true })
    await expect(cell).toBeInViewport()
    expect(await table.locator('tr').count()).toBeLessThan(rowCount)
    expect(
      await table
        .locator('td')
        .first()
        .evaluate((el) => getComputedStyle(el).fontSize),
    ).toBe(await cell.evaluate((el) => getComputedStyle(el.closest('td')!).fontSize))
    const authoredRows = () =>
      page.evaluate(() => {
        const editor = (window as unknown as { __aidocs: { editor: Editor } }).__aidocs.editor
        return editor.state.doc
          .child(1)
          .content.content.map((row) => row.attrs.heightTwips as number)
      })
    const before = await authoredRows()
    expect(before).toHaveLength(rowCount)
    await cell.hover()
    const handle = page.locator('.doc-table-resize:visible')
    await expect(handle).toBeVisible()
    const box = await handle.boundingBox()
    if (!box) throw new Error('Missing table resize handle')
    const x = box.x + box.width / 2
    const y = box.y + box.height / 2
    await page.mouse.move(x, y)
    await page.mouse.down()
    await page.mouse.move(x - 42, y + 64, { steps: 8 })
    expect(await authoredRows()).toEqual(before)
    await page.mouse.up()
    await expect
      .poll(async () => (await authoredRows()).every((height, i) => height > before[i]))
      .toBe(true)
    expect(await authoredRows()).toHaveLength(rowCount)
  } finally {
    await closeAndSaveVideo(launched, 'docs-table-corner-fragments')
    rmSync(dir, { recursive: true, force: true })
  }
})

test('column resize paints the same visible rows before and after full pagination', async () => {
  test.setTimeout(90_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-grid-paint-')))
  const fixture = join(dir, 'table-after-section.docx')
  // The section marker before the table advances the authored block ordinal.
  writeFileSync(fixture, execFileSync('python3', ['-I', 'e2e/fixtures/docs-section-table.py']))
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'docs-table-column-paint',
    recordVideo: false,
    openFile: fixture,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://docs/')
    await page.setViewportSize({ width: 1180, height: 745 })
    await expect(page.locator('[data-model-viewport]')).toHaveAttribute('aria-busy', 'false')
    await page.locator('.zoom-value').click()
    const zoom = page.locator('.zoom-dialog')
    await zoom.getByRole('radio', { name: '75%', exact: true }).check()
    await zoom.locator('button[type="submit"]').click()
    await expect(page.locator('.zoom-value')).toHaveText('75%')
    const marker = 'FVP1-RESIZE-CELL'
    await page.keyboard.press('ControlOrMeta+f')
    const find = page.locator('.find-input').first()
    await find.fill(marker)
    await expect(page.locator('.find-panel').getByText('1/1', { exact: true })).toBeVisible()
    await find.press('Enter')
    const visibleCell = page.locator('.editor-scroll td').filter({ hasText: marker }).first()
    await expect(visibleCell).toBeInViewport()
    const scrollTop = await page.locator('.editor-scroll').evaluate((pane) => pane.scrollTop)
    await page.keyboard.press('Escape')
    await page.locator('.editor-scroll').evaluate((pane, top) => {
      pane.scrollTop = top
    }, scrollTop)
    await expect(visibleCell).toBeInViewport()
    const hit = () =>
      page.evaluate((text) => {
        const scroll = document.querySelector('.editor-scroll')!
        const pane = scroll.getBoundingClientRect()
        for (const cell of scroll.querySelectorAll('td')) {
          if (!cell.textContent?.includes(text)) continue
          const { right, top, width } = cell.getBoundingClientRect()
          for (const dx of [1, 2, 3]) {
            for (const dy of [3, 8, 15, 24, 30, 12, 20, 40, 60]) {
              const x = right - dx
              const y = Math.max(top + dy, pane.top + 5)
              if (cell.contains(document.elementFromPoint(x, y))) return { x, y, width }
            }
          }
        }
        return null
      }, marker)
    await expect.poll(hit).not.toBeNull()
    const original = (await hit())!
    const center = 240
    await page.locator('.editor-scroll').evaluate((pane, delta) => {
      pane.scrollTop += delta
    }, original.y - center)
    await expect.poll(async () => Math.abs(((await hit())?.y ?? 0) - center)).toBeLessThan(45)
    const target = (await hit())!
    await page.evaluate(() => {
      type Reply = import('../apps/docs/src/renderer/model-layout-protocol').LayoutResponse
      const received: Reply[] = []
      const completedLayout: { hold: boolean; resume?: () => void } = { hold: false }
      Object.assign(window, { gridPaintReplies: received, completedLayout })
      const post = MessagePort.prototype.postMessage
      const watched = new WeakSet<MessagePort>()
      MessagePort.prototype.postMessage = function (
        this: MessagePort,
        ...args: Parameters<typeof post>
      ) {
        const listener = this.onmessage
        if (listener && !watched.has(this) && args[0]?.type === 'begin') {
          watched.add(this)
          this.onmessage = function (event: MessageEvent<Reply>) {
            if (
              event.data.type === 'grid-paint' ||
              (event.data.type === 'layout' && !event.data.partial)
            )
              received.push(event.data)
            if (completedLayout.hold && event.data.type === 'layout' && !event.data.partial) {
              completedLayout.resume = () => listener.call(this, event)
              return
            }
            return listener.call(this, event)
          }
        }
        return Reflect.apply(post, this, args)
      }
    })
    await page.mouse.move(target.x, target.y)
    await expect(page.locator('.doc-page.resize-cursor').first()).toBeVisible()
    await page.mouse.down()
    await page.mouse.move(target.x + 25, target.y, { steps: 6 })
    expect((await hit())?.width).toBe(target.width)
    await expect(page.locator('.doc-drag-guide[data-kind=column]')).toBeVisible()
    await page.mouse.up()
    const readReplies = () =>
      page.evaluate(() => (window as unknown as { gridPaintReplies: unknown[] }).gridPaintReplies)
    await expect.poll(async () => (await readReplies()).length).toBe(2)
    const [early, full] = (await readReplies()) as [
      Extract<
        import('../apps/docs/src/renderer/model-layout-protocol').LayoutResponse,
        { type: 'grid-paint' }
      >,
      Extract<
        import('../apps/docs/src/renderer/model-layout-protocol').LayoutResponse,
        { type: 'layout' }
      >,
    ]
    expect(early.type).toBe('grid-paint')
    expect(full.type).toBe('layout')
    expect(early.revision).toBe(full.revision)
    expect(early.pages).toEqual(full.layout.preparedPages)
    await expect.poll(async () => (await hit())?.width ?? 0).toBeGreaterThan(target.width + 20)
    const resizedWidth = (await hit())!.width
    const runParkedShortcut = async (key: string) => {
      await page.evaluate(() => {
        if (document.activeElement instanceof HTMLElement) document.activeElement.blur()
      })
      await expect(page.locator('body')).toBeFocused()
      await page.keyboard.press(key)
    }
    await page.evaluate(() => {
      const gate = (window as unknown as { completedLayout: { hold: boolean } }).completedLayout
      gate.hold = true
    })
    await runParkedShortcut('ControlOrMeta+z')
    await page.waitForFunction(
      () => (window as unknown as { completedLayout: { resume?: unknown } }).completedLayout.resume,
    )
    await expect
      .poll(async () => Math.abs(((await hit())?.width ?? 0) - target.width))
      .toBeLessThan(0.5)
    await page.evaluate(() => {
      const gate = (
        window as unknown as { completedLayout: { hold: boolean; resume?: () => void } }
      ).completedLayout
      gate.hold = false
      gate.resume?.()
    })
    await runParkedShortcut('ControlOrMeta+Shift+z')
    await expect
      .poll(async () => Math.abs(((await hit())?.width ?? 0) - resizedWidth))
      .toBeLessThan(0.5)
  } finally {
    await closeAndSaveVideo(launched, 'docs-table-column-paint')
    rmSync(dir, { recursive: true, force: true })
  }
})
