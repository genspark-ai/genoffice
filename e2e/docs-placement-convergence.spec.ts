import { expect, test, type Locator, type Page } from '@playwright/test'
import type { Editor } from '@tiptap/core'
import { readFile, writeFile } from 'node:fs/promises'
import { generateTocFieldXml } from '../packages/docx-engine/src/generate'
import {
  buildChartDocx,
  buildDocx,
  IMAGE_PARAGRAPH_XML,
  TABLE_XML,
} from '../packages/docx-engine/tests/helpers/build-docx'
import { GROUPED_DRAWING_WITH_PICTURE } from '../packages/docx-engine/tests/helpers/grouped-drawing'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'

type DocsWindow = Window & { __aidocs: { editor: Editor; save(): Promise<boolean> } }

const paragraph = (text: string, properties = '') =>
  '<w:p><w:pPr>' + properties + '</w:pPr><w:r><w:t>' + text + '</w:t></w:r></w:p>'

async function withDocument<T>(
  bytes: Uint8Array,
  check: (page: Page, file: string) => Promise<T>,
): Promise<T> {
  const file = test.info().outputPath('placement.docx')
  await writeFile(file, bytes)
  const launched = await launchShell({
    openFile: file,
    onboardingSeen: true,
    videoDir: test.info().testId,
    recordVideo: false,
  })
  try {
    await launched.app.evaluate(({ BrowserWindow }) =>
      BrowserWindow.getAllWindows()[0].setSize(1320, 1000),
    )
    const page = await waitForPageWithUrl(launched.app, '://docs/')
    await expect(page.locator('[data-model-viewport]')).toHaveAttribute('aria-busy', 'false')
    return await check(page, file)
  } finally {
    await closeAndSaveVideo(launched, test.info().testId)
  }
}

test('a picture move converges when a wider TOC number wraps onto a second line', async () => {
  const title = 'Fictional orbital bay 01234'
  const toc = generateTocFieldXml([{ level: 1, text: title, pageNo: 10 }])
    .join('')
    .replace('>10</w:t>', '>X</w:t>')
  const picture = IMAGE_PARAGRAPH_XML.replace(
    '<wp:inline>',
    '<wp:anchor simplePos="0" relativeHeight="251658240" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
      '<wp:simplePos x="0" y="0"/>' +
      '<wp:positionH relativeFrom="column"><wp:posOffset>190500</wp:posOffset></wp:positionH>' +
      '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>',
  )
    .replace(
      'cx="914400" cy="914400"/>',
      'cx="857250" cy="495300"/><wp:wrapTopAndBottom/><wp:docPr id="1" name="Fictional diagram"/>',
    )
    .replace('</wp:inline>', '</wp:anchor>')
  await withDocument(
    await buildDocx({
      bodyXml:
        paragraph('Fictional mission notes') +
        toc +
        paragraph('Fictional period A', '<w:spacing w:line="3100" w:lineRule="exact"/>') +
        paragraph(title, '<w:pStyle w:val="Heading1"/><w:keepNext/>') +
        picture,
      withImage: true,
      sectPrXml:
        '<w:sectPr><w:pgSz w:w="7275" w:h="7300"/><w:pgMar w:top="900" w:right="900" w:bottom="900" w:left="900" w:header="380" w:footer="380"/><w:pgNumType w:fmt="upperRoman" w:start="9"/></w:sectPr>',
      extraStylesXml:
        '<w:style w:type="paragraph" w:styleId="TOC1"><w:name w:val="TOC 1"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:before="0" w:after="0" w:line="400" w:lineRule="exact"/></w:pPr><w:rPr><w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/><w:sz w:val="32"/></w:rPr></w:style>',
    }),
    async (page) => {
      const field = page.locator('.doc-toc-page')
      const image = page.locator('img.doc-protected-img').first()
      await expect(field).toHaveText('X')
      await expect(page.locator('.status-page')).toContainText('of 1')
      const seen: string[] = []
      await page.exposeFunction('recordPlacementToc', (right: string) => seen.push(right))
      await page.evaluate(() => {
        const win = window as unknown as DocsWindow & { recordPlacementToc(right: string): void }
        const { editor } = win.__aidocs
        editor.on('transaction', ({ transaction }) => {
          if (!transaction.docChanged) return
          editor.state.doc.forEach((node) => {
            if (node.attrs.fieldDisplay?.kind === 'tocLine')
              win.recordPlacementToc(node.attrs.fieldDisplay.right)
          })
        })
      })
      const box = (await image.boundingBox())!
      await page.mouse.move(box.x + 24, box.y + 18)
      await page.mouse.down()
      await page.mouse.move(box.x + 49, box.y + 18, { steps: 6 })
      await page.mouse.up()
      await expect(page.locator('.status-page')).toContainText('of 2')
      await expect(field).toHaveText('X')
      await expect(page.locator('[data-model-viewport]')).toHaveAttribute('aria-busy', 'false')
      expect(seen).toContain('IX')
      const stable = [...seen]
      await page.evaluate(async () => {
        for (let i = 0; i < 18; i++)
          await new Promise<void>((resolve) => requestAnimationFrame(() => resolve()))
      })
      expect(seen).toEqual(stable)
      expect(seen.length).toBeLessThanOrEqual(3)
    },
  )
})

test('dragging an embedded picture up places preceding text below its top and bottom wrap', async () => {
  const notes =
    'The imaginary observatory recorded one reading during each of the three fictional expeditions. '
  const picture = IMAGE_PARAGRAPH_XML.replace(
    'cx="914400" cy="914400"',
    'cx="2286000" cy="1524000"',
  )
  await withDocument(
    await buildDocx({
      withImage: true,
      bodyXml:
        paragraph('Fictional station log') +
        paragraph(notes.repeat(3)) +
        picture +
        paragraph('Fictional illustration caption'),
    }),
    async (page) => {
      const image = page
        .locator('[data-idx="2"] img.doc-inline-img, [data-idx="2"] img.doc-protected-img')
        .first()
      await expect(image).toBeVisible()
      const before = (await image.boundingBox())!
      await page.mouse.move(before.x + 45, before.y + 45)
      await page.mouse.down()
      await page.mouse.move(before.x + 72, before.y + 2, { steps: 8 })
      await page.mouse.up()
      await expect(page.locator('[data-idx="2"]')).toHaveClass(/img-wrap-topBottom/)
      await expect(page.locator('[data-model-viewport]')).toHaveAttribute('aria-busy', 'false')
      const settled = (await image.boundingBox())!
      const visibleText = page.locator('[data-model-viewport] p[data-idx="1"]').first()
      const textTop = await visibleText.evaluate((el) => {
        const range = document.createRange()
        range.selectNodeContents(el)
        return Math.min(...[...range.getClientRects()].map(({ top }) => top))
      })
      expect(settled.y).toBeLessThan(before.y - 10)
      expect(textTop).toBeGreaterThanOrEqual(settled.y + settled.height - 1)
    },
  )
})

test('late table corners stay hittable and the table drops on a previous paper margin', async () => {
  const tableXml =
    '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>' +
    '<w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>' +
    paragraph('Fictional inventory') +
    '</w:tc></w:tr></w:tbl>'
  const picPage = (number: number) =>
    paragraph('Fictional paper ' + number, number === 1 ? '' : '<w:pageBreakBefore/>') +
    paragraph('Research note ' + number)
  await withDocument(
    await buildDocx({
      bodyXml: Array.from({ length: 48 }, (_, i) => picPage(i + 1)).join('') + tableXml,
      sectPrXml:
        '<w:sectPr><w:pgSz w:w="11906" w:h="7350"/><w:pgMar w:top="900" w:right="900" w:bottom="900" w:left="900"/></w:sectPr>',
    }),
    async (page) => {
      await page.locator('.zoom-value').click()
      const zoom = page.locator('.zoom-dialog input[type="number"]')
      await zoom.fill('85')
      await zoom.press('Enter')
      await expect(page.locator('.zoom-value')).toHaveText('85%')
      await page.locator('.status-page').click()
      const goTo = page.locator('.find-goto-input')
      await goTo.fill('47')
      await goTo.press('Enter')
      await expect(page.getByText('Fictional paper 47', { exact: true })).toBeInViewport()
      await goTo.press('Escape')

      const table = page
        .locator('[data-model-viewport] table.doc-table')
        .filter({ visible: true })
        .first()
      await table.locator('td').first().hover()
      const handle = page.locator('.doc-table-handle').filter({ visible: true })
      const resizer = page.locator('.doc-table-resize').filter({ visible: true })
      await expect(handle).toBeVisible()
      const move = (await handle.boundingBox())!
      const resize = (await resizer.boundingBox())!
      const bounds = (await table.boundingBox())!
      expect(Math.abs(move.y - (bounds.y - 18 * 0.85))).toBeLessThan(1)
      expect(Math.abs(resize.y - (bounds.y + bounds.height + 2 * 0.85))).toBeLessThan(1)

      const paper = await page.getByText('Fictional paper 47', { exact: true }).evaluate((el) => {
        const box = el.closest('[data-model-viewport] > div > div')!.getBoundingClientRect()
        return { x: box.left + box.width / 2, y: box.bottom - 10 }
      })
      await page.mouse.move(move.x + move.width / 2, move.y + move.height / 2)
      await page.mouse.down()
      await page.mouse.move(paper.x, paper.y, { steps: 15 })
      await page.mouse.move(paper.x + 2, paper.y)
      await page.mouse.up()
      await expect
        .poll(() =>
          page.evaluate(() => {
            const doc = (window as unknown as DocsWindow).__aidocs.editor.state.doc
            const index = doc.content.content.findIndex((node) => node.type.name === 'docTable')
            return [doc.child(index - 1).textContent, doc.child(index + 1).textContent]
          }),
        )
        .toEqual(['Research note 47', 'Fictional paper 48'])
    },
  )
})

test('moving a figure across a section boundary keeps its source identity and uses the destination paper', async () => {
  const landscape =
    '<w:sectPr><w:pgSz w:w="11800" w:h="6200" w:orient="landscape"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720"/></w:sectPr>'
  const portrait =
    '<w:sectPr><w:pgSz w:w="8800" w:h="8500"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720"/></w:sectPr>'
  await withDocument(
    await buildDocx({
      bodyXml:
        paragraph('Imaginary expedition charts') +
        IMAGE_PARAGRAPH_XML +
        paragraph('Fictional source section end', landscape) +
        paragraph('Fictional destination section') +
        paragraph('Next survey notes') +
        paragraph('Final survey notes'),
      sectPrXml: portrait,
      withImage: true,
    }),
    async (page) => {
      const viewport = page.locator('[data-model-viewport]')
      const image = viewport
        .locator('[data-idx="1"] img.doc-inline-img, [data-idx="1"] img.doc-protected-img')
        .first()
      await expect(image).toBeInViewport()
      const destination = viewport.getByText('Fictional destination section', { exact: true })
      await expect(destination).toBeInViewport()
      const destinationPaper = () =>
        destination.evaluate((el) => {
          const rect = el.closest('[data-model-viewport] > div > div')!.getBoundingClientRect()
          return {
            left: rect.left,
            top: rect.top,
            right: rect.right,
            bottom: rect.bottom,
            width: rect.width,
          }
        })
      const expected = await destinationPaper()
      const start = (await image.boundingBox())!
      const target = (await destination.boundingBox())!
      const x = start.x + start.width / 2
      const y = start.y + 14
      const endX = target.x + 35
      const endY = target.y + 34
      await page.mouse.move(x, y)
      await page.mouse.down()
      await page.mouse.move(endX, endY, { steps: 12 })
      await expect(page.locator('.doc-drag-picture')).toHaveCount(1)
      await page.mouse.up()
      await expect(viewport.locator('[data-idx="1"]')).toHaveClass(/img-wrap-topBottom/)
      await expect(viewport).toHaveAttribute('aria-busy', 'false')
      await expect(page.locator('.doc-drag-picture')).toHaveCount(0)
      const actual = await image.evaluate((el) => {
        const rect = el.closest('[data-model-viewport] > div > div')!.getBoundingClientRect()
        const { left, right, top, bottom } = el.getBoundingClientRect()
        return {
          paperWidth: rect.width,
          onPaper:
            left >= rect.left - 1 &&
            right <= rect.right + 1 &&
            top >= rect.top - 1 &&
            bottom <= rect.bottom + 1,
        }
      })
      expect(actual.paperWidth).toBeCloseTo(expected.width, 1)
      expect(actual.onPaper).toBe(true)
      await expect(page.locator('.status-page')).toContainText('of 2')
    },
  )
})

function positionInPaper(locator: Locator) {
  return locator.evaluate((el) => {
    const rect = el.getBoundingClientRect()
    const paper = el.closest('[data-model-viewport] > div > div')!.getBoundingClientRect()
    return { x: rect.left - paper.left, y: rect.top - paper.top }
  })
}

test('a small table drag uses the outline position and a reorder keeps paragraph paint aligned', async () => {
  const wide =
    '<w:sectPr><w:pgSz w:w="11800" w:h="5200" w:orient="landscape"/><w:pgMar w:top="650" w:right="750" w:bottom="650" w:left="750"/></w:sectPr>'
  const narrow =
    '<w:sectPr><w:pgSz w:w="8800" w:h="8200"/><w:pgMar w:top="650" w:right="750" w:bottom="650" w:left="750"/></w:sectPr>'
  await withDocument(
    await buildDocx({
      bodyXml:
        paragraph('Fictional wide paper', wide) +
        paragraph('Fictional survey') +
        paragraph('Fictional table caption') +
        TABLE_XML +
        paragraph('Fictional note below the table'),
      sectPrXml: narrow,
    }),
    async (page) => {
      const table = page.locator('[data-model-viewport] table.doc-table')
      const caption = page.getByText('Fictional table caption', { exact: true })
      const note = page.getByText('Fictional note below the table', { exact: true })
      await table.locator('td').first().hover()
      const grip = page.locator('.doc-table-handle').filter({ visible: true })
      const drag = async (dx: number, dy: number) => {
        const { x, y, width, height } = (await grip.boundingBox())!
        const startX = x + width / 2
        const startY = y + height / 2
        await page.mouse.move(startX, startY)
        await page.mouse.down()
        await page.mouse.move(startX + dx, startY + dy, { steps: 7 })
        await page.mouse.move(startX + dx + 1, startY + dy)
        await expect(page.locator('.doc-drag-guide')).toBeVisible()
        await page.mouse.up()
        await expect(page.locator('.doc-drag-guide')).toHaveCount(0)
      }
      const before = await positionInPaper(table)
      const captionBefore = await positionInPaper(caption)
      const noteBefore = await positionInPaper(note)
      await drag(5, 5)
      const positioned = await positionInPaper(table)
      expect(positioned.x).toBeGreaterThan(before.x + 3)
      expect(positioned.y).toBeGreaterThan(before.y + 3)
      expect(await positionInPaper(caption)).toEqual(captionBefore)

      const watchX = await note.evaluateHandle((paragraph) => {
        let frame = 0
        const relativeLeft = (el: Element) => {
          const paper = el.closest('[data-model-viewport] > div > div')
          return paper && el.getBoundingClientRect().left - paper.getBoundingClientRect().left
        }
        const left = relativeLeft(paragraph)!
        const samples: number[] = []
        const read = () => {
          const current = [...document.querySelectorAll('[data-model-viewport] p[data-idx]')].find(
            (el) => el.textContent === 'Fictional note below the table' && !el.closest('[inert]'),
          )
          const x = current && relativeLeft(current)
          if (typeof x === 'number') samples.push(Math.abs(x - left))
          frame = requestAnimationFrame(read)
        }
        frame = requestAnimationFrame(read)
        return {
          stop: () => {
            cancelAnimationFrame(frame)
            return Math.max(0, ...samples)
          },
        }
      })
      await table.locator('td').first().hover()
      const moved = await positionInPaper(table)
      await drag(0, captionBefore.y + 2 - moved.y)
      await expect
        .poll(() => positionInPaper(table).then(({ y }) => y))
        .toBeLessThan(captionBefore.y + 2)
      expect(await watchX.evaluate((watch) => watch.stop())).toBeLessThan(1)
      expect(Math.abs((await positionInPaper(note)).x - noteBefore.x)).toBeLessThan(1)
    },
  )
})

test('moving a table within its original flow slot persists its position', async () => {
  const moved = await withDocument(
    await buildDocx({ bodyXml: paragraph('Fictional inventory') + TABLE_XML }),
    async (page, file) => {
      const table = page.locator('[data-model-viewport] table.doc-table')
      await table.locator('td').first().hover()
      const handle = (await page
        .locator('.doc-table-handle')
        .filter({ visible: true })
        .boundingBox())!
      const before = (await table.boundingBox())!
      await page.mouse.move(handle.x + handle.width / 2, handle.y + handle.height / 2)
      await page.mouse.down()
      await page.mouse.move(handle.x + handle.width / 2 + 42, handle.y + handle.height / 2 + 49, {
        steps: 10,
      })
      await expect(page.locator('.doc-drag-guide')).toBeVisible()
      expect(await table.boundingBox()).toEqual(before)
      await page.mouse.up()
      await expect
        .poll(async () => (await table.boundingBox())?.y ?? 0)
        .toBeGreaterThan(before.y + 25)
      expect((await table.boundingBox())!.x).toBeGreaterThan(before.x + 25)
      await expect(table.locator('td')).toHaveText(['A1', 'B1', 'A2', 'B2'])
      expect(await page.evaluate(() => (window as DocsWindow).__aidocs.save())).toBe(true)
      return { bytes: await readFile(file), position: await positionInPaper(table) }
    },
  )
  await withDocument(moved.bytes, async (page) => {
    const table = page.locator('[data-model-viewport] table.doc-table')
    await expect(table.locator('td')).toHaveText(['A1', 'B1', 'A2', 'B2'])
    const reopened = await positionInPaper(table)
    expect(Math.abs(reopened.x - moved.position.x)).toBeLessThan(2)
    expect(Math.abs(reopened.y - moved.position.y)).toBeLessThan(2)
  })
})

test('moving a fragmented table keeps every row on one authored table', async () => {
  const rows = Array.from({ length: 19 }, (_, i) => 'Fictional sample ' + (i + 1))
  const tableXml =
    '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3500"/></w:tblGrid>' +
    rows
      .map(
        (row, index) =>
          '<w:tr><w:trPr><w:trHeight w:val="520" w:hRule="atLeast"/>' +
          (index === 0 ? '<w:tblHeader/>' : '') +
          '</w:trPr><w:tc>' +
          paragraph(row) +
          '</w:tc></w:tr>',
      )
      .join('') +
    '</w:tbl>'
  const tableSource = async (page: Page) =>
    await page.evaluate(() => {
      const doc = (window as DocsWindow).__aidocs.editor.state.doc
      return doc.content.content
        .filter((node) => node.type.name === 'docTable')
        .map((node) => node.content.content.map((row) => row.textContent))
    })
  const moved = await withDocument(
    await buildDocx({
      bodyXml: paragraph('Fictional survey records') + tableXml + paragraph('Additional notes'),
      sectPrXml:
        '<w:sectPr><w:pgSz w:w="9200" w:h="5250"/><w:pgMar w:top="700" w:right="750" w:bottom="700" w:left="750"/></w:sectPr>',
    }),
    async (page, file) => {
      const table = page.locator('[data-model-viewport] table[data-idx="1"]').first()
      const fragmentRowCount = await table.locator('tr').count()
      expect(fragmentRowCount).toBeLessThan(rows.length)
      await table.locator('td').first().hover()
      const handle = (await page
        .locator('.doc-table-handle')
        .filter({ visible: true })
        .boundingBox())!
      const x = handle.x + handle.width / 2
      const y = handle.y + handle.height / 2
      const before = await positionInPaper(table)
      await page.mouse.move(x, y)
      await page.mouse.down()
      await page.mouse.move(x + 41, y + 72, { steps: 14 })
      await page.mouse.up()
      await expect(page.locator('.doc-drag-guide')).toHaveCount(0)
      await expect
        .poll(() => positionInPaper(table).then(({ y }) => y))
        .toBeGreaterThan(before.y + 40)
      expect(await tableSource(page)).toEqual([rows])
      expect(await page.evaluate(() => (window as DocsWindow).__aidocs.save())).toBe(true)
      return { bytes: await readFile(file), position: await positionInPaper(table) }
    },
  )
  await withDocument(moved.bytes, async (page) => {
    const table = page.locator('[data-model-viewport] table[data-idx="1"]').first()
    await expect(table).toBeVisible()
    expect(await tableSource(page)).toEqual([rows])
    const reopened = await positionInPaper(table)
    expect(Math.abs(reopened.x - moved.position.x)).toBeLessThan(2)
    expect(Math.abs(reopened.y - moved.position.y)).toBeLessThan(2)

    await page.locator('.status-page').click()
    const goTo = page.locator('.find-goto-input')
    await goTo.fill('2')
    await goTo.press('Enter')
    await goTo.press('Escape')
    // The current page indicator uses the viewport midpoint, which can be past
    // the requested short sheet. Find a body row on a visible continuation.
    const continuations = page
      .locator('[data-model-viewport] > div > div:not([inert]) table[data-idx="1"]')
      .filter({ hasNot: page.getByText(rows[1], { exact: true }) })
    const dataRows = continuations
      .locator('tr')
      .filter({ hasNot: page.getByText(rows[0], { exact: true }) })
    const pointInContinuation = () =>
      dataRows.evaluateAll((candidates) => {
        for (const row of candidates) {
          const cell = row.firstElementChild
          if (!cell) continue
          const bounds = cell.getBoundingClientRect()
          const x = bounds.left + Math.min(12, bounds.width / 2)
          const y = bounds.top + bounds.height / 2
          if (cell.contains(document.elementFromPoint(x, y))) return { x, y }
        }
        return null
      })
    await expect.poll(pointInContinuation).not.toBeNull()
    const pointer = (await pointInContinuation())!
    await page.mouse.move(pointer.x, pointer.y)
    const offset = () =>
      page.evaluate(() => {
        const doc = (window as DocsWindow).__aidocs.editor.state.doc
        return Number(
          doc.content.content.find((node) => node.type.name === 'docTable')?.attrs.tblFloatXTwips,
        )
      })
    const oldOffset = await offset()
    const grip = page.locator('.doc-table-handle').filter({ visible: true })
    await expect(grip).toBeVisible()
    const handle = (await grip.boundingBox())!
    const x = handle.x + handle.width / 2
    const y = handle.y + handle.height / 2
    await page.mouse.move(x, y)
    await page.mouse.down()
    await page.mouse.move(x + 33, y + 38, { steps: 10 })
    await page.mouse.up()
    await expect.poll(offset).toBeGreaterThan(oldOffset)
    expect(await tableSource(page)).toEqual([rows])
  })
})

test('a native chart moves and resizes as a frame and keeps its editable data after reopen', async () => {
  const moved = await withDocument(
    await buildChartDocx(paragraph('Fictional chart exhibit')),
    async (page, file) => {
      const chart = page.locator('[data-model-viewport] .doc-protected-chart')
      const plot = chart.locator('.doc-chart-canvas svg')
      const frame = chart.locator('.doc-chart-frame')
      const before = (await plot.boundingBox())!
      const originalFrame = (await frame.boundingBox())!
      await expect(frame).not.toHaveCSS('background-color', 'rgba(0, 0, 0, 0)')
      const x = before.x + before.width / 2
      const y = before.y + before.height / 2
      await page.mouse.move(x, y)
      await page.mouse.down()
      await page.mouse.move(x - 44, y + 36, { steps: 10 })
      await expect(chart).toHaveCSS('background-color', 'rgba(0, 0, 0, 0)')
      expect((await frame.boundingBox())!.x).toBeLessThan(originalFrame.x - 20)
      await page.mouse.up()
      await expect(chart).toHaveCSS('--doc-chart-offset-x', /px$/)
      await expect
        .poll(async () => (await plot.boundingBox())?.y ?? 0)
        .toBeGreaterThan(before.y + 20)
      expect((await plot.boundingBox())!.x).toBeLessThan(before.x - 20)
      await expect(frame.locator('.img-resize-handle').filter({ visible: true })).toHaveCount(8)
      const grip = (await frame.locator('.img-resize-handle-se').boundingBox())!
      const toResize = (await frame.boundingBox())!
      const rx = grip.x + grip.width / 2
      const ry = grip.y + grip.height / 2
      await page.mouse.move(rx, ry)
      await page.mouse.down()
      await page.mouse.move(rx - 56, ry - 41, { steps: 10 })
      await expect(page.locator('.doc-drag-guide')).toBeVisible()
      expect(await frame.boundingBox()).toEqual(toResize)
      await page.mouse.up()
      await expect
        .poll(async () => (await frame.boundingBox())?.width ?? Infinity)
        .toBeLessThan(toResize.width - 45)
      expect((await frame.boundingBox())!.height).toBeLessThan(toResize.height - 30)
      expect(await page.evaluate(() => (window as DocsWindow).__aidocs.save())).toBe(true)
      return {
        bytes: await readFile(file),
        position: await positionInPaper(plot),
        bounds: (await frame.boundingBox())!,
      }
    },
  )
  await withDocument(moved.bytes, async (page) => {
    const plot = page.locator('[data-model-viewport] .doc-chart-canvas svg')
    await expect(plot).toBeVisible()
    const frame = page.locator('[data-model-viewport] .doc-chart-frame')
    const bounds = (await frame.boundingBox())!
    expect(Math.abs(bounds.width - moved.bounds.width)).toBeLessThan(2)
    expect(Math.abs(bounds.height - moved.bounds.height)).toBeLessThan(2)
    const reopened = await positionInPaper(plot)
    expect(Math.abs(reopened.x - moved.position.x)).toBeLessThan(2)
    expect(Math.abs(reopened.y - moved.position.y)).toBeLessThan(2)
    const chartData = await page.evaluate(() => {
      const doc = (window as unknown as DocsWindow).__aidocs.editor.state.doc
      return doc.content.content.find((node) => node.attrs.chartDisplay)?.attrs.chartDisplay?.series
    })
    expect(chartData.map((series: { values: (number | null)[] }) => series.values)).toEqual([
      [120, 88.5, 96],
      [70, null, 110],
    ])
  })
})

test('grouped drawings move as a unit and edit individual children without shifting the paper', async () => {
  const wide =
    '<w:sectPr><w:pgSz w:w="13000" w:h="5300" w:orient="landscape"/><w:pgMar w:top="650" w:right="750" w:bottom="650" w:left="750"/></w:sectPr>'
  const narrow =
    '<w:sectPr><w:pgSz w:w="9000" w:h="8200"/><w:pgMar w:top="650" w:right="750" w:bottom="650" w:left="750"/></w:sectPr>'
  const drawing = GROUPED_DRAWING_WITH_PICTURE.replaceAll('9525000', '5715000').replaceAll(
    '4762500',
    '2857500',
  )
  const captionText = 'Fictional sensor group caption'
  const groupSelector = '[data-model-viewport] .doc-protected-drawing-group'
  const positions = (group: Locator) =>
    group.locator('.doc-textbox').evaluateAll((elements) => {
      const paper = elements[0]
        .closest('[data-model-viewport] > div > div')!
        .getBoundingClientRect()
      return elements.map((node) => {
        const r = node.getBoundingClientRect()
        return [r.left - paper.left, r.top - paper.top, r.width, r.height]
      })
    })
  const maxDifference = (a: number[][], b: number[][]) =>
    Math.max(...a.flatMap((r, i) => r.map((value, j) => Math.abs(value - b[i][j]))))
  const saved = await withDocument(
    await buildDocx({
      withImage: true,
      bodyXml:
        paragraph('Large fictional paper', wide) +
        paragraph('Field survey') +
        drawing +
        paragraph(captionText),
      sectPrXml: narrow,
    }),
    async (page, file) => {
      const group = page.locator(groupSelector)
      const children = group.locator('.doc-textbox')
      const photo = group.locator('.doc-textbox-picture')
      await expect(children).toHaveCount(6)
      await photo.scrollIntoViewIfNeeded()
      const caption = page.getByText(captionText, { exact: true })
      const watch = await caption.evaluateHandle((element, text) => {
        const left = (x: Element) =>
          x.getBoundingClientRect().left -
          x.closest('[data-model-viewport] > div > div')!.getBoundingClientRect().left
        const original = left(element)
        let maxShift = 0
        let frame: number
        const sample = () => {
          const node = [...document.querySelectorAll('[data-model-viewport] p[data-idx]')].find(
            (p) => p.textContent === text && !p.closest('[inert]'),
          )
          if (node) maxShift = Math.max(maxShift, Math.abs(left(node) - original))
          frame = requestAnimationFrame(sample)
        }
        sample()
        return () => {
          cancelAnimationFrame(frame)
          return maxShift
        }
      }, captionText)
      const drag = async (target: Locator, dx: number, dy: number, guide = false) => {
        const box = (await target.boundingBox())!
        const x = box.x + box.width / 2
        const y = box.y + box.height / 2
        await page.mouse.move(x, y)
        await page.mouse.down()
        await page.mouse.move(x + dx, y + dy, { steps: 8 })
        if (guide) await expect(page.locator('.doc-drag-guide')).toBeVisible()
        await page.mouse.up()
        if (guide) await expect(page.locator('.doc-drag-guide')).toHaveCount(0)
      }

      const initial = await positions(group)
      await photo.hover()
      const groupHandle = group.locator('.doc-move-handle[data-drawing-group]')
      await drag(groupHandle, 19, 13, true)
      const moved = await positions(group)
      for (const [i, point] of moved.entries()) {
        expect(Math.abs(point[0] - initial[i][0] - 19)).toBeLessThan(2)
        expect(Math.abs(point[1] - initial[i][1] - 13)).toBeLessThan(2)
      }
      const modifier = process.platform === 'darwin' ? 'Meta' : 'Control'
      await page.keyboard.press(`${modifier}+z`)
      await expect.poll(async () => maxDifference(await positions(group), initial)).toBeLessThan(1)
      await page.keyboard.press(`${modifier}+Shift+z`)
      await expect.poll(async () => maxDifference(await positions(group), moved)).toBeLessThan(1)

      await drag(children.nth(1), 21, 11)
      const afterShape = await positions(group)
      expect(Math.abs(afterShape[1][0] - moved[1][0] - 21)).toBeLessThan(2)
      expect(maxDifference([afterShape[5]], [moved[5]])).toBeLessThan(1)
      await drag(photo, 12, 8)
      const afterPhoto = await positions(group)
      expect(Math.abs(afterPhoto[5][0] - afterShape[5][0] - 12)).toBeLessThan(2)
      expect(maxDifference(afterPhoto.slice(0, 5), afterShape.slice(0, 5))).toBeLessThan(1)
      await photo.hover()
      await drag(photo.locator('..').locator('.box-resize-handle'), 13, 14, true)
      await expect
        .poll(async () => (await positions(group))[5][2])
        .toBeGreaterThan(afterPhoto[5][2] + 5)
      expect(await watch.evaluate((stop) => stop())).toBeLessThan(0.5)
      expect(await page.evaluate(() => (window as DocsWindow).__aidocs.save())).toBe(true)
      return { bytes: await readFile(file), geometry: await positions(group) }
    },
  )
  await withDocument(saved.bytes, async (page) => {
    const group = page.locator(groupSelector)
    await expect(group.locator('.doc-textbox')).toHaveCount(6)
    const reopened = await positions(group)
    expect(maxDifference(reopened, saved.geometry)).toBeLessThan(1)
  })
})
