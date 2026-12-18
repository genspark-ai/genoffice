import { expect, test, type Page } from '@playwright/test'
import type { Editor } from '@tiptap/core'
import type { CellSelection } from '@tiptap/pm/tables'
import { buildDocx } from '../packages/docx-engine/tests/helpers/build-docx'
import { withCommentEditor as withSdkDocument } from './docs-comment-fixture'

type DocsWindow = Window & { __aidocs: { editor: Editor } }

const paragraph = (text: string, pageBreak = false) =>
  `<w:p>${pageBreak ? '<w:pPr><w:pageBreakBefore/></w:pPr>' : ''}<w:r><w:t>${text}</w:t></w:r></w:p>`

async function documentWithPageBreaks() {
  const rows = Array.from(
    { length: 12 },
    (_, row) =>
      '<w:tr>' +
      ['Left', 'Right']
        .map(
          (side) =>
            `<w:tc><w:tcPr><w:tcW w:w="2200" w:type="dxa"/></w:tcPr>${paragraph(side + row)}</w:tc>`,
        )
        .join('') +
      '</w:tr>',
  )
  // Trigger the normal large-document route while keeping the visible content compact.
  const hiddenText = `<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:rPr><w:vanish/></w:rPr><w:t>${'x'.repeat(445000)}</w:t></w:r></w:p>`
  return buildDocx({
    bodyXml:
      paragraph('Start') +
      '<w:tbl><w:tblPr><w:tblW w:w="4400" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2200"/><w:gridCol w:w="2200"/></w:tblGrid>' +
      rows.join('') +
      '</w:tbl>' +
      paragraph('Before break') +
      paragraph('After break', true) +
      hiddenText,
    sectPrXml:
      '<w:sectPr><w:pgSz w:w="10000" w:h="4200"/><w:pgMar w:top="600" w:bottom="600" w:left="600" w:right="600"/></w:sectPr>',
  })
}

// A split table can have several clipped DOM copies. Use the copy a mouse actually hits.
async function textPoint(page: Page, text: string, atEnd = false) {
  await expect(page.locator('[data-model-viewport]')).toHaveAttribute('aria-busy', 'false')
  await page.evaluate(() => document.fonts.ready)
  const paragraphs = page
    .locator('[data-model-viewport] .ProseMirror p')
    .filter({ hasText: new RegExp('^' + text + '$') })
  await expect(paragraphs.first()).toBeAttached()
  return paragraphs.evaluateAll((elements, atEnd) => {
    const visiblePoint = () => {
      for (const el of elements) {
        const range = document.createRange()
        range.selectNodeContents(el)
        const rect = range.getBoundingClientRect()
        const x = atEnd ? rect.right - 0.5 : rect.left + rect.width / 2
        const y = rect.top + rect.height / 2
        if (el.contains(document.elementFromPoint(x, y))) return { x, y }
      }
    }
    const hit = visiblePoint()
    if (hit) return hit
    elements[elements.length - 1].scrollIntoView({ block: 'center' })
    const scrolled = visiblePoint()
    if (!scrolled) throw new Error('No hit-testable text in the mounted page')
    return scrolled
  }, atEnd)
}

function selection(page: Page) {
  return page.evaluate(() => {
    const { selection, doc } = (window as DocsWindow).__aidocs.editor.state
    return {
      paged: !!document.querySelector('[data-model-viewport]'),
      type: selection.toJSON().type,
      ranges: selection.ranges.length,
      paragraph: selection.$head.parent.textContent,
      offset: selection.$head.parentOffset,
      text: doc.textBetween(selection.from, selection.to),
    }
  })
}

test('dragging across paged table fragments selects cells for the merge command', async () => {
  await withSdkDocument(await documentWithPageBreaks(), async (page) => {
    const first = await textPoint(page, 'Left0')
    const last = await textPoint(page, 'Right11')
    await page.mouse.move(first.x, first.y)
    await page.mouse.down()
    await page.mouse.move(last.x, last.y, { steps: 24 })
    await page.mouse.up()
    await expect
      .poll(() => selection(page))
      .toMatchObject({ paged: true, type: 'cell', ranges: 24 })
    await expect
      .poll(() =>
        page.evaluate(
          ({ x, y }) => !!document.elementFromPoint(x, y)?.closest('.selectedCell'),
          last,
        ),
      )
      .toBe(true)
    await page.locator('.ribbon-tab', { hasText: 'Table Layout' }).click()
    await page.getByRole('button', { name: 'Merge Cells', exact: true }).click()
    await expect
      .poll(() =>
        page.evaluate(() => {
          const active = (window as DocsWindow).__aidocs.editor.state.selection as CellSelection
          const merged = active.$headCell?.nodeAfter
          return {
            cols: merged?.attrs.colspan,
            rows: merged?.attrs.rowspan,
            text: merged?.textContent,
          }
        }),
      )
      .toEqual({
        cols: 2,
        rows: 12,
        text: Array.from({ length: 12 }, (_, row) => `Left${row}Right${row}`).join(''),
      })
  })
})

test('arrows move and extend the selection across an authored page break', async () => {
  await withSdkDocument(await documentWithPageBreaks(), async (page) => {
    const end = await textPoint(page, 'Before break', true)
    await page.mouse.click(end.x, end.y)
    await expect
      .poll(() => selection(page))
      .toMatchObject({ paragraph: 'Before break', offset: 12 })
    await page.keyboard.press('ArrowRight')
    await expect
      .poll(() => selection(page))
      .toMatchObject({ paged: true, paragraph: 'After break', offset: 0 })
    await page.keyboard.press('Shift+ArrowRight')
    await expect
      .poll(() => selection(page))
      .toMatchObject({ paged: true, paragraph: 'After break', text: 'A' })
  })
})

test('horizontal extension commits while the destination paper is reconciling focus', async () => {
  await withSdkDocument(await documentWithPageBreaks(), async (page) => {
    const end = await textPoint(page, 'Before break', true)
    await page.mouse.click(end.x, end.y)
    await expect
      .poll(() => selection(page))
      .toMatchObject({ paragraph: 'Before break', offset: 12 })

    const origin = await page.evaluateHandle(() => document.activeElement)
    await page.keyboard.press('ArrowRight')
    await page.waitForFunction(
      (previous) =>
        document.activeElement !== previous &&
        document.activeElement?.textContent?.includes('After break'),
      origin,
    )
    await origin.dispose()

    // A focus reconciliation can run before the browser delivers selectionchange.
    // Hold that event while sending the real key to verify the owner gets the selection.
    const release = await page.evaluateHandle(() => {
      const controller = new AbortController()
      document.addEventListener('selectionchange', (event) => event.stopImmediatePropagation(), {
        capture: true,
        signal: controller.signal,
      })
      return controller
    })
    try {
      await page.keyboard.press('Shift+ArrowRight')
      expect(await selection(page)).toMatchObject({
        paragraph: 'After break',
        offset: 1,
        text: 'A',
      })
      await page.keyboard.press('Shift+ArrowLeft')
      expect(await selection(page)).toMatchObject({ paragraph: 'After break', offset: 0, text: '' })
    } finally {
      await release.evaluate((controller) => controller.abort())
      await release.dispose()
    }
  })
})

test('Go To line 1 places the caret at the start of the paged document', async () => {
  await withSdkDocument(await documentWithPageBreaks(), async (page) => {
    const end = await textPoint(page, 'Before break')
    await page.mouse.click(end.x, end.y)
    await page.keyboard.press(process.platform === 'darwin' ? 'Alt+Meta+g' : 'Control+g')
    const panel = page.locator('.find-panel')
    await panel.locator('select').first().selectOption('line')
    await panel.locator('.find-goto-input').fill('1')
    await panel.locator('.find-action-primary').click()
    await expect
      .poll(() => selection(page))
      .toMatchObject({ paged: true, paragraph: 'Start', offset: 0 })
    await expect(panel.locator('.find-hint-miss')).toHaveCount(0)
  })
})
