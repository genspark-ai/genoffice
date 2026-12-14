/**
 * Word-style continuous text selection across table cells
 * (genspark-ai/genoffice#2329): the boundary classification, the per-cell
 * deletion spans, and the delete/type paths that clear the covered text while
 * every cell the selection crossed survives.
 */
import { afterEach, describe, expect, it, vi } from 'vitest'
import { Editor } from '@tiptap/core'
import { TextSelection } from '@tiptap/pm/state'
import { CellSelection } from '@tiptap/pm/tables'
import { parseDocx } from '@genoffice/docx-engine'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import {
  cellDeletionSpans,
  deleteCrossCellSelection,
  holdCellSelectionOnRightPress,
  selectionCrossesCellBoundary,
} from '../src/renderer/editor/cross-cell-drag'

const TABLE =
  '<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/></w:tblPr>' +
  '<w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>' +
  '<w:tr><w:tc><w:p><w:r><w:t>Alpha</w:t></w:r></w:p></w:tc>' +
  '<w:tc><w:p><w:r><w:t>Bravo</w:t></w:r></w:p></w:tc></w:tr>' +
  '<w:tr><w:tc><w:p><w:r><w:t>Charlie</w:t></w:r></w:p></w:tc>' +
  '<w:tc><w:p><w:r><w:t>Delta</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'

// Destroyed after each test so no DOMObserver flush timer outlives the jsdom
// environment (see ai-rewrite-table-formatting.test.ts).
const liveEditors: Editor[] = []

afterEach(() => {
  for (const editor of liveEditors.splice(0)) editor.destroy()
})

async function openTable(): Promise<Editor> {
  const parsed = await parseDocx(await buildDocx({ bodyXml: TABLE }))
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  liveEditors.push(editor)
  return editor
}

/** start positions of the four cell texts, reading order: Alpha Bravo Charlie Delta */
function textStarts(editor: Editor): Map<string, number> {
  const starts = new Map<string, number>()
  editor.state.doc.descendants((node, pos) => {
    if (node.isText && node.text && !starts.has(node.text)) starts.set(node.text, pos)
  })
  return starts
}

/** the four cell texts in reading order */
function cellTexts(editor: Editor): string[] {
  const texts: string[] = []
  editor.state.doc.descendants((node) => {
    const role = node.type.spec.tableRole
    if (role === 'cell' || role === 'header_cell') texts.push(node.textContent)
  })
  return texts
}

/** run the registered key handlers for a key press; true when one handled it */
function pressKey(editor: Editor, key: string): boolean {
  const event = new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true })
  return editor.view.someProp('handleKeyDown', (f) => f(editor.view, event)) === true
}

describe('selectionCrossesCellBoundary', () => {
  it('classifies selections against cell boundaries', async () => {
    const editor = await openTable()
    const s = textStarts(editor)
    const doc = editor.state.doc
    // inside one cell is not cross-cell
    expect(selectionCrossesCellBoundary(doc, s.get('Alpha')!, s.get('Alpha')! + 3)).toBe(false)
    expect(selectionCrossesCellBoundary(doc, s.get('Bravo')!, s.get('Bravo')! + 2)).toBe(false)
    // one cell into another is
    expect(selectionCrossesCellBoundary(doc, s.get('Alpha')! + 2, s.get('Delta')! + 2)).toBe(true)
    // body text into a cell, and a cell back into body text, cross too
    expect(selectionCrossesCellBoundary(doc, s.get('Alpha')! - 2, s.get('Bravo')! + 1)).toBe(true)
    expect(selectionCrossesCellBoundary(doc, s.get('Delta')! + 1, s.get('Delta')! - 2)).toBe(true)
    // a collapsed caret never crosses
    expect(selectionCrossesCellBoundary(doc, s.get('Alpha')!, s.get('Alpha')!)).toBe(false)
  })
})

describe('cellDeletionSpans', () => {
  it('covers the partial ends and the fully covered cells between', async () => {
    const editor = await openTable()
    const s = textStarts(editor)
    const spans = cellDeletionSpans(editor.state.doc, s.get('Alpha')! + 2, s.get('Delta')! + 2)
    // Alpha loses 'pha', Bravo and Charlie whole, Delta loses 'De'
    expect(spans.map((span) => editor.state.doc.textBetween(span.from, span.to))).toEqual([
      'pha',
      'Bravo',
      'Charlie',
      'De',
    ])
  })
})

describe('deleting across cells', () => {
  it('clears the covered text per cell and keeps every cell', async () => {
    const editor = await openTable()
    const s = textStarts(editor)
    const from = s.get('Alpha')! + 2
    const to = s.get('Delta')! + 2
    editor.view.dispatch(
      editor.state.tr.setSelection(TextSelection.create(editor.state.doc, from, to)),
    )
    expect(pressKey(editor, 'Backspace')).toBe(true)
    // the structure survived: still a 2x2 table, partial ends kept
    expect(cellTexts(editor)).toEqual(['Al', '', '', 'lta'])
    expect(editor.state.selection.from).toBe(from)
  })

  it('keeps the default delete for selections inside one cell', async () => {
    const editor = await openTable()
    const s = textStarts(editor)
    editor.view.dispatch(
      editor.state.tr.setSelection(
        TextSelection.create(editor.state.doc, s.get('Alpha')!, s.get('Alpha')! + 2),
      ),
    )
    expect(deleteCrossCellSelection(editor.view)).toBe(false)
    expect(cellTexts(editor)).toEqual(['Alpha', 'Bravo', 'Charlie', 'Delta'])
  })

  it('does nothing for a collapsed caret', async () => {
    const editor = await openTable()
    const s = textStarts(editor)
    editor.view.dispatch(
      editor.state.tr.setSelection(TextSelection.create(editor.state.doc, s.get('Bravo')!)),
    )
    expect(deleteCrossCellSelection(editor.view)).toBe(false)
  })
})

describe('typing over a cross-cell selection', () => {
  it('lands the text where the selection began and keeps the structure', async () => {
    const editor = await openTable()
    const s = textStarts(editor)
    const from = s.get('Alpha')! + 2
    const to = s.get('Delta')! + 2
    editor.view.dispatch(
      editor.state.tr.setSelection(TextSelection.create(editor.state.doc, from, to)),
    )
    const handled = editor.view.someProp('handleTextInput', (f) =>
      f(editor.view, from, to, 'X', () => editor.state.tr),
    )
    expect(handled).toBe(true)
    expect(cellTexts(editor)).toEqual(['AlX', '', '', 'lta'])
    expect(editor.state.selection.from).toBe(from + 1)
  })

  it('leaves same-cell typing to the default handling', async () => {
    const editor = await openTable()
    const s = textStarts(editor)
    const from = s.get('Alpha')!
    const to = s.get('Alpha')! + 2
    editor.view.dispatch(
      editor.state.tr.setSelection(TextSelection.create(editor.state.doc, from, to)),
    )
    const handled = editor.view.someProp('handleTextInput', (f) =>
      f(editor.view, from, to, 'X', () => editor.state.tr),
    )
    expect(handled).not.toBe(true)
    expect(cellTexts(editor)).toEqual(['Alpha', 'Bravo', 'Charlie', 'Delta'])
  })
})

describe('an IME starting over a cross-cell selection', () => {
  it('clears the covered text first so the composition begins on a collapsed caret', async () => {
    const editor = await openTable()
    const s = textStarts(editor)
    const from = s.get('Alpha')! + 2
    const to = s.get('Delta')! + 2
    editor.view.dispatch(
      editor.state.tr.setSelection(TextSelection.create(editor.state.doc, from, to)),
    )
    editor.view.dom.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true }))
    expect(cellTexts(editor)).toEqual(['Al', '', '', 'lta'])
    expect(editor.state.selection.from).toBe(from)
  })
})

describe('Enter, Cut and Paste over a cross-cell selection', () => {
  async function crossCellSelection(): Promise<{ editor: Editor; from: number }> {
    const editor = await openTable()
    const s = textStarts(editor)
    const from = s.get('Alpha')! + 2
    const to = s.get('Delta')! + 2
    editor.view.dispatch(
      editor.state.tr.setSelection(TextSelection.create(editor.state.doc, from, to)),
    )
    return { editor, from }
  }

  // A paste nothing handles falls through to ProseMirror's capturePaste, which
  // re-focuses the view from a 50ms timer; run it here so it cannot fire after
  // jsdom is torn down.
  function paste(editor: Editor, data: DataTransfer): void {
    const event = new Event('paste', { bubbles: true, cancelable: true }) as Event & {
      clipboardData: DataTransfer
    }
    event.clipboardData = data
    vi.useFakeTimers({ toFake: ['setTimeout', 'clearTimeout'] })
    try {
      editor.view.dom.dispatchEvent(event)
      vi.runOnlyPendingTimers()
    } finally {
      vi.useRealTimers()
    }
  }

  function clipboard(): DataTransfer {
    const store = new Map<string, string>()
    return {
      getData: (type: string) => store.get(type) ?? '',
      setData: (type: string, value: string) => void store.set(type, value),
      clearData: () => store.clear(),
      types: [],
      files: [],
      items: [],
    } as unknown as DataTransfer
  }

  it('Enter splits the paragraph at the collapsed caret instead of joining the cells', async () => {
    const { editor, from } = await crossCellSelection()
    editor.view.dom.dispatchEvent(
      new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, cancelable: true }),
    )
    expect(cellTexts(editor)).toEqual(['Al', '', '', 'lta'])
    expect(editor.state.selection.from).toBeGreaterThanOrEqual(from)
    expect(cellTexts(editor)).toHaveLength(4)
  })

  it('Cut copies the covered text and clears it per cell', async () => {
    const { editor, from } = await crossCellSelection()
    const data = clipboard()
    const event = new Event('cut', { bubbles: true, cancelable: true }) as Event & {
      clipboardData: DataTransfer
    }
    event.clipboardData = data
    editor.view.dom.dispatchEvent(event)
    expect(data.getData('text/plain')).toBe('pha\nBravo\nCharlie\nDe')
    expect(data.getData('text/html')).toBe('<p>pha</p><p>Bravo</p><p>Charlie</p><p>De</p>')
    expect(cellTexts(editor)).toEqual(['Al', '', '', 'lta'])
    expect(editor.state.selection.from).toBe(from)
  })

  it('Cut keeps a hard break inside a spanned cell', async () => {
    const { editor, from } = await crossCellSelection()
    const s = textStarts(editor)
    // Bra|vo -> Bra<br>vo, then reselect Al|pha .. De|lta
    editor.view.dispatch(
      editor.state.tr.insert(s.get('Bravo')! + 3, editor.schema.nodes.hardBreak.create()),
    )
    const s2 = textStarts(editor)
    editor.view.dispatch(
      editor.state.tr.setSelection(
        TextSelection.create(editor.state.doc, from, s2.get('Delta')! + 2),
      ),
    )
    const data = clipboard()
    const event = new Event('cut', { bubbles: true, cancelable: true }) as Event & {
      clipboardData: DataTransfer
    }
    event.clipboardData = data
    editor.view.dom.dispatchEvent(event)
    expect(data.getData('text/plain')).toBe('pha\nBra\nvo\nCharlie\nDe')
    expect(data.getData('text/html')).toBe('<p>pha</p><p>Bra<br>vo</p><p>Charlie</p><p>De</p>')
    expect(cellTexts(editor)).toEqual(['Al', '', '', 'lta'])
  })

  it('an image-only paste still collapses the range per cell', async () => {
    const { editor, from } = await crossCellSelection()
    const data = clipboard()
    ;(data as unknown as { files: unknown[] }).files = [{ type: 'image/png' }]
    paste(editor, data)
    expect(cellTexts(editor)).toEqual(['Al', '', '', 'lta'])
    expect(editor.state.selection.from).toBe(from)
  })

  it('an empty clipboard paste leaves the cells alone', async () => {
    const { editor } = await crossCellSelection()
    paste(editor, clipboard())
    expect(cellTexts(editor)).toEqual(['Alpha', 'Bravo', 'Charlie', 'Delta'])
  })

  it('Paste lands at the start of the selection and keeps every cell', async () => {
    const { editor, from } = await crossCellSelection()
    const data = clipboard()
    data.setData('text/plain', 'XY')
    paste(editor, data)
    expect(cellTexts(editor)).toEqual(['AlXY', '', '', 'lta'])
    expect(editor.state.selection.from).toBe(from + 2)
  })
})

// genspark-ai/genoffice#3152: on Windows `contextmenu` follows mouseup, after the
// editor has already moved the caret to the press, so the press itself keeps the cells
describe('right-press on selected cells', () => {
  /** the first row as a CellSelection, the way a row pick selects it */
  async function selectedFirstRow(): Promise<{ editor: Editor; starts: Map<string, number> }> {
    const editor = await openTable()
    const starts = textStarts(editor)
    // the position before Alpha's cell: its paragraph's start, less the paragraph and cell openings
    const $alpha = editor.state.doc.resolve(starts.get('Alpha')! - 2)
    editor.view.dispatch(editor.state.tr.setSelection(CellSelection.rowSelection($alpha)))
    return { editor, starts }
  }

  function press(editor: Editor, pos: number, button: number): MouseEvent {
    vi.spyOn(editor.view, 'posAtCoords').mockReturnValue({ pos, inside: -1 })
    const event = new MouseEvent('mousedown', { button, bubbles: true, cancelable: true })
    editor.view.dom.dispatchEvent(event)
    return event
  }

  it('a right-press inside the selected row keeps the row and cancels the caret move', async () => {
    const { editor, starts } = await selectedFirstRow()
    const before = editor.state.selection
    const event = press(editor, starts.get('Bravo')! + 2, 2)
    expect(event.defaultPrevented).toBe(true)
    expect(editor.state.selection).toBeInstanceOf(CellSelection)
    expect(editor.state.selection.eq(before)).toBe(true)
  })

  it('a right-press outside the selected cells is left to the browser', async () => {
    const { editor, starts } = await selectedFirstRow()
    const event = press(editor, starts.get('Delta')! + 1, 2)
    expect(event.defaultPrevented).toBe(false)
  })

  it('a left press inside the selected cells is not held', async () => {
    const { editor, starts } = await selectedFirstRow()
    vi.spyOn(editor.view, 'posAtCoords').mockReturnValue({
      pos: starts.get('Alpha')! + 1,
      inside: -1,
    })
    const event = new MouseEvent('mousedown', { button: 0, cancelable: true })
    expect(holdCellSelectionOnRightPress(editor.view, event)).toBe(false)
    expect(event.defaultPrevented).toBe(false)
  })

  it('a right-press with a plain caret is not held', async () => {
    const editor = await openTable()
    const at = textStarts(editor).get('Alpha')! + 1
    editor.commands.setTextSelection(at)
    const event = press(editor, at, 2)
    expect(event.defaultPrevented).toBe(false)
  })
})
