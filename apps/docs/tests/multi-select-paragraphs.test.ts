/**
 * Paragraph formatting, lists, Change Case and Clear Formatting with more than
 * one range selected (⌘+click, Select All Instances): every range takes it, a
 * paragraph two ranges touch takes it once, and one undo takes it all back.
 */
import { Editor } from '@tiptap/core'
import { TextSelection } from '@tiptap/pm/state'
import { afterEach, describe, expect, it } from 'vitest'
import { MENU_COMMAND_HANDLERS, type CommandHost } from '../src/renderer/commands/menu-commands'
import { clearAllFormatting, setParaAttrs } from '../src/renderer/components/ribbon-tabs'
import { applyCase } from '../src/renderer/editor/case-transform'
import { alignSelectionOrTable } from '../src/renderer/editor/direction'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { stepParagraphIndent } from '../src/renderer/editor/indent'
import {
  multiSelectRanges,
  selectRanges,
  selectedParagraphRanges,
} from '../src/renderer/editor/multi-select'

const editors: Editor[] = []
afterEach(() => {
  for (const e of editors.splice(0)) e.destroy()
})

type Block = string | { type: string; attrs?: object; text: string; marks?: { type: string }[] }

function make(blocks: Block[]): Editor {
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: {
      type: 'doc',
      content: blocks.map((b) => {
        const { type, attrs, text, marks } =
          typeof b === 'string'
            ? { type: 'docParagraph', attrs: {}, text: b, marks: undefined }
            : { attrs: {}, marks: undefined, ...b }
        return { type, attrs, content: [{ type: 'text', text, ...(marks && { marks }) }] }
      }),
    },
  })
  editors.push(editor)
  return editor
}

/** selects the given words; the first is the live selection */
function pick(editor: Editor, ...words: string[]) {
  const ranges = words.map((word) => {
    let from = -1
    editor.state.doc.descendants((node, pos) => {
      if (from < 0 && node.isText && node.text!.includes(word))
        from = pos + node.text!.indexOf(word)
    })
    return { from, to: from + word.length }
  })
  editor.view.dispatch(
    editor.state.tr.setSelection(
      TextSelection.create(editor.state.doc, ranges[0].from, ranges[0].to),
    ),
  )
  selectRanges(editor.view, ranges)
  return ranges
}

const attrsOf = (editor: Editor, name: string) =>
  Array.from(
    { length: editor.state.doc.childCount },
    (_, i) => editor.state.doc.child(i).attrs[name],
  )
const typesOf = (editor: Editor) =>
  Array.from({ length: editor.state.doc.childCount }, (_, i) => editor.state.doc.child(i).type.name)
const textOf = (editor: Editor) =>
  Array.from(
    { length: editor.state.doc.childCount },
    (_, i) => editor.state.doc.child(i).textContent,
  )

/** `run` changes the document, leaves the ranges selected, and one undo is enough */
function inOneStep(editor: Editor, run: () => void, check: () => void) {
  const before = editor.state.doc
  const live = [editor.state.selection.from, editor.state.selection.to]
  run()
  expect(editor.state.doc.eq(before)).toBe(false)
  check()
  expect([editor.state.selection.from, editor.state.selection.to]).toEqual(live)
  expect(multiSelectRanges(editor.view).length).toBeGreaterThan(0)
  editor.commands.undo()
  expect(editor.state.doc.eq(before)).toBe(true)
}

const FOUR = ['one alpha', 'two bravo', 'three charlie', 'four delta']

describe('paragraph formatting on every selected range', () => {
  it('names each touched paragraph once', () => {
    const editor = make(FOUR)
    pick(editor, 'alpha', 'one', 'charlie')
    expect(selectedParagraphRanges(editor.state)).toEqual([
      { from: 1, to: 10 },
      { from: 23, to: 36 },
    ])
    editor.commands.setTextSelection(2)
  })

  it('aligns them', () => {
    const editor = make(FOUR)
    pick(editor, 'alpha', 'charlie', 'delta')
    inOneStep(
      editor,
      () => alignSelectionOrTable(editor, 'center'),
      () => expect(attrsOf(editor, 'align')).toEqual(['center', null, 'center', 'center']),
    )
  })

  it('steps the indent of a paragraph once, however many ranges it holds', () => {
    const editor = make(FOUR)
    pick(editor, 'one', 'alpha', 'charlie')
    inOneStep(
      editor,
      () => stepParagraphIndent(editor, 1),
      () => expect(attrsOf(editor, 'indentLeft')).toEqual([720, null, 720, null]),
    )
  })

  it('sets line spacing, and ranges kept from before a field took the focus', () => {
    const editor = make(FOUR)
    pick(editor, 'alpha', 'charlie')
    inOneStep(
      editor,
      () => setParaAttrs(editor, { lineSpacing: 1.5 }),
      () => expect(attrsOf(editor, 'lineSpacing')).toEqual([1.5, null, 1.5, null]),
    )
    const kept = selectedParagraphRanges(editor.state)
    setParaAttrs(editor, { indentLeft: 500 }, kept)
    expect(attrsOf(editor, 'indentLeft')).toEqual([500, null, 500, null])
  })
})

describe('a caret beside the added ranges', () => {
  it('has its paragraph formatted with them, and cleared in full', () => {
    const editor = make([
      'one alpha',
      { type: 'docParagraph', text: 'two bravo', marks: [{ type: 'bold' }] },
      'three charlie',
    ])
    pick(editor, 'bravo', 'alpha')
    // as an arrow key or typing leaves it
    const at = editor.state.selection.to
    editor.view.dispatch(editor.state.tr.setSelection(TextSelection.create(editor.state.doc, at)))
    expect(multiSelectRanges(editor.view)).not.toHaveLength(0)
    alignSelectionOrTable(editor, 'center')
    expect(attrsOf(editor, 'align')).toEqual(['center', 'center', null])
    clearAllFormatting(editor, null)
    expect(attrsOf(editor, 'align')).toEqual([null, null, null])
    expect(editor.state.doc.child(1).firstChild!.marks).toHaveLength(0)
  })
})

describe('lists on every selected range', () => {
  const host = (editor: Editor) =>
    ({
      editor,
      hasDoc: true,
      listNumId: (kind: string) => (kind === 'bullet' ? '7' : '9'),
    }) as unknown as CommandHost
  const run = (editor: Editor, id: 'bullets' | 'numbering' | 'list-none') =>
    MENU_COMMAND_HANDLERS[id](host(editor), undefined)

  it('numbers them as one list, and takes the numbers off again', () => {
    const editor = make(FOUR)
    pick(editor, 'alpha', 'charlie')
    inOneStep(
      editor,
      () => run(editor, 'numbering'),
      () => {
        expect(typesOf(editor)).toEqual([
          'docListItem',
          'docParagraph',
          'docListItem',
          'docParagraph',
        ])
        expect(attrsOf(editor, 'numId')[0]).toBe('9')
        expect(attrsOf(editor, 'numId')[2]).toBe('9')
      },
    )
    pick(editor, 'alpha', 'charlie')
    run(editor, 'numbering')
    run(editor, 'numbering')
    expect(new Set(typesOf(editor))).toEqual(new Set(['docParagraph']))
  })

  it('changes the level of the items among them, wherever the last click was', () => {
    const item = (text: string) => ({
      type: 'docListItem',
      attrs: { kind: 'bullet', ilvl: 0 },
      text,
    })
    const editor = make([item('one alpha'), item('two bravo'), 'three charlie'])
    pick(editor, 'charlie', 'alpha')
    MENU_COMMAND_HANDLERS['list-level']!(host(editor), '2')
    expect(attrsOf(editor, 'ilvl')).toEqual([2, 0, undefined])
  })

  it('puts bullets on all when only some have them', () => {
    const editor = make([
      { type: 'docListItem', attrs: { kind: 'bullet', numId: '7', ilvl: 0 }, text: 'one alpha' },
      ...FOUR.slice(1),
    ])
    pick(editor, 'alpha', 'charlie')
    run(editor, 'bullets')
    expect(typesOf(editor)).toEqual(['docListItem', 'docParagraph', 'docListItem', 'docParagraph'])
  })

  it('None leaves the headings among them alone', () => {
    const editor = make([
      { type: 'docListItem', attrs: { kind: 'bullet', numId: '7', ilvl: 0 }, text: 'one alpha' },
      { type: 'docHeading', attrs: { level: 1 }, text: 'two bravo' },
    ])
    pick(editor, 'alpha', 'bravo')
    run(editor, 'list-none')
    expect(typesOf(editor)).toEqual(['docParagraph', 'docHeading'])
  })
})

describe('text commands on every selected range', () => {
  it('changes case, also where the text grows', () => {
    const editor = make(['one straße', 'two bravo', 'three charlie'])
    pick(editor, 'bravo', 'straße', 'charlie')
    const before = editor.state.doc
    applyCase(editor, 'upper')
    expect(textOf(editor)).toEqual(['one STRASSE', 'two BRAVO', 'three CHARLIE'])
    // a second press sees the same words
    const at = (r: { from: number; to: number }) => editor.state.doc.textBetween(r.from, r.to)
    expect(at(editor.state.selection)).toBe('BRAVO')
    expect(multiSelectRanges(editor.view).map(at)).toEqual(['STRASSE', 'CHARLIE'])
    applyCase(editor, 'lower')
    expect(textOf(editor)).toEqual(['one strasse', 'two bravo', 'three charlie'])
    editor.commands.undo()
    editor.commands.undo()
    expect(editor.state.doc.eq(before)).toBe(true)
  })

  it('clears the formatting of all, character and paragraph, in one step', () => {
    const bold = [{ type: 'bold' }]
    const editor = make([
      { type: 'docParagraph', attrs: { align: 'center' }, text: 'one', marks: bold },
      { type: 'docParagraph', attrs: { align: 'right' }, text: 'two', marks: bold },
      { type: 'docHeading', attrs: { level: 2, indentLeft: 720 }, text: 'three', marks: bold },
    ])
    pick(editor, 'one', 'three')
    inOneStep(
      editor,
      () => clearAllFormatting(editor, null),
      () => {
        const marks = Array.from({ length: 3 }, (_, i) =>
          editor.state.doc.child(i).firstChild!.marks.map((m) => m.type.name),
        )
        expect(marks).toEqual([[], ['bold'], []])
        expect(attrsOf(editor, 'align')).toEqual([null, 'right', null])
        expect(attrsOf(editor, 'indentLeft')).toEqual([null, null, null])
        expect(typesOf(editor)).toEqual(['docParagraph', 'docParagraph', 'docParagraph'])
      },
    )
  })
})
