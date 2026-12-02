/**
 * Drawings anchored in the same paragraph are one node on the page. Each can
 * be selected with other objects as a unit of its own: the node's position
 * plus its index among the node's boxes.
 */
import { Editor } from '@tiptap/core'
import { NodeSelection, TextSelection } from '@tiptap/pm/state'
import { afterEach, describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import {
  buildShapeParagraphXml,
  parseDocx,
  saveDocx,
  type TextboxDisplay,
} from '@genoffice/docx-engine'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { alignableCount, moveDrawingsTo } from '../src/renderer/editor/object-align'
import { beginObjectDrag, canGroupObjects } from '../src/renderer/editor/object-group'
import {
  frameLookupCount,
  selectedObjectPositions,
  selectedObjectUnits,
  setObjectUnits,
  toggleObjectUnit,
  type ObjectUnit,
} from '../src/renderer/editor/object-multi-select'
import { isPageObjectSelected, pageObjects } from '../src/renderer/editor/page-objects'
import { selectBoxAt } from '../src/renderer/editor/selected-box'

const offsetH = (emu: number) =>
  `<wp:positionH relativeFrom="column"><wp:posOffset>${emu}</wp:posOffset></wp:positionH>`
const offsetV = (emu: number) =>
  `<wp:positionV relativeFrom="paragraph"><wp:posOffset>${emu}</wp:posOffset></wp:positionV>`
const shape = (id: number, x: number, y: number) =>
  buildShapeParagraphXml({ prst: 'rect', withTextbox: true, id })
    .replace(/<wp:positionH[\s\S]*?<\/wp:positionH>/, offsetH(x))
    .replace(/<wp:positionV[\s\S]*?<\/wp:positionV>/, offsetV(y))
const joined = (first: string, second: string) =>
  first.slice(0, first.lastIndexOf('</w:p>')) + second.slice(second.indexOf('<w:p>') + 5)

/** three rectangles anchored in one paragraph, text, then a rectangle alone in its paragraph */
const BODY_XML =
  joined(joined(shape(7, 100000, 200000), shape(8, 900000, 300000)), shape(9, 1700000, 400000)) +
  '<w:p><w:r><w:t>between</w:t></w:r></w:p>' +
  shape(10, 500000, 600000)

type ParsedDoc = Awaited<ReturnType<typeof parseDocx>>

let editor: Editor | null = null
let paper: HTMLElement | null = null

async function open(): Promise<{
  editor: Editor
  parsed: ParsedDoc
  shared: number
  alone: number
}> {
  const parsed = await parseDocx(await buildDocx({ bodyXml: BODY_XML }))
  paper = document.createElement('div')
  paper.className = 'doc-page'
  paper.getBoundingClientRect = () => new DOMRect(0, 0, 800, 1000)
  document.body.appendChild(paper)
  editor = new Editor({
    element: paper,
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  const at: number[] = []
  editor.state.doc.forEach((node, pos) => {
    if (node.type.name === 'docProtected' && node.attrs.textboxes) at.push(pos)
  })
  expect(at).toHaveLength(2)
  const [shared, alone] = at
  expect(boxesAt(editor, shared)).toHaveLength(3)
  expect(boxesAt(editor, alone)).toHaveLength(1)
  return { editor, parsed, shared, alone }
}

const boxesAt = (editor: Editor, pos: number): TextboxDisplay[] =>
  editor.state.doc.nodeAt(pos)!.attrs.textboxes as TextboxDisplay[]

const anchors = (xml: string): string[] =>
  Array.from(xml.matchAll(/<wp:anchor[\s\S]*?<\/wp:anchor>/g), (m) => m[0])

async function savedAnchors(editor: Editor, parsed: ParsedDoc): Promise<string[]> {
  const bytes = await saveDocx(
    parsed,
    pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks).saveBlocks,
  )
  return anchors(await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string'))
}

afterEach(() => {
  editor?.destroy()
  paper?.remove()
  editor = null
  paper = null
})

describe('drawings of one paragraph selected together', () => {
  it('adds and removes one drawing at a time, mixed with an object elsewhere', async () => {
    const { editor, shared, alone } = await open()
    editor.view.dispatch(selectBoxAt(editor.state.tr, shared, 0))
    expect(selectedObjectUnits(editor.state)).toEqual([{ pos: shared, box: 0 }])
    expect(alignableCount(editor.state)).toBe(1)

    expect(toggleObjectUnit(editor.view, { pos: shared, box: 2 })).toBe(true)
    expect(toggleObjectUnit(editor.view, { pos: alone, box: null })).toBe(true)
    expect(selectedObjectUnits(editor.state)).toEqual([
      { pos: shared, box: 0 },
      { pos: shared, box: 2 },
      { pos: alone, box: null },
    ])
    expect(alignableCount(editor.state)).toBe(3)
    // the nodes of their own among them: what Group and Ungroup work on
    expect(selectedObjectPositions(editor.state)).toEqual([alone])
    expect(canGroupObjects(editor.state)).toBe(false)

    // taking the primary one out hands the selection to the next
    expect(toggleObjectUnit(editor.view, { pos: shared, box: 0 })).toBe(true)
    expect(selectedObjectUnits(editor.state)).toEqual([
      { pos: shared, box: 2 },
      { pos: alone, box: null },
    ])
    expect(editor.state.selection.from).toBe(shared)
  })

  it('refuses a box that is not there', async () => {
    const { editor, shared, alone } = await open()
    editor.view.dispatch(selectBoxAt(editor.state.tr, shared, 0))
    expect(toggleObjectUnit(editor.view, { pos: shared, box: 5 })).toBe(false)
    // a shape alone in its paragraph is its node, not a box of it
    expect(toggleObjectUnit(editor.view, { pos: alone, box: 0 })).toBe(false)
    expect(selectedObjectUnits(editor.state)).toEqual([{ pos: shared, box: 0 }])
  })

  it('follows the document, and lets go of a drawing whose paragraph is deleted', async () => {
    const { editor, shared, alone } = await open()
    editor.view.dispatch(
      setObjectUnits(editor.state.tr, [
        { pos: alone, box: null },
        { pos: shared, box: 1 },
        { pos: shared, box: 2 },
      ]),
    )
    const size = editor.state.doc.nodeAt(shared)!.nodeSize
    const paragraph = editor.schema.nodes.docParagraph.create(null, editor.schema.text('x'))
    editor.view.dispatch(editor.state.tr.insert(0, paragraph))
    const by = paragraph.nodeSize
    expect(selectedObjectUnits(editor.state)).toEqual([
      { pos: alone + by, box: null },
      { pos: shared + by, box: 1 },
      { pos: shared + by, box: 2 },
    ])
    editor.view.dispatch(editor.state.tr.delete(shared + by, shared + by + size))
    expect(selectedObjectUnits(editor.state)).toEqual([{ pos: alone + by - size, box: null }])
  })

  it('pressing another drawing of the paragraph ends the selection', async () => {
    const { editor, shared } = await open()
    editor.view.dispatch(
      setObjectUnits(editor.state.tr, [
        { pos: shared, box: 0 },
        { pos: shared, box: 1 },
      ]),
    )
    editor.view.dispatch(selectBoxAt(editor.state.tr, shared, 2))
    expect(selectedObjectUnits(editor.state)).toEqual([{ pos: shared, box: 2 }])
    // and going back to the first one does not bring it back
    editor.view.dispatch(selectBoxAt(editor.state.tr, shared, 0))
    expect(selectedObjectUnits(editor.state)).toEqual([{ pos: shared, box: 0 }])
  })

  it('Shift+click on the page picks the drawing under the pointer', async () => {
    const { editor, shared } = await open()
    const drawn = Array.from(editor.view.dom.querySelectorAll('.doc-textbox'))
    expect(drawn.length).toBeGreaterThanOrEqual(3)
    editor.view.dispatch(selectBoxAt(editor.state.tr, shared, 0))
    // jsdom has no hit testing: nothing lies behind the press
    document.elementsFromPoint ??= () => []
    const press = (el: Element) =>
      el.dispatchEvent(
        new MouseEvent('mousedown', { bubbles: true, cancelable: true, button: 0, shiftKey: true }),
      )
    press(drawn[2])
    expect(selectedObjectUnits(editor.state)).toEqual([
      { pos: shared, box: 0 },
      { pos: shared, box: 2 },
    ])
    expect(drawn.map((el) => el.classList.contains('doc-box-selected')).slice(0, 3)).toEqual([
      true,
      false,
      true,
    ])
    press(drawn[2])
    expect(selectedObjectUnits(editor.state)).toEqual([{ pos: shared, box: 0 }])
    expect(editor.view.dom.querySelectorAll('.doc-box-selected')).toHaveLength(0)
  })

  it('the Selection Pane marks each selected drawing', async () => {
    const { editor, shared, alone } = await open()
    editor.view.dispatch(
      setObjectUnits(editor.state.tr, [
        { pos: shared, box: 1 },
        { pos: shared, box: 2 },
        { pos: alone, box: null },
      ]),
    )
    const marked = pageObjects(editor.state.doc).map((o) => isPageObjectSelected(editor.state, o))
    expect(marked).toEqual([false, true, true, true])
    // with the primary object elsewhere, only the one drawing selected with it
    editor.view.dispatch(
      setObjectUnits(editor.state.tr, [
        { pos: alone, box: null },
        { pos: shared, box: 1 },
      ]),
    )
    expect(pageObjects(editor.state.doc).map((o) => isPageObjectSelected(editor.state, o))).toEqual(
      [false, true, false, true],
    )
  })

  it('Delete leaves a paragraph whose drawings are only partly selected', async () => {
    const { editor, shared, alone } = await open()
    const key = () =>
      editor.view.someProp('handleKeyDown', (f) =>
        f(editor.view, new KeyboardEvent('keydown', { key: 'Delete' })),
      )
    const before = editor.state.doc
    editor.view.dispatch(
      setObjectUnits(editor.state.tr, [
        { pos: shared, box: 0 },
        { pos: alone, box: null },
      ]),
    )
    expect(key()).toBe(true)
    expect(editor.state.doc.eq(before)).toBe(true)
    // every drawing of the paragraph selected: the paragraph goes
    editor.view.dispatch(
      setObjectUnits(
        editor.state.tr,
        [0, 1, 2].map((box): ObjectUnit => ({ pos: shared, box })),
      ),
    )
    expect(key()).toBe(true)
    expect(editor.state.doc.childCount).toBe(before.childCount - 1)
  })
})

describe('moving selected drawings of one paragraph', () => {
  const at = (left: number, top: number) => ({ left, top, width: 100, height: 50 })

  it('saves the moved drawings on their own anchors and takes one undo', async () => {
    const { editor, parsed, shared, alone } = await open()
    const untouched = await savedAnchors(editor, parsed)
    expect(untouched).toHaveLength(4)
    const units: ObjectUnit[] = [
      { pos: shared, box: 0 },
      { pos: shared, box: 2 },
      { pos: alone, box: null },
    ]
    editor.view.dispatch(setObjectUnits(editor.state.tr, units))
    const before = boxesAt(editor, shared)
    const moved = moveDrawingsTo(editor.view, [
      { unit: units[0], from: at(100, 100), to: at(110, 80) },
      { unit: units[1], from: at(300, 100), to: at(300, 80) },
    ])
    expect(moved).toBeTruthy()
    // the selection outlives the edit of its node
    expect(selectedObjectUnits(editor.state)).toEqual(units)
    const after = boxesAt(editor, shared)
    expect(after[0].offsetXEmu).toBe(before[0].offsetXEmu! + 95250)
    expect(after[0].offsetYEmu).toBe(before[0].offsetYEmu! - 190500)
    expect(after[2].offsetXEmu).toBe(before[2].offsetXEmu)
    expect(after[2].offsetYEmu).toBe(before[2].offsetYEmu! - 190500)
    expect(after[1]).toEqual(before[1])

    const saved = await savedAnchors(editor, parsed)
    expect(saved[0]).toContain(offsetH(100000 + 95250))
    expect(saved[0]).toContain(offsetV(200000 - 190500))
    expect(saved[2]).toContain(offsetH(1700000))
    expect(saved[2]).toContain(offsetV(400000 - 190500))
    expect(saved[1]).toBe(untouched[1])
    expect(saved[3]).toBe(untouched[3])

    editor.commands.undo()
    expect(boxesAt(editor, shared)).toEqual(before)
    expect(await savedAnchors(editor, parsed)).toEqual(untouched)
  })

  it('a drawing riding a drag lands on its target when the drop shifted its paragraph', async () => {
    const { editor, shared, alone } = await open()
    const drawn = Array.from(editor.view.dom.querySelectorAll<HTMLElement>('.doc-textbox'))
    const show = (el: HTMLElement, left: number, top: number) =>
      (el.getBoundingClientRect = () => new DOMRect(left, top, 100, 50))
    show(drawn[1], 100, 100)
    show(drawn[3], 300, 300)
    editor.view.dispatch(
      setObjectUnits(editor.state.tr, [
        { pos: alone, box: null },
        { pos: shared, box: 1 },
      ]),
    )
    const before = boxesAt(editor, shared)[1]
    const follow = beginObjectDrag(editor.view, alone)
    // the dragged shape was let go 40px to the right, and the text above the paragraph grew by 20px
    show(drawn[3], 340, 300)
    show(drawn[1], 100, 120)
    follow.drop(alone)
    const after = boxesAt(editor, shared)[1]
    expect(after.offsetXEmu).toBe(before.offsetXEmu! + 40 * 9525)
    expect(after.offsetYEmu).toBe(before.offsetYEmu! - 20 * 9525)
    expect(selectedObjectUnits(editor.state)).toEqual([
      { pos: alone, box: null },
      { pos: shared, box: 1 },
    ])
  })

  it('leaves a drawing that is already in place alone', async () => {
    const { editor, shared } = await open()
    editor.view.dispatch(selectBoxAt(editor.state.tr, shared, 1))
    const unit = { pos: shared, box: 1 }
    expect(
      moveDrawingsTo(editor.view, [{ unit, from: at(10, 10), to: at(10.2, 10) }]),
    ).toBeUndefined()
  })
})

describe('the frames on selected drawings', () => {
  it('look up only the selected drawings, and nothing while none is selected', async () => {
    const { editor, shared, alone } = await open()
    const type = (n: number) => {
      for (let i = 0; i < n; i++) editor.view.dispatch(editor.state.tr.insertText('a', 1))
    }
    editor.view.dispatch(editor.state.tr.setSelection(TextSelection.create(editor.state.doc, 1)))
    let count = frameLookupCount()
    type(40)
    expect(frameLookupCount()).toBe(count)

    // a node of its own is framed by a decoration: still no lookup
    const node = (pos: number) => NodeSelection.create(editor.state.doc, pos)
    editor.view.dispatch(editor.state.tr.setSelection(node(alone)))
    expect(frameLookupCount()).toBe(count)

    editor.view.dispatch(
      setObjectUnits(editor.state.tr, [
        { pos: shared, box: 0 },
        { pos: shared, box: 1 },
        { pos: alone, box: null },
      ]),
    )
    expect(frameLookupCount()).toBe(count + 2)
    expect(editor.view.dom.querySelectorAll('.doc-box-selected')).toHaveLength(2)
    count = frameLookupCount()
    for (let i = 0; i < 10; i++)
      editor.view.dispatch(editor.state.tr.setMeta('addToHistory', false))
    expect(frameLookupCount()).toBe(count + 20)

    editor.view.dispatch(editor.state.tr.setSelection(TextSelection.create(editor.state.doc, 1)))
    expect(editor.view.dom.querySelectorAll('.doc-box-selected')).toHaveLength(0)
    count = frameLookupCount()
    type(40)
    expect(frameLookupCount()).toBe(count)
  })
})
