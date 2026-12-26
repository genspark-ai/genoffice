import { afterEach, describe, expect, it } from 'vitest'
import { Editor } from '@tiptap/core'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { setColumnLayout, turnGap } from '../src/renderer/editor/column-layout'
import { setPageGaps, type PageGapSpec } from '../src/renderer/editor/pagination-gaps'
import type { ColumnTurnShape } from '../src/renderer/pagination-types'

const editors: Editor[] = []
// The repro mixes portrait A4 (11906 twips) and landscape A4 (16838 twips),
// with 1134-twip side margins. Portrait text needs this shared-paper offset.
const pageDx = (16838 - 11906) / 30
const contentWidth = (11906 - 2 * 1134) / 15
afterEach(() => {
  for (const editor of editors.splice(0)) editor.destroy()
})

function openEditor(texts = ['first paragraph', 'next paragraph']) {
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: {
      type: 'doc',
      content: texts.map((text) => ({
        type: 'docParagraph',
        content: text ? [{ type: 'text', text }] : [],
      })),
    },
  })
  editors.push(editor)
  setColumnLayout(
    editor.view,
    Array.from(editor.view.dom.children, (el) => ({
      el: el as HTMLElement,
      widthPx: contentWidth,
      contentWPx: contentWidth,
      marginLeftPx: 75.6,
      marginRightPx: 75.6,
      pageDx,
      dx: 0,
      dy: 0,
    })),
  )
  return editor
}

function expectPageFrame(el: Element) {
  expect(el.classList.contains('doc-col-block')).toBe(true)
  expect((el as HTMLElement).style.getPropertyValue('--page-cx')).toBe('164.4px')
  expect((el as HTMLElement).style.getPropertyValue('--col-w')).toBe('642.53px')
}

describe('column and mixed-paper layout between an edit and the next pagination pass', () => {
  it.each([0, 5, 15])('keeps both paragraph frames when Enter splits at offset %i', (offset) => {
    const editor = openEditor()
    for (const el of Array.from(editor.view.dom.children)) expectPageFrame(el)
    editor.commands.setTextSelection(1 + offset)
    expect(editor.commands.splitBlock()).toBe(true)
    expect(editor.state.doc.childCount).toBe(3)
    // No setColumnLayout call: these styles must survive immediately, before
    // App's debounced pagination can measure and publish a replacement.
    for (const el of Array.from(editor.view.dom.children)) expectPageFrame(el)
  })

  it('keeps the frame when Enter splits a fresh empty paragraph again', () => {
    const editor = openEditor()
    editor.commands.setTextSelection(16)
    editor.commands.splitBlock()
    editor.commands.splitBlock()
    expect(editor.state.doc.childCount).toBe(4)
    for (const el of Array.from(editor.view.dom.children)) expectPageFrame(el)
  })

  it('keeps the frame across undo and redo of a paragraph split', () => {
    const editor = openEditor()
    editor.commands.setTextSelection(6)
    editor.commands.splitBlock()
    expect(editor.commands.undo()).toBe(true)
    expect(editor.state.doc.childCount).toBe(2)
    for (const el of Array.from(editor.view.dom.children)) expectPageFrame(el)
    expect(editor.commands.redo()).toBe(true)
    expect(editor.state.doc.childCount).toBe(3)
    for (const el of Array.from(editor.view.dom.children)) expectPageFrame(el)
  })

  it('keeps the first paragraph frame when joining differently placed paragraphs', () => {
    const editor = openEditor()
    setColumnLayout(editor.view, [
      { el: editor.view.dom.children[0] as HTMLElement, widthPx: 300, dx: 40, dy: -20 },
      { el: editor.view.dom.children[1] as HTMLElement, widthPx: 500, dx: 90, dy: -50 },
    ])
    editor.view.dispatch(editor.state.tr.join(editor.state.doc.firstChild!.nodeSize))
    expect(editor.state.doc.childCount).toBe(1)
    const el = editor.view.dom.firstElementChild as HTMLElement
    expect(el.style.getPropertyValue('--col-w')).toBe('300px')
    expect(el.style.getPropertyValue('--col-dx')).toBe('40px')
    expect(el.style.getPropertyValue('--col-dy')).toBe('-20px')
  })

  it('does not transfer a deleted paragraph frame onto the following paragraph', () => {
    const editor = openEditor()
    setColumnLayout(editor.view, [
      { el: editor.view.dom.children[0] as HTMLElement, widthPx: 300, dx: 40, dy: 0 },
      { el: editor.view.dom.children[1] as HTMLElement, widthPx: 500, dx: 90, dy: 0 },
    ])
    editor.view.dispatch(editor.state.tr.delete(0, editor.state.doc.firstChild!.nodeSize))
    expect(editor.state.doc.childCount).toBe(1)
    const el = editor.view.dom.firstElementChild as HTMLElement
    expect(el.style.getPropertyValue('--col-w')).toBe('500px')
    expect(el.style.getPropertyValue('--col-dx')).toBe('90px')
  })

  it('keeps the frame across paragraph formatting and ordinary typing', () => {
    const editor = openEditor()
    editor.view.dispatch(
      editor.state.tr.setNodeMarkup(0, undefined, {
        ...editor.state.doc.firstChild!.attrs,
        align: 'center',
      }),
    )
    editor.commands.setTextSelection(6)
    editor.commands.insertContent('new text')
    for (const el of Array.from(editor.view.dom.children)) expectPageFrame(el)
  })

  it('lets the next pagination pass replace or clear the provisional frame', () => {
    const editor = openEditor()
    editor.commands.setTextSelection(6)
    editor.commands.splitBlock()
    setColumnLayout(editor.view, [
      { el: editor.view.dom.children[1] as HTMLElement, widthPx: 300, dx: 200, dy: -40 },
    ])
    const el = editor.view.dom.children[1] as HTMLElement
    expect(el.style.getPropertyValue('--col-w')).toBe('300px')
    expect(el.style.getPropertyValue('--col-dx')).toBe('200px')
    expect(el.style.getPropertyValue('--page-cx')).toBe('')
    setColumnLayout(editor.view, [])
    for (const node of Array.from(editor.view.dom.children)) {
      expect(node.classList.contains('doc-col-block')).toBe(false)
      expect((node as HTMLElement).style.getPropertyValue('--col-w')).toBe('')
    }
  })

  it.each([0, 5, 15])(
    'keeps a section-start clear only once after Enter at offset %i',
    (offset) => {
      const editor = openEditor()
      setColumnLayout(editor.view, [
        {
          el: editor.view.dom.children[0] as HTMLElement,
          widthPx: contentWidth,
          pageDx,
          dx: 0,
          dy: 0,
          sectionPageStart: true,
        },
      ])
      editor.commands.setTextSelection(1 + offset)
      editor.commands.splitBlock()
      expect(editor.view.dom.children[0].classList.contains('doc-sect-page-start')).toBe(true)
      expect(editor.view.dom.children[1].classList.contains('doc-sect-page-start')).toBe(false)
    },
  )

  it('leaves size-dependent vertical placement on the existing pagination path', () => {
    const editor = openEditor()
    setColumnLayout(editor.view, [
      {
        el: editor.view.dom.children[0] as HTMLElement,
        widthPx: 500,
        dx: 300,
        dy: 0,
        vertical: { mode: 'tbRl', marginBottomPx: -470, firstOnPage: true },
      },
    ])
    editor.commands.setTextSelection(6)
    editor.commands.splitBlock()
    // Vertical offsets and negative flow margins depend on each resulting
    // paragraph's measured extent; horizontal-frame recovery must not copy them.
    for (const el of Array.from(editor.view.dom.children)) {
      expect(el.classList.contains('doc-vert-first')).toBe(false)
      expect(el.classList.contains('doc-vert-block')).toBe(false)
      expect((el as HTMLElement).style.getPropertyValue('--vert-mb')).toBe('')
    }
  })

  it('does not copy a measured split-column float shape into new paragraphs', () => {
    const editor = openEditor()
    setColumnLayout(editor.view, [
      {
        el: editor.view.dom.children[0] as HTMLElement,
        widthPx: 500,
        dx: 300,
        dy: -100,
        split: { floatPx: 100, heightPx: 40, insetPx: 0 },
      },
    ])
    editor.commands.setTextSelection(6)
    editor.commands.splitBlock()
    expect(editor.view.dom.querySelectorAll('.doc-col-block')).toHaveLength(0)
    expect(editor.view.dom.querySelectorAll('.doc-col-split-float').length).toBeLessThanOrEqual(1)
  })

  it('keeps an undecorated first paragraph neutral when joining a decorated second one', () => {
    const editor = openEditor()
    // Mixed character-grid sections decorate only the blocks with nonzero
    // spacing. The preceding undecorated paragraph is a real layout choice.
    setColumnLayout(editor.view, [
      { el: editor.view.dom.children[1] as HTMLElement, charSpacePt: 2, dx: 0, dy: 0 },
    ])
    editor.view.dispatch(editor.state.tr.join(editor.state.doc.firstChild!.nodeSize))
    expect(editor.state.doc.childCount).toBe(1)
    const el = editor.view.dom.firstElementChild as HTMLElement
    expect(el.classList.contains('doc-charspace-block')).toBe(false)
    expect(el.style.getPropertyValue('--doc-char-space')).toBe('')
  })

  it('keeps an empty undecorated first paragraph neutral on join', () => {
    const editor = openEditor(['', 'next paragraph'])
    setColumnLayout(editor.view, [
      { el: editor.view.dom.children[1] as HTMLElement, charSpacePt: 2, dx: 0, dy: 0 },
    ])
    editor.view.dispatch(editor.state.tr.join(2))
    expect(editor.state.doc.textContent).toBe('next paragraph')
    const el = editor.view.dom.firstElementChild as HTMLElement
    expect(el.classList.contains('doc-charspace-block')).toBe(false)
    expect(el.style.getPropertyValue('--doc-char-space')).toBe('')
  })

  it('does not reintroduce a section-start clear when a continuation is split again', () => {
    const editor = openEditor()
    setColumnLayout(editor.view, [
      {
        el: editor.view.dom.children[0] as HTMLElement,
        widthPx: 300,
        dx: 40,
        dy: 0,
        sectionPageStart: true,
      },
    ])
    editor.commands.setTextSelection(6)
    editor.commands.splitBlock()
    editor.commands.splitBlock()
    expect(editor.state.doc.childCount).toBe(4)
    expect(editor.view.dom.querySelectorAll('.doc-sect-page-start')).toHaveLength(1)
    expect(editor.view.dom.children[0].classList.contains('doc-sect-page-start')).toBe(true)
    for (const el of Array.from(editor.view.dom.children).slice(0, 3)) {
      expect((el as HTMLElement).style.getPropertyValue('--col-w')).toBe('300px')
    }
  })

  it('keeps separate owners across multiple splits in a single transaction', () => {
    const editor = openEditor()
    setColumnLayout(editor.view, [
      { el: editor.view.dom.children[0] as HTMLElement, widthPx: 300, dx: 40, dy: 0 },
      { el: editor.view.dom.children[1] as HTMLElement, widthPx: 500, dx: 90, dy: 0 },
    ])
    const second = editor.state.doc.firstChild!.nodeSize
    const tr = editor.state.tr.split(6)
    tr.split(tr.mapping.map(second + 6))
    editor.view.dispatch(tr)
    expect(editor.state.doc.childCount).toBe(4)
    const widths = Array.from(editor.view.dom.children, (el) =>
      (el as HTMLElement).style.getPropertyValue('--col-w'),
    )
    expect(widths).toEqual(['300px', '300px', '500px', '500px'])
  })

  it('carries the containing frame through a multi-paragraph paste without duplicating its start flag', () => {
    const editor = openEditor()
    setColumnLayout(editor.view, [
      {
        el: editor.view.dom.children[0] as HTMLElement,
        widthPx: 300,
        dx: 40,
        dy: 0,
        sectionPageStart: true,
      },
      { el: editor.view.dom.children[1] as HTMLElement, widthPx: 500, dx: 90, dy: 0 },
    ])
    editor.commands.setTextSelection(6)
    editor.commands.insertContent([
      { type: 'docParagraph', content: [{ type: 'text', text: 'pasted A' }] },
      { type: 'docParagraph', content: [{ type: 'text', text: 'pasted B' }] },
    ])
    const blocks = Array.from(editor.view.dom.children) as HTMLElement[]
    expect(blocks.length).toBeGreaterThan(2)
    expect(editor.state.doc.lastChild!.textContent).toBe('next paragraph')
    for (const el of blocks.slice(0, -1)) {
      expect(el.style.getPropertyValue('--col-w')).toBe('300px')
    }
    expect(blocks.at(-1)!.style.getPropertyValue('--col-w')).toBe('500px')
    expect(editor.view.dom.querySelectorAll('.doc-sect-page-start')).toHaveLength(1)
  })

  it('does not lend removed document frames to a replacement document', () => {
    const editor = openEditor()
    editor.commands.setContent({
      type: 'doc',
      content: [{ type: 'docParagraph', content: [{ type: 'text', text: 'replacement' }] }],
    })
    expect(editor.state.doc.textContent).toBe('replacement')
    expect(editor.view.dom.querySelectorAll('.doc-col-block')).toHaveLength(0)
  })

  it('keeps table layout on the standard mapping path when Enter splits a cell paragraph', () => {
    const editor = openEditor()
    editor.commands.setContent({
      type: 'doc',
      content: [
        {
          type: 'docTable',
          content: [
            {
              type: 'docTableRow',
              content: [
                {
                  type: 'docTableCell',
                  content: [
                    { type: 'docParagraph', content: [{ type: 'text', text: 'cell text' }] },
                  ],
                },
              ],
            },
          ],
        },
        { type: 'docParagraph', content: [{ type: 'text', text: 'after table' }] },
      ],
    })
    setColumnLayout(editor.view, [
      { el: editor.view.dom.children[0] as HTMLElement, contentWPx: 500, dx: 40, dy: 0 },
    ])
    editor.commands.setTextSelection(8)
    expect(editor.commands.splitBlock()).toBe(true)
    expect(editor.state.doc.childCount).toBe(2)
    expect(editor.state.doc.firstChild!.firstChild!.firstChild!.childCount).toBe(2)
    expect(editor.view.dom.children[0].classList.contains('doc-col-block')).toBe(true)
    expect(editor.view.dom.querySelectorAll('td .doc-col-block')).toHaveLength(0)
  })
})

describe('a paragraph cut across equal-width column seams', () => {
  const TEXT = 'head lines of the paragraph tail lines of the paragraph'
  const TAIL = TEXT.indexOf('tail')

  function cutEditor(anchorAt: number | null = TAIL) {
    const editor = openEditor([TEXT, 'next paragraph'])
    const p = editor.view.dom.children[0] as HTMLElement
    const text = p.firstChild as Text
    setColumnLayout(editor.view, [
      {
        el: p,
        widthPx: 300,
        dx: 0,
        dy: 0,
        cut: {
          count: 2,
          lineWidthPx: 300,
          gapPx: 24,
          heightPx: 120,
          offsetsPx: [60],
          liftsPx: [-40],
          anchors: [anchorAt === null ? null : { node: text, charOffset: anchorAt }],
        },
      },
    ])
    return { editor, p }
  }

  it('paints one multicol node with a forced break where the tail starts', () => {
    const { editor, p } = cutEditor()
    expect(p.classList.contains('doc-col-cut')).toBe(true)
    expect(p.style.getPropertyValue('--cut-n')).toBe('2')
    expect(p.style.getPropertyValue('--cut-w')).toBe('624px')
    expect(p.style.getPropertyValue('--cut-g')).toBe('24px')
    expect(p.style.getPropertyValue('--cut-h')).toBe('120px')
    const brks = p.querySelectorAll<HTMLElement>('.doc-col-cut-brk')
    expect(brks).toHaveLength(1)
    expect(brks[0].style.getPropertyValue('--cut-lift')).toBe('-40px')
    expect(brks[0].querySelector('.doc-col-cut-col')).not.toBeNull()
    // one ProseMirror node; the break sits between the head and the tail text
    expect(editor.state.doc.childCount).toBe(2)
    expect(brks[0].previousSibling?.textContent).toBe(TEXT.slice(0, TAIL))
    expect(brks[0].nextSibling?.textContent).toBe(TEXT.slice(TAIL))
    // the break is not editable content
    expect(brks[0].contentEditable).toBe('false')
  })

  it('keeps the paragraph one node while typing at the tail start and in the head', () => {
    const { editor, p } = cutEditor()
    // typing at the first tail position lands in the tail, after the break
    editor.commands.insertContentAt(1 + TAIL, 'X')
    editor.commands.insertContentAt(2, 'Y')
    expect(editor.state.doc.childCount).toBe(2)
    expect(editor.state.doc.firstChild!.textContent).toBe(
      'hYead lines of the paragraph Xtail lines of the paragraph',
    )
    const brk = p.querySelector('.doc-col-cut-brk')!
    expect(brk.nextSibling?.textContent?.startsWith('Xtail')).toBe(true)
    // a selection across the seam spans head and tail of the same node
    editor.commands.setTextSelection({ from: 3, to: 3 + TAIL + 3 })
    expect(editor.state.selection.$from.parent).toBe(editor.state.selection.$to.parent)
    expect(editor.state.doc.textBetween(3, 3 + TAIL + 3)).toContain('Xta')
  })

  it('does not carry the multicol box onto either paragraph after Enter', () => {
    const { editor } = cutEditor()
    editor.commands.setTextSelection(6)
    expect(editor.commands.splitBlock()).toBe(true)
    expect(editor.state.doc.childCount).toBe(3)
    for (const el of Array.from(editor.view.dom.children).slice(0, 2)) {
      expect(el.classList.contains('doc-col-block')).toBe(true)
      expect(el.classList.contains('doc-col-cut')).toBe(false)
      expect((el as HTMLElement).style.getPropertyValue('--cut-h')).toBe('')
    }
  })

  it('paints the block whole (no cut) when a break cannot be placed', () => {
    for (const at of [null, 0]) {
      const { p } = cutEditor(at)
      expect(p.classList.contains('doc-col-block')).toBe(true)
      expect(p.classList.contains('doc-col-cut')).toBe(false)
      expect(p.style.getPropertyValue('--cut-n')).toBe('')
      expect(p.querySelectorAll('.doc-col-cut-brk')).toHaveLength(0)
    }
  })

  it('lets the next pass clear the cut', () => {
    const { editor, p } = cutEditor()
    setColumnLayout(editor.view, [{ el: p, widthPx: 300, dx: 0, dy: 0 }])
    expect(p.classList.contains('doc-col-cut')).toBe(false)
    expect(p.querySelectorAll('.doc-col-cut-brk')).toHaveLength(0)
  })
})

describe('a paragraph turned from a page last column to the next page first column', () => {
  const TEXT = 'head lines of the paragraph tail lines of the paragraph'
  const TAIL = TEXT.indexOf('tail')
  const turn = (anchorAt: number | null, text: Text): ColumnTurnShape => ({
    shiftPx: 324,
    headPx: 40,
    tailPx: 60,
    liftPx: 700,
    marginBottomPx: -692,
    offsetPx: 44,
    anchor: anchorAt === null ? null : { node: text, charOffset: anchorAt },
  })

  function turnEditor(anchorAt: number | null = TAIL) {
    const editor = openEditor([TEXT, 'next paragraph'])
    const p = editor.view.dom.children[0] as HTMLElement
    const text = p.firstChild as Text
    setColumnLayout(editor.view, [
      // the tail's column (dx 0), lifted with the head's (dy -700)
      { el: p, widthPx: 300, dx: 0, dy: -700, turn: turn(anchorAt, text) },
    ])
    return { editor, p }
  }

  it('paints one node across both columns with a head float and a tail float', () => {
    const { editor, p } = turnEditor()
    expect(p.classList.contains('doc-col-block')).toBe(true)
    expect(p.classList.contains('doc-col-turn')).toBe(true)
    expect(p.style.getPropertyValue('--col-dx')).toBe('0px')
    expect(p.style.getPropertyValue('--col-dy')).toBe('-700px')
    expect(p.style.getPropertyValue('--turn-f')).toBe('324px')
    expect(p.style.getPropertyValue('--turn-mb')).toBe('-692px')
    const head = p.querySelector<HTMLElement>('.doc-col-turn-float-head')!
    const tail = p.querySelector<HTMLElement>('.doc-col-turn-float-tail')!
    // the head float opens the paragraph, a hair shorter than the head lines
    expect(p.firstChild).toBe(head)
    expect(head.style.height).toBe('39px')
    // the tail float sits where the tail starts, as tall as the tail lines
    expect(tail.previousSibling?.textContent).toBe(TEXT.slice(0, TAIL))
    expect(tail.nextSibling?.textContent).toBe(TEXT.slice(TAIL))
    expect(tail.style.height).toBe('59px')
    for (const f of [head, tail]) expect(f.contentEditable).toBe('false')
    expect(editor.state.doc.childCount).toBe(2)
    expect(editor.state.doc.firstChild!.textContent).toBe(TEXT)
  })

  it('says where the box stops lying over the other columns, for the corner cut out of it', () => {
    const { p } = turnEditor()
    expect(p.classList.contains('doc-col-clip')).toBe(true)
    // the head's lines end 44px below the paragraph's top
    expect(p.style.getPropertyValue('--turn-head')).toBe('44px')
    // a last column that ends above the page's tallest one: the page gap
    // inside sits that much lower, and the corner reaches down to it
    const editor = openEditor([TEXT, 'next paragraph'])
    const low = editor.view.dom.children[0] as HTMLElement
    const shape = turn(TAIL, low.firstChild as Text)
    const gap: PageGapSpec = {
      pos: 1 + TAIL,
      pullUp: 690,
      metrics: { marginTop: 72, marginBottom: 72, marginLeft: 96, marginRight: 96 },
    }
    turnGap(gap, { el: low, dx: 0 }, shape)
    expect(shape.gapDropPx).toBe(10)
    setColumnLayout(editor.view, [{ el: low, widthPx: 300, dx: 0, dy: -700, turn: shape }])
    expect(low.style.getPropertyValue('--turn-head')).toBe('54px')
  })

  it('leaves the box whole when the paragraph holds a picture', () => {
    const editor = openEditor([TEXT, 'next paragraph'])
    const p = editor.view.dom.children[0] as HTMLElement
    const shape = turn(TAIL, p.firstChild as Text)
    // an anchored picture may sit anywhere in the box, that corner included
    p.appendChild(document.createElement('img'))
    setColumnLayout(editor.view, [{ el: p, widthPx: 300, dx: 0, dy: -700, turn: shape }])
    const painted = editor.view.dom.children[0] as HTMLElement
    expect(painted.classList.contains('doc-col-turn')).toBe(true)
    expect(painted.classList.contains('doc-col-clip')).toBe(false)
  })

  it('places the tail float after a page gap at the same position', () => {
    const editor = openEditor([TEXT, 'next paragraph'])
    const p = editor.view.dom.children[0] as HTMLElement
    const text = p.firstChild as Text
    setPageGaps(editor.view, [
      {
        pos: 1 + TAIL,
        page: 1,
        pullUp: 690,
        turnPull: -10,
        metrics: { marginTop: 72, marginBottom: 72, marginLeft: 96, marginRight: 96 },
      },
    ])
    // the gap split the text node the anchor named: the tail start rides the
    // position turnGap copied from the gap
    setColumnLayout(editor.view, [
      { el: p, widthPx: 300, dx: 0, dy: -700, turn: { ...turn(0, text), pos: 1 + TAIL } },
    ])
    const gap = p.querySelector<HTMLElement>('.page-gap-inline')!
    expect(gap.classList.contains('page-gap-turn')).toBe(true)
    // readers convert screen positions with the page's own pull; the canvas
    // takes the turned pull through the variable
    expect(gap.style.marginTop).toBe('-690px')
    expect(gap.style.getPropertyValue('--gap-turn-mt')).toBe('10px')
    const tail = p.querySelector('.doc-col-turn-float-tail')!
    expect(gap.compareDocumentPosition(tail) & Node.DOCUMENT_POSITION_FOLLOWING).toBeTruthy()
    expect(tail.nextSibling?.textContent).toBe(TEXT.slice(TAIL))
  })

  it('keeps the paragraph one node while typing in the head and the tail', () => {
    const { editor, p } = turnEditor()
    editor.commands.insertContentAt(1 + TAIL, 'X')
    editor.commands.insertContentAt(2, 'Y')
    expect(editor.state.doc.childCount).toBe(2)
    expect(editor.state.doc.firstChild!.textContent).toBe(
      'hYead lines of the paragraph Xtail lines of the paragraph',
    )
    expect(p.classList.contains('doc-col-turn')).toBe(true)
    expect(p.querySelectorAll('.doc-col-turn-float')).toHaveLength(2)
    // a selection across the turn spans head and tail of the same node
    editor.commands.setTextSelection({ from: 3, to: 3 + TAIL + 3 })
    expect(editor.state.selection.$from.parent).toBe(editor.state.selection.$to.parent)
  })

  it('puts a paragraph split off it back in the head column, without the turn', () => {
    const { editor } = turnEditor()
    editor.commands.setTextSelection(6)
    expect(editor.commands.splitBlock()).toBe(true)
    expect(editor.state.doc.childCount).toBe(3)
    for (const el of Array.from(editor.view.dom.children).slice(0, 2) as HTMLElement[]) {
      expect(el.classList.contains('doc-col-block')).toBe(true)
      expect(el.classList.contains('doc-col-turn')).toBe(false)
      expect(el.style.getPropertyValue('--col-dx')).toBe('324px')
      expect(el.style.getPropertyValue('--turn-mb')).toBe('')
    }
  })

  it('paints the block whole in the head column when the tail start cannot be placed', () => {
    for (const at of [null, 0]) {
      const { p } = turnEditor(at)
      expect(p.classList.contains('doc-col-block')).toBe(true)
      expect(p.classList.contains('doc-col-turn')).toBe(false)
      expect(p.style.getPropertyValue('--col-dx')).toBe('324px')
      expect(p.style.getPropertyValue('--turn-f')).toBe('')
      expect(p.querySelectorAll('.doc-col-turn-float')).toHaveLength(0)
    }
  })

  it('lets the next pass clear the turn', () => {
    const { editor, p } = turnEditor()
    setColumnLayout(editor.view, [{ el: p, widthPx: 300, dx: 324, dy: -700 }])
    expect(p.classList.contains('doc-col-turn')).toBe(false)
    expect(p.querySelectorAll('.doc-col-turn-float')).toHaveLength(0)
  })

  it('turnGap moves the gap bleed to the display box and takes the lift off its pull', () => {
    const editor = openEditor([TEXT, 'next paragraph'])
    const p = editor.view.dom.children[0] as HTMLElement
    // the previous pass painted the paragraph in the head's column
    setColumnLayout(editor.view, [{ el: p, widthPx: 300, dx: 324, dy: -700 }])
    const gap: PageGapSpec = {
      pos: 1 + TAIL,
      pullUp: 690,
      metrics: { marginTop: 72, marginBottom: 72, marginLeft: 96 + 324, marginRight: 96 },
    }
    const shape = turn(TAIL, p.firstChild as Text)
    turnGap(gap, { el: p, dx: 0 }, shape)
    expect(shape.pos).toBe(1 + TAIL)
    // the box moves 324 left (the bleed shrinks by as much) and grows 324
    // wider on the right (the right bleed gives back the move and the growth)
    expect(gap.metrics.marginLeft).toBe(96)
    expect(gap.metrics.marginRight).toBe(96 + 324 - 324)
    expect(gap.turnPull).toBe(-10)
  })
})
