/**
 * Formatting marks show Word's dot in every ordinary space (genoffice#2809).
 * The dots are one path beside the editor, drawn for the text near the
 * viewport only: the editor DOM stays as it is with the marks off, and finding
 * the text to mark does not visit the whole document.
 */
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { Editor } from '@tiptap/core'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { formattingMarksPluginKey } from '../src/renderer/editor/formatting-marks'
import { childrenNearBand, textNodesInBand } from '../src/renderer/editor/space-marks'

const rect = (left: number, top: number, width: number, height: number): DOMRect =>
  ({
    left,
    top,
    width,
    height,
    right: left + width,
    bottom: top + height,
    x: left,
    y: top,
  }) as DOMRect

/** element -> its box; anything unlisted is a 20px line at the top of the window */
const boxes = new WeakMap<Element, DOMRect>()
/** element -> its boxes when it is split across columns */
const fragments = new WeakMap<Element, DOMRect[]>()
let measured = 0

beforeEach(() => {
  measured = 0
  vi.spyOn(Element.prototype, 'getBoundingClientRect').mockImplementation(function (this: Element) {
    measured++
    if (this.classList.contains('doc-fmt-spaces'))
      return rect(0, parseFloat((this as SVGElement).style.top) || 0, 100, 1)
    return boxes.get(this) ?? rect(0, 10, 500, 20)
  })
  vi.spyOn(Element.prototype, 'getClientRects').mockImplementation(function (this: Element) {
    measured++
    return (fragments.get(this) ?? [boxes.get(this) ?? rect(0, 10, 500, 20)]) as never
  })
  // one character is 10px wide on a 20px line
  ;(Range.prototype as { getBoundingClientRect?: unknown }).getBoundingClientRect = function (
    this: Range,
  ) {
    return rect(this.startOffset * 10, 10, 10, 20)
  }
  vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue(null)
})

const live: Editor[] = []
afterEach(() => {
  for (const editor of live.splice(0)) editor.destroy()
  vi.restoreAllMocks()
  delete (Range.prototype as { getBoundingClientRect?: unknown }).getBoundingClientRect
  document.body.replaceChildren()
})

/** n blocks stacked 20px apart from the top of the window */
function stack(n: number, tag = 'p'): HTMLElement {
  const root = document.createElement('div')
  for (let i = 0; i < n; i++) {
    const el = document.createElement(tag)
    el.textContent = `block ${i}`
    boxes.set(el, rect(0, i * 20, 500, 20))
    root.append(el)
  }
  return root
}

describe('finding the text near the viewport', () => {
  it('reaches the blocks in the band without measuring the rest of a long document', () => {
    const root = stack(10_000)
    const runs = childrenNearBand(root.children, { top: 100_001, bottom: 100_100, slack: 0 })
    expect(runs).toEqual([[5000, 5006]])
    expect(measured).toBeLessThan(40)

    measured = 0
    const texts = textNodesInBand(root, { top: 100_001, bottom: 100_100, slack: 0 })
    expect(texts.map((t) => t.data)).toEqual(
      [5000, 5001, 5002, 5003, 5004, 5005].map((i) => `block ${i}`),
    )
    expect(measured).toBeLessThan(60)
  })

  it('steps over hidden blocks and allows for blocks painted out of order within the slack', () => {
    const root = stack(1000)
    for (let i = 400; i < 600; i++) boxes.set(root.children[i], rect(0, 0, 0, 0))
    // a second column: block 700 is painted beside block 650
    boxes.set(root.children[700], rect(300, 650 * 20, 200, 20))
    const band = { top: 650 * 20 + 1, bottom: 650 * 20 + 19, slack: 1100 }
    const texts = textNodesInBand(root, band).map((t) => t.data)
    expect(texts).toEqual(['block 650', 'block 700'])
    expect(textNodesInBand(root, { top: 9000, bottom: 9019, slack: 0 })).toEqual([])
  })

  it('follows the blocks down each column of a multi-column page', () => {
    // three columns 300px apart, each 2000 blocks (40000px) tall; block 1999 runs over into the second
    const root = stack(6000)
    const kids = Array.from(root.children)
    kids.forEach((el, i) =>
      boxes.set(el, rect(Math.floor(i / 2000) * 300, (i % 2000) * 20, 280, 20)),
    )
    fragments.set(kids[1999], [rect(0, 39_980, 280, 20), rect(300, 0, 280, 10)])
    boxes.set(kids[2000], rect(300, 10, 280, 20))
    // a page gap reaches out of its column into the page margin
    boxes.set(kids[3000], rect(180, 20_000, 520, 20))
    const cols = { count: 3, origin: 0, pitch: 300, gap: 20, rtl: false }
    measured = 0
    expect(
      childrenNearBand(root.children, { top: 20_001, bottom: 20_039, slack: 0 }, cols),
    ).toEqual([
      [1000, 1002],
      [3000, 3002],
      [5000, 5002],
    ])
    expect(measured).toBeLessThan(120)
    // the top of the window: the head of every column, and the block split across the first two
    expect(childrenNearBand(root.children, { top: 0, bottom: 15, slack: 0 }, cols)).toEqual([
      [0, 1],
      [1999, 2001],
      [4000, 4001],
    ])
    // right to left, the first column is the rightmost
    kids.forEach((el) => {
      const b = boxes.get(el)!
      boxes.set(el, rect(600 - b.left, b.top, 280, 20))
    })
    fragments.delete(kids[1999])
    const rtl = { ...cols, origin: 880, rtl: true }
    expect(childrenNearBand(root.children, { top: 20_001, bottom: 20_039, slack: 0 }, rtl)).toEqual(
      [
        [1000, 1002],
        [3000, 3002],
        [5000, 5002],
      ],
    )
  })

  it('finds text painted away from the block it belongs to, within a page of the window', () => {
    const root = stack(1000)
    const kids = Array.from(root.children) as HTMLElement[]
    const band = { top: 10_001, bottom: 10_019, slack: 1000 }
    // a box anchored to block 460 and placed 800px below it; the anchor takes no room
    const anchor = document.createElement('div')
    anchor.innerHTML = 'anchor text <div><div><p>in the box</p></div></div>'
    boxes.set(anchor, rect(0, 9200, 500, 0))
    boxes.set(anchor.firstElementChild!, rect(100, 10_000, 200, 40))
    boxes.set(anchor.firstElementChild!.firstElementChild!, rect(100, 10_000, 200, 40))
    boxes.set(anchor.querySelector('p')!, rect(100, 10_005, 200, 20))
    kids[460].replaceWith(anchor)
    // the same kind of box, more than a page away from its anchor: Word keeps a box on its anchor's page
    const far = anchor.cloneNode(true) as HTMLElement
    boxes.set(far, rect(0, 8000, 500, 0))
    boxes.set(far.firstElementChild!, rect(100, 10_000, 200, 40))
    kids[400].replaceWith(far)
    // a paragraph cut at a column seam: its tail is lifted to the top of the next column
    kids[540].className = 'doc-col-cut'
    kids[540].textContent = 'cut paragraph'
    // a cut list item is a container whose own text is the tail
    const item = document.createElement('div')
    item.className = 'doc-li doc-col-cut'
    item.textContent = 'cut list item'
    boxes.set(item, boxes.get(kids[541])!)
    kids[541].replaceWith(item)
    measured = 0
    expect(textNodesInBand(root, band).map((t) => t.data)).toEqual([
      'in the box',
      'block 500',
      'cut paragraph',
      'cut list item',
    ])
    expect(measured).toBeLessThan(250)
  })

  it('looks inside tables row by row and leaves widgets and tab gaps alone', () => {
    const root = document.createElement('div')
    const table = document.createElement('table')
    const body = stack(2000, 'tr')
    const tbody = document.createElement('tbody')
    tbody.append(...Array.from(body.children))
    for (const tr of Array.from(tbody.children)) {
      const text = tr.textContent
      tr.textContent = ''
      const td = document.createElement('td')
      boxes.set(td, boxes.get(tr)!)
      td.innerHTML = `<p>${text} <span class="doc-tab"> </span><span class="ProseMirror-widget">Page Break</span></p>`
      boxes.set(td.firstElementChild!, boxes.get(tr)!)
      tr.append(td)
    }
    table.append(tbody)
    boxes.set(table, rect(0, 0, 500, 40_000))
    boxes.set(tbody, rect(0, 0, 500, 40_000))
    root.append(table)
    const texts = textNodesInBand(root, { top: 20_001, bottom: 20_019, slack: 0 })
    expect(texts.map((t) => t.data)).toEqual(['block 1000 '])
    expect(measured).toBeLessThan(60)
  })
})

function editorWith(className: string, ...lines: string[]): Editor {
  const zoom = document.createElement('div')
  zoom.className = className
  const host = document.createElement('div')
  zoom.append(host)
  document.body.append(zoom)
  const editor = new Editor({
    element: host,
    extensions: editorExtensions,
    content: {
      type: 'doc',
      content: lines.map((line) => ({
        type: 'docParagraph',
        attrs: { docxIndex: null },
        content: [{ type: 'text', text: line }],
      })),
    },
  })
  live.push(editor)
  return editor
}

const setMarks = (editor: Editor, on: boolean) =>
  editor.view.dispatch(editor.state.tr.setMeta(formattingMarksPluginKey, { on, breaks: new Map() }))

/** the editor redraws what is changed in its DOM from outside; the cases below place boxes there by hand */
const leaveDom = (editor: Editor) =>
  (editor.view as unknown as { domObserver: { stop(): void } }).domObserver.stop()

const frame = () => new Promise<void>((resolve) => requestAnimationFrame(() => resolve()))

const layer = (editor: Editor) =>
  editor.view.dom.parentElement?.querySelector<SVGSVGElement>('.doc-fmt-spaces') ?? null

/** dot centres in window coordinates */
const dots = (editor: Editor, path = 'path'): Array<[number, number]> => {
  const svg = layer(editor)
  const d = svg?.querySelector(path)?.getAttribute('d') ?? ''
  const top = parseFloat(svg?.style.top ?? '0')
  return Array.from(d.matchAll(/M(-?[\d.]+) (-?[\d.]+)a([\d.]+)/g), (m) => [
    Math.round((Number(m[1]) + Number(m[3])) * 10) / 10,
    Math.round((Number(m[2]) + top) * 10) / 10,
  ])
}

describe('space marks', () => {
  it('draw a dot centred in every ordinary space, beside the editor and only with the marks on', async () => {
    const editor = editorWith('show-marks', 'a b  c\u00a0d')
    const before = editor.view.dom.innerHTML
    await frame()
    expect(layer(editor)).toBeNull()

    setMarks(editor, true)
    await frame()
    // spaces at offsets 1, 3 and 4; the dot sits a little above the middle of the 20px line
    expect(dots(editor)).toEqual([
      [15, 21.6],
      [35, 21.6],
      [45, 21.6],
    ])
    // the non-breaking space keeps its own mark; no ordinary space got an element
    expect(editor.view.dom.querySelectorAll('.doc-fmt-nbsp')).toHaveLength(1)
    expect(editor.view.dom.querySelectorAll('*')).toHaveLength(
      new DOMParser().parseFromString(before, 'text/html').body.querySelectorAll('*').length + 1,
    )

    setMarks(editor, false)
    await frame()
    expect(layer(editor)).toBeNull()
  })

  it('follow the text as it is edited', async () => {
    const editor = editorWith('show-marks', 'ab')
    setMarks(editor, true)
    await frame()
    expect(dots(editor)).toEqual([])
    editor.view.dispatch(editor.state.tr.insertText(' ', 2))
    await frame()
    await frame()
    expect(dots(editor)).toEqual([[15, 21.6]])
  })

  it('stay off in Draft, which turns the plugin on for its break rules alone', async () => {
    const editor = editorWith('view-draft', 'a b')
    setMarks(editor, true)
    await frame()
    expect(layer(editor)).toBeNull()
  })

  it('stay off text that its box cuts off', async () => {
    const editor = editorWith('show-marks', 'a b c d e')
    leaveDom(editor)
    const p = editor.view.dom.querySelector('p')!
    // a fixed-height cell 40px wide: only the first two spaces are inside it
    const cell = document.createElement('div')
    cell.className = 'cell-clip'
    boxes.set(cell, rect(0, 0, 40, 40))
    p.replaceWith(cell)
    cell.append(p)
    setMarks(editor, true)
    await frame()
    expect(dots(editor)).toEqual([
      [15, 21.6],
      [35, 21.6],
    ])
    // a box inside it cuts further
    const inner = document.createElement('div')
    inner.setAttribute('style', 'overflow:hidden')
    boxes.set(inner, rect(0, 0, 20, 40))
    cell.append(inner)
    inner.append(p)
    await frame()
    await frame()
    expect(dots(editor)).toEqual([[15, 21.6]])
  })

  it('draw the dots of a filled text box as their own path, for the light colours it keeps', async () => {
    const editor = editorWith('show-marks', 'a b', 'c d e')
    leaveDom(editor)
    const p = editor.view.dom.querySelector('p')!
    const filled = document.createElement('div')
    filled.className = 'doc-textbox doc-textbox-filled'
    boxes.set(filled, rect(0, 0, 500, 40))
    p.replaceWith(filled)
    filled.append(p)
    setMarks(editor, true)
    await frame()
    expect(dots(editor, '.doc-fmt-spaces-island')).toEqual([[15, 21.6]])
    expect(dots(editor).map(([x]) => x)).toEqual([15, 35])
  })
})
