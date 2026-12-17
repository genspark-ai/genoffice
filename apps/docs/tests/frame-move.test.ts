import { describe, expect, it } from 'vitest'
import { Editor } from '@tiptap/core'
import { TextSelection } from '@tiptap/pm/state'
import { signatureOfBlock } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import {
  ACTIVE_CLASS,
  droppedFrame,
  frameMembersAt,
  frameMoveKey,
  moveFrameMembers,
  onFrameEdge,
} from '../src/renderer/editor/frame-move'

const side = {
  wTwips: 1417,
  hTwips: 1167,
  hRule: 'exact',
  xTwips: 10348,
  yTwips: 1,
  hAnchor: 'page',
  vAnchor: 'text',
  wrap: 'around',
} as const
const para = (frame: object | null, text = 'x') => ({
  type: 'docParagraph',
  attrs: { docxIndex: null, frame: frame ? JSON.stringify(frame) : null },
  content: [{ type: 'text', text }],
})

function editorOf(content: object[]): Editor {
  return new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: { type: 'doc', content },
  })
}

describe('moving a w:framePr frame', () => {
  it('takes a press on the border band, not inside the frame or away from it', () => {
    const box = { left: 100, top: 100, right: 200, bottom: 180 }
    expect(onFrameEdge(box, 100, 140)).toBe(true)
    expect(onFrameEdge(box, 96, 140)).toBe(true)
    expect(onFrameEdge(box, 150, 182)).toBe(true)
    expect(onFrameEdge(box, 150, 140)).toBe(false)
    expect(onFrameEdge(box, 90, 140)).toBe(false)
  })

  it('rewrites only the axis that moved', () => {
    const across = droppedFrame(side, { dxTwips: -300, dyTwips: 0, shownXTwips: 10348 })
    expect(across).toEqual({ ...side, xTwips: 10048 })
    const down = droppedFrame(side, { dxTwips: 0, dyTwips: 900, shownXTwips: 10348, yTwips: 640 })
    expect(down).toEqual({ ...side, yTwips: 640 })
  })

  it('places an aligned frame by offset once it is dragged', () => {
    const aligned = { ...side, xAlign: 'right', yAlign: 'top' } as const
    const moved = droppedFrame(aligned, {
      dxTwips: -150,
      dyTwips: 300,
      shownXTwips: 8000,
      yTwips: 300,
    })
    expect(moved.xAlign).toBeUndefined()
    expect(moved.yAlign).toBeUndefined()
    expect(moved.xTwips).toBe(7850)
    expect(moved.yTwips).toBe(300)
  })

  it('keeps a text-anchored frame at or below the top of its anchor', () => {
    const moved = droppedFrame(side, { dxTwips: 0, dyTwips: -90, shownXTwips: 10348, yTwips: -40 })
    expect(moved.yTwips).toBe(1)
  })

  it('marks every paragraph of the frame the caret is in', () => {
    const editor = editorOf([para(null, 'a'), para(side, 'b'), para(side, 'c'), para(null, 'd')])
    const { doc } = editor.state
    expect(frameMembersAt(doc, 3)).toEqual([3, 6])
    expect(frameMembersAt(doc, 0)).toEqual([])
    const marked = (head: number) => {
      const state = editor.state.apply(
        editor.state.tr.setSelection(TextSelection.create(editor.state.doc, head)),
      )
      const set = frameMoveKey.get(state)!.props.decorations!.call(null as never, state)
      return set
        ? (
            set as unknown as {
              find(): Array<{ from: number; type: { attrs: { class: string } } }>
            }
          )
            .find()
            .map((d) => [d.from, d.type.attrs.class])
        : []
    }
    expect(marked(7)).toEqual([
      [3, ACTIVE_CLASS],
      [6, ACTIVE_CLASS],
    ])
    expect(marked(1)).toEqual([])
    editor.destroy()
  })

  const marker = {
    type: 'docProtected',
    attrs: { blockType: 'passthrough', invisibleMarker: true },
  }
  const shape = (editor: Editor) => {
    const out: string[] = []
    editor.state.doc.forEach((node) => {
      const f = node.attrs.frame ? JSON.parse(node.attrs.frame) : null
      out.push(
        node.attrs.invisibleMarker
          ? 'marker'
          : f
            ? `${node.textContent}@${f.yTwips}`
            : node.textContent,
      )
    })
    return out
  }
  const down = { dxTwips: 0, dyTwips: 600, shownXTwips: 10348, yTwips: 200 }

  it('moves every paragraph of a frame that holds a marker between them', () => {
    const editor = editorOf([
      para(side, 'a'),
      marker,
      para(side, 'b'),
      para(null, 'c'),
      para(null, 'd'),
    ])
    const members = frameMembersAt(editor.state.doc, 0)
    expect(members).toHaveLength(2)
    let anchor = -1
    editor.state.doc.forEach((node, pos) => {
      if (node.textContent === 'd') anchor = pos
    })
    const tr = editor.state.tr
    moveFrameMembers(tr, members, anchor, down, null)
    editor.view.dispatch(tr)
    expect(shape(editor)).toEqual(['c', 'a@200', 'marker', 'b@200', 'd'])
    editor.destroy()
  })

  it('leaves a frame in place when the drop is on the paragraph it already anchors to', () => {
    const editor = editorOf([para(side, 'a'), marker, para(null, 'c'), para(null, 'd')])
    let anchor = -1
    editor.state.doc.forEach((node, pos) => {
      if (node.textContent === 'c') anchor = pos
    })
    const tr = editor.state.tr
    expect(moveFrameMembers(tr, [0], anchor, down, null)).toBe(0)
    editor.view.dispatch(tr)
    expect(shape(editor)).toEqual(['a@200', 'marker', 'c', 'd'])
    editor.destroy()
  })

  it('keeps each paragraph of the frame its own spacing', () => {
    const spaced = { ...side, hSpaceTwips: 187 }
    const editor = editorOf([para(side, 'a'), para(spaced, 'b'), para(null, 'c')])
    const members = frameMembersAt(editor.state.doc, 0)
    expect(members).toHaveLength(2)
    const tr = editor.state.tr
    moveFrameMembers(tr, members, null, down, null)
    editor.view.dispatch(tr)
    const frames = members.map((pos) => JSON.parse(editor.state.doc.nodeAt(pos)!.attrs.frame))
    expect(frames.map((f) => [f.yTwips, f.hSpaceTwips])).toEqual([
      [200, undefined],
      [200, 187],
    ])
    editor.destroy()
  })

  it('counts a moved frame as a change to its paragraph', () => {
    const block = (yTwips: number) =>
      signatureOfBlock({
        id: 'b0',
        type: 'paragraph',
        docxIndex: 0,
        originalXml: '<w:p/>',
        runs: [{ text: 'a' }],
        format: { frame: { ...side, yTwips } },
      })
    expect(block(1)).toBe(block(1))
    expect(block(249)).not.toBe(block(1))
  })
})
