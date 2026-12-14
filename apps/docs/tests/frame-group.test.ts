import { describe, expect, it } from 'vitest'
import { Editor } from '@tiptap/core'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { frameGroupKey, frameGroups, frameMemberDeco } from '../src/renderer/editor/frame-group'

const around = {
  wTwips: 3402,
  hTwips: 2250,
  hRule: 'exact',
  xTwips: 1174,
  yTwips: 2081,
  wrap: 'around',
  hSpaceTwips: 187,
}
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

describe('adjacent paragraphs of one w:framePr frame', () => {
  it('groups a run with the same geometry and leaves a lone frame alone', () => {
    const editor = editorOf([
      para(around),
      para({ ...around, hSpaceTwips: 0, anchorLock: true }),
      para(around),
      para(null),
      para(around),
      para({ ...around, xTwips: 7088 }),
    ])
    const groups = frameGroups(editor.state.doc)
    expect(groups.map((g) => g.members.length)).toEqual([3])
    editor.destroy()
  })

  it('stacks the members and keeps the frame height off all but the last', () => {
    const editor = editorOf([para(around), para(around), para(around), para(null)])
    const ps = Array.from(editor.view.dom.querySelectorAll('p'))
    expect(ps.slice(0, 3).map((p) => p.style.height)).toEqual(['auto', 'auto', 'auto'])
    expect(ps.slice(0, 3).map((p) => p.style.clear)).toEqual(['', 'left', 'left'])
    expect(ps[0].style.cssFloat).toBe('left')
    expect(ps[3].style.clear).toBe('')

    const first = frameGroups(editor.state.doc)[0].members[0]
    const fill = (at: number, rest: number) =>
      editor.view.dispatch(editor.state.tr.setMeta(frameGroupKey, new Map([[first, { at, rest }]])))
    fill(2, 110)
    let after = Array.from(editor.view.dom.querySelectorAll('p'))
    expect(after[2].style.height).toBe('110px')
    expect(after[2].style.overflow).toBe('hidden')
    expect(after[1].style.height).toBe('auto')

    // the text of the first two already fills the height: the third is past it
    fill(1, 12)
    after = Array.from(editor.view.dom.querySelectorAll('p'))
    expect(after[1].style.height).toBe('12px')
    expect(after[1].classList.contains('doc-frame-held')).toBe(true)
    expect(after[2].style.position).toBe('absolute')
    expect(after[2].style.height).toBe('0px')
    expect(after[2].style.display).toBe('')
    expect(after[2].classList.contains('doc-frame-past')).toBe(true)
    editor.destroy()
  })

  it('a frame with the text on its left stacks its members at the right', () => {
    const sided = (frame: object) => {
      const node = para(frame)
      return { ...node, attrs: { ...node.attrs, frameTextSide: 'left' } }
    }
    const editor = editorOf([sided(around), sided(around), para(around), para(around)])
    const ps = Array.from(editor.view.dom.querySelectorAll('p'))
    expect(ps.map((p) => p.style.cssFloat)).toEqual(['right', 'right', 'left', 'left'])
    expect(ps.map((p) => p.style.clear)).toEqual(['', 'right', '', 'left'])
    expect(frameGroups(editor.state.doc).map((g) => g.members.length)).toEqual([2, 2])
    editor.destroy()
  })

  it('gives the member that ends the frame what is left of the height', () => {
    const atLeast = { ...around, hRule: 'atLeast' as const, wrap: 'notBeside' as const }
    const style = (...a: Parameters<typeof frameMemberDeco>) => frameMemberDeco(...a).style
    expect(style(atLeast as never, 2, 3, { at: 2, rest: 120 })).toBe(
      'height:auto;min-height:120.0px',
    )
    expect(style(atLeast as never, 2, 3)).toBe('height:auto;min-height:0;overflow:visible')
    expect(style(atLeast as never, 2, 3, { at: 2, rest: -5 })).toBe(
      'height:auto;min-height:0;overflow:visible',
    )
    // an exact frame ends at its height: the space after the member that ends it is inside
    expect(style(around as never, 1, 3, { at: 1, rest: 40 })).toBe(
      'clear:left;height:40.0px;overflow:hidden;margin-bottom:0',
    )
    expect(style({ ...around, vSpaceTwips: 100 } as never, 2, 3, { at: 2, rest: 40 })).toBe(
      'clear:left;height:40.0px;overflow:hidden;margin-bottom:5.00pt',
    )
    const spaced = { ...around, vAnchor: 'text' as const, vSpaceTwips: 100, hTwips: undefined }
    expect(style(spaced as never, 0, 3)).toBe('margin-bottom:0')
    expect(style(spaced as never, 1, 3)).toBe('clear:left;margin-top:0;margin-bottom:0')
  })
})
