import { Editor } from '@tiptap/core'
import { afterEach, describe, expect, it } from 'vitest'
import {
  balancedSpaceSegmentsOf,
  inlineGroupWidthPx,
  textboxEditorExtensions,
} from '../src/renderer/editor/extensions'
import { balancedSpaceSegments } from '../src/renderer/text-layout/inline-segments'
import { setOpenDocumentText } from '../src/renderer/text-layout/open-document'

const PAREN = String.fromCharCode(0xff09)
const LABEL = `a${PAREN}   b`

describe('balanced spaces in a text box editor', () => {
  afterEach(() => setOpenDocumentText(null))

  it('finds the spaces that touch an East Asian character or another space', () => {
    const runs = [{ text: LABEL, offset: 0 }]
    expect(balancedSpaceSegments(runs, true).map((s) => s.from)).toEqual([2, 3, 4])
    expect(balancedSpaceSegments(runs, false)).toEqual([])
    expect(balancedSpaceSegments([{ text: 'a b', offset: 0 }], true)).toEqual([])
  })

  const mount = () => {
    const host = document.createElement('div')
    document.body.appendChild(host)
    const editor = new Editor({
      element: host,
      extensions: textboxEditorExtensions,
      content: {
        type: 'doc',
        content: [{ type: 'docParagraph', content: [{ type: 'text', text: LABEL }] }],
      } as never,
    })
    return { host, editor }
  }

  it('draws them from the half-width space face when the document balances widths', () => {
    setOpenDocumentText({ balancedSpaces: true })
    const { host, editor } = mount()
    expect(balancedSpaceSegmentsOf(editor.state.doc.firstChild!)).toHaveLength(3)
    expect(host.querySelectorAll('.doc-balanced-space')).toHaveLength(3)
    editor.destroy()
    host.remove()
  })

  it('leaves them alone in a document that does not', () => {
    const { host, editor } = mount()
    expect(host.querySelectorAll('.doc-balanced-space')).toHaveLength(0)
    editor.destroy()
    host.remove()
  })
})

describe('inline group on a justified line', () => {
  const box = { paras: [], floating: true, inlineExtentPx: 120, inlineExtentWidthPx: 420 }

  it('takes the drawing width when the paragraph centers or right-aligns it', () => {
    expect(inlineGroupWidthPx({ imageAlign: 'center' }, [box, box])).toBe(420)
    expect(inlineGroupWidthPx({ imageAlign: 'right' }, [box])).toBe(420)
  })

  it('keeps the column width beside text, when left-aligned, and for anchored drawings', () => {
    expect(inlineGroupWidthPx({}, [box])).toBe(0)
    const stray = { imageAlign: 'center', strayRuns: [{ text: 'x' }] }
    expect(inlineGroupWidthPx(stray, [box])).toBe(0)
    const anchored = { paras: [], floating: true }
    expect(inlineGroupWidthPx({ imageAlign: 'center' }, [anchored])).toBe(0)
  })

  it('keeps the column width when the paragraph holds more than one drawing', () => {
    // the parser gives the width only to a group that is the paragraph's one drawing
    const shared = { paras: [], floating: true, inlineExtentPx: 120 }
    expect(inlineGroupWidthPx({ imageAlign: 'center', imageWidthPx: 420 }, [shared, shared])).toBe(
      0,
    )
  })
})
