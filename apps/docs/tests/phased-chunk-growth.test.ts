/**
 * Long opens stay linear: the streamed tail's chunks grow with the mounted
 * document, and the pagination plan finds every block's element in one walk.
 * Both were quadratic before: a 600-page PDF import spent five minutes in
 * ~250 fixed-size appends, each also paying a nodeDOM lookup per block.
 */
import { afterEach, describe, expect, it } from 'vitest'
import { Editor } from '@tiptap/core'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { topLevelDomByPos } from '../src/renderer/pagination-plan'
import {
  PHASE1_BLOCKS,
  PHASE_CHUNK_BLOCKS,
  cancelPhasedContent,
  phaseChunkSize,
  setContentPhased,
  type PhasedContentHost,
} from '../src/renderer/phased-content'
import type { PmNode } from '../src/renderer/editor/convert'

const para = (i: number) => ({
  type: 'docParagraph',
  attrs: { docxIndex: null },
  content: [{ type: 'text', text: `block ${i}` }],
})

const editors: Editor[] = []
afterEach(() => {
  cancelPhasedContent()
  for (const e of editors.splice(0)) e.destroy()
})

describe('streamed tail chunks', () => {
  it('start at the fixed size and grow with the mounted document', () => {
    expect(phaseChunkSize(PHASE1_BLOCKS)).toBe(PHASE_CHUNK_BLOCKS)
    expect(phaseChunkSize(4 * PHASE_CHUNK_BLOCKS)).toBe(PHASE_CHUNK_BLOCKS)
    expect(phaseChunkSize(40_000)).toBe(10_000)
  })

  it('land a 600-page document in a few dozen appends, every block in order', () => {
    const total = 32_000
    const mounted: number[] = []
    const appended: number[] = []
    const host: PhasedContentHost = {
      setContent: (doc) => mounted.push(...(doc.content ?? []).map((_, i) => i)),
      appendNodes: (nodes) => {
        appended.push(nodes.length)
        mounted.push(...nodes.map((_, i) => mounted.length + i))
      },
      isDestroyed: () => false,
      resetHistory: () => {},
      setLoading: () => {},
      getDirty: () => false,
      setDirty: () => {},
    }
    const queue: Array<() => void> = []
    const doc = { type: 'doc', content: Array.from({ length: total }, (_, i) => para(i)) }
    setContentPhased(host, doc as PmNode, (cb) => queue.push(cb))
    while (queue.length) queue.shift()!()
    expect(mounted).toHaveLength(total)
    expect(mounted.every((v, i) => v === i)).toBe(true)
    // 250 fixed-size chunks before; a geometric tail needs a few dozen
    expect(appended.length).toBeLessThan(30)
    // no chunk is bigger than a quarter of what was mounted before it
    let before = PHASE1_BLOCKS
    for (const n of appended) {
      expect(n).toBeLessThanOrEqual(phaseChunkSize(before))
      before += n
    }
  })
})

describe('topLevelDomByPos', () => {
  it('finds the element nodeDOM gives for every top-level block', () => {
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: { type: 'doc', content: Array.from({ length: 50 }, (_, i) => para(i)) },
    })
    editors.push(editor)
    const byPos = topLevelDomByPos(editor.view)
    expect(byPos).not.toBeNull()
    let seen = 0
    editor.state.doc.forEach((_node, pos) => {
      expect(byPos!.get(pos)).toBe(editor.view.nodeDOM(pos))
      seen++
    })
    expect(byPos!.size).toBe(seen)
  })

  it('declines a view without the children it walks', () => {
    expect(topLevelDomByPos({})).toBeNull()
    expect(topLevelDomByPos({ docView: {} })).toBeNull()
  })
})
