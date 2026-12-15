/**
 * The Word-only half of the proofread detect path: the ProseMirror-dependent
 * locator. The byte→UTF-16 walk and error filtering moved to
 * @onedesk/proofread-core when they were shared with the pdf app.
 */
import { describe, expect, it } from 'vitest'
import { Schema } from 'prosemirror-model'

import { locateProofreadLanding, type ProofreadSuggestion } from '../src/renderer/editor/proofread'

// The detect/minimalEdits/lang-hint/error-type/feedback pure helpers moved to
// @onedesk/proofread-core (shared with the pdf app) — their tests moved with
// them to packages/proofread-core/tests/pure-helpers.test.ts. What stays here
// is the ProseMirror-dependent locator, which only the Word path has.

describe('locateProofreadLanding', () => {
  const schema = new Schema({
    nodes: {
      doc: { content: 'block+' },
      paragraph: { group: 'block', content: 'text*' },
      text: {},
    },
  })
  const docOf = (texts: string[]) =>
    schema.node(
      'doc',
      null,
      texts.map((t) => schema.node('paragraph', null, t ? [schema.text(t)] : [])),
    )
  /** paragraph content start: the same pos+1 convention collectProofreadParagraphs uses */
  const contentStart = (texts: string[], i: number) => {
    let p = 1
    for (let k = 0; k < i; k++) p += texts[k].length + 2
    return p
  }
  const suggestion = (
    texts: string[],
    i: number,
    over: Partial<ProofreadSuggestion>,
  ): ProofreadSuggestion => {
    const paraFrom = contentStart(texts, i)
    const paraText = texts[i]
    return {
      id: 0,
      paraIndex: i + 1,
      paraFrom,
      paraTo: paraFrom + paraText.length,
      paraText,
      start: 0,
      end: 0,
      original: '',
      correction: '',
      error: { error_type: 'grammar' },
      lang: 'zh',
      typeKey: 'aiRevTypeGrammar',
      feedback: {
        error: { error_type: 'grammar' },
        original: '',
        correction: '',
        lang: 'zh',
        paraText,
        from: paraFrom,
        to: paraFrom,
        reported: false,
      },
      ...over,
    }
  }

  const texts = ['第一段没有错误。', '各部门要充分的重视这项工作。', '结尾段落。']

  it('lands on the exact span when the paragraph text is unchanged', () => {
    const doc = docOf(texts)
    const s = suggestion(texts, 1, {
      start: 7,
      end: 9,
      original: '的',
      correction: '地',
      paraText: texts[1],
    })
    // the target character really sits at index 6; the start hint only breaks ties
    const at = contentStart(texts, 1) + 6
    expect(locateProofreadLanding(doc, s)).toEqual({ from: at, to: at + 1 })
  })

  it('still locates by original after the paragraph drifted elsewhere', () => {
    const drifted = [
      '第一段改长了，加入了许多废话。',
      '会议结束后，各部门要充分的重视这项工作。',
      '结尾段落。',
    ]
    const doc = docOf(drifted)
    const s = suggestion(texts, 1, { start: 7, end: 9, original: '的', correction: '地' })
    const at = contentStart(drifted, 1) + '会议结束后，各部门要充分'.length
    expect(locateProofreadLanding(doc, s)).toEqual({ from: at, to: at + 1 })
  })

  it('breaks equal matches toward the recorded paragraph position', () => {
    const dup = ['各部门要充分的重视这项工作。', '各部门要充分的重视这项工作。']
    const doc = docOf(dup)
    const s = suggestion(dup, 1, { start: 7, end: 9, original: '的', correction: '地' })
    const at = contentStart(dup, 1) + 6
    expect(locateProofreadLanding(doc, s)).toEqual({ from: at, to: at + 1 })
  })

  it('misses when the quoted original left the document', () => {
    const doc = docOf(['第一段。', '各部门非常重视这项工作。', '结尾。'])
    const s = suggestion(texts, 1, { start: 7, end: 9, original: '的', correction: '地' })
    expect(locateProofreadLanding(doc, s)).toBe(null)
  })

  it('places a pure insertion only while its paragraph text is intact', () => {
    const doc = docOf(texts)
    const s = suggestion(texts, 1, { start: 13, end: 13, original: '', correction: '，' })
    const at = contentStart(texts, 1) + 13
    expect(locateProofreadLanding(doc, s)).toEqual({ from: at, to: at })
    const drifted = docOf([texts[0], '各部门应重视这项工作。', texts[2]])
    expect(locateProofreadLanding(drifted, s)).toBe(null)
  })
})
