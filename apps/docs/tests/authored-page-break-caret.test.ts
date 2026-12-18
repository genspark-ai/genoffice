import { Schema } from '@tiptap/pm/model'
import { TextSelection } from '@tiptap/pm/state'
import { describe, expect, it } from 'vitest'
import { authoredPageBreakMove } from '../src/renderer/editor/page-gap-nav'

const schema = new Schema({
  nodes: {
    doc: { content: 'paragraph+' },
    paragraph: { content: 'text*', attrs: { pageBreakBefore: { default: false } } },
    text: {},
  },
})
const make = (pageBreakBefore: boolean) =>
  schema.node('doc', null, [
    schema.node('paragraph', null, schema.text('before')),
    schema.node('paragraph', { pageBreakBefore }, schema.text('after')),
  ])

describe('authored page-break caret', () => {
  it('crosses in both directions without a browser-derived gap widget', () => {
    const doc = make(true)
    const before = TextSelection.create(doc, 7)
    const after = TextSelection.create(doc, 9)
    expect(authoredPageBreakMove(before, 1, false)?.eq(after)).toBe(true)
    expect(authoredPageBreakMove(after, -1, false)?.eq(before)).toBe(true)
    const extended = authoredPageBreakMove(before, 1, true)
    expect(extended?.anchor).toBe(7)
    expect(extended?.head).toBe(9)
  })

  it('leaves ordinary paragraphs and intra-paragraph movements with the browser', () => {
    expect(authoredPageBreakMove(TextSelection.create(make(false), 7), 1, false)).toBeUndefined()
    expect(authoredPageBreakMove(TextSelection.create(make(true), 2), 1, false)).toBeUndefined()
    expect(authoredPageBreakMove(TextSelection.create(make(true), 1), -1, false)).toBeUndefined()
  })
})
