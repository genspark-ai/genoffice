import { describe, expect, it } from 'vitest'
import {
  blankDrawDoc,
  drawDocSchema,
  encodeDrawDoc,
  hasExcalidrawContent,
  isStale,
} from '../src/shared/doc'
import { BLANK_MXFILE } from '../src/shared/mxfile'

describe('draw document schema', () => {
  it('round-trips a blank document', () => {
    const doc = blankDrawDoc('Untitled')
    expect(drawDocSchema.parse(JSON.parse(encodeDrawDoc(doc)))).toEqual(doc)
    expect(doc.drawio.xml).toBe(BLANK_MXFILE)
    expect(hasExcalidrawContent(doc.excalidraw)).toBe(false)
  })

  it('rejects unknown formats and versions', () => {
    expect(() => drawDocSchema.parse({ ...blankDrawDoc('x'), format: 'other' })).toThrow()
    expect(() => drawDocSchema.parse({ ...blankDrawDoc('x'), version: 2 })).toThrow()
  })

  it('marks a target stale only after the other side advanced', () => {
    expect(isStale({ revision: 3 }, { derivedFrom: null })).toBe(false)
    expect(isStale({ revision: 3 }, { derivedFrom: 3 })).toBe(false)
    expect(isStale({ revision: 4 }, { derivedFrom: 3 })).toBe(true)
  })
})
