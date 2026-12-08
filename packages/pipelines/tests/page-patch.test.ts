import { describe, expect, it } from 'vitest'
import { applyPagePatch } from '../src/slides/page-patch'

const spec = JSON.stringify({
  background: '#FFFFFF',
  elements: [
    { type: 'text', x: 10, y: 10, w: 300, h: 40 },
    {
      type: 'row',
      x: 10,
      y: 60,
      w: 600,
      h: 200,
      children: [{ type: 'text' }, { type: 'text', h: 30 }],
    },
  ],
})
const apply = (patch: unknown, from = spec) =>
  applyPagePatch(from, typeof patch === 'string' ? patch : JSON.stringify(patch))

describe('applyPagePatch', () => {
  it('replaces the named fields of top-level and nested elements and leaves the rest', () => {
    const r = apply({
      changes: [
        { element: 0, set: { h: 96 } },
        { element: '1.1', set: { h: 48, sizePt: 14 } },
      ],
    })
    if (!r.ok) throw new Error(r.error)
    const out = JSON.parse(r.spec)
    expect(out.elements[0]).toEqual({ type: 'text', x: 10, y: 10, w: 300, h: 96 })
    expect(out.elements[1].children[1]).toEqual({ type: 'text', h: 48, sizePt: 14 })
    expect(out.elements[1].children[0]).toEqual({ type: 'text' })
    expect(out.background).toBe('#FFFFFF')
  })

  it('reads a patch and a spec with fences and prose around them', () => {
    const r = apply(
      'Here:\n```json\n{"changes":[{"element":"0","set":{"y":20}}]}\n```',
      `\`\`\`json\n${spec}\n\`\`\``,
    )
    expect(r.ok && JSON.parse(r.spec).elements[0].y).toBe(20)
  })

  it('refuses what is not a patch', () => {
    expect(apply('nothing here').ok).toBe(false)
    expect(apply({ changes: [] }).ok).toBe(false)
    expect(apply({ elements: [] }).ok).toBe(false)
    expect(apply({ changes: [{ element: 5, set: { h: 1 } }] })).toEqual({
      ok: false,
      error: 'no element "5"',
    })
    expect(apply({ changes: [{ element: '0.0', set: { h: 1 } }] }).ok).toBe(false)
    expect(apply({ changes: [{ element: 'title', set: { h: 1 } }] }).ok).toBe(false)
    expect(apply({ changes: [{ element: 1.1, set: { h: 1 } }] }).ok).toBe(false)
    expect(apply({ changes: [{ element: 1, set: { h: 1 } }] }).ok).toBe(false)
    expect(apply({ changes: [{ element: '1', set: { h: 1 } }] }).ok).toBe(true)
    expect(apply({ changes: [{ element: 0, set: {} }] }).ok).toBe(false)
    expect(apply({ changes: [{ element: 1, set: { children: [] } }] }).ok).toBe(false)
    expect(apply({ changes: [{ element: 0, set: { type: 'shape' } }] }).ok).toBe(false)
  })
})
