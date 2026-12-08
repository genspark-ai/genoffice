import { describe, it, expect } from 'vitest'
import { draftPageSpecJson, withPicturePlaces } from '../src/slides/page-draft'
import { parsePageSpec } from '../src/slides/page-spec'

const el = (text: string) =>
  `{"type":"text","x":80,"y":60,"w":400,"h":60,"paragraphs":[{"runs":[{"text":${JSON.stringify(text)}}]}]}`
const FULL = `{"background":"#102030","elements":[${el('one')},${el('two } ] "quoted"')},${el('three')}],"notes":"n"}`

describe('draftPageSpecJson', () => {
  it('is null until one element is closed', () => {
    expect(draftPageSpecJson('')).toBeNull()
    expect(
      draftPageSpecJson('Here is the page:\n```json\n{"background":"#102030","elements":['),
    ).toBeNull()
    expect(draftPageSpecJson(FULL.slice(0, FULL.indexOf(el('one')) + 20))).toBeNull()
  })

  it('keeps every closed element at every cut of the answer, and parses', () => {
    let last = 0
    for (let cut = 1; cut <= FULL.length; cut++) {
      const draft = draftPageSpecJson(FULL.slice(0, cut))
      if (!draft) {
        expect(last).toBe(0)
        continue
      }
      expect(draft.elements).toBeGreaterThanOrEqual(last)
      last = draft.elements
      const page = JSON.parse(draft.json) as { background: string; elements: unknown[] }
      expect(page.background).toBe('#102030')
      expect(page.elements).toHaveLength(draft.elements)
    }
    expect(last).toBe(3)
  })

  it('counts a container once, when it closes', () => {
    const row = `{"type":"row","x":0,"y":0,"w":900,"children":[${el('a')},${el('b')}]}`
    const raw = `{"elements":[${el('title')},${row}`
    expect(draftPageSpecJson(raw.slice(0, raw.length - 3))?.elements).toBe(1)
    expect(draftPageSpecJson(raw)?.elements).toBe(2)
  })

  it("ignores an elements key that is not the page's own", () => {
    expect(draftPageSpecJson(`{"meta":{"elements":[{"a":1}]},"elements":[`)).toBeNull()
  })
})

describe('withPicturePlaces', () => {
  it('puts a box where a picture goes and leaves the rest', () => {
    const parsed = parsePageSpec(
      `{"elements":[${el('t')},{"type":"image","url":"https://example.com/a.jpg","x":10,"y":20,"w":300,"h":200,"mask":"ellipse"}]}`,
    )
    if (!parsed.ok) throw new Error(parsed.error)
    const out = withPicturePlaces(parsed.spec)
    expect(out.elements[0]).toBe(parsed.spec.elements[0])
    expect(out.elements[1]).toMatchObject({
      type: 'shape',
      shape: 'ellipse',
      x: 10,
      y: 20,
      w: 300,
      h: 200,
    })
  })
})
