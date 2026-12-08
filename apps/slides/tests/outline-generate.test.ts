import { describe, expect, it } from 'vitest'
import { MAX_DECK_PAGES } from '@genoffice/pipelines/slides/outline'
import { generateOutline } from '../src/renderer/ai/outline-generate'

const page = (over: object = {}) => ({
  title: 'Costs',
  type: 'data',
  layout: 'kpi_cards_row',
  brief: 'Labor cost 31.2% of revenue against a 30% target; bean cost up 9% year on year.',
  image_queries: [],
  ...over,
})
const outline = (pages: object[], hook = 'Costs are the gap') =>
  JSON.stringify({ core_hook: hook, pages })

function run(answers: Array<string | { error: string; errKind?: string }>, laterBatch = false) {
  const asked: string[] = []
  const result = generateOutline('REQUEST', {
    llm: async (user) => {
      asked.push(user)
      const a = answers[asked.length - 1]
      if (a === undefined) throw new Error('asked once too often')
      return typeof a === 'string' ? { ok: true, text: a } : { ok: false, ...a }
    },
    laterBatch,
    emptyOutputError: 'EMPTY',
    stoppedError: 'STOPPED',
  })
  return { asked, result }
}

describe('generateOutline', () => {
  it('takes a sound outline as it comes', async () => {
    const { asked, result } = run([outline([page()])])
    expect(await result).toMatchObject({ ok: true })
    expect(asked).toEqual(['REQUEST'])
  })

  it('gives the defects back once and takes the outline with fewer', async () => {
    const { asked, result } = run([
      outline([page({ brief: 'Revenue grew XX% year over year' }), page()]),
      outline([page(), page()]),
    ])
    const r = await result
    expect(asked[1]).toContain('Defects found:\n- page 1: placeholder "XX%"')
    expect(asked[1]).toContain('Previous outline:\n{"core_hook"')
    expect(r.ok && (r.outline.pages as Array<{ brief: string }>)[0]!.brief).toContain('31.2%')
  })

  it('does not ask again over a word the material may use in earnest', async () => {
    const brief = 'Margin N/A (not disclosed); launch date TBD; the TODO list ships in March.'
    const { asked, result } = run([outline([page({ brief })])])
    const r = await result
    expect(asked).toHaveLength(1)
    expect(r.ok && (r.outline.pages as Array<{ brief: string }>)[0]!.brief).toBe(brief)
  })

  it('names the filler, not the word beside it, when a page has both', async () => {
    const { asked, result } = run([
      outline([page({ brief: 'Margin N/A; revenue grew XX%' })]),
      'nope',
    ])
    await result
    expect(asked[1]).toContain('placeholder "XX%"')
  })

  it('keeps the first outline when the second is no better or does not read', async () => {
    const first = outline([page({ brief: '' })])
    const { asked, result } = run([first, 'not json'])
    const r = await result
    expect(asked).toHaveLength(2)
    expect(r.ok && r.outline).toEqual(JSON.parse(first))
  })

  it('keeps an outline with defects over one that has no pages', async () => {
    const first = outline([page({ brief: '' }), page({ brief: '' })])
    const { result } = run([first, outline([])])
    const r = await result
    expect(r.ok && r.outline).toEqual(JSON.parse(first))
  })

  it('takes an outline with defects after one that has no pages', async () => {
    const second = outline([page({ brief: '' }), page({ brief: '' })])
    const { asked, result } = run([outline([]), second])
    const r = await result
    expect(asked[1]).toContain('"pages" array is missing or empty')
    expect(r.ok && r.outline).toEqual(JSON.parse(second))
  })

  it('keeps the first outline when the corrected one has lost pages', async () => {
    const first = outline([page({ brief: '' }), page(), page()])
    const { result } = run([first, outline([page()])])
    const r = await result
    expect(r.ok && r.outline).toEqual(JSON.parse(first))
  })

  it('takes a shorter outline after one that has too many pages', async () => {
    const second = outline([page(), page()])
    const tooMany = outline(Array.from({ length: MAX_DECK_PAGES + 1 }, () => page()))
    const { result } = run([tooMany, second])
    const r = await result
    expect(r.ok && r.outline).toEqual(JSON.parse(second))
  })

  it('still gives the defects back when the first answer did not parse', async () => {
    const { asked, result } = run(['nope', outline([page({ brief: '' })]), outline([page()])])
    const r = await result
    expect(asked).toHaveLength(3)
    expect(asked[2]).toContain('Defects found:')
    expect(r.ok && r.outline).toEqual(JSON.parse(outline([page()])))
  })

  it('asks again for an answer that does not parse, and reports the last error', async () => {
    const { asked, result } = run(['nope', 'still nope'])
    expect(await result).toMatchObject({ ok: false, error: /outline JSON parse failed/ })
    expect(asked).toEqual(['REQUEST', 'REQUEST'])
  })

  it('does not ask again after a timeout', async () => {
    const { asked, result } = run([{ error: 'timed out', errKind: 'timeout' }])
    expect(await result).toEqual({ ok: false, error: 'timed out' })
    expect(asked).toHaveLength(1)
  })

  it('does not count a missing hook against a later batch', async () => {
    const { asked, result } = run([outline([page()], '')], true)
    expect(await result).toMatchObject({ ok: true })
    expect(asked).toHaveLength(1)
  })
  it('asks once more when the answer came back empty', async () => {
    const { asked, result } = run([{ error: 'EMPTY', errKind: 'empty' }, outline([page()])])
    expect(await result).toMatchObject({ ok: true })
    expect(asked).toHaveLength(2)
  })
})
