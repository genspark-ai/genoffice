import { describe, it, expect } from 'vitest'
import type { RenderSlide } from '@genoffice/pptx-render'
import { editsOf, slideBrief, talkFor, userPrompt } from '../src/renderer/narration/generate'

const brief = {
  index: 0,
  ids: ['a', 'b'],
  brief: { slide: 1, elements: [] },
} as unknown as Parameters<typeof editsOf>[1][number]

describe('editsOf', () => {
  it('an object pointed at first still appears when a later sentence brings it in', () => {
    const [edit] = editsOf(
      [
        {
          slide: 1,
          sentences: [
            { text: 'Look here.', el: 'e1', action: 'highlight' },
            { text: 'Now it comes in.', el: 'e1', action: 'appear' },
            { text: 'And again.', el: 'e1', action: 'appear' },
          ],
        },
      ],
      [brief],
    )
    expect(edit!.sentences!.map((s) => s.action)).toEqual(['highlight', 'appear', 'highlight'])
  })

  it('keeps how a sentence is spoken, sentence by sentence, when it is not as written', () => {
    const [edit] = editsOf(
      [
        {
          slide: 1,
          sentences: [
            {
              text: 'It costs $4.20. That is all.',
              say: 'It costs four dollars twenty. That is all.',
            },
            { text: 'Same.', say: 'Same.' },
            { text: 'One. Two.', say: 'Only one.' },
          ],
        },
      ],
      [brief],
    )
    expect(edit!.sentences).toEqual([
      { text: 'It costs $4.20.', say: 'It costs four dollars twenty.' },
      { text: 'That is all.' },
      { text: 'Same.' },
      { text: 'One.' },
      { text: 'Two.' },
    ])
  })

  it('a slide read as written keeps its links whether the model numbers the sentences or not', () => {
    const read = { ...brief, fixed: ['First as written.', 'Second as written.'] }
    const links = (sentences: unknown[]) =>
      editsOf([{ slide: 1, sentences }], [read])[0]!.sentences!.map((s) => [
        s.text,
        s.sourceId,
        s.action,
      ])
    const linked = [
      ['First as written.', 'a', 'appear'],
      ['Second as written.', 'b', 'highlight'],
    ]
    expect(
      links([
        { i: 1, el: 'e2', action: 'highlight' },
        { i: 0, el: 'e1', action: 'appear' },
      ]),
    ).toEqual(linked)
    // the sentences given back in order, reworded, without their numbers
    expect(
      links([
        { text: 'First, reworded.', el: 'e1', action: 'appear' },
        { text: 'Second, reworded.', el: 'e2', action: 'highlight' },
      ]),
    ).toEqual(linked)
    // fewer than were asked about: only one whose words are the sentence's is placed
    expect(links([{ text: 'Second as written.', el: 'e2', action: 'highlight' }])).toEqual([
      ['First as written.', undefined, undefined],
      ['Second as written.', 'b', 'highlight'],
    ])
  })

  it('a slide takes the language the model names for it, when that is a language code', () => {
    const of = (language: unknown) =>
      editsOf([{ slide: 1, language, sentences: [{ text: 'One.' }] }], [brief])[0]!.language
    expect(of('en')).toBe('en')
    expect(of(' zh-Hans ')).toBe('zh-Hans')
    expect(of('English, mostly')).toBeUndefined()
    expect(of(undefined)).toBeUndefined()
  })

  it('a sentence may name several objects; one that is no element of the slide is left out', () => {
    const [edit] = editsOf(
      [
        {
          slide: 1,
          sentences: [
            {
              text: 'Set the two side by side.',
              el: 'e1',
              also: [
                { el: 'e2', paragraph: 1 },
                'e9',
                { el: 'e1' },
                { el: 'e2', paragraph: 2 },
                'e2',
                { el: 'e1', paragraph: 0 },
              ],
            },
            { text: 'The second again.', el: 'e2', paragraph: 1, action: 'appear' },
          ],
        },
      ],
      [brief],
    )
    expect(edit!.sentences).toEqual([
      {
        text: 'Set the two side by side.',
        sourceId: 'a',
        action: 'appear',
        also: [
          { sourceId: 'b', paragraph: 1 },
          { sourceId: 'b', paragraph: 2 },
        ],
      },
      { text: 'The second again.', sourceId: 'b', paragraph: 1, action: 'highlight' },
    ])
  })

  it('a sentence about several brings in the ones not there yet', () => {
    const [edit] = editsOf(
      [
        {
          slide: 1,
          sentences: [
            { text: 'The first.', el: 'e1' },
            { text: 'Now both.', el: 'e1', also: ['e2'] },
            { text: 'Both again.', el: 'e2', also: ['e1'] },
          ],
        },
      ],
      [brief],
    )
    expect(edit!.sentences!.map((s) => s.action)).toEqual(['appear', 'appear', 'highlight'])
  })
})

describe('userPrompt', () => {
  const opts = { source: 'ai', minutes: 0, focus: '' } as const

  it('quotes what was answered about the talk', () => {
    const asked = userPrompt([brief], { ...opts, answers: '- Who listens? \u2014 New hires' }, 1)
    expect(asked).toContain(
      'What the presenter answered about this talk:\n- Who listens? \u2014 New hires',
    )
  })

  it('says nothing of answers when none were given', () => {
    const asked = userPrompt([brief], { ...opts, answers: ' ' }, 1)
    expect(asked).not.toContain('answered')
    expect(asked).not.toMatch(/^\n/)
  })
})

describe('talkFor', () => {
  const slide = (partPath: string, hidden = false): RenderSlide =>
    ({ partPath, hidden, nodes: [] }) as unknown as RenderSlide
  const talk = {
    plan: {
      line: 'Cheaper to keep than to win.',
      opening: 'What does a lost customer cost?',
      closing: 'Keep them.',
    },
    jobs: new Map([
      ['a', { job: 'the question', handover: 'so what does it cost?' }],
      ['b', { job: 'the cost', handover: 'but keeping is cheaper' }],
      ['c', { job: 'the answer', handover: '' }],
    ]),
  }

  it('the first slides get the opening, the last the closing and the slide before', () => {
    const deck = [slide('a'), slide('b'), slide('c')]
    const first = talkFor(talk, deck, [0, 1])
    expect(first).toContain('Its line: Cheaper to keep than to win.')
    expect(first).toContain('The talk opens here, with: What does a lost customer cost?')
    expect(first).not.toContain('closes here')
    expect(first).toContain('- slide 2: the cost; hands over: but keeping is cheaper')

    const last = talkFor(talk, deck, [2])
    expect(last).toContain('The talk closes here, on: Keep them.')
    expect(last).not.toContain('opens here')
    expect(last).toContain('- The slide before, slide 2: the cost; hands over: but keeping')
    expect(last).toContain('- slide 3: the answer')
  })

  it('a job stays with its slide when the deck is reordered, gains a slide or hides one', () => {
    const deck = [slide('c'), slide('new'), slide('b', true), slide('a')]
    const one = talkFor(talk, deck, [3])
    expect(one).toContain('- slide 4: the question; hands over: so what does it cost?')
    expect(one).toContain('The talk closes here')
    expect(one).not.toContain('The slide before')
    expect(talkFor(talk, deck, [0])).toContain('- slide 1: the answer')
    expect(talkFor(talk, deck, [1])).toContain('- The slide before, slide 1: the answer')
    expect(talkFor(talk, deck, [1])).not.toMatch(/^- slide 2/m)
  })
})

describe('userPrompt', () => {
  it('carries the plan it is given', () => {
    const opts = { source: 'ai', minutes: 0, focus: '', answers: '' } as const
    expect(userPrompt([brief], opts, 1, 'The plan of the talk:\nIts line: X')).toContain(
      'The plan of the talk:\nIts line: X\n\nSlides:',
    )
    expect(userPrompt([brief], opts, 1)).not.toContain('plan')
  })
})

describe('slideBrief', () => {
  const slide = { nodes: [] } as unknown as RenderSlide
  const opts = { source: 'ai', minutes: 0, focus: '', answers: '' } as const

  it('gives the model the whole of long speaker notes as the talk of the slide', () => {
    const notes = `${'We kept nine customers in ten. '.repeat(60)}And that is why we stay.`
    expect(notes.length).toBeGreaterThan(1800)
    const asked = userPrompt([slideBrief(slide, 0, notes)], opts, 1)
    expect(JSON.parse(asked.slice(asked.indexOf('[')))[0].talk).toBe(notes)
  })

  it('cuts notes of a runaway length', () => {
    const { notes } = slideBrief(slide, 0, 'x'.repeat(50000)).brief as { notes: string }
    expect(notes).toHaveLength(12001)
  })
})
