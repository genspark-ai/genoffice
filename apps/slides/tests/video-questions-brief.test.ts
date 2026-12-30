import { describe, it, expect } from 'vitest'
import type { RenderSlide } from '@genoffice/pptx-render'
import { videoQuestionsStep } from '../src/renderer/components/VideoQuestions'
import { videoQuestionsBrief, type VideoQuestionsState } from '../src/renderer/narration/questions'

const slide = (nodes: unknown[], hidden = false): RenderSlide =>
  ({ nodes, hidden, scale: 1, background: { kind: 'none' } }) as unknown as RenderSlide

describe('videoQuestionsBrief', () => {
  it('a slide of pictures alone is read as having them; a hidden slide is not read', () => {
    const picture = { type: 'picture', dataUrl: 'data:,' }
    const brief = videoQuestionsBrief([
      slide([picture, { type: 'group', children: [picture, { type: 'picture', media: {} }] }]),
      slide([picture], true),
      slide([]),
    ])
    expect(brief.slides).toEqual([
      { slide: 1, elements: [], pictures: 2 },
      { slide: 2, elements: [] },
    ])
  })
})

describe('videoQuestionsStep', () => {
  const state = (over: Partial<VideoQuestionsState>): VideoQuestionsState => ({
    questions: [{ question: 'Who listens?', options: ['A', 'B'], multi: false }],
    asking: false,
    answered: null,
    setAnswered: () => {},
    skip: () => {},
    text: '',
    ...over,
  })

  it('open questions are asked, answered or skipped ones are not', () => {
    expect(videoQuestionsStep(state({ asking: true }))).toBe('asking')
    expect(videoQuestionsStep(state({}))).toBe('ask')
    expect(videoQuestionsStep(state({ answered: [] }))).toBe('form')
    expect(videoQuestionsStep(state({ questions: [] }))).toBe('form')
  })

  it('a dialog that asks nothing shows its form whatever is open', () => {
    expect(videoQuestionsStep(state({}), false)).toBe('form')
    expect(videoQuestionsStep(state({ asking: true }), false)).toBe('form')
  })
})
