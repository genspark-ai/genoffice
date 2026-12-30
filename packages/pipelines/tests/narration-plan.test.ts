import { describe, expect, it } from 'vitest'
import { NARRATION_PLAN_PROMPT, narrationPlanOf } from '../src/slides/narration-prompts'

describe('the plan of a narration', () => {
  it('is asked for with the planning rules filled in', () => {
    expect(NARRATION_PLAN_PROMPT).toContain('The line: the one thing the talk argues')
    expect(NARRATION_PLAN_PROMPT).not.toContain('{{')
  })

  it('keeps the tone the plan chose', () => {
    const slides = [{ slide: 1, job: 'the question' }]
    expect(narrationPlanOf({ line: 'x', tone: ' Excited ', slides })!.tone).toBe('excited')
    expect(narrationPlanOf({ line: 'x', slides })!.tone).toBe('')
    expect(NARRATION_PLAN_PROMPT).toContain('"tone"')
  })

  it('keeps the slides that have a job', () => {
    const plan = narrationPlanOf({
      line: ' Keep  them. ',
      opening: 'A question.',
      slides: [
        { slide: 1, job: 'the question', handover: 'so?' },
        { slide: 2, job: '' },
        { slide: 'x', job: 'lost' },
        { slide: 3, job: 'the answer' },
      ],
    })
    expect(plan).toMatchObject({ line: 'Keep them.', opening: 'A question.', closing: '' })
    expect([...plan!.slides]).toEqual([
      [1, { job: 'the question', handover: 'so?' }],
      [3, { job: 'the answer', handover: '' }],
    ])
  })

  it('a reply with no line is no plan', () => {
    expect(narrationPlanOf({ slides: [{ slide: 1, job: 'x' }] })).toBeNull()
    expect(narrationPlanOf('sorry')).toBeNull()
  })
})
