import { describe, expect, it } from 'vitest'
import { storyboardRequest } from '../src/slides/film-prompts'
import { videoAnswers, videoQuestionsOf, videoQuestionsPrompt } from '../src/slides/video-questions'

describe('video questions', () => {
  it('asks in the language named, about the kind of video', () => {
    const narration = videoQuestionsPrompt('narration', 'Japanese')
    const film = videoQuestionsPrompt('film', 'English')
    for (const prompt of [narration, film]) expect(prompt).not.toContain('{{')
    expect(narration).toContain('in Japanese')
    expect(narration).toContain('"minutes"')
    expect(film).toContain('which one line it argues')
    expect(film).not.toContain('"minutes"')
  })

  it('keeps the questions that can be answered, at most four of each', () => {
    const got = videoQuestionsOf({
      questions: [
        { q: ' Who  listens? ', options: ['Buyers', 'Buyers', ' Engineers '], multi: true },
        { q: 'One way only', options: ['Yes'] },
        { q: '', options: ['a', 'b'] },
        { q: 'Too many', options: ['1', '2', '3', '4', '5', '6'] },
        'nonsense',
        { q: 'q4', options: ['a', 'b'] },
        { q: 'q5', options: ['a', 'b'] },
        { q: 'q6', options: ['a', 'b'] },
      ],
      minutes: 4.3,
    })
    expect(got.questions).toEqual([
      { question: 'Who listens?', options: ['Buyers', 'Engineers'], multi: true },
      { question: 'Too many', options: ['1', '2', '3', '4'], multi: false },
      { question: 'q4', options: ['a', 'b'], multi: false },
      { question: 'q5', options: ['a', 'b'], multi: false },
    ])
    expect(got.minutes).toBe(4.5)
  })

  it('a reply that is no questionnaire asks nothing', () => {
    expect(videoQuestionsOf(null)).toEqual({ questions: [] })
    expect(videoQuestionsOf({ questions: 'none', minutes: -1 })).toEqual({ questions: [] })
    expect(videoQuestionsOf([{ q: 'a', options: ['x', 'y'] }])).toEqual({ questions: [] })
  })

  it('quotes what was answered, and nothing for a skip', () => {
    expect(
      videoAnswers([
        { q: 'Who listens?', a: 'Buyers' },
        { q: 'Left open', a: ' ' },
      ]),
    ).toBe('- Who listens? — Buyers')
    expect(videoAnswers([])).toBe('')
  })

  it('the storyboard request carries the answers ahead of the deck', () => {
    const req = { seconds: 30, shape: 'portrait' as const, focus: '', canMakePictures: true }
    const asked = storyboardRequest({ slides: [] }, { ...req, answers: '- Q — A' })
    expect(asked).toContain('What the user answered about the film:\n- Q — A')
    expect(asked.indexOf('- Q — A')).toBeLessThan(asked.indexOf('The deck:'))
    expect(storyboardRequest({ slides: [] }, req)).not.toContain('answered')
  })
})
