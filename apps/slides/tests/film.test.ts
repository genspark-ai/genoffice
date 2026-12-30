import { describe, expect, it } from 'vitest'
import {
  filmRepair,
  filmRequest,
  filmRevision,
  filmScriptOf,
  layFilm,
  sceneSpeech,
  spokenSeconds,
  storyboardOf,
  storyboardRequest,
  type FilmScriptAsk,
} from '@genoffice/pipelines/slides/film-prompts'
import type { RenderSlide } from '@genoffice/pptx-render'
import { captionBand, frameFaults } from '../src/renderer/film/audit'
import { filmBrief } from '../src/renderer/film/brief'
import kitSource from '../src/renderer/film/film-kit.js?raw'
import { FILM_AUDIO_RATE, integratedLoudness, masterFilmSound } from '../src/renderer/film/loudness'
import { filmLinesDue, filmLinesKept } from '../src/renderer/components/FilmScript'
import type { Film } from '../src/renderer/film/make'
import { relined } from '../src/renderer/film/make'
import { levelSpeech, lineEnds, speechPace, voiceTrack } from '../src/renderer/film/voice'

const sine = (hz: number, amp: number, seconds = 3): Float32Array<ArrayBuffer> =>
  Float32Array.from(
    { length: FILM_AUDIO_RATE * seconds },
    (_, i) => amp * Math.sin((2 * Math.PI * hz * i) / FILM_AUDIO_RATE),
  )

describe('film soundtrack loudness', () => {
  it('measures a full-scale 997 Hz tone on both channels at about 0 LUFS', () => {
    expect(integratedLoudness(sine(997, 1), sine(997, 1))).toBeCloseTo(0, 0)
    expect(integratedLoudness(sine(997, 0.1), sine(997, 0.1))).toBeCloseTo(-20, 0)
  })

  it('brings a quiet and a hot mix to the same loudness under the ceiling', () => {
    for (const amp of [0.01, 0.9]) {
      const left = sine(440, amp)
      const right = sine(440, amp)
      expect(masterFilmSound(left, right)).toBe(true)
      expect(Math.abs(integratedLoudness(left, right) + 14.5)).toBeLessThan(0.5)
      expect(left.reduce((m, v) => Math.max(m, Math.abs(v)), 0)).toBeLessThanOrEqual(0.84)
    }
  })

  it('leaves silence alone', () => {
    const left = new Float32Array(FILM_AUDIO_RATE)
    expect(masterFilmSound(left, new Float32Array(FILM_AUDIO_RATE))).toBe(false)
  })
})

const WIDE = { width: 1920, height: 1080 }
const TALL = { width: 1080, height: 1920 }

describe('film voice', () => {
  const quiet = (seconds: number): Float32Array<ArrayBuffer> =>
    new Float32Array(Math.round(FILM_AUDIO_RATE * seconds))
  const join = (...parts: Float32Array[]): Float32Array<ArrayBuffer> => {
    const out = new Float32Array(parts.reduce((n, p) => n + p.length, 0))
    parts.reduce((at, p) => (out.set(p, at), at + p.length), 0)
    return out
  }

  it('brings a faint and a strong recording to one loudness, their silent ends cut away', () => {
    const levels = [0.02, 0.6].map((amp) => {
      const clip = levelSpeech(join(quiet(0.4), sine(300, amp, 2), quiet(0.7)))!
      expect(clip.length / FILM_AUDIO_RATE).toBeCloseTo(2.04, 1)
      expect(clip.reduce((m, v) => Math.max(m, Math.abs(v)), 0)).toBeLessThanOrEqual(0.8)
      return integratedLoudness(clip, clip)
    })
    expect(Math.abs(levels[0]! - levels[1]!)).toBeLessThan(0.3)
    expect(levelSpeech(quiet(1))).toBeNull()
  })

  it('ends a line at the pause the voice made near where its words put it', () => {
    const clip = join(sine(300, 0.5, 1), quiet(0.2), sine(300, 0.5, 2.2), quiet(0.2), sine(300, 0.5, 1))
    const [first, second, last] = lineEnds(clip, ['one two', 'three four five six', 'seven eight'])
    expect(first).toBeCloseTo(1.1, 1)
    expect(second).toBeCloseTo(3.5, 1)
    expect(last).toBeCloseTo(4.6, 2)
    expect(lineEnds(sine(300, 0.5, 2), ['one', 'two'])).toEqual([1, 2])
    expect(lineEnds(clip, ['only'])).toEqual([4.6])
  }) // prettier-ignore

  it('reads a pace from the voiced time, not from the pauses', () => {
    const say = 'one two three four, five six.'
    const steady = speechPace(sine(300, 0.5, 2), say)
    expect(speechPace(join(sine(300, 0.5, 1), quiet(0.6), sine(300, 0.5, 1)), say)).toBeCloseTo(
      steady,
      1,
    )
    expect(speechPace(sine(300, 0.5, 3), say) / steady).toBeCloseTo(1.5, 1)
  })

  it('puts each recorded scene where its first line starts', () => {
    const plan = {
      seconds: 3,
      accent: '#000000',
      scenes: [
        { start: 0, end: 1, shows: '', pictures: [], lines: [{ say: 'a', start: 0.5, end: 1 }] },
        { start: 1, end: 3, shows: '', pictures: [], lines: [{ say: 'b', start: 2, end: 2.5 }] },
      ],
    }
    const track = voiceTrack(plan, [null, sine(300, 0.5, 0.5)])!
    expect(track.length).toBe(3 * FILM_AUDIO_RATE)
    expect(track[Math.round(0.7 * FILM_AUDIO_RATE)]).toBe(0)
    expect(Math.abs(track[Math.round(2.001 * FILM_AUDIO_RATE)]!)).toBeGreaterThan(0)
    expect(voiceTrack(plan, [null, null])).toBeNull()
  })
})

describe('film frame faults', () => {
  const box = (text: string, x: number, y: number, w = 400, h = 60) => ({ text, x, y, w, h })

  it('reports text that leaves the frame and text over other text', () => {
    const faults = frameFaults([
      box('Title', 100, 100),
      box('Under the title', 120, 130),
      box('Clear of both', 100, 400),
      box('Too far right', 1700, 600),
    ], WIDE) // prettier-ignore
    expect(faults).toHaveLength(2)
    expect(faults[0]).toContain('"Too far right" runs off the frame')
    expect(faults[1]).toBe('"Title" overlaps "Under the title"')
  })

  it('takes one string drawn twice in place as one line, and neighbours as apart', () => {
    expect(frameFaults([box('8', 100, 100, 40), box('8', 100, 100, 40)], WIDE)).toEqual([])
    expect(frameFaults([box('a', 100, 100), box('b', 100, 164)], WIDE)).toEqual([])
  })

  it("keeps the film's own text out of the band the caption is drawn in", () => {
    const band = captionBand(TALL)
    expect(frameFaults([box('Above', 100, band.y - 80)], TALL)).toEqual([])
    const [fault] = frameFaults([box('In it', 100, band.y + 20)], TALL)
    expect(fault).toContain('"In it" sits where the caption is drawn')
    expect(frameFaults([box('Below', 100, band.y + band.h + 10)], TALL)).toEqual([])
  })
})

describe('film prompts', () => {
  it('takes the script out of a fenced reply, and a bare reply as it is', () => {
    expect(filmScriptOf('Here:\n```js\nconst film = {}\n```\nDone.')).toBe('const film = {}')
    expect(filmScriptOf('const film = { seconds: 20 }')).toBe('const film = { seconds: 20 }')
    expect(filmScriptOf('```\nx\n```\n```javascript\nconst film = 1\n```')).toBe('const film = 1')
  })

  const board = (reply: unknown, canMakePictures = true) =>
    storyboardOf(reply, { deckPictures: ['p1', 'p2'], canMakePictures, shape: 'portrait' })
  const scene = (say: string, extra: object = {}) => ({ shows: 'x', lines: [{ say }], ...extra })

  it('reads a storyboard: the core hook first, marks that are in their line, pictures by id', () => {
    const { storyboard, problems } = board({
      core_hook: ' Home coffee beat the cafe ',
      language: 'EN',
      accent: '#FF6A2B',
      scenes: [
        scene('Two hundred people', { pictures: ['p1', { prompt: 'four cups', like: 'p1' }] }),
        { shows: 'bars', lines: [{ say: 'Forty-six percent', mark: 'Forty-six' }, { say: 'x', mark: 'y' }] },
        scene('Again', { pictures: [{ prompt: 'four cups' }, { prompt: 'cut', cutout: true, frame: 'wide', like: 'g1' }] }),
      ],
    }) // prettier-ignore
    expect(problems).toEqual([])
    expect(storyboard.core_hook).toBe('Home coffee beat the cafe')
    expect(storyboard.language).toBe('en')
    expect(storyboard.scenes[0]!.pictures).toEqual(['p1', 'g1'])
    expect(storyboard.scenes[1]!.lines).toEqual([{ say: 'Forty-six percent', mark: 'Forty-six' }, { say: 'x' }]) // prettier-ignore
    expect(storyboard.scenes[2]!.pictures).toEqual(['g1', 'g2'])
    expect(storyboard.make).toEqual([
      { id: 'g1', prompt: 'four cups', like: 'p1', cutout: false, frame: 'tall' },
      { id: 'g2', prompt: 'cut', like: 'g1', cutout: true, frame: 'wide' },
    ])
  })

  it('says what a storyboard lacks: the core hook, lines, pictures that can be had', () => {
    expect(() => board({ core_hook: 'x' })).toThrow('"scenes"')
    const { storyboard, problems } = board(
      { scenes: [scene('a', { pictures: ['p9', { prompt: 'new' }] }), { shows: 'silent' }, scene('b'), scene('c')] },
      false,
    ) // prettier-ignore
    expect(problems.join('\n')).toContain('"core_hook" is missing')
    expect(problems.join('\n')).toContain('names picture "p9"')
    expect(problems.join('\n')).toContain('asks for a picture to be made')
    expect(problems.join('\n')).toContain('scene 2 has no spoken line')
    expect(storyboard.scenes).toHaveLength(3)
    expect(storyboard.make).toEqual([])
  })

  it('a film being changed may show the pictures made for it, and forgets the ones it dropped', () => {
    const made = [
      { id: 'g1', prompt: 'kept', cutout: false, frame: 'tall' as const },
      { id: 'g2', prompt: 'dropped', cutout: false, frame: 'tall' as const },
    ]
    const { storyboard, problems } = storyboardOf(
      { core_hook: 'x', scenes: [scene('a', { pictures: ['g1'] }), scene('b'), scene('c')] },
      { deckPictures: [], canMakePictures: true, shape: 'portrait', made },
    )
    expect(problems).toEqual([])
    expect(storyboard.make.map((m) => m.id)).toEqual(['g1'])
  })

  it('numbers a new picture apart from the ones a changed film kept', () => {
    const made = [
      { id: 'g1', prompt: 'first', cutout: false, frame: 'tall' as const },
      { id: 'g3', prompt: 'third', cutout: false, frame: 'tall' as const },
    ]
    const { storyboard } = storyboardOf(
      { core_hook: 'x', scenes: [scene('a', { pictures: ['g1', 'g3'] }), scene('b', { pictures: [{ prompt: 'new' }] }), scene('c')] },
      { deckPictures: [], canMakePictures: true, shape: 'portrait', made },
    ) // prettier-ignore
    expect(storyboard.make.map((m) => m.id)).toEqual(['g1', 'g3', 'g4'])
    expect(storyboard.scenes[1]!.pictures).toEqual(['g4'])
  })

  it('takes lines edited by hand as they read: trimmed, a mark only where it is said, an emptied scene gone', () => {
    const { storyboard } = board({
      core_hook: 'x',
      scenes: [scene('one', { pictures: ['p1'] }), scene('two'), scene('three')],
    })
    const now = relined(storyboard, [
      [{ say: '  one  again ', mark: 'again' }, { say: 'more', mark: 'gone' }, { say: ' ' }],
      [],
      [{ say: 'three' }],
    ])
    expect(now.scenes.map((s) => s.lines)).toEqual([
      [{ say: 'one again', mark: 'again' }, { say: 'more' }],
      [{ say: 'three' }],
    ])
    expect(now.scenes[0]!.pictures).toEqual(['p1'])
    expect(() => relined(storyboard, [[], [], []])).toThrow('no spoken line')
  })

  it('knows when the lines beside the player differ from the film: a word, a dropped line, the voice', () => {
    const { storyboard } = board({
      core_hook: 'x',
      scenes: [{ shows: 'a', lines: [{ say: 'one', mark: 'one' }, { say: 'two' }] }, scene('b'), scene('c')],
    }) // prettier-ignore
    const film = { storyboard, speaker: { voice: 'v', speed: 1 } } as Film
    const own = storyboard.scenes.map((s) => s.lines.map((l) => ({ ...l })))
    const voice = { voice: 'v', speed: 1 }
    expect(filmLinesDue(film, own, voice)).toBe(false)
    expect(filmLinesDue(film, [[...own[0]!, { say: ' ' }], own[1]!, own[2]!], voice)).toBe(false)
    expect(filmLinesDue(film, [[own[0]![0]!], own[1]!, own[2]!], voice)).toBe(true)
    expect(filmLinesDue(film, [[{ say: 'one' }, own[0]![1]!], own[1]!, own[2]!], voice)).toBe(true)
    expect(filmLinesDue(film, own, { voice: 'w', speed: 1 })).toBe(true)
    expect(filmLinesDue(film, [[own[0]![0]!, { say: ' ' }], own[1]!, own[2]!], voice)).toBe(true)
  })

  it("a line is still the film's own after one before it is dropped, and is not once reworded", () => {
    const { storyboard } = board({
      core_hook: 'x',
      scenes: [{ shows: 'a', lines: [{ say: 'one' }, { say: 'two' }, { say: 'three' }] }, scene('b'), scene('c')],
    }) // prettier-ignore
    const film = { storyboard } as Film
    const [one, two, three] = storyboard.scenes[0]!.lines.map((l) => ({ ...l }))
    const rest = [[{ say: 'b' }], [{ say: 'c' }]]
    expect(filmLinesKept(film, [[two!, three!], ...rest])[0]).toEqual([1, 2])
    expect(filmLinesKept(film, [[one!, { say: 'two, again' }, three!], ...rest])[0]).toEqual([0, null, 2]) // prettier-ignore
    expect(filmLinesKept(film, [[three!, one!], ...rest])[0]).toEqual([null, 0])
    // an earlier line reworded to what a later one says does not take that one's place
    expect(filmLinesKept(film, [[{ say: 'three' }, two!, three!], ...rest])[0]).toEqual([null, 1, 2]) // prettier-ignore
    expect(filmLinesKept(film, [[one!, two!, three!, { say: '' }], ...rest])[0]).toEqual([0, 1, 2, null]) // prettier-ignore
  })

  it('keeps a scene to what one recording says: a few lines, each a short one', () => {
    const lines = ['a', 'b', 'c', 'd', 'e'].map((say) => ({ say }))
    const { storyboard, problems } = board({
      core_hook: 'x',
      scenes: [{ shows: 'x', lines }, scene('w'.repeat(200)), scene('c')],
    })
    expect(problems.join('\n')).toContain('scene 1 has 5 lines')
    expect(problems.join('\n')).toContain('a line of scene 2 is 200 characters')
    expect(storyboard.scenes.map(sceneSpeech).every((say) => say.length <= 400)).toBe(true)
  })

  it('lays the scenes on a clock as they were recorded, and by their words where none was', () => {
    const { storyboard } = board({
      core_hook: 'x',
      scenes: [{ shows: 'a', lines: [{ say: 'one' }, { say: 'two' }] }, scene('three'), scene('four')],
    }) // prettier-ignore
    expect(storyboard.scenes.map(sceneSpeech)).toEqual(['one. two.', 'three.', 'four.'])
    const plan = layFilm(storyboard, [{ seconds: 3, ends: [1.2, 3] }, null, { seconds: 0.5, ends: [0.5] }]) // prettier-ignore
    const [first, second, third] = plan.scenes
    expect(first!.start).toBe(0)
    expect(first!.lines.map((l) => [l.start, l.end])).toEqual([[0.35, 1.55], [1.55, 3.35]]) // prettier-ignore
    expect(second!.lines[0]!.start).toBeCloseTo(3.35 + 0.3, 2)
    expect(second!.lines[0]!.end - second!.lines[0]!.start).toBeCloseTo(spokenSeconds('three'), 2)
    expect(first!.end).toBe(second!.start)
    expect(second!.start).toBeCloseTo(second!.lines[0]!.start - 0.15, 2)
    expect(third!.lines[0]!.end - third!.lines[0]!.start).toBeCloseTo(0.5, 2)
    expect(plan.scenes.at(-1)!.end).toBe(plan.seconds)
    expect(plan.seconds).toBeCloseTo(third!.lines[0]!.end + 1.8, 2)
  })

  it('carries the length, the shape, the hook and the deck in a storyboard request', () => {
    const text = storyboardRequest(
      { slides: [{ slide: 1 }] },
      { seconds: 30, shape: 'portrait', focus: ' prices ', hook: 'Cheaper at home', canMakePictures: false },
    ) // prettier-ignore
    expect(text).toContain('about 30 seconds')
    expect(text).toContain('upright (9:16)')
    expect(text).toContain('Pictures cannot be made here')
    expect(text).toContain('written around: Cheaper at home')
    expect(text).toContain("in the user's words: prices")
    expect(text).toContain('"slide": 1')
  })

  const scriptAsk = (): FilmScriptAsk => {
    const { storyboard } = board({
      core_hook: 'Cheaper at home',
      scenes: [scene('one', { pictures: ['p1', 'p2'] }), scene('two'), scene('three')],
    })
    return {
      shape: 'portrait',
      storyboard,
      plan: layFilm(
        storyboard,
        [1, 1, 1].map((seconds) => ({ seconds, ends: [seconds] })),
      ),
      pictures: { p1: { width: 800, height: 600 } },
    }
  }

  it('gives the script its scenes on their own clocks, with the pictures that are there', () => {
    const text = filmRequest({ slides: [] }, scriptAsk())
    expect(text).toContain('1080 × 1920')
    expect(text).toContain('core hook: Cheaper at home')
    expect(text).toContain('"at": 0.35')
    expect(text).toContain('"at": 0.15')
    expect(text).toContain('"id": "p1"')
    expect(text).not.toContain('"id": "p2"')
  })

  it('sends the script back with what went wrong, or with the change asked for', () => {
    const ask = scriptAsk()
    const repair = filmRepair({}, ask, 'const film = 1', { error: 'x is not defined', problems: ['a'] }) // prettier-ignore
    expect(repair).toContain('```js\nconst film = 1\n```')
    expect(repair).toContain('x is not defined')
    expect(repair).toContain('- a')
    expect(filmRevision({}, ask, 'const film = 1', ' faster ')).toContain('in order: faster')
  })
})

describe('film kit', () => {
  // the kit is worker text; here it runs against a context that measures by character count
  const calls: string[] = []
  const moved = { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 }
  const ctx = new Proxy(
    {
      font: '',
      globalAlpha: 1,
      canvas: { width: 1920 },
      measureText: (s: string) => ({ width: s.length * 10 }),
      getTransform: () => moved,
    },
    {
      get: (target, key: string) =>
        key in target
          ? target[key as keyof typeof target]
          : (...args: unknown[]) => {
              calls.push(`${key}:${String(args[0])}`)
              return key.startsWith('create') ? { addColorStop: () => {} } : undefined
            },
      set: () => true,
    },
  )
  const lib = new Function(`${kitSource}; return { makeKit, makeMix, filmHz }`)() as {
    makeKit: (ctx: unknown, w: number, h: number, pictures: object) => Record<string, any>
    makeMix: (seconds: number) => Record<string, any>
    filmHz: (note: string | number) => number
  }
  const k = lib.makeKit(ctx, 1920, 1080, {})

  it('eases between its ends and counts to the figure', () => {
    expect(k.phase(1, 2, 4)).toBe(0)
    expect(k.ease(3, 2, 4)).toBeCloseTo(0.5)
    expect(k.settle(9, 2, 4)).toBe(1)
    expect(k.count(4, 0, 61.1, 2, 4, 1)).toBe('61.1')
    expect(k.color('#000000', '#ffffff', 0.5)).toBe('#808080')
  })

  it('breaks CJK anywhere and Latin between words', () => {
    expect(k.wrap('one two three', 20, 80)).toEqual(['one two', 'three'])
    expect(k.wrap('\u4e00\u4e8c\u4e09\u56db\u4e94', 20, 30)).toEqual([
      '\u4e00\u4e8c\u4e09',
      '\u56db\u4e94',
    ])
  })

  it('draws a line only while it is visible and records where it sits', () => {
    calls.length = 0
    expect(k.say(0.5, 'gone', 960, 500, { start: 1 })).toBeNull()
    const audit = k._audit(true)
    const box = k.say(3, 'here', 960, 500, { start: 1, size: 50 })
    expect(box.x).toBe(940)
    expect(audit).toEqual([expect.objectContaining({ text: 'here', x: 940, w: 40 })])
    expect(calls).toContain('fillText:here')
  })

  it('lands with an overshoot and kicks on a beat', () => {
    expect(k.spring(1, 2, 4)).toBe(0)
    expect(k.spring(4, 2, 4)).toBe(1)
    expect(Math.max(...[2.5, 2.8, 3, 3.2].map((t) => k.spring(t, 2, 4)))).toBeGreaterThan(1)
    expect(k.pulse(1, 1)).toBe(1)
    expect(k.pulse(1.2, 1, 0.4)).toBeCloseTo(0.25)
    expect(k.pulse(0.9, 1)).toBe(0)
  })

  it('a line typed word by word is read once all of it has arrived', () => {
    const audit = k._audit(true)
    expect(k.type(0.5, 'one two', 100, 500, { start: 1, align: 'left' })).toBeNull()
    k.type(1.05, 'one two', 100, 500, { start: 1, align: 'left' })
    expect(audit).toEqual([])
    k.type(2, 'one two', 100, 500, { start: 1, align: 'left', size: 50 })
    expect(audit).toEqual([expect.objectContaining({ text: 'one two', x: 100, w: 70 })])
  })

  it('keeps its text area above the caption band, and the caption out of the layout check', () => {
    for (const [w, h] of [
      [1920, 1080],
      [1080, 1920],
    ] as const) {
      const kit = lib.makeKit(ctx, w, h, {})
      const band = captionBand({ width: w, height: h })
      expect(kit.safe.y + kit.safe.h).toBe(band.y)
      expect(kit.safe.x + kit.safe.w).toBeLessThan(w)
      const audit = kit._audit(true)
      kit._caption('A spoken line', 'spoken', '#ff6a2b')
      expect(audit).toEqual([])
    }
  })

  it('crosses a line out from its start, and draws vapour the same for the same t', () => {
    const audit = k._audit(true)
    calls.length = 0
    k.strike(0.2, 'Old price', 960, 500, { start: 1 })
    expect(calls.filter((c) => c.startsWith('lineTo'))).toEqual([])
    k.strike(2, 'Old price', 960, 500, { start: 1 })
    expect(calls.filter((c) => c.startsWith('lineTo'))).toHaveLength(1)
    expect(audit.map((a: { text: string }) => a.text)).toEqual(['Old price', 'Old price'])
    const drawn = (): string[] => {
      calls.length = 0
      k.steam(1.5, 400, 300, 200, 400)
      return calls.filter((c) => c.startsWith('fillRect'))
    }
    expect(drawn()).toEqual(drawn())
    expect(drawn()).toHaveLength(16)
  })

  it('text a mask draws lies over the rest and is not set against it', () => {
    const audit = k._audit(true)
    k.text('Under', 960, 500)
    k.mask({ circle: [960, 540, 400] }, () => k.text('Over it', 960, 500))
    expect(audit.map((a: { layer: number }) => a.layer)).toEqual([0, 1])
    expect(frameFaults(audit, WIDE)).toEqual([])
    expect(
      frameFaults(
        audit.map((a: object) => ({ ...a, layer: 0 })),
        WIDE,
      ),
    ).toHaveLength(1)
  })

  it('what a camera move pushes past the edge is cropped, not off the frame', () => {
    const audit = k._audit(true)
    const draw = (): void => {
      moved.e = 1700
      k.text('Half out', 180, 500, { align: 'left', size: 50 })
      k.text('All out', 400, 700, { align: 'left' })
      moved.e = 0
    }
    k.camera({ zoom: 1.4 }, draw)
    expect(audit).toEqual([expect.objectContaining({ text: 'Half out', x: 1880, w: 40 })])
    expect(frameFaults(audit, WIDE)).toEqual([])
    draw()
    expect(frameFaults(audit.slice(1), WIDE)).toHaveLength(2)
  })

  it('a line rolling into its slot is read where it comes to rest', () => {
    const audit = k._audit(true)
    k.rolling(1.1, [[0, 'old'], [1, 'new']], 960, 500, { size: 50 }) // prettier-ignore
    expect(audit).toEqual([expect.objectContaining({ text: 'new', x: 945, w: 30 })])
  })

  it('lays a drum pattern on the beats and sounds a transition', () => {
    const mix = lib.makeMix(3)
    mix.beat(120, 0, 2)
    const at = (seconds: number): number => Math.abs(mix.L[Math.round(seconds * 48000) + 200])
    expect(at(0)).toBeGreaterThan(0.2)
    expect(at(0.5)).toBeGreaterThan(0.01)
    expect(at(2.6)).toBe(0)
    mix.whoosh(2.2, 0.5)
    mix.hit(2.4)
    expect(mix.L.some(Number.isNaN) || mix.R.some(Number.isNaN)).toBe(false)
    expect(at(2.6)).toBeGreaterThan(0)
  })

  it('names notes and writes sound into both channels', () => {
    expect(lib.filmHz('A4')).toBe(440)
    expect(lib.filmHz('A3')).toBe(220)
    const m = lib.makeMix(2)
    m.tone('A3', 0.5, { pan: -1 })
    m.pad(['A2', 'E3'], 0, 2)
    expect(m.L).toHaveLength(96000)
    expect(m.L.slice(24000, 30000).some((v: number) => Math.abs(v) > 0.1)).toBe(true)
    expect(m.R.some((v: number) => v !== 0)).toBe(true)
  })
})

describe('film brief', () => {
  const image = (w: number, h: number) =>
    ({ naturalWidth: w, naturalHeight: h }) as HTMLImageElement
  const text = (s: string, extra: object = {}) => ({
    type: 'text',
    text: { lines: [{ runs: [{ text: s, fontSizePx: 48, color: '112233' }] }] },
    ...extra,
  })
  const slide = (nodes: unknown[], extra: object = {}): RenderSlide =>
    ({ scale: 2, background: { kind: 'solid', color: 'FFFFFF' }, nodes, ...extra }) as RenderSlide

  it('gives each picture one id, and leaves out small, withheld and hidden ones', () => {
    const images = new Map([
      ['big', image(1600, 900)],
      ['icon', image(64, 64)],
      ['secret', image(1600, 900)],
    ])
    const { brief, pictures } = filmBrief(
      [
        slide([
          text('Hello'),
          text('Page 3', { decoration: true }),
          { type: 'picture', dataUrl: 'big' },
          { type: 'picture', dataUrl: 'icon' },
          { type: 'picture', dataUrl: 'secret', redact: 'r1' },
        ]),
        slide([{ type: 'picture', dataUrl: 'big' }], { hidden: true }),
        slide([{ type: 'group', children: [{ type: 'picture', dataUrl: 'big' }] }]),
      ],
      images,
    )
    expect([...pictures]).toEqual([['p1', { url: 'big', img: images.get('big') }]])
    expect(brief.slides).toHaveLength(2)
    expect(brief.slides[0]).toEqual({
      slide: 1,
      background: '#FFFFFF',
      elements: [
        { text: 'Hello', size: 24, color: '#112233' },
        { picture: 'p1', width: 1600, height: 900 },
      ],
    })
    expect(brief.slides[1]!.elements).toEqual([{ picture: 'p1', width: 1600, height: 900 }])
  })

  it('keeps the ids of a film being changed when the deck has moved on', () => {
    const images = new Map([
      ['first', image(1600, 900)],
      ['second', image(1200, 800)],
      ['new', image(800, 800)],
    ])
    const pic = (dataUrl: string): object => ({ type: 'picture', dataUrl })
    const before = filmBrief([slide([pic('first'), pic('second')])], images)
    const after = filmBrief([slide([pic('new'), pic('second')])], images, before.pictures)
    expect(after.brief.slides[0]!.elements).toEqual([
      { picture: 'p3', width: 800, height: 800 },
      { picture: 'p2', width: 1200, height: 800 },
    ])
    expect(after.pictures.get('p1')).toEqual({ url: 'first', img: images.get('first') })
  })
})
