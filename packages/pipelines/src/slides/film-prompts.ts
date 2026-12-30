/**
 * The short film requests as the text a model is sent, and what comes back read into shape.
 * A film is made in two answers: a storyboard (the core hook, then scenes of spoken lines)
 * that the voice is recorded from, and a script that draws each scene to the recorded timing.
 *
 * Free of the pptx engine: the renderer imports this file on its own.
 */
import filmStoryboardMd from './prompts/film-storyboard.md?raw'
import filmMd from './prompts/film.md?raw'

export const FILM_SECONDS = [20, 30, 40] as const

export const FILM_STORYBOARD_PROMPT = filmStoryboardMd.trimEnd()
export const FILM_PROMPT = filmMd.trimEnd()

export type FilmShape = 'portrait' | 'landscape'

export const FILM_SIZE: Record<FilmShape, { width: number; height: number }> = {
  portrait: { width: 1080, height: 1920 },
  landscape: { width: 1920, height: 1080 },
}

export interface FilmRequest {
  seconds: number
  shape: FilmShape
  /** What to bring out, in the user's words */
  focus: string
  /** The questions the user answered about the film, one a line (videoAnswers) */
  answers?: string
  /** The core hook the deck was written around, when it was written here */
  hook?: string
  /** Whether a picture the deck lacks can be made */
  canMakePictures: boolean
}

export type FilmFrame = 'tall' | 'wide' | 'square'

/** A picture the storyboard asks to have made. */
export interface FilmPictureAsk {
  id: string
  prompt: string
  /** The picture whose subject it has to match: a deck picture or an earlier made one */
  like?: string
  cutout: boolean
  frame: FilmFrame
}

export interface StoryboardLine {
  say: string
  mark?: string
}

export interface StoryboardScene {
  shows: string
  /** Ids of deck pictures (p…) and made ones (g…) */
  pictures: string[]
  lines: StoryboardLine[]
}

export interface FilmStoryboard {
  core_hook: string
  language: string
  accent: string
  scenes: StoryboardScene[]
  make: FilmPictureAsk[]
}

const MIN_SCENES = 3
const MAX_SCENES = 20
const MAX_LINES = 48
// a scene is recorded as one text, and a voice is asked for no more than a short passage
export const FILM_SCENE_LINES = 4
export const FILM_LINE_CHARS = 90
const MAX_SCENE_PICTURES = 2
const MAX_MADE_PICTURES = 10
const MAX_HOOK_CHARS = 240
const DEFAULT_ACCENT = '#ff6a2b'

const one = (v: unknown): string => (typeof v === 'string' ? v.replace(/\s+/g, ' ').trim() : '')

const FRAME_OF: Record<FilmShape, FilmFrame> = { portrait: 'tall', landscape: 'wide' }

/**
 * The storyboard in a reply. Throws when it is not one at all; what can be read around is
 * listed in `problems` for the model to put right.
 */
export function storyboardOf(
  reply: unknown,
  opts: {
    deckPictures: readonly string[]
    canMakePictures: boolean
    shape: FilmShape
    /** The pictures already made for the film being changed: a scene may name them */
    made?: readonly FilmPictureAsk[]
  },
): { storyboard: FilmStoryboard; problems: string[] } {
  const root = (reply && typeof reply === 'object' ? reply : {}) as Record<string, unknown>
  if (!Array.isArray(root.scenes) || !root.scenes.length)
    throw new Error('the "scenes" array is missing or empty')
  const problems: string[] = []
  const hook = one(root.core_hook)
  if (!hook)
    problems.push(
      '"core_hook" is missing: the one idea the film should leave with its viewer, in one short sentence',
    )
  else if (hook.length > MAX_HOOK_CHARS)
    problems.push(`"core_hook" is ${hook.length} characters: it is one short sentence`)
  const deck = new Set(opts.deckPictures)
  const make: FilmPictureAsk[] = [...(opts.made ?? [])]
  const madeBy = new Map(make.map((m) => [m.prompt, m.id]))
  const scenes = root.scenes.slice(0, MAX_SCENES).flatMap((raw, i): StoryboardScene[] => {
    const item = (raw && typeof raw === 'object' ? raw : {}) as Record<string, unknown>
    const lines = (Array.isArray(item.lines) ? item.lines : []).flatMap((l): StoryboardLine[] => {
      const line = (l && typeof l === 'object' ? l : { say: l }) as Record<string, unknown>
      const whole = one(line.say)
      if (!whole) return []
      if (whole.length > FILM_LINE_CHARS)
        problems.push(
          `a line of scene ${i + 1} is ${whole.length} characters: a line is one short breath, split it`,
        )
      const say = whole.slice(0, FILM_LINE_CHARS)
      const mark = one(line.mark)
      return [{ say, ...(mark && say.includes(mark) ? { mark } : {}) }]
    })
    if (lines.length > FILM_SCENE_LINES)
      problems.push(
        `scene ${i + 1} has ${lines.length} lines: give a scene at most ${FILM_SCENE_LINES}, and the rest a scene of their own`,
      )
    lines.length = Math.min(lines.length, FILM_SCENE_LINES)
    if (!lines.length) {
      problems.push(`scene ${i + 1} has no spoken line`)
      return []
    }
    const pictures: string[] = []
    for (const entry of Array.isArray(item.pictures) ? item.pictures : []) {
      if (pictures.length >= MAX_SCENE_PICTURES) break
      if (typeof entry === 'string') {
        const id = entry.trim()
        if (deck.has(id) || make.some((m) => m.id === id)) pictures.push(id)
        else problems.push(`scene ${i + 1} names picture "${id}", which is not one of the deck's`)
        continue
      }
      const ask = (entry && typeof entry === 'object' ? entry : {}) as Record<string, unknown>
      const prompt = one(ask.prompt)
      if (!prompt) continue
      if (!opts.canMakePictures) {
        problems.push(
          `scene ${i + 1} asks for a picture to be made, and none can be here: use the deck's pictures or draw the scene`,
        )
        continue
      }
      const known = madeBy.get(prompt)
      if (known) {
        pictures.push(known)
        continue
      }
      if (make.length >= MAX_MADE_PICTURES) {
        problems.push(
          `more than ${MAX_MADE_PICTURES} pictures are asked for: show a made picture again by its id`,
        )
        continue
      }
      const like = one(ask.like)
      const frame = one(ask.frame)
      // the film being changed may have kept g1 and g3: a new picture takes a number none has
      let n = make.length + 1
      while (make.some((m) => m.id === `g${n}`)) n++
      const made: FilmPictureAsk = {
        id: `g${n}`,
        prompt,
        ...(like && (deck.has(like) || make.some((m) => m.id === like)) ? { like } : {}),
        cutout: ask.cutout === true,
        frame:
          frame === 'tall' || frame === 'wide' || frame === 'square' ? frame : FRAME_OF[opts.shape],
      }
      make.push(made)
      madeBy.set(prompt, made.id)
      pictures.push(made.id)
    }
    return [{ shows: one(item.shows), pictures, lines }]
  })
  if (scenes.length < MIN_SCENES)
    problems.push(
      `the film has ${scenes.length} scenes with lines: it needs at least ${MIN_SCENES}`,
    )
  const spoken = scenes.reduce((n, s) => n + s.lines.length, 0)
  if (spoken > MAX_LINES) problems.push(`the film has ${spoken} lines: keep it under ${MAX_LINES}`)
  const accent = one(root.accent)
  const shown = new Set(scenes.flatMap((s) => s.pictures))
  const needed = (id: string): boolean =>
    shown.has(id) || make.some((m) => m.like === id && needed(m.id))
  return {
    storyboard: {
      core_hook: hook,
      language: one(root.language).slice(0, 2).toLowerCase(),
      accent: /^#[0-9a-f]{6}$/i.test(accent) ? accent : DEFAULT_ACCENT,
      scenes,
      make: make.filter((m) => needed(m.id)),
    },
    problems,
  }
}

const CJK = /[\u3040-\u30ff\u3400-\u9fff\uac00-\ud7af]/
const CJK_ALL = new RegExp(CJK, 'g')

/** How long a line takes to say at a natural pace, where no recording says. */
export function spokenSeconds(say: string): number {
  const cjk = say.match(CJK_ALL)?.length ?? 0
  const words = say.replace(CJK_ALL, ' ').match(/[\p{L}\p{N}]+/gu)?.length ?? 0
  const pauses = say.match(/[\u3001\u3002\uff0c\uff01\uff1f\uff1b\uff1a,.!?;:]/g)?.length ?? 0
  return Math.max(0.8, cjk * 0.23 + words * 0.38 + pauses * 0.18)
}

const ENDS = /[\u3002\uff01\uff1f\u2026.!?]$/

/**
 * A scene's lines as the one text its voice is asked to say: lines spoken together keep one
 * pace and one level, and a full stop after each gives the pause the lines are told apart by.
 */
export function sceneSpeech(scene: StoryboardScene): string {
  return scene.lines
    .map(({ say }) => (ENDS.test(say) ? say : `${say}${CJK.test(say) ? '\u3002' : '.'}`))
    .join(scene.lines.some(({ say }) => CJK.test(say)) ? '' : ' ')
}

/** How long the lines of a storyboard take in all, pauses between them included. */
export function storyboardSeconds(storyboard: FilmStoryboard): number {
  return layFilm(
    storyboard,
    storyboard.scenes.map(() => null),
  ).seconds
}

export interface FilmPlanLine extends StoryboardLine {
  start: number
  end: number
}

export interface FilmPlanScene {
  start: number
  end: number
  shows: string
  pictures: string[]
  lines: FilmPlanLine[]
}

/** The film on its clock: where each scene and each spoken line starts and ends, in seconds. */
export interface FilmPlan {
  seconds: number
  accent: string
  scenes: FilmPlanScene[]
}

/** A scene as its voice said it: how long, and when each of its lines ends, in seconds. */
export interface SceneSpoken {
  seconds: number
  ends: number[]
}

const LEAD = 0.35
// between two lines that were not recorded; recorded lines carry the voice's own pause
const LINE_GAP = 0.16
const SCENE_GAP = 0.3
const SCENE_AHEAD = 0.15
const TAIL = 1.8

const round = (v: number): number => Math.round(v * 100) / 100

/**
 * Lays the storyboard on a clock. `spoken` is each scene as recorded, in film order; a scene
 * with none gets the time its lines take to say.
 */
export function layFilm(
  storyboard: FilmStoryboard,
  spoken: ReadonlyArray<SceneSpoken | null>,
): FilmPlan {
  let at = LEAD
  const scenes = storyboard.scenes.map((scene, i): FilmPlanScene => {
    if (i) at += SCENE_GAP
    const said = spoken[i]
    const from = at
    const lines = scene.lines.map((line, j): FilmPlanLine => {
      const start = said ? from + (j ? said.ends[j - 1]! : 0) : at + (j ? LINE_GAP : 0)
      at = said ? from + said.ends[j]! : start + spokenSeconds(line.say)
      return { ...line, start: round(start), end: round(at) }
    })
    return { start: 0, end: 0, shows: scene.shows, pictures: scene.pictures, lines }
  })
  const seconds = round(at + TAIL)
  scenes.forEach((scene, i) => {
    scene.start = i ? round(scene.lines[0]!.start - SCENE_AHEAD) : 0
    if (i) scenes[i - 1]!.end = scene.start
  })
  scenes[scenes.length - 1]!.end = seconds
  return { seconds, accent: storyboard.accent, scenes }
}

const fenced = (script: string): string => `\`\`\`js\n${script.trim()}\n\`\`\``

const deckPart = (brief: unknown): string => `The deck:\n\n${JSON.stringify(brief, null, 1)}`

const COMPLETE = 'Answer with the complete script only, in one ```js code block.'
const WHOLE_STORYBOARD = 'Answer with the complete storyboard as one JSON object only.'

const SHAPE_PLAN: Record<FilmShape, string> = {
  portrait: 'The film is upright (9:16), watched on a phone in a feed.',
  landscape: 'The film is wide (16:9).',
}

function storyboardTerms(req: FilmRequest): string[] {
  const cjk = Math.round(req.seconds * 4)
  const words = Math.round(req.seconds * 2.3)
  return [
    `Length: about ${req.seconds} seconds, so about ${cjk} CJK characters or ${words} words spoken in all.`,
    SHAPE_PLAN[req.shape],
    req.canMakePictures
      ? 'Pictures can be made here.'
      : 'Pictures cannot be made here: a scene uses the deck’s own pictures or is drawn as graphics.',
    req.hook?.trim() ? `The core hook the deck was written around: ${req.hook.trim()}` : '',
    req.answers?.trim() ? `What the user answered about the film:\n${req.answers.trim()}` : '',
    req.focus.trim() ? `What to bring out, in the user's words: ${req.focus.trim()}` : '',
  ]
}

export function storyboardRequest(brief: unknown, req: FilmRequest): string {
  return [...storyboardTerms(req), deckPart(brief)].filter(Boolean).join('\n\n')
}

const storyboardJson = (s: FilmStoryboard): string =>
  JSON.stringify(
    {
      core_hook: s.core_hook,
      language: s.language,
      accent: s.accent,
      scenes: s.scenes.map((scene) => ({
        shows: scene.shows,
        pictures: scene.pictures,
        lines: scene.lines,
      })),
      ...(s.make.length ? { made_pictures: s.make } : {}),
    },
    null,
    1,
  )

/** The storyboard came back with faults: the same film, put right. */
export function storyboardRepair(
  brief: unknown,
  req: FilmRequest,
  reply: string,
  problems: string[],
): string {
  return [
    ...storyboardTerms(req),
    deckPart(brief),
    `The storyboard written for it:\n\n${reply.trim()}`,
    `It has these faults:\n\n${problems.map((p) => `- ${p}`).join('\n')}`,
    `Fix these and change nothing else. ${WHOLE_STORYBOARD}`,
  ]
    .filter(Boolean)
    .join('\n\n')
}

/** The storyboard as it is, changed the way the user asks. */
export function storyboardRevision(
  brief: unknown,
  req: FilmRequest,
  storyboard: FilmStoryboard,
  change: string,
): string {
  return [
    ...storyboardTerms(req),
    deckPart(brief),
    `The storyboard of the film as it is ("made_pictures" are the pictures already made for it; a scene shows one by its id):\n\n${storyboardJson(storyboard)}`,
    `The user asks for this change to the film: ${change.trim()}`,
    `Where the change is about what is said, shown or how long it runs, change the storyboard; where it is only about how the picture is drawn, leave every line and scene as it is. Keep the wording of every line the change does not touch, letter for letter. ${WHOLE_STORYBOARD}`,
  ]
    .filter(Boolean)
    .join('\n\n')
}

const SHAPE_DRAW: Record<FilmShape, string> = {
  portrait:
    'The frame is 1080 × 1920, upright, watched on a phone in a feed. Headlines are size 84–160, statements 48–64, labels and figures 34–44, nothing under 30. A headline line holds about 9 CJK characters or 16 Latin characters at size 110: break a longer one into lines.',
  landscape:
    'The frame is 1920 × 1080, wide. Headlines are size 72–120, statements 44–64, labels and figures 34–44, nothing under 30. A headline line holds about 14 CJK characters or 30 Latin characters.',
}

export interface FilmPictureInfo {
  width: number
  height: number
  cutout?: boolean
  /** What a made picture was asked to show */
  prompt?: string
}

function scriptTerms(
  shape: FilmShape,
  storyboard: FilmStoryboard,
  plan: FilmPlan,
  pictures: Readonly<Record<string, FilmPictureInfo>>,
): string[] {
  const scenes = plan.scenes.map((scene, i) => ({
    scene: i + 1,
    length: round(scene.end - scene.start),
    shows: scene.shows,
    pictures: scene.pictures.flatMap((id) => (pictures[id] ? [{ id, ...pictures[id] }] : [])),
    lines: scene.lines.map((line) => ({
      at: round(line.start - scene.start),
      end: round(line.end - scene.start),
      say: line.say,
    })),
  }))
  return [
    SHAPE_DRAW[shape],
    `The film's core hook: ${storyboard.core_hook}`,
    `The accent colour of the captions: ${plan.accent}`,
    `The scenes, as recorded (times in seconds from the start of each scene):\n\n${JSON.stringify(scenes, null, 1)}`,
  ]
}

export interface FilmScriptAsk {
  shape: FilmShape
  storyboard: FilmStoryboard
  plan: FilmPlan
  pictures: Readonly<Record<string, FilmPictureInfo>>
}

export function filmRequest(brief: unknown, ask: FilmScriptAsk): string {
  return [...scriptTerms(ask.shape, ask.storyboard, ask.plan, ask.pictures), deckPart(brief)].join(
    '\n\n',
  )
}

/** The script failed or its frames have faults: the same film, corrected. */
export function filmRepair(
  brief: unknown,
  ask: FilmScriptAsk,
  script: string,
  faults: { error?: string; problems?: string[] },
): string {
  return [
    ...scriptTerms(ask.shape, ask.storyboard, ask.plan, ask.pictures),
    deckPart(brief),
    `The film script written for it:\n\n${fenced(script)}`,
    faults.error ? `The script failed when it ran:\n\n${faults.error}` : '',
    faults.problems?.length
      ? `Checking its frames found these layout faults:\n\n${faults.problems.map((p) => `- ${p}`).join('\n')}`
      : '',
    `Fix these and change nothing else. ${COMPLETE}`,
  ]
    .filter(Boolean)
    .join('\n\n')
}

/** The film as it is, changed the way the user asks; its scenes may have been re-recorded. */
export function filmRevision(
  brief: unknown,
  ask: FilmScriptAsk,
  script: string,
  change: string,
): string {
  return [
    ...scriptTerms(ask.shape, ask.storyboard, ask.plan, ask.pictures),
    deckPart(brief),
    `The film script as it was, written for the scenes before the change:\n\n${fenced(script)}`,
    `Change the film as the user asks, keeping what they do not mention; the script has one function for each scene above, in order: ${change.trim()}`,
    COMPLETE,
  ].join('\n\n')
}

/** The script in a reply that may wrap it in a code fence or a sentence. */
export function filmScriptOf(reply: string): string {
  const fences = [...reply.matchAll(/```(?:js|javascript)?[ \t]*\n([\s\S]*?)```/g)]
  const longest = fences.map((m) => m[1]!).sort((a, b) => b.length - a.length)[0]
  return (longest ?? reply).trim()
}
