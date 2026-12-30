/**
 * Making a short film from a deck's content. The film starts from its core hook: a storyboard
 * of scenes and spoken lines is written around it, the lines are recorded and the pictures the
 * deck lacks are made, and a script then draws each scene to the recorded timing. The script
 * is run where it can only draw and is sent back with what the run found wrong.
 *
 * Free of the app: what asks the model, speaks and makes pictures is handed in as a studio.
 */
import {
  FILM_LINE_CHARS,
  FILM_PROMPT,
  FILM_SCENE_LINES,
  FILM_SIZE,
  FILM_STORYBOARD_PROMPT,
  filmRepair,
  filmRequest,
  filmRevision,
  filmScriptOf,
  layFilm,
  sceneSpeech,
  storyboardOf,
  storyboardRepair,
  storyboardRequest,
  storyboardRevision,
  type FilmPictureAsk,
  type FilmPictureInfo,
  type FilmPlan,
  type FilmRequest,
  type FilmScriptAsk,
  type FilmShape,
  type FilmStoryboard,
  type StoryboardLine,
} from '@genoffice/pipelines/slides/film-prompts'
import { replyJson } from '../narration/llm'
import { filmFaults } from './audit'
import { FILM_AUDIO_RATE } from './loudness'
import { filmPictures, type FilmPicture } from './pictures'
import { FilmRunner } from './runner'
import { decodeSpeech, lineEnds, speechPace, voiceTrack } from './voice'

type Samples = Float32Array<ArrayBuffer>

export interface FilmVoice {
  /** '' is the voice service's own */
  voice: string
  speed: number
}

export interface Film {
  shape: FilmShape
  storyboard: FilmStoryboard
  plan: FilmPlan
  script: string
  seconds: number
  /** The pictures the script names, the deck's and the made ones, as they were when it was written */
  pictures: Map<string, FilmPicture>
  /** The voice the lines were recorded in */
  speaker: FilmVoice
  /** The spoken lines on the film's clock; null when none could be recorded */
  voice: Samples | null
  /** Recorded scenes and made pictures, kept so a change to the film redoes only what changed */
  kept: FilmKept
}

export interface FilmKept {
  lines: Map<string, Samples>
  made: Map<string, FilmPicture>
}

export type FilmStage = 'plan' | 'produce' | 'write' | 'check' | 'fix'

export interface FilmAsk extends Omit<FilmRequest, 'canMakePictures'> {
  voice: FilmVoice
}

/** What the app does for a film beyond asking the model: speech and pictures. */
export interface FilmStudio {
  ask(system: string, user: string, room: number): Promise<string>
  /** Each text spoken, one recording each; null where one could not be recorded */
  speak(lines: string[], language: string, voice: FilmVoice): Promise<(Uint8Array | null)[]>
  canMakePictures: boolean
  /** A picture made to the ask; `like` is the picture it has to match */
  picture(ask: FilmPictureAsk, like: FilmPicture | undefined): Promise<FilmPicture | null>
}

const REPAIRS = 2
// a script is long, and a model that thinks first spends several times its length before writing
const MIN_OUTPUT_TOKENS = 64_000
const MAX_SECONDS = 120
const PICTURES_AT_ONCE = 3

interface Run {
  ok: boolean
  error?: string
  problems?: string[]
}

async function tryScript(
  film: { script: string; plan: FilmPlan; shape: FilmShape },
  pictures: () => Promise<Record<string, ImageBitmap>>,
  signal: AbortSignal,
): Promise<Run> {
  let runner: FilmRunner | undefined
  try {
    runner = await FilmRunner.open(
      { script: film.script, plan: film.plan, size: FILM_SIZE[film.shape] },
      await pictures(),
      0.25,
    )
    const problems = await filmFaults(runner, signal)
    // a soundtrack that throws would only show at the first play or export
    await runner.sound()
    return { ok: true, problems }
  } catch (e) {
    if (signal.aborted) throw e
    return { ok: false, error: e instanceof Error ? e.message : String(e) }
  } finally {
    runner?.close()
  }
}

async function writeStoryboard(
  studio: FilmStudio,
  brief: unknown,
  req: FilmRequest,
  first: string,
  deckPictures: string[],
  made?: readonly FilmPictureAsk[],
): Promise<FilmStoryboard> {
  const read = (reply: string): ReturnType<typeof storyboardOf> =>
    storyboardOf(replyJson(reply), {
      deckPictures,
      canMakePictures: req.canMakePictures,
      shape: req.shape,
      ...(made ? { made } : {}),
    })
  let reply = await studio.ask(FILM_STORYBOARD_PROMPT, first, 0)
  let got: ReturnType<typeof storyboardOf> | null = null
  let problems: string[]
  try {
    got = read(reply)
    problems = got.problems
  } catch (e) {
    problems = [e instanceof Error ? e.message : String(e)]
  }
  if (problems.length) {
    reply = await studio.ask(
      FILM_STORYBOARD_PROMPT,
      storyboardRepair(brief, req, reply, problems),
      0,
    )
    // a repair that came back worse does not replace a draft a film can be made from
    const usable = (g: typeof got): boolean =>
      !!g?.storyboard.core_hook && g.storyboard.scenes.length > 0
    try {
      const repaired = read(reply)
      if (usable(repaired) || !usable(got)) got = repaired
    } catch (e) {
      if (!got) throw e
    }
  }
  if (!got?.storyboard.core_hook || got.storyboard.scenes.length < 1)
    throw new Error(problems[0] ?? 'the storyboard has no core hook')
  return got.storyboard
}

const lineKey = (say: string, language: string, voice: FilmVoice): string =>
  JSON.stringify([say, language, voice.voice, voice.speed])
const madeKey = (ask: FilmPictureAsk): string =>
  JSON.stringify([ask.prompt, ask.like ?? '', ask.cutout, ask.frame])

// a scene said this much faster or slower than the film's middle pace is said again
const PACE_TOLERANCE = 0.1
const SPEED_RANGE = [0.7, 1.4] as const

/**
 * Each scene's lines spoken as one recording; null where a scene could not be recorded. A voice
 * picks its own pace for each text, so a scene far from the others' pace is recorded once more
 * at the speed that brings it to theirs.
 */
async function recordScenes(
  studio: FilmStudio,
  storyboard: FilmStoryboard,
  voice: FilmVoice,
  kept: FilmKept,
): Promise<(Samples | null)[]> {
  const says = storyboard.scenes.map(sceneSpeech)
  const key = (say: string): string => lineKey(say, storyboard.language, voice)
  const record = async (texts: string[], as: FilmVoice): Promise<(Samples | null)[]> => {
    const spoken = await studio.speak(texts, storyboard.language, as)
    return Promise.all(texts.map(async (_, i) => (spoken[i] ? decodeSpeech(spoken[i]) : null)))
  }
  const todo = [...new Set(says.filter((say) => !kept.lines.has(key(say))))]
  if (todo.length) {
    const first = await record(todo, voice)
    const paces = first.map((clip, i) => (clip ? speechPace(clip, todo[i]!) : null))
    const all = [
      ...paces.filter((p) => p !== null),
      ...says
        .filter((say) => !todo.includes(say))
        .map((say) => speechPace(kept.lines.get(key(say))!, say)),
    ].sort((a, b) => a - b)
    const middle = all[Math.floor(all.length / 2)] ?? 1
    await Promise.all(
      todo.map(async (say, i) => {
        let clip = first[i]
        const off = (paces[i] ?? middle) / middle
        if (clip && Math.abs(off - 1) > PACE_TOLERANCE) {
          const speed = Math.min(SPEED_RANGE[1], Math.max(SPEED_RANGE[0], voice.speed * off))
          const [again] = await record([say], { ...voice, speed }).catch(() => [null])
          if (again && Math.abs(speechPace(again, say) / middle - 1) < Math.abs(off - 1))
            clip = again
        }
        if (clip) kept.lines.set(key(say), clip)
      }),
    )
  }
  return says.map((say) => kept.lines.get(key(say)) ?? null)
}

/** Makes the pictures the storyboard asks for; one that fails is one the film goes without. */
async function makePictures(
  studio: FilmStudio,
  storyboard: FilmStoryboard,
  pictures: Map<string, FilmPicture>,
  kept: FilmKept,
): Promise<void> {
  const waiting = [...storyboard.make]
  const make = async (ask: FilmPictureAsk): Promise<void> => {
    const key = madeKey(ask)
    const made =
      kept.made.get(key) ??
      (await studio.picture(ask, ask.like ? pictures.get(ask.like) : undefined).catch(() => null))
    if (!made) return
    kept.made.set(key, made)
    pictures.set(ask.id, made)
  }
  // a picture waits for the one it has to match, so pictures are made in rounds
  while (waiting.length) {
    const ready = waiting.filter((a) => !a.like || !waiting.some((w) => w.id === a.like))
    const round = (ready.length ? ready : waiting).slice(0, PICTURES_AT_ONCE)
    await Promise.all(round.map(make))
    for (const ask of round) waiting.splice(waiting.indexOf(ask), 1)
  }
}

/** How a film is changed: its lines as edited by hand, a change in the user's words, or both. */
export interface FilmRevise {
  film: Film
  /** Each scene's lines as they now read; a scene left without a line is dropped */
  lines?: StoryboardLine[][]
  change?: string
}

// what the script is told when the lines it was drawn to no longer match scene for scene
const LINES_CHANGED =
  'The spoken lines were edited by hand: some scenes have more or fewer lines than before, or are gone. Draw every scene to the lines it has now, and leave the scenes whose lines did not change as they are.'

/** The film's storyboard with its lines as edited by hand. */
export function relined(storyboard: FilmStoryboard, lines: StoryboardLine[][]): FilmStoryboard {
  const scenes = storyboard.scenes.flatMap((scene, i) => {
    const now = (lines[i] ?? [])
      .map(({ say, mark }) => {
        const text = say.replace(/\s+/g, ' ').trim().slice(0, FILM_LINE_CHARS)
        const word = mark?.trim()
        return { say: text, ...(word && text.includes(word) ? { mark: word } : {}) }
      })
      .filter((l) => l.say)
      .slice(0, FILM_SCENE_LINES)
    return now.length ? [{ ...scene, lines: now }] : []
  })
  if (!scenes.length) throw new Error('the film has no spoken line left')
  return { ...storyboard, scenes }
}

const sameCounts = (a: FilmStoryboard, b: FilmStoryboard): boolean =>
  a.scenes.length === b.scenes.length &&
  a.scenes.every((s, i) => s.lines.length === b.scenes[i]!.lines.length)

/**
 * A new film, or the given one changed. Lines edited by hand are taken as they are: only the
 * scenes that changed are recorded again, and the script is kept while every scene still has
 * the lines it was drawn to. Resolves with the last script that runs, even with layout faults
 * left; rejects when none does.
 */
export async function makeFilm(
  input: {
    brief: unknown
    /** The deck's pictures by id */
    pictures: Map<string, FilmPicture>
    ask: FilmAsk
    revise?: FilmRevise
  },
  studio: FilmStudio,
  onStage: (stage: FilmStage) => void,
  signal: AbortSignal,
): Promise<Film> {
  const { brief, ask } = input
  const req: FilmRequest = { ...ask, canMakePictures: studio.canMakePictures }
  const kept: FilmKept = input.revise?.film.kept ?? { lines: new Map(), made: new Map() }
  const pictures = new Map(input.pictures)
  const halt = (): void => {
    if (signal.aborted) throw new Error('aborted')
  }

  const revise = input.revise
  const edited = revise?.lines ? relined(revise.film.storyboard, revise.lines) : null
  const change = revise?.change?.trim() ?? ''
  let storyboard: FilmStoryboard
  if (edited && !change) storyboard = edited
  else {
    onStage('plan')
    storyboard = await writeStoryboard(
      studio,
      brief,
      req,
      revise
        ? storyboardRevision(brief, req, edited ?? revise.film.storyboard, change)
        : storyboardRequest(brief, req),
      [...input.pictures.keys()],
      revise?.film.storyboard.make,
    )
    halt()
  }
  // a script drawn to these very scenes and line counts still fits: only its clock moved
  const keptScript =
    revise && edited && !change && sameCounts(revise.film.storyboard, storyboard)
      ? revise.film.script
      : null

  onStage('produce')
  const [clips] = await Promise.all([
    recordScenes(studio, storyboard, ask.voice, kept),
    makePictures(studio, storyboard, pictures, kept),
  ])
  halt()
  const plan = layFilm(
    storyboard,
    clips.map((clip, i) =>
      clip
        ? {
            seconds: clip.length / FILM_AUDIO_RATE,
            ends: lineEnds(
              clip,
              storyboard.scenes[i]!.lines.map((l) => l.say),
            ),
          }
        : null,
    ),
  )
  if (plan.seconds > MAX_SECONDS)
    throw new Error(`the film runs ${Math.round(plan.seconds)} seconds: ask for a shorter one`)
  const voice = voiceTrack(plan, clips)
  const info: Record<string, FilmPictureInfo> = {}
  for (const [id, p] of pictures) {
    const made = storyboard.make.find((m) => m.id === id)
    info[id] = {
      width: p.img.naturalWidth,
      height: p.img.naturalHeight,
      ...(made ? { prompt: made.prompt, ...(made.cutout ? { cutout: true } : {}) } : {}),
    }
  }
  // a scene is told only of the pictures that are there
  for (const scene of plan.scenes) scene.pictures = scene.pictures.filter((id) => pictures.has(id))
  const scriptAsk: FilmScriptAsk = { shape: ask.shape, storyboard, plan, pictures: info }
  const bitmaps = (): Promise<Record<string, ImageBitmap>> => filmPictures(pictures)
  const film = (script: string): Film => ({
    shape: ask.shape,
    storyboard,
    plan,
    script,
    seconds: plan.seconds,
    pictures,
    speaker: ask.voice,
    voice,
    kept,
  })

  let script: string
  if (keptScript != null) script = keptScript
  else {
    onStage('write')
    script = filmScriptOf(
      await studio.ask(
        FILM_PROMPT,
        revise
          ? filmRevision(brief, scriptAsk, revise.film.script, change || LINES_CHANGED)
          : filmRequest(brief, scriptAsk),
        MIN_OUTPUT_TOKENS,
      ),
    )
  }
  let best: Film | null = null
  let lastError = ''
  for (let round = 0; ; round++) {
    onStage('check')
    const run = await tryScript({ script, plan, shape: ask.shape }, bitmaps, signal)
    if (run.ok) {
      best = film(script)
      // a kept script draws what it drew before: a layout fault it has is not the edit's doing
      if (!run.problems?.length || script === keptScript) return best
    } else lastError = run.error ?? ''
    if (round >= REPAIRS) break
    onStage('fix')
    try {
      script = filmScriptOf(
        await studio.ask(FILM_PROMPT, filmRepair(brief, scriptAsk, script, run), MIN_OUTPUT_TOKENS),
      )
    } catch (e) {
      // a film that runs is not lost to a repair that could not be asked for
      if (!best || signal.aborted) throw e
      break
    }
  }
  if (best) return best
  throw new Error(lastError || 'the film script does not run')
}
