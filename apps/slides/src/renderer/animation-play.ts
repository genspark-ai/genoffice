/**
 * Pure logic for animation playback — step grouping + per-shape visual state at any moment.
 *
 * A step = the group of animations advanced together by one trigger (a click, or automatic
 * on page entry): onClick opens a new step; withPrev joins the current step (start = previous
 * animation's start + delay); afterPrev joins the current step (start = previous animation's
 * end + delay). If the first animation is not onClick, step 0 is marked auto and plays
 * automatically when the page is entered.
 *
 * The visual state NodeAnimState is applied by the show/preview layer on a Group wrapped
 * around the Konva node (opacity/scale/rotation/offset/wipe clip) — a CSS approximation
 * matching one-to-one the OOXML effects the engine writes into the pptx.
 */
import {
  animFrameAt,
  parProgram,
  parRepeat,
  presetProgram,
  type AnimEffectProgram,
  type AnimRepeat,
  type AnimFrame,
} from '@genoffice/pptx-engine/anim-behaviors'
import {
  animPresetOf,
  motionPathPresetFor,
  motionPathPresetPar,
  motionPathTokenRe,
} from '@genoffice/pptx-engine/anim-presets'
import type { AnimDirection, AnimEffectKind, AnimTextVariant, AnimationItem } from '../shared/ipc'

export interface TimedAnim {
  item: AnimationItem
  /** Start/end within the step (ms) */
  startMs: number
  endMs: number
  /** Timing > Repeat: the effect plays over, each pass `cycleMs` long */
  repeat?: AnimRepeat
  cycleMs?: number
}

/** When the steps of a page began (performance.now; none for a step landed on already played), and the time now */
export interface AnimClock {
  now: number
  starts: ReadonlyArray<number | undefined>
}

/** An effect that goes on after its step is over: until the next click starts something, or for good. */
export function repeatsOn(
  repeat: AnimRepeat | undefined,
  stepIndex: number,
  played: number,
  playing: boolean,
): boolean {
  if (repeat === 'forever') return true
  return (
    repeat === 'untilNext' && !(played > stepIndex + 1 || (played === stepIndex + 1 && playing))
  )
}

/** Whether some effect of the steps done is still repeating: the page then moves with no step running. */
export function hasLiveRepeat(
  steps: AnimStep[],
  played: number,
  playing: boolean,
  starts: AnimClock['starts'],
): boolean {
  return steps.some(
    (step, si) =>
      si < played &&
      starts[si] != null &&
      step.items.some((t) => repeatsOn(t.repeat, si, played, playing)),
  )
}

export interface AnimStep {
  /** true = auto-plays on page entry (when the first animation is withPrev/afterPrev) */
  auto: boolean
  items: TimedAnim[]
  totalMs: number
}

/** Gallery entry an item belongs to: a top wipe is the "Wipe Down" entry. */
export function animGalleryKind(item: Pick<AnimationItem, 'effect' | 'direction'>): AnimEffectKind {
  return item.effect === 'wipe' && item.direction === 'top' ? 'wipeDown' : item.effect
}

/** What a gallery entry writes: wipeDown is wipe with direction top (same preset bytes). */
export function animGalleryItem(kind: AnimEffectKind): Pick<AnimationItem, 'effect' | 'direction'> {
  return kind === 'wipeDown' ? { effect: 'wipe', direction: 'top' } : { effect: kind }
}

const PRESET_CLASS = { entr: 'entrance', emph: 'emphasis', exit: 'exit' } as const

/**
 * The behaviours an effect plays from: PowerPoint's own for its presets, and the file's
 * for an effect kept as it was written. Null for the effects drawn by hand below, and
 * for kept XML the player cannot run in full (it then plays as `effect`).
 */
export function animProgramOf(
  item: Pick<AnimationItem, 'effect' | 'variant' | 'presetXml' | 'motionPath' | 'pathPreset'>,
): AnimEffectProgram | null {
  const path = motionPathPresetFor(item)
  if (path) return parProgram(motionPathPresetPar(path))
  if (item.presetXml && animClassOf(item.effect) !== 'media') {
    const kept = parProgram(item.presetXml)
    if (kept) return kept
  }
  return presetProgram(item.effect, item.variant)
}

/** Effect category (entrance/emphasis/exit/motion path). */
export function animClassOf(
  effect: AnimEffectKind,
): 'entrance' | 'emphasis' | 'exit' | 'path' | 'media' {
  const def = animPresetOf(effect)
  if (def) return PRESET_CLASS[def.cls]
  switch (effect) {
    case 'appear':
    case 'fade':
    case 'flyIn':
    case 'wipe':
    case 'wipeDown':
    case 'splitIn':
    case 'bounce':
    case 'flipIn':
    case 'zoom':
      return 'entrance'
    case 'pulse':
    case 'spin':
    case 'grow':
    case 'teeter':
      return 'emphasis'
    case 'motionPath':
      return 'path'
    case 'mediaPlay':
    case 'mediaPause':
    case 'mediaStop':
      return 'media'
    default:
      return 'exit'
  }
}

export type MediaCommandKind = 'mediaPlay' | 'mediaPause' | 'mediaStop'

/** One media command reached by the playback cursor (in fire order): a media call, or the sound an effect starts with. */
export type MediaCommand =
  | { sourceId: string; effect: MediaCommandKind }
  | { sourceId: string; effect: 'sound'; sound: string }

/**
 * Media commands fired so far: every media item of the played steps, plus those of the
 * current step whose start has been reached. Media items take part in step grouping
 * (a click-sequence video consumes a click like in PowerPoint) but have no visual state.
 */
export function computeMediaCommands(
  steps: AnimStep[],
  played: number,
  activeMs: number | null,
): MediaCommand[] {
  const out: MediaCommand[] = []
  steps.forEach((step, si) => {
    if (si > played || (si === played && activeMs == null)) return
    const items = si < played ? step.items : step.items.filter((t) => activeMs! > t.startMs)
    for (const t of [...items].sort((a, b) => a.startMs - b.startMs)) {
      if (t.item.sound)
        out.push({ sourceId: t.item.sourceId, effect: 'sound', sound: t.item.sound })
      if (animClassOf(t.item.effect) === 'media') {
        out.push({ sourceId: t.item.sourceId, effect: t.item.effect as MediaCommandKind })
      }
    }
  })
  return out
}

/** Group the animation list into playback steps (same grouping rules the engine uses when writing <p:timing>). */
export function buildSteps(items: AnimationItem[]): AnimStep[] {
  // an effect on a trigger waits for a click on that object, outside the slide's own steps
  return groupSteps(items.filter((it) => it.triggerId == null))
}

/** Where the slide's own sequence stands: steps done, when the running one began, and when each done one did. */
export interface StepCursor {
  played: number
  startedAt: number | null
  starts: Array<number | undefined>
}

/** The running step over: the next is up, and this one is on record as begun when it did. */
export function stepDone<S extends StepCursor>(s: S): S {
  if (s.startedAt == null) return s
  const starts = s.starts.slice()
  starts[s.played] = s.startedAt
  return { ...s, played: s.played + 1, startedAt: null, starts }
}

/** A step that played to its end: only the run it was timed for ends, not one a press has started since. */
export function stepEnded<S extends StepCursor>(
  s: S,
  run: Pick<StepCursor, 'played' | 'startedAt'>,
): S {
  return s.played === run.played && s.startedAt === run.startedAt ? stepDone(s) : s
}

/** Trigger steps that played to their end, each only if its sequence still stands on that run. */
export function triggerStepsEnded(
  cursors: Record<string, TriggerCursor>,
  ended: Array<[string, TriggerCursor]>,
): Record<string, TriggerCursor> {
  const out = { ...cursors }
  for (const [id, run] of ended) {
    const cur = cursors[id]
    if (cur?.played === run.played && cur.startedAt === run.startedAt) {
      out[id] = { played: run.played + 1, startedAt: null }
    }
  }
  return out
}

/**
 * One advance of the show, as PowerPoint takes it: the step playing jumps to its end and the
 * next one starts on the same press. Null when no step is left to start: the show moves on,
 * unless `stay` keeps it on a slide whose last step was cut short.
 */
export function advanceSteps<S extends StepCursor>(
  s: S,
  stepCount: number,
  now: number,
  stay = false,
): S | null {
  const cut = s.startedAt != null
  const done = stepDone(s)
  if (done.played < stepCount) return { ...done, startedAt: now }
  return cut && stay ? done : null
}

/** Steps of each trigger object's own sequence, by that object's id. */
export function buildTriggerSteps(items: AnimationItem[]): Map<string, AnimStep[]> {
  const byTrigger = new Map<string, AnimationItem[]>()
  for (const it of items) {
    if (it.triggerId == null || animClassOf(it.effect) === 'media') continue
    byTrigger.set(it.triggerId, [...(byTrigger.get(it.triggerId) ?? []), it])
  }
  return new Map([...byTrigger].map(([id, list]) => [id, groupSteps(list)]))
}

/** Where a trigger's sequence stands: steps done, and when the running one began. */
export interface TriggerCursor {
  played: number
  startedAt: number | null
}

/**
 * A click on a trigger object plays its sequence's next step, the one playing
 * jumping to its end; past the last step the sequence starts over, as PowerPoint replays it.
 */
export function fireTrigger(
  steps: AnimStep[],
  cur: TriggerCursor | undefined,
  now: number,
): TriggerCursor {
  if (!cur) return { played: 0, startedAt: now }
  if (cur.startedAt != null) {
    const played = cur.played + 1
    return { played, startedAt: played < steps.length ? now : null }
  }
  return { played: cur.played < steps.length ? cur.played : 0, startedAt: now }
}

/** A trigger sequence's place as the presenter tells the audience window: steps done, one running or not. */
export type TriggerSync = Record<string, { played: number; playing: boolean }>

export function triggerSyncOf(cursors: Record<string, TriggerCursor>): TriggerSync {
  return Object.fromEntries(
    Object.entries(cursors).map(([id, c]) => [
      id,
      { played: c.played, playing: c.startedAt != null },
    ]),
  )
}

/**
 * The sounds the trigger steps have reached at `now`, each under a key of its own for this
 * run of its step: a sequence played again sounds again, a frame drawn again does not. A
 * step of `before` that has ended since, on its own or cut short by a click, has reached
 * all of its sounds, whatever frame saw it last.
 */
export function triggerSoundsAt(
  triggers: Map<string, AnimStep[]>,
  cursors: Record<string, TriggerCursor>,
  now: number,
  before: Record<string, TriggerCursor> = {},
): Array<{ key: string; sound: string }> {
  const out: Array<{ key: string; sound: string }> = []
  const reached = (id: string, run: TriggerCursor, at: number): void => {
    triggers.get(id)?.[run.played]?.items.forEach((t, i) => {
      if (t.item.sound && at > t.startMs) {
        out.push({ key: [id, run.played, i, run.startedAt].join(SEP), sound: t.item.sound })
      }
    })
  }
  for (const [id, was] of Object.entries(before)) {
    const cur = cursors[id]
    if (was.startedAt != null && cur?.played === was.played + 1) {
      reached(id, was, Infinity)
    }
  }
  for (const [id, cur] of Object.entries(cursors)) {
    if (cur.startedAt != null) reached(id, cur, now - cur.startedAt)
  }
  return out
}

/** The audience window's cursors for a synced state: a running step plays from its start. */
export function triggerCursorsOf(sync: TriggerSync, now: number): Record<string, TriggerCursor> {
  return Object.fromEntries(
    Object.entries(sync).map(([id, s]) => [
      id,
      { played: s.played, startedAt: s.playing ? now : null },
    ]),
  )
}

/**
 * Node states with the trigger sequences on top of the slide's own: a
 * sequence nobody has clicked yet only hides what it will bring in.
 */
export function withTriggerStates(
  base: Map<string, NodeAnimState>,
  triggers: Map<string, AnimStep[]>,
  cursors: Record<string, TriggerCursor>,
  now: number,
  canvasH: number,
  canvasW: number,
): Map<string, NodeAnimState> {
  if (triggers.size === 0) return base
  const out = new Map(base)
  for (const [id, steps] of triggers) {
    const cur = cursors[id]
    const states = computeNodeStates(
      steps,
      cur?.played ?? 0,
      cur?.startedAt != null ? now - cur.startedAt : null,
      canvasH,
      canvasW,
    )
    for (const [key, st] of states) if (cur || !out.has(key)) out.set(key, st)
  }
  return out
}

function groupSteps(items: AnimationItem[]): AnimStep[] {
  const steps: AnimStep[] = []
  let prevStart = 0
  let prevEnd = 0
  for (const it of items) {
    if (it.trigger === 'onClick' || steps.length === 0) {
      steps.push({ auto: it.trigger !== 'onClick', items: [], totalMs: 0 })
      prevStart = 0
      prevEnd = 0
    }
    const base = it.trigger === 'afterPrev' ? prevEnd : it.trigger === 'withPrev' ? prevStart : 0
    const start = base + Math.max(0, it.delayMs)
    // one pass ends as the last piece of a build does: the wait before it starts, then its own length
    const cycle = Math.max(1, it.durationMs) + buildTailMs(it)
    const repeat = (it.presetXml && parRepeat(it.presetXml)) || undefined
    // a counted repeat holds what follows it until its last pass; an open-ended one, for one pass
    const end = start + cycle * (typeof repeat === 'number' ? repeat : 1)
    const step = steps[steps.length - 1]!
    step.items.push({
      item: it,
      startMs: start,
      endMs: end,
      ...(repeat ? { repeat, cycleMs: cycle } : {}),
    })
    step.totalMs = Math.max(step.totalMs, end)
    prevStart = start
    prevEnd = end
  }
  return steps
}

type ProgramBuild = NonNullable<AnimEffectProgram['build']>

/**
 * A built effect on a whole shape that draws a fill or a line plays that body first,
 * alone; the text follows. With no wait between the pieces they start with the body.
 */
function bodyFirst(item: AnimationItem, build: ProgramBuild): boolean {
  return !!item.buildBody && item.paragraph == null && build.stepMs > 0
}

/** The build an effect plays its target's text in, when there is more to it than one piece at the start. */
function buildOf(item: AnimationItem): ProgramBuild | undefined {
  const units = item.buildUnits ?? 0
  if (units < 1) return undefined
  const build = animProgramOf(item)?.build
  return build && (units > 1 || build.stepMs === 0 || bodyFirst(item, build)) ? build : undefined
}

/** The first piece's start (ms): after the body's own length and the effect's delay a second time. */
function buildLeadMs(item: AnimationItem, build: ProgramBuild): number {
  return bodyFirst(item, build) ? Math.max(1, item.durationMs) + Math.max(0, item.delayMs) : 0
}

/** How much longer than its own length a built effect runs: the wait before its last piece starts. */
function buildTailMs(item: AnimationItem): number {
  const build = buildOf(item)
  if (!build) return 0
  const program = animProgramOf(item)!
  const perMs = program.durMs > 0 ? Math.max(1, item.durationMs) / program.durMs : 1
  const steps = item.buildSteps ?? item.buildUnits! - 1
  return buildLeadMs(item, build) + steps * build.stepMs * perMs
}

// NUL never appears in sourceId, so use it as the paragraph-key separator
const SEP = '\u0000'

/**
 * Key of the state Map: whole-shape animation = sourceId; paragraph animation =
 * sourceId + SEP + paragraph index, so each paragraph of the same shape enters/exits
 * independently without overwriting the others.
 */
export function animStateKey(sourceId: string, paragraph?: number): string {
  return paragraph == null ? sourceId : `${sourceId}${SEP}${paragraph}`
}

/** The states an effect drives: its target's, or each shape's of the diagram part it plays on. */
const stateKeysOf = (item: AnimationItem): string[] =>
  item.partIds ?? [animStateKey(item.sourceId, item.paragraph)]

/** Paragraph key -> { sourceId, para }; returns null for whole-shape keys. */
export function parseParaStateKey(key: string): { sourceId: string; para: number } | null {
  const at = key.indexOf(SEP)
  return at < 0 ? null : { sourceId: key.slice(0, at), para: Number(key.slice(at + 1)) }
}

/** Visual state of a node at a given moment (defaults = displayed normally). */
export interface NodeAnimState {
  hidden: boolean
  opacity: number
  scale: number
  /** Extra horizontal scale (for flip-style entrances; render layer uses scaleX = scale * scaleX) */
  scaleX: number
  rotationDeg: number
  /** Extra offset (px, canvas coordinates) */
  dx: number
  dy: number
  /** Clip reveal: t=visible ratio 0..1; mode=visible area anchored to bottom (btm)/top (top)/center (mid); null = no clipping */
  clip: { t: number; mode: 'btm' | 'top' | 'left' | 'right' | 'mid' } | null
  /**
   * Effects played from their behaviours, each at its moment. Their formulas need the
   * target's own box, so the drawing layer turns them into the fields above and below
   * (resolveAnimState). An emphasis stays in the list once done: it holds its last frame.
   */
  fx?: AnimFx[]
  /** Extra vertical scale; the fields from here on are only set by resolveAnimState */
  scaleY?: number
  /** Offset of the content under its reveal filter, which itself stays with dx/dy (px) */
  innerDx?: number
  innerDy?: number
  masks?: AnimFrame['masks']
  /** Colour changes per part of the target, in the order their effects ran; scheme colours already looked up */
  colors?: Partial<Record<'fill' | 'stroke' | 'text', AnimTint[]>>
  /** The text's font style and size as the effects in force leave them */
  text?: NonNullable<AnimFrame['text']>
  /** Slant about the centre, as a tangent: the top edge leans right for a negative value */
  shearX?: number
  /** The target's text laid out again in the styles its effects pass through */
  textVariants?: AnimTextVariant[]
}

export interface AnimFx {
  program: AnimEffectProgram
  ms: number
  schemeColors?: Record<string, string>
  textVariants?: AnimTextVariant[]
  /** Played piece by piece: `elapsedMs` is the first piece's time, not capped at the effect's length */
  build?: {
    unit: 'letter' | 'word'
    stepMs: number
    backwards: boolean
    elapsedMs: number
    /** how far into the effect its first piece starts, in the same time as `elapsedMs` */
    leadMs: number
    cls: 'entrance' | 'emphasis' | 'exit' | 'path'
  }
}

type FxBuild = NonNullable<AnimFx['build']>

/** The pieces a state's effects are played on one by one; undefined when it is played whole. */
export function buildUnitOf(st: NodeAnimState | undefined): 'letter' | 'word' | undefined {
  return st?.fx?.find((f) => f.build)?.build?.unit
}

function builtAt(st: NodeAnimState, msOf: (b: FxBuild) => number): NodeAnimState {
  if (!st.fx?.some((f) => f.build)) return st
  let hidden = st.hidden
  const fx: AnimFx[] = []
  for (const f of st.fx) {
    const b = f.build
    if (!b) {
      fx.push(f)
      continue
    }
    const ms = msOf(b)
    const done = ms >= f.program.durMs
    if (ms <= 0) {
      if (b.cls === 'entrance') hidden = true
    } else if (done && b.cls === 'exit') hidden = true
    else if (!done || b.cls === 'emphasis' || b.cls === 'path') {
      fx.push({ ...f, build: undefined, ms: Math.min(ms, f.program.durMs) })
    }
  }
  return { ...st, hidden, fx }
}

/**
 * The state of piece `index` of `count` of a target whose effects are built by letter or
 * word: each built effect is that many steps behind for it. A piece an entrance has not
 * reached is hidden, and one an exit has finished with is gone. `at` is the interval the
 * piece starts at and the last piece's, when they are not one per piece (buildSlots).
 */
export function pieceAnimState(
  st: NodeAnimState,
  index: number,
  count: number,
  at?: { slot: number; last: number },
): NodeAnimState {
  return builtAt(st, (b) => {
    const { slot, last } = at ?? { slot: index, last: count - 1 }
    return b.elapsedMs - b.leadMs - (b.backwards ? last - slot : slot) * b.stepMs
  })
}

/** A state as the target's own body shows it, its text being played apart: every build runs whole. */
export function unbuiltAnimState(st: NodeAnimState): NodeAnimState {
  return builtAt(st, (b) => b.elapsedMs)
}

/**
 * What the shape under a paragraph built by letter or by word shows: the effect played
 * once on the paragraph's band. Colours and font styles of a paragraph effect are its
 * text's alone, and go to the pieces.
 */
export function paragraphBodyState(
  st: NodeAnimState,
  band: { x: number; y: number; w: number; h: number },
  canvasW: number,
  canvasH: number,
): NodeAnimState {
  const all = resolveAnimState(unbuiltAnimState(st), band, canvasW, canvasH)
  return { ...all, text: undefined, colors: undefined }
}

export interface AnimTint {
  hsl?: [number, number, number]
  to?: { rgb: string; t: number }
}

/** A state with its behaviour-driven effects worked out for a target box (slide px). */
export function resolveAnimState(
  st: NodeAnimState,
  box: { x: number; y: number; w: number; h: number },
  canvasW: number,
  canvasH: number,
): NodeAnimState {
  if (!st.fx?.length) return st
  const out: NodeAnimState = { ...st, fx: undefined }
  const rel = {
    x: (box.x + box.w / 2) / canvasW,
    y: (box.y + box.h / 2) / canvasH,
    w: box.w / canvasW,
    h: box.h / canvasH,
  }
  for (const f of st.fx) {
    const frame = animFrameAt(f.program, f.ms, rel)
    out.dx += frame.dx * canvasW
    out.dy += frame.dy * canvasH
    out.innerDx = (out.innerDx ?? 0) + frame.innerDx * canvasW
    out.innerDy = (out.innerDy ?? 0) + frame.innerDy * canvasH
    out.scaleX *= frame.scaleX
    out.scaleY = (out.scaleY ?? 1) * frame.scaleY
    out.rotationDeg += frame.rotationDeg
    if (frame.shearX) out.shearX = (out.shearX ?? 0) + frame.shearX
    out.opacity *= frame.opacity
    if (frame.text && f.textVariants) {
      out.textVariants = [...(out.textVariants ?? []), ...f.textVariants]
    }
    // a stepped visibility (Flash Once) hides the target part of the way through
    if (frame.visible === false) out.hidden = true
    if (frame.text) {
      const size = (out.text?.size ?? 1) * (frame.text.size ?? 1)
      const { size: _own, ...style } = frame.text
      const { size: _before, ...earlier } = out.text ?? {}
      out.text = { ...earlier, ...style, ...(size !== 1 ? { size } : {}) }
    }
    if (frame.masks.length) out.masks = [...(out.masks ?? []), ...frame.masks]
    for (const [part, change] of Object.entries(frame.colors)) {
      const tint: AnimTint = { ...(change.hsl ? { hsl: change.hsl } : {}) }
      if (change.to) {
        const c = change.to.color
        const rgb = 'rgb' in c ? c.rgb : f.schemeColors?.[c.scheme]
        if (rgb) tint.to = { rgb, t: change.to.t }
      }
      // a later colour effect works on what the earlier ones left
      const earlier = out.colors?.[part as keyof NonNullable<NodeAnimState['colors']>] ?? []
      out.colors = { ...out.colors, [part]: [...earlier, tint] }
    }
  }
  return out
}

/** Transform Group props driven by st (scale/rotation around (cx,cy) + offset/opacity). */
export function animGroupProps(st: NodeAnimState, cx: number, cy: number) {
  // content that moves under a reveal filter is shifted inside the group; without one it is all one move
  const inner = st.masks?.length ? 0 : 1
  return {
    x: cx + st.dx + inner * (st.innerDx ?? 0),
    y: cy + st.dy + inner * (st.innerDy ?? 0),
    offsetX: cx,
    offsetY: cy,
    scaleX: st.scale * st.scaleX,
    scaleY: st.scale * (st.scaleY ?? 1),
    rotation: st.rotationDeg,
    skewX: st.shearX ?? 0,
    opacity: st.opacity,
    listening: false as const,
  }
}

const NORMAL: NodeAnimState = {
  hidden: false,
  opacity: 1,
  scale: 1,
  scaleX: 1,
  rotationDeg: 0,
  dx: 0,
  dy: 0,
  clip: null,
}

function easeOut(t: number): number {
  return 1 - (1 - t) * (1 - t)
}

/** Bounce easing (standard easeOutBounce): decaying rebound after landing. */
function easeOutBounce(t: number): number {
  const n = 7.5625
  const d = 2.75
  if (t < 1 / d) return n * t * t
  if (t < 2 / d) return n * (t -= 1.5 / d) * t + 0.75
  if (t < 2.5 / d) return n * (t -= 2.25 / d) * t + 0.9375
  return n * (t -= 2.625 / d) * t + 0.984375
}

// ── Motion-path sampling (SVG subset M/L/C/Z, coordinates 0..1 relative to slide size) ──────

/** Parse a path into polyline sample points (cubic beziers subdivided into 16 segments); on parse failure return a single origin point. */
export function samplePathPoints(path: string): Array<{ x: number; y: number }> {
  const tokens = path.match(motionPathTokenRe('MLCZ')) ?? []
  const pts: Array<{ x: number; y: number }> = []
  let i = 0
  let cx = 0
  let cy = 0
  let sx = 0
  let sy = 0
  let cmd = ''
  // a lower-case command counts from the current point
  let rel = false
  const num = () => Number(tokens[i++] ?? 0)
  while (i < tokens.length) {
    const t = tokens[i]!
    if (/^[MLCZ]$/i.test(t)) {
      cmd = t.toUpperCase()
      rel = t !== cmd
      i++
    } else if (cmd === 'M') {
      cmd = 'L' // Consecutive coordinates after M are treated as L, per SVG convention
    }
    const ox = rel ? cx : 0
    const oy = rel ? cy : 0
    if (cmd === 'M') {
      cx = ox + num()
      cy = oy + num()
      sx = cx
      sy = cy
      pts.push({ x: cx, y: cy })
    } else if (cmd === 'L') {
      cx = ox + num()
      cy = oy + num()
      pts.push({ x: cx, y: cy })
    } else if (cmd === 'C') {
      const x1 = ox + num()
      const y1 = oy + num()
      const x2 = ox + num()
      const y2 = oy + num()
      const x = ox + num()
      const y = oy + num()
      for (let k = 1; k <= 16; k++) {
        const u = k / 16
        const v = 1 - u
        pts.push({
          x: v * v * v * cx + 3 * v * v * u * x1 + 3 * v * u * u * x2 + u * u * u * x,
          y: v * v * v * cy + 3 * v * v * u * y1 + 3 * v * u * u * y2 + u * u * u * y,
        })
      }
      cx = x
      cy = y
    } else if (cmd === 'Z') {
      pts.push({ x: sx, y: sy })
      cx = sx
      cy = sy
    } else {
      i++ // Skip unrecognized tokens (such as OOXML's E end marker)
    }
  }
  return pts.length > 0 ? pts : [{ x: 0, y: 0 }]
}

/** Point on the path at progress q (0..1), by arc length. */
export function pointAtPath(
  pts: Array<{ x: number; y: number }>,
  q: number,
): { x: number; y: number } {
  if (pts.length === 1) return pts[0]!
  const lens: number[] = [0]
  for (let i = 1; i < pts.length; i++) {
    lens.push(lens[i - 1]! + Math.hypot(pts[i]!.x - pts[i - 1]!.x, pts[i]!.y - pts[i - 1]!.y))
  }
  const total = lens[lens.length - 1]!
  if (total === 0) return pts[0]!
  const target = Math.min(1, Math.max(0, q)) * total
  let i = 1
  while (i < lens.length - 1 && lens[i]! < target) i++
  const seg = lens[i]! - lens[i - 1]!
  const u = seg > 0 ? (target - lens[i - 1]!) / seg : 0
  return {
    x: pts[i - 1]!.x + (pts[i]!.x - pts[i - 1]!.x) * u,
    y: pts[i - 1]!.y + (pts[i]!.y - pts[i - 1]!.y) * u,
  }
}

/** Small cache of parsed paths (sampled every frame during a show) */
const pathCache = new Map<string, Array<{ x: number; y: number }>>()
function cachedPathPoints(path: string): Array<{ x: number; y: number }> {
  let pts = pathCache.get(path)
  if (!pts) {
    pts = samplePathPoints(path)
    if (pathCache.size > 64) pathCache.clear()
    pathCache.set(path, pts)
  }
  return pts
}

const CLIP_MODE = { bottom: 'btm', top: 'top', left: 'left', right: 'right' } as const
// a corner is a fly direction; a wipe that carries one plays from the bottom
const clipMode = (d: AnimDirection | undefined) =>
  CLIP_MODE[(d && d in CLIP_MODE ? d : 'bottom') as keyof typeof CLIP_MODE]

const wipeSideOf = (d: AnimDirection | undefined): keyof typeof CLIP_MODE =>
  d && d in CLIP_MODE ? (d as keyof typeof CLIP_MODE) : 'bottom'
const OPPOSITE = { bottom: 'top', top: 'bottom', left: 'right', right: 'left' } as const

/** Offset of a shape that is `away` (0..1) of the way off the slide on the side it flies from / to. */
function flyOffset(
  st: NodeAnimState,
  side: AnimDirection,
  away: number,
  canvasW: number,
  canvasH: number,
): void {
  if (/left$/i.test(side)) st.dx = -away * canvasW
  else if (/right$/i.test(side)) st.dx = away * canvasW
  if (side.startsWith('top')) st.dy = -away * canvasH
  else if (side.startsWith('bottom')) st.dy = away * canvasH
}

/** Write the state of a single animation at progress p (0..1) into st; p=1 means finished. */
function applyEffect(
  st: NodeAnimState,
  item: AnimationItem,
  p: number,
  canvasW: number,
  canvasH: number,
  /** Time since the effect began (ms); Infinity once it is over */
  elapsedMs: number,
): void {
  const program = animProgramOf(item)
  if (program) {
    const cls = animClassOf(item.effect)
    if (cls === 'entrance') st.hidden = false
    if (cls === 'exit' && p >= 1) st.hidden = true
    // settled: an entrance is simply there and an exit gone; an emphasis or a path holds its last frame
    if (cls !== 'media' && (p < 1 || cls === 'emphasis' || cls === 'path')) {
      const build = buildOf(item)
      const own =
        elapsedMs === Infinity
          ? Infinity
          : (elapsedMs * program.durMs) / Math.max(1, item.durationMs)
      const ms = build
        ? Math.min(program.durMs, Math.max(0, own))
        : Math.min(1, Math.max(0, p)) * program.durMs
      st.fx = [
        ...(st.fx ?? []),
        {
          program,
          ms,
          ...(item.schemeColors ? { schemeColors: item.schemeColors } : {}),
          ...(item.textVariants ? { textVariants: item.textVariants } : {}),
          ...(build
            ? {
                build: {
                  ...build,
                  elapsedMs: Math.max(0, own),
                  leadMs: (buildLeadMs(item, build) * program.durMs) / Math.max(1, item.durationMs),
                  cls,
                },
              }
            : {}),
        },
      ]
    }
    return
  }
  const q = easeOut(Math.min(1, Math.max(0, p)))
  switch (item.effect) {
    case 'appear':
      st.hidden = false
      break
    case 'fade':
      st.hidden = false
      st.opacity = q
      break
    case 'flyIn':
      st.hidden = false
      flyOffset(st, item.direction ?? 'bottom', 1 - q, canvasW, canvasH)
      break
    case 'wipe':
    case 'wipeDown': {
      // 'wipe' is no longer always bottom-up: the engine models the direction, so a
      // presetSubtype-4 (top) wipe comes back as wipe + direction 'top'. wipeDown is
      // kept as the write-compatible alias for exactly that case.
      st.hidden = false
      const dir = item.direction ?? (item.effect === 'wipeDown' ? 'top' : 'bottom')
      st.clip = p >= 1 ? null : { t: q, mode: clipMode(dir) }
      break
    }
    case 'splitIn':
      st.hidden = false
      st.clip = p >= 1 ? null : { t: q, mode: 'mid' }
      break
    case 'bounce':
      // Drop from above + decaying bounce (written as (b-1)*positive to avoid -0 at the end)
      st.hidden = false
      st.dy = (easeOutBounce(Math.min(1, Math.max(0, p))) - 1) * 0.25 * canvasH
      break
    case 'flipIn':
      // Flip-style (2D approximation of rotateY: unfolds horizontally from 0)
      st.hidden = false
      st.scaleX = Math.max(0.01, q)
      st.opacity = Math.min(1, q * 2)
      break
    case 'zoom':
      st.hidden = false
      st.scale = q
      st.opacity = Math.min(1, q * 2)
      break
    case 'pulse': {
      const s = p >= 1 ? 0 : Math.sin(Math.PI * p)
      st.scale = 1 + 0.08 * s
      break
    }
    case 'spin':
      st.rotationDeg = p >= 1 ? 0 : 360 * q
      break
    case 'grow':
      st.scale = 1 + 0.5 * q
      break
    case 'teeter': {
      // Seesaw: swings left/right with decay, settling back in place
      const s = p >= 1 ? 0 : Math.sin(3 * Math.PI * p) * (1 - p)
      st.rotationDeg = 9 * s
      break
    }
    case 'disappear':
      if (p >= 1) st.hidden = true
      break
    case 'fadeOut':
      st.opacity = 1 - q
      if (p >= 1) st.hidden = true
      break
    case 'flyOut':
      flyOffset(st, item.direction ?? 'bottom', q, canvasW, canvasH)
      if (p >= 1) st.hidden = true
      break
    case 'wipeOut':
      // what is left shrinks away from the side the wipe starts on
      st.clip = p >= 1 ? null : { t: 1 - q, mode: clipMode(OPPOSITE[wipeSideOf(item.direction)]) }
      if (p >= 1) st.hidden = true
      break
    case 'shrink':
      // Shrink and rotate on exit
      st.scale = Math.max(0.01, 1 - q)
      st.rotationDeg = -90 * q
      st.opacity = 1 - q
      if (p >= 1) st.hidden = true
      break
    case 'zoomOut':
      st.scale = Math.max(0.01, 1 - q)
      st.opacity = 1 - q
      if (p >= 1) st.hidden = true
      break
    case 'motionPath': {
      // the path's 0,0 is where the node sits; a reversed path starts elsewhere, and the node with it
      st.hidden = false
      // a path of its own is eased as PowerPoint writes it: in over the first half, out over the second
      const u = Math.min(1, Math.max(0, p))
      const along = u < 0.5 ? 2 * u * u : 1 - 2 * (1 - u) * (1 - u)
      const pt = pointAtPath(cachedPathPoints(item.motionPath || 'M 0 0 L 0.25 0'), along)
      st.dx = pt.x * canvasW
      st.dy = pt.y * canvasH
      break
    }
  }
}

/**
 * Compute the state of every animated node when "played steps are done and the current step
 * has been running for activeMs". activeMs=null means no step is playing (resting state
 * after the played steps). Returns Map<animStateKey, NodeAnimState>; targets without
 * animations are not in the Map (displayed normally).
 */
export function computeNodeStates(
  steps: AnimStep[],
  played: number,
  activeMs: number | null,
  canvasH: number,
  // Legacy call sites pass only height: estimate width as 16:9 (currently only motion-path horizontal offsets use it)
  canvasW: number = (canvasH * 16) / 9,
  /** Without one an effect that repeats past its step rests once the step is done */
  clock?: AnimClock,
): Map<string, NodeAnimState> {
  const states = new Map<string, NodeAnimState>()
  // Initial visibility: if the target's (shape or one paragraph) first animation is an entrance, start hidden until it plays
  for (const step of steps) {
    for (const t of step.items) {
      if (animClassOf(t.item.effect) === 'media') continue
      for (const id of stateKeysOf(t.item)) {
        if (!states.has(id)) {
          states.set(id, { ...NORMAL, hidden: animClassOf(t.item.effect) === 'entrance' })
        }
      }
    }
  }

  steps.forEach((step, si) => {
    for (const t of step.items) {
      const cls = animClassOf(t.item.effect)
      if (cls === 'media') continue
      // Time since this animation began: played steps = over; current step by time; not started = null (state unchanged)
      let since: number | null
      if (si < played) since = Infinity
      else if (si === played && activeMs != null) {
        since = activeMs <= t.startMs ? null : activeMs - t.startMs
      } else since = null
      const began = clock?.starts[si]
      if (
        since === Infinity &&
        began != null &&
        repeatsOn(t.repeat, si, played, activeMs != null)
      ) {
        since = Math.max(0, clock!.now - began - t.startMs)
      }
      if (since == null) continue
      let p = since === Infinity ? 1 : Math.min(1, since / (t.endMs - t.startMs))
      let elapsed = since
      if (t.repeat) {
        // a count with a fraction comes to rest part way through its last pass
        const passes =
          typeof t.repeat === 'number' ? Math.min(t.repeat, since / t.cycleMs!) : since / t.cycleMs!
        const part = passes - Math.floor(passes)
        if (Number.isFinite(passes) && (part > 0 || passes !== t.repeat)) {
          p = part
          elapsed = p * t.cycleMs!
        }
      }
      for (const id of stateKeysOf(t.item)) {
        const st = states.get(id)!
        // Playing/finished: reset to normal first, then apply this effect (later animations on the same node override earlier ones)
        if (cls === 'entrance' || p >= 1) {
          Object.assign(st, NORMAL, { hidden: st.hidden })
          if (cls === 'entrance' || cls === 'exit') st.fx = undefined
        }
        applyEffect(st, t.item, p, canvasW, canvasH, elapsed)
      }
    }
  })
  return states
}

interface HitBox {
  x: number
  y: number
  w: number
  h: number
  rotationDeg?: number
  flipH?: boolean
  flipV?: boolean
}

interface HitNode {
  sourceId: string
  box: HitBox
  type: string
  children?: HitNode[]
}

/**
 * The trigger a click at a point (slide-model px) fires: the topmost object
 * shown there, when it is one, or a group that is one. An object over a
 * trigger takes the click instead; one not yet brought in is not there.
 * A member of a group is never one: PowerPoint does not fire a trigger from it.
 */
export function hitTrigger(
  nodes: HitNode[],
  x: number,
  y: number,
  triggerIds: ReadonlySet<string>,
  states: ReadonlyMap<string, { hidden: boolean }>,
): string | null {
  return topmostAt(nodes, x, y, triggerIds, states) ?? null
}

/** A point of the space a box lies in, in the box's own unturned and unflipped frame */
function intoBox(box: HitBox, x: number, y: number): [number, number] {
  if (!box.rotationDeg && !box.flipH && !box.flipV) return [x, y]
  const t = ((box.rotationDeg ?? 0) * Math.PI) / 180
  const cx = box.x + box.w / 2
  const cy = box.y + box.h / 2
  const ux = (x - cx) * Math.cos(t) + (y - cy) * Math.sin(t)
  const uy = (y - cy) * Math.cos(t) - (x - cx) * Math.sin(t)
  return [cx + (box.flipH ? -ux : ux), cy + (box.flipV ? -uy : uy)]
}

/** undefined when nothing is shown at the point */
function topmostAt(
  nodes: HitNode[],
  x: number,
  y: number,
  triggerIds: ReadonlySet<string>,
  states: ReadonlyMap<string, { hidden: boolean }>,
  inGroup = false,
): string | null | undefined {
  for (let i = nodes.length - 1; i >= 0; i--) {
    const n = nodes[i]!
    const { box } = n
    const [px, py] = intoBox(box, x, y)
    if (px < box.x || py < box.y || px > box.x + box.w || py > box.y + box.h) continue
    if (states.get(n.sourceId)?.hidden) continue
    if (!inGroup && triggerIds.has(n.sourceId)) return n.sourceId
    if (n.type !== 'group') return null
    // the empty part of a group's box lets the click through
    const inner = topmostAt(n.children ?? [], px - box.x, py - box.y, triggerIds, states, true)
    if (inner !== undefined) return inner
  }
  return undefined
}
