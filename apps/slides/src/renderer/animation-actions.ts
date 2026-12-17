/**
 * Transition and animation actions extracted from App.tsx.
 * Functions take the ActionCtx built fresh per call.
 */
import type { ShapeRenderNode } from '@genoffice/pptx-render'
import type { AnimEffectKind, AnimTrigger, AnimationItem, TransitionKind } from '../shared/ipc'
import { animSchemeColors } from '@genoffice/pptx-engine/anim-behaviors'
import { animGalleryKindOf, type AnimOptionPatch } from './anim-effect-options'
import {
  animPresetOf,
  motionPathPresetByPath,
  reverseMotionPath,
} from '@genoffice/pptx-engine/anim-presets'
import type { ActionCtx } from './action-context'
import type { AnimSelectionText } from './anim-gallery'
import { animClassOf, animGalleryItem, animGalleryKind, animProgramOf } from './animation-play'
import { findOnSlide } from './group-members'
import { t } from './i18n/locale'

export async function applyTransition(
  ctx: ActionCtx,
  kind: TransitionKind,
  allSlides: boolean,
): Promise<void> {
  const ok = await window.slidesApi.setTransition({
    slideIndex: allSlides ? -1 : ctx.current,
    kind,
  })
  if (ok) {
    ctx.setTransition(kind)
    ctx.setDirty(true)
    ctx.setStatus(allSlides ? t('appStatusTransitionAll') : t('appStatusTransitionSet'))
  }
}

/** Default durations for each PowerPoint effect. */
export function animDefaultDur(effect: AnimEffectKind): number {
  const def = animPresetOf(effect)
  if (def) return def.dur
  return effect === 'appear' || effect === 'disappear' || animClassOf(effect) === 'media'
    ? 0
    : effect === 'spin' || effect === 'grow' || effect === 'bounce' || effect === 'motionPath'
      ? 2000
      : effect === 'pulse' || effect === 'teeter'
        ? 1000
        : 500
}

/** The theme colours a new effect of this kind plays with, before the main process has read it back. */
function schemeColorsOf(
  ctx: ActionCtx,
  effect: AnimEffectKind,
): Pick<AnimationItem, 'schemeColors'> {
  const program = animProgramOf({ effect })
  const schemeColors = program && ctx.themeColors && animSchemeColors(program, ctx.themeColors)
  return schemeColors ? { schemeColors } : {}
}

/** The preset a gallery path is, so it is saved and eased as PowerPoint's own. */
const pathPresetOf = (path: string): Pick<AnimationItem, 'pathPreset'> => {
  const preset = motionPathPresetByPath(path)
  return preset ? { pathPreset: preset.id } : {}
}

/** An effect that no longer is what the file wrote: it is written again from its kind. */
// what the main process worked out for the kept effect on its own target goes with it
const unkept = ({
  presetXml: _xml,
  partIds: _parts,
  sound: _sound,
  buildUnits: _units,
  buildSteps: _steps,
  buildBody: _body,
  textVariants: _variants,
  ...rest
}: AnimationItem): AnimationItem => rest

type SelectionCtx = Pick<ActionCtx, 'slides' | 'current' | 'selectedIds'>

/** The object a new effect goes on: PowerPoint animates the top-level group of a selected member. */
export function animSubjectOf(ctx: Pick<ActionCtx, 'slides' | 'current'>, id: string): string {
  return findOnSlide(ctx.slides[ctx.current]?.nodes ?? [], id)?.groups[0]?.sourceId ?? id
}

export function animSubjects(ctx: SelectionCtx): string[] {
  return [...new Set(ctx.selectedIds.map((id) => animSubjectOf(ctx, id)))]
}

/** One object's text as the galleries see it: a group or an object without text has none. */
function animTextOf(ctx: Pick<ActionCtx, 'slides' | 'current'>, id: string): AnimSelectionText {
  const node = findOnSlide(ctx.slides[ctx.current]?.nodes ?? [], id)?.node
  if (!node || (node.type !== 'text' && node.type !== 'shape')) return 'none'
  const lines = (node as ShapeRenderNode).text?.lines ?? []
  if (!lines.some((l) => l.runs.some((r) => r.text.trim()))) return 'none'
  return node.type === 'text' ? 'textBox' : 'text'
}

/** The text the selection offers the galleries: what every selected object has. */
export function animSelectionText(ctx: SelectionCtx): AnimSelectionText {
  const each = animSubjects(ctx).map((id) => animTextOf(ctx, id))
  if (each.length === 0 || each.includes('none')) return 'none'
  return each.includes('text') ? 'text' : 'textBox'
}

/** Commit the whole page's animation list overwrite-style, then read back on success (target names/stale items per the main process). */
export async function commitAnimations(
  ctx: ActionCtx,
  items: AnimationItem[],
): Promise<AnimationItem[] | null> {
  const ok = await window.slidesApi.setAnimations({
    slideIndex: ctx.current,
    items: items.map(
      ({
        targetName: _t,
        triggerName: _n,
        schemeColors: _c,
        partIds: _p,
        sound: _o,
        buildUnits: _b,
        buildSteps: _s,
        buildBody: _y,
        textVariants: _v,
        ...rest
      }) => rest,
    ),
  })
  if (!ok) return null
  ctx.setDirty(true)
  const page = await window.slidesApi.getAnimations(ctx.current)
  ctx.setAnimations(page)
  return page
}

/** Paragraph count of a text-bearing node ("by paragraph" animation splitting). */
export function paraCountOf(ctx: Pick<ActionCtx, 'slides' | 'current'>, id: string): number {
  const node = findOnSlide(ctx.slides[ctx.current]?.nodes ?? [], id)?.node
  const text =
    node && (node.type === 'text' || node.type === 'shape')
      ? (node as ShapeRenderNode).text
      : undefined
  if (!text) return 0
  return text.lines.filter((l) => l.paraStart !== false).length
}

export type AnimSequence = 'asOne' | 'allAtOnce' | 'byParagraph'

/**
 * One effect on a text shape laid out as Effect Options > Sequence has it: once on the
 * whole shape, or once per paragraph, the paragraphs together or one click each.
 */
export function sequenceItems(
  base: AnimationItem,
  mode: AnimSequence,
  paragraphs: number,
): AnimationItem[] {
  const { paragraph: _paragraph, ...whole } = unkept(base)
  if (mode === 'asOne' || paragraphs < 2) return [whole]
  return Array.from({ length: paragraphs }, (_, i) => ({
    ...whole,
    paragraph: i,
    ...(i > 0 && mode === 'allAtOnce' ? { trigger: 'withPrev' as AnimTrigger } : {}),
  }))
}

/** The Sequence choice the steps of one effect on one shape amount to. */
export function animSequenceOf(steps: AnimationItem[]): AnimSequence {
  const byPara = steps.filter((a) => a.paragraph !== undefined)
  if (byPara.length < 2) return 'asOne'
  return byPara.slice(1).every((a) => a.trigger === 'withPrev') ? 'allAtOnce' : 'byParagraph'
}

const sameEffect = (a: AnimationItem, b: AnimationItem): boolean =>
  a.sourceId === b.sourceId && a.effect === b.effect && a.triggerId === b.triggerId

// one effect laid out by paragraph is a run of neighbours with rising paragraph numbers
const follows = (a: AnimationItem, b: AnimationItem): boolean =>
  sameEffect(a, b) &&
  a.paragraph !== undefined &&
  b.paragraph !== undefined &&
  a.paragraph < b.paragraph

/**
 * The steps PowerPoint lists as one effect: the selected step and the paragraph steps
 * around it. A second effect of the same kind on the shape is an effect of its own.
 */
export function effectSteps(page: AnimationItem[], idx: number): AnimationItem[] {
  if (!page[idx]) return []
  let from = idx
  let to = idx
  while (from > 0 && follows(page[from - 1]!, page[from]!)) from--
  while (to < page.length - 1 && follows(page[to]!, page[to + 1]!)) to++
  return page.slice(from, to + 1)
}

function autoPreview(ctx: ActionCtx, items: AnimationItem[]): void {
  const shown = items.filter((a) => animClassOf(a.effect) !== 'media')
  if (ctx.autoPreview && shown.length) {
    ctx.setHoverAnim({ nonce: Date.now(), items: shown, applied: true })
  }
}

/**
 * The Sequence Effect Options show: that of the effect the timing controls are on, else
 * the one last chosen.
 */
export function shownAnimSequence(
  ctx: Pick<ActionCtx, 'animations' | 'timingIdx' | 'animSequence'>,
): AnimSequence {
  return ctx.timingIdx >= 0 && ctx.animations[ctx.timingIdx]
    ? animSequenceOf(effectSteps(ctx.animations, ctx.timingIdx))
    : ctx.animSequence
}

/** The effects on one shape, each as the run of steps it is listed as. */
function shapeEffects(page: AnimationItem[], id: string): AnimationItem[][] {
  const out: AnimationItem[][] = []
  for (let i = 0; i < page.length; i++) {
    if (page[i]!.sourceId !== id) continue
    const steps = effectSteps(page, i)
    out.push(steps)
    i += steps.length - 1 - steps.indexOf(page[i]!)
  }
  return out
}

/**
 * The Sequence a new effect takes, each shape answering for itself: on a shape with an
 * effect laid out by paragraph, either way, its paragraphs all at once; else as one object.
 */
function newEffectSequence(ctx: ActionCtx, id: string): AnimSequence {
  return shapeEffects(ctx.animations, id).some((steps) => animSequenceOf(steps) !== 'asOne')
    ? 'allAtOnce'
    : 'asOne'
}

/** The objects a new effect goes on: the ones selected on the slide, else the ones the selected rows animate. */
function newEffectSubjects(ctx: ActionCtx): string[] {
  const subjects = animSubjects(ctx)
  if (subjects.length) return subjects
  return [...new Set(selectedAnimRows(ctx).map((i) => ctx.animations[i]!.sourceId))]
}

function galleryItems(ctx: ActionCtx, effect: AnimEffectKind, subjects: string[]): AnimationItem[] {
  return subjects.flatMap((id, n) => {
    const items = sequenceItems(
      {
        sourceId: id,
        targetName: '',
        ...animGalleryItem(effect),
        trigger: 'onClick' as AnimTrigger,
        durationMs: animDefaultDur(effect),
        delayMs: 0,
        ...schemeColorsOf(ctx, effect),
      },
      newEffectSequence(ctx, id),
      paraCountOf(ctx, id),
    )
    // of several shapes animated together only the first waits for a click
    return n === 0 ? items : items.map((a) => ({ ...a, trigger: 'withPrev' as AnimTrigger }))
  })
}

/** The rows the pane has selected; an index left past the end by a delete or an undo is none. */
export function selectedAnimRows(ctx: Pick<ActionCtx, 'animations' | 'selAnims'>): number[] {
  return ctx.selAnims.filter((i) => i >= 0 && i < ctx.animations.length)
}

/**
 * The row the timing controls show: the last selected row the list still has, else the
 * last effect of the shape selected on the slide.
 */
export function timingRowOf(
  ctx: Pick<ActionCtx, 'animations' | 'selAnims'>,
  subjectId: string | undefined,
): number {
  return (
    selectedAnimRows(ctx).at(-1) ??
    ctx.animations.map((a) => a.sourceId).lastIndexOf(subjectId ?? '')
  )
}

/**
 * The effect the galleries show as on: the first one of the shape selected on the slide;
 * with no shape selected, the one the pane's selected rows all are.
 */
export function galleryEffectOf(
  ctx: Pick<ActionCtx, 'animations' | 'selAnims'>,
  subjectId: string | undefined,
): AnimEffectKind | null {
  if (subjectId != null) {
    const first = ctx.animations.find((a) => a.sourceId === subjectId)
    return first ? animGalleryKind(first) : null
  }
  const kinds = selectedAnimRows(ctx).map((i) => animGalleryKind(ctx.animations[i]!))
  const entry = kinds.map(animGalleryKindOf)
  return kinds.length && entry.every((k) => k === entry[0]) ? kinds[0]! : null
}

/** The pane's selection after a click on a row: that row; Shift takes the rows from the first picked one, Cmd/Ctrl adds or drops one. */
export function pickAnimRows(
  sel: number[],
  row: number,
  mod: { range?: boolean; toggle?: boolean },
): number[] {
  if (mod.range && sel.length) {
    const anchor = sel[0]!
    const step = row < anchor ? -1 : 1
    return Array.from({ length: Math.abs(row - anchor) + 1 }, (_, k) => anchor + k * step)
  }
  if (mod.toggle) return sel.includes(row) ? sel.filter((i) => i !== row) : [...sel, row]
  return [row]
}

/** One line of the Animation Pane: a row, or the rows of an effect laid out by paragraph. */
export interface AnimPaneLine {
  from: number
  to: number
  /** set for an effect listed by paragraph: what its open state is kept under */
  key?: string
  open?: boolean
}

/**
 * The pane's lines, as PowerPoint lists them: an effect laid out by paragraph is one line
 * with its steps folded under it (the shape's own step and the paragraphs), until opened.
 */
export function animPaneLines(page: AnimationItem[], open: ReadonlySet<string>): AnimPaneLine[] {
  const lines: AnimPaneLine[] = []
  const seen = new Map<string, number>()
  for (let i = 0; i < page.length;) {
    const first = page[i]!
    const body = first.paragraph === undefined && page[i + 1]?.paragraph !== undefined
    const steps = body && sameEffect(first, page[i + 1]!) ? effectSteps(page, i + 1) : []
    const to = steps.length ? i + steps.length : i + effectSteps(page, i).length - 1
    if (to === i) {
      lines.push({ from: i, to: i })
      i++
      continue
    }
    // by shape and effect, so the state stays with the effect when others move past it
    const id = `${first.sourceId}/${first.effect}`
    const nth = seen.get(id) ?? 0
    seen.set(id, nth + 1)
    const key = `${id}/${nth}`
    if (open.has(key)) {
      for (let k = i; k <= to; k++)
        lines.push({ from: k, to: k, ...(k === i ? { key, open: true } : {}) })
    } else lines.push({ from: i, to, key, open: false })
    i = to + 1
  }
  return lines
}

const rowsOf = (line: Pick<AnimPaneLine, 'from' | 'to'>): number[] =>
  Array.from({ length: line.to - line.from + 1 }, (_, k) => line.from + k)

/** The pane's selection after a click on a line: a folded effect is picked, added and dropped with all its steps. */
export function pickAnimLine(
  sel: number[],
  line: Pick<AnimPaneLine, 'from' | 'to'>,
  mod: { range?: boolean; toggle?: boolean },
): number[] {
  if (line.from === line.to) return pickAnimRows(sel, line.from, mod)
  const rows = rowsOf(line)
  if (mod.range && sel.length) {
    return pickAnimRows(sel, sel[0]! > line.from ? line.from : line.to, mod)
  }
  if (!mod.toggle) return rows
  return rows.every((i) => sel.includes(i))
    ? sel.filter((i) => !rows.includes(i))
    : [...sel.filter((i) => !rows.includes(i)), ...rows]
}

/** Start, Duration, Delay and Trigger of the selected rows that are not the same on all of them. */
export function mixedAnimTiming(ctx: Pick<ActionCtx, 'animations' | 'selAnims'>): {
  trigger: boolean
  durationMs: boolean
  delayMs: boolean
  triggerId: boolean
} {
  const rows = selectedAnimRows(ctx).map((i) => ctx.animations[i]!)
  const differs = (key: 'trigger' | 'durationMs' | 'delayMs') =>
    rows.some((a) => a[key] !== rows[0]![key])
  return {
    trigger: differs('trigger'),
    durationMs: differs('durationMs'),
    delayMs: differs('delayMs'),
    triggerId: rows.some((a) => (a.triggerId ?? null) !== (rows[0]!.triggerId ?? null)),
  }
}

/** The rows the timing controls change: the pane's selection when it is what they show. */
function timingRows(ctx: ActionCtx): number[] {
  const rows = selectedAnimRows(ctx)
  return rows.includes(ctx.timingIdx) ? rows : [ctx.timingIdx]
}

/** Each effect the pane has selected becomes another, where it is: its target, Start, delay and paragraphs stay. */
function replaceAnimation(
  ctx: ActionCtx,
  effect: AnimEffectKind,
  item:
    | Partial<AnimationItem>
    | ((a: AnimationItem) => Partial<AnimationItem> | null) = animGalleryItem(effect),
): void {
  const steps = selectedAnimRows(ctx).flatMap((i) => effectSteps(ctx.animations, i))
  const next = ctx.animations.map((a): AnimationItem => {
    if (!steps.includes(a)) return a
    const to = typeof item === 'function' ? item(a) : item
    if (!to) return a
    const {
      direction: _direction,
      variant: _variant,
      motionPath: _path,
      pathPreset: _preset,
      pathLocked: _locked,
      schemeColors: _colors,
      ...kept
    } = unkept(a)
    return {
      ...kept,
      ...to,
      durationMs: animDefaultDur(effect),
      ...schemeColorsOf(ctx, effect),
    }
  })
  void commitAnimations(ctx, next)
  autoPreview(
    ctx,
    next.filter((_, i) => steps.includes(ctx.animations[i]!)),
  )
  ctx.setStatus(t('appStatusAnimSet'))
}

/**
 * Gallery click, as in PowerPoint for Mac. With effects selected in the pane each of them
 * alone becomes the new one; with none the effect joins the ones the shape has and is the
 * selected one from then on, so the next pick replaces it. Picked for several shapes, every
 * new row is selected. The shapes are let go of: the new rows are the selection. The gallery
 * removes nothing: that is Delete.
 */
export function applyAnimation(ctx: ActionCtx, effect: AnimEffectKind): void {
  if (selectedAnimRows(ctx).length) return replaceAnimation(ctx, effect)
  if (ctx.selectedIds.length === 0) return
  const subjects = animSubjects(ctx)
  appendEffects(ctx, galleryItems(ctx, effect, subjects), subjects.length > 1)
  ctx.setStatus(t('appStatusAnimSet'))
}

/**
 * New effects join the end of the list and are the pane's selection once the list is read
 * back: of one shape's the first row, of several shapes' every row. The shapes are let go of.
 */
function appendEffects(ctx: ActionCtx, added: AnimationItem[], every: boolean): void {
  ctx.setSelAnim(-1)
  ctx.setSelectedIds([])
  void commitAnimations(ctx, [...ctx.animations, ...added]).then((page) => {
    if (!page || !added.length) return
    // selected in the list as it is read back: the effects on a trigger last, the new ones before them
    const at = page.filter((a) => a.triggerId == null).length - added.length
    const rows = every ? added.map((_, k) => at + k) : [at]
    // a row picked in the pane meanwhile stays the selected one
    ctx.setSelAnims((sel) => (sel.length ? sel : rows))
  })
  autoPreview(ctx, added)
}

/**
 * "Add animation": append at the end of the list (existing animations kept), for the shapes
 * selected on the slide or, with none, the shapes of the rows selected in the pane.
 */
export function addAnimation(ctx: ActionCtx, effect: AnimEffectKind): void {
  const subjects = newEffectSubjects(ctx)
  if (subjects.length === 0) return
  appendEffects(ctx, galleryItems(ctx, effect, subjects), subjects.length > 1)
  ctx.setStatus(t('appStatusAnimAdded'))
}

/**
 * Effect Options > Sequence: every effect on the shape of each selected effect (the one the
 * timing controls show, with none selected) is laid out again in the chosen way, each in the
 * place it has in the list. The first of the selected effects stays the selected one.
 */
export function setAnimSequence(ctx: ActionCtx, mode: AnimSequence): void {
  ctx.setAnimSequence(mode)
  const rows = timingRows(ctx).filter((i) => ctx.animations[i])
  if (!rows.length) return
  const laid = new Map<AnimationItem, AnimationItem[]>()
  const gone = new Set<AnimationItem>()
  for (const id of new Set(rows.map((i) => ctx.animations[i]!.sourceId))) {
    const picked = rows.map((i) => ctx.animations[i]!).filter((a) => a.sourceId === id)
    const paragraphs = paraCountOf(ctx, id)
    for (const steps of shapeEffects(ctx.animations, id)) {
      if (animSequenceOf(steps) === mode) continue
      // a shape with one paragraph and no paragraph steps has nothing to lay out again
      if (paragraphs < 2 && steps.every((a) => a.paragraph === undefined)) continue
      // a paragraph step moved away from its effect would be laid out as a second copy of it
      const lone = steps[0]!.paragraph !== undefined && steps.length === 1
      if (lone && !picked.includes(steps[0]!)) continue
      laid.set(steps[0]!, sequenceItems(steps[0]!, mode, paragraphs))
      for (const a of steps.slice(1)) gone.add(a)
    }
  }
  if (laid.size === 0) return
  const next = ctx.animations.flatMap((a) => laid.get(a) ?? (gone.has(a) ? [] : [a]))
  const first = effectSteps(ctx.animations, Math.min(...rows))[0]!
  const at = next.indexOf(laid.get(first)?.[0] ?? first)
  const selected = selectedAnimRows(ctx).length > 0
  // until the list is read back an index would name a row of the list before the change
  ctx.setSelAnims([])
  void commitAnimations(ctx, next).then((page) => {
    if (page && selected && at >= 0) ctx.setSelAnims((sel) => (sel.length ? sel : [at]))
  })
  autoPreview(ctx, [...laid.values()].flat())
}

const motionOf = (path: string) => ({
  effect: 'motionPath' as AnimEffectKind,
  motionPath: path,
  ...pathPresetOf(path),
})

const pathEffect = (id: string, path: string): AnimationItem => ({
  sourceId: id,
  targetName: '',
  trigger: 'onClick',
  durationMs: animDefaultDur('motionPath'),
  delayMs: 0,
  ...motionOf(path),
})

/**
 * "Motion path", as a gallery pick in PowerPoint for Mac: with effects selected in the pane and
 * no shape, each of them becomes the path where it is; else the selected shapes get a new
 * effect along the preset path and its rows are the selection.
 */
export function applyMotionPath(ctx: ActionCtx, path: string): void {
  const ids = animSubjects(ctx)
  if (ids.length === 0) {
    if (selectedAnimRows(ctx).length) replaceAnimation(ctx, 'motionPath', motionOf(path))
    return
  }
  appendEffects(
    ctx,
    ids.map((id) => pathEffect(id, path)),
    ids.length > 1,
  )
  ctx.setStatus(t('appStatusMotionPathAdded'))
}

/**
 * What a path drawn on the slide is for, as in PowerPoint for Mac: the objects selected,
 * or with none selected the effects selected in the pane.
 */
export function pathDrawTargets(
  ctx: SelectionCtx & Pick<ActionCtx, 'animations' | 'selAnims'>,
): { sourceIds: string[]; rows: number[] | null } | null {
  const ids = animSubjects(ctx)
  if (ids.length) return { sourceIds: ids, rows: null }
  const rows = selectedAnimRows(ctx)
  if (ctx.selectedIds.length || !rows.length) return null
  return { sourceIds: [...new Set(rows.map((i) => ctx.animations[i]!.sourceId))], rows }
}

/**
 * A path drawn on the slide, given for each object it is for. For the selected objects it is
 * a new effect, selected in the pane with the objects let go of, as a gallery pick is; with
 * effects selected and no object each of them becomes the path where it is and stays selected.
 */
export function applyDrawnMotionPath(ctx: ActionCtx, paths: Record<string, string>): void {
  const ids = animSubjects(ctx).filter((id) => paths[id])
  if (ids.length) {
    // of several shapes animated together only the first waits for a click
    const added = ids.map((id, n) => ({
      ...pathEffect(id, paths[id]!),
      ...(n ? { trigger: 'withPrev' as AnimTrigger } : {}),
    }))
    appendEffects(ctx, added, ids.length > 1)
    ctx.setStatus(t('appStatusMotionPathAdded'))
  } else if (!ctx.selectedIds.length && selectedAnimRows(ctx).length)
    replaceAnimation(ctx, 'motionPath', (a) => {
      const path = paths[a.sourceId]
      return path ? motionOf(path) : null
    })
}

/**
 * Effect Options on a path effect: the effect moves along another path. A preset's own
 * path makes it that preset; any other is a path of its own.
 */
export function setAnimMotionPath(ctx: ActionCtx, path: string, preview = true): void {
  const cur = ctx.animations[ctx.timingIdx]
  if (!cur || cur.effect !== 'motionPath' || !path || cur.motionPath === path) return
  const steps = effectSteps(ctx.animations, ctx.timingIdx)
  const next = ctx.animations.map((a) => {
    if (!steps.includes(a)) return a
    const { pathPreset: _preset, ...rest } = unkept(a)
    return { ...rest, motionPath: path, ...pathPresetOf(path) }
  })
  void commitAnimations(ctx, next)
  // a path reshaped by hand on the slide is already seen where it goes
  if (!preview) return
  autoPreview(
    ctx,
    next.filter((_, i) => steps.includes(ctx.animations[i]!)),
  )
}

/** Effect Options > Origin: Locked keeps the path where it is on the slide when its object is moved. */
export function setAnimPathLocked(ctx: ActionCtx, locked: boolean): void {
  const cur = ctx.animations[ctx.timingIdx]
  if (!cur || cur.effect !== 'motionPath' || !!cur.pathLocked === locked) return
  const steps = effectSteps(ctx.animations, ctx.timingIdx)
  void commitAnimations(
    ctx,
    ctx.animations.map((a) => {
      if (!steps.includes(a)) return a
      const { pathLocked: _locked, ...rest } = unkept(a)
      return locked ? { ...rest, pathLocked: true } : rest
    }),
  )
}

/** Effect Options > Reverse Path Direction. */
export function reverseAnimMotionPath(ctx: ActionCtx): void {
  const path = ctx.animations[ctx.timingIdx]?.motionPath
  if (path) setAnimMotionPath(ctx, reverseMotionPath(path))
}

export function patchAnimTiming(
  ctx: ActionCtx,
  patch: {
    trigger?: AnimTrigger
    durationMs?: number
    delayMs?: number
  } & AnimOptionPatch,
): void {
  if (!ctx.animations[ctx.timingIdx]) return
  const { direction, variant, effect, ...timing } = patch
  const option = direction != null || variant !== undefined || effect != null
  const rows = timingRows(ctx)
  const shown = animGalleryKindOf(ctx.animations[ctx.timingIdx]!.effect)
  // an option goes to every paragraph step of the effect: one effect in PowerPoint's list;
  // of several selected rows, to the ones that are the effect whose options are listed
  const steps = option
    ? rows
        .filter((i) => animGalleryKindOf(ctx.animations[i]!.effect) === shown)
        .flatMap((i) => effectSteps(ctx.animations, i))
    : []
  const same = (a: AnimationItem) => steps.includes(a)
  const optioned = (a: AnimationItem): AnimationItem => {
    const { variant: had, ...rest } = unkept(a)
    const kept = variant === undefined ? had : variant
    return {
      ...rest,
      ...(direction != null ? { direction } : {}),
      ...(kept ? { variant: kept } : {}),
      ...(effect != null ? { effect } : {}),
    }
  }
  // a new length or option is written from the effect's kind, not the XML kept from the file
  const reshaped = patch.durationMs != null
  const next = ctx.animations.map((a, i) => {
    const base = same(a) ? optioned(a) : a
    if (!rows.includes(i)) return base
    return { ...(reshaped && !option ? unkept(a) : base), ...timing }
  })
  void commitAnimations(ctx, next)
  if (option) {
    autoPreview(
      ctx,
      next.filter((_, i) => same(ctx.animations[i]!)),
    )
  }
}

/**
 * Trigger > On Click of: the selected effects leave the slide's order for a click on that
 * object; null puts them back. Effects selected in the pane stay the selected ones.
 */
export function setAnimTrigger(ctx: ActionCtx, triggerId: string | null): void {
  if (!ctx.animations[ctx.timingIdx]) return
  const rows = timingRows(ctx).filter(
    (i) =>
      (ctx.animations[i]!.triggerId ?? null) !== triggerId &&
      animClassOf(ctx.animations[i]!.effect) !== 'media',
  )
  if (!rows.length) return
  const picked = selectedAnimRows(ctx)
  const next = ctx.animations.map((a, i) => {
    if (!rows.includes(i)) return a
    const { triggerId: _id, triggerGroupId: _group, triggerName: _name, ...rest } = a
    return triggerId == null ? rest : { ...rest, triggerId }
  })
  // the list is read back main sequence first, so the rows' places change
  ctx.setSelAnim(-1)
  void commitAnimations(ctx, next).then((page) => {
    if (!page || !picked.length) return
    const kept = rowsReadBack(next, page, picked)
    if (kept.length) ctx.setSelAnims((sel) => (sel.length ? sel : kept))
  })
}

/** Where rows of a committed list are in the list read back: each trigger's effects keep their order, the lists change places. */
function rowsReadBack(next: AnimationItem[], page: AnimationItem[], rows: number[]): number[] {
  const listOf = (a: AnimationItem) => a.triggerId ?? null
  if (page.length !== next.length) return []
  return rows.flatMap((i) => {
    const list = listOf(next[i]!)
    const nth = next.slice(0, i).filter((a) => listOf(a) === list).length
    const at = page.flatMap((a, k) => (listOf(a) === list ? [k] : []))[nth]
    return at === undefined ? [] : [at]
  })
}

/** The line a row is listed in; a pane with nothing folded lists each row on its own. */
export type AnimLineOf = (row: number) => Pick<AnimPaneLine, 'from' | 'to'> | undefined

const ownLine: AnimLineOf = (row) => ({ from: row, to: row })

/**
 * The rows a row's Move Earlier / Move Later takes, first to last: the pane's selection when
 * the row is part of it, else that row's line. None when the selected rows are not next to
 * each other (PowerPoint for Mac has both arrows off then) or have no room in their list.
 */
export function movableAnimRows(
  ctx: Pick<ActionCtx, 'animations' | 'selAnims'>,
  idx: number,
  dir: -1 | 1,
  lineOf: AnimLineOf = ownLine,
): number[] {
  const rows = actedAnimRows(ctx, idx, lineOf)
  const from = rows[0]!
  const to = rows.at(-1)!
  const list = ctx.animations[from]?.triggerId
  const together = to - from === rows.length - 1
  const oneList = rows.every((i) => ctx.animations[i]?.triggerId === list)
  const over = passedAnimRows(ctx.animations, dir < 0 ? from - 1 : to + 1, lineOf)
  const room = over.length > 0 && over.every((i) => ctx.animations[i]!.triggerId === list)
  return together && oneList && room ? rows : []
}

/**
 * The rows an action on a row takes, first to last: the selection when the row's line is part
 * of it, else that line. A line the selection only holds some steps of is taken whole, as it
 * is shown selected.
 */
function actedAnimRows(
  ctx: Pick<ActionCtx, 'animations' | 'selAnims'>,
  idx: number,
  lineOf: AnimLineOf,
): number[] {
  const whole = (row: number) => rowsOf(lineOf(row) ?? ownLine(row)!)
  const own = whole(idx)
  const sel = selectedAnimRows(ctx)
  if (!own.some((i) => sel.includes(i))) return own
  return [...new Set(sel.flatMap(whole))].sort((a, b) => a - b)
}

/** The rows the moving block changes places with: the line next to it, whole. */
function passedAnimRows(page: AnimationItem[], next: number, lineOf: AnimLineOf): number[] {
  if (!page[next]) return []
  return rowsOf(lineOf(next) ?? ownLine(next)!)
}

/** The rows move one place as a block, in their order: the line next to them goes to their other side. */
export function moveAnimation(
  ctx: ActionCtx,
  idx: number,
  dir: -1 | 1,
  lineOf: AnimLineOf = ownLine,
): void {
  const rows = movableAnimRows(ctx, idx, dir, lineOf)
  if (!rows.length) return
  const from = rows[0]!
  const to = rows.at(-1)!
  const over = passedAnimRows(ctx.animations, dir < 0 ? from - 1 : to + 1, lineOf)
  const first = over[0]!
  const last = over.at(-1)!
  const next = [...ctx.animations]
  const passed = next.splice(first, over.length)
  next.splice(dir < 0 ? to - over.length + 1 : from, 0, ...passed)
  ctx.setSelAnims((sel) =>
    sel.map((i) =>
      i >= from && i <= to
        ? i + dir * over.length
        : i >= first && i <= last
          ? i - dir * rows.length
          : i,
    ),
  )
  void commitAnimations(ctx, next)
}

/** The pane's Delete, as in PowerPoint for Mac: those rows go, and the row that moves up is the selected one. */
export function deleteAnimations(ctx: ActionCtx, rows: number[]): void {
  const gone = new Set(rows.filter((i) => i >= 0 && i < ctx.animations.length))
  if (!gone.size) return
  const up = Math.min(Math.min(...gone), ctx.animations.length - gone.size - 1)
  ctx.setSelAnims(up < 0 ? [] : [up])
  void commitAnimations(
    ctx,
    ctx.animations.filter((_, i) => !gone.has(i)),
  )
}

/** Delete on one row: the whole selection when the row is part of it, else that row's line. */
export function deleteAnimation(ctx: ActionCtx, idx: number, lineOf: AnimLineOf = ownLine): void {
  deleteAnimations(ctx, actedAnimRows(ctx, idx, lineOf))
}

/**
 * The page's list after the painter's animations replace the target's own:
 * they join the end of the list in their picked-up order. A target with fewer
 * paragraphs than a by-paragraph source takes each effect once, on the whole shape.
 */
export function paintAnimations(
  page: AnimationItem[],
  picked: AnimationItem[],
  targetId: string,
  targetParagraphs: number,
): AnimationItem[] {
  const fits = picked.every((a) => a.paragraph === undefined || a.paragraph < targetParagraphs)
  const whole = fits
    ? picked
    : picked
        .filter((a) => !a.paragraph)
        .map(({ paragraph: _paragraph, ...rest }): AnimationItem => rest)
  return [
    ...page.filter((a) => a.sourceId !== targetId),
    ...whole.map((a) => ({ ...unkept(a), sourceId: targetId, targetName: '' })),
  ]
}

/** What the painter picks up: the animations of the one selected object. */
export function paintableAnimations(
  ctx: SelectionCtx & Pick<ActionCtx, 'animations'>,
): AnimationItem[] {
  const [from, ...more] = animSubjects(ctx)
  return more.length === 0 ? ctx.animations.filter((a) => a.sourceId === from) : []
}

/** Animation Painter button: picks up the selected object's animations, or puts the painter down */
export function toggleAnimPainter(ctx: ActionCtx): void {
  if (ctx.animPainter) {
    ctx.setAnimPainter(null)
    ctx.setStatus('')
    return
  }
  const picked = paintableAnimations(ctx)
  if (picked.length === 0) return
  ctx.setAnimPainter(picked)
  ctx.setStatus(t('ribbonAnimPainterTip'))
}

// by value: the page's list is read afresh after every change, and ids repeat across slides
const sameAnimation = (a: AnimationItem, b: AnimationItem): boolean =>
  a.effect === b.effect &&
  a.trigger === b.trigger &&
  a.durationMs === b.durationMs &&
  a.delayMs === b.delayMs &&
  a.motionPath === b.motionPath &&
  a.pathPreset === b.pathPreset &&
  !a.pathLocked === !b.pathLocked &&
  a.direction === b.direction &&
  a.variant === b.variant &&
  a.paragraph === b.paragraph

/**
 * A click on an object while the painter is up: one use, as PowerPoint's single click.
 * An object that already has exactly these animations (the one they came from) is left alone.
 */
export function applyAnimPainter(ctx: ActionCtx, clickedId: string): void {
  const targetId = animSubjectOf(ctx, clickedId)
  const picked = ctx.animPainter
  if (!picked) return
  ctx.setAnimPainter(null)
  const own = ctx.animations.filter((a) => a.sourceId === targetId)
  if (own.length === picked.length && own.every((a, i) => sameAnimation(a, picked[i]!))) {
    ctx.setStatus('')
    return
  }
  ctx.setSelAnim(-1)
  void commitAnimations(
    ctx,
    paintAnimations(ctx.animations, picked, targetId, paraCountOf(ctx, targetId)),
  )
  ctx.setStatus(t('appStatusAnimSet'))
}
