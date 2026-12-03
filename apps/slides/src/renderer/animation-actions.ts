/**
 * Transition and animation actions extracted from App.tsx.
 * Functions take the ActionCtx built fresh per call.
 */
import type { ShapeRenderNode } from '@genoffice/pptx-render'
import type {
  AnimDirection,
  AnimEffectKind,
  AnimTrigger,
  AnimationItem,
  TransitionKind,
} from '../shared/ipc'
import { animSchemeColors } from '@genoffice/pptx-engine/anim-behaviors'
import {
  animPresetOf,
  motionPathPresetByPath,
  reverseMotionPath,
} from '@genoffice/pptx-engine/anim-presets'
import type { ActionCtx } from './action-context'
import { animClassOf, animGalleryItem, animProgramOf } from './animation-play'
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
  buildUnits: _units,
  buildSteps: _steps,
  buildBody: _body,
  textVariants: _variants,
  ...rest
}: AnimationItem): AnimationItem => rest

/** Hover preview: play the hovered effect on the selected shapes without committing it */
export function hoverPreviewAnimation(
  ctx: ActionCtx,
  effect: AnimEffectKind,
  motionPath?: string,
): void {
  if (ctx.selectedIds.length === 0 || !ctx.autoPreview) return
  const items: AnimationItem[] = ctx.selectedIds.map((id) => ({
    sourceId: id,
    targetName: '',
    ...animGalleryItem(effect),
    trigger: 'onClick' as AnimTrigger,
    durationMs: animDefaultDur(effect),
    delayMs: 0,
    ...(motionPath ? { motionPath, ...pathPresetOf(motionPath) } : {}),
    ...schemeColorsOf(ctx, effect),
  }))
  ctx.setHoverAnim({ nonce: Date.now(), items })
}

/** Commit the whole page's animation list overwrite-style, then read back on success (target names/stale items per the main process). */
export async function commitAnimations(ctx: ActionCtx, items: AnimationItem[]): Promise<void> {
  const ok = await window.slidesApi.setAnimations({
    slideIndex: ctx.current,
    items: items.map(
      ({
        targetName: _t,
        triggerName: _n,
        schemeColors: _c,
        buildUnits: _b,
        buildSteps: _s,
        buildBody: _y,
        textVariants: _v,
        ...rest
      }) => rest,
    ),
  })
  if (!ok) return
  ctx.setDirty(true)
  ctx.setAnimations(await window.slidesApi.getAnimations(ctx.current))
}

/** Paragraph count of a text-bearing node ("by paragraph" animation splitting). */
export function paraCountOf(ctx: ActionCtx, id: string): number {
  const node = ctx.findNodeCtx(id)?.node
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

function galleryItems(ctx: ActionCtx, effect: AnimEffectKind): AnimationItem[] {
  return ctx.selectedIds.flatMap((id) => {
    // a shape that is animated already keeps the Sequence its Effect Options show
    const own = ctx.animations.findIndex((a) => a.sourceId === id)
    const mode = own < 0 ? ctx.animSequence : animSequenceOf(effectSteps(ctx.animations, own))
    return sequenceItems(
      {
        sourceId: id,
        targetName: '',
        ...animGalleryItem(effect),
        trigger: 'onClick' as AnimTrigger,
        durationMs: animDefaultDur(effect),
        delayMs: 0,
        ...schemeColorsOf(ctx, effect),
      },
      mode,
      paraCountOf(ctx, id),
    )
  })
}

/** Gallery click: replace all animations of the selected shape; 'none' only removes. */
export function applyAnimation(ctx: ActionCtx, effect: AnimEffectKind | 'none'): void {
  if (ctx.selectedIds.length === 0) return
  const sel = new Set(ctx.selectedIds)
  const kept = ctx.animations.filter((a) => !sel.has(a.sourceId))
  const added = effect === 'none' ? [] : galleryItems(ctx, effect)
  ctx.setSelAnim(-1)
  void commitAnimations(ctx, [...kept, ...added])
  autoPreview(ctx, added)
  ctx.setStatus(effect === 'none' ? t('appStatusAnimRemoved') : t('appStatusAnimSet'))
}

/** "Add animation": append at the end of the list (existing animations kept). */
export function addAnimation(ctx: ActionCtx, effect: AnimEffectKind): void {
  if (ctx.selectedIds.length === 0) return
  const added = galleryItems(ctx, effect)
  void commitAnimations(ctx, [...ctx.animations, ...added])
  autoPreview(ctx, added)
  ctx.setStatus(t('appStatusAnimAdded'))
}

/**
 * Effect Options > Sequence: the effect the timing controls show is laid out again
 * in the chosen way, in the place it has in the list; new effects follow the choice too.
 */
export function setAnimSequence(ctx: ActionCtx, mode: AnimSequence): void {
  ctx.setAnimSequence(mode)
  const cur = ctx.animations[ctx.timingIdx]
  if (!cur) return
  const steps = effectSteps(ctx.animations, ctx.timingIdx)
  if (animSequenceOf(steps) === mode) return
  const first = steps[0]!
  const laid = sequenceItems(first, mode, paraCountOf(ctx, cur.sourceId))
  const next = ctx.animations.flatMap((a) => (a === first ? laid : steps.includes(a) ? [] : [a]))
  ctx.setSelAnim(-1)
  void commitAnimations(ctx, next)
  autoPreview(ctx, laid)
}

/** "Motion path": append an animation moving the selected shape along a preset path. */
export function applyMotionPath(ctx: ActionCtx, path: string): void {
  if (ctx.selectedIds.length === 0) return
  const added = ctx.selectedIds.map((id) => ({
    sourceId: id,
    targetName: '',
    effect: 'motionPath' as AnimEffectKind,
    trigger: 'onClick' as AnimTrigger,
    durationMs: animDefaultDur('motionPath'),
    delayMs: 0,
    motionPath: path,
    ...pathPresetOf(path),
  }))
  void commitAnimations(ctx, [...ctx.animations, ...added])
  autoPreview(ctx, added)
  ctx.setStatus(t('appStatusMotionPathAdded'))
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
    direction?: AnimDirection
  },
): void {
  if (ctx.timingIdx < 0) return
  const cur = ctx.animations[ctx.timingIdx]!
  // a direction goes to every paragraph step of the same effect on the shape: one effect in PowerPoint's list
  const same = (a: AnimationItem) =>
    patch.direction != null && a.sourceId === cur.sourceId && a.effect === cur.effect
  // a new length or direction is written from the effect's kind, not the XML kept from the file
  const reshaped = patch.durationMs != null || patch.direction != null
  const next = ctx.animations.map((a, i) =>
    i === ctx.timingIdx
      ? { ...(reshaped ? unkept(a) : a), ...patch }
      : same(a)
        ? { ...unkept(a), direction: patch.direction }
        : a,
  )
  void commitAnimations(ctx, next)
  if (patch.direction != null) {
    autoPreview(
      ctx,
      next.filter((a, i) => i === ctx.timingIdx || same(a)),
    )
  }
}

/** Trigger > On Click of: the effect leaves the slide's order for a click on that object; null puts it back. */
export function setAnimTrigger(ctx: ActionCtx, triggerId: string | null): void {
  const cur = ctx.animations[ctx.timingIdx]
  if (!cur || (cur.triggerId ?? null) === triggerId) return
  // the list is read back main sequence first, so the row's place changes
  ctx.setSelAnim(-1)
  void commitAnimations(
    ctx,
    ctx.animations.map((a, i) => {
      if (i !== ctx.timingIdx) return a
      const { triggerId: _id, triggerName: _name, ...rest } = a
      return triggerId == null ? rest : { ...rest, triggerId }
    }),
  )
}

export function moveAnimation(ctx: ActionCtx, idx: number, dir: -1 | 1): void {
  const j = idx + dir
  if (idx < 0 || j < 0 || idx >= ctx.animations.length || j >= ctx.animations.length) return
  const next = [...ctx.animations]
  ;[next[idx], next[j]] = [next[j]!, next[idx]!]
  if (ctx.selAnim === idx) ctx.setSelAnim(j)
  else if (ctx.selAnim === j) ctx.setSelAnim(idx)
  void commitAnimations(ctx, next)
}

export function deleteAnimation(ctx: ActionCtx, idx: number): void {
  if (idx < 0 || idx >= ctx.animations.length) return
  if (ctx.selAnim === idx) ctx.setSelAnim(-1)
  else if (ctx.selAnim > idx) ctx.setSelAnim(ctx.selAnim - 1)
  void commitAnimations(
    ctx,
    ctx.animations.filter((_, i) => i !== idx),
  )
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

/** Animation Painter button: picks up the selected object's animations, or puts the painter down */
export function toggleAnimPainter(ctx: ActionCtx): void {
  if (ctx.animPainter) {
    ctx.setAnimPainter(null)
    ctx.setStatus('')
    return
  }
  const picked =
    ctx.selectedIds.length === 1
      ? ctx.animations.filter((a) => a.sourceId === ctx.selectedIds[0])
      : []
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
  a.direction === b.direction &&
  a.paragraph === b.paragraph

/**
 * A click on an object while the painter is up: one use, as PowerPoint's single click.
 * An object that already has exactly these animations (the one they came from) is left alone.
 */
export function applyAnimPainter(ctx: ActionCtx, targetId: string): void {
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
