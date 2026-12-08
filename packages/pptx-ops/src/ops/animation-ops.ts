/**
 * Per-item animation ops. The engine models a slide's timeline as an ordered
 * SlideAnimation[] (spid-addressed); these ops address elements by id and edit
 * one item at a time, so an agent can add, drop or reorder a single effect
 * without re-sending the whole list.
 */
import {
  ANIM_DIRECTIONS,
  animDirectionFits,
  animOptionSections,
  animVariantOf,
  ANIM_EFFECTS,
  ANIM_TRIGGERS,
  animClassOf,
  animDefaultDuration,
  animTargets,
  elementDurableId,
  getSlideAnimations,
  groupChildDurableId,
  isMediaEffect,
  setSlideAnimations,
  type AnimClass,
  type AnimDirection,
  type AnimEffectKind,
  type AnimTrigger,
  type Slide,
  type SlideAnimation,
  type SlideElement,
} from '@genoffice/pptx-engine'
import {
  GuidedError,
  register,
  resolveAnimTarget,
  resolveElement,
  resolveGroup,
  resolveSlide,
  type Op,
  type OpContext,
  type OpRecord,
} from './registry'

export interface AnimationEntry {
  /** 0-based position in the slide's timeline */
  seq: number
  /** element id (durable when the shape has one), null when the target shape is gone */
  el: string | null
  /** the target is a member of this top-level group: pass it back as `group` */
  group?: string
  spid: number
  effect: AnimEffectKind
  kind: AnimClass
  trigger: AnimTrigger
  durationMs: number
  delayMs: number
  direction?: AnimDirection
  /** Effect Options off their default ('vertical', 'out+box') */
  variant?: string
  paragraph?: number
  motionPath?: string
  /** the path stays where it is on the slide when its object moves */
  pathLocked?: true
  /** the file's effect has no modeled writer: `effect` is the closest approximation, the bytes are kept verbatim */
  custom?: true
  /** presetID/presetClass/presetSubtype of such a kept-verbatim effect */
  preset?: { id: number; cls: string; sub: number }
  /** the object whose click plays the effect, null when it is gone; with `triggeredByGroup` when it is a member */
  triggeredBy?: string | null
  triggeredByGroup?: string
}

/** How an op names the object with this shape id: its id, and its top-level group's when it is a member. */
function targetRef(slide: Slide, spid: number): { el: string; group?: string } | null {
  const target = animTargets(slide).get(spid)
  if (!target) return null
  const top = target.groups[0]
  if (!top) return { el: elementDurableId(target.el) ?? target.el.id }
  return {
    el: groupChildDurableId(top, target.el) ?? target.el.id,
    group: elementDurableId(top) ?? top.id,
  }
}

/** The slide's timeline flattened for read surfaces (CLI `slides read`, AI context). */
export function listSlideAnimations(slide: Slide): AnimationEntry[] {
  return getSlideAnimations(slide).map((a, seq) => {
    const ref = targetRef(slide, a.spid)
    const by = a.triggerSpid != null ? targetRef(slide, a.triggerSpid) : null
    return {
      seq,
      el: ref?.el ?? null,
      ...(ref?.group ? { group: ref.group } : {}),
      spid: a.spid,
      effect: a.effect,
      kind: animClassOf(a.effect),
      trigger: a.trigger,
      durationMs: a.durationMs,
      delayMs: a.delayMs,
      ...(a.direction ? { direction: a.direction } : {}),
      ...(a.variant ? { variant: a.variant } : {}),
      ...(a.paragraph != null ? { paragraph: a.paragraph } : {}),
      ...(a.motionPath ? { motionPath: a.motionPath } : {}),
      ...(a.pathLocked ? { pathLocked: true as const } : {}),
      ...(a.preset ? { preset: a.preset } : {}),
      ...(a.pathPreset != null ? { preset: { id: a.pathPreset, cls: 'path', sub: 0 } } : {}),
      ...(a.presetXml ? { custom: true as const } : {}),
      ...(a.triggerSpid != null ? { triggeredBy: by?.el ?? null } : {}),
      ...(by?.group ? { triggeredByGroup: by.group } : {}),
    }
  })
}

const EFFECT_ALIASES: Record<string, AnimEffectKind> = {
  fly: 'flyIn',
  flyin: 'flyIn',
  fadein: 'fade',
  wipein: 'wipe',
  split: 'splitIn',
  zoomin: 'zoom',
  float: 'flyIn',
  floatin: 'flyIn',
  fadeout: 'fadeOut',
  flyout: 'flyOut',
  wipeout: 'wipeOut',
  zoomout: 'zoomOut',
  path: 'motionPath',
  motion: 'motionPath',
  play: 'mediaPlay',
  pause: 'mediaPause',
  stop: 'mediaStop',
}

const TRIGGER_ALIASES: Record<string, AnimTrigger> = {
  onclick: 'onClick',
  click: 'onClick',
  withprev: 'withPrev',
  withprevious: 'withPrev',
  with: 'withPrev',
  afterprev: 'afterPrev',
  afterprevious: 'afterPrev',
  after: 'afterPrev',
}

const DIRECTIONAL = new Set<AnimEffectKind>(['flyIn', 'flyOut', 'wipe', 'wipeOut'])
const CLASS_DEFAULT_EFFECT: Record<string, AnimEffectKind> = {
  entr: 'fade',
  emph: 'pulse',
  exit: 'fadeOut',
  path: 'motionPath',
  mediacall: 'mediaPlay',
}

function parseEffect(op: Op): AnimEffectKind | undefined {
  if (op.effect === undefined) return undefined
  if (typeof op.effect !== 'string') {
    throw new GuidedError(`op "${op.op}": "effect" must be one of [${ANIM_EFFECTS.join(', ')}].`)
  }
  const exact = ANIM_EFFECTS.find((e) => e === op.effect)
  if (exact) return exact
  const folded = op.effect.toLowerCase().replace(/[^a-z]/g, '')
  const loose = ANIM_EFFECTS.find((e) => e.toLowerCase() === folded) ?? EFFECT_ALIASES[folded]
  if (loose) return loose
  throw new GuidedError(
    `op "${op.op}": unknown effect ${JSON.stringify(op.effect)}. Use one of [${ANIM_EFFECTS.join(', ')}].`,
  )
}

function parseTrigger(op: Op): AnimTrigger {
  if (op.trigger === undefined) return 'onClick'
  if (typeof op.trigger === 'string') {
    const exact = ANIM_TRIGGERS.find((t) => t === op.trigger)
    if (exact) return exact
    const loose = TRIGGER_ALIASES[op.trigger.toLowerCase().replace(/[^a-z]/g, '')]
    if (loose) return loose
  }
  throw new GuidedError(
    `op "${op.op}": "trigger" must be one of [${ANIM_TRIGGERS.join(', ')}] (default onClick).`,
  )
}

function parseMs(op: Op, field: 'duration' | 'delay', fallback: number): number {
  const v = op[`${field}Ms`] ?? op[field]
  if (v === undefined) return fallback
  if (typeof v !== 'number' || !Number.isFinite(v) || v < 0) {
    throw new GuidedError(`op "${op.op}": "${field}" must be >= 0 milliseconds.`)
  }
  return Math.round(v)
}

function parseSeq(op: Op, field: string, required: boolean): number | undefined {
  const v = op[field]
  if (v === undefined) {
    if (required)
      throw new GuidedError(`op "${op.op}" needs "${field}": a 0-based timeline position.`)
    return undefined
  }
  if (typeof v !== 'number' || !Number.isInteger(v) || v < 0) {
    throw new GuidedError(`op "${op.op}": "${field}" must be a 0-based integer timeline position.`)
  }
  return v
}

/** An effect's Effect Options as an error names them: `direction: in | out (default in)`. */
function optionList(effect: AnimEffectKind): string {
  return animOptionSections(effect)
    .map((s) => `${s.id}: ${s.choices.join(' | ')} (default ${s.def})`)
    .join('; ')
}

/**
 * Effect Options as the file keeps them: the choices off their default joined by "+",
 * each from one of the effect's own lists. Undefined when every choice is the default.
 */
function parseVariant(op: Op, effect: AnimEffectKind): string | undefined {
  if (op.variant === undefined || op.variant === null) return undefined
  const sections = animOptionSections(effect)
  if (!sections.length) {
    const hint = DIRECTIONAL.has(effect) ? '; its direction goes in "direction"' : ''
    throw new GuidedError(
      `op "${op.op}": "${effect}" has no Effect Options, so it takes no "variant"${hint}.`,
    )
  }
  const choices = typeof op.variant === 'string' ? op.variant.split('+').map((c) => c.trim()) : []
  const picks: Record<string, string> = {}
  for (const choice of choices) {
    const section = sections.find((s) => s.choices.includes(choice))
    if (!section || picks[section.id] !== undefined) {
      const why = section
        ? `gives two choices for ${section.id}`
        : `${JSON.stringify(choice)} is not an option of ${effect}`
      throw new GuidedError(
        `op "${op.op}": "variant" ${JSON.stringify(op.variant)} ${why}. ${effect} takes one choice per list, joined by "+": ${optionList(effect)}.`,
      )
    }
    picks[section.id] = choice
  }
  if (!choices.length) {
    throw new GuidedError(
      `op "${op.op}": "variant" must be a string of ${effect}'s options joined by "+": ${optionList(effect)}.`,
    )
  }
  return animVariantOf(effect, picks)
}

function timelineRange(anims: SlideAnimation[]): string {
  return anims.length ? `0-${anims.length - 1}` : 'empty (no animations on this slide)'
}

interface PresetXmlInfo {
  xml: string
  cls: string
}

/** A verbatim effect <p:par> (PowerPoint-exported) must be one balanced block targeting this shape. */
function parsePresetXml(op: Op, spid: number): PresetXmlInfo | undefined {
  if (op.presetXml === undefined) return undefined
  const xml = typeof op.presetXml === 'string' ? op.presetXml.trim() : ''
  if (!/^<p:par\b[\s\S]*<\/p:par>$/.test(xml)) {
    throw new GuidedError(
      `op "${op.op}": "presetXml" must be one effect <p:par>…</p:par> block as PowerPoint writes it inside the main sequence.`,
    )
  }
  const cls = /<p:cTn\b[^>]*\bpresetClass="([^"]*)"/.exec(xml)?.[1]
  if (!cls || !/<p:cTn\b[^>]*\bpresetID="\d+"/.test(xml)) {
    throw new GuidedError(
      `op "${op.op}": "presetXml" needs a <p:cTn> with presetID and presetClass attributes.`,
    )
  }
  const spids = [...xml.matchAll(/<p:spTgt\s[^>]*\bspid="(\d+)"/g)].map((m) => Number(m[1]))
  if (!spids.length || spids.some((s) => s !== spid)) {
    throw new GuidedError(
      `op "${op.op}": every <p:spTgt spid> in "presetXml" must be ${spid} (the target element's shape id); found [${spids.join(', ')}].`,
    )
  }
  if ((xml.match(/<p:par\b/g) ?? []).length !== (xml.match(/<\/p:par>/g) ?? []).length) {
    throw new GuidedError(`op "${op.op}": "presetXml" is not balanced.`)
  }
  return { xml, cls }
}

/** The op's target: a top-level element, or with `group` a member of that group at any depth. */
function resolveTarget(ctx: OpContext, op: Op): { slide: Slide; el: SlideElement; spid: number } {
  if (op.group === undefined) {
    const { slide, el } = resolveElement(ctx, op)
    const spid = resolveAnimTarget(slide, el.id)?.spid
    if (spid == null) {
      throw new GuidedError(`op "${op.op}": element "${el.id}" has no shape id to animate.`)
    }
    return { slide, el, spid }
  }
  const { index, slide } = resolveSlide(ctx, op)
  const groupId = resolveGroup(op, index, slide.elements)
  const ref = String(op.target?.el ?? '')
  const target = resolveAnimTarget(slide, ref, groupId)
  if (!target?.el) {
    throw new GuidedError(
      `op "${op.op}": no member "${ref}" in group "${String(op.group)}" on slide ${index}; target.el is a member of that group, at any depth.`,
    )
  }
  return { slide, el: target.el, spid: target.spid }
}

function buildAnimation(op: Op, el: SlideElement, spid: number): SlideAnimation {
  const preset = parsePresetXml(op, spid)
  let effect = parseEffect(op)
  if (!effect) {
    if (!preset) {
      throw new GuidedError(
        `op "${op.op}" needs "effect": one of [${ANIM_EFFECTS.join(', ')}] (or "presetXml").`,
      )
    }
    effect = CLASS_DEFAULT_EFFECT[preset.cls] ?? 'fade'
  }
  if (op.kind !== undefined) {
    const want = String(op.kind)
    const have = animClassOf(effect)
    if (want !== have && !(want === 'motion' && have === 'path')) {
      throw new GuidedError(
        `op "${op.op}": "${effect}" is an ${have} effect, not ${want}; pick an effect of that class (${ANIM_EFFECTS.filter((e) => animClassOf(e) === want).join(', ') || 'none'}).`,
      )
    }
  }
  const anim: SlideAnimation = {
    spid,
    effect,
    trigger: parseTrigger(op),
    durationMs: parseMs(op, 'duration', animDefaultDuration(effect)),
    delayMs: parseMs(op, 'delay', 0),
  }
  if (isMediaEffect(effect)) {
    const media = el.type === 'picture' ? el.media : undefined
    if (!media) {
      throw new GuidedError(
        `op "${op.op}": "${effect}" only applies to a video or audio element; "${el.id}" is a ${el.type}.`,
      )
    }
    anim.mediaKind = media.kind
  }
  if (op.direction !== undefined) {
    const d = ANIM_DIRECTIONS.find((x) => x === op.direction)
    if (!d) {
      throw new GuidedError(
        `op "${op.op}": "direction" must be one of [${ANIM_DIRECTIONS.join(', ')}].`,
      )
    }
    if (!DIRECTIONAL.has(effect)) {
      const own = optionList(effect)
      throw new GuidedError(
        `op "${op.op}": "direction" only applies to ${[...DIRECTIONAL].join('/')}, not ${effect}${own ? `; ${effect} takes "variant" (${own})` : ''}.`,
      )
    }
    if (!animDirectionFits(effect, d)) {
      throw new GuidedError(
        `op "${op.op}": "${d}" is a flyIn/flyOut direction; ${effect} takes top, bottom, left or right.`,
      )
    }
    anim.direction = d
  }
  const variant = parseVariant(op, effect)
  if (variant) {
    if (preset) {
      throw new GuidedError(
        `op "${op.op}": "variant" cannot go with "presetXml", which is kept as it is.`,
      )
    }
    anim.variant = variant
  }
  if (op.paragraph !== undefined) {
    if (typeof op.paragraph !== 'number' || !Number.isInteger(op.paragraph) || op.paragraph < 0) {
      throw new GuidedError(`op "${op.op}": "paragraph" must be a 0-based paragraph index.`)
    }
    anim.paragraph = op.paragraph
  }
  if (op.motionPath !== undefined) {
    if (typeof op.motionPath !== 'string' || !op.motionPath.trim()) {
      throw new GuidedError(
        `op "${op.op}": "motionPath" must be an SVG-like path (M/L/C/Z, coordinates 0..1 of the slide).`,
      )
    }
    if (effect !== 'motionPath') {
      throw new GuidedError(`op "${op.op}": "motionPath" only applies to effect "motionPath".`)
    }
    anim.motionPath = op.motionPath.trim()
  }
  if (preset) anim.presetXml = preset.xml
  return anim
}

register({
  name: 'addAnimation',
  validate(op, ctx) {
    const { el, spid } = resolveTarget(ctx, op)
    buildAnimation(op, el, spid)
    parseSeq(op, 'after', false)
  },
  apply(op, ctx): OpRecord {
    const { slide, el, spid } = resolveTarget(ctx, op)
    const anim = buildAnimation(op, el, spid)
    const anims = getSlideAnimations(slide)
    const after = parseSeq(op, 'after', false)
    if (after !== undefined && after >= anims.length) {
      throw new GuidedError(
        `op "addAnimation": "after" ${after} is past the timeline (${timelineRange(anims)}); omit it to append.`,
      )
    }
    const seq = after === undefined ? anims.length : after + 1
    anims.splice(seq, 0, anim)
    setSlideAnimations(slide, anims)
    return { op, after: { seq, count: anims.length } }
  },
})

register({
  name: 'removeAnimation',
  validate(op, ctx) {
    const seq = parseSeq(op, 'seq', false)
    if (seq === undefined) {
      resolveTarget(ctx, op)
    } else {
      resolveSlide(ctx, op)
    }
  },
  apply(op, ctx): OpRecord {
    const seq = parseSeq(op, 'seq', false)
    if (seq !== undefined) {
      const { slide } = resolveSlide(ctx, op)
      const anims = getSlideAnimations(slide)
      if (seq >= anims.length) {
        throw new GuidedError(
          `op "removeAnimation": no animation at seq ${seq}; the timeline is ${timelineRange(anims)}.`,
        )
      }
      const [removed] = anims.splice(seq, 1)
      setSlideAnimations(slide, anims)
      return { op, before: removed, after: { removed: 1, count: anims.length } }
    }
    const { slide, spid } = resolveTarget(ctx, op)
    const anims = getSlideAnimations(slide)
    const kept = anims.filter((a) => a.spid !== spid)
    if (kept.length !== anims.length) setSlideAnimations(slide, kept)
    return { op, after: { removed: anims.length - kept.length, count: kept.length } }
  },
})

register({
  name: 'reorderAnimation',
  validate(op, ctx) {
    resolveSlide(ctx, op)
    parseSeq(op, 'seq', true)
    parseSeq(op, 'to', true)
  },
  apply(op, ctx): OpRecord {
    const { slide } = resolveSlide(ctx, op)
    const seq = parseSeq(op, 'seq', true)!
    const to = parseSeq(op, 'to', true)!
    const anims = getSlideAnimations(slide)
    if (seq >= anims.length || to >= anims.length) {
      throw new GuidedError(
        `op "reorderAnimation": seq/to must be inside the timeline (${timelineRange(anims)}).`,
      )
    }
    if (seq !== to) {
      const [item] = anims.splice(seq, 1)
      anims.splice(to, 0, item!)
      setSlideAnimations(slide, anims)
    }
    return { op, after: { seq: to, count: anims.length } }
  },
})
