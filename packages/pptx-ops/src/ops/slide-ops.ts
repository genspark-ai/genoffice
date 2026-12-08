/**
 * Slide- and deck-level ops: slide lifecycle (add/duplicate/paste/delete/
 * move/layout), backgrounds, transitions/animations/hidden, sections,
 * header-footer, notes/comments, find-replace, and the deck page size.
 * File dialogs, OS clipboard state, and RenderSlide rebuilding stay in the
 * IPC shims. applyTheme's document change (entry surgery) is an op; the
 * whole-deck reparse that refreshes resolved colors afterwards is a derived
 * view rebuild, not an edit, and stays in the shim.
 */
import {
  copySlideTransition,
  PAGE_MASTER_PLACEHOLDERS,
  setHandoutSetup,
  readViewSettings,
  setViewSettings,
  guidePartKind,
  parsePartGuides,
  patchSlideXml,
  samePartGuides,
  writePartGuidesXml,
  type DeckGuide,
  type ViewSettings,
  type PageOrientation,
  pageMasterPath,
  setPageMasterPlaceholder,
  applyPageHeaderFooter,
  readPageHeaderFooter,
  type PageHeaderFooter,
  type PageMasterKind,
  type PageMasterPlaceholder,
  addPicture,
  addSection,
  addSlideComment,
  applyHeaderFooter,
  applyThemeToArchive,
  readThemeScheme,
  reparseDeck,
  commitSaved,
  deleteSlide,
  deleteSlideComment,
  duplicateSlide,
  insertBlankSlide,
  insertSlideWithLayout,
  autofitGeneratedTextBoxes,
  listSlideLayouts,
  mergeSlideFromSource,
  moveSection,
  moveSlide,
  pasteSlide,
  promoteSlideBackground,
  removeSection,
  renameSection,
  replaceAllInDeck,
  replaceFontInArchive,
  readCustomShows,
  readShowSetup,
  setCustomShows,
  setShowSetup,
  type CustomShowDef,
  type ShowSetup,
  resetSlideBackground,
  resetSlideLayout,
  setSections,
  setSlideAdvanceTime,
  setSlideAnimations,
  setSlideTransitionSound,
  setSlideTransitionSoundLoop,
  setSlideBackground,
  setSlideBackgroundImage,
  setSlideBgGraphicsHidden,
  setSlideHidden,
  setSlideLayout,
  setSlideNotes,
  setSlideSize,
  setSlideTransition,
  setSlideTransitionOptions,
  ANIM_EFFECTS,
  ANIM_TRIGGERS,
  resolveTransitionKind,
  TRANSITION_KINDS,
  type SectionInfo,
  type ThemeSpec,
  type SlideAnimation,
  type SlideTransitionVariant,
  type TextElement,
} from '@genoffice/pptx-engine'
import {
  coerceBytes,
  dataUrlExt,
  GuidedError,
  register,
  requireFinite,
  requireHexColor,
  resolveAnimTarget,
  resolveSlide,
  slideDurableId,
  type Op,
  type OpContext,
  type OpRecord,
} from './registry'

// ── slide lifecycle ─────────────────────────────────────────────────────

register({
  name: 'deleteSlide',
  validate(op, ctx) {
    resolveSlide(ctx, op)
  },
  apply(op, ctx): OpRecord {
    const { index } = resolveSlide(ctx, op)
    if (!deleteSlide(ctx.opened, index)) {
      throw new GuidedError(`op "deleteSlide": slide ${index} could not be removed.`)
    }
    return { op, before: { index } }
  },
})

register({
  name: 'duplicateSlide',
  validate(op, ctx) {
    resolveSlide(ctx, op)
  },
  apply(op, ctx): OpRecord {
    const { index } = resolveSlide(ctx, op)
    const slide = duplicateSlide(ctx.opened, index, { clearText: op.clearText === true })
    if (!slide)
      throw new GuidedError(`op "duplicateSlide": slide ${index} could not be duplicated.`)
    return { op, after: { index: index + 1 } }
  },
})

register({
  name: 'addBlankSlide',
  validate(op, ctx) {
    resolveSlide(ctx, op)
  },
  apply(op, ctx): OpRecord {
    const { index } = resolveSlide(ctx, op)
    if (!insertBlankSlide(ctx.opened, index)) {
      throw new GuidedError(
        `op "addBlankSlide": a blank slide could not be inserted after ${index}.`,
      )
    }
    return { op, after: { index: index + 1 } }
  },
})

/** `layout` (gallery name, 0-based index or part path) or the legacy `layoutPath` → layout part path. */
function resolveLayoutPath(op: Op, ctx: OpContext): string {
  const layouts = listSlideLayouts(ctx.opened.archive)
  const ref = op.layout ?? op.layoutPath
  const available = () => layouts.map((l, i) => `${i}: "${l.name}"`).join(', ')
  if (typeof ref === 'number') {
    const hit = layouts[ref]
    if (!hit) {
      throw new GuidedError(
        `op "${op.op}": layout index ${ref} is out of range (0-${layouts.length - 1}). Layouts: [${available()}].`,
      )
    }
    return hit.path
  }
  if (typeof ref !== 'string' || !ref.trim()) {
    throw new GuidedError(
      `op "${op.op}" needs "layout": a layout name or 0-based index. Layouts: [${available()}].`,
    )
  }
  const byPath = layouts.find((l) => l.path === ref)
  if (byPath) return byPath.path
  const norm = ref.trim().toLowerCase()
  const byName = layouts.filter((l) => l.name.toLowerCase() === norm)
  if (byName.length === 1) return byName[0]!.path
  if (byName.length > 1) {
    throw new GuidedError(
      `op "${op.op}": ${byName.length} layouts are named "${ref}" — pass the index instead. Layouts: [${available()}].`,
    )
  }
  throw new GuidedError(`op "${op.op}": no layout "${ref}". Layouts: [${available()}].`)
}

// The new slide goes after target.slide (default: the last slide).
register({
  name: 'addSlideWithLayout',
  validate(op, ctx) {
    if (op.target?.slide !== undefined) resolveSlide(ctx, op)
    resolveLayoutPath(op, ctx)
  },
  apply(op, ctx): OpRecord {
    const index =
      op.target?.slide !== undefined
        ? resolveSlide(ctx, op).index
        : ctx.opened.deck.slides.length - 1
    const layoutPath = resolveLayoutPath(op, ctx)
    const slide = insertSlideWithLayout(ctx.opened, index, layoutPath)
    if (!slide) {
      throw new GuidedError(`op "addSlideWithLayout": layout "${layoutPath}" could not be applied.`)
    }
    return {
      op,
      created: [slideDurableId(slide)],
      after: { index: index + 1, layout: layoutPath },
    }
  },
})

// Paste a copied slide after afterIndex (raw legacy semantics — the engine
// clamps; picture mode flattens the copied slide's PNG onto the anchor slide).
// bundle/png come from the app clipboard, owned by the shim.
register({
  name: 'pasteSlide',
  validate(op) {
    if (typeof op.afterIndex !== 'number') {
      throw new GuidedError('op "pasteSlide" needs "afterIndex": the slide index to paste after.')
    }
    if (op.mode === 'picture') {
      if (typeof op.png !== 'string' || !op.png) {
        throw new GuidedError('op "pasteSlide" mode "picture" needs "png": base64 slide bitmap.')
      }
      return
    }
    if (typeof op.bundle !== 'object' || op.bundle === null) {
      throw new GuidedError('op "pasteSlide" needs "bundle": a copied slide bundle.')
    }
  },
  apply(op, ctx): OpRecord {
    const afterIndex = op.afterIndex as number
    if (op.mode === 'picture') {
      const { deck } = ctx.opened
      const anchorIndex = Math.min(Math.max(afterIndex, 0), deck.slides.length - 1)
      const slide = deck.slides[anchorIndex]
      if (!slide) throw new GuidedError('op "pasteSlide": no anchor slide for the bitmap.')
      const el = addPicture(ctx.opened, slide, {
        bytes: new Uint8Array(Buffer.from(String(op.png), 'base64')),
        ext: 'png',
        offset: { x: 0, y: 0, cx: deck.size.cx, cy: deck.size.cy },
      })
      if (!el) throw new GuidedError('op "pasteSlide": the slide bitmap could not be placed.')
      return { op, created: [el.id], after: { index: anchorIndex } }
    }
    const slide = pasteSlide(
      ctx.opened,
      afterIndex,
      op.bundle as Parameters<typeof pasteSlide>[2],
      {
        keepSourceFormatting: op.mode === 'source',
      },
    )
    if (!slide) throw new GuidedError('op "pasteSlide": the copied slide could not be pasted.')
    return { op, after: { index: ctx.opened.deck.slides.indexOf(slide) } }
  },
})

// ── insertSlidePptx ─────────────────────────────────────────────────────
// Lands one generated page: merge an extracted single-slide pptx source into the
// deck, position it, and (for regenerate) drop the page it replaces — one atomic
// action, so the landing pipeline produces OpRecords like every other edit.
// The source payload is main-process data (extractMergeSlideSource); not a model surface.
register({
  name: 'insertSlidePptx',
  validate(op, ctx) {
    const source = op.source as
      | { slideXml?: unknown; rels?: unknown; media?: unknown; layoutChain?: unknown }
      | null
      | undefined
    if (typeof source !== 'object' || source === null || typeof source.slideXml !== 'string') {
      throw new GuidedError(
        'op "insertSlidePptx" needs "source": an extracted single-slide pptx (main-process payload).',
      )
    }
    // The merge dereferences these without guards; a missing key is a TypeError
    for (const f of ['rels', 'media', 'layoutChain'] as const) {
      if (!Array.isArray(source[f])) {
        throw new GuidedError(
          `op "insertSlidePptx": "source.${f}" must be an array (may be empty).`,
        )
      }
    }
    const total = ctx.opened.deck.slides.length
    const at = op.at
    if (at != null && (typeof at !== 'number' || !Number.isInteger(at) || at < 0 || at > total)) {
      throw new GuidedError(`op "insertSlidePptx": "at" is out of range (0-${total}).`)
    }
    if (op.replace && (typeof at !== 'number' || at >= total)) {
      throw new GuidedError(
        'op "insertSlidePptx": "replace" needs "at" pointing at an existing slide.',
      )
    }
  },
  apply(op, ctx): OpRecord {
    const opened = ctx.opened
    const total = opened.deck.slides.length
    const slide = mergeSlideFromSource(
      opened,
      op.source as Parameters<typeof mergeSlideFromSource>[1],
    )
    if (!slide) throw new GuidedError('op "insertSlidePptx": the source page could not be merged.')
    promoteSlideBackground(slide, opened.deck.size)
    autofitGeneratedTextBoxes(slide)
    const at = op.at as number | undefined
    // The merge appends at index=total; move into place, then (replace) drop the displaced old page
    if (at != null && at < total && !moveSlide(opened, total, at)) {
      throw new GuidedError('op "insertSlidePptx": positioning the new page failed.')
    }
    if (op.replace && !deleteSlide(opened, (at as number) + 1)) {
      throw new GuidedError('op "insertSlidePptx": removing the replaced page failed.')
    }
    return { op, created: [slideDurableId(slide)], after: { index: at ?? total } }
  },
})

register({
  name: 'moveSlide',
  validate(op, ctx) {
    resolveSlide(ctx, op)
    if (typeof op.to !== 'number')
      throw new GuidedError('op "moveSlide" needs "to": a slide index.')
  },
  apply(op, ctx): OpRecord {
    const { index } = resolveSlide(ctx, op)
    if (!moveSlide(ctx.opened, index, op.to as number)) {
      throw new GuidedError(`op "moveSlide": cannot move slide ${index} to ${op.to}.`)
    }
    return { op, before: { index }, after: { index: op.to } }
  },
})

register({
  name: 'setSlideLayout',
  validate(op, ctx) {
    resolveSlide(ctx, op)
    if (op.layout != null || op.layoutPath != null) resolveLayoutPath(op, ctx)
  },
  apply(op, ctx): OpRecord {
    const { index } = resolveSlide(ctx, op)
    const layoutPath =
      op.layout != null || op.layoutPath != null ? resolveLayoutPath(op, ctx) : null
    const ok = layoutPath
      ? setSlideLayout(ctx.opened, index, layoutPath)
      : resetSlideLayout(ctx.opened, index)
    if (!ok) {
      throw new GuidedError(
        `op "setSlideLayout": layout ${layoutPath ? `"${layoutPath}"` : '(reset)'} could not be applied to slide ${index}.`,
      )
    }
    return { op, after: layoutPath }
  },
})

register({
  name: 'setSlideSize',
  validate(op) {
    if (
      typeof op.cx !== 'number' ||
      typeof op.cy !== 'number' ||
      !Number.isFinite(op.cx) ||
      !Number.isFinite(op.cy) ||
      op.cx <= 0 ||
      op.cy <= 0
    ) {
      throw new GuidedError('op "setSlideSize" needs "cx"/"cy" (EMU).')
    }
  },
  apply(op, ctx): OpRecord {
    const before = { ...ctx.opened.deck.size }
    if (!setSlideSize(ctx.opened, op.cx as number, op.cy as number)) {
      throw new GuidedError('op "setSlideSize": the deck size could not be changed.')
    }
    return { op, before, after: { cx: op.cx, cy: op.cy } }
  },
})

// ── background ──────────────────────────────────────────────────────────

/**
 * Full-page "backdrop" rectangles: design templates often use a text-free solid
 * rectangle covering the whole page as background; changing only the page
 * background would be hidden behind them — so repaint such rectangles along
 * with the background, or make them transparent when the new background is a
 * picture.
 */
function repaintFullBleedBackdrops(
  ctx: { opened: { deck: { size: { cx: number; cy: number } } } },
  slide: { elements: unknown[] },
  fill:
    | { type: 'solid'; color: string }
    | {
        type: 'gradient'
        stops: Array<{ pos: number; color: string }>
        angle?: number
        path?: 'circle'
      }
    | { type: 'none' },
): void {
  const size = ctx.opened.deck.size
  for (const raw of slide.elements) {
    const el = raw as TextElement
    if (el.type !== 'shape' && el.type !== 'text') continue
    const fillType = el.fill?.type
    if (fillType !== 'solid' && fillType !== 'gradient') continue
    if (el.text?.paragraphs.some((p) => p.runs.some((r) => r.text.trim()))) continue
    const { x, y, cx, cy } = el.transform.offset
    const coversX = x <= size.cx * 0.05 && x + cx >= size.cx * 0.95
    const coversY = y <= size.cy * 0.05 && y + cy >= size.cy * 0.95
    if (!coversX || !coversY) continue
    el.fill = fill
    el.dirtyFill = true
  }
}

// One slide per op; multi-slide "apply to all" fans out to N ops in one
// transaction. Image backgrounds report the landed media part in
// after.mediaPath so later ops in the same batch reuse it (one part, N rels).
register({
  name: 'setBackground',
  validate(op, ctx) {
    resolveSlide(ctx, op)
    const kind = op.kind
    if (kind === 'solid') {
      requireHexColor(op.color, 'setBackground', 'color')
    } else if (kind === 'gradient') {
      requireHexColor(op.from, 'setBackground', 'from')
      requireHexColor(op.to, 'setBackground', 'to')
      if (op.angleDeg !== undefined) requireFinite(op.angleDeg, 'setBackground', 'angleDeg')
    } else if (kind === 'image') {
      const source = op.source as
        { bytes?: unknown; ext?: unknown; mediaPath?: unknown } | undefined
      if (!source || (!source.bytes && !source.mediaPath)) {
        throw new GuidedError(
          'op "setBackground" image needs "source": {bytes, ext} or {mediaPath}.',
        )
      }
      if (source.bytes != null) {
        if (typeof source.ext !== 'string' || !source.ext) {
          const hint = dataUrlExt(source.bytes)
          if (hint) source.ext = hint
        }
        source.bytes = coerceBytes(source.bytes, 'setBackground', 'source.bytes')
        if (typeof source.ext !== 'string' || !source.ext) {
          throw new GuidedError('op "setBackground" image needs "source.ext".')
        }
      }
    } else if (kind !== 'reset' && kind !== 'graphics') {
      throw new GuidedError('op "setBackground" needs "kind": solid/gradient/image/reset/graphics.')
    }
  },
  apply(op, ctx): OpRecord {
    const { slide } = resolveSlide(ctx, op)
    if (op.kind === 'solid') {
      setSlideBackground(ctx.opened, slide, String(op.color))
      repaintFullBleedBackdrops(ctx, slide, { type: 'solid', color: String(op.color) })
      return { op, after: { kind: 'solid' } }
    }
    if (op.kind === 'gradient') {
      const stops = [
        { pos: 0, color: String(op.from) },
        { pos: 1, color: String(op.to) },
      ]
      const angle = Math.round(((op.angleDeg as number | undefined) ?? 0) * 60000)
      setSlideBackground(ctx.opened, slide, {
        stops,
        ...(op.radial ? { radial: true } : { angle }),
      })
      repaintFullBleedBackdrops(ctx, slide, {
        type: 'gradient',
        stops,
        ...(op.radial ? { path: 'circle' as const } : { angle }),
      })
      return { op, after: { kind: 'gradient' } }
    }
    if (op.kind === 'image') {
      const used = setSlideBackgroundImage(
        ctx.opened,
        slide,
        op.source as Parameters<typeof setSlideBackgroundImage>[2],
        op.tile === true,
      )
      if (!used) throw new GuidedError('op "setBackground": the image could not be landed.')
      repaintFullBleedBackdrops(ctx, slide, { type: 'none' })
      return { op, after: { kind: 'image', mediaPath: used } }
    }
    if (op.kind === 'reset') {
      resetSlideBackground(ctx.opened, slide)
      return { op, after: { kind: 'reset' } }
    }
    setSlideBgGraphicsHidden(ctx.opened, slide, op.hidden === true)
    return { op, after: { kind: 'graphics', hidden: op.hidden === true } }
  },
})

// ── per-slide toggles ───────────────────────────────────────────────────

register({
  name: 'setHidden',
  validate(op, ctx) {
    resolveSlide(ctx, op)
  },
  apply(op, ctx): OpRecord {
    const { slide } = resolveSlide(ctx, op)
    setSlideHidden(slide, op.hidden === true)
    return { op, after: op.hidden === true }
  },
})

register({
  name: 'setTransition',
  validate(op, ctx) {
    resolveSlide(ctx, op)
    // An unmapped kind would serialize as literal element text ("undefined")
    if (!resolveTransitionKind(String(op.kind))) {
      throw new GuidedError(
        `op "setTransition" needs "kind": one of [${TRANSITION_KINDS.join(', ')}].`,
      )
    }
  },
  apply(op, ctx): OpRecord {
    const { slide } = resolveSlide(ctx, op)
    // a variant the kind does not have is dropped: the kind's own default is written
    const { kind, variant } = resolveTransitionKind(String(op.kind), op.variant as string)!
    setSlideTransition(slide, kind, variant)
    return { op, after: op.kind }
  },
})

register({
  name: 'copyTransition',
  validate(op, ctx) {
    resolveSlide(ctx, op)
    if (!Number.isInteger(op.from) || !ctx.opened.deck.slides[op.from as number]) {
      throw new GuidedError('op "copyTransition" needs "from": the index of an existing slide.')
    }
  },
  apply(op, ctx): OpRecord {
    const { slide } = resolveSlide(ctx, op)
    copySlideTransition(ctx.opened.deck.slides[op.from as number]!, slide)
    return { op, after: true }
  },
})

register({
  name: 'setTransitionOptions',
  validate(op, ctx) {
    resolveSlide(ctx, op)
    if (
      op.durationMs !== undefined &&
      (typeof op.durationMs !== 'number' || !Number.isFinite(op.durationMs) || op.durationMs < 0)
    ) {
      throw new GuidedError(
        'op "setTransitionOptions" needs "durationMs": non-negative milliseconds.',
      )
    }
  },
  apply(op, ctx): OpRecord {
    const { slide } = resolveSlide(ctx, op)
    setSlideTransitionOptions(slide, {
      ...(typeof op.variant === 'string' ? { variant: op.variant as SlideTransitionVariant } : {}),
      ...(typeof op.durationMs === 'number' ? { durationMs: Math.round(op.durationMs) } : {}),
      ...(typeof op.advanceOnClick === 'boolean' ? { advanceOnClick: op.advanceOnClick } : {}),
    })
    return { op, after: true }
  },
})

register({
  name: 'setTransitionSound',
  validate(op, ctx) {
    resolveSlide(ctx, op)
    const sound = op.sound as { name?: unknown; wavBase64?: unknown } | string | undefined
    if (sound === undefined && typeof op.loop === 'boolean') return
    if (sound === 'none' || sound === 'stop') return
    if (
      !sound ||
      typeof sound !== 'object' ||
      typeof sound.name !== 'string' ||
      !sound.name ||
      typeof sound.wavBase64 !== 'string' ||
      // every WAV opens with RIFF
      !sound.wavBase64.startsWith('UklGR')
    ) {
      throw new GuidedError(
        'op "setTransitionSound" needs "sound": "none", "stop", or {name, wavBase64} with a WAV file; or "loop": true/false for the sound already set.',
      )
    }
  },
  apply(op, ctx): OpRecord {
    const { index, slide } = resolveSlide(ctx, op)
    if (op.sound === undefined) {
      if (!setSlideTransitionSoundLoop(slide, op.loop as boolean)) {
        throw new GuidedError(
          'op "setTransitionSound": "loop" changes nothing (no sound on the slide, or already so).',
        )
      }
      return { op, after: { loop: op.loop } }
    }
    const sound = op.sound as { name: string; wavBase64: string } | 'none' | 'stop'
    const changed = setSlideTransitionSound(
      ctx.opened,
      index,
      typeof sound === 'string'
        ? { kind: sound }
        : {
            kind: 'file',
            name: sound.name,
            bytes: new Uint8Array(Buffer.from(sound.wavBase64, 'base64')),
          },
    )
    if (!changed) throw new GuidedError('op "setTransitionSound": nothing changed (same sound).')
    return { op, after: typeof sound === 'string' ? sound : sound.name }
  },
})

register({
  name: 'setAdvanceTime',
  validate(op, ctx) {
    resolveSlide(ctx, op)
    // advTm is xsd:unsignedInt — negatives/NaN would land verbatim
    if (op.ms !== null && (typeof op.ms !== 'number' || !Number.isFinite(op.ms) || op.ms < 0)) {
      throw new GuidedError(
        'op "setAdvanceTime" needs "ms": non-negative milliseconds, or null to clear.',
      )
    }
  },
  apply(op, ctx): OpRecord {
    const { slide } = resolveSlide(ctx, op)
    setSlideAdvanceTime(slide, op.ms == null ? null : Math.round(op.ms as number))
    return { op, after: op.ms }
  },
})

/** A kept effect block may only aim at the shape its item names. */
const targetsOnly = (presetXml: string, spid: number): boolean =>
  [...presetXml.matchAll(/<p:spTgt\s[^>]*\bspid="(\d+)"/g)].every((m) => Number(m[1]) === spid)

const groupRef = (v: unknown): string | undefined => (typeof v === 'string' && v ? v : undefined)

// sourceId → spid mapping happens here (model concern): animations address
// shapes by spid in <p:timing>, but callers speak element ids.
register({
  name: 'setAnimations',
  validate(op, ctx) {
    resolveSlide(ctx, op)
    if (!Array.isArray(op.items)) throw new GuidedError('op "setAnimations" needs "items".')
    for (const [i, raw] of (op.items as Array<Record<string, unknown>>).entries()) {
      if (typeof raw?.sourceId !== 'string' || !raw.sourceId) {
        throw new GuidedError(`op "setAnimations": items[${i}] needs "sourceId": an element id.`)
      }
      if (!ANIM_EFFECTS.includes(raw.effect as (typeof ANIM_EFFECTS)[number])) {
        throw new GuidedError(
          `op "setAnimations": items[${i}].effect must be one of [${ANIM_EFFECTS.join(', ')}].`,
        )
      }
      if (!ANIM_TRIGGERS.includes(raw.trigger as (typeof ANIM_TRIGGERS)[number])) {
        throw new GuidedError(
          `op "setAnimations": items[${i}].trigger must be one of [${ANIM_TRIGGERS.join(', ')}].`,
        )
      }
      for (const f of ['durationMs', 'delayMs'] as const) {
        if (
          typeof raw[f] !== 'number' ||
          !Number.isFinite(raw[f] as number) ||
          (raw[f] as number) < 0
        ) {
          throw new GuidedError(`op "setAnimations": items[${i}].${f} must be >= 0 milliseconds.`)
        }
      }
      if (raw.triggerId != null) {
        if (typeof raw.triggerId !== 'string' || !raw.triggerId) {
          throw new GuidedError(
            `op "setAnimations": items[${i}].triggerId must be an element id on the slide.`,
          )
        }
        if (String(raw.effect).startsWith('media')) {
          throw new GuidedError(
            `op "setAnimations": items[${i}] is a media effect; "triggerId" is for entrance, emphasis, exit and motion path effects.`,
          )
        }
      }
    }
  },
  apply(op, ctx): OpRecord {
    const { slide } = resolveSlide(ctx, op)
    const anims: SlideAnimation[] = []
    const unresolved: string[] = []
    for (const raw of op.items as Array<Record<string, unknown>>) {
      // Refs resolve like every other op — durable e_<guid8>/e_<cNvPr id> included,
      // and a member of a group by its top-level group's id.
      // Silent dropping is not an option: a full-replace op that drops every item
      // would wipe the slide's existing animations while reporting success.
      const target = resolveAnimTarget(slide, String(raw.sourceId), groupRef(raw.groupId))
      if (!target) {
        unresolved.push(String(raw.sourceId))
        continue
      }
      const { spid, el } = target
      let triggerSpid: number | null = null
      if (raw.triggerId != null) {
        const by = resolveAnimTarget(slide, String(raw.triggerId), groupRef(raw.triggerGroupId))
        if (!by) {
          unresolved.push(String(raw.triggerId))
          continue
        }
        triggerSpid = by.spid
      }
      anims.push({
        spid,
        effect: raw.effect as SlideAnimation['effect'],
        trigger: raw.trigger as SlideAnimation['trigger'],
        durationMs: Math.max(0, Math.round(raw.durationMs as number)),
        delayMs: Math.max(0, Math.round(raw.delayMs as number)),
        ...(raw.motionPath != null
          ? { motionPath: raw.motionPath as SlideAnimation['motionPath'] }
          : {}),
        ...(typeof raw.pathPreset === 'number' ? { pathPreset: raw.pathPreset } : {}),
        ...(raw.pathLocked === true ? { pathLocked: true } : {}),
        ...(raw.paragraph != null ? { paragraph: raw.paragraph as number } : {}),
        ...(typeof raw.direction === 'string'
          ? { direction: raw.direction as SlideAnimation['direction'] }
          : {}),
        ...(typeof raw.variant === 'string' && raw.variant ? { variant: raw.variant } : {}),
        ...(typeof raw.presetXml === 'string' && targetsOnly(raw.presetXml, spid)
          ? { presetXml: raw.presetXml }
          : {}),
        ...(el?.type === 'picture' && el.media ? { mediaKind: el.media.kind } : {}),
        ...(triggerSpid != null ? { triggerSpid } : {}),
      })
    }
    if (unresolved.length) {
      throw new GuidedError(
        `op "setAnimations": no element ${unresolved.map((u) => `"${u}"`).join(', ')} on the slide. Available: [${slide.elements.map((x) => x.id).join(', ')}]; a member of a group takes "groupId" (or "triggerGroupId"): the top-level group's id.`,
      )
    }
    setSlideAnimations(slide, anims)
    return { op, after: { count: anims.length } }
  },
})

// ── deck-level ──────────────────────────────────────────────────────────

register({
  name: 'findReplace',
  validate(op) {
    if (typeof op.find !== 'string' || !op.find) {
      throw new GuidedError('op "findReplace" needs "find": a non-empty search string.')
    }
    if (typeof op.replace !== 'string') throw new GuidedError('op "findReplace" needs "replace".')
  },
  apply(op, ctx): OpRecord {
    const { count, changedSlides } = replaceAllInDeck(
      ctx.opened.deck,
      String(op.find),
      String(op.replace),
      {
        matchCase: op.matchCase as boolean | undefined,
        firstOnly: op.firstOnly as boolean | undefined,
        slideIndex: op.slideIndex as number | undefined,
        elementId: op.elementId as string | undefined,
      },
    )
    if (!count) {
      throw new GuidedError(`op "findReplace": "${op.find}" was not found anywhere in the deck.`)
    }
    return { op, after: { count, changedSlides } }
  },
})

const THEME_COLOR_SLOTS = [
  'dk1',
  'lt1',
  'dk2',
  'lt2',
  'accent1',
  'accent2',
  'accent3',
  'accent4',
  'accent5',
  'accent6',
  'hlink',
  'folHlink',
] as const

// Entry surgery like applyTheme: unsaved edits are baked first, and the shim
// reparses the deck afterwards so resolved fonts refresh.
register({
  name: 'replaceFont',
  validate(op) {
    if (typeof op.from !== 'string' || !op.from) {
      throw new GuidedError('op "replaceFont" needs "from": the font to replace.')
    }
    if (typeof op.to !== 'string' || !op.to.trim()) {
      throw new GuidedError('op "replaceFont" needs "to": the font to use instead.')
    }
    if (op.from === op.to) {
      throw new GuidedError('op "replaceFont": "from" and "to" are the same font.')
    }
  },
  apply(op, ctx): OpRecord {
    commitSaved(ctx.opened)
    const r = replaceFontInArchive(ctx.opened, op.from as string, (op.to as string).trim())
    if (r.changedSlides.length === 0 && r.themes === 0 && r.otherParts === 0) {
      throw new GuidedError(`op "replaceFont": nothing in the deck uses "${op.from}".`)
    }
    return { op, after: r }
  },
})

// A variant keeps the theme and swaps its colours: only the theme parts'
// clrScheme is rewritten — no explicit colour is remapped, no background added.
register({
  name: 'setThemeColors',
  validate(op) {
    if (typeof op.name !== 'string' || !op.name) {
      throw new GuidedError('op "setThemeColors" needs "name": the colour scheme name.')
    }
    const colors = op.colors as Record<string, unknown> | undefined
    for (const k of THEME_COLOR_SLOTS) {
      const v = colors?.[k]
      if (typeof v !== 'string' || !/^#?[0-9a-fA-F]{6}$/.test(v.trim())) {
        throw new GuidedError(`op "setThemeColors": colors.${k} must be a "#RRGGBB" string.`)
      }
    }
  },
  apply(op, ctx): OpRecord {
    const colors = op.colors as Record<string, string>
    const hex = (c: string) => c.trim().replace(/^#/, '').toUpperCase()
    // sysClr slots become srgbClr on a rewrite, so compare colours, not the XML
    const current = readThemeScheme(ctx.opened)
    if (
      !current ||
      (current.name === op.name &&
        THEME_COLOR_SLOTS.every((k) => current.colors[k] === hex(colors[k]!)))
    ) {
      throw new GuidedError(
        current
          ? 'op "setThemeColors": the deck already has these theme colours.'
          : 'op "setThemeColors": the deck has no theme colour scheme to replace.',
      )
    }
    commitSaved(ctx.opened)
    const patched = applyThemeToArchive(ctx.opened, { name: op.name as string, colors })
    return { op, after: { patched } }
  },
})

register({
  name: 'setShowSetup',
  validate(op) {
    const s = op.setup as Partial<ShowSetup> | undefined
    if (typeof s !== 'object' || s === null) {
      throw new GuidedError('op "setShowSetup" needs "setup".')
    }
    for (const name of ['loop', 'showNarration', 'showAnimation', 'useTimings'] as const) {
      if (typeof s[name] !== 'boolean') {
        throw new GuidedError(`op "setShowSetup": "setup.${name}" must be true or false.`)
      }
    }
    const r = s.range
    if (
      r != null &&
      !(Number.isInteger(r.start) && Number.isInteger(r.end) && r.start >= 1 && r.end >= r.start)
    ) {
      throw new GuidedError('op "setShowSetup": "setup.range" needs 1-based "start" <= "end".')
    }
    if (s.customShow != null && !(Number.isInteger(s.customShow) && s.customShow >= 0)) {
      throw new GuidedError('op "setShowSetup": "setup.customShow" is the id of a custom show.')
    }
    if (s.customShow != null && r != null) {
      throw new GuidedError(
        'op "setShowSetup": give "setup.range" or "setup.customShow", not both.',
      )
    }
    if (s.type != null && !['speaker', 'window', 'kiosk'].includes(s.type)) {
      throw new GuidedError('op "setShowSetup": "setup.type" is "speaker", "window" or "kiosk".')
    }
  },
  apply(op, ctx): OpRecord {
    const s = op.setup as ShowSetup
    const now = readShowSetup(ctx.opened)
    const setup: ShowSetup = {
      ...s,
      range: s.range ?? null,
      customShow: s.customShow ?? null,
      type: s.type ?? now.type,
    }
    if (
      setup.customShow !== null &&
      !readCustomShows(ctx.opened).some((show) => show.id === setup.customShow)
    ) {
      throw new GuidedError(`op "setShowSetup": no custom show has id ${setup.customShow}.`)
    }
    if (!setShowSetup(ctx.opened, setup)) {
      throw new GuidedError('op "setShowSetup": nothing changed (same settings as before).')
    }
    return { op, after: setup }
  },
})

register({
  name: 'setViewSettings',
  validate(op) {
    if (op.snapToGrid !== undefined && typeof op.snapToGrid !== 'boolean') {
      throw new GuidedError('op "setViewSettings": "snapToGrid" must be true or false.')
    }
    const spacing = op.gridSpacing
    if (spacing !== undefined && !(typeof spacing === 'number' && spacing > 0)) {
      throw new GuidedError('op "setViewSettings": "gridSpacing" is a positive number of EMU.')
    }
    const guides = op.guides
    if (
      guides !== undefined &&
      !(
        Array.isArray(guides) &&
        guides.every(
          (g: Partial<DeckGuide> | null) =>
            !!g &&
            (g.orient === 'horz' || g.orient === 'vert') &&
            typeof g.pos === 'number' &&
            Number.isFinite(g.pos),
        )
      )
    ) {
      throw new GuidedError(
        'op "setViewSettings": "guides" is a list of {orient:"horz"|"vert",pos} with pos in EMU.',
      )
    }
    if ([op.snapToGrid, spacing, guides].every((v) => v === undefined)) {
      throw new GuidedError(
        'op "setViewSettings" needs "snapToGrid", "gridSpacing" or "guides" (whether guides show is not kept in the file).',
      )
    }
  },
  apply(op, ctx): OpRecord {
    const patch: Partial<Omit<ViewSettings, 'showGuides'>> = {
      ...(op.snapToGrid !== undefined ? { snapToGrid: op.snapToGrid as boolean } : {}),
      ...(op.gridSpacing !== undefined ? { gridSpacing: op.gridSpacing as number } : {}),
      ...(op.guides !== undefined ? { guides: op.guides as DeckGuide[] } : {}),
    }
    if (!setViewSettings(ctx.opened, patch)) {
      throw new GuidedError('op "setViewSettings": nothing changed (same settings as before).')
    }
    return { op, after: readViewSettings(ctx.opened) }
  },
})

const isGuideList = (guides: unknown): guides is DeckGuide[] =>
  Array.isArray(guides) &&
  guides.every(
    (g: Partial<DeckGuide> | null) =>
      !!g &&
      (g.orient === 'horz' || g.orient === 'vert') &&
      typeof g.pos === 'number' &&
      Number.isFinite(g.pos),
  )

register({
  name: 'setPartGuides',
  validate(op, ctx) {
    const part = op.part
    if (typeof part !== 'string' || !guidePartKind(part) || !ctx.opened.archive.has(part)) {
      throw new GuidedError(
        'op "setPartGuides": "part" is the path of a slide master or slide layout of the deck.',
      )
    }
    if (!isGuideList(op.guides)) {
      throw new GuidedError(
        'op "setPartGuides": "guides" is a list of {orient:"horz"|"vert",pos} with pos in EMU.',
      )
    }
  },
  apply(op, ctx): OpRecord {
    const part = op.part as string
    const kind = guidePartKind(part)!
    const guides = op.guides as DeckGuide[]
    const { archive } = ctx.opened
    // a model of the part open in this transaction (the master view's) keeps the list in its tail
    const model = ctx.parts.get(part)
    const before = model ? patchSlideXml(model) : (archive.readText(part) ?? '')
    if (samePartGuides(parsePartGuides(before, kind), guides, kind)) {
      throw new GuidedError('op "setPartGuides": nothing changed (same guides as before).')
    }
    if (model) {
      model.bodySuffix = writePartGuidesXml(model.bodySuffix, kind, guides)
      model.originalXml = writePartGuidesXml(model.originalXml, kind, guides)
      ctx.touchedParts.add(part)
    }
    const next = model ? patchSlideXml(model) : writePartGuidesXml(before, kind, guides)
    archive.entries.set(part, Buffer.from(next, 'utf8'))
    return { op, after: { guides: parsePartGuides(next, kind) } }
  },
})

register({
  name: 'setMasterPlaceholder',
  validate(op) {
    const kind = op.master as PageMasterKind
    if (kind !== 'notes' && kind !== 'handout') {
      throw new GuidedError('op "setMasterPlaceholder": "master" is "notes" or "handout".')
    }
    const types = PAGE_MASTER_PLACEHOLDERS[kind]
    if (!types.includes(op.placeholder as PageMasterPlaceholder)) {
      throw new GuidedError(
        `op "setMasterPlaceholder": "placeholder" is one of [${types.join(', ')}] on the ${kind} master.`,
      )
    }
    if (typeof op.visible !== 'boolean') {
      throw new GuidedError('op "setMasterPlaceholder": "visible" must be true or false.')
    }
  },
  apply(op, ctx): OpRecord {
    const kind = op.master as PageMasterKind
    const { archive } = ctx.opened
    const changed = setPageMasterPlaceholder(
      archive,
      kind,
      op.placeholder as PageMasterPlaceholder,
      op.visible as boolean,
    )
    if (!changed) {
      throw new GuidedError(
        `op "setMasterPlaceholder": the ${kind} master already ${op.visible ? 'shows' : 'hides'} "${String(op.placeholder)}".`,
      )
    }
    // the part's bytes changed under any model of it parsed earlier in the transaction
    const path = pageMasterPath(archive, kind)
    if (path) {
      ctx.parts.delete(path)
      ctx.touchedParts.delete(path)
    }
    return { op, after: op.visible }
  },
})

register({
  name: 'applyPageHeaderFooter',
  validate(op) {
    const s = op.settings as Partial<PageHeaderFooter> | null | undefined
    if (typeof s !== 'object' || s === null) {
      throw new GuidedError('op "applyPageHeaderFooter" needs "settings".')
    }
    for (const key of ['header', 'footer', 'date'] as const) {
      if (s[key] !== null && typeof s[key] !== 'string') {
        throw new GuidedError(
          `op "applyPageHeaderFooter": "settings.${key}" is the text, or null to leave it off the pages.`,
        )
      }
    }
    if (typeof s.pageNumber !== 'boolean') {
      throw new GuidedError(
        'op "applyPageHeaderFooter": "settings.pageNumber" must be true or false.',
      )
    }
  },
  apply(op, ctx): OpRecord {
    const { archive } = ctx.opened
    if (!applyPageHeaderFooter(archive, op.settings as PageHeaderFooter)) {
      throw new GuidedError(
        'op "applyPageHeaderFooter": nothing changed (same settings as before).',
      )
    }
    // the parts' bytes changed under any model of them parsed earlier in the transaction
    for (const kind of ['notes', 'handout'] as const) {
      const path = pageMasterPath(archive, kind)
      if (path) {
        ctx.parts.delete(path)
        ctx.touchedParts.delete(path)
      }
    }
    return { op, after: readPageHeaderFooter(archive) }
  },
})

register({
  name: 'setHandoutSetup',
  validate(op) {
    const o = op.orientation
    if (o !== 'portrait' && o !== 'landscape') {
      throw new GuidedError('op "setHandoutSetup": "orientation" is "portrait" or "landscape".')
    }
  },
  apply(op, ctx): OpRecord {
    const setup = { orientation: op.orientation as PageOrientation }
    if (!setHandoutSetup(ctx.opened, setup)) {
      throw new GuidedError('op "setHandoutSetup": nothing changed (same settings as before).')
    }
    // a turned page rewrites the masters under any model parsed earlier in the transaction
    for (const kind of ['notes', 'handout'] as const) {
      const path = pageMasterPath(ctx.opened.archive, kind)
      if (path) {
        ctx.parts.delete(path)
        ctx.touchedParts.delete(path)
      }
    }
    return { op, after: setup }
  },
})

register({
  name: 'setCustomShows',
  validate(op) {
    const shows = op.shows as Partial<CustomShowDef>[] | undefined
    if (!Array.isArray(shows)) throw new GuidedError('op "setCustomShows" needs "shows".')
    const ids = new Set<number>()
    for (const show of shows) {
      if (!Number.isInteger(show.id) || show.id! < 0 || ids.has(show.id!)) {
        throw new GuidedError('op "setCustomShows": each show needs its own whole-number "id".')
      }
      ids.add(show.id!)
      if (typeof show.name !== 'string' || !show.name.trim()) {
        throw new GuidedError('op "setCustomShows": each show needs a "name".')
      }
      if (!Array.isArray(show.slideIndexes) || !show.slideIndexes.every(Number.isInteger)) {
        throw new GuidedError('op "setCustomShows": "slideIndexes" is a list of slide indexes.')
      }
    }
  },
  apply(op, ctx): OpRecord {
    const count = ctx.opened.deck.slides.length
    // a show with no slides is not kept
    const shows = (op.shows as CustomShowDef[])
      .map((show) => ({
        id: show.id,
        name: show.name,
        slideIndexes: show.slideIndexes.filter((index) => index >= 0 && index < count),
      }))
      .filter((show) => show.slideIndexes.length > 0)
    const setup = readShowSetup(ctx.opened)
    const dropped = setup.customShow !== null && !shows.some((s) => s.id === setup.customShow)
    const changed = setCustomShows(ctx.opened, shows)
    // the show Set Up Show names is gone: the deck plays all its slides again
    if (dropped) setShowSetup(ctx.opened, { ...setup, customShow: null })
    if (!changed) throw new GuidedError('op "setCustomShows": nothing changed (same shows).')
    return { op, after: shows }
  },
})

register({
  name: 'applyHeaderFooter',
  validate(op) {
    if (typeof op.settings !== 'object' || op.settings === null) {
      throw new GuidedError('op "applyHeaderFooter" needs "settings".')
    }
  },
  apply(op, ctx): OpRecord {
    if (!applyHeaderFooter(ctx.opened, op.settings as Parameters<typeof applyHeaderFooter>[1])) {
      throw new GuidedError('op "applyHeaderFooter": nothing changed (same settings as before).')
    }
    return { op, after: op.settings }
  },
})

// ── sections ────────────────────────────────────────────────────────────

const sectionOp = (
  name: string,
  applyFn: (op: Op, ctx: { opened: Parameters<typeof setSections>[0] }) => unknown,
  needs?: (op: Op) => void,
): void =>
  register({
    name,
    validate(op) {
      needs?.(op)
    },
    apply(op, ctx): OpRecord {
      const r = applyFn(op, ctx)
      if (!r) throw new GuidedError(`op "${name}": the section change was rejected.`)
      return { op, after: r }
    },
  })

sectionOp(
  'setSections',
  (op, ctx) => {
    setSections(ctx.opened, op.sections as SectionInfo[])
    return true
  },
  (op) => {
    if (!Array.isArray(op.sections)) throw new GuidedError('op "setSections" needs "sections".')
  },
)
sectionOp('addSection', (op, ctx) =>
  addSection(ctx.opened, op.atSlideIndex as number, op.name as string),
)
sectionOp('renameSection', (op, ctx) =>
  renameSection(ctx.opened, op.id as string, op.name as string),
)
sectionOp('removeSection', (op, ctx) =>
  removeSection(ctx.opened, op.id as string, { keepSlides: true }),
)
sectionOp('moveSection', (op, ctx) =>
  moveSection(ctx.opened, op.id as string, op.dir as 'up' | 'down'),
)

// ── notes / comments ────────────────────────────────────────────────────

register({
  name: 'setNotes',
  validate(op, ctx) {
    resolveSlide(ctx, op)
    if (typeof op.text !== 'string') throw new GuidedError('op "setNotes" needs "text".')
  },
  apply(op, ctx): OpRecord {
    const { index } = resolveSlide(ctx, op)
    if (!setSlideNotes(ctx.opened, index, String(op.text))) {
      throw new GuidedError(`op "setNotes": notes for slide ${index} could not be written.`)
    }
    return { op, after: op.text }
  },
})

register({
  name: 'addComment',
  validate(op, ctx) {
    resolveSlide(ctx, op)
    if (typeof op.text !== 'string' || !op.text)
      throw new GuidedError('op "addComment" needs "text".')
    if (typeof op.author !== 'string' || !op.author)
      throw new GuidedError('op "addComment" needs "author".')
  },
  apply(op, ctx): OpRecord {
    const { index } = resolveSlide(ctx, op)
    const added = addSlideComment(ctx.opened, index, {
      author: String(op.author),
      text: String(op.text),
    })
    if (!added)
      throw new GuidedError(`op "addComment": the comment could not be added to slide ${index}.`)
    return { op, after: added }
  },
})

register({
  name: 'deleteComment',
  validate(op, ctx) {
    resolveSlide(ctx, op)
    if (typeof op.authorId !== 'number' || typeof op.idx !== 'number') {
      throw new GuidedError('op "deleteComment" needs "authorId" and "idx".')
    }
  },
  apply(op, ctx): OpRecord {
    const { index } = resolveSlide(ctx, op)
    if (
      !deleteSlideComment(ctx.opened, index, {
        authorId: op.authorId as number,
        idx: op.idx as number,
      })
    ) {
      throw new GuidedError(
        `op "deleteComment": no comment (author ${op.authorId}, #${op.idx}) on slide ${index}.`,
      )
    }
    return { op }
  },
})

// ── applyTheme ──────────────────────────────────────────────────────────
// Theme swap as entry surgery: bake unsaved edits first (dirty slices saved
// later would overwrite the surgery), then patch the theme parts. Slides keep
// their authored colors, fonts and backgrounds, as in PowerPoint. The reparse
// that refreshes resolved colors afterwards stays in the shim.
register({
  name: 'applyTheme',
  validate(op) {
    if (typeof op.name !== 'string' || !op.name) {
      throw new GuidedError('op "applyTheme" needs "name": the theme name.')
    }
    const colors = op.colors
    if (typeof colors !== 'object' || colors === null || Array.isArray(colors)) {
      throw new GuidedError(
        'op "applyTheme" needs "colors": a scheme-slot → "#RRGGBB" record (dk1/lt1/dk2/lt2/accent1..6/hlink/folHlink).',
      )
    }
    for (const [k, v] of Object.entries(colors as Record<string, unknown>)) {
      if (typeof v !== 'string' || !/^#?[0-9a-fA-F]{6}$/.test(v.trim())) {
        throw new GuidedError(`op "applyTheme": colors.${k} must be a "#RRGGBB" string.`)
      }
    }
  },
  apply(op, ctx): OpRecord {
    const spec: ThemeSpec = {
      name: op.name as string,
      colors: op.colors as Record<string, string>,
      ...(typeof op.majorFont === 'string' && op.majorFont ? { majorFont: op.majorFont } : {}),
      ...(typeof op.minorFont === 'string' && op.minorFont ? { minorFont: op.minorFont } : {}),
    }
    commitSaved(ctx.opened)
    const patched = applyThemeToArchive(ctx.opened, spec)
    // Callers other than the ribbon shim never reparse: resolved colors must not stay on the old theme
    if (patched > 0) ctx.opened.deck.slides = reparseDeck(ctx.opened).deck.slides
    return { op, after: { patched } }
  },
})
