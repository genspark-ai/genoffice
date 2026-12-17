/**
 * Rendering layer for animation playback — shared by the show view and the edit-area "Preview".
 *
 * - useAnimPlayer: holds the playback cursor (steps played + current step's rAF progress) and
 *   outputs each node's NodeAnimState; advance() moves one step (if playing, completes the
 *   current step immediately).
 * - AnimatedSlideStage: static whole-page rendering same as SlideThumb, but each node is wrapped
 *   in a Konva Group driven by NodeAnimState (opacity/scale/rotation/offset/wipe clip,
 *   transformed around the node center).
 */
import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react'
import { Stage, Layer, Rect, Group } from 'react-konva'
import type Konva from 'konva'
import type { Context } from 'konva/lib/Context'
import type {
  GroupRenderNode,
  RenderNode,
  RenderSlide,
  ShapeRenderNode,
} from '@genoffice/pptx-render'
import type { AnimationItem } from '../../shared/ipc'
import {
  buildSteps,
  buildTriggerSteps,
  computeMediaCommands,
  hasLiveRepeat,
  computeNodeStates,
  fireTrigger,
  triggerCursorsOf,
  triggerSoundsAt,
  triggerSyncOf,
  parseParaStateKey,
  animGroupProps,
  buildUnitOf,
  pieceAnimState,
  resolveAnimState,
  paragraphBodyState,
  unbuiltAnimState,
  withTriggerStates,
  type AnimStep,
  type MediaCommand,
  type NodeAnimState,
  type TriggerCursor,
  type TriggerSync,
} from '../animation-play'
import { useI18n } from '../i18n/locale'
import { drawAnimMask, lettersOnly, restyleText, tintNode, withoutText } from '../anim-draw'
import {
  MAX_ANIM_PIECES,
  animPieces,
  animTextOf,
  buildSlots,
  canCutText,
  lineParagraphs,
  pieceNode,
  reflowText,
  restylePieces,
} from '../anim-text'
import { measureRun } from './MorphStage'
import { fillToKonva } from '../konva-adapter'
import { hasMemberWhere, memberOnSlide } from '../group-members'
import { StaticNode } from '../NodeBody'
import { STAGE_BACKDROP, STAGE_CONTENT } from '../transition-options'

export interface AnimPlayer {
  /** animStateKey (sourceId or sourceId+paragraph index) → current visual state (targets without animation aren't in the Map) */
  states: Map<string, NodeAnimState>
  /** Media commands (play/pause/stop) reached so far on this page, in fire order; the media layer applies the tail it has not seen */
  mediaCmds: MediaCommand[]
  /** How many of mediaCmds the last load/seek treated as already fired (landing on a played state must not replay them) */
  mediaBase: number
  /** The sounds (relationship ids) the effects of trigger sequences have started on this page, in order */
  triggerSounds: string[]
  /** Whether the current step is playing */
  playing: boolean
  /** Whether there are steps left to play */
  pending: boolean
  /** Number of steps played (broadcast by the presenter to the audience window) */
  played: number
  /** Generation number of load/seek: incremented after a page loads; broadcasters use it to tell "the new page is in place" */
  epoch: number
  /** Advance: playing → complete the current step immediately; otherwise play the next step. Returns false when nothing to play */
  advance: () => boolean
  /** Ids of the objects whose click plays effects on this page */
  triggerIds: ReadonlySet<string>
  /** A click on a trigger object plays its sequence's next step. Returns false when the object triggers nothing */
  fire: (triggerId: string) => boolean
  /** Where each fired trigger sequence stands (broadcast by the presenter to the audience window) */
  triggerSync: TriggerSync
  /** Mirror the presenter's trigger sequences (audience window) */
  seekTriggers: (items: AnimationItem[], sync: TriggerSync) => void
  /**
   * Load a page's animations; 'fresh' = initial state (auto steps auto-play), 'all' = everything-played state.
   * clickable = the view passes clicks on objects to fire(); elsewhere triggered effects stay unplayed and shown.
   */
  load: (items: AnimationItem[], mode: 'fresh' | 'all', clickable?: boolean) => void
  /**
   * Jump to an absolute cursor (audience window mirroring the presenter); playing=true plays the
   * current step pointed by played from its start. media: 'keep' = same page, commands reached
   * since the last seek still fire; 'fresh' = new page entered forward, everything fires as reached;
   * 'all' = landed on a played state, nothing fires.
   */
  seek: (
    items: AnimationItem[],
    played: number,
    playing: boolean,
    media?: 'keep' | 'fresh' | 'all',
  ) => void
}

/** The running step over: the next is up, and this one is on record as begun when it did. */
function stepDone<
  S extends { played: number; startedAt: number | null; starts: Array<number | undefined> },
>(s: S): S {
  if (s.startedAt == null) return s
  const starts = s.starts.slice()
  starts[s.played] = s.startedAt
  return { ...s, played: s.played + 1, startedAt: null, starts }
}

export function useAnimPlayer(canvasHpx: number, canvasWpx?: number): AnimPlayer {
  const [state, setState] = useState<{
    steps: AnimStep[]
    played: number
    startedAt: number | null
    epoch: number
    mediaBase: number
    /** when each step done began; none for one landed on already played */
    starts: Array<number | undefined>
  }>({ steps: [], played: 0, startedAt: null, epoch: 0, mediaBase: 0, starts: [] })
  const [elapsed, setElapsed] = useState(0)
  const stateRef = useRef(state)
  stateRef.current = state
  const [triggers, setTriggers] = useState<{
    steps: Map<string, AnimStep[]>
    cursors: Record<string, TriggerCursor>
  }>({ steps: new Map(), cursors: {} })
  const [triggerNow, setTriggerNow] = useState(0)
  const triggersRef = useRef(triggers)
  triggersRef.current = triggers

  useEffect(() => {
    const running = Object.entries(triggers.cursors).filter(([, c]) => c.startedAt != null)
    if (running.length === 0) return
    let raf = 0
    const tick = () => {
      const now = performance.now()
      const done = running.filter(
        ([id, c]) => now - c.startedAt! >= (triggers.steps.get(id)?.[c.played]?.totalMs ?? 0),
      )
      if (done.length) {
        setTriggers((s) => ({
          ...s,
          cursors: {
            ...s.cursors,
            ...Object.fromEntries(
              done.map(([id, c]) => [id, { played: c.played + 1, startedAt: null }]),
            ),
          },
        }))
      } else {
        setTriggerNow(now)
        raf = requestAnimationFrame(tick)
      }
    }
    raf = requestAnimationFrame(tick)
    return () => cancelAnimationFrame(raf)
  }, [triggers])

  const [triggerSounds, setTriggerSounds] = useState<string[]>([])
  const firedSounds = useRef(new Set<string>())
  const soundedCursors = useRef(triggers.cursors)
  useEffect(() => {
    const before = soundedCursors.current
    soundedCursors.current = triggers.cursors
    const fresh = triggerSoundsAt(triggers.steps, triggers.cursors, triggerNow, before).filter(
      (s) => !firedSounds.current.has(s.key),
    )
    if (!fresh.length) return
    for (const s of fresh) firedSounds.current.add(s.key)
    setTriggerSounds((list) => [...list, ...fresh.map((s) => s.sound)])
  }, [triggers, triggerNow])

  const fire = useCallback((triggerId: string): boolean => {
    const s = triggersRef.current
    const steps = s.steps.get(triggerId)
    if (!steps?.length) return false
    const now = performance.now()
    setTriggerNow(now)
    setTriggers({
      ...s,
      cursors: { ...s.cursors, [triggerId]: fireTrigger(steps, s.cursors[triggerId], now) },
    })
    return true
  }, [])

  // rAF drives the current step's progress; when finished, stops at step end automatically (awaiting the next trigger)
  useEffect(() => {
    if (state.startedAt == null) return
    let raf = 0
    const tick = () => {
      const t = performance.now() - state.startedAt!
      const total = state.steps[state.played]?.totalMs ?? 0
      if (t >= total) {
        setState(stepDone)
      } else {
        setElapsed(t)
        raf = requestAnimationFrame(tick)
      }
    }
    raf = requestAnimationFrame(tick)
    return () => cancelAnimationFrame(raf)
  }, [state])

  const seekTriggers = useCallback((items: AnimationItem[], sync: TriggerSync) => {
    const now = performance.now()
    setTriggerNow(now)
    setTriggers((s) => {
      const cursors = triggerCursorsOf(sync, now)
      // a step still running where the presenter's is goes on: it is not started (and sounded) again
      for (const [id, c] of Object.entries(cursors)) {
        const had = s.cursors[id]
        if (c.startedAt != null && had?.startedAt != null && had.played === c.played) {
          cursors[id] = had
        }
      }
      return { steps: buildTriggerSteps(items), cursors }
    })
  }, [])

  const load = useCallback((items: AnimationItem[], mode: 'fresh' | 'all', clickable = false) => {
    const steps = buildSteps(items)
    setElapsed(0)
    setTriggers({ steps: clickable ? buildTriggerSteps(items) : new Map(), cursors: {} })
    firedSounds.current.clear()
    setTriggerSounds([])
    setState((s) =>
      mode === 'all'
        ? {
            steps,
            played: steps.length,
            startedAt: null,
            epoch: s.epoch + 1,
            mediaBase: computeMediaCommands(steps, steps.length, null).length,
            starts: [],
          }
        : {
            steps,
            played: 0,
            startedAt: steps[0]?.auto ? performance.now() : null,
            epoch: s.epoch + 1,
            mediaBase: 0,
            starts: [],
          },
    )
  }, [])

  const seek = useCallback(
    (
      items: AnimationItem[],
      played: number,
      playing: boolean,
      media: 'keep' | 'fresh' | 'all' = 'all',
    ) => {
      const steps = buildSteps(items)
      setElapsed(0)
      setState((s) => {
        const p = Math.max(0, Math.min(played, steps.length))
        // the same page a step further on: what was playing has been going since it began
        const starts = media === 'keep' ? stepDone(s).starts.slice(0, p) : []
        return {
          starts,
          steps,
          played: p,
          startedAt: playing && p < steps.length ? performance.now() : null,
          epoch: s.epoch + 1,
          mediaBase:
            media === 'keep'
              ? s.mediaBase
              : media === 'fresh'
                ? 0
                : computeMediaCommands(steps, p, null).length,
        }
      })
    },
    [],
  )

  const advance = useCallback((): boolean => {
    const s = stateRef.current
    if (s.startedAt != null) {
      // Playing: complete the current step immediately
      setState(stepDone(s))
      return true
    }
    if (s.played < s.steps.length) {
      setElapsed(0)
      setState({ ...s, startedAt: performance.now() })
      return true
    }
    return false
  }, [])

  // an effect that repeats past its step keeps the page moving with no step running
  const [now, setNow] = useState(0)
  const live = useMemo(
    () => hasLiveRepeat(state.steps, state.played, state.startedAt != null, state.starts),
    [state],
  )
  useEffect(() => {
    if (!live) return
    let raf = 0
    const tick = () => {
      setNow(performance.now())
      raf = requestAnimationFrame(tick)
    }
    tick()
    return () => cancelAnimationFrame(raf)
  }, [live])

  const states = useMemo(() => {
    const w = canvasWpx ?? (canvasHpx * 16) / 9
    return withTriggerStates(
      computeNodeStates(
        state.steps,
        state.played,
        state.startedAt != null ? elapsed : null,
        canvasHpx,
        w,
        live ? { now: Math.max(now, performance.now()), starts: state.starts } : undefined,
      ),
      triggers.steps,
      triggers.cursors,
      triggerNow,
      canvasHpx,
      w,
    )
  }, [state, elapsed, triggers, triggerNow, canvasHpx, canvasWpx, live, now])
  const triggerIds = useMemo(() => new Set(triggers.steps.keys()), [triggers.steps])
  const triggerSync = useMemo(() => triggerSyncOf(triggers.cursors), [triggers.cursors])

  const mediaCmds = useMemo(
    () => computeMediaCommands(state.steps, state.played, state.startedAt != null ? elapsed : null),
    [state, elapsed],
  )

  return {
    states,
    mediaCmds,
    mediaBase: state.mediaBase,
    triggerSounds,
    playing: state.startedAt != null,
    pending: state.played < state.steps.length,
    played: state.played,
    epoch: state.epoch,
    advance,
    triggerIds,
    fire,
    triggerSync,
    seekTriggers,
    load,
    seek,
  }
}

/** Whole-page rendering (with animation state); with an empty states Map it's equivalent to SlideThumb. */
export function AnimatedSlideStage({
  slide,
  images,
  width,
  states,
  stageRef,
}: {
  slide: RenderSlide
  images: Map<string, HTMLImageElement>
  width: number
  states: Map<string, NodeAnimState>
  /** Offscreen capture (video export) grabs the stage through this */
  stageRef?: (stage: Konva.Stage | null) => void
}) {
  const scale = width / slide.widthPx
  const h = slide.heightPx * scale
  const bg = fillToKonva(slide.background, slide.widthPx, slide.heightPx, images)
  // Paragraph animation states grouped by sourceId (key format: see animStateKey)
  const paraStates = new Map<string, Array<{ para: number; st: NodeAnimState }>>()
  for (const [key, st] of states) {
    const pk = parseParaStateKey(key)
    if (!pk) continue
    const arr = paraStates.get(pk.sourceId) ?? []
    arr.push({ para: pk.para, st })
    paraStates.set(pk.sourceId, arr)
  }
  // the master's and layout's shapes below the slide's own; one drawn among them stays in its place
  const firstOwn = slide.nodes.findIndex((n) => !n.decoration)
  const contentFrom = firstOwn < 0 ? slide.nodes.length : firstOwn
  const animated = (n: RenderNode): boolean => states.has(n.sourceId) || paraStates.has(n.sourceId)
  const animNode = (n: RenderNode): React.ReactElement =>
    // a group with an effect on a member is drawn member by member, each as it stands on the slide;
    // so is a diagram with an effect on one of its shapes
    states.size > 0 && !n.decoration && n.type === 'group' && hasMemberWhere(n, animated) ? (
      <AnimGroup
        key={n.id}
        node={n}
        canvasW={slide.widthPx}
        canvasH={slide.heightPx}
        st={states.get(n.sourceId)}
        member={animNode}
      />
    ) : (
      <AnimNode
        key={n.id}
        node={n}
        images={images}
        canvasW={slide.widthPx}
        canvasH={slide.heightPx}
        st={n.decoration ? undefined : states.get(n.sourceId)}
        paraSts={n.decoration ? undefined : paraStates.get(n.sourceId)}
      />
    )
  return (
    <Stage
      width={width}
      height={h}
      listening={false}
      style={{ pointerEvents: 'none' }}
      ref={stageRef}
    >
      <Layer scaleX={scale} scaleY={scale} listening={false}>
        {/* what a Dynamic Content transition holds still: the background and the master's and layout's own shapes */}
        <Group name={STAGE_BACKDROP} listening={false}>
          <Rect
            x={0}
            y={0}
            width={slide.widthPx}
            height={slide.heightPx}
            {...(Object.keys(bg).length ? bg : { fill: '#ffffff' })}
          />
          {slide.nodes.slice(0, contentFrom).map(animNode)}
        </Group>
        <Group name={STAGE_CONTENT} listening={false}>
          {slide.nodes.slice(contentFrom).map(animNode)}
        </Group>
      </Layer>
    </Stage>
  )
}

/** An effect on a paragraph changes the text: the shape's own fill and line are not its target. */
function textOnly(st: NodeAnimState): NodeAnimState {
  if (!st.colors?.fill && !st.colors?.stroke) return st
  return { ...st, colors: st.colors.text ? { text: st.colors.text } : undefined }
}

/** A node with the colours and the font style its effects give it. */
function styledFor(plain: RenderNode, st: NodeAnimState, para?: number): RenderNode {
  const tinted = st.colors ? tintNode(plain, st.colors) : plain
  return st.text ? restyleText(tinted, st.text, para) : tinted
}

type ParaState = { para: number; st: NodeAnimState }

/**
 * The node with its text set again in the font styles its effects give it, lines broken
 * anew; null when no style is in force or the text has no layout made for one of them.
 */
function reflowed(plain: RenderNode, st: NodeAnimState | undefined, paras: ParaState[]) {
  const text = animTextOf(plain)
  if (!text || (!st?.text && !paras.some((p) => p.st.text))) return null
  const flowed = reflowText(text, (para) => {
    const own = paras.find((p) => p.para === para)?.st
    const from = own?.text ? own : st?.text ? st : undefined
    return from && { style: from.text!, variants: from.textVariants }
  })
  return flowed && ({ ...plain, text: flowed } as RenderNode)
}

/** How much wider a run is in a font style than in its own, at the same size */
function widened(run: Parameters<typeof measureRun>[0], style: NonNullable<NodeAnimState['text']>) {
  const own = measureRun(run, run.text)
  const styled = measureRun(
    {
      ...run,
      bold: style.bold ?? run.bold,
      italic: style.italic ?? run.italic,
      fontFamily: style.font ?? run.fontFamily,
    },
    run.text,
  )
  return own > 0 && styled > 0 ? styled / own : 1
}

/** A state applied to what it wraps: its transform about the middle of `box`, and its reveal cut to the box. */
function AnimLayer({
  st,
  box: b,
  margin: m,
  children,
}: {
  st: NodeAnimState
  box: { x: number; y: number; w: number; h: number }
  margin: number
  children: React.ReactNode
}) {
  const clip = st.clip
  const masks = st.masks
  const clipFunc = masks?.length
    ? (ctx: Context): [CanvasFillRule] => [
        drawAnimMask(ctx, masks, { x: b.x - m, y: b.y - m, w: b.w + 2 * m, h: b.h + 2 * m }),
      ]
    : clip != null
      ? (ctx: Context) => {
          // Wipe/split: clip the visible area to the node's bounding box
          const r = wipedRect(clip, { x: b.x, y: b.y, w: b.w, h: b.h })
          // The fixed edge and the two edges across the wipe are widened outward by m so strokes aren't clipped
          const sideways = clip.mode === 'left' || clip.mode === 'right'
          const top = sideways || clip.mode === 'top' ? m : 0
          const btm = sideways || clip.mode === 'btm' ? m : 0
          const left = !sideways || clip.mode === 'left' ? m : 0
          const right = !sideways || clip.mode === 'right' ? m : 0
          ctx.rect(r.x - left, r.y - top, r.w + left + right, r.h + top + btm)
        }
      : undefined
  return (
    <Group {...animGroupProps(st, b.x + b.w / 2, b.y + b.h / 2)} clipFunc={clipFunc}>
      {masks?.length && (st.innerDx || st.innerDy) ? (
        <Group x={st.innerDx ?? 0} y={st.innerDy ?? 0} listening={false}>
          {children}
        </Group>
      ) : (
        children
      )}
    </Group>
  )
}

/**
 * The letters or words of a text, each at its own moment of the effects built on them.
 * Null when the text cannot be cut (the caller then plays it whole).
 */
function builtText({
  node,
  raw,
  para,
  images,
  canvasW,
  canvasH,
}: {
  node: RenderNode
  /** the state before its effects are worked out: each piece has its own box and time */
  raw: NodeAnimState
  para?: number
  images: Map<string, HTMLImageElement>
  canvasW: number
  canvasH: number
}): React.ReactElement | null {
  const unit = buildUnitOf(raw)
  if (!unit || !canCutText(node)) return null
  const cut = animPieces(node, unit, para, measureRun)
  if (!cut.length || cut.length > MAX_ANIM_PIECES) return null
  const paraOf = lineParagraphs(animTextOf(node)!.lines)
  const slots = buildSlots(
    cut.map((piece) => paraOf[piece.line]!),
    unit,
  )
  const last = slots[slots.length - 1]!
  const states = cut.map((piece, i) => {
    const st = resolveAnimState(
      pieceAnimState(raw, i, cut.length, { slot: slots[i]!, last }),
      piece.box,
      canvasW,
      canvasH,
    )
    return para == null ? st : textOnly(st)
  })
  const styles = states.map((st) => st.text)
  let from = node
  let pieces = cut
  if (styles.some(Boolean)) {
    // once every piece is in the same style the text is set as that style breaks it
    const same = styles.every((s) => JSON.stringify(s) === JSON.stringify(styles[0]))
    const flowed = same
      ? reflowed(
          node,
          para == null ? states[0] : undefined,
          para == null ? [] : [{ para, st: states[0]! }],
        )
      : null
    const recut = flowed ? animPieces(flowed, unit, para, measureRun) : []
    if (flowed && recut.length === cut.length) {
      from = flowed
      pieces = recut
    } else pieces = restylePieces(node, cut, styles, widened)
  }
  // pieces are drawn in the shape's unturned frame, and the lot turned with the shape
  const turn = node.box.rotationDeg
  const flat = turn ? ({ ...from, box: { ...from.box, rotationDeg: 0 } } as RenderNode) : from
  const drawn = pieces.map((piece, i) => {
    const st = states[i]!
    if (st.hidden) return null
    const one = pieceNode(flat, piece.line, piece.runs)
    return (
      <AnimLayer key={i} st={st} box={piece.box} margin={piece.box.h * 0.25}>
        <StaticNode node={st.colors ? tintNode(one, st.colors) : one} images={images} />
      </AnimLayer>
    )
  })
  return (
    <Group
      listening={false}
      x={node.box.centerX}
      y={node.box.centerY}
      offsetX={node.box.centerX}
      offsetY={node.box.centerY}
      rotation={turn}
    >
      {drawn}
    </Group>
  )
}

/**
 * Animation preview overlay on the edit canvas (ribbon "Preview" / animation pane ▶):
 * covers .stage-rel and plays all steps at 1:1 size (350ms between steps),
 * exiting when finished or on click.
 */
export function AnimPreviewOverlay({
  slide,
  images,
  items,
  onDone,
  passive,
}: {
  slide: RenderSlide
  images: Map<string, HTMLImageElement>
  items: AnimationItem[]
  onDone: () => void
  /** AutoPreview of an effect just applied: it plays without taking clicks from the slide under it */
  passive?: boolean
}) {
  const { t } = useI18n()
  const player = useAnimPlayer(slide.heightPx, slide.widthPx)
  const loadRef = useRef(player.load)
  loadRef.current = player.load
  useEffect(() => {
    loadRef.current(items, 'fresh')
    // Loaded only once on mount (App remounts with key=nonce to replay)
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [])

  // Auto-advance: 350ms pause between steps; after everything plays, exit after 600ms
  useEffect(() => {
    if (player.playing) return
    const t = window.setTimeout(
      () => {
        if (!player.advance()) onDone()
      },
      player.pending ? 350 : 600,
    )
    return () => window.clearTimeout(t)
  }, [player.playing, player.pending, player.advance, onDone]) // eslint-disable-line react-hooks/exhaustive-deps

  return (
    <div
      className={`anim-preview-overlay${passive ? ' anim-preview-passive' : ''}`}
      onClick={onDone}
      data-tip={passive ? undefined : t('paneAnimClickToEnd')}
    >
      <AnimatedSlideStage
        slide={slide}
        images={images}
        width={slide.widthPx}
        states={player.states}
      />
    </div>
  )
}

/** Wipe/split clip: narrows the visible area within rect according to t/mode. */
function wipedRect(
  clip: NonNullable<NodeAnimState['clip']>,
  rect: { x: number; y: number; w: number; h: number },
): { x: number; y: number; w: number; h: number } {
  if (clip.mode === 'left' || clip.mode === 'right') {
    const visW = rect.w * clip.t
    return { ...rect, x: clip.mode === 'left' ? rect.x : rect.x + rect.w - visW, w: visW }
  }
  const visH = rect.h * clip.t
  if (clip.mode === 'top') return { ...rect, h: visH }
  if (clip.mode === 'mid') return { ...rect, y: rect.y + (rect.h - visH) / 2, h: visH }
  return { ...rect, y: rect.y + (rect.h - visH), h: visH }
}

/**
 * Vertical line ranges per text paragraph (slide coordinates): lines grouped by paraStart,
 * missing means a new paragraph (same paragraph-split rule as the editor). Vertical/rotated/flipped
 * text is approximated as untransformed horizontal — a trade-off on par with the whole-box wipe clip.
 */
function paragraphSpans(node: RenderNode): Array<{ y0: number; y1: number }> {
  const text = (node as ShapeRenderNode).text
  if (!text) return []
  const base = node.box.y + text.insets.t
  const spans: Array<{ y0: number; y1: number }> = []
  for (const ln of text.lines) {
    const y0 = base + ln.top
    const y1 = y0 + ln.height
    if (ln.paraStart === false && spans.length) {
      spans[spans.length - 1]!.y1 = Math.max(spans[spans.length - 1]!.y1, y1)
    } else {
      spans.push({ y0, y1 })
    }
  }
  return spans
}

// a member's node on the slide is the same object from frame to frame, so what draws it is not redone
const onSlide = new WeakMap<RenderNode, { within: GroupRenderNode; node: RenderNode }>()

function memberNode(member: RenderNode, within: GroupRenderNode): RenderNode {
  const hit = onSlide.get(member)
  if (hit?.within === within) return hit.node
  const node = memberOnSlide(member, [within])
  onSlide.set(member, { within, node })
  return node
}

/**
 * A group one of whose members has an effect of its own: the group's effect is applied to
 * all of it, and inside it each member is drawn in slide space, so that its own effect
 * moves, grows and turns it along the slide's axes whatever turn or flip the group has.
 */
function AnimGroup({
  node,
  canvasW,
  canvasH,
  st: rawSt,
  member,
}: {
  node: GroupRenderNode
  canvasW: number
  canvasH: number
  st?: NodeAnimState
  member: (node: RenderNode) => React.ReactElement
}) {
  const b = node.box
  const st = rawSt && resolveAnimState(rawSt, b, canvasW, canvasH)
  if (st?.hidden) return null
  const shown = st ? (styledFor(node, st) as GroupRenderNode) : node
  const members = shown.children.map((c) => member(memberNode(c, shown)))
  if (!st) return <Group listening={false}>{members}</Group>
  return (
    <AnimLayer st={st} box={b} margin={Math.max(20, b.h * 0.1)}>
      {members}
    </AnimLayer>
  )
}

function AnimNode({
  node: plain,
  images,
  canvasW,
  canvasH,
  st: rawSt,
  paraSts: rawParaSts,
}: {
  node: RenderNode
  images: Map<string, HTMLImageElement>
  /** Slide size (px): behaviour-driven effects are worked out against it */
  canvasW: number
  canvasH: number
  st?: NodeAnimState
  /** Per-paragraph animation states for this node (only paragraphs covered by paragraph animations are listed) */
  paraSts?: Array<{ para: number; st: NodeAnimState }>
}) {
  const b = plain.box
  const st = rawSt && resolveAnimState(rawSt, b, canvasW, canvasH)
  const ownSpans = rawParaSts?.length ? paragraphSpans(plain) : []
  const paraSts = rawParaSts?.map((p) => {
    const s = ownSpans[p.para]
    const band = s ? { x: b.x, y: s.y0, w: b.w, h: s.y1 - s.y0 } : b
    return { para: p.para, st: resolveAnimState(p.st, band, canvasW, canvasH) }
  })
  // a font style in force sets the text again: its lines break anew and what follows moves
  const flowed = reflowed(
    plain,
    st,
    (paraSts ?? []).filter((p) => ownSpans[p.para] && !p.st.hidden),
  )
  const node = flowed
    ? st?.colors
      ? tintNode(flowed, st.colors)
      : flowed
    : st
      ? styledFor(plain, st)
      : plain
  const spans = rawParaSts?.length ? paragraphSpans(node) : []
  // Paragraph indexes may go out of range after text edits: paragraph animations without a matching line range are ignored whole-box
  const active = (paraSts ?? []).filter((p) => spans[p.para]).sort((x, y) => x.para - y.para)
  const cx = b.x + b.w / 2
  const cy = b.y + b.h / 2
  const m = Math.max(20, b.h * 0.1) // Margin on all sides to accommodate strokes/shadows

  if (!active.length) {
    if (!st) return <StaticNode node={node} images={images} />
    if (st.hidden) return null
    // built by letter or by word: the shape's body plays the effect once, its text piece by piece
    const letters = builtText({ node: plain, raw: rawSt!, images, canvasW, canvasH })
    if (letters) {
      const body = resolveAnimState(unbuiltAnimState(rawSt!), b, canvasW, canvasH)
      return (
        <Group listening={false}>
          {!body.hidden && (
            <AnimLayer st={body} box={b} margin={m}>
              <StaticNode node={withoutText(styledFor(plain, body))} images={images} />
            </AnimLayer>
          )}
          {letters}
        </Group>
      )
    }
    return (
      <AnimLayer st={st} box={b} margin={m}>
        <StaticNode node={node} images={images} />
      </AnimLayer>
    )
  }

  // Paragraph layering: the base layer cuts out animated paragraphs' line ranges; each animated
  // paragraph renders a clone layer showing only its range with its own state. Cloning the whole node then
  // clipping — shape fill/stroke moves along with the paragraph strip; placeholder text boxes usually have no fill, acceptable approximation.
  if (st?.hidden) return null
  return (
    <Group {...(st ? animGroupProps(st, cx, cy) : { listening: false as const })}>
      <Group
        listening={false}
        clipFunc={(ctx: Context) => {
          let y = b.y - m
          for (const p of active) {
            const s = spans[p.para]!
            if (s.y0 > y) ctx.rect(b.x - m, y, b.w + 2 * m, s.y0 - y)
            y = Math.max(y, s.y1)
          }
          const end = b.y + b.h + m
          if (end > y) ctx.rect(b.x - m, y, b.w + 2 * m, end - y)
        }}
      >
        <StaticNode node={node} images={images} />
      </Group>
      {active
        .filter((p) => !p.st.hidden) // Entrance paragraphs are invisible before playing (the base layer already cut them out)
        .map((p) => {
          const s = spans[p.para]!
          const cyP = (s.y0 + s.y1) / 2
          const own = { x: b.x - m, y: s.y0, w: b.w + 2 * m, h: s.y1 - s.y0 }
          const clipTo =
            (band: typeof own, by: NodeAnimState = p.st) =>
            (ctx: Context) => {
              // a reveal filter on one paragraph is cut to its lines with a wipe of the same progress
              const mask = by.masks?.[0]
              const t = mask ? (mask.out ? 1 - mask.t : mask.t) : 1
              const r = by.clip
                ? wipedRect(by.clip, band)
                : mask
                  ? wipedRect({ t, mode: 'left' }, band)
                  : band
              ctx.rect(r.x, r.y, r.w, r.h)
            }
          const raw = rawParaSts!.find((r) => r.para === p.para)!.st
          const letters = builtText({ node: plain, raw, para: p.para, images, canvasW, canvasH })
          if (letters) {
            // the band of the shape under the paragraph plays the effect once, as it does unbuilt
            const body = paragraphBodyState(
              raw,
              { x: b.x, y: s.y0, w: b.w, h: s.y1 - s.y0 },
              canvasW,
              canvasH,
            )
            return (
              <Group key={p.para} listening={false}>
                {!body.hidden && (
                  <Group {...animGroupProps(body, cx, cyP)} clipFunc={clipTo(own, body)}>
                    <StaticNode node={withoutText(plain)} images={images} />
                  </Group>
                )}
                {letters}
              </Group>
            )
          }
          const only = textOnly(p.st)
          const styled = flowed
            ? only.colors
              ? tintNode(node, only.colors)
              : node
            : styledFor(plain, only, p.para)
          const grow = flowed ? 0 : ((p.st.text?.size ?? 1) - 1) / 2
          if (grow <= 0) {
            return (
              // Paragraph line range; narrowed within the range during wipe. No top/bottom margin, avoiding bleeding into adjacent paragraphs
              <Group key={p.para} {...animGroupProps(p.st, cx, cyP)} clipFunc={clipTo(own)}>
                <StaticNode node={styled} images={images} />
              </Group>
            )
          }
          // Text grown by a font-size effect needs the room it grows into, about its own middle.
          // Only its letters go there: the shape under them stays in the paragraph's own band,
          // so neither the neighbours' letters nor the fill over them are drawn a second time.
          const room = {
            x: own.x - b.w * grow,
            y: own.y - own.h * grow,
            w: own.w + b.w * grow * 2,
            h: own.h * (1 + grow * 2),
          }
          return (
            <Group key={p.para} {...animGroupProps(p.st, cx, cyP)}>
              <Group clipFunc={clipTo(own)}>
                <StaticNode node={withoutText(styled)} images={images} />
              </Group>
              <Group clipFunc={clipTo(room)}>
                <StaticNode node={lettersOnly(styled)} images={images} />
              </Group>
            </Group>
          )
        })}
    </Group>
  )
}
