/**
 * Action Settings in the show: which object answers a click or the pointer,
 * the sound it plays, and where its link leads. Shared by the full-screen show
 * and Presenter View.
 */
import { useCallback, useEffect, useMemo, useRef, useState, type MutableRefObject } from 'react'
import type {
  ActionFileLabels,
  ActionInfo,
  ActionTargetOp,
  LinkTargetOp,
  ObjectActions,
} from '../shared/ipc'
import { t } from './i18n/locale'
import {
  computePlayOrder,
  enterCustomShow,
  framePos,
  frameVisited,
  leaveCustomShow,
  resumeShowSeq,
  type CustomShow,
  type ShowSeq,
  type ShowSeqState,
} from './slideshow-utils'

export type SlideActionMap = Map<string, ObjectActions>

const runs = (action: ActionInfo | undefined): action is ActionInfo =>
  !!action && (!!action.link || !!action.sound || !!action.highlight)

/** The actions of every slide (original indexes), fetched once; objects whose action does nothing here are left out. */
export function useSlideActions(slideCount: number): MutableRefObject<SlideActionMap[]> {
  const ref = useRef<SlideActionMap[]>([])
  useEffect(() => {
    let cancelled = false
    void Promise.all(
      Array.from({ length: slideCount }, (_, i) => window.slidesApi.getSlideActions(i)),
    ).then((lists) => {
      if (cancelled) return
      ref.current = lists.map((list) => {
        const map: SlideActionMap = new Map()
        for (const { sourceId, click, hover } of list) {
          const kept = { ...(runs(click) ? { click } : {}), ...(runs(hover) ? { hover } : {}) }
          if (kept.click || kept.hover) map.set(sourceId, kept)
        }
        return map
      })
    })
    return () => {
      cancelled = true
    }
  }, [slideCount])
  return ref
}

interface HitNode {
  sourceId: string
  box: { x: number; y: number; w: number; h: number }
  type: string
  children?: HitNode[]
}

export interface ActionHit {
  sourceId: string
  action: ActionInfo
  /** the object's box in slide px, for the highlight */
  box: { x: number; y: number; w: number; h: number }
}

/**
 * The topmost shown object at a point (slide px) with an action for the event.
 * Objects without one do not block those under them, as with links in the show.
 */
export function actionAt(
  nodes: HitNode[],
  x: number,
  y: number,
  actions: SlideActionMap,
  event: 'click' | 'hover',
  states?: ReadonlyMap<string, { hidden: boolean }>,
): ActionHit | null {
  for (let i = nodes.length - 1; i >= 0; i--) {
    const n = nodes[i]!
    const { box } = n
    if (x < box.x || y < box.y || x > box.x + box.w || y > box.y + box.h) continue
    if (states?.get(n.sourceId)?.hidden) continue
    if (n.type === 'group' && n.children) {
      const inner = actionAt(n.children, x - box.x, y - box.y, actions, event, states)
      if (inner) {
        return { ...inner, box: { ...inner.box, x: inner.box.x + box.x, y: inner.box.y + box.y } }
      }
    }
    const action = actions.get(n.sourceId)?.[event]
    if (action)
      return { sourceId: n.sourceId, action, box: { x: box.x, y: box.y, w: box.w, h: box.h } }
  }
  return null
}

let playing: HTMLAudioElement | null = null
// bumped when the show stops its sounds: a sound still being fetched then stays silent
let soundEpoch = 0

/** Plays the action's sound, cutting off the one before it as PowerPoint does. */
export function playActionSound(slideIndex: number, action: ActionInfo): void {
  const { sound } = action
  if (!sound) return
  const epoch = soundEpoch
  void window.slidesApi.getActionSoundUrl(slideIndex, sound.rId).then((url) => {
    if (!url || epoch !== soundEpoch) return
    playing?.pause()
    playing = new Audio(url)
    void playing.play().catch(() => {})
  })
}

export function stopActionSound(): void {
  soundEpoch++
  playing?.pause()
  playing = null
}

export type FileLinkOp = Extract<ActionTargetOp, { kind: 'file' | 'presentation' }>

export const isFileLink = (target: ActionTargetOp): target is FileLinkOp =>
  target.kind === 'file' || target.kind === 'presentation'

/** The words of the questions asked before a linked file opens */
export const fileLinkLabels = (): ActionFileLabels => ({
  ask: t('ribbonActionOpenAsk'),
  warn: t('ribbonActionOpenWarn'),
  open: t('ribbonActionOpenBtn'),
  cancel: t('ribbonCancel'),
  missing: t('ribbonActionFileMissing'),
  blocked: t('ribbonActionFileBlocked'),
})

let asking = false

/**
 * Hyperlink to: Other File… / Other PowerPoint Presentation…: the main process asks,
 * then the file opens in the system's app for it. One question at a time: the pointer
 * resting on a mouse-over link must not stack them.
 */
export function openFileLink(link: FileLinkOp): void {
  if (asking) return
  asking = true
  void window.slidesApi.openActionFile(link.target, fileLinkLabels()).finally(() => {
    asking = false
  })
}

/** The file's name as the dialog shows it, from a file: URL or a relative path. */
export function fileLinkName(target: string): string {
  const last =
    target
      .replace(/[?#].*$/, '')
      .split(/[\\/]/)
      .filter(Boolean)
      .pop() ?? target
  try {
    return decodeURIComponent(last)
  } catch {
    return last
  }
}

export type LinkMove =
  | { type: 'goto'; pos: number }
  | { type: 'lastViewed' }
  | { type: 'end' }
  | { type: 'url'; url: string }

/**
 * Where a link leads in a show playing `order` (original indexes) at `pos`;
 * null when it leads nowhere (a hidden slide, past either end).
 */
export function linkMove(
  target: LinkTargetOp,
  order: readonly number[],
  pos: number,
): LinkMove | null {
  const at = (p: number): LinkMove | null =>
    p >= 0 && p < order.length ? { type: 'goto', pos: p } : null
  if (target.kind === 'url') return { type: 'url', url: target.url }
  if (target.kind === 'slide') return at(order.indexOf(target.slideIndex))
  switch (target.action) {
    case 'nextslide':
      return at(pos + 1)
    case 'previousslide':
      return at(pos - 1)
    case 'firstslide':
      return at(0)
    case 'lastslide':
      return at(order.length - 1)
    case 'lastslideviewed':
      return { type: 'lastViewed' }
    case 'endshow':
      return { type: 'end' }
  }
}

type CustomShowLink = Extract<ActionTargetOp, { kind: 'customshow' }>

/**
 * The slides the show is playing, and the sequences left behind by links to
 * custom shows: a link enters the custom show at its first slide; its end (when
 * the link said Show and return) or Last Slide Viewed comes back to the link's slide.
 */
export function useShowSequence(
  slides: ReadonlyArray<{ hidden?: boolean }>,
  startAt: number,
  customOrder: readonly number[] | undefined,
  revealed: ReadonlySet<number>,
  customShows: readonly CustomShow[] | undefined,
  resumed?: ShowSeqState,
) {
  const [state, setState] = useState<ShowSeqState>(() =>
    resumeShowSeq(resumed, startAt, customOrder),
  )
  const orderOf = useCallback(
    (s: ShowSeq) => computePlayOrder(slides, s.startAt, s.customOrder, revealed),
    [slides, revealed],
  )
  const order = useMemo(() => orderOf(state.seq), [orderOf, state.seq])
  const top = state.frames[state.frames.length - 1]

  const enter = useCallback(
    (link: CustomShowLink, pos: number, visited: number[]) => {
      const show = customShows?.find((s) => s.id === String(link.id))
      const slide = order[pos]
      const next =
        slide == null
          ? null
          : enterCustomShow(state, slides, show?.slideIndices, {
              pos,
              slide,
              visited: visited.map((p) => order[p]).filter((i): i is number => i != null),
              back: !!link.return,
            })
      if (!next) return null
      setState(next)
      const nextOrder = orderOf(next.seq)
      return { order: nextOrder, pos: Math.max(0, nextOrder.indexOf(next.seq.startAt)) }
    },
    [customShows, slides, order, state, orderOf],
  )

  const leave = useCallback(() => {
    const left = leaveCustomShow(state)
    if (!left) return null
    setState(left.state)
    const backOrder = orderOf(left.state.seq)
    return {
      order: backOrder,
      pos: framePos(backOrder, left.frame),
      visited: frameVisited(backOrder, left.frame),
    }
  }, [state, orderOf])

  return {
    order,
    /** what another view of this window needs to go on with this show */
    state,
    customOrder: state.seq.customOrder,
    /** a custom show an action linked to is playing */
    linked: state.frames.length > 0,
    /** the slide the end of this custom show comes back to; null when the show ends there */
    returnSlide: top?.back ? top.slide : null,
    enter,
    leave,
  }
}
