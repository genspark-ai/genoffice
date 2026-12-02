/**
 * Presenter view for slide shows.
 *
 * Multi-screen: on entry the main process detects displays and opens a full-screen audience
 * show window (AudienceView) on the external screen. This view is the only driver — page
 * number/animation cursor/blackout/ink are all broadcast over IPC (absolute state, the audience
 * side seeks idempotently), and audience clicks/keys are sent back here for arbitration.
 * Single screen: this window only.
 *
 * Layout: top bar (end show/swap displays/switch to normal show),
 * left column timer (pause/reset) + clock → big frame → toolbar (pen/laser/clear ink/blackout)
 * + page progress navigation, right column next-slide preview + notes (adjustable font size),
 * bottom full-width thumbnail strip with click-to-jump.
 * Keyboard: →/space/enter/PgDn next step; ←/PgUp previous page; Home/End first/last; B/. black
 * screen, W/, white screen; digits + Enter go to that slide number; Esc exit.
 */
import React, { useCallback, useEffect, useRef, useState } from 'react'
import type { RenderSlide } from '@genoffice/pptx-render'
import type { AnimationItem, ShowSetup, ShowSyncState, ShowTiming } from '../../shared/ipc'
import { AnimatedSlideStage, useAnimPlayer } from './AnimatedSlide'
import { useTransitionSound } from './use-transition-sound'
import { ShowMediaLayer } from './ShowMediaLayer'
import { useI18n } from '../i18n/locale'
import { SlideThumb } from '../SlideThumb'
import { notesMathOf } from '../notes-math'
import { notesSegments, type NotesMath } from '../../shared/notes-math'
import { InkLayer } from './ShowInk'
import { useShowInk, type ShowInkPointer } from '../use-show-ink'
import { SHOW_PEN_COLORS, hasInk, type ShowInk } from '../show-ink'
import { KeepInkDialog } from './KeepInkDialog'
import {
  gotoPosition,
  INITIAL_SHOW_KEYS,
  reduceAudienceNav,
  isInkPointer,
  reduceShowKey,
  showMayMove,
  slideClickDoes,
  toggleScreen,
  type ShowKeyState,
  type ShowScreen,
} from '../show-keys'
import { liftShowCurtain } from '../show-actions'
import { hitTrigger } from '../animation-play'
import {
  actionAt,
  isFileLink,
  openFileLink,
  linkMove,
  playActionSound,
  stopActionSound,
  useShowSequence,
  useSlideActions,
} from '../show-object-actions'
import { ActionFlash, type ActionFlashState } from './ActionFlash'
import {
  type CustomShow,
  hiddenSlideAfter,
  nextPreviewPos,
  presenterLoops,
  showAnimations,
  showStepAfter,
} from '../slideshow-utils'

/** Layout constants (aligned with styles.css) */
const IS_MAC = navigator.platform.toLowerCase().includes('mac')
const SIDE_W = 340
const TOP_H = 44
const TIMER_H = 40
const BOTTOM_H = 56
const FILM_H = 118

/** Elapsed show seconds → mm:ss (past 1 hour minutes keep accumulating) */
function fmtElapsed(sec: number): string {
  const m = Math.floor(sec / 60)
  const s = sec % 60
  return `${String(m).padStart(2, '0')}:${String(s).padStart(2, '0')}`
}

function fmtWallClock(): string {
  const d = new Date()
  return `${d.getHours()}:${String(d.getMinutes()).padStart(2, '0')}`
}

export function PresenterView({
  slides,
  images,
  startAt,
  customOrder,
  customShows,
  setup,
  onExit,
  onUseSlideShow,
}: {
  slides: RenderSlide[]
  images: Map<string, HTMLImageElement>
  /** Start page (original index) */
  startAt: number
  /** Set Up Show's slide range or custom show, as play order (original indexes) */
  customOrder?: number[]
  /** The deck's custom shows, for actions that link to one */
  customShows?: readonly CustomShow[]
  /** Set Up Show: looping and animations; absent plays everything once */
  setup?: ShowSetup
  /** Exit presenter view; lastIndex is the original index of the page dwelt on (for locating back in the edit view) */
  onExit: (lastIndex: number, ink?: ShowInk) => void
  /** "Switch to normal show": exit this view and start a normal show from lastIndex */
  onUseSlideShow?: (lastIndex: number) => void
}) {
  const { t } = useI18n()
  // Playback sequence (original indexes): hidden pages skipped; the start page kept even if hidden (consistent with SlideShowView)
  const [revealed, setRevealed] = useState<ReadonlySet<number>>(() => new Set())
  const sequence = useShowSequence(slides, startAt, customOrder, revealed, customShows)
  const { order, returnSlide } = sequence
  const loop = presenterLoops(setup)
  // a looping one-slide show comes round to the same slide: its animations load again
  const [lap, setLap] = useState(0)
  const [pos, setPos] = useState(() => Math.max(0, order.indexOf(startAt)))
  const [ended, setEnded] = useState(false)
  /** Key state (blackout + typed digits); the screen part mirrored into state for rendering/sync */
  const showKeysRef = useRef<ShowKeyState>(INITIAL_SHOW_KEYS)
  const [blank, setBlank] = useState<ShowScreen>('none')
  const setKeys = useCallback((k: ShowKeyState) => {
    showKeysRef.current = k
    setBlank(k.screen)
  }, [])
  const [size, setSize] = useState({ w: window.innerWidth, h: window.innerHeight })
  /** Per-page animation lists + notes (prefetched once on entry, zero IPC on page turns) */
  const [allAnims, setAllAnims] = useState<AnimationItem[][] | null>(null)
  const [allNotes, setAllNotes] = useState<string[]>([])
  const [allNotesMaths, setAllNotesMaths] = useState<NotesMath[][]>([])
  const [timings, setTimings] = useState<ShowTiming[] | null>(null)
  /** How the current page was entered: forward = initial state playing step by step, others = all-finished state */
  const navModeRef = useRef<'fresh' | 'all'>('fresh')
  /** Whether an external audience window was opened (swap-displays button availability) */
  const [hasAudience, setHasAudience] = useState(false)

  // ── Timer (pausable/resettable) and clock ──────────────────────────────────
  const [elapsed, setElapsed] = useState(0)
  const [paused, setPaused] = useState(false)
  const [clock, setClock] = useState(fmtWallClock)
  useEffect(() => {
    if (paused) return
    const t = window.setInterval(() => setElapsed((s) => s + 1), 1000)
    return () => window.clearInterval(t)
  }, [paused])
  useEffect(() => {
    const t = window.setInterval(() => setClock(fmtWallClock()), 10_000)
    return () => window.clearInterval(t)
  }, [])

  // ── Notes font size ──────────────────────────────────────────────────
  const [noteSize, setNoteSize] = useState(15)

  // ── Ink/laser pointer ───────────────────────────────────────────────
  const [tool, setTool] = useState<'none' | 'laser' | ShowInkPointer>('none')
  const [laser, setLaser] = useState<{ x: number; y: number } | null>(null)
  const [askKeep, setAskKeep] = useState(false)
  const askKeepRef = useRef(askKeep)
  askKeepRef.current = askKeep
  const stageboxRef = useRef<HTMLDivElement>(null)
  const laserSentAtRef = useRef(0)

  useEffect(() => {
    let cancelled = false
    void Promise.all(slides.map((_, i) => window.slidesApi.getAnimations(i))).then((lists) => {
      if (!cancelled) setAllAnims(lists)
    })
    void Promise.all(slides.map((_, i) => window.slidesApi.getNotes(i))).then((notes) => {
      if (!cancelled) setAllNotes(notes)
    })
    void Promise.all(slides.map((_, i) => window.slidesApi.getNotesEquations(i))).then((eqs) => {
      if (!cancelled) setAllNotesMaths(eqs.map(notesMathOf))
    })
    void Promise.all(slides.map((_, i) => window.slidesApi.getShowTiming(i))).then((list) => {
      if (!cancelled) setTimings(list)
    })
    return () => {
      cancelled = true
    }
  }, [slides])

  const slide = slides[order[pos]!]
  const slideRef = useRef(slide)
  slideRef.current = slide
  const player = useAnimPlayer(slide?.heightPx ?? 540, slide?.widthPx ?? 960)

  // Load the page's animations when the page changes/prefetch completes (forward = initial state, back/jump = finished state);
  // loadedRef ticks with player.epoch; the broadcast effect uses it to read the "in place" page number
  const loadedRef = useRef<{ idx: number; fresh: boolean }>({ idx: order[pos]!, fresh: true })
  useEffect(() => {
    loadedRef.current = { idx: order[pos]!, fresh: navModeRef.current === 'fresh' }
    player.load(showAnimations(allAnims?.[order[pos]!] ?? [], setup), navModeRef.current, true)
  }, [allAnims, pos, order, player.load, setup, lap]) // eslint-disable-line react-hooks/exhaustive-deps

  useTransitionSound(order[pos], timings, navModeRef, lap, ended)

  // ── Multi-screen: open the audience window on entry, close on exit ─────────────
  useEffect(() => {
    let disposed = false
    void window.slidesApi.presenterStart().then((r) => {
      if (!disposed) setHasAudience(r.audience)
    })
    return () => {
      disposed = true
      void window.slidesApi.presenterEnd()
    }
  }, [])

  // Broadcast show state: epoch change = the new page's animations are loaded and loadedRef matches the player cursor
  useEffect(() => {
    const state: ShowSyncState = {
      idx: loadedRef.current.idx,
      fresh: loadedRef.current.fresh,
      played: player.played,
      playing: player.playing,
      ended,
      black: blank === 'black',
      white: blank === 'white',
      triggers: player.triggerSync,
    }
    window.slidesApi.presenterSync(state)
  }, [player.epoch, player.played, player.playing, player.triggerSync, ended, blank])

  // each slide keeps its ink for the rest of the show; the audience window is sent what the pane shows
  const ink = useShowInk(
    order[pos],
    slides[order[pos]!] ? slides[order[pos]!]!.heightPx / slides[order[pos]!]!.widthPx : 9 / 16,
    window.slidesApi.presenterInk,
  )
  useEffect(() => setLaser(null), [pos, lap])

  const exitRef = useRef(() => {})
  /** Leaves the view; `kept` is the ink the presenter chose to keep. */
  const leave = (kept?: ShowInk) => onExit(order[Math.min(pos, order.length - 1)] ?? startAt, kept)
  // a show that was drawn on first puts the pointer back and asks about the ink, still up
  exitRef.current = () => {
    // while the question is up only its answer ends the show
    if (askKeep) return
    if (!hasInk(ink.ink)) return leave()
    setTool('none')
    setAskKeep(true)
  }

  // System full screen: requested on entry; kept when switching to normal show (SlideShowView takes over seamlessly)
  const keepFsRef = useRef(false)
  /** Children stay hidden (black root only) until the snap's resize settled — same
   *  windowed-flash guard as SlideShowView's covered gate */
  const [covered, setCovered] = useState(false)
  useEffect(() => {
    // Same cover mechanics as SlideShowView: one main-side call bleeds the view over
    // the tab strip and snaps the window (macOS simpleFullScreen, no Space animation);
    // HTML fullscreen is only used off-macOS where it is instant.
    let alive = true
    const snapped = window.slidesApi.setShowFullScreen?.(true) ?? Promise.resolve()
    void snapped
      .catch(() => {})
      .then(() => {
        if (!IS_MAC) void document.documentElement.requestFullscreen?.().catch(() => {})
        // Same settle condition as SlideShowView: viewport spans the whole
        // screen in BOTH dimensions — no bleed-only or full-width-only
        // intermediate passes. Deadline covers stale preloads that never snap.
        const deadline = performance.now() + 500
        const reveal = () => {
          if (!alive) return
          const w = window.innerWidth
          const h = window.innerHeight
          const settled = w >= screen.width && h >= screen.height
          if (!settled && performance.now() < deadline) {
            requestAnimationFrame(reveal)
            return
          }
          setSize({ w, h })
          setCovered(true)
        }
        requestAnimationFrame(reveal)
      })
    return () => {
      alive = false
      if (!keepFsRef.current) {
        if (document.fullscreenElement) void document.exitFullscreen().catch(() => {})
        void window.slidesApi.setShowFullScreen?.(false)
      }
      liftShowCurtain()
    }
  }, [])

  // Curtain from startPresenterView: needed only until the presenter reveals
  useEffect(() => {
    if (covered) liftShowCurtain()
  }, [covered])

  useEffect(() => {
    const onResize = () => setSize({ w: window.innerWidth, h: window.innerHeight })
    window.addEventListener('resize', onResize)
    return () => window.removeEventListener('resize', onResize)
  }, [])

  const goTo = useCallback((nextPos: number, fresh: boolean) => {
    // nothing moves the show while the keep-ink question is up
    if (!showMayMove(askKeepRef.current)) return
    navModeRef.current = fresh ? 'fresh' : 'all'
    setPos(nextPos)
  }, [])

  const visitedRef = useRef<number[]>([])
  const lastPosRef = useRef(pos)
  /** Out of a custom show an action linked to, back onto the link's slide */
  const { leave: leaveLinkedShow } = sequence
  const backFromShow = useCallback(() => {
    const back = leaveLinkedShow()
    if (!back) return false
    visitedRef.current = back.visited
    lastPosRef.current = back.pos
    goTo(back.pos, false)
    // the position may be the same number in both sequences: the lap loads the slide again
    setLap((n) => n + 1)
    return true
  }, [leaveLinkedShow, goTo])

  const next = useCallback(() => {
    // nothing moves the show while the keep-ink question is up
    if (!showMayMove(askKeepRef.current)) return
    if (ended) {
      exitRef.current()
      return
    }
    // Advance in-page animations first; turn the page only when this page's animations are done
    if (player.advance()) return
    const step = showStepAfter(pos, order.length, loop && returnSlide == null)
    if (!step) return returnSlide == null ? setEnded(true) : void backFromShow()
    goTo(step.pos, true)
    if (step.restart) setLap((n) => n + 1)
  }, [ended, pos, order.length, loop, goTo, player.advance, returnSlide, backFromShow]) // eslint-disable-line react-hooks/exhaustive-deps

  const prev = useCallback(() => {
    // nothing moves the show while the keep-ink question is up
    if (!showMayMove(askKeepRef.current)) return
    if (ended) {
      setEnded(false)
      return
    }
    if (pos > 0) goTo(pos - 1, false)
  }, [ended, pos, goTo])

  // Action Settings on the current slide: jumps, sounds and highlights, as in the full-screen show
  const actionsRef = useSlideActions(slides.length)
  const [flash, setFlash] = useState<ActionFlashState | null>(null)
  const hoveredRef = useRef<string | null>(null)
  const hoverArmedRef = useRef(true)
  useEffect(() => {
    if (lastPosRef.current !== pos) visitedRef.current.push(lastPosRef.current)
    lastPosRef.current = pos
    setFlash(null)
    hoveredRef.current = null
  }, [pos])
  useEffect(() => stopActionSound, [])
  /** the pointer's place on the slide, in the slide's own px */
  const slidePoint = (e: React.MouseEvent<HTMLElement>) => {
    const rect = e.currentTarget.getBoundingClientRect()
    const k = (slide?.widthPx ?? 0) / rect.width
    return { x: (e.clientX - rect.left) * k, y: (e.clientY - rect.top) * k }
  }
  const objectActionAt = (at: { x: number; y: number }, event: 'click' | 'hover') => {
    const cur = order[pos]
    const actions = cur != null ? actionsRef.current[cur] : undefined
    if (!actions?.size || !slide || cur == null) return null
    const hit = actionAt(slide.nodes, at.x, at.y, actions, event, player.states)
    return hit && { ...hit, slideIndex: cur }
  }
  const runObjectAction = (hit: NonNullable<ReturnType<typeof objectActionAt>>) => {
    playActionSound(hit.slideIndex, hit.action)
    if (hit.action.highlight) setFlash({ box: hit.box, nonce: performance.now() })
    const { link } = hit.action
    if (link?.kind === 'customshow') {
      const into = sequence.enter(link, pos, visitedRef.current)
      if (!into) return
      visitedRef.current = []
      lastPosRef.current = into.pos
      goTo(into.pos, true)
      setLap((n) => n + 1)
      setEnded(false)
      return
    }
    if (link && isFileLink(link)) {
      openFileLink(link)
      return
    }
    const move = link && linkMove(link, order, pos)
    if (!move) return
    if (move.type === 'url') window.open(move.url, '_blank', 'noreferrer')
    else if (move.type === 'end') exitRef.current()
    else if (move.type === 'goto') goTo(move.pos, true)
    else {
      // the slide before the one being left; the pop keeps this jump from recording itself
      const back = visitedRef.current.pop()
      if (back == null) {
        if (!backFromShow()) return
      } else {
        lastPosRef.current = back
        goTo(back, false)
      }
    }
    setEnded(false)
  }

  // H: the hidden slide joins the play order right after this one, then the show moves onto it
  const pendingHiddenRef = useRef<number | null>(null)
  const showHidden = useCallback(() => {
    const cur = order[pos]
    const idx =
      cur == null || ended ? null : hiddenSlideAfter(slides, cur, order, sequence.customOrder)
    if (idx == null) return
    pendingHiddenRef.current = idx
    setRevealed((r) => new Set(r).add(idx))
  }, [order, pos, ended, slides, sequence.customOrder])
  useEffect(() => {
    const idx = pendingHiddenRef.current
    if (idx == null) return
    pendingHiddenRef.current = null
    const p = order.indexOf(idx)
    if (p >= 0) goTo(p, true)
  }, [order, goTo])

  // Navigation sent back from the audience window (clicks/keys)
  const nextRef = useRef(next)
  nextRef.current = next
  const prevRef = useRef(prev)
  prevRef.current = prev
  useEffect(
    () =>
      window.slidesApi.onAudienceNav((sent) => {
        // the audience window cannot move a show the keep-ink question holds
        if (!showMayMove(askKeepRef.current)) return
        // a click on the audience's slide does what the same click in the slide pane does
        const click = typeof sent === 'object' ? sent.click : null
        const shown = slideRef.current
        if (click) {
          const does = clickDoesRef.current
          if (does === 'nothing') return
          if (
            does === 'act' &&
            shown &&
            clickSlideRef.current({ x: click.x * shown.widthPx, y: click.y * shown.heightPx })
          )
            return
        }
        const action = typeof sent === 'object' ? 'next' : sent
        const r = reduceAudienceNav(showKeysRef.current, action)
        setKeys(r.state)
        if (r.action.type === 'next') nextRef.current()
        else if (r.action.type === 'prev') prevRef.current()
        else if (r.action.type === 'exit') exitRef.current()
      }),
    [setKeys],
  )

  /** A click on the slide: an object's action, else a trigger; false when it hit neither. */
  const clickSlideAt = (at: { x: number; y: number }): boolean => {
    if (!slide) return false
    const acted = objectActionAt(at, 'click')
    if (acted) {
      runObjectAction(acted)
      return true
    }
    const trigger = hitTrigger(slide.nodes, at.x, at.y, player.triggerIds, player.states)
    return !!trigger && player.fire(trigger)
  }
  const clickSlideRef = useRef(clickSlideAt)
  clickSlideRef.current = clickSlideAt

  // one rule for a click in the slide pane and one sent from the audience window
  const clickDoes = slideClickDoes(tool !== 'none', blank, askKeep)
  const clickDoesRef = useRef(clickDoes)
  clickDoesRef.current = clickDoes

  const clearInkRef = useRef(() => {})
  // Keyboard navigation (capture beats the editor's generic shortcuts; keys match SlideShowView)
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      // the keep-ink question owns the keys while it is up
      if (askKeepRef.current) return
      const r = reduceShowKey(showKeysRef.current, e.key, e)
      if (!r) return
      e.preventDefault()
      setKeys(ended ? { ...r.state, screen: 'none' } : r.state)
      switch (r.action.type) {
        case 'nextHidden':
          showHidden()
          return
        case 'eraseInk':
          clearInkRef.current()
          return
        case 'pointer':
          // the presenter's own pointer is never hidden: only the tools answer
          if (r.action.mode === 'toggle' || r.action.mode === 'hidden') return
          if (r.action.mode === 'laser' || isInkPointer(r.action.mode)) setTool(r.action.mode)
          else setTool('none')
          return
        case 'exit':
          // the question this may raise closes on Esc too: this Esc is spent
          e.stopPropagation()
          exitRef.current()
          return
        case 'next':
          next()
          return
        case 'prev':
          prev()
          return
        case 'first':
          setEnded(false)
          goTo(0, false)
          return
        case 'last':
          setEnded(false)
          goTo(order.length - 1, false)
          return
        case 'goto': {
          const p = gotoPosition(r.action.slideNumber, order)
          if (p == null) return
          setEnded(false)
          goTo(p, false)
          return
        }
      }
    }
    window.addEventListener('keydown', onKey, true)
    return () => window.removeEventListener('keydown', onKey, true)
  }, [next, prev, goTo, order, ended, setKeys, tool, showHidden])

  // Scroll the current thumbnail into view
  const filmRef = useRef<HTMLDivElement>(null)
  useEffect(() => {
    filmRef.current
      ?.querySelector('.pv-film-cur')
      ?.scrollIntoView({ block: 'nearest', inline: 'nearest', behavior: 'smooth' })
  }, [pos])

  const clearInk = ink.eraseAll
  clearInkRef.current = clearInk

  // ── Ink pointer events (normalized coordinates, each side restores its own) ────────────
  const normPoint = useCallback((e: React.PointerEvent): { x: number; y: number } | null => {
    const r = stageboxRef.current?.getBoundingClientRect()
    if (!r || r.width === 0 || r.height === 0) return null
    return {
      x: Math.min(1, Math.max(0, (e.clientX - r.left) / r.width)),
      y: Math.min(1, Math.max(0, (e.clientY - r.top) / r.height)),
    }
  }, [])

  const onStagePointerDown = (e: React.PointerEvent) => {
    if (tool === 'none' || tool === 'laser' || blank !== 'none') return
    const p = normPoint(e)
    if (!p) return
    e.currentTarget.setPointerCapture(e.pointerId)
    ink.press(tool, p.x, p.y)
  }

  const onStagePointerMove = (e: React.PointerEvent) => {
    const p = normPoint(e)
    if (!p) return
    if (tool === 'laser') {
      setLaser(p)
      const now = performance.now()
      if (now - laserSentAtRef.current > 30) {
        laserSentAtRef.current = now
        window.slidesApi.presenterInk({ type: 'laser', x: p.x, y: p.y })
      }
    } else if (tool !== 'none') ink.drag(tool, p.x, p.y)
  }

  const onStagePointerUp = ink.release

  const onStagePointerLeave = useCallback(() => {
    if (tool === 'laser') {
      setLaser(null)
      window.slidesApi.presenterInk({ type: 'laser', x: -1, y: -1 })
    }
  }, [tool])

  if (!slide) return null

  // Left main area auto-fit: subtract the right column/top bar/timer row/toolbar/thumbnail strip, then take the max fit by aspect ratio
  const ar = slide.widthPx / slide.heightPx
  const mainW = size.w - SIDE_W
  const mainH = size.h - TOP_H - TIMER_H - BOTTOM_H - FILM_H
  const fitW = Math.max(80, Math.round(Math.min(mainW - 48, (mainH - 16) * ar)))
  const fitH = Math.round(fitW / ar)

  const nextPos = nextPreviewPos(pos, order.length, loop && returnSlide == null, ended)
  // past the end of a custom show linked with Show and return comes the link's slide
  const nextIdx = nextPos != null ? order[nextPos]! : ended ? null : returnSlide
  const nextSlide = nextIdx == null ? null : (slides[nextIdx] ?? null)
  const notes = allNotes[order[pos]!] ?? ''
  const notesMaths = allNotesMaths[order[pos]!] ?? []

  const useShow = () => {
    if (!showMayMove(askKeep)) return
    keepFsRef.current = true
    onUseSlideShow?.(order[Math.min(pos, order.length - 1)] ?? startAt)
  }

  return (
    <div className={`presenter${covered ? '' : ' pv-uncovered'}`}>
      <div className="pv-top">
        <button
          className="pv-top-btn pv-top-exit"
          onClick={() => exitRef.current()}
          data-tip={t('panePresenterEndTip')}
        >
          ⊗ {t('panePresenterEndShow')}
        </button>
        <button
          className="pv-top-btn"
          disabled={!hasAudience}
          onClick={() => void window.slidesApi.presenterSwap()}
          data-tip={hasAudience ? t('panePresenterSwapTip') : t('panePresenterNoSecond')}
        >
          ⇄ {t('panePresenterSwap')}
        </button>
        {onUseSlideShow && (
          <button className="pv-top-btn" onClick={useShow} data-tip={t('panePresenterUseShowTip')}>
            ▤ {t('panePresenterUseShow')}
          </button>
        )}
        <div className="pv-top-spacer" />
        {!hasAudience && <span className="pv-top-hint">{t('panePresenterSingleHint')}</span>}
      </div>
      <div className="pv-body">
        <div className="pv-left">
          <div className="pv-timer-row">
            <span className="pv-timer" data-tip={t('panePresenterElapsed')}>
              {fmtElapsed(elapsed)}
            </span>
            <button
              className="pv-mini-btn"
              onClick={() => setPaused((v) => !v)}
              data-tip={paused ? t('panePresenterResume') : t('panePresenterPause')}
              aria-label={paused ? t('panePresenterResume') : t('panePresenterPause')}
            >
              {paused ? '▶' : '❚❚'}
            </button>
            <button
              className="pv-mini-btn"
              onClick={() => {
                setElapsed(0)
                setPaused(false)
              }}
              data-tip={t('panePresenterRestart')}
              aria-label={t('panePresenterRestart')}
            >
              ↻
            </button>
            <div className="pv-top-spacer" />
            <span className="pv-clock" data-tip={t('panePresenterClock')}>
              {clock}
            </span>
          </div>
          <div
            className="pv-stage"
            onClick={
              clickDoes === 'nothing'
                ? undefined
                : () => (clickDoes === 'act' ? next() : setKeys(INITIAL_SHOW_KEYS))
            }
          >
            {ended ? (
              <div className="pv-end">{t('panePresenterEnded')}</div>
            ) : (
              <div
                ref={stageboxRef}
                className={`pv-stagebox${tool !== 'none' ? ` pv-tool-${tool}` : ''}`}
                style={{ width: fitW, height: fitH }}
                onPointerDown={onStagePointerDown}
                onPointerMove={onStagePointerMove}
                onPointerUp={onStagePointerUp}
                onPointerCancel={onStagePointerUp}
                onPointerLeave={onStagePointerLeave}
                onMouseMove={(e) => {
                  if (tool !== 'none' || blank !== 'none') return
                  const over = objectActionAt(slidePoint(e), 'hover')
                  // as in the show: a mouse-over jump does not chain into the slide it lands on
                  if (!over) hoverArmedRef.current = true
                  else if (hoverArmedRef.current && over.sourceId !== hoveredRef.current) {
                    if (over.action.link) hoverArmedRef.current = false
                    runObjectAction(over)
                  }
                  hoveredRef.current = over?.sourceId ?? null
                }}
                onClick={(e) => {
                  // a trigger object plays its effects, here and on the audience screen
                  // a black or white screen takes the click that lifts it
                  if (clickDoes !== 'act') return
                  // an object with Action Settings takes the click: its jump, sound and highlight
                  // anywhere else the click reaches the pane's own handler → next
                  if (clickSlideAt(slidePoint(e))) e.stopPropagation()
                }}
              >
                <AnimatedSlideStage
                  slide={slide}
                  images={images}
                  width={fitW}
                  states={player.states}
                />
                <ShowMediaLayer
                  key={order[pos]!}
                  slide={slide}
                  slideIndex={order[pos]!}
                  width={fitW}
                  commands={player.mediaCmds}
                  epoch={player.epoch}
                  mediaBase={player.mediaBase}
                  muted
                  interactive={false}
                />
                <InkLayer strokes={ink.strokes} laser={laser} width={fitW} height={fitH} />
                <ActionFlash
                  flash={flash}
                  slideWidth={slide.widthPx}
                  slideHeight={slide.heightPx}
                  onDone={() => setFlash(null)}
                />
                {blank !== 'none' && (
                  <div
                    className={blank === 'black' ? 'pv-black' : 'pv-white'}
                    data-tip={t(
                      blank === 'black' ? 'panePresenterBlackOn' : 'panePresenterWhiteOn',
                    )}
                  />
                )}
              </div>
            )}
          </div>
          <div className="pv-bottomrow">
            <div className="pv-tools">
              <button
                className={`pv-tool-btn${tool === 'pen' ? ' pv-tool-on' : ''}`}
                onClick={() => setTool((cur) => (cur === 'pen' ? 'none' : 'pen'))}
                data-tip={t('panePresenterPen')}
                aria-label={t('panePresenterPen')}
              >
                ✎
              </button>
              <button
                className={`pv-tool-btn${tool === 'highlighter' ? ' pv-tool-on' : ''}`}
                onClick={() => setTool((cur) => (cur === 'highlighter' ? 'none' : 'highlighter'))}
                data-tip={t('paneShowMenuPointerHighlighter')}
                aria-label={t('paneShowMenuPointerHighlighter')}
              >
                ▬
              </button>
              <button
                className={`pv-tool-btn${tool === 'eraser' ? ' pv-tool-on' : ''}`}
                onClick={() => setTool((cur) => (cur === 'eraser' ? 'none' : 'eraser'))}
                data-tip={t('paneShowMenuPointerEraser')}
                aria-label={t('paneShowMenuPointerEraser')}
              >
                ◧
              </button>
              {tool === 'pen' && (
                <span className="pv-pen-colors" role="group" aria-label={t('paneShowMenuPenColor')}>
                  {SHOW_PEN_COLORS.map((c) => (
                    <button
                      key={c.color}
                      className={`pv-pen-color${ink.colors.pen === c.color ? ' pv-pen-color-on' : ''}`}
                      // the swatch shows the ink itself, the same in both themes
                      style={{ background: c.color }}
                      onClick={() => ink.setColor('pen', c.color)}
                      data-tip={t(c.label)}
                      aria-label={t(c.label)}
                    />
                  ))}
                </span>
              )}
              <button
                className={`pv-tool-btn${tool === 'laser' ? ' pv-tool-on' : ''}`}
                onClick={() => setTool((cur) => (cur === 'laser' ? 'none' : 'laser'))}
                data-tip={t('panePresenterLaser')}
                aria-label={t('panePresenterLaser')}
              >
                ◉
              </button>
              <button
                className="pv-tool-btn"
                disabled={ink.strokes.length === 0}
                onClick={clearInk}
                data-tip={t('panePresenterEraseInk')}
                aria-label={t('panePresenterEraseInk')}
              >
                ⌫
              </button>
              <button
                className={`pv-tool-btn${blank === 'black' ? ' pv-tool-on' : ''}`}
                onClick={() => setKeys(toggleScreen(showKeysRef.current, 'black'))}
                data-tip={t('panePresenterBlackTip')}
                aria-label={t('panePresenterBlackTip')}
              >
                ▮
              </button>
            </div>
            <div className="pv-nav">
              <button
                className="pv-round"
                disabled={!ended && pos === 0}
                onClick={prev}
                data-tip={t('panePresenterPrevTip')}
                aria-label={t('panePresenterPrevTip')}
              >
                ‹
              </button>
              <div className="pv-nav-mid">
                <div className="pv-nav-label">
                  {t('panePresenterSlideOf', { cur: pos + 1, total: order.length })}
                </div>
                <div className="pv-progress">
                  <div style={{ width: `${Math.round(((pos + 1) / order.length) * 100)}%` }} />
                </div>
              </div>
              <button
                className="pv-round"
                onClick={next}
                data-tip={t('panePresenterNextTip')}
                aria-label={t('panePresenterNextTip')}
              >
                ›
              </button>
            </div>
            <div className="pv-tools" style={{ visibility: 'hidden' }} aria-hidden />
          </div>
        </div>
        <div className="pv-side">
          <div className="pv-section-label">{t('panePresenterNextSlide')}</div>
          <div className="pv-next">
            {nextSlide ? (
              <SlideThumb slide={nextSlide} images={images} width={SIDE_W - 28} />
            ) : (
              <div className="pv-next-none">{ended ? '—' : t('panePresenterLastSlide')}</div>
            )}
          </div>
          <div className="pv-section-label">{t('panePresenterNotes')}</div>
          <div className="pv-notes" style={{ fontSize: noteSize }}>
            {!notes.trim()
              ? t('panePresenterNoNotes')
              : !notesMaths.length
                ? notes
                : notesSegments(notes, notesMaths).map((line, i) => (
                    <React.Fragment key={i}>
                      {i > 0 && '\n'}
                      {line.map((seg, j) =>
                        typeof seg === 'string' ? (
                          seg
                        ) : (
                          <span
                            key={j}
                            className="notes-eq"
                            dangerouslySetInnerHTML={{ __html: seg.mathml }}
                          />
                        ),
                      )}
                    </React.Fragment>
                  ))}
          </div>
          <div className="pv-notes-size">
            <button
              className="pv-mini-btn"
              onClick={() => setNoteSize((s) => Math.min(28, s + 2))}
              data-tip={t('panePresenterNotesBigger')}
            >
              A⁺
            </button>
            <button
              className="pv-mini-btn"
              onClick={() => setNoteSize((s) => Math.max(11, s - 2))}
              data-tip={t('panePresenterNotesSmaller')}
            >
              A⁻
            </button>
          </div>
        </div>
      </div>
      <div className="pv-film" ref={filmRef}>
        {order.map((idx, i) => (
          <div
            key={idx}
            className={`pv-film-item${i === pos ? ' pv-film-cur' : ''}`}
            onClick={() => {
              setEnded(false)
              goTo(i, false)
            }}
            data-tip={t('panePresenterFilmSlideN', { n: i + 1 })}
          >
            <SlideThumb slide={slides[idx]!} images={images} width={150} />
          </div>
        ))}
      </div>
      {askKeep && <KeepInkDialog onDiscard={() => leave()} onKeep={() => leave(ink.ink)} />}
    </div>
  )
}
