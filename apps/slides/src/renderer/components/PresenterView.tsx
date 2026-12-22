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
import type {
  ActionTargetOp,
  AnimationItem,
  ShowMenuPick,
  ShowSetup,
  ShowSyncState,
  ShowTiming,
} from '../../shared/ipc'
import { AnimatedSlideStage, useAnimPlayer } from './AnimatedSlide'
import { useTransitionSound } from './use-transition-sound'
import { ShowMediaLayer } from './ShowMediaLayer'
import { useI18n } from '../i18n/locale'
import { SlideThumb } from '../SlideThumb'
import { notesMathOf } from '../notes-math'
import { notesSegments, type NotesMath } from '../../shared/notes-math'
import { InkLayer } from './ShowInk'
import { useShowInk, type ShowInkPointer } from '../use-show-ink'
import {
  DEFAULT_INK_COLOR,
  DEFAULT_LASER_COLOR,
  SHOW_PEN_COLORS,
  hasInk,
  type ShowInk,
} from '../show-ink'
import { KeepInkDialog } from './KeepInkDialog'
import {
  INITIAL_SHOW_KEYS,
  reduceAudienceNav,
  isInkPointer,
  reduceShowKey,
  heldInput,
  showHold,
  slideClickDoes,
  toggleScreen,
  type ShowKeyState,
  type ShowScreen,
} from '../show-keys'
import { registerShowRemote, runShowNav, type ShowRemote } from '../show-remote'
import { liftShowCurtain } from '../show-actions'
import { leaveShowFullscreen } from '../show-fullscreen'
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
  type ShowSeqState,
  hiddenSlideAfter,
  nextPreviewPos,
  presenterLoops,
  showAnimations,
  showStepAfter,
} from '../slideshow-utils'
import { useLinkedShow, type LinkedShow } from '../linked-show'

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

/** One per linked presentation played, for the audience window to tell the decks apart */
let linkedDeckTokens = 0
/** A key one view acted on: the view under it may be released before the same event reaches it */
const spentKeys = new WeakSet<Event>()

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
  nested,
  linkedNotes,
  keepLinkedInk,
  resumeLinked,
  resumeSequence,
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
  onUseSlideShow?: (lastIndex: number, sequence?: ShowSeqState) => void
  /**
   * A presentation the show linked to, played over that show's Presenter View and in its
   * audience window: it runs once and its end screen comes back to that show.
   */
  nested?: boolean
  /** The notes of a nested show's presentation (the window's own reads are the editor's deck) */
  linkedNotes?: LinkedShow['notes']
  /** Keep on a nested show's ink question; resolves false when the reader cancelled and the show stays up */
  keepLinkedInk?: (ink: ShowInk) => Promise<boolean>
  /** The presentation the full-screen show was playing when Use Presenter View was picked in it: it goes on here */
  resumeLinked?: LinkedShow
  /** The custom show a link led to in the full-screen show, handed over the same way */
  resumeSequence?: ShowSeqState
}) {
  const { t } = useI18n()
  // Playback sequence (original indexes): hidden pages skipped; the start page kept even if hidden (consistent with SlideShowView)
  const [revealed, setRevealed] = useState<ReadonlySet<number>>(
    () => new Set(resumeSequence?.revealed),
  )
  const sequence = useShowSequence(
    slides,
    startAt,
    customOrder,
    revealed,
    customShows,
    resumeSequence,
  )
  const { order, returnSlide } = sequence
  const loop = !nested && presenterLoops(setup)
  const [deckToken] = useState(() => (nested ? ++linkedDeckTokens : 0))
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
  const [laserColor, setLaserColor] = useState(DEFAULT_LASER_COLOR)
  /** how the audience window shows its own arrow while no tool is in hand */
  const [audienceArrow, setAudienceArrow] = useState<'arrow' | 'hidden' | 'visible'>('arrow')
  const [askKeep, setAskKeep] = useState(false)
  /** Keep was answered and the linked presentation is being asked about: no second answer meanwhile */
  const keepingRef = useRef(false)
  const linkedShow = useLinkedShow(resumeLinked)
  const linkedUp = linkedShow.show != null
  /** nothing moves this show while it asks about its ink or plays a presentation it linked to */
  const hold = showHold({ asking: askKeep, loading: linkedShow.busy, linked: linkedUp })
  const held = hold != null
  const holdRef = useRef(hold)
  holdRef.current = hold
  const stageboxRef = useRef<HTMLDivElement>(null)
  const laserSentAtRef = useRef(0)

  // while a linked presentation plays the show's reads answer for it: a deck changed
  // meanwhile is read again once the show is back
  const staleRef = useRef(false)
  const [reread, setReread] = useState(0)
  useEffect(() => {
    if (linkedUp || !staleRef.current) return
    staleRef.current = false
    setReread((n) => n + 1)
  }, [linkedUp])
  useEffect(() => {
    if (linkedUp) {
      staleRef.current = true
      return
    }
    let cancelled = false
    void Promise.all(slides.map((_, i) => window.slidesApi.getAnimations(i, true))).then(
      (lists) => {
        if (!cancelled) setAllAnims(lists)
      },
    )
    void Promise.all(slides.map((_, i) => window.slidesApi.getShowTiming(i))).then((list) => {
      if (!cancelled) setTimings(list)
    })
    return () => {
      cancelled = true
    }
  }, [slides, reread]) // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => {
    if (linkedNotes) {
      setAllNotes(linkedNotes.map((n) => n.text))
      setAllNotesMaths(linkedNotes.map((n) => notesMathOf(n.equations)))
      return
    }
    let cancelled = false
    void Promise.all(slides.map((_, i) => window.slidesApi.getNotes(i))).then((notes) => {
      if (!cancelled) setAllNotes(notes)
    })
    void Promise.all(slides.map((_, i) => window.slidesApi.getNotesEquations(i))).then((eqs) => {
      if (!cancelled) setAllNotesMaths(eqs.map(notesMathOf))
    })
    return () => {
      cancelled = true
    }
  }, [slides, linkedNotes])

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
    const offAudience = window.slidesApi.onPresenterAudienceChanged?.((audience) => {
      if (!disposed) setHasAudience(audience)
    })
    void window.slidesApi.presenterStart().then((r) => {
      if (!disposed) setHasAudience(r.audience)
    })
    return () => {
      disposed = true
      offAudience?.()
      // the audience window stays with the show underneath
      if (!nested) void window.slidesApi.presenterEnd()
    }
  }, [nested])

  // each slide keeps its ink for the rest of the show; the audience window is sent what the pane shows
  const ink = useShowInk(
    order[pos],
    slides[order[pos]!] ? slides[order[pos]!]!.heightPx / slides[order[pos]!]!.widthPx : 9 / 16,
    window.slidesApi.presenterInk,
  )
  const hasStrokes = ink.strokes.length > 0
  const penColor = ink.colors[tool === 'highlighter' ? 'highlighter' : 'pen']

  // Broadcast show state: epoch change = the new page's animations are loaded and loadedRef matches the player cursor
  useEffect(() => {
    // the audience window follows the linked presentation's own Presenter View meanwhile
    if (linkedUp) return
    const state: ShowSyncState = {
      deck: deckToken,
      idx: loadedRef.current.idx,
      fresh: loadedRef.current.fresh,
      played: player.played,
      playing: player.playing,
      ended,
      black: blank === 'black',
      white: blank === 'white',
      triggers: player.triggerSync,
      menu: {
        order: [...order],
        pending: player.pending,
        hasLastViewed: visitedRef.current.length > 0 || sequence.linked,
        pointer: tool === 'none' ? audienceArrow : tool,
        hasInk: hasStrokes,
        penColor,
        laserColor,
        useSlideShow: !!onUseSlideShow,
        customShows: (customShows ?? []).map(({ id, name }) => ({ id, name })),
      },
    }
    window.slidesApi.presenterSync(state)
  }, [
    player.epoch,
    player.played,
    player.playing,
    player.pending,
    player.triggerSync,
    ended,
    blank,
    order,
    tool,
    audienceArrow,
    hasStrokes,
    penColor,
    laserColor,
    onUseSlideShow,
    customShows,
    sequence.linked,
    linkedUp,
    deckToken,
  ])
  useEffect(() => setLaser(null), [pos, lap])
  // back from a linked presentation: the audience window gets this slide's ink again
  const strokesRef = useRef(ink.strokes)
  strokesRef.current = ink.strokes
  const wasLinkedRef = useRef(false)
  useEffect(() => {
    if (wasLinkedRef.current && !linkedUp)
      window.slidesApi.presenterInk({ type: 'set', strokes: strokesRef.current })
    wasLinkedRef.current = linkedUp
  }, [linkedUp])
  const endStrokeRef = useRef(ink.release)
  endStrokeRef.current = ink.release
  // a stroke or a laser dot under way ends where the hold finds it
  useEffect(() => {
    if (!held) return
    endStrokeRef.current()
    setLaser(null)
  }, [held])

  const exitRef = useRef(() => {})
  /** Leaves the view; `kept` is the ink the presenter chose to keep. */
  const leave = (kept?: ShowInk) => onExit(order[Math.min(pos, order.length - 1)] ?? startAt, kept)
  // a show that was drawn on first puts the pointer back and asks about the ink, still up
  exitRef.current = () => {
    // while the question is up only its answer ends the show
    if (askKeep) return
    linkedShow.close()
    if ((nested && !keepLinkedInk) || !hasInk(ink.ink)) return leave()
    setTool('none')
    setAskKeep(true)
  }

  // System full screen: requested on entry; kept when switching to normal show (SlideShowView takes over seamlessly)
  const keepFsRef = useRef(false)
  /** Children stay hidden (black root only) until the snap's resize settled — same
   *  windowed-flash guard as SlideShowView's covered gate */
  const [covered, setCovered] = useState(false)
  useEffect(() => {
    // the Presenter View underneath keeps the screen and the curtain
    if (nested) return setCovered(true)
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
        leaveShowFullscreen()
        void window.slidesApi.setShowFullScreen?.(false)
      }
      liftShowCurtain()
    }
  }, [nested])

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
    // nothing moves the show while it is held
    if (holdRef.current) return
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
    if (holdRef.current) return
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
    if (holdRef.current) return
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
  const playCustomShow = (link: Extract<ActionTargetOp, { kind: 'customshow' }>) => {
    const into = sequence.enter(link, pos, visitedRef.current)
    if (!into) return
    visitedRef.current = []
    lastPosRef.current = into.pos
    goTo(into.pos, true)
    setLap((n) => n + 1)
    setEnded(false)
  }
  /** Last Viewed: the slide before the one being left; false when there is none */
  const lastViewed = (): boolean => {
    // the pop keeps this jump from recording itself
    const back = visitedRef.current.pop()
    if (back == null) return backFromShow()
    lastPosRef.current = back
    goTo(back, false)
    return true
  }
  const useShowRef = useRef(() => {})
  /** A row picked in the audience window's right-click menu */
  const pickMenu = (pick: ShowMenuPick) => {
    switch (pick.type) {
      case 'lastViewed':
        if (lastViewed()) setEnded(false)
        return
      case 'goTo':
        if (pick.pos < 0 || pick.pos >= order.length) return
        setEnded(false)
        goTo(pick.pos, false)
        return
      case 'customShow':
        playCustomShow({ kind: 'customshow', id: Number(pick.id) })
        return
      case 'screen':
        if (!ended) setKeys(toggleScreen(showKeysRef.current, pick.screen))
        return
      case 'pointer':
        if (pick.pointer === 'arrow' || pick.pointer === 'hidden' || pick.pointer === 'visible') {
          setAudienceArrow(pick.pointer)
          setTool('none')
        } else setTool(pick.pointer)
        return
      case 'laserColor':
        setLaserColor(pick.color ?? DEFAULT_LASER_COLOR)
        return
      case 'swapDisplays':
        void window.slidesApi.presenterSwap()
        return
      case 'useSlideShow':
        useShowRef.current()
        return
      case 'penColor': {
        const drawing = tool === 'highlighter' ? 'highlighter' : 'pen'
        ink.setColor(drawing, pick.color ?? DEFAULT_INK_COLOR[drawing])
        return
      }
      case 'eraseInk':
        ink.eraseAll()
        return
    }
  }
  const pickMenuRef = useRef(pickMenu)
  pickMenuRef.current = pickMenu
  const runObjectAction = (hit: NonNullable<ReturnType<typeof objectActionAt>>) => {
    playActionSound(hit.slideIndex, hit.action)
    if (hit.action.highlight) setFlash({ box: hit.box, nonce: performance.now() })
    const { link } = hit.action
    if (link?.kind === 'customshow') {
      playCustomShow(link)
      return
    }
    if (link && isFileLink(link)) {
      if (link.kind === 'presentation') linkedShow.open(link)
      else openFileLink(link)
      return
    }
    const move = link && linkMove(link, order, pos)
    if (!move) return
    if (move.type === 'url') window.open(move.url, '_blank', 'noreferrer')
    else if (move.type === 'end') exitRef.current()
    else if (move.type === 'goto') goTo(move.pos, true)
    else if (!lastViewed()) return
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
        // the audience window cannot move a held show: a linked presentation's own view answers it
        if (heldInput(holdRef.current, 'audience') !== 'run') return
        if (typeof sent === 'object' && 'menu' in sent) return pickMenuRef.current(sent.menu)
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
  const clickDoes = slideClickDoes(tool !== 'none', blank, held)
  const clickDoesRef = useRef(clickDoes)
  clickDoesRef.current = clickDoes

  const clearInkRef = useRef(() => {})
  const remoteRef = useRef<ShowRemote | null>(null)
  remoteRef.current = {
    nav: (action) => {
      if (heldInput(holdRef.current, 'key') !== 'run') return 'held'
      const blank = showKeysRef.current.screen !== 'none'
      setKeys(INITIAL_SHOW_KEYS)
      if (blank) return 'restored'
      runShowNav(action, { next, prev, goTo: (p) => goTo(p, false), setEnded, order })
      return 'ran'
    },
    at: () => ({ pos, slide: (order[pos] ?? 0) + 1, ended }),
  }
  useEffect(
    () =>
      registerShowRemote({
        nav: (action) => remoteRef.current!.nav(action),
        at: () => remoteRef.current!.at(),
      }),
    [],
  )

  // Keyboard navigation (capture beats the editor's generic shortcuts; keys match SlideShowView)
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      // the keep-ink question and a linked presentation's view have key handling of their own
      const taken = spentKeys.has(e) ? 'drop' : heldInput(holdRef.current, 'key')
      if (taken === 'consume') {
        e.preventDefault()
        e.stopPropagation()
      }
      if (taken !== 'run') return
      const r = reduceShowKey(showKeysRef.current, e.key, e)
      if (!r) return
      spentKeys.add(e)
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
        case 'prev':
        case 'first':
        case 'last':
        case 'goto':
          runShowNav(r.action, { next, prev, goTo: (p) => goTo(p, false), setEnded, order })
          return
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
    if (held) return
    keepFsRef.current = true
    onUseSlideShow?.(
      order[Math.min(pos, order.length - 1)] ?? startAt,
      sequence.linked ? { ...sequence.state, revealed: [...revealed] } : undefined,
    )
  }
  useShowRef.current = useShow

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
                  if (held || tool !== 'none' || blank !== 'none') return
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
                  triggerSounds={player.triggerSounds}
                  epoch={player.epoch}
                  mediaBase={player.mediaBase}
                  muted
                  interactive={false}
                />
                <InkLayer
                  strokes={ink.strokes}
                  laser={laser}
                  laserColor={laserColor}
                  width={fitW}
                  height={fitH}
                />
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
      {askKeep && (
        <KeepInkDialog
          onDiscard={() => leave()}
          onKeep={() => {
            if (!keepLinkedInk) return leave(ink.ink)
            if (keepingRef.current) return
            keepingRef.current = true
            void keepLinkedInk(ink.ink).then((left) => {
              keepingRef.current = false
              if (left) leave()
              else setAskKeep(false)
            })
          }}
        />
      )}
      {linkedShow.show && (
        <PresenterView
          nested
          slides={linkedShow.show.slides}
          images={linkedShow.show.images}
          startAt={linkedShow.show.startAt}
          customShows={linkedShow.show.customShows}
          setup={setup}
          linkedNotes={linkedShow.show.notes}
          resumeSequence={linkedShow.show.sequence}
          onExit={linkedShow.close}
          keepLinkedInk={linkedShow.show.canKeepInk ? linkedShow.keepInk : undefined}
        />
      )}
    </div>
  )
}
