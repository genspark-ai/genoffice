/**
 * Slide show — the full-screen playback view.
 *
 * - A black show layer covering the whole window, attempting system full screen (restored on exit)
 * - The playback sequence skips hidden slides (starting from a hidden slide still plays it)
 * - Moving forward plays the target page's transition effect (CSS approximations of fade/push/wipe/split/circle/random)
 * - In-page shape animations (Animations tab): moving forward plays animations step by step, turning the page only when done;
 *   going back/jumping shows the all-animations-finished state
 * - →/space/enter/PgDn/click next step/page; ←/PgUp previous page; Home/End first/last page;
 *   B/. black screen, W/, white screen (any key or click restores); digits + Enter jump to that
 *   slide number; Esc exits; advancing past the last page shows the "end of show" black screen
 * - N/P/Delete navigate, H plays a hidden next slide, A or = hides the pointer, ⌘P pen, ⌘L laser,
 *   ⌘A arrow, E erases the ink, - and ⌘. end the show (PowerPoint for Mac)
 * - Right-click opens PowerPoint's show menu (next/previous/last viewed/see all slides/screen/end)
 */
import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react'
import type Konva from 'konva'
import type { RenderNode, RenderSlide, ShapeRenderNode } from '@genoffice/pptx-render'
import type {
  AnimationItem,
  ActionTargetOp,
  LinkTargetOp,
  ShapeKey,
  ShowSetup,
  ShowTiming,
  TransitionKind,
} from '../../shared/ipc'
import { RecordingBar } from '../narration/RecordingBar'
import { useNarrationRecording, type NarrationTake } from '../narration/use-recording'
import { AnimatedSlideStage, useAnimPlayer } from './AnimatedSlide'
import { hitTrigger } from '../animation-play'
import {
  actionAt,
  isFileLink,
  openFileLink,
  playActionSound,
  stopActionSound,
  useShowSequence,
  useSlideActions,
} from '../show-object-actions'
import { ActionFlash, type ActionFlashState } from './ActionFlash'
import { useTransitionSound } from './use-transition-sound'
import { ShowMediaLayer } from './ShowMediaLayer'
import { useI18n } from '../i18n/locale'
import { transitionPlay, type TransitionPlay } from '../transition-options'
import { needsParts, snapshotStage, TransitionCanvas } from './TransitionCanvas'
import { MorphStage, morphOption } from './MorphStage'
import { ContextMenu } from './ContextMenu'
import {
  INITIAL_SHOW_KEYS,
  isInkPointer,
  nextPointer,
  showMayMove,
  heldInput,
  showHold,
  type ShowInput,
  pushVisited,
  reduceShowKey,
  toggleScreen,
  type ShowKeyState,
  type ShowPointer,
  type ShowScreen,
} from '../show-keys'
import { registerShowRemote, runShowNav, type ShowRemote } from '../show-remote'
import { InkLayer } from './ShowInk'
import { useShowInk } from '../use-show-ink'
import { DEFAULT_INK_COLOR, DEFAULT_LASER_COLOR, hasInk, type ShowInk } from '../show-ink'
import { KeepInkDialog } from './KeepInkDialog'
import { slideTitleText } from '../zoom-actions'
import { buildShowMenu } from '../show-menu'
import { usePointerRest } from '../show-pointer-rest'
import {
  type CustomShow,
  finishRehearse,
  formatClock,
  hiddenSlideAfter,
  rehearseAfterTransition,
  showAdvanceDelay,
  showClickAction,
  showAnimations,
  showStepAfter,
  startRehearse,
  switchRehearsePage,
  type RehearseTiming,
  kioskTakesClick,
  kioskTakesKey,
  showOffersPresenterView,
  type ShowSeqState,
  showTypeRules,
} from '../slideshow-utils'
import { liftShowCurtain } from '../show-actions'
import { fullscreenIsLeaving, leaveShowFullscreen } from '../show-fullscreen'
import { useLinkedShow, type LinkedShow } from '../linked-show'

const IS_MAC = navigator.platform.toLowerCase().includes('mac')

export function SlideShowView({
  slides,
  images,
  startAt,
  onExit,
  customOrder,
  customShows,
  rehearseMode,
  onRehearseDone,
  recordMode,
  onRecordDone,
  setup,
  nested,
  keepLinkedInk,
  onUsePresenterView,
  resumeSequence,
}: {
  slides: RenderSlide[]
  images: Map<string, HTMLImageElement>
  /** Start page (original index) */
  startAt: number
  /** Exit the show; lastIndex is the original index of the page dwelt on (for locating back in the edit view) */
  /** `ink` is what the presenter chose to keep of the show's ink, by slide */
  onExit: (lastIndex: number, ink?: ShowInk) => void
  /** Custom show: a specified playback sequence (original indexes), replacing the default full order when non-empty */
  customOrder?: number[]
  /** The deck's custom shows, for actions that link to one */
  customShows?: readonly CustomShow[]
  /** Rehearsal timing mode: shows a timer bar at the top and records each page's dwell time */
  rehearseMode?: boolean
  /** Rehearsal-end callback (called before onExit on exit); perPageSec is by original page index, unvisited pages are 0 */
  onRehearseDone?: (perPageSec: number[]) => void
  /** Record mode (Slide Show > Record): records the microphone narration of each slide */
  recordMode?: boolean
  /** Called before onExit with the recording, which resolves once the microphone stops */
  onRecordDone?: (take: Promise<NarrationTake | null>) => void
  /** Set Up Show: looping, narration, animations, saved timings; absent plays everything once */
  setup?: ShowSetup
  /**
   * Hands the show over to Presenter View at the slide on screen; `linked` is the
   * presentation it linked to and was playing, which goes on there.
   */
  onUsePresenterView?: (
    lastIndex: number,
    ink?: ShowInk,
    linked?: LinkedShow,
    sequence?: ShowSeqState,
  ) => void
  /**
   * A presentation another show linked to, played over that show in its window:
   * it runs once and its end screen comes back to that show.
   */
  nested?: boolean
  /**
   * Keep on the ink question of a nested show: the ink goes into the linked presentation.
   * Resolves false when the reader cancelled, and the show stays up. Without it the ink
   * of a nested show is not asked about.
   */
  keepLinkedInk?: (ink: ShowInk) => Promise<boolean>
  /** The custom show a link led to in Presenter View when Use Slide Show was picked: it goes on here */
  resumeSequence?: ShowSeqState
}) {
  const { t } = useI18n()
  // Playback sequence (original indexes): hidden pages skipped (except the start page); custom shows use the given order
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
  const { order } = sequence
  const [pos, setPos] = useState(() => Math.max(0, order.indexOf(startAt)))
  // a recording or a rehearsal runs through once, whatever the deck's setup says
  // kiosk: runs by itself in a loop, only Esc and the slide's own links and triggers answer;
  // windowed: the show stays in the app window
  const rules = showTypeRules(setup, !recordMode && !rehearseMode)
  const { kiosk, windowed } = rules
  const loop = rules.loop && !nested
  /** Counts loops back onto the slide already shown (a one-slide show) */
  const [lap, setLap] = useState(0)
  const [ended, setEnded] = useState(false)
  /** Transition into the current page: what plays, a nonce per page turn, and whether it is still running */
  const [anim, setAnim] = useState<{ play: TransitionPlay | null; nonce: number; done: boolean }>({
    play: null,
    nonce: 0,
    done: true,
  })
  const stageRef = useRef<Konva.Stage | null>(null)
  /** The page left, as it looked when the page was turned */
  const leftRef = useRef<HTMLCanvasElement | null>(null)
  const [size, setSize] = useState({ w: window.innerWidth, h: window.innerHeight })
  /** False until the window covers the screen: the black root paints alone first so
   *  the window snap / tab-strip bleed relayouts stay invisible (no windowed flash) */
  const [covered, setCovered] = useState(false)
  /** Per-page transition effects (prefetched once when the show starts, zero IPC on page turns) */
  const transRef = useRef<TransitionKind[]>([])
  /** Per-page advance time and narration (also prefetched once) */
  const [timings, setTimings] = useState<ShowTiming[] | null>(null)
  const timingsRef = useRef(timings)
  timingsRef.current = timings
  /** Per-page animation lists (also prefetched once) */
  const [allAnims, setAllAnims] = useState<AnimationItem[][] | null>(null)
  /** Per-page element Morph pairing keys (also prefetched once) */
  const keysRef = useRef<ShapeKey[][]>([])
  /** Per-page element hyperlinks (also prefetched once): sourceId → target; clicks hit-test against these */
  const linksRef = useRef<Array<Map<string, LinkTargetOp>>>([])
  /** Per-page run hyperlinks: "sourceId:para:run" → target; hit-tested against layout glyph runs */
  const runLinksRef = useRef<Array<Map<string, LinkTargetOp>>>([])
  /** Morph tween in progress: previous/target page original indexes + replay nonce */
  const [morph, setMorph] = useState<{ fromIdx: number; toIdx: number; nonce: number } | null>(null)
  /** How the current page was entered: forward = initial state playing step by step, others = all-finished state */
  const navModeRef = useRef<'fresh' | 'all'>('fresh')
  /** Key state (blackout + typed digits); the screen part mirrored into state for rendering */
  const showKeysRef = useRef<ShowKeyState>(INITIAL_SHOW_KEYS)
  const [blank, setBlank] = useState<ShowScreen>('none')
  const setKeys = useCallback((k: ShowKeyState) => {
    showKeysRef.current = k
    setBlank(k.screen)
  }, [])
  const [menu, setMenu] = useState<{ x: number; y: number } | null>(null)
  const menuRef = useRef(menu)
  menuRef.current = menu
  /** the "keep your ink?" question, up while the show is still on */
  const [askKeep, setAskKeep] = useState(false)
  /** Keep was answered and the linked presentation is being asked about: no second answer meanwhile */
  const keepingRef = useRef(false)
  const linkedShow = useLinkedShow()
  /** nothing moves this show while it asks about its ink or plays a presentation it linked to */
  const hold = showHold({
    asking: askKeep,
    loading: linkedShow.busy,
    linked: linkedShow.show != null,
  })
  const held = hold != null
  const heldRef = useRef(held)
  heldRef.current = held
  const holdRef = useRef(hold)
  holdRef.current = hold
  /** the one gate of everything that reaches this show: false while it is held */
  const takes = useCallback((input: ShowInput) => heldInput(holdRef.current, input) === 'run', [])
  // a menu left open would still carry out its rows
  useEffect(() => {
    if (held) setMenu(null)
  }, [held])
  const [laserColor, setLaserColor] = useState(DEFAULT_LASER_COLOR)
  const [pointer, setPointerState] = useState<ShowPointer>('arrow')
  const [laser, setLaser] = useState<{ x: number; y: number } | null>(null)
  const setPointer = useCallback((p: ShowPointer) => {
    setPointerState(p)
    setLaser(null)
  }, [])
  const { idle: pointerIdle, onMouseMove: onPointerMove } = usePointerRest(pointer === 'arrow')
  /** Left button went down outside the open menu: that click only closes the menu, it must not advance */
  const menuClickRef = useRef(false)

  // while a linked presentation plays these reads answer for it: a deck changed
  // meanwhile is read again once the show is back
  const linkedUp = linkedShow.show != null
  /** the linked presentation Use Presenter View was picked in, at the slide it was on */
  const resumeRef = useRef<LinkedShow | null>(null)
  const staleRef = useRef(false)
  const [reread, setReread] = useState(0)
  useEffect(() => {
    // handed over to Presenter View: the reads still answer for the linked presentation
    if (linkedUp || !staleRef.current || resumeRef.current) return
    staleRef.current = false
    setReread((n) => n + 1)
  }, [linkedUp])
  useEffect(() => {
    if (linkedUp) {
      staleRef.current = true
      return
    }
    let cancelled = false
    void Promise.all(slides.map((_, i) => window.slidesApi.getTransition(i))).then((kinds) => {
      if (!cancelled) transRef.current = kinds
    })
    void Promise.all(slides.map((_, i) => window.slidesApi.getShowTiming(i))).then((list) => {
      if (!cancelled) setTimings(list)
    })
    void Promise.all(slides.map((_, i) => window.slidesApi.getAnimations(i, true))).then(
      (lists) => {
        if (!cancelled) setAllAnims(lists)
      },
    )
    void Promise.all(slides.map((_, i) => window.slidesApi.getShapeKeys(i, true))).then((keys) => {
      if (!cancelled) keysRef.current = keys
    })
    void Promise.all(slides.map((_, i) => window.slidesApi.getSlideLinks(i))).then((lists) => {
      if (!cancelled)
        linksRef.current = lists.map(
          (list) => new Map(list.map(({ sourceId, target }) => [sourceId, target])),
        )
    })
    void Promise.all(slides.map((_, i) => window.slidesApi.getRunLinks(i))).then((lists) => {
      if (!cancelled)
        runLinksRef.current = lists.map(
          (list) =>
            new Map(
              list.map((l) => [`${l.sourceId}:${l.paraIndex}:${l.runIndex}`, l.target] as const),
            ),
        )
    })
    return () => {
      cancelled = true
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [slides, reread])

  const slide = slides[order[pos]!]
  const player = useAnimPlayer(slide?.heightPx ?? 540, slide?.widthPx ?? 960)
  /** The slide as shown: a recorded narration plays without its picture */
  const narrationIds = useMemo(
    () => new Set(timings?.[order[pos]!]?.narrationIds ?? []),
    [timings, order, pos],
  )
  const mediaCallIds = useMemo(
    () => new Set(timings?.[order[pos]!]?.mediaCallIds ?? []),
    [timings, order, pos],
  )
  const shownSlide = useMemo(
    () =>
      slide && narrationIds.size > 0
        ? { ...slide, nodes: slide.nodes.filter((n) => !narrationIds.has(n.sourceId)) }
        : slide,
    [slide, narrationIds],
  )

  // ── Rehearsal timing: start timing the first page on entry; accumulate the previous page's dwell on turn; redraw the timer bar every 500ms ──
  const rehearseRef = useRef<RehearseTiming | null>(null)
  const [, setRehearseTick] = useState(0)
  useEffect(() => {
    if (!rehearseMode) return
    rehearseRef.current = startRehearse(slides.length, order[pos] ?? startAt, Date.now())
    const h = window.setInterval(() => setRehearseTick((n) => n + 1), 500)
    return () => window.clearInterval(h)
    // Initialize only once on entering the show (slides/order don't change during the show)
  }, [rehearseMode]) // eslint-disable-line react-hooks/exhaustive-deps
  const curIdx = order[pos]
  const entering = morph != null || (anim.play != null && !anim.done)
  useEffect(() => {
    const t = rehearseRef.current
    if (t && curIdx != null && curIdx !== t.currentIndex) {
      rehearseRef.current = switchRehearsePage(t, curIdx, Date.now(), entering)
    }
  }, [curIdx]) // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => {
    const t = rehearseRef.current
    if (!t) return
    // a transition replayed into the slide already showing has no page turn to mark it
    if (!entering) rehearseRef.current = rehearseAfterTransition(t, Date.now())
    else if (!t.entering)
      rehearseRef.current = switchRehearsePage(t, t.currentIndex, Date.now(), true)
  }, [entering])

  // Load the page's animations when the page changes/prefetch completes (forward = initial state, back/jump = finished state)
  useEffect(() => {
    player.load(showAnimations(allAnims?.[order[pos]!] ?? [], setup), navModeRef.current, true)
  }, [allAnims, pos, order, player.load, setup, lap]) // eslint-disable-line react-hooks/exhaustive-deps

  const recording = useNarrationRecording(!!recordMode, curIdx, ended)

  useTransitionSound(curIdx, timings, navModeRef, lap, ended)
  const ink = useShowInk(curIdx, slide ? slide.heightPx / slide.widthPx : 9 / 16)
  const endStrokeRef = useRef(ink.release)
  endStrokeRef.current = ink.release
  // a stroke or a laser dot under way ends where the hold finds it
  useEffect(() => {
    if (!held) return
    endStrokeRef.current()
    setLaser(null)
  }, [held])
  const eraseAllInk = ink.eraseAll

  /** Set by Use Presenter View: the show ends into Presenter View and leaves the screen covered */
  const keepFsRef = useRef(false)
  /** Leaves the show; `kept` is the ink the presenter chose to keep. */
  const leaveRef = useRef((_kept?: ShowInk) => {})
  leaveRef.current = (kept) => {
    if (recordMode && onRecordDone) onRecordDone(recording.finish())
    // Rehearsal mode: report each page's dwell seconds before exit (ref nulled to prevent duplicate fullscreenchange triggers)
    const t = rehearseRef.current
    if (rehearseMode && onRehearseDone && t) {
      rehearseRef.current = null
      onRehearseDone(finishRehearse(t, Date.now()))
    }
    const last = order[Math.min(pos, order.length - 1)] ?? startAt
    if (keepFsRef.current && onUsePresenterView)
      onUsePresenterView(
        last,
        kept,
        resumeRef.current ?? undefined,
        sequence.linked ? { ...sequence.state, revealed: [...revealed] } : undefined,
      )
    else onExit(last, kept)
  }
  /**
   * Ends the show. One that was drawn on first puts the pointer back to the
   * arrow and asks about the ink, with the show still up. A rehearsal or a
   * recording is about its timings and narration: its ink is not kept.
   */
  const exitRef = useRef(() => {})
  exitRef.current = () => {
    // while the question is up only its answer ends the show
    if (askKeep) return
    linkedShow.close()
    const unkept = (nested && !keepLinkedInk) || recordMode || rehearseMode
    if (unkept || !hasInk(ink.ink)) return leaveRef.current()
    setPointer('arrow')
    setAskKeep(true)
  }

  // the ink question comes first, as at the end of a show
  const usePresenterRef = useRef(() => {})
  usePresenterRef.current = () => {
    if (askKeep) return
    keepFsRef.current = true
    exitRef.current()
  }

  /** Use Presenter View picked in the linked presentation: both go on in Presenter View */
  const linkedToPresenter = (
    lastIndex: number,
    _ink?: ShowInk,
    _linked?: LinkedShow,
    played?: ShowSeqState,
  ) => {
    // a presentation linked from a linked one closes: Presenter View takes over one level
    if (!nested) resumeRef.current = linkedShow.handOver(lastIndex, played)
    usePresenterRef.current()
  }

  // System full screen: requested on entering the show; exiting/user leaving full screen ends the show.
  // Entry is detected from the fullscreenchange event, not the requestFullscreen promise: inside the
  // shell's WebContentsView the promise can stay pending/reject even though fullscreen engaged, which
  // left the show mounted after Esc (fullscreen gone, show still covering the window).
  useEffect(() => {
    if (windowed || nested) {
      setCovered(true)
      // the show underneath keeps the screen and the curtain
      return nested ? undefined : () => liftShowCurtain()
    }
    // already-fullscreen mounts (presenter view handing off to the normal show
    // keeps fullscreen) never get a fullscreenchange, so seed from current state
    // not from the show that just ended: its full screen is on the way out
    let stale = fullscreenIsLeaving()
    let entered = !!document.fullscreenElement && !stale
    let exitTimer = 0
    let alive = true
    const enterFullscreen = () => {
      if (!IS_MAC) void document.documentElement.requestFullscreen?.().catch(() => {})
    }
    // The IPC covers the screen in one main-side call (tab-strip bleed + macOS
    // simpleFullScreen snap — no Space animation), all hidden behind this
    // component's black root; the slide is revealed only once the viewport really
    // reached screen size (500ms cap for stale preloads / unfullscreenable windows),
    // so it never lays out at the pre-snap size and re-jumps. On macOS HTML
    // fullscreen is skipped — it would only re-trigger the animated native
    // fullscreen. Stale preloads lack the API and keep the old animated behavior.
    const snapped = window.slidesApi.setShowFullScreen?.(true) ?? Promise.resolve()
    void snapped
      .catch(() => {})
      .then(() => {
        enterFullscreen()
        // Covered = the viewport spans the WHOLE screen, width and height (the
        // bleed-only intermediate differs in height, a full-width window in
        // height too — no partial state passes both). window.screen tracks the
        // display the window is on, so narrower secondary displays settle at
        // their own size. Deadline covers stale preloads that never snap.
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
    const onFsChange = () => {
      if (document.fullscreenElement) {
        entered = true
        window.clearTimeout(exitTimer)
        return
      }
      if (stale) {
        // the request made meanwhile found the document still full screen and did nothing
        stale = false
        enterFullscreen()
        return
      }
      if (!entered) return
      // Grace window before ending the show: a strict-mode remount briefly drops
      // fullscreen (previous cleanup's exitFullscreen) and re-enters right away —
      // only a loss that sticks means the user actually left fullscreen.
      window.clearTimeout(exitTimer)
      exitTimer = window.setTimeout(() => {
        if (!document.fullscreenElement) exitRef.current()
      }, 150)
    }
    document.addEventListener('fullscreenchange', onFsChange)
    return () => {
      alive = false
      window.clearTimeout(exitTimer)
      document.removeEventListener('fullscreenchange', onFsChange)
      // Presenter View takes the screen over as it is
      if (!keepFsRef.current) {
        leaveShowFullscreen()
        void window.slidesApi.setShowFullScreen?.(false)
      }
      liftShowCurtain()
    }
    // the show type is fixed for the run of the show
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [])

  // The click-time curtain (dropped in show-actions before this component mounted)
  // is only needed until the show reveals — its own black root covers from there on
  useEffect(() => {
    if (covered) liftShowCurtain()
  }, [covered])

  useEffect(() => {
    const onResize = () => setSize({ w: window.innerWidth, h: window.innerHeight })
    window.addEventListener('resize', onResize)
    return () => window.removeEventListener('resize', onResize)
  }, [])

  /** Play-order positions left behind by navigation ("Last Viewed" walks it back) */
  const visitedRef = useRef<number[]>([])
  const goTo = useCallback(
    (
      nextPos: number,
      animate: boolean,
      fromHistory = false,
      inOrder: readonly number[] = order,
    ) => {
      // nothing moves the show while it is held
      if (!showMayMove(heldRef.current)) return
      const target = inOrder[nextPos]
      if (target == null) return
      if (nextPos !== pos && !fromHistory) visitedRef.current = pushVisited(visitedRef.current, pos)
      navModeRef.current = animate ? 'fresh' : 'all'
      const current = order[pos]
      let play = animate
        ? transitionPlay(
            {
              kind: transRef.current[target] ?? 'none',
              variant: null,
              durationMs: null,
              ...timingsRef.current?.[target]?.transition,
            },
            Math.random(),
          )
        : null
      if (play?.kind === 'morph' && current != null && current !== target) {
        // Morph: MorphStage tweens elements from the previous page to the target
        setMorph((m) => ({ fromIdx: current, toIdx: target, nonce: (m?.nonce ?? 0) + 1 }))
        setAnim((a) => ({ play: null, nonce: a.nonce + 1, done: true }))
      } else {
        // Morphs that can't tween (start page/same page) degrade to fade-in
        if (play?.kind === 'morph') play = { ...play, kind: 'fade', variant: null }
        leftRef.current = play ? snapshotStage(stageRef.current, needsParts(play.kind)) : null
        setMorph(null)
        const next = play
        setAnim((a) => ({ play: next, nonce: a.nonce + 1, done: !next }))
      }
      setPos(nextPos)
    },
    [order, pos],
  )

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
    if (p < 0) return
    visitedRef.current = visitedRef.current.map((v) => (v >= p ? v + 1 : v))
    goTo(p, true)
    // runs once per reveal, on the order that now holds the slide
  }, [order]) // eslint-disable-line react-hooks/exhaustive-deps

  useEffect(() => setLaser(null), [pos, lap])

  /** Out of a custom show an action linked to, back onto the link's slide */
  const { leave: leaveLinkedShow, returnSlide } = sequence
  const backFromShow = useCallback(() => {
    const back = leaveLinkedShow()
    if (!back) return false
    visitedRef.current = back.visited
    setEnded(false)
    goTo(back.pos, false, true, back.order)
    // the position may be the same number in both sequences: the lap restarts timer and animations
    setLap((n) => n + 1)
    return true
  }, [leaveLinkedShow, goTo])

  const lastViewed = useCallback(() => {
    const p = visitedRef.current.pop()
    if (p == null) return void backFromShow()
    setEnded(false)
    goTo(p, false, true)
  }, [goTo, backFromShow])

  /** Past the current slide: the next one, the first again when looping, or the end of the show */
  const stepOn = useCallback(() => {
    // nothing moves the show while it is held
    if (!showMayMove(heldRef.current)) return
    const step = showStepAfter(pos, order.length, loop && returnSlide == null)
    if (!step) return returnSlide == null ? setEnded(true) : void backFromShow()
    goTo(step.pos, true)
    // the same slide again: nothing else changes, so its timer and animations restart on the lap
    if (step.restart) setLap((n) => n + 1)
  }, [pos, order.length, loop, goTo, returnSlide, backFromShow])

  const next = useCallback(() => {
    // nothing moves the show while it is held
    if (!showMayMove(heldRef.current)) return
    if (ended) {
      exitRef.current()
      return
    }
    // Advance in-page animations first; turn the page only when this page's animations are done
    if (player.advance()) return
    stepOn()
  }, [ended, stepOn, player.advance]) // eslint-disable-line react-hooks/exhaustive-deps

  // Saved timings (Rehearse Timings, Record) advance the show as in PowerPoint; clicks still do.
  // The timer turns the page outright: a slide's recorded time covers its click animations too,
  // so stepping one animation per timer would stall on an animated slide.
  const advanceMs =
    curIdx == null || (setup?.useTimings === false && !kiosk)
      ? null
      : (timings?.[curIdx]?.advanceMs ?? null)
  const turnPage = useCallback(() => {
    if (!ended) stepOn()
  }, [ended, stepOn])
  const turnPageRef = useRef(turnPage)
  turnPageRef.current = turnPage
  // the slide's time counts from the end of the transition into it, as in PowerPoint's movie of a timed deck
  const delayMs = showAdvanceDelay(advanceMs, entering)
  useEffect(() => {
    // the slide's time stops while the keep-ink question is up and starts over after it
    if (recordMode || rehearseMode || ended || delayMs == null || !takes('timer')) return
    const timer = window.setTimeout(() => turnPageRef.current(), delayMs)
    return () => window.clearTimeout(timer)
  }, [pos, delayMs, ended, recordMode, rehearseMode, lap, held, takes])

  const prev = useCallback(() => {
    // nothing moves the show while it is held
    if (!showMayMove(heldRef.current)) return
    if (ended) {
      setEnded(false)
      return
    }
    if (pos > 0) goTo(pos - 1, false)
  }, [ended, pos, goTo])

  // Element hyperlinks during the show (PowerPoint behavior): a click on a linked element follows
  // the link instead of advancing — slide links (Zoom/jump) go to that page, URLs open in the browser
  const { enter: enterLinkedShow } = sequence
  const openLinkedDeck = linkedShow.open
  const followLink = useCallback(
    (target: ActionTargetOp) => {
      // a link followed by a click, the pointer or the menu: none while the show is held
      if (!takes('click')) return
      if (isFileLink(target)) {
        // a rehearsal or a recording times this deck's slides: the file goes to its own app
        if (target.kind === 'presentation' && !recordMode && !rehearseMode) openLinkedDeck(target)
        else openFileLink(target)
        return
      }
      if (target.kind === 'customshow') {
        const into = enterLinkedShow(target, pos, visitedRef.current)
        if (!into) return
        visitedRef.current = []
        setEnded(false)
        goTo(into.pos, true, true, into.order)
        setLap((n) => n + 1)
        return
      }
      if (target.kind === 'slide') {
        const p = order.indexOf(target.slideIndex)
        // Hidden pages aren't in the play order; ignore jumps to them (matching the skip semantics)
        if (p >= 0) {
          setEnded(false)
          goTo(p, true)
        }
        return
      }
      if (target.kind === 'action') {
        const jump = (p: number | null) => {
          if (p == null || p < 0 || p >= order.length) return
          setEnded(false)
          goTo(p, true)
        }
        // Page moves only, like PowerPoint: no animation stepping, nothing past either end
        switch (target.action) {
          case 'nextslide':
            jump(pos + 1)
            return
          case 'previousslide':
            jump(pos - 1)
            return
          case 'firstslide':
            jump(0)
            return
          case 'lastslide':
            jump(order.length - 1)
            return
          case 'lastslideviewed':
            lastViewed()
            return
          case 'endshow':
            exitRef.current()
            return
        }
      }
      // Electron routes window.open to the system browser (setWindowOpenHandler denies in-app windows)
      window.open(target.url, '_blank', 'noreferrer')
    },
    [
      order,
      goTo,
      pos,
      lastViewed,
      enterLinkedShow,
      openLinkedDeck,
      recordMode,
      rehearseMode,
      takes,
    ],
  )
  /** Click/hover position → slide-model px → topmost linked element's target (null = no link there) */
  const linkAt = useCallback(
    (e: React.MouseEvent<HTMLElement>): LinkTargetOp | null => {
      const cur = order[pos]
      const links = (cur != null ? linksRef.current[cur] : undefined) ?? new Map()
      const runLinks = (cur != null ? runLinksRef.current[cur] : undefined) ?? new Map()
      if ((!links.size && !runLinks.size) || !slide) return null
      const rect = e.currentTarget.getBoundingClientRect()
      const kx = slide.widthPx / rect.width
      return hitLink(
        slide.nodes,
        (e.clientX - rect.left) * kx,
        (e.clientY - rect.top) * kx,
        links,
        runLinks,
      )
    },
    [order, pos, slide],
  )

  // Action Settings: the sound and the highlight of a click, and whatever the pointer sets off
  const actionsRef = useSlideActions(slides.length)
  const [flash, setFlash] = useState<ActionFlashState | null>(null)
  const hoveredRef = useRef<string | null>(null)
  const hoverArmedRef = useRef(true)
  useEffect(() => {
    setFlash(null)
    hoveredRef.current = null
  }, [pos])
  useEffect(() => stopActionSound, [])
  const objectActionAt = (e: React.MouseEvent<HTMLElement>, event: 'click' | 'hover') => {
    const cur = order[pos]
    const actions = cur != null ? actionsRef.current[cur] : undefined
    if (!actions?.size || !slide || cur == null) return null
    const rect = e.currentTarget.getBoundingClientRect()
    const kx = slide.widthPx / rect.width
    const hit = actionAt(
      slide.nodes,
      (e.clientX - rect.left) * kx,
      (e.clientY - rect.top) * kx,
      actions,
      event,
      player.states,
    )
    return hit && { ...hit, slideIndex: cur }
  }
  const runObjectAction = (hit: NonNullable<ReturnType<typeof objectActionAt>>) => {
    playActionSound(hit.slideIndex, hit.action)
    if (hit.action.highlight) setFlash({ box: hit.box, nonce: performance.now() })
  }

  /** The trigger object under a click (topmost, shown), or null */
  const triggerAt = (e: React.MouseEvent<HTMLElement>): string | null => {
    if (!slide || player.triggerIds.size === 0) return null
    const rect = e.currentTarget.getBoundingClientRect()
    const kx = slide.widthPx / rect.width
    return hitTrigger(
      slide.nodes,
      (e.clientX - rect.left) * kx,
      (e.clientY - rect.top) * kx,
      player.triggerIds,
      player.states,
    )
  }

  const remoteRef = useRef<ShowRemote | null>(null)
  remoteRef.current = {
    nav: (action) => {
      if (menuRef.current || heldInput(holdRef.current, 'key') !== 'run') return 'held'
      if (kiosk && !kioskTakesKey(action.type)) return 'held'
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

  // Keyboard navigation (capture beats the editor's generic shortcuts). The menu and the
  // keep-ink question own the keys while they are up.
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (menuRef.current) return
      const taken = heldInput(holdRef.current, 'key')
      if (taken !== 'run') {
        // nothing under the show gets the key either
        if (taken === 'consume') {
          e.preventDefault()
          e.stopPropagation()
        }
        return
      }
      const r = reduceShowKey(showKeysRef.current, e.key, e)
      if (!r) return
      e.preventDefault()
      if (kiosk && !kioskTakesKey(r.action.type)) return
      setKeys(ended || recordMode ? { ...r.state, screen: 'none' } : r.state)
      switch (r.action.type) {
        case 'nextHidden':
          showHidden()
          return
        case 'eraseInk':
          eraseAllInk()
          return
        case 'pointer':
          setPointer(nextPointer(pointer, r.action.mode))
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
  }, [
    next,
    prev,
    goTo,
    order,
    ended,
    recordMode,
    setKeys,
    kiosk,
    pointer,
    setPointer,
    showHidden,
    eraseAllInk,
  ])

  const inkPoint = (e: React.PointerEvent): { x: number; y: number } => {
    const r = e.currentTarget.getBoundingClientRect()
    return {
      x: Math.min(1, Math.max(0, (e.clientX - r.left) / (r.width || 1))),
      y: Math.min(1, Math.max(0, (e.clientY - r.top) / (r.height || 1))),
    }
  }

  const onRootClick = (e: React.MouseEvent) => {
    if ((kiosk && !kioskTakesClick(!!nested, ended)) || !takes('click')) return
    if ((e.target as Element).closest('.ctx-menu, .modal-backdrop')) return
    if (showKeysRef.current.screen !== 'none') {
      setKeys(INITIAL_SHOW_KEYS)
      return
    }
    // "On Mouse Click" off: a click still plays this page's click animations, but does not turn the page
    const on = curIdx == null ? undefined : timings?.[curIdx]?.advanceOnClick
    if (showClickAction(on, ended) === 'steps') {
      if (showMayMove(heldRef.current)) player.advance(true)
      return
    }
    next()
  }

  if (!slide) return null
  const fitW = Math.round(Math.min(size.w, (size.h * slide.widthPx) / slide.heightPx))
  // Rehearsal timer bar values: current page dwell (including earlier revisit accumulation) + total elapsed
  const rehearse = rehearseRef.current
  const sinceEntered = rehearse && !rehearse.entering ? Date.now() - rehearse.enteredAt : 0
  const rehearseCurMs = rehearse
    ? (rehearse.perPageMs[rehearse.currentIndex] ?? 0) + sinceEntered
    : 0
  const rehearseTotalMs = rehearse
    ? rehearse.perPageMs.reduce((a, b) => a + b, 0) + sinceEntered
    : 0

  const canUsePresenter =
    !!onUsePresenterView && showOffersPresenterView({ windowed, kiosk, recordMode, rehearseMode })
  const menuItems = menu
    ? buildShowMenu(
        t,
        {
          pos,
          count: order.length,
          ended,
          pending: player.pending,
          hasLastViewed: visitedRef.current.length > 0 || sequence.linked,
          screen: blank,
          pointer,
          hasInk: ink.strokes.length > 0,
          penColor: ink.colors[pointer === 'highlighter' ? 'highlighter' : 'pen'],
          laserColor,
          titles: order.map(
            (idx) =>
              `${idx + 1} ${slideTitleText(slides[idx]!) || t('paneCsdSlideN', { n: idx + 1 })}`,
          ),
          customShows: customShows ?? [],
          screenOff: !!recordMode,
        },
        {
          next,
          prev,
          lastViewed,
          goTo: (p) => {
            setEnded(false)
            goTo(p, false)
          },
          playCustomShow: (id) => followLink({ kind: 'customshow', id: Number(id) }),
          setScreen: (sc) => {
            if (!ended && !recordMode) setKeys(toggleScreen(showKeysRef.current, sc))
          },
          setPointer,
          // the colour belongs to the drawing tool in hand
          setPenColor: (color) => {
            const tool = pointer === 'highlighter' ? 'highlighter' : 'pen'
            ink.setColor(tool, color ?? DEFAULT_INK_COLOR[tool])
          },
          setLaserColor: (color) => setLaserColor(color ?? DEFAULT_LASER_COLOR),
          eraseInk: ink.eraseAll,
          end: () => exitRef.current(),
          ...(canUsePresenter ? { usePresenterView: () => usePresenterRef.current() } : {}),
        },
      )
    : null

  return (
    <>
      <div
        className={`slideshow${pointer === 'hidden' ? ' ss-pointer-hidden' : ''}${
          pointer === 'arrow' && pointerIdle && menu == null && !held ? ' ss-pointer-idle' : ''
        }`}
        onMouseMove={onPointerMove}
        onClick={onRootClick}
        onMouseDownCapture={(e) => {
          menuClickRef.current =
            menu != null && e.button === 0 && !(e.target as Element).closest('.ctx-menu')
        }}
        onClickCapture={(e) => {
          if (!menuClickRef.current) return
          menuClickRef.current = false
          e.stopPropagation()
        }}
        onContextMenu={(e) => {
          e.preventDefault()
          if (!covered || !takes('menu') || kiosk) return
          setMenu({ x: e.clientX, y: e.clientY })
        }}
      >
        {!covered ? null : ended ? (
          <div className="ss-end">{t('paneShowEndedClick')}</div>
        ) : (
          <>
            {morph && slides[morph.fromIdx] && slides[morph.toIdx] ? (
              <div key={`morph-${morph.nonce}`} className="ss-frame">
                <MorphStage
                  from={slides[morph.fromIdx]!}
                  to={slides[morph.toIdx]!}
                  fromKeys={keysRef.current[morph.fromIdx] ?? []}
                  toKeys={keysRef.current[morph.toIdx] ?? []}
                  images={images}
                  width={fitW}
                  durationMs={timings?.[morph.toIdx]?.transition?.durationMs ?? undefined}
                  option={morphOption(timings?.[morph.toIdx]?.transition?.variant)}
                  onDone={() => setMorph(null)}
                />
              </div>
            ) : (
              <div
                key={anim.nonce}
                className="ss-frame"
                data-transition={anim.play?.kind}
                data-variant={anim.play?.variant ?? undefined}
                data-duration={anim.play?.durationMs}
              >
                <div
                  style={{ position: 'relative', width: fitW, margin: '0 auto' }}
                  onClick={(e) => {
                    if (!takes('click')) return
                    const acted = objectActionAt(e, 'click')
                    if (acted) runObjectAction(acted)
                    // a sound or a highlight alone: the click is the object's, not a page turn
                    // and not a link of something under it
                    if (acted && !acted.action.link) {
                      e.stopPropagation()
                      return
                    }
                    const own = acted?.action.link
                    if (own && (own.kind === 'customshow' || isFileLink(own))) {
                      e.stopPropagation()
                      followLink(own)
                      return
                    }
                    const target = linkAt(e)
                    if (target) {
                      e.stopPropagation()
                      followLink(target)
                      return
                    }
                    const trigger = triggerAt(e)
                    // anywhere else the click bubbles to the root onClick → next page
                    if (trigger && player.fire(trigger)) e.stopPropagation()
                  }}
                  onMouseMove={(e) => {
                    if (!takes('hover')) return
                    const over = objectActionAt(e, 'hover')
                    // after a mouse-over jump the pointer has to leave the objects it rests on
                    // before one fires again, or jumps would chain from slide to slide
                    if (!over) hoverArmedRef.current = true
                    else if (hoverArmedRef.current && over.sourceId !== hoveredRef.current) {
                      runObjectAction(over)
                      if (over.action.link) {
                        hoverArmedRef.current = false
                        followLink(over.action.link)
                      }
                    }
                    hoveredRef.current = over?.sourceId ?? null
                    e.currentTarget.style.cursor =
                      linkAt(e) || triggerAt(e) || objectActionAt(e, 'click') ? 'pointer' : ''
                  }}
                >
                  <AnimatedSlideStage
                    slide={shownSlide!}
                    images={images}
                    width={fitW}
                    states={player.states}
                    stageRef={(st) => (stageRef.current = st)}
                  />
                  <ShowMediaLayer
                    key={order[pos]!}
                    slide={recordMode || setup?.showNarration === false ? shownSlide! : slide}
                    hiddenIds={narrationIds}
                    calledIds={mediaCallIds}
                    slideIndex={order[pos]!}
                    width={fitW}
                    commands={player.mediaCmds}
                    triggerSounds={player.triggerSounds}
                    epoch={player.epoch}
                    mediaBase={player.mediaBase}
                    interactive={!held}
                  />
                  <InkLayer
                    strokes={ink.strokes}
                    laser={laser}
                    laserColor={laserColor}
                    width={fitW}
                    height={Math.round((fitW * slide.heightPx) / slide.widthPx)}
                  />
                  <ActionFlash
                    flash={flash}
                    slideWidth={slide.widthPx}
                    slideHeight={slide.heightPx}
                    onDone={() => setFlash(null)}
                  />
                  {anim.play && !anim.done && (
                    <TransitionCanvas
                      play={anim.play}
                      prev={leftRef.current}
                      nextFrame={() => snapshotStage(stageRef.current, needsParts(anim.play?.kind))}
                      width={fitW}
                      height={Math.round((fitW * slide.heightPx) / slide.widthPx)}
                      onDone={() => setAnim((a) => ({ ...a, done: true }))}
                    />
                  )}
                  {blank === 'none' && (isInkPointer(pointer) || pointer === 'laser') && (
                    <div
                      className={`ss-ink-input ss-ink-${pointer}`}
                      onClick={(e) => e.stopPropagation()}
                      onPointerDown={(e) => {
                        if (!takes('ink')) return
                        if (!isInkPointer(pointer) || e.button !== 0) return
                        e.currentTarget.setPointerCapture(e.pointerId)
                        const p = inkPoint(e)
                        ink.press(pointer, p.x, p.y)
                      }}
                      onPointerMove={(e) => {
                        if (!takes('ink')) return
                        const p = inkPoint(e)
                        if (pointer === 'laser') return setLaser(p)
                        if (isInkPointer(pointer)) ink.drag(pointer, p.x, p.y)
                      }}
                      onPointerUp={ink.release}
                      onPointerCancel={ink.release}
                      onPointerLeave={() => setLaser(null)}
                    />
                  )}
                </div>
              </div>
            )}
            {recordMode && (
              <RecordingBar
                phase={recording.phase}
                slideElapsedMs={recording.slideElapsedMs}
                elapsedMs={recording.elapsedMs}
                onTogglePause={recording.togglePause}
              />
            )}
            {rehearseMode && rehearse && (
              <div className="ss-rehearse" data-tip={t('paneShowRehearseTip')}>
                <span className="ss-rehearse-cur">⏱ {formatClock(rehearseCurMs)}</span>
                <span className="ss-rehearse-total">
                  {t('paneShowRehearseTotal', { time: formatClock(rehearseTotalMs) })}
                </span>
              </div>
            )}
            <div className="ss-counter">
              {pos + 1} / {order.length}
            </div>
            {blank !== 'none' && <div className={blank === 'black' ? 'ss-black' : 'ss-white'} />}
          </>
        )}
        {askKeep && (
          <KeepInkDialog
            onDiscard={() => leaveRef.current()}
            onKeep={() => {
              if (!keepLinkedInk) return leaveRef.current(ink.ink)
              if (keepingRef.current) return
              keepingRef.current = true
              void keepLinkedInk(ink.ink).then((left) => {
                keepingRef.current = false
                if (left) return leaveRef.current()
                // the show stays up: a later Esc ends it, not Use Presenter View again
                keepFsRef.current = false
                setAskKeep(false)
              })
            }}
          />
        )}
        {menu && menuItems && (
          <ContextMenu x={menu.x} y={menu.y} items={menuItems} onClose={() => setMenu(null)} />
        )}
      </div>
      {linkedShow.show && (
        <SlideShowView
          nested
          slides={linkedShow.show.slides}
          images={linkedShow.show.images}
          startAt={linkedShow.show.startAt}
          customShows={linkedShow.show.customShows}
          setup={setup}
          onExit={linkedShow.close}
          keepLinkedInk={linkedShow.show.canKeepInk ? linkedShow.keepInk : undefined}
          onUsePresenterView={onUsePresenterView && linkedToPresenter}
        />
      )}
    </>
  )
}

/**
 * Topmost linked element at a point (slide-model px). Scans nodes back-to-front (z-order),
 * descends into groups (children boxes are group-local); unlinked overlapping nodes don't block
 * links underneath (lenient, matches the show's forgiving click behavior).
 */
function hitLink(
  nodes: RenderNode[],
  x: number,
  y: number,
  links: Map<string, LinkTargetOp>,
  runLinks: Map<string, LinkTargetOp>,
): LinkTargetOp | null {
  for (let i = nodes.length - 1; i >= 0; i--) {
    const n = nodes[i]!
    const { box } = n
    if (x < box.x || y < box.y || x > box.x + box.w || y > box.y + box.h) continue
    if (n.type === 'group') {
      const inner = hitLink(n.children, x - box.x, y - box.y, links, runLinks)
      if (inner) return inner
    }
    // Run-level link on the glyph under the pointer beats the whole-element link (more specific)
    const text = (n as ShapeRenderNode).text
    if (text && runLinks.size) {
      let para = -1
      for (const ln of text.lines) {
        if (ln.paraStart !== false) para++
        const ly = box.y + text.insets.t + ln.top
        if (y < ly || y > ly + ln.height) continue
        for (const r of ln.runs) {
          if (r.srcRunIdx == null) continue
          const rx = box.x + text.insets.l + r.x
          if (x < rx || x > rx + r.widthPx) continue
          const target = runLinks.get(`${n.sourceId}:${para}:${r.srcRunIdx}`)
          if (target) return target
        }
      }
    }
    const target = links.get(n.sourceId)
    if (target) return target
  }
  return null
}
