/**
 * Audience show window — the presenter view's external-screen full-screen playback end
 * (?mode=audience entry).
 *
 * When the main process creates this window it has already shared the presenter's document
 * session with this webContents, so read-only IPC pulls RenderSlide/animations/transitions and
 * sees the in-memory document. State is fully passive: the presenter broadcasts ShowSyncState
 * (absolute state) and this side seeks idempotently; forward page turns play the transition
 * effect (including morph tweens), ink/laser mirror the presenter.
 * Navigation input (clicks/→ etc.) is sent back for presenter arbitration (audienceNav); Esc ends
 * the whole show.
 */
import type Konva from 'konva'
import React, { useEffect, useLayoutEffect, useRef, useState } from 'react'
import type { RenderFill, RenderNode, RenderSlide } from '@genoffice/pptx-render'
import type {
  AnimationItem,
  ShapeKey,
  ShowMenuPick,
  ShowSyncState,
  TransitionInfo,
} from '../../shared/ipc'
import { showAnimations } from '../slideshow-utils'
import { audienceSync, INITIAL_SHOW_KEYS, reduceShowKey, slideClickPoint } from '../show-keys'
import { AnimatedSlideStage, useAnimPlayer } from './AnimatedSlide'
import { ShowMediaLayer } from './ShowMediaLayer'
import { useI18n } from '../i18n/locale'
import { transitionPlay, type TransitionPlay } from '../transition-options'
import { needsParts, snapshotStage, TransitionCanvas } from './TransitionCanvas'
import { MorphStage, morphOption } from './MorphStage'
import { InkLayer, type InkStroke } from './ShowInk'
import { mergeBroadcastUpdate } from '../../shared/slide-update'
import { setImageSource } from '../image-loader'
import { ContextMenu } from './ContextMenu'
import { buildShowMenu } from '../show-menu'
import { usePointerRest } from '../show-pointer-rest'
import { DEFAULT_LASER_COLOR } from '../show-ink'
import { slideTitleText } from '../zoom-actions'

/** dataUrl → HTMLImageElement (picture elements/picture fills/background images, recursing into groups and table cells) */
function useSlideImages(slides: RenderSlide[] | null): Map<string, HTMLImageElement> {
  const [images, setImages] = useState<Map<string, HTMLImageElement>>(new Map())
  useEffect(() => {
    if (!slides || slides.length === 0) return
    const urls = new Set<string>()
    const addFillUrl = (fill: RenderFill | undefined) => {
      if (fill && fill.kind === 'image' && fill.dataUrl) urls.add(fill.dataUrl)
    }
    const walk = (nodes: readonly RenderNode[]) => {
      for (const n of nodes) {
        if (n.type === 'picture' && n.dataUrl) urls.add(n.dataUrl)
        if ((n.type === 'shape' || n.type === 'text') && n.fill) addFillUrl(n.fill)
        if (n.type === 'group' && Array.isArray(n.children)) walk(n.children)
        if (n.type === 'table' && Array.isArray(n.cells)) {
          for (const c of n.cells) if (c.fill) addFillUrl(c.fill)
        }
      }
    }
    for (const s of slides) {
      addFillUrl(s.background)
      walk(s.nodes)
    }
    let cancelled = false
    const loaded = new Map<string, HTMLImageElement>()
    let pending = 0
    const done = () => {
      if (--pending === 0 && !cancelled && loaded.size > 0) {
        setImages((prev) => {
          const m = new Map(prev)
          for (const [k, v] of loaded) m.set(k, v)
          return m
        })
      }
    }
    urls.forEach((u) => {
      pending++
      const img = new Image()
      img.onload = () => {
        loaded.set(u, img)
        done()
      }
      img.onerror = done
      setImageSource(img, u)
    })
    return () => {
      cancelled = true
    }
  }, [slides])
  return images
}

export function AudienceView() {
  const { t } = useI18n()
  const [slides, setSlides] = useState<RenderSlide[] | null>(null)
  const [size, setSize] = useState({ w: window.innerWidth, h: window.innerHeight })
  const images = useSlideImages(slides)
  /** the presenter's latest state; `sync` below is the latest one whose deck is loaded here */
  const [sent, setSent] = useState<ShowSyncState | null>(null)
  const wantDeck = sent?.deck ?? 0
  const wantDeckRef = useRef(wantDeck)
  wantDeckRef.current = wantDeck
  const [loadedDeck, setLoadedDeck] = useState<number | null>(null)
  const shownSyncRef = useRef<ShowSyncState | null>(null)
  shownSyncRef.current = audienceSync(sent, loadedDeck, shownSyncRef.current)
  const sync = shownSyncRef.current
  const [allAnims, setAllAnims] = useState<AnimationItem[][] | null>(null)
  const transInfoRef = useRef<TransitionInfo[]>([])
  const stageRef = useRef<Konva.Stage | null>(null)
  const leftRef = useRef<HTMLCanvasElement | null>(null)
  const keysRef = useRef<ShapeKey[][]>([])
  const [anim, setAnim] = useState<{ play: TransitionPlay | null; nonce: number; done: boolean }>({
    play: null,
    nonce: 0,
    done: true,
  })
  const [morph, setMorph] = useState<{ fromIdx: number; toIdx: number; nonce: number } | null>(null)
  const [strokes, setStrokes] = useState<InkStroke[]>([])
  const [laser, setLaser] = useState<{ x: number; y: number } | null>(null)
  const [menu, setMenu] = useState<{ x: number; y: number } | null>(null)
  const menuRef = useRef(menu)
  menuRef.current = menu
  /** Left button went down outside the open menu: that click only closes the menu, it must not advance */
  const menuClickRef = useRef(false)
  // this window's own arrow: Automatic rests as in the show, Hidden is never shown
  const arrow = sync?.menu?.pointer
  const { idle: arrowIdle, onMouseMove: onArrowMove } = usePointerRest(arrow === 'arrow')

  // Document load: session already shared; retry covers the occasional timing where the window beats the sharing.
  // A linked presentation the presenter plays is read the same way: main answers for the deck in play.
  useEffect(() => {
    let stop = false
    const tryLoad = (attempt: number) => {
      void window.slidesApi.getRenderSlides().then((r) => {
        if (stop) return
        if (r && r.length > 0) {
          // nothing of the deck being left carries over: cursors, lists, the transition's picture
          cursorRef.current = ''
          firedRef.current = ''
          shownRef.current = -1
          transInfoRef.current = []
          keysRef.current = []
          setAllAnims(null)
          setMorph(null)
          setAnim((a) => ({ play: null, nonce: a.nonce + 1, done: true }))
          setSlides(r)
          setLoadedDeck(wantDeck)
        } else if (attempt < 20) window.setTimeout(() => tryLoad(attempt + 1), 250)
      })
    }
    tryLoad(0)
    return () => {
      stop = true
    }
  }, [wantDeck])

  // Mid-show edits from the presenter window arrive as shared-session broadcasts.
  // The sync cursor doesn't change on a content edit, so clear it: once the
  // reloaded animation lists land, the seek effect re-aligns the player against
  // the fresh deck instead of keeping stale animation state.
  useEffect(
    () =>
      window.slidesApi.onDeckChanged?.(({ slides: all, order }) => {
        if ((order?.length ?? all.length) === 0) return
        // the presenter's own deck changed under a linked presentation: read on the way back
        if (wantDeckRef.current !== 0) return
        cursorRef.current = ''
        firedRef.current = ''
        setSlides((current) =>
          order
            ? mergeBroadcastUpdate(current, { slides: all, order }, () => {
                void window.slidesApi
                  .getRenderSlides()
                  .then((slides) => {
                    if (slides) setSlides(slides)
                  })
                  .catch((error) => console.error('Failed to refresh audience deck:', error))
              })
            : all,
        )
      }),
    [],
  )

  useEffect(() => {
    if (!slides) return
    let cancelled = false
    void Promise.all(slides.map((_, i) => window.slidesApi.getTransitionInfo(i, true))).then(
      (infos) => {
        if (cancelled) return
        transInfoRef.current = infos
      },
    )
    // the presenter's cursor counts the steps of the list Set Up Show leaves: the same list here
    void Promise.all([
      Promise.all(slides.map((_, i) => window.slidesApi.getAnimations(i, true))),
      window.slidesApi.getShowSetup(),
    ]).then(([lists, setup]) => {
      if (!cancelled) setAllAnims(lists.map((list) => showAnimations(list, setup)))
    })
    void Promise.all(slides.map((_, i) => window.slidesApi.getShapeKeys(i, true))).then((keys) => {
      if (!cancelled) keysRef.current = keys
    })
    return () => {
      cancelled = true
    }
  }, [slides])

  useEffect(() => {
    const offSync = window.slidesApi.onShowSync((next) => {
      // the stage still holds the page being left: keep its picture for the transition
      if (next.idx !== shownRef.current) leftRef.current = snapshotStage(stageRef.current)
      setSent(next)
    })
    const offInk = window.slidesApi.onShowInk((ev) => {
      if (ev.type === 'clear') {
        setStrokes([])
        setLaser(null)
      } else if (ev.type === 'laser') {
        setLaser(ev.x < 0 ? null : { x: ev.x, y: ev.y })
      } else if (ev.type === 'set') {
        setStrokes(ev.strokes)
      } else if (ev.type === 'stroke-start') {
        setStrokes((ss) => [
          ...ss,
          { tool: ev.tool ?? 'pen', color: ev.color, points: [ev.x, ev.y] },
        ])
      } else if (ev.type === 'stroke-move') {
        setStrokes((ss) => {
          const last = ss[ss.length - 1]
          if (!last) return ss
          return [...ss.slice(0, -1), { ...last, points: [...last.points, ev.x, ev.y] }]
        })
      }
    })
    // When mounted after the presenter's first broadcast, snapshot the current state
    void window.slidesApi.audienceReady().then((s) => {
      if (s) setSent((prev) => prev ?? s)
    })
    return () => {
      offSync()
      offInk()
    }
  }, [])

  useEffect(() => {
    const onResize = () => setSize({ w: window.innerWidth, h: window.innerHeight })
    window.addEventListener('resize', onResize)
    return () => window.removeEventListener('resize', onResize)
  }, [])

  // Navigation input sent back to the presenter (this side doesn't change state); Esc ends the whole show
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      // the open menu owns the keys
      if (menuRef.current) return
      // only the moves this window can relay; the other show keys live in Presenter View
      const type = reduceShowKey(INITIAL_SHOW_KEYS, e.key, e)?.action.type
      if (type !== 'exit' && type !== 'next' && type !== 'prev') return
      e.preventDefault()
      window.slidesApi.audienceNav(type)
    }
    window.addEventListener('keydown', onKey, true)
    return () => window.removeEventListener('keydown', onKey, true)
  }, [])

  const slide = sync && slides ? slides[sync.idx] : null
  const player = useAnimPlayer(slide?.heightPx ?? 540, slide?.widthPx ?? 960)

  // Apply synced state: animation cursor seek alignment; play the transition effect on page turns (forward only)
  const shownRef = useRef(-1)
  const cursorRef = useRef('')
  const firedRef = useRef('')
  useLayoutEffect(() => {
    if (!sync || !slides || !allAnims) return
    const cursor = `${sync.idx}:${sync.played}:${sync.playing}`
    if (cursor !== cursorRef.current) {
      cursorRef.current = cursor
      // Same page: media steps reached since the last cursor still fire; a forward page turn
      // fires everything as reached; landing backwards on a played page fires nothing
      player.seek(
        allAnims[sync.idx] ?? [],
        sync.played,
        sync.playing,
        shownRef.current === sync.idx ? 'keep' : sync.fresh ? 'fresh' : 'all',
      )
    }
    const fired = JSON.stringify(sync.triggers ?? {})
    if (firedRef.current !== `${sync.idx}:${fired}`) {
      firedRef.current = `${sync.idx}:${fired}`
      player.seekTriggers(allAnims[sync.idx] ?? [], sync.triggers ?? {})
    }
    if (shownRef.current !== sync.idx) {
      const from = shownRef.current
      shownRef.current = sync.idx
      let play =
        sync.fresh && from >= 0
          ? transitionPlay(transInfoRef.current[sync.idx], Math.random())
          : null
      if (play?.kind === 'morph' && from !== sync.idx) {
        setMorph((m) => ({ fromIdx: from, toIdx: sync.idx, nonce: (m?.nonce ?? 0) + 1 }))
        setAnim((a) => ({ play: null, nonce: a.nonce + 1, done: true }))
      } else {
        if (play?.kind === 'morph') play = { ...play, kind: 'fade', variant: null }
        setMorph(null)
        const next = play
        setAnim((a) => ({ play: next, nonce: a.nonce + 1, done: !next }))
      }
      // the presenter sends the slide's ink with the slide change
      setLaser(null)
    }
    // player.seek has a stable reference
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [sync, slides, allAnims])

  if (!slide || !sync) {
    return <div className="slideshow" />
  }

  const fitW = Math.round(Math.min(size.w, (size.h * slide.widthPx) / slide.heightPx))
  const fitH = Math.round((fitW * slide.heightPx) / slide.widthPx)

  // the show's own menu; the presenter holds the state and carries out what is picked
  const shown = sync.menu
  const laserColor = shown?.laserColor ?? DEFAULT_LASER_COLOR
  const pick = (picked: ShowMenuPick) => window.slidesApi.audienceNav({ menu: picked })
  const menuItems =
    menu && shown
      ? buildShowMenu(
          t,
          {
            pos: Math.max(0, shown.order.indexOf(sync.idx)),
            count: shown.order.length,
            ended: sync.ended,
            pending: shown.pending,
            hasLastViewed: shown.hasLastViewed,
            screen: sync.black ? 'black' : sync.white ? 'white' : 'none',
            pointer: shown.pointer,
            hasInk: shown.hasInk,
            penColor: shown.penColor,
            laserColor,
            titles: shown.order.map((idx) => {
              const title = slides![idx] ? slideTitleText(slides![idx]!) : ''
              return `${idx + 1} ${title || t('paneCsdSlideN', { n: idx + 1 })}`
            }),
            customShows: shown.customShows,
            presenterView: { useSlideShow: !!shown.useSlideShow },
          },
          {
            next: () => window.slidesApi.audienceNav('next'),
            prev: () => window.slidesApi.audienceNav('prev'),
            lastViewed: () => pick({ type: 'lastViewed' }),
            goTo: (pos) => pick({ type: 'goTo', pos }),
            playCustomShow: (id) => pick({ type: 'customShow', id }),
            setScreen: (screen) => pick({ type: 'screen', screen }),
            setPointer: (pointer) => pick({ type: 'pointer', pointer }),
            setPenColor: (color) => pick({ type: 'penColor', color }),
            setLaserColor: (color) => pick({ type: 'laserColor', color }),
            eraseInk: () => pick({ type: 'eraseInk' }),
            end: () => window.slidesApi.audienceNav('exit'),
            swapDisplays: () => pick({ type: 'swapDisplays' }),
            useSlideShow: () => pick({ type: 'useSlideShow' }),
          },
        )
      : null

  return (
    <div
      className={`slideshow${arrow === 'hidden' ? ' ss-pointer-hidden' : ''}${
        arrow === 'arrow' && arrowIdle && menu == null ? ' ss-pointer-idle' : ''
      }`}
      onMouseMove={onArrowMove}
      onMouseDownCapture={(e) => {
        menuClickRef.current =
          menu != null && e.button === 0 && !(e.target as Element).closest('.ctx-menu')
      }}
      onClickCapture={(e) => {
        if (!menuClickRef.current) return
        menuClickRef.current = false
        e.stopPropagation()
      }}
      onClick={(e) => {
        if ((e.target as Element).closest('.ctx-menu')) return
        // a click on the slide may be on an object with an action or a trigger: the presenter knows
        const stage = e.currentTarget.querySelector('.ss-stagebox')?.getBoundingClientRect()
        const at = stage ? slideClickPoint(stage, e.clientX, e.clientY) : null
        window.slidesApi.audienceNav(at ? { click: at } : 'next')
      }}
      onContextMenu={(e) => {
        e.preventDefault()
        // a presenter from before the menu was sent: the right button goes back, as it did
        if (shown) setMenu({ x: e.clientX, y: e.clientY })
        else window.slidesApi.audienceNav('prev')
      }}
    >
      {sync.ended ? (
        <div className="ss-end">{t('paneShowEnded')}</div>
      ) : (
        <div className="ss-stagebox" style={{ width: fitW, height: fitH }}>
          {morph && slides![morph.fromIdx] && slides![morph.toIdx] ? (
            <div key={`morph-${morph.nonce}`} className="ss-frame">
              <MorphStage
                from={slides![morph.fromIdx]!}
                to={slides![morph.toIdx]!}
                fromKeys={keysRef.current[morph.fromIdx] ?? []}
                toKeys={keysRef.current[morph.toIdx] ?? []}
                images={images}
                width={fitW}
                durationMs={transInfoRef.current[morph.toIdx]?.durationMs ?? undefined}
                option={morphOption(transInfoRef.current[morph.toIdx]?.variant)}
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
              <div style={{ position: 'relative', width: fitW, margin: '0 auto' }}>
                <AnimatedSlideStage
                  slide={slide}
                  images={images}
                  width={fitW}
                  states={player.states}
                  stageRef={(st) => (stageRef.current = st)}
                />
                <ShowMediaLayer
                  key={`${sync.deck ?? 0}:${sync.idx}`}
                  slide={slide}
                  slideIndex={sync.idx}
                  width={fitW}
                  commands={player.mediaCmds}
                  triggerSounds={player.triggerSounds}
                  epoch={player.epoch}
                  mediaBase={player.mediaBase}
                  interactive={false}
                />
                {anim.play && !anim.done && (
                  <TransitionCanvas
                    play={anim.play}
                    prev={leftRef.current}
                    nextFrame={() => snapshotStage(stageRef.current, needsParts(anim.play?.kind))}
                    width={fitW}
                    height={fitH}
                    onDone={() => setAnim((a) => ({ ...a, done: true }))}
                  />
                )}
              </div>
            </div>
          )}
          <InkLayer
            strokes={strokes}
            laser={laser}
            laserColor={laserColor}
            width={fitW}
            height={fitH}
          />
        </div>
      )}
      {!sync.ended && (sync.black || sync.white) && (
        <div className={sync.black ? 'ss-black' : 'ss-white'} />
      )}
      {menu && menuItems && (
        <ContextMenu x={menu.x} y={menu.y} items={menuItems} onClose={() => setMenu(null)} />
      )}
    </div>
  )
}
