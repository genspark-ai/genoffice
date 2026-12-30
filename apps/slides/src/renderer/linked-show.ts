/**
 * A show's link to another presentation (Action Settings > Hyperlink to >
 * Other PowerPoint Presentation…): that presentation plays in the same show
 * from the slide the link names, and its end or Esc comes back to the link's
 * slide. Ink drawn on it is asked about and kept in that presentation. Files
 * the app does not play still go to the system's app.
 */
import { useCallback, useEffect, useRef, useState } from 'react'
import type { RenderSlide } from '@genoffice/pptx-render'
import type { LinkedDeck } from '../shared/ipc'
import { createImageLoader } from './image-loader'
import { collectSlideImageUrls } from './slide-image-urls'
import { fileLinkLabels, openFileLink, type FileLinkOp } from './show-object-actions'
import { showInkOp } from './show-actions'
import type { ShowInk } from './show-ink'
import { fromStoredShows, type CustomShow, type ShowSeqState } from './slideshow-utils'

export interface LinkedShow {
  slides: RenderSlide[]
  startAt: number
  customShows: CustomShow[]
  images: Map<string, HTMLImageElement>
  canKeepInk: boolean
  notes: NonNullable<LinkedDeck['notes']>
  /** the custom show a link led to in it, when it was handed to another view inside one */
  sequence?: ShowSeqState
}

const IMAGE_WAIT_MS = 3000

/** The presentation's pictures, decoded before its first slide is shown (or as many as came in time). */
export function loadImages(
  slides: RenderSlide[],
  have?: ReadonlyMap<string, HTMLImageElement>,
  waitMs = IMAGE_WAIT_MS,
): Promise<Map<string, HTMLImageElement>> {
  const images = new Map(have)
  const loader = createImageLoader(
    (entries) => {
      for (const [url, img] of entries) images.set(url, img)
    },
    64,
    0,
  )
  loader.load([...collectSlideImageUrls(slides)].filter((url) => !images.has(url)))
  const deadline = performance.now() + waitMs
  return new Promise((resolve) => {
    const settle = () => {
      if (loader.pending() > 0 && performance.now() < deadline) return void setTimeout(settle, 30)
      // the loader hands over its last batch on a timer of its own
      setTimeout(() => resolve(images), 0)
    }
    settle()
  })
}

let asking = false

/** `resumed`: a presentation already playing in this window, taken over from the view that played it */
export function useLinkedShow(resumed?: LinkedShow) {
  const [show, setShow] = useState<LinkedShow | null>(resumed ?? null)
  /** from the link being followed until its presentation is up or given up: the calling show waits */
  const [busy, setBusy] = useState(false)
  const openRef = useRef(resumed != null)
  /** the presentation as it is after Keep wrote its ink, for the view it is handed to */
  const keptRef = useRef<Pick<LinkedShow, 'slides' | 'images'> | null>(null)
  const goneRef = useRef(false)

  const open = useCallback((link: Extract<FileLinkOp, { kind: 'presentation' }>) => {
    // one question at a time: the pointer resting on a mouse-over link must not stack them
    if (asking || openRef.current) return
    // a preload from before this: the file goes to the system's app, as it did
    if (!window.slidesApi.openLinkedDeck) return openFileLink(link)
    asking = true
    setBusy(true)
    let played = false
    void (async () => {
      const deck = await window.slidesApi.openLinkedDeck(
        {
          target: link.target,
          ...(link.slide ? { slide: link.slide } : {}),
          ...(link.slideId ? { slideId: link.slideId } : {}),
        },
        fileLinkLabels(),
      )
      if (!deck) return
      const images = await loadImages(deck.slides)
      // the show ended meanwhile
      if (goneRef.current) return
      // only now do the show's reads answer for the linked presentation
      if (!(await window.slidesApi.activateLinkedDeck())) return
      played = true
      // the show ended during the switch: close() found nothing open, so the reads go back here
      if (goneRef.current) return void window.slidesApi.closeLinkedDeck().catch(() => {})
      openRef.current = true
      setShow({
        slides: deck.slides,
        startAt: deck.startAt,
        customShows: fromStoredShows(deck.customShows),
        images,
        canKeepInk: !!deck.canKeepInk && !!window.slidesApi.keepLinkedDeckInk,
        notes: deck.notes ?? [],
      })
    })()
      .catch(() => {})
      .finally(() => {
        asking = false
        // whatever stopped it, main lets go of the presentation and another link can be followed
        if (!played) void window.slidesApi.closeLinkedDeck(true).catch(() => {})
        if (!goneRef.current) setBusy(false)
      })
  }, [])

  const close = useCallback(() => {
    if (!openRef.current) return
    openRef.current = false
    keptRef.current = null
    setShow(null)
    void window.slidesApi.closeLinkedDeck()
  }, [])

  /**
   * The presentation goes on in another view of this window from `startAt`: this one lets
   * go of it without closing it, so the show's reads keep answering for it.
   */
  const handOver = useCallback(
    (startAt: number, sequence?: ShowSeqState): LinkedShow | null => {
      if (!openRef.current || !show) return null
      openRef.current = false
      const kept = keptRef.current
      keptRef.current = null
      setShow(null)
      return { ...show, ...kept, startAt, ...(sequence ? { sequence } : {}) }
    },
    [show],
  )

  /** Keep on the linked show's ink question; false when the reader cancelled and the show stays up */
  const keepInk = useCallback(
    async (ink: ShowInk): Promise<boolean> => {
      const op = show && showInkOp(show.slides, ink)
      if (!op) return true
      const kept = await window.slidesApi.keepLinkedDeckInk(op).catch(() => 'discarded' as const)
      if (kept === 'kept') {
        const slides = await window.slidesApi.getLinkedDeckSlides?.().catch(() => null)
        if (slides) keptRef.current = { slides, images: await loadImages(slides, show.images) }
      }
      return kept !== 'cancel'
    },
    [show],
  )

  // the show ends with the linked presentation still up
  useEffect(() => {
    goneRef.current = false
    return () => {
      goneRef.current = true
      // not on StrictMode's rehearsed unmount, which would close a presentation taken over
      queueMicrotask(() => {
        if (goneRef.current) close()
      })
    }
  }, [close])

  return { show, busy, open, close, keepInk, handOver }
}
