/**
 * Edge arrows for a ribbon band that is wider than its window.
 *
 * The band (`data-ribbon-body`) scrolls sideways once nothing more can be
 * compressed. A thin scrollbar under it used to be the only sign of that, and
 * the only way to get there with a plain mouse. Instead, the edge that still
 * hides commands fades out under an arrow: pressing it moves the band most of
 * a window further, and the opposite arrow appears to come back. Trackpad and
 * wheel scrolling work as before.
 *
 * Markup contract: render `<RibbonEdgeScroll />` as a sibling of the band,
 * inside the ribbon root, and import `ribbon-edge-scroll.css`, which anchors
 * the arrows to the band's edges. The arrows are a pointer affordance only:
 * the keyboard already reaches every command, and focusing one scrolls it
 * into view, so they stay out of the tab order and the accessibility tree.
 */
import { useEffect, useRef, useState, type MouseEvent, type ReactElement } from 'react'
import { ribbonMotionRunning } from './ribbon-fit-motion'

export interface RibbonEdges {
  /** commands are hidden before the visible part */
  readonly start: boolean
  /** commands are hidden after the visible part */
  readonly end: boolean
}

/**
 * Which sides of a sideways-scrolled band still hide content. `scrollLeft`
 * runs negative in a right-to-left band, so only its size matters.
 */
export function ribbonEdges(
  scrollLeft: number,
  clientWidth: number,
  scrollWidth: number,
): RibbonEdges {
  const scrolled = Math.abs(scrollLeft)
  // 1px slack: fractional layout and the interface zoom round these apart
  return { start: scrolled > 1, end: scrolled + clientWidth < scrollWidth - 1 }
}

const NONE: RibbonEdges = { start: false, end: false }

/** the share of the visible band one press moves by */
const STEP = 0.6

function Chevron(): ReactElement {
  return (
    <svg viewBox="0 0 24 24" fill="none" aria-hidden="true">
      <path
        d="M9.5 5.5 16 12l-6.5 6.5"
        stroke="currentColor"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
    </svg>
  )
}

/** pressing an arrow must not take the caret out of the document */
function keepFocus(event: MouseEvent): void {
  event.preventDefault()
}

export function RibbonEdgeScroll(): ReactElement {
  const first = useRef<HTMLButtonElement>(null)
  const band = useRef<HTMLElement | null>(null)
  const [edges, setEdges] = useState<RibbonEdges>(NONE)

  useEffect(() => {
    const host = first.current?.parentElement
    // no layout to watch (a test DOM): the arrows simply stay hidden
    if (!host || typeof ResizeObserver === 'undefined') return undefined
    let frame = 0
    const schedule = (): void => {
      if (!frame) frame = requestAnimationFrame(read)
    }
    const size = new ResizeObserver(schedule)
    const read = (): void => {
      frame = 0
      // a tab switch or a density change can swap the band element
      const now = host.querySelector<HTMLElement>('[data-ribbon-body]')
      if (now !== band.current) {
        band.current?.removeEventListener('scroll', schedule)
        size.disconnect()
        band.current = now
        if (now) {
          now.addEventListener('scroll', schedule, { passive: true })
          size.observe(now)
        }
      }
      // controls sliding to their new places widen what the band reports: ask again when they land
      if (now && ribbonMotionRunning(now)) {
        schedule()
        return
      }
      const next = now ? ribbonEdges(now.scrollLeft, now.clientWidth, now.scrollWidth) : NONE
      setEdges((was) => (was.start === next.start && was.end === next.end ? was : next))
    }
    // content that changes width without resizing the band: tabs, fit steps, labels
    const content = new MutationObserver(schedule)
    content.observe(host, {
      childList: true,
      subtree: true,
      attributes: true,
      attributeFilter: ['class'],
    })
    schedule()
    return () => {
      if (frame) cancelAnimationFrame(frame)
      content.disconnect()
      size.disconnect()
      band.current?.removeEventListener('scroll', schedule)
      band.current = null
    }
  }, [])

  const move = (toward: 1 | -1) => (): void => {
    const el = band.current
    if (!el) return
    const reading = getComputedStyle(el).direction === 'rtl' ? -1 : 1
    el.scrollBy({
      left: toward * reading * Math.max(120, el.clientWidth * STEP),
      behavior: 'smooth',
    })
  }

  return (
    <>
      <button
        ref={first}
        type="button"
        className="ribbon-edge ribbon-edge-start"
        hidden={!edges.start}
        tabIndex={-1}
        aria-hidden="true"
        onMouseDown={keepFocus}
        onClick={move(-1)}
      >
        <Chevron />
      </button>
      <button
        type="button"
        className="ribbon-edge ribbon-edge-end"
        hidden={!edges.end}
        tabIndex={-1}
        aria-hidden="true"
        onMouseDown={keepFocus}
        onClick={move(1)}
      >
        <Chevron />
      </button>
    </>
  )
}
