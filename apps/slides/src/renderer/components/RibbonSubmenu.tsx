/**
 * A cascading submenu for ribbon dropdowns (PowerPoint's Align ▸, Rotate ▸,
 * the Effects categories): a row that opens a flyout beside it on hover,
 * click or the arrow keys. The flyout is fixed-positioned from the row's
 * rect, so a scrolling dropdown does not clip it, and it flips to the other
 * side or slides up when the window is too narrow or short.
 */
import React, { useCallback, useEffect, useLayoutEffect, useRef, useState } from 'react'
import { useEscapeLayer } from '@genoffice/ui'
import { IconChevronRight } from '@genoffice/ui/chrome-icons'

const OPEN_DELAY = 120
const CLOSE_DELAY = 220
const EDGE = 4

/** where the flyout goes: beside the row, flipped or pulled in to stay inside the window */
export function submenuPlacement(
  anchor: { left: number; right: number; top: number },
  size: { width: number; height: number },
  viewport: { width: number; height: number },
): { left: number; top: number; maxHeight: number } {
  const fitsRight = anchor.right + size.width + EDGE <= viewport.width
  const fitsLeft = anchor.left - size.width - EDGE >= 0
  const left = fitsRight
    ? anchor.right
    : fitsLeft
      ? anchor.left - size.width
      : Math.max(EDGE, viewport.width - size.width - EDGE)
  const maxHeight = Math.max(80, viewport.height - 2 * EDGE)
  const height = Math.min(size.height, maxHeight)
  const top = Math.max(EDGE, Math.min(anchor.top - 4, viewport.height - height - EDGE))
  return { left, top, maxHeight }
}

const focusable = (root: Element | null): HTMLElement[] =>
  root
    ? [...root.querySelectorAll<HTMLElement>('button:not(:disabled)')].filter(
        (el) => el.closest('[data-rb-menu]') === root,
      )
    : []

/**
 * Up/Down move through a menu's rows, Home/End jump. Put it on the menu
 * container and mark the container `data-rb-menu`.
 */
export function onMenuArrowKeys(e: React.KeyboardEvent<HTMLElement>): void {
  if (!['ArrowDown', 'ArrowUp', 'Home', 'End'].includes(e.key)) return
  const items = focusable(e.currentTarget)
  if (items.length === 0) return
  const at = items.indexOf(document.activeElement as HTMLElement)
  const next =
    e.key === 'Home'
      ? 0
      : e.key === 'End'
        ? items.length - 1
        : e.key === 'ArrowDown'
          ? (at + 1) % items.length
          : (at <= 0 ? items.length : at) - 1
  e.preventDefault()
  e.stopPropagation()
  items[next]!.focus()
}

interface Props {
  label: string
  glyph?: React.ReactNode
  disabled?: boolean
  /** extra class on the flyout panel */
  panelClass?: string
  children: React.ReactNode
}

export function RbSubmenu({ label, glyph, disabled, panelClass, children }: Props) {
  const [open, setOpen] = useState(false)
  const [style, setStyle] = useState<React.CSSProperties>({ visibility: 'hidden' })
  const hostRef = useRef<HTMLDivElement>(null)
  const triggerRef = useRef<HTMLButtonElement>(null)
  const panelRef = useRef<HTMLDivElement>(null)
  const timer = useRef<number | null>(null)
  const focusFirst = useRef(false)

  const later = useCallback((next: boolean, delay: number) => {
    if (timer.current != null) window.clearTimeout(timer.current)
    timer.current = window.setTimeout(() => {
      timer.current = null
      setOpen(next)
    }, delay)
  }, [])
  const now = useCallback((next: boolean) => {
    if (timer.current != null) window.clearTimeout(timer.current)
    timer.current = null
    setOpen(next)
  }, [])
  useEffect(
    () => () => {
      if (timer.current != null) window.clearTimeout(timer.current)
    },
    [],
  )

  useLayoutEffect(() => {
    const host = hostRef.current
    const panel = panelRef.current
    if (!open || !host || !panel) {
      setStyle({ visibility: 'hidden' })
      return
    }
    const place = () => {
      const a = host.getBoundingClientRect()
      const r = panel.getBoundingClientRect()
      setStyle(
        submenuPlacement(
          a,
          { width: r.width, height: r.height },
          { width: window.innerWidth, height: window.innerHeight },
        ),
      )
    }
    place()
    window.addEventListener('resize', place)
    return () => window.removeEventListener('resize', place)
  }, [open])

  // opened from the keyboard: focus moves in once the panel is placed (a hidden panel takes none)
  useEffect(() => {
    if (!open || style.visibility === 'hidden' || !focusFirst.current) return
    focusFirst.current = false
    focusable(panelRef.current)[0]?.focus()
  }, [open, style])

  const closeToTrigger = () => {
    now(false)
    triggerRef.current?.focus()
  }
  // opened by hover the focus is still in the text being edited, and stays there
  useEscapeLayer(open, () => {
    if (panelRef.current?.contains(document.activeElement)) closeToTrigger()
    else now(false)
  })

  return (
    <div
      ref={hostRef}
      className="rb-sub-host"
      onMouseEnter={() => !disabled && later(true, OPEN_DELAY)}
      onMouseLeave={() => later(false, CLOSE_DELAY)}
    >
      <button
        ref={triggerRef}
        className={`rb-sub-trigger${open ? ' rb-sub-open' : ''}`}
        disabled={disabled}
        aria-haspopup="menu"
        aria-expanded={open}
        onMouseDown={(e) => e.preventDefault()}
        onClick={() => now(!open)}
        onKeyDown={(e) => {
          if (e.key === 'ArrowRight' || e.key === 'Enter' || e.key === ' ') {
            e.preventDefault()
            e.stopPropagation()
            // already open from the pointer: there is no open to wait for
            if (open) focusable(panelRef.current)[0]?.focus()
            else focusFirst.current = true
            now(true)
          }
        }}
      >
        {glyph !== undefined && <span className="rb-menu-glyph">{glyph}</span>}
        <span className="rb-sub-label">{label}</span>
        <span className="rb-sub-caret" aria-hidden>
          <IconChevronRight size={12} />
        </span>
      </button>
      {open && (
        <div
          ref={panelRef}
          role="menu"
          aria-label={label}
          data-rb-menu=""
          className={`rb-submenu rb-menu rb-menu-wide${panelClass ? ` ${panelClass}` : ''}`}
          style={style}
          onKeyDown={(e) => {
            if (e.key === 'ArrowLeft') {
              e.preventDefault()
              e.stopPropagation()
              closeToTrigger()
            } else onMenuArrowKeys(e)
          }}
        >
          {children}
        </div>
      )}
    </div>
  )
}
