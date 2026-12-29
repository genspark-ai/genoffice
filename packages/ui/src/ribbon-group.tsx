import {
  useEffect,
  useLayoutEffect,
  useRef,
  useState,
  type MouseEvent,
  type ReactElement,
  type ReactNode,
} from 'react'
import { useDismissablePopover } from './popover-dismiss'
import { FIT_ATTR, FIT_KEEP_ATTR } from './ribbon-group-fit'

/**
 * A ribbon group that can fold into one button (ribbon-group-fit.ts). The
 * controls are the direct children of `.ribbon-group-items`; the ones that may
 * shrink to small rows carry `data-fit-row`.
 *
 * Folded, the button wears the group's name and first glyph, or the glyph of
 * the tool that is armed, on the pressed plate, so the current tool still shows.
 * A command run from the dropped-down group closes it; a control that opens
 * something of its own (`aria-haspopup`) or sits in `data-group-stay` does not.
 */

const FIELD = 'input, textarea, select, [contenteditable="true"]'

/** a control that opens something of its own; pressing it leaves the group open */
const OPENER = '[aria-haspopup], [data-group-stay], button:has(.rb-caret, .rb-caret-svg)'
/** panels the group's controls open: while one is showing the group stays */
const PANELS =
  '[data-rb-panel], .rb-drop, .rb-menu, .table-picker, .rb-link-pop, .md-theme-menu, .gs-dd-pop'

/** the copy needs ids of its own: a mask under a hidden original does not paint */
function glyphCopy(svg: Element): string {
  const ids = [...svg.querySelectorAll('[id]')].map((el) => el.id)
  return ids.reduce(
    (html, id) =>
      html
        .replaceAll(`id="${id}"`, `id="${id}-fold"`)
        .replaceAll(`#${id})`, `#${id}-fold)`)
        .replaceAll(`href="#${id}"`, `href="#${id}-fold"`),
    svg.outerHTML,
  )
}

export function RibbonGroup({
  label,
  id = label,
  ownItems = false,
  icon,
  keep = false,
  className,
  itemsClassName,
  itemsRole,
  onMouseDown,
  children,
}: {
  /** names the group in the tab's fit order; by default its label */
  id?: string
  /** the children bring their own `.ribbon-group-items` element */
  ownItems?: boolean
  /** the folded button's caption */
  label: string
  /** the folded button's glyph; by default the group's first one */
  icon?: ReactNode
  /** never fold while true */
  keep?: boolean
  className?: string
  itemsClassName?: string
  itemsRole?: string
  onMouseDown?: (event: MouseEvent) => void
  children: ReactNode
}): ReactElement {
  const [open, setOpen] = useState(false)
  const [armed, setArmed] = useState(false)
  const group = useRef<HTMLDivElement>(null)
  const findItems = () => group.current?.querySelector(':scope > .ribbon-group-items') ?? null
  const glyph = useRef<HTMLSpanElement>(null)
  useDismissablePopover(open, () => setOpen(false), {
    inside: () => [group.current],
    escape: true,
  })
  // a wider window unfolds the group; left open it would drop down unasked the next time it folds
  useEffect(() => {
    const el = group.current
    if (!open || !el) return undefined
    const observer = new MutationObserver(() => {
      if (el.getAttribute(FIT_ATTR) !== 'fold') setOpen(false)
    })
    observer.observe(el, { attributes: true, attributeFilter: [FIT_ATTR] })
    return () => observer.disconnect()
  }, [open])
  // after every render, so the button follows the tool in use
  useLayoutEffect(() => {
    const items = findItems()
    const tool = items?.querySelector('.armed')
    setArmed(!!tool)
    const target = glyph.current
    if (!target || (icon && !tool)) return
    const svg = (tool ?? items)?.querySelector('.rb-big-icon svg, .wd-icon, .fl-icon')
    const html = svg ? glyphCopy(svg) : ''
    if (target.innerHTML !== html) target.innerHTML = html
    // a glyph coloured by its wrapper (an animation's class) keeps that colour
    const tint = svg?.closest('.rb-anim-glyph')
    const ai = !!svg?.closest('.ai-feature-icon')
    if (target.hasAttribute('data-ai') !== ai) target.toggleAttribute('data-ai', ai)
    const cls = `rb-group-glyph${tint ? ` ${tint.className.replace('rb-big-icon', '').trim()}` : ''}`
    if (target.className !== cls) target.className = cls
  })
  return (
    <div
      ref={group}
      className={`ribbon-group${className ? ` ${className}` : ''}`}
      role="group"
      aria-label={label}
      data-ribbon-group={id}
      data-group-open={open || undefined}
      {...{ [FIT_KEEP_ATTR]: keep || undefined }}
      onMouseDown={(event) => {
        onMouseDown?.(event)
        if (open && !(event.target as Element).closest(FIELD)) event.preventDefault()
      }}
      onClick={(event) => {
        if (!findItems()?.contains(event.target as Node)) return
        if (!open) return
        const target = event.target as Element
        const button = target.closest('button')
        if (!button) return
        // a split button drawn as one: only its ⌄ half opens something
        const opener = button.querySelector('.rb-caret-hit')
          ? target.closest('.rb-caret-hit')
          : button.closest(OPENER)
        if (opener) return
        // a pick may close its panel (a menu) or keep it (a colour picker): look once it has run
        requestAnimationFrame(() => {
          if (!findItems()?.querySelector(PANELS)) setOpen(false)
        })
      }}
    >
      {ownItems ? (
        children
      ) : (
        <div
          role={itemsRole}
          className={`ribbon-group-items${itemsClassName ? ` ${itemsClassName}` : ''}`}
        >
          {children}
        </div>
      )}
      {/* after the group's own controls, which are what a search by name should find first */}
      <button
        type="button"
        className={`rb-big rb-group-fold${armed ? ' active armed' : ''}`}
        aria-haspopup="true"
        aria-expanded={open}
        data-tip={label}
        // the selection in the document has to survive the way to the command
        onMouseDown={(event) => event.preventDefault()}
        onClick={(event) => {
          setOpen(!open)
          // opened from the keyboard: on to the first command (the group stands before this button)
          if (!open && event.detail === 0) {
            requestAnimationFrame(() =>
              findItems()?.querySelector<HTMLElement>('button:enabled, input:enabled')?.focus(),
            )
          }
        }}
      >
        <span className="rb-big-icon">
          {icon && !armed ? (
            <span className="rb-group-glyph">{icon}</span>
          ) : (
            <span key="copy" className="rb-group-glyph" ref={glyph} aria-hidden="true" />
          )}
          <svg className="rb-group-caret" viewBox="0 0 24 24" width="11" height="11" aria-hidden>
            <path d="M6.94 8.98 12 15.02 17.06 8.98" />
          </svg>
        </span>
        <span>{label}</span>
      </button>
    </div>
  )
}
