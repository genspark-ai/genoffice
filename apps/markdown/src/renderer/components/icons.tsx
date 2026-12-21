/**
 * Icon set for the markdown app. Everything that exists in the docs ribbon
 * library is re-exported from there so glyph style stays uniform across the
 * suite; the handful of markdown-only glyphs below are drawn on the same
 * 16-grid / pinned-stroke contract. (Long term this belongs in packages/ui.)
 */

import type { ReactNode } from 'react'

export {
  IconBullets,
  IconCaret,
  IconNumbered,
  IconOutlineView,
  IconIndentDec,
  IconIndentInc,
  IconTable,
  IconPicture,
  IconLink,
  IconSave,
  IconUndo,
  IconRedo,
  IconCopy,
  IconSearch,
  IconEyeOff,
  IconSpellcheck,
} from '../../../../docs/src/renderer/components/icons'

interface IconProps {
  size?: number
}

/** same pinned-stroke rule as the docs icon library */
function pinnedStroke(size: number): number {
  const painted = size >= 20 ? 1.5 : size >= 13 ? 1.25 : 1.1
  return (painted * 16) / size
}

function Svg({ size = 20, children }: IconProps & { children: ReactNode }) {
  return (
    <svg
      width={size}
      height={size}
      viewBox="0 0 16 16"
      fill="none"
      stroke="currentColor"
      strokeWidth={pinnedStroke(size)}
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden
    >
      {children}
    </svg>
  )
}

export function IconTaskList(props: IconProps) {
  return (
    <Svg {...props}>
      {/* 0.92x about the centre: the two boxes filled the canvas edge to edge
          and read a size larger than the bullet and number lists beside it */}
      <rect x="2.3" y="2.65" width="4.05" height="4.05" rx="0.9" />
      <path d="M3.6 4.7l0.9 0.9 1.55-1.75" />
      <path d="M8.75 4.7h4.95" />
      <rect x="2.3" y="9.3" width="4.05" height="4.05" rx="0.9" />
      <path d="M8.75 11.3h4.95" />
    </Svg>
  )
}

export function IconHr(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M2 8h12" />
      <path d="M4.5 4.2h7M4.5 11.8h7" opacity="0.55" />
    </Svg>
  )
}

/* raw-text lines with a caret — reads as "the text itself", and stays clear of
 * the chevron pair IconInlineCode already uses for inline-code formatting.
 * The lines are drawn in full ink: faded, the whole glyph read as a disabled
 * button on the flat grey toolbar. The caret stands clear of them instead. */
export function IconSourceCode(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M2.2 3.4h11.6M2.2 6.6h7.2M2.2 9.8h7.2M2.2 13h5.4" />
      <path d="M12.6 8.6v4.6" />
    </Svg>
  )
}

/* knobs sit at different offsets on purpose: three flush-left lines read as a
 * hamburger/overflow menu, and left-aligned dots collide with IconBullets */
export function IconProperties(props: IconProps) {
  return (
    <Svg {...props}>
      {/* open knobs on a broken line: solid dots were blobs among the line glyphs */}
      <path d="M2.2 4.6h6.2M12 4.6h1.8M2.2 11.4h1.6M7.4 11.4h6.4" />
      <circle cx="10.2" cy="4.6" r="1.8" />
      <circle cx="5.6" cy="11.4" r="1.8" />
    </Svg>
  )
}

/* ── table-menu glyphs: insert = explicit "+", delete = explicit "×" ──
 * (redrawn locally — the docs arrow variants read as "move" at 15px) */

export function IconRowInsertAbove(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M8 1.7v4M6 3.7h4" />
      <rect x="2.2" y="7.8" width="11.6" height="6" rx="0.8" />
      <path d="M2.2 10.8h11.6" strokeWidth="1" />
    </Svg>
  )
}

export function IconRowInsertBelow(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="2.2" y="2.2" width="11.6" height="6" rx="0.8" />
      <path d="M2.2 5.2h11.6" strokeWidth="1" />
      <path d="M8 10.3v4M6 12.3h4" />
    </Svg>
  )
}

export function IconColInsertLeft(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M1.7 8h4M3.7 6v4" />
      <rect x="7.8" y="2.2" width="6" height="11.6" rx="0.8" />
      <path d="M10.8 2.2v11.6" strokeWidth="1" />
    </Svg>
  )
}

export function IconColInsertRight(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="2.2" y="2.2" width="6" height="11.6" rx="0.8" />
      <path d="M5.2 2.2v11.6" strokeWidth="1" />
      <path d="M10.3 8h4M12.3 6v4" />
    </Svg>
  )
}

export function IconRowDelete(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M3.4 2.6h9.2M3.4 13.4h9.2" opacity="0.4" strokeWidth="1" />
      <rect x="2.2" y="5" width="11.6" height="6" rx="0.8" />
      <path d="M6.8 6.8l2.4 2.4M9.2 6.8l-2.4 2.4" />
    </Svg>
  )
}

export function IconColDelete(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M2.6 3.4v9.2M13.4 3.4v9.2" opacity="0.4" strokeWidth="1" />
      <rect x="5" y="2.2" width="6" height="11.6" rx="0.8" />
      <path d="M6.8 6.8l2.4 2.4M9.2 6.8l-2.4 2.4" />
    </Svg>
  )
}

export function IconTableDelete(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="2" y="2.6" width="9" height="8.4" rx="0.8" />
      <path d="M2 5.4h9M6.5 2.6v8.4" strokeWidth="1" />
      <path d="M10.7 10.4l3.2 3.2M13.9 10.4l-3.2 3.2" />
    </Svg>
  )
}

export function IconHeaderRow(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="2" y="3" width="12" height="10" rx="1" />
      <path d="M2 6.4h12M6.7 6.4V13M11.3 6.4V13" />
      <path d="M2.6 3.6h10.8v2.3H2.6z" fill="currentColor" stroke="none" opacity="0.35" />
    </Svg>
  )
}

export function IconInlineCode(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M5.4 4.6L2.4 8l3 3.4M10.6 4.6l3 3.4-3 3.4" />
    </Svg>
  )
}

export function IconQuoteMark(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M3 4.5v7" />
      <path d="M6.4 5h6.8M6.4 8h6.8M6.4 11h4.4" />
    </Svg>
  )
}

/** cloud with an up arrow: the image host (pasted pictures upload here first) */
export function IconCloudUpload(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M4.4 11.2a3 3 0 0 1 .4-5.9 3.6 3.6 0 0 1 7 0 3 3 0 0 1 .2 5.9" />
      <path d="M8 7.6v5" />
      <path d="M6.2 9.4 8 7.6l1.8 1.8" />
    </Svg>
  )
}

export function IconPalette(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M8 1.8A6.2 6.2 0 0 0 1.8 8c0 3.4 2.8 5.4 5.2 5.4 1.2 0 1.9-.7 1.9-1.6 0-.8-.6-1.2-.6-2 0-.9.7-1.6 1.7-1.6h1.4c2 0 3.8-1.5 3.8-3.6C14.2 3 11.4 1.8 8 1.8Z" />
      <circle cx="4.6" cy="6.4" r="0.45" fill="currentColor" stroke="none" />
      <circle cx="7.4" cy="4.4" r="0.45" fill="currentColor" stroke="none" />
      <circle cx="10.6" cy="4.8" r="0.45" fill="currentColor" stroke="none" />
      <circle cx="4.9" cy="9.6" r="0.45" fill="currentColor" stroke="none" />
    </Svg>
  )
}

/** Paper size: a sheet with its corner folded. It had the Properties sliders,
 *  so two buttons on one band showed the same glyph. */
export function IconPageSize(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M4.1 2.2h5L11.9 5v8.8H4.1z" />
      <path d="M9.1 2.2V5h2.8" />
    </Svg>
  )
}

/** A tag: the # glyph */
export function IconTag(props: IconProps) {
  return (
    <Svg {...props}>
      {/* the old path was drawn for a larger canvas and ran off the bottom edge */}
      <path d="M6.5 2.8 5.3 13.2M10.7 2.8 9.5 13.2M3.3 6.2h10M2.7 9.8h10" />
    </Svg>
  )
}
export function IconBacklinks(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M9.5 3.5h4.2v9H9.5z" />
      <path d="M1.8 5.5h4.4M6.2 5.5L4.6 3.9M6.2 5.5L4.6 7.1" />
      <path d="M1.8 10.5h4.4M6.2 10.5L4.6 8.9M6.2 10.5l-1.6 1.6" />
    </Svg>
  )
}

export function IconGraph(props: IconProps) {
  return (
    <Svg {...props}>
      <circle cx="8" cy="3.4" r="1.9" />
      <circle cx="3" cy="12.2" r="1.9" />
      <circle cx="13" cy="12.2" r="1.9" />
      <path d="M7.1 5.1L3.9 10.4M8.9 5.1l3.2 5.3M4.9 12.2h6.2" />
    </Svg>
  )
}

/** A block with a link on it: text lines and a chain link */
export function IconBlockLink(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M2.5 4h8M2.5 7.5h5.5M2.5 11h4" />
      <path d="M9.3 12.6h-.8a2.1 2.1 0 0 1 0-4.2h.8M12.2 8.4h.8a2.1 2.1 0 0 1 0 4.2h-.8M9.6 10.5h3.1" />
    </Svg>
  )
}
