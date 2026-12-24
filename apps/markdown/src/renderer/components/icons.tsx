/**
 * The quick-access glyphs and the ⌄ come from the Docs icon library, as
 * on the Docs tab row, and so are the table menu's row / column glyphs,
 * which Docs' Table Layout tab draws for the same commands. The ribbon band's glyphs live in
 * md-ribbon-icons.tsx (Fluent + the shared WordGlyph line art).
 */

import type { ReactNode } from 'react'

export {
  IconCaret,
  IconCheck,
  IconColDelete,
  IconColInsertLeft,
  IconColInsertRight,
  IconRowDelete,
  IconRowInsertAbove,
  IconRowInsertBelow,
  IconTableDelete,
} from '../../../../docs/src/renderer/components/icons'
export { IconRedo, IconSave, IconUndo } from '@genoffice/ui/chrome-icons'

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

/* The table menu's row / column / table glyphs are Docs' own (its Table
 * Layout tab draws the same commands with them, re-exported above); the
 * header row has no Docs counterpart and is drawn here. */

export function IconHeaderRow(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="2" y="3" width="12" height="10" rx="1" />
      <path d="M2 6.4h12M6.7 6.4V13M11.3 6.4V13" />
      <path d="M2.6 3.6h10.8v2.3H2.6z" fill="currentColor" stroke="none" opacity="0.35" />
    </Svg>
  )
}
