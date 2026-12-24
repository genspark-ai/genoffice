import type { ReactElement } from 'react'

/**
 * Small line glyphs for the panels and dialogs the ribbon opens (close,
 * delete, open folder, change source, break link, lock), in place of the
 * typed ✕ / × and emoji they used to show. 16-unit drawings, one 1px line in
 * the button's own text colour, so they follow the theme like the text.
 */
const PATHS = {
  close: 'M4.5 4.5l7 7M11.5 4.5l-7 7',
  delete:
    'M2.5 4.5h11M6.5 4.5v-2h3v2M4 4.5l.7 9a1 1 0 0 0 1 .9h4.6a1 1 0 0 0 1-.9l.7-9M6.8 7v5M9.2 7v5',
  folder: 'M1.5 12.5v-9h4l1.5 1.5h6.5v7.5z M1.5 6.5h12',
  link: 'M7 9a2.5 2.5 0 0 0 3.5 0l2.5-2.5A2.5 2.5 0 0 0 9.5 3L8.8 3.7M9 7a2.5 2.5 0 0 0-3.5 0L3 9.5A2.5 2.5 0 0 0 6.5 13l.7-.7',
  unlink:
    'M9.5 3l-.7.7M11 8.5l2-2A2.5 2.5 0 0 0 9.5 3M5 7.5l-2 2A2.5 2.5 0 0 0 6.5 13l.7-.7M2.5 2.5l11 11',
  lock: 'M4.5 7.5h7v6h-7zM6 7.5V5.5a2 2 0 0 1 4 0v2',
} as const

export type PanelGlyphName = keyof typeof PATHS

export function PanelGlyph({
  name,
  size = 14,
}: {
  readonly name: PanelGlyphName
  readonly size?: number
}): ReactElement {
  return (
    <svg
      className="panel-glyph"
      width={size}
      height={size}
      viewBox="0 0 16 16"
      fill="none"
      stroke="currentColor"
      strokeWidth={16 / size}
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden="true"
    >
      <path d={PATHS[name]} />
    </svg>
  )
}
