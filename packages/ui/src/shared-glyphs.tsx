import { OFFICE_GLYPHS, type OfficeGlyphName } from './office-glyphs'
import { WordGlyph } from './word-glyph'

/**
 * The suite's hand-drawn glyphs under the name the PDF, Whiteboard, HTML and
 * Markdown editors read them by. There is one table of them, Docs' Word for
 * Mac drawings in ./office-glyphs (the same keys as in
 * apps/docs/src/renderer/components/word-icons*.tsx, kept identical to Docs'
 * copy by tests/office-glyphs.test.ts), so a command wears the same drawing in
 * every app (RIBBON-SPEC.md: "same meaning, same glyph"). This module only
 * gives that table its second name and the helpers these editors share.
 */
export const SHARED_GLYPHS = OFFICE_GLYPHS

export type SharedGlyphName = OfficeGlyphName

/** letterforms drawn at text size, never enlarged (Docs passes `small`) */
export const SMALL_GLYPHS: ReadonlySet<SharedGlyphName> = new Set([
  'bold',
  'italic',
  'underline',
  'strike',
  'subscript',
  'superscript',
])

/**
 * One of the suite's shared hand-drawn glyphs, at its own box size. `accent`
 * is a colour button's bar (a document colour the user picked); a letterform
 * (SMALL_GLYPHS) is marked `small` as Docs marks it.
 */
export function SharedGlyph({
  name,
  accent,
  small = SMALL_GLYPHS.has(name),
}: {
  name: SharedGlyphName
  accent?: string | undefined
  small?: boolean | undefined
}) {
  return <WordGlyph glyph={SHARED_GLYPHS[name]} accent={accent} small={small} />
}

// The tab row's quick-access Save / Undo / Redo live in ./chrome-icons
// (IconSave / IconUndo / IconRedo), the suite's one copy of Docs' drawings.

/**
 * Word's ⌄ on the ribbon (Docs' IconCaret): an 11px box; the band's
 * stylesheet swaps in the 6 x 4px, ~1.5px chevron in the caret ink.
 */
export function RibbonCaret({ size = 11 }: { size?: number }) {
  return (
    <svg
      className="rb-caret-svg"
      width={size}
      height={size}
      viewBox="0 0 24 24"
      fill="none"
      stroke="currentColor"
      strokeWidth="2.6"
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden
    >
      <path d="M5.5 9.25 12 15.75l6.5-6.5" />
    </svg>
  )
}
