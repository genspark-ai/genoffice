import { FluentIcon } from '@genoffice/ui/fluent-icon'
import { FL_SMALL, FL_STACK } from '@genoffice/ui/ribbon-metrics'
import { SHARED_GLYPHS, SMALL_GLYPHS, type SharedGlyphName } from '@genoffice/ui/shared-glyphs'
import { WordGlyph, type Glyph } from '@genoffice/ui/word-glyph'
import { IconClose, IconRedo, IconSave, IconUndo } from '@genoffice/ui/chrome-icons'
import { BOARD_GLYPHS, type BoardGlyphName } from './board-glyphs'
import { FLUENT_BOARD_ICONS, type FluentBoardIconName } from './fluent-board-icons'

/**
 * Save, Undo, Redo and Close: Docs' current drawings, from the suite's one
 * copy (@genoffice/ui/chrome-icons), at the 16px Docs gives them
 */
const DOCS_QUICK_GLYPHS = {
  save: IconSave,
  undo: IconUndo,
  redo: IconRedo,
  close: IconClose,
}
type DocsQuickGlyphName = keyof typeof DOCS_QUICK_GLYPHS
const DOCS_QUICK_GLYPH_SIZE = 16

/**
 * The board's chrome glyphs, one system with Docs' ribbon (packages/ui/RIBBON-SPEC.md):
 * a meaning Fluent UI System Icons carries uses the Fluent glyph (the suite's
 * dictionary for meanings other apps share, so Cut or Bold is the glyph Docs shows);
 * a meaning Docs already draws by hand takes that drawing from
 * @genoffice/ui/shared-glyphs; the rest are the board's own drawings on the same grid
 * (board-glyphs.tsx). One meaning, one glyph: Duplicate in the menu and on the
 * selection bar, or Fit to Screen in the menu and on the zoom bar, are the same.
 */
const DRAWN: Record<SharedGlyphName | BoardGlyphName, Glyph> = {
  ...SHARED_GLYPHS,
  ...BOARD_GLYPHS,
}

export type IconName = FluentBoardIconName | SharedGlyphName | BoardGlyphName | DocsQuickGlyphName

const isFluent = (name: IconName): name is FluentBoardIconName => name in FLUENT_BOARD_ICONS
const isDocsQuick = (name: IconName): name is DocsQuickGlyphName => name in DOCS_QUICK_GLYPHS

/**
 * One glyph at a chrome slot: FL_SMALL (20) on the palettes' buttons, FL_STACK (16) on
 * the small rows (selection bar, panel buttons, menu and list rows, a panel's close).
 * Fluent picks its artboard for the slot; a hand-drawn glyph carries the slot in
 * `data-slot` and the stylesheet sizes it the way Docs does (18px beside a 20px Fluent
 * glyph, 16px in a 16px slot), its line kept at one screen pixel.
 */
export function Icon({ name, size = FL_SMALL }: { name: IconName; size?: number }) {
  if (isFluent(name)) return <FluentIcon table={FLUENT_BOARD_ICONS} name={name} size={size} />
  // Save / Undo / Redo / Close: Docs' own drawings at the 16px Docs gives them
  if (isDocsQuick(name)) {
    const Quick = DOCS_QUICK_GLYPHS[name]
    return (
      <span className="wb-glyph" data-slot={size === FL_STACK ? 16 : 20}>
        <Quick className="wb-docs-icon" size={DOCS_QUICK_GLYPH_SIZE} />
      </span>
    )
  }
  return (
    <span className="wb-glyph" data-slot={size === FL_STACK ? 16 : 20}>
      <WordGlyph
        glyph={DRAWN[name]}
        small={SMALL_GLYPHS.has(name as SharedGlyphName) || undefined}
      />
    </span>
  )
}

export { FL_SMALL, FL_STACK }
