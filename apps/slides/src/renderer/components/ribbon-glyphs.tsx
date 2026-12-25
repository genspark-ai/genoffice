/**
 * The Slides ribbon's glyphs, in the suite's one icon language
 * (packages/ui/RIBBON-SPEC.md):
 *
 * - `Fl`: a Fluent UI System Icon where its meaning matches, through the
 *   shared FluentIcon and Slides' generated table (scripts/fluent-icons.mjs,
 *   keys from the suite-wide dictionary, so Bold here is Bold in Docs).
 * - `Og`: a hand-drawn Office glyph the suite already has (Paste, Format
 *   Painter, Picture, Table, Chart, Comment, the Review / View glyphs...),
 *   shared from @genoffice/ui/office-glyphs: the same command wears the same
 *   glyph in Docs and Slides.
 * - `Sg`: a glyph only a presentation needs (play from start, animation pane,
 *   slide sorter...), drawn in the same format (slides-glyphs.tsx).
 *
 * Sizes come from the shared ribbon metrics: FL_BIG (32) on big buttons,
 * FL_SMALL (20, Fluent) / GLYPH_ROW (18, hand-drawn) on the Font and
 * Paragraph rows, FL_STACK (16) on stacked rows and in menus. `Fl` is for
 * the 16 / 20px slots only: a big button always wears an `Og` / `Sg` glyph
 * drawn on the 32 grid.
 */
import { WordGlyph } from '@genoffice/ui/word-glyph'
import { FluentIcon, type FluentIconProps } from '@genoffice/ui/fluent-icon'
import { OfficeGlyph, type OfficeGlyphName } from '@genoffice/ui/office-glyphs'
import { FL_BIG, FL_SMALL, FL_STACK, GLYPH_ROW } from '@genoffice/ui/ribbon-metrics'
import { FLUENT_RIBBON_ICONS, type FluentRibbonIconName } from './fluent-ribbon-icons'
import { SLIDES_GLYPHS, type SlidesGlyphName } from './slides-glyphs'

export { FL_BIG, FL_SMALL, FL_STACK, GLYPH_ROW }

/** a Fluent glyph from Slides' table */
export function Fl(props: FluentIconProps<FluentRibbonIconName>) {
  return <FluentIcon table={FLUENT_RIBBON_ICONS} {...props} />
}

/** a shared hand-drawn Office glyph; `size` defaults to its own box */
export function Og({
  name,
  size,
  accent,
  small,
}: {
  name: OfficeGlyphName
  size?: number
  accent?: string
  small?: boolean
}) {
  return <OfficeGlyph name={name} size={size} accent={accent} small={small} />
}

/** a Slides-only hand-drawn glyph; `size` defaults to its own box */
export function Sg({ name, size }: { name: SlidesGlyphName; size?: number }) {
  return <WordGlyph glyph={SLIDES_GLYPHS[name]} size={size} />
}

export type { FluentRibbonIconName, OfficeGlyphName, SlidesGlyphName }
