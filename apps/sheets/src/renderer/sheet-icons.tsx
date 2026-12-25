import type { ReactElement } from 'react'
import { FluentIcon } from '@genoffice/ui/fluent-icon'
import { WordGlyph, type Glyph } from '@genoffice/ui/word-glyph'
import { OFFICE_GLYPHS, type OfficeGlyphName } from '@genoffice/ui/office-glyphs'
import { FL_BIG, FL_SMALL, FL_STACK } from '@genoffice/ui/ribbon-metrics'
import { FLUENT_RIBBON_ICONS, type FluentRibbonIconName } from './fluent-ribbon-icons'
import { HOME_GLYPHS } from './sheet-glyphs-home'
import { FORMULAS_GLYPHS } from './sheet-glyphs-formulas'
import { DATA_GLYPHS } from './sheet-glyphs-data'
import { BIG_GLYPHS } from './sheet-glyphs-big'

/**
 * Every glyph the Sheets ribbon and status bar draw, by name. Three sources,
 * in the order the suite's ribbon spec (packages/ui/RIBBON-SPEC.md) asks for:
 *
 * 1. Fluent UI System Icons where the meaning matches, from the suite's one
 *    meaning -> icon dictionary (apps/sheets/scripts/fluent-icons.mjs), so Cut,
 *    Find or Filter wear the same Fluent glyph as in Docs.
 * 2. The shared Office glyphs (@genoffice/ui/office-glyphs): Docs' Word for
 *    Mac drawings for the commands both ribbons have (Paste, Bold, Table, New
 *    Comment, Margins...), the same picture in both apps.
 * 3. Excel's own commands, hand-drawn in the same line language
 *    (sheet-glyphs-*.tsx).
 *
 * A name that is in none of them is a type error: the ribbon never paints a
 * character or an emoji in place of a glyph.
 */
const SHEET_GLYPHS = {
  ...HOME_GLYPHS,
  ...FORMULAS_GLYPHS,
  ...DATA_GLYPHS,
  ...BIG_GLYPHS,
} satisfies Record<string, Glyph>

type SheetGlyphName = keyof typeof SHEET_GLYPHS

/** GenOffice's own AI glyphs (brand ink), drawn on a 24 grid like the AI panel's */
const AI_ICONS = {
  // Review ▸ Translate: the Docs ribbon's translate glyph (spark, frame corners, letter)
  aiTranslate: (
    <svg
      className="ai-glyph"
      viewBox="0 0 24 24"
      fill="none"
      stroke="currentColor"
      strokeWidth={1.5}
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden="true"
    >
      <path d="M6 3l.26.7c.34.91.5 1.37.84 1.7.33.33.79.5 1.7.84l.7.26-.7.26c-.91.34-1.37.5-1.7.84-.34.33-.5.79-.84 1.7L6 10l-.26-.7c-.34-.91-.5-1.37-.84-1.7-.33-.34-.79-.5-1.7-.84L2.5 6.5l.7-.26c.91-.34 1.37-.5 1.7-.84.34-.33.5-.79.84-1.7L6 3z" />
      <path d="M3 15v3a3 3 0 0 0 3 3h3M15 3h3a3 3 0 0 1 3 3v3" />
      <path d="M10.5 18 14 9.5l3.5 8.5M11.7 15.2h4.6" />
    </svg>
  ),
  // Genspark AI ▸ AI Check: a magnifier holding a check
  aiCheck: (
    <svg
      className="ai-glyph"
      viewBox="0 0 24 24"
      fill="none"
      stroke="currentColor"
      strokeWidth={1.5}
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden="true"
    >
      <path d="M11 3.25a7.75 7.75 0 1 1 0 15.5 7.75 7.75 0 0 1 0-15.5Z" />
      <path d="M7.5 10.8l2.14 2.14a.76.76 0 0 0 1.08.01L14.76 9" />
      <path d="M20 20.5 16.5 17" />
    </svg>
  ),
  // Genspark AI ▸ AI Analyze: text lines and a spark
  aiAnalyze: (
    <svg
      className="ai-glyph"
      viewBox="0 0 24 24"
      fill="none"
      stroke="currentColor"
      strokeWidth={1.5}
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden="true"
    >
      <path d="M3.89 14.21h4.6M3.89 19.01h4.6M3.89 9.4h7.8M3.89 4.6h15.27" />
      <path d="M15.2 10.54c.18-.45.82-.45 1 0l.5 1.29c.33.83.99 1.49 1.82 1.82l1.29.5c.45.18.45.82 0 1l-1.29.51c-.83.33-1.49.99-1.82 1.82l-.5 1.28c-.18.46-.82.46-1 0l-.51-1.28a3.25 3.25 0 0 0-1.82-1.82l-1.28-.51c-.46-.18-.46-.82 0-1l1.28-.5c.83-.33 1.49-.99 1.82-1.82l.51-1.29Z" />
    </svg>
  ),
} satisfies Record<string, ReactElement>

type AiIconName = keyof typeof AI_ICONS

export type SheetIconName = FluentRibbonIconName | OfficeGlyphName | SheetGlyphName | AiIconName

/**
 * Where a glyph sits, which sets its size (packages/ui/ribbon-metrics.ts):
 * `big` on a large button (32px), `row` on Home's two-row Font / Alignment /
 * Number blocks (Fluent's 20px artboard, a 16-unit glyph drawn at 18px), `stack`
 * in a column of small captioned buttons and in menus (16px).
 */
export type IconSlot = 'big' | 'row' | 'stack'

const FLUENT_SIZE: Record<IconSlot, number> = { big: FL_BIG, row: FL_SMALL, stack: FL_STACK }

/**
 * A large button draws on the 32 grid with a 1px line: Fluent
 * only fills the 16 / 20 slots, and a 16-unit drawing is not blown up. These
 * names keep their small glyph in stacks, rows and menus and switch to their
 * 32-grid drawing (sheet-glyphs-big.tsx or the suite's office-glyphs) on a
 * large button.
 */
const BIG_TWIN: Partial<Record<SheetIconName, SheetGlyphName | OfficeGlyphName>> = {
  search: 'findSelectBig',
  autosum: 'autosumBig',
  filter: 'filterBig',
  screenshot: 'screenshotBig',
  // the suite's 32-grid drawings (@genoffice/ui/office-glyphs), shared with
  // Slides and PDF
  switchRowCol: 'switchRowCol',
  delete: 'delete32',
  resize: 'sizePropsBig',
  altText: 'altText',
  chartStacked: 'chartStackedBig',
}

/** the name actually drawn for `name` in `slot` */
export function resolveSheetIcon(name: SheetIconName, slot: IconSlot): SheetIconName {
  return (slot === 'big' && BIG_TWIN[name]) || name
}

const isFluent = (name: SheetIconName): name is FluentRibbonIconName => name in FLUENT_RIBBON_ICONS
// the sheet's own drawing of a name wins over the suite table's: Excel's
// Data ▸ Sort (a big button) is not the paragraph sort the table carries
const isOffice = (name: SheetIconName): name is OfficeGlyphName =>
  !(name in SHEET_GLYPHS) && name in OFFICE_GLYPHS
const isAi = (name: SheetIconName): name is AiIconName => name in AI_ICONS

/**
 * One ribbon glyph. `accent` is a colour button's bar (font, fill, line colour):
 * the colour the user picked, document data, painted as given. `small` marks
 * a letterform glyph (B, I, U, ab) drawn at text size beside the 18px glyphs,
 * as Word's are.
 */
export function SheetIcon({
  name,
  slot = 'stack',
  accent,
  small,
}: {
  readonly name: SheetIconName
  readonly slot?: IconSlot
  readonly accent?: string
  readonly small?: boolean
}): ReactElement {
  // a big twin is always a drawing: Switch Row/Column and Alt Text keep
  // their name on the 32 grid (the suite's drawing) but are Fluent below it
  const twin = slot === 'big' ? BIG_TWIN[name] : undefined
  if (twin) {
    const drawn: Glyph =
      twin in SHEET_GLYPHS
        ? SHEET_GLYPHS[twin as SheetGlyphName]
        : OFFICE_GLYPHS[twin as OfficeGlyphName]
    return <WordGlyph glyph={drawn} {...(accent ? { accent } : {})} {...(small ? { small } : {})} />
  }
  if (isFluent(name))
    return <FluentIcon table={FLUENT_RIBBON_ICONS} name={name} size={FLUENT_SIZE[slot]} />
  if (isAi(name)) return AI_ICONS[name]
  const glyph: Glyph = isOffice(name) ? OFFICE_GLYPHS[name] : SHEET_GLYPHS[name]
  return <WordGlyph glyph={glyph} {...(accent ? { accent } : {})} {...(small ? { small } : {})} />
}
