/**
 * The ribbon's numbers, shared by every editor so a band in Sheets or Slides
 * stands exactly as the Docs band does. Measured off Word for Mac 16 (window
 * frontmost, sRGB, 2x captures read back at 1x CSS px) when Docs took its
 * ribbon; the shell chrome around them (one flat near-white band, title bar
 * to status bar) is Docs' and holds for every app. See RIBBON-SPEC.md beside
 * this file.
 *
 * Where a number also lives in a stylesheet (CSS cannot import these), the
 * stylesheet carries the same value and the spec lists both places; the
 * cross-app metrics probe (packages/ui/scripts/ribbon-metrics-probe.mjs)
 * reads the rendered values back so a drift shows up.
 */

// ---- glyph sizes (Fluent artboards and Word's own line art) ----

/** Large buttons (Paste, Pictures, Styles Pane...): Word's 32px glyph. */
export const FL_BIG = 32
/**
 * The Font / Paragraph rows: Fluent's 20px artboard, whose ~15px of ink is
 * what Word for Mac paints in its 16pt slots (Fluent's own 16px artboard
 * paints only ~12px). Office on the web draws the same artboard there.
 */
export const FL_SMALL = 20
/** Vertical stacks of small captioned buttons (Cut / Copy, Find / Replace): 16px, as Word. */
export const FL_STACK = 16
/** Word's own line-art glyphs beside FL_SMALL on the same row: 16 units drawn at 18px. */
export const GLYPH_ROW = 18

// ---- the band ----

/** The command band's fixed height (never min-height: tabs must not resize it). */
export const RIBBON_BAND = 80
/** The compact density's band: one row of small glyphs, no captions. */
export const RIBBON_BAND_COMPACT = 45

// ---- large buttons ----

/** A large button's hover / pressed plate: the 32px glyph, no vertical padding. */
export const BIG_PLATE = 32
/** A large caption line: 12px text on a 13px line; two lines reserved (26px). */
export const BIG_CAPTION_LINE = 13
export const BIG_CAPTION_LINES = 2
export const CAPTION_FONT = 12

// ---- small buttons (the Font / Paragraph rows) ----

/**
 * A small icon button's plate in Word's two-row block: Word measures ~26 x 22;
 * ours is min 24 wide (3px side padding round an 18-20px glyph) x 22.
 */
export const SMALL_PLATE_MIN_WIDTH = 24
export const SMALL_PLATE_HEIGHT = 22
/** The font-name and size combos on the Font row (Word: ~100 / ~52 with their ⌄). */
export const FONT_NAME_FIELD = 84
export const FONT_SIZE_FIELD = 36
/** The gap between the two rows: 22px rows stand ~31px centre to centre. */
export const SMALL_ROW_GAP = 9
/** Hover / pressed plate corner radius on every ribbon control. */
export const PLATE_RADIUS = 5
/** Word's ⌄: 6 x 4px drawn with a ~1.5px line, darker than the glyph ink. */
export const CARET_WIDTH = 6
export const CARET_HEIGHT = 4

// ---- rulers (Docs today; any app with a page ruler takes the same bar) ----

/**
 * Word for Mac's horizontal ruler bar, CSS px before zoom: a 15px scale band,
 * a 1px hairline and a 6px strip below it, where the left-indent box and the
 * default tab marks hang under the band's edge.
 */
export const RULER_BAR_UNIT = 22

// ---- the inline style gallery (Home ▸ Styles) ----

/** A style card and the gap after it. */
export const STYLE_CARD = 80
/** The frame around the cards: its ⌄, padding and border. */
export const STYLE_FRAME = 44
/** The gap between the gallery and the Styles pane button. */
export const STRIP_GAP = 4
/** Word shows its Styles button rather than a card or two. */
export const MIN_CARDS = 3
/** Word for Mac shows ten cards in a 2000px window and gives them up one by one. */
export const MAX_CARDS = 10

// ---- status bar ----

/** Word for Mac's status bar: a 27px bar under a 1px hairline (28px box), 12px text. */
export const STATUS_BAR = 28
export const STATUS_FONT = 12
