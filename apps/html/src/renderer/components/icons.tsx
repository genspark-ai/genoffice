/**
 * The HTML app's ribbon, element-toolbar and status-bar glyphs, in the suite's
 * one icon language (packages/ui RIBBON-SPEC.md):
 *  - Fluent UI System Icons where the meaning matches (fluent-ribbon-icons.ts,
 *    generated from scripts/fluent-icons.mjs), through the shared FluentIcon;
 *  - the suite's shared hand-drawn glyphs for meanings Docs also carries
 *    (@genoffice/ui/shared-glyphs: Table, Pictures, Web Layout, Split,
 *    bullets, alignment...), so both apps draw the same glyph;
 *  - and, for what only HTML has, its own glyphs drawn the same way below:
 *    16- or 32-unit boxes, one 1px line, paper fills, colours only from the
 *    --wd-ico-* tokens, badges with a knocked-out clearance.
 */
import type { ReactNode } from 'react'
import { FluentIcon, type FluentIconProps } from '@genoffice/ui/fluent-icon'
import { WordGlyph, type Glyph as GlyphSpec } from '@genoffice/ui/word-glyph'
import { SHARED_GLYPHS, SharedGlyph, type SharedGlyphName } from '@genoffice/ui/shared-glyphs'
import { FLUENT_RIBBON_ICONS, type FluentRibbonIconName } from './fluent-ribbon-icons'

export { RibbonCaret } from '@genoffice/ui/shared-glyphs'
export { IconRedo, IconSave, IconUndo } from '@genoffice/ui/chrome-icons'
export { FL_BIG, FL_SMALL, FL_STACK } from '@genoffice/ui/ribbon-metrics'

/** a Fluent glyph from HTML's generated table */
export function Fl(p: FluentIconProps<FluentRibbonIconName>) {
  return <FluentIcon table={FLUENT_RIBBON_ICONS} {...p} />
}

/** text lines a step lighter than outlines, as on Docs' View glyphs */
const GREY = { opacity: 0.55 }

const HTML_GLYPHS = {
  // ---- big buttons (32) ----
  // Insert ▸ Heading: a blue H (Word's heading blue) leading grey text lines
  heading: {
    box: 32,
    body: () => (
      <>
        <path className="wd-s-blue" style={{ strokeWidth: 1.5 }} d="M5 5v13M15 5v13M5 11.5h10" />
        <path style={GREY} d="M19.5 8.5h8M19.5 14.5h8M4.5 22.5h23M4.5 27.5h16" />
      </>
    ),
  },
  // Insert ▸ Paragraph: a pilcrow, its bowl in Word's pale blue wash
  paragraph: {
    box: 32,
    body: () => (
      <>
        <path className="wd-f-blue-soft wd-s-blue" d="M15.5 4.5h-5a6 6 0 0 0 0 12h5z" />
        <path d="M15.5 4.5v23M21.5 4.5v23M15.5 4.5h11" />
      </>
    ),
  },
  // Insert ▸ More: two blocks of the page, a green plus on the lower right;
  // the lower block stops short of the plus
  insertMore: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-paper" x="3.5" y="4.5" width="21" height="8" />
        <rect className="wd-f-paper" x="3.5" y="16.5" width="21" height="8" />
        <path style={GREY} d="M7.5 8.5h13M7.5 20.5h9" />
      </>
    ),
    knock: () => <path style={{ strokeWidth: 5 }} d="M25.5 20.5v9M21 25h9" />,
    badge: () => (
      <path className="wd-s-green" style={{ strokeWidth: 2 }} d="M25.5 20.5v9M21 25h9" />
    ),
  },
  // View ▸ Source: Split's window with a blue </> on its page
  viewSource: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-paper" x="2.5" y="6.5" width="27" height="21" />
        <rect
          className="wd-f-shade"
          style={{ stroke: 'none' }}
          x="3"
          y="7"
          width="26"
          height="3.5"
        />
        <path d="M2.5 10.5h27" />
        <path
          className="wd-s-blue"
          d="M11.5 14.5 7.5 19l4 4.5M20.5 14.5l4 4.5-4 4.5M17.5 13.5l-3 11"
        />
      </>
    ),
  },
  // Present: a screen on its stand, a blue play mark on it
  present: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-paper" x="2.5" y="4.5" width="27" height="18" />
        <path d="M16 22.5v4M10.5 27.5h11" />
        <path className="wd-f-blue wd-s-blue" d="M13.5 9.5v8l6.5-4z" />
      </>
    ),
  },

  // ---- menu rows (16) ----
  // Present ▸ Full Screen: the Present button's own screen-and-play glyph on
  // the 16 grid (the menu item runs the same function as the button)
  presentSmall: {
    box: 16,
    body: () => (
      <>
        <rect className="wd-f-paper" x="1.5" y="2.5" width="13" height="9" />
        <path d="M8 11.5v2M5.5 13.5h5" />
        <path className="wd-f-blue wd-s-blue" d="M6.5 5v4.5L10 7.25z" />
      </>
    ),
  },
  // a pill with its label line
  insertButton: {
    box: 16,
    body: () => (
      <>
        <rect className="wd-f-paper" x="1.5" y="4.5" width="13" height="7" rx="3.5" />
        <path className="wd-s-blue" d="M5.5 8h5" />
      </>
    ),
  },
  // a block with a heading bar and a body line
  insertSection: {
    box: 16,
    body: () => (
      <>
        <rect className="wd-f-paper" x="1.5" y="1.5" width="13" height="13" />
        <path d="M1.5 5.5h13" />
        <path style={GREY} d="M4 8.5h8M4 11h5" />
      </>
    ),
  },
  // a rule between two text lines
  insertDivider: {
    box: 16,
    body: () => (
      <>
        <path style={GREY} d="M3.5 3.5h9M3.5 12.5h9" />
        <path className="wd-s-blue" d="M1.5 8h13" />
      </>
    ),
  },
  // the page skeleton: a page, its blue header bar and body lines
  insertSkeleton: {
    box: 16,
    body: () => (
      <>
        <path className="wd-f-paper" d="M3.5 1.5h7l3 3v10h-10z" />
        <path d="M10.5 1.5v3h3" />
        <path className="wd-s-blue" d="M5.5 5.5h3" />
        <path style={GREY} d="M5.5 8.5h6M5.5 11h6" />
      </>
    ),
  },
  // Remove Background: a dashed frame round a blue figure
  removeBackground: {
    box: 16,
    body: () => (
      <>
        <rect style={{ strokeDasharray: '1.5 1.5' }} x="1.5" y="2.5" width="13" height="11" />
        <circle className="wd-f-blue-soft wd-s-blue" cx="8" cy="6.5" r="1.8" />
        <path className="wd-s-blue" d="M4.5 13.5c.5-2.5 2-3.8 3.5-3.8s3 1.3 3.5 3.8" />
      </>
    ),
  },
} satisfies Record<string, GlyphSpec>

export type HtmlGlyphName = keyof typeof HTML_GLYPHS

/** one ribbon glyph: the suite's shared hand-drawn set first, then HTML's own */
export function Glyph({ name }: { name: HtmlGlyphName | SharedGlyphName }) {
  if (name in SHARED_GLYPHS) return <SharedGlyph name={name as SharedGlyphName} />
  return <WordGlyph glyph={HTML_GLYPHS[name as HtmlGlyphName]} />
}

/**
 * The Genspark AI menu rows' glyphs: Docs' AI menu art (24-unit artboards,
 * 1.5 line, drawn at 16px; apps/docs ribbon-ai-group.tsx), so the same AI
 * action looks the same in both menus. Restyle and Theme are HTML's actions,
 * drawn on the same artboard.
 */
function AiGlyph({ children }: { children: ReactNode }) {
  return (
    <svg
      className="rb-ai-glyph"
      viewBox="0 0 24 24"
      width="16"
      height="16"
      fill="none"
      stroke="currentColor"
      strokeWidth="1.5"
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden
    >
      {children}
    </svg>
  )
}

const SPARKLE =
  'M17 14L17.2579 14.697C17.5961 15.611 17.7652 16.068 18.0986 16.4014C18.432 16.7348 18.889 16.9039 19.803 17.2421L20.5 17.5L19.803 17.7579C18.889 18.0961 18.432 18.2652 18.0986 18.5986C17.7652 18.932 17.5961 19.389 17.2579 20.303L17 21L16.7421 20.303C16.4039 19.389 16.2348 18.932 15.9014 18.5986C15.568 18.2652 15.111 18.0961 14.197 17.7579L13.5 17.5L14.197 17.2421C15.111 16.9039 15.568 16.7348 15.9014 16.4014C16.2348 16.068 16.4039 15.611 16.7421 14.697L17 14Z'

/** AI Summarize: Docs' glyph, a page of lines with the sparkle */
export function IconAiSummarize() {
  return (
    <AiGlyph>
      <path d="M13.88 21H12H6A1.5 1.5 0 0 1 4.5 19.5V4.5A1.5 1.5 0 0 1 6 3H18A1.5 1.5 0 0 1 19.5 4.5V9V12V13" />
      <path d="M8.00001 7H16" />
      <path d="M8.00007 10.2032H14.0001" />
      <path d="M8.00007 13.4062H12.0001" />
      <path d={SPARKLE} />
    </AiGlyph>
  )
}

/** Restyle: a wand with its sparkle (Docs' Polish pen family) */
export function IconAiRestyle() {
  return (
    <AiGlyph>
      <path d="M4 20 14 10" />
      <path d="M12.5 8.5 15.5 11.5" />
      <path d={SPARKLE} transform="translate(2 -12.5)" />
    </AiGlyph>
  )
}

/** the chevron of a menu row that flies out */
export function IconSubmenu() {
  return (
    <svg
      className="chart-menu-arrow rb-menu-arrow"
      viewBox="0 0 24 24"
      width="11"
      height="11"
      fill="none"
      stroke="currentColor"
      strokeWidth="2.6"
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden
    >
      <path d="M9 5.5 15.5 12 9 18.5" />
    </svg>
  )
}

/** Theme: a palette with four colour wells */
export function IconAiTheme() {
  return (
    <AiGlyph>
      <path d="M12 20.5a8.5 8.5 0 1 1 8.5-8.5c0 4-3 4.2-4.7 4.2-1.3 0-2.1.8-2.1 2.1 0 1.2-.8 2.2-1.7 2.2Z" />
      <circle cx="13.4" cy="7.4" r="1.1" fill="currentColor" stroke="none" />
      <circle cx="17" cy="10.4" r="1.1" fill="currentColor" stroke="none" />
      <circle cx="8.8" cy="8.4" r="1.1" fill="currentColor" stroke="none" />
      <circle cx="7" cy="12.8" r="1.1" fill="currentColor" stroke="none" />
    </AiGlyph>
  )
}
