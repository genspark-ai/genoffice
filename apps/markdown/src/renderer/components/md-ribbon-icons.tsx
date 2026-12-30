/**
 * The Markdown ribbon's glyphs, in the suite's one icon language
 * (packages/ui/RIBBON-SPEC.md): Fluent UI System Icons where the meaning
 * matches, otherwise line art on Office's own grid drawn with the shared
 * WordGlyph renderer (16 units at 16px, 32 at 32px, one 1px line, badge +
 * knock, colours only from --wd-ico-*).
 *
 * A command that does what a Docs ribbon command does wears the very same
 * glyph: those come from the shared layer (@genoffice/ui/shared-glyphs),
 * Docs' drawings copied and held equal to Docs' source by a test. Office has no Markdown product, so the
 * glyphs below cover only what Markdown has and Docs does not (inline code,
 * the task list, the divider, the source view, the properties pane, the
 * image host and the note-linking commands), drawn the same way.
 */
import { FluentIcon, type FluentIconProps } from '@genoffice/ui/fluent-icon'
import { WordGlyph, type Glyph } from '@genoffice/ui/word-glyph'
import { FL_BIG, FL_STACK } from '@genoffice/ui/ribbon-metrics'
import { SharedGlyph } from '@genoffice/ui/shared-glyphs'
import { MD_FLUENT_ICONS, type MdFluentIconName } from './fluent-ribbon-icons'

export { FL_BIG, FL_STACK }

/** a Fluent glyph from Markdown's generated table (scripts/fluent-icons.mjs) */
export function MdFluentIcon(props: FluentIconProps<MdFluentIconName>) {
  return <FluentIcon table={MD_FLUENT_ICONS} {...props} />
}

/** the dog-eared page every page-based glyph shares, as on the Docs ribbon */
const PAGE = 'M6.5 2.5h13l6 6v21h-19z'
const PAGE_EAR = 'M19.5 2.5v6h6'

const MD_GLYPHS = {
  // ---- the format rows (16 units, drawn at 18px beside Docs' glyphs) ----

  // Inline code: the pair of angle brackets, in the text ink like B / I
  inlineCode: {
    box: 16,
    body: () => <path d="M5.5 3.5 1.5 8l4 4.5M10.5 3.5l4 4.5-4 4.5" />,
  },
  // Task list: Docs' bullet list with its blue marks drawn as check boxes,
  // the first one ticked; the lines are the list glyphs' own three
  taskList: {
    box: 16,
    body: () => (
      <>
        <rect className="wd-f-paper wd-s-blue" x="1.5" y="1.5" width="3" height="3" />
        <rect className="wd-f-paper wd-s-blue" x="1.5" y="6.5" width="3" height="3" />
        <rect className="wd-f-paper wd-s-blue" x="1.5" y="11.5" width="3" height="3" />
        <path className="wd-s-blue" d="M2.3 3 3 3.7 4.1 2.4" />
        <path d="M6.5 3h8M6.5 8h8M6.5 13h8" />
      </>
    ),
  },

  // ---- Insert (32 units on the big buttons) ----

  // Divider: a page with a blue rule across it between two text blocks, the
  // way Docs' Page Break draws its dashed break between two half pages
  divider: {
    box: 32,
    body: () => (
      <>
        <path className="wd-f-paper" d={PAGE} />
        <path d={PAGE_EAR} />
        <path d="M10.5 9.5h7M10.5 12.5h11M10.5 22.5h11M10.5 25.5h8" />
        <path className="wd-s-blue" d="M8.5 17.5h15" />
      </>
    ),
  },

  // ---- View ----

  // Source: the page with its markup showing, a blue "#" heading mark and
  // angle brackets round a line of text
  sourceView: {
    box: 32,
    body: () => (
      <>
        <path className="wd-f-paper" d={PAGE} />
        <path d={PAGE_EAR} />
        <path className="wd-s-blue" d="M11 10.5 10 15.5M13.5 10.5l-1 5M9.5 12h5M9 14h5" />
        <path d="M16.5 13h4M11.5 19.5l-2 2 2 2M20.5 19.5l2 2-2 2M14 21.5h4" />
      </>
    ),
  },
  // Properties: the front matter as it stands at the head of the file, the
  // "---" fences above and below and key: value rows between them, the keys
  // in blue. No frame, so it reads apart from the Outline's pane window
  // stacked above it.
  properties: {
    box: 16,
    body: () => (
      <>
        <path d="M1.5 1.5h3M6.5 1.5h3M11.5 1.5h3M1.5 14.5h3M6.5 14.5h3M11.5 14.5h3" />
        <path className="wd-s-blue" d="M1.5 5h3.5M1.5 8h3.5M1.5 11h3.5" />
        <path d="M6.5 4.5v1M6.5 7.5v1M6.5 10.5v1" />
        <path d="M8.5 5h6M8.5 8h4.5M8.5 11h6" />
      </>
    ),
  },

  // ---- Notes (16 units on the small stacks) ----

  // Backlinks: a note with an arrow coming back into it from the left
  backlinks: {
    box: 16,
    body: () => (
      <>
        <path className="wd-f-paper" d="M7.5 1.5h4l3 3v10h-7z" />
        <path d="M11.5 1.5v3h3" />
      </>
    ),
    knock: () => <path style={{ strokeWidth: 3 }} d="M1 9.5h7.5M6.3 7.2 8.6 9.5 6.3 11.8" />,
    badge: () => <path className="wd-s-blue" d="M1.5 9.5h6.5M5.8 7.2 8.1 9.5 5.8 11.8" />,
  },
  // Image host: a cloud the pictures go up to, the blue up-arrow as a badge
  // on its corner with the cloud knocked out round it (line only, no solid
  // shape, like every other glyph on the band)
  imageHost: {
    box: 16,
    body: () => (
      <path
        className="wd-f-paper"
        d="M4 12.5a2.5 2.5 0 0 1-.5-4.95A4 4 0 0 1 11.4 6.5a3 3 0 0 1 .6 6H4z"
      />
    ),
    knock: () => <path style={{ strokeWidth: 3 }} d="M12 15V9.5M9.8 11.7 12 9.5l2.2 2.2" />,
    badge: () => <path className="wd-s-blue" d="M12 15V9.5M9.8 11.7 12 9.5l2.2 2.2" />,
  },
  // Tags: the "#" a tag is written with
  tags: {
    box: 16,
    body: () => <path d="M6.5 1.5 5 14.5M11 1.5 9.5 14.5M1.5 5.5h13M1.5 10.5h13" />,
  },
  // Graph view: three notes joined, one of them in the accent blue
  graph: {
    box: 16,
    body: () => (
      <>
        <path d="M6.6 4.6 3.9 10.4M9.4 4.6l2.7 5.8M5 12.5h6" />
        <circle className="wd-f-blue wd-s-blue" cx="8" cy="3.5" r="2" />
        <circle className="wd-f-paper" cx="3" cy="12.5" r="2" />
        <circle className="wd-f-paper" cx="13" cy="12.5" r="2" />
      </>
    ),
  },
  // Copy link to block: a block of text with a chain link over its corner
  blockLink: {
    box: 16,
    body: () => (
      <>
        <rect className="wd-f-paper" x="1.5" y="1.5" width="10" height="9" />
        <path d="M3.5 4.5h6M3.5 7.5h4" />
      </>
    ),
    knock: () => (
      <g style={{ strokeWidth: 3 }}>
        <rect x="6.5" y="9.5" width="6" height="3" rx="1.5" />
        <rect x="9.5" y="11.5" width="6" height="3" rx="1.5" />
      </g>
    ),
    badge: () => (
      <g className="wd-s-blue">
        <rect x="6.5" y="9.5" width="6" height="3" rx="1.5" />
        <rect x="9.5" y="11.5" width="6" height="3" rx="1.5" />
      </g>
    ),
  },

  // ---- menu rows (16) ----

  // Open themes folder: a tabbed folder
  themesFolder: {
    box: 16,
    body: () => (
      <>
        <path className="wd-f-paper" d="M1.5 13.5v-11h4.5l1.5 2h7v9z" />
        <path d="M1.5 6.5h13" />
      </>
    ),
  },
} satisfies Record<string, Glyph>

export type MdGlyphName = keyof typeof MD_GLYPHS

/** one of Markdown's own glyphs (16 units at 16px, 32 at 32px) */
export function MdIcon({ name }: { name: MdGlyphName }) {
  return <WordGlyph glyph={MD_GLYPHS[name]} />
}

/**
 * A glyph that means exactly what a Docs ribbon glyph means: Docs' own
 * drawing from the shared layer (@genoffice/ui/shared-glyphs): Bold, Italic,
 * Strikethrough, Highlight, Bullets, Numbering, Table, Picture, Link,
 * Spelling, and Navigation Pane / Themes / Size for Outline, Document theme
 * and Paper size, which do the same job here.
 */
export const DocsIcon = SharedGlyph
