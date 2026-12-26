import type { CSSProperties, ReactNode } from 'react'
import type { Glyph } from '@genoffice/ui/word-glyph'

/**
 * Mailings tab glyphs (see word-icons.tsx for the grid and colour classes).
 * Word's layout for each button, drawn from GenOffice's own parts: Insert's
 * dog-eared page, one recipient table, plain text lines. A mark laid over a
 * corner is a `badge`: the page or table keeps its full size, and the badge's
 * `knock` (its own shape, grown by the clearance) stops the outline short of it.
 */

/** Insert's dog-eared page, shared so every page glyph lines up across the ribbon */
const PAGE = 'M6.5 2.5h13l6 6v21h-19z'
const FOLD = 'M19.5 2.5v6h6'
/** text lines are drawn a step lighter than outlines */
const GREY: CSSProperties = { opacity: 0.55 }
const NO_STROKE: CSSProperties = { stroke: 'none' }
/** knock = the badge's own shape stroked this wide: 2 units of clearance at 32px, 1 at 16px */
const KNOCK: CSSProperties = { strokeWidth: 5 }
const KNOCK_16: CSSProperties = { strokeWidth: 3 }

function Page({ shift = 0, children }: { shift?: number; children?: ReactNode }) {
  return (
    <g transform={shift ? `translate(${shift} ${shift})` : undefined}>
      <path className="wd-f-paper" d={PAGE} />
      <path d={FOLD} />
      {children}
    </g>
  )
}

/** a second sheet behind the page: only its left and top edges show */
const backSheet = <path d="M4.5 27.5v-26h13" />

/** our envelope: a blue-ringed body with a soft-blue flap, over the lower right */
const bigEnvelope = (
  <>
    <rect className="wd-s-blue" x="14.5" y="18.5" width="16" height="11" />
    <path className="wd-f-blue-soft wd-s-blue" d="M14.5 18.5h16l-8 6z" />
  </>
)
const envelopeKnock = <rect x="14.5" y="18.5" width="16" height="11" style={KNOCK} />

/** the recipient table: a whole frame with a shaded header row */
function Table({ children }: { children?: ReactNode }) {
  return (
    <>
      <rect className="wd-f-paper" x="2.5" y="2.5" width="25" height="24" />
      <rect className="wd-f-shade" x="2.5" y="2.5" width="25" height="4" style={NO_STROKE} />
      {children}
      <path d="M2.5 2.5h25v24h-25zM2.5 6.5h25" />
    </>
  )
}

/** the table's records as plain, evenly spaced lines */
const records = <path style={GREY} d="M5.5 10.5h19M5.5 14.5h19M5.5 18.5h19M5.5 22.5h19" />

/** our person: a round head over a flat-based shoulder block, outline only */
const person = (cx: number, top: number, cls?: string) => (
  <g className={cls}>
    <path d={`M${cx - 4.5} ${top + 12}v-2a4.5 4 0 0 1 9 0v2z`} />
    <circle cx={cx} cy={top + 2.5} r="2.5" />
  </g>
)
/** the person's silhouette for the knock (no classes: the mask reads plain black) */
const personKnock = (cx: number, top: number) => (
  <>
    <path d={`M${cx - 4.5} ${top + 12}v-2a4.5 4 0 0 1 9 0v2z`} style={KNOCK} />
    <circle cx={cx} cy={top + 2.5} r="2.5" style={KNOCK} />
  </>
)

/** Finish's stack, kept to 28 units tall: a back sheet two units up and left of a front page */
const STACK_BACK = 'M5.5 26.5v-24h12'
const STACK_PAGE = 'M8.5 4.5h12l6 6v19h-18z'
const STACK_FOLD = 'M20.5 4.5v6h6'

const QUESTION = 'M19.5 16a3.75 3.75 0 0 1 7.5 0c0 2.3-3.75 2.8-3.75 5.5v.6'
const REFRESH =
  'M19 23.5a5 5 0 0 1 9.33-2.5M24.95 20.1l3.38.9.9-3.38M29 23.5a5 5 0 0 1-9.33 2.5M23.05 26.9l-3.38-.9-.9 3.38'
const FUNNEL = 'M17.5 17.5l5 6.5v6l3-1.5V24l5-6.5'
const PENCIL = 'M0 0l5.5-2.5h20v5h-20z'
const PENCIL_AT = 'translate(11 30) rotate(-45)'
const FINISH_ARROW = 'M1.5 23.5h15M12.5 19.5l4 4-4 4'

export const MAILINGS_GLYPHS = {
  // ---- Create ----
  mailEnvelopes: {
    box: 32,
    // a plain envelope with its V flap
    body: () => (
      <>
        <rect className="wd-f-paper" x="2.5" y="5.5" width="27" height="19" />
        <path d="M2.5 5.5l13.5 10 13.5-10" />
      </>
    ),
  },
  mailLabels: {
    box: 32,
    // the page holding address labels, a big envelope over its lower right
    body: () => (
      <>
        <Page>
          <rect x="9.5" y="10.5" width="13" height="6" rx="1" />
          <path style={GREY} d="M11.5 12.5h9M11.5 14.5h6" />
          <rect x="9.5" y="19.5" width="13" height="6" rx="1" />
          <path style={GREY} d="M11.5 21.5h3M11.5 23.5h3" />
        </Page>
      </>
    ),
    knock: () => envelopeKnock,
    badge: () => bigEnvelope,
  },

  // ---- Start Mail Merge ----
  mailStartMerge: {
    box: 32,
    // two stacked sheets, a big envelope over the front one's lower right
    body: () => (
      <>
        {backSheet}
        <Page shift={1} />
      </>
    ),
    // dropped one unit so its base lines up with the shifted page's bottom
    knock: () => <g transform="translate(0 1)">{envelopeKnock}</g>,
    badge: () => <g transform="translate(0 1)">{bigEnvelope}</g>,
  },
  mailSelectRecipients: {
    box: 32,
    // the recipient table, two people standing at its lower right corner
    body: () => <Table>{records}</Table>,
    knock: () => (
      <>
        {personKnock(26, 15)}
        {personKnock(19.5, 18.5)}
      </>
    ),
    badge: () => (
      <>
        {person(26, 15)}
        {person(19.5, 18.5, 'wd-s-blue')}
      </>
    ),
  },
  mailEditRecipients: {
    box: 32,
    // the recipient grid, a long pencil laid across its lower right
    body: () => (
      <>
        <Table>
          <path style={GREY} d="M2.5 13.5h25M2.5 20h25M10.5 6.5v20M19 6.5v20" />
        </Table>
      </>
    ),
    knock: () => <path transform={PENCIL_AT} d={PENCIL} style={KNOCK} />,
    badge: () => (
      <g className="wd-s-blue" transform={PENCIL_AT}>
        <path className="wd-f-blue-soft" d="M5.5 -2.5h20v5h-20z" />
        <path d="M5.5 -2.5L0 0l5.5 2.5z" />
        <path className="wd-f-blue-mark" d="M1.6 -0.7L0 0l1.6 0.7z" />
        <path d="M22 -2.5v5" />
      </g>
    ),
  },
  mailFilterRecipients: {
    box: 32,
    // the recipient table, a funnel standing over its lower right corner
    body: () => <Table>{records}</Table>,
    knock: () => (
      <>
        <path d={FUNNEL} style={KNOCK} />
        <ellipse cx="24" cy="17.5" rx="6.5" ry="1.5" style={KNOCK} />
      </>
    ),
    badge: () => (
      <>
        <path d={FUNNEL} />
        <ellipse cx="24" cy="17.5" rx="6.5" ry="1.5" />
      </>
    ),
  },

  // ---- Write & Insert Fields ----
  mailInsertField: {
    box: 32,
    // the page holding a 2 x 3 grid of blue merge fields
    body: () => (
      <Page>
        <path
          className="wd-s-blue"
          d="M10.5 11.5h4a1 1 0 0 1 1 1v2a1 1 0 0 1-1 1h-4a1 1 0 0 1-1-1v-2a1 1 0 0 1 1-1zM17.5 11.5h4a1 1 0 0 1 1 1v2a1 1 0 0 1-1 1h-4a1 1 0 0 1-1-1v-2a1 1 0 0 1 1-1zM10.5 17.5h4a1 1 0 0 1 1 1v2a1 1 0 0 1-1 1h-4a1 1 0 0 1-1-1v-2a1 1 0 0 1 1-1zM17.5 17.5h4a1 1 0 0 1 1 1v2a1 1 0 0 1-1 1h-4a1 1 0 0 1-1-1v-2a1 1 0 0 1 1-1zM10.5 23.5h4a1 1 0 0 1 1 1v2a1 1 0 0 1-1 1h-4a1 1 0 0 1-1-1v-2a1 1 0 0 1 1-1zM17.5 23.5h4a1 1 0 0 1 1 1v2a1 1 0 0 1-1 1h-4a1 1 0 0 1-1-1v-2a1 1 0 0 1 1-1z"
        />
      </Page>
    ),
  },
  mailRules: {
    box: 32,
    // the page, a big blue question mark over its right edge
    body: () => <Page />,
    // the dot's clearance ends above the bottom edge, so that line stays whole
    knock: () => (
      <>
        <path d={QUESTION} fill="none" style={{ strokeWidth: 5.75 }} />
        <circle cx="23.25" cy="25.25" r="1.15" style={KNOCK} />
      </>
    ),
    badge: () => (
      <>
        <path className="wd-s-blue" style={{ strokeWidth: 1.75 }} d={QUESTION} />
        <circle className="wd-f-blue-mark" cx="23.25" cy="25.25" r="1.15" style={NO_STROKE} />
      </>
    ),
  },
  mailUpdateLabels: {
    box: 32,
    // the page, green refresh arrows over its lower right
    body: () => <Page />,
    knock: () => <path d={REFRESH} fill="none" style={{ strokeWidth: 5.5 }} />,
    // two arcs with 3.5-unit arrowheads, so the heads still read at 1x
    badge: () => <path className="wd-s-green" style={{ strokeWidth: 1.5 }} d={REFRESH} />,
  },

  // ---- Preview Results ----
  mailPreview: {
    box: 32,
    // red « » above a clean, thin ABC
    body: () => (
      <>
        <path
          className="wd-s-red"
          d="M8 5.5 5.5 8 8 10.5M11 5.5 8.5 8l2.5 2.5M21 5.5 23.5 8 21 10.5M24 5.5 26.5 8 24 10.5"
        />
        <path d="M5.5 25.5l3-10 3 10M6.6 22h3.8" />
        <path d="M14 15.5v10h2.8a2.5 2.5 0 0 0 0-5H14h2.4a2.5 2.5 0 0 0 0-5z" />
        <path d="M26.5 17a3.5 5 0 1 0 0 7" />
      </>
    ),
  },
  mailFirst: {
    box: 16,
    body: () => <path className="wd-s-blue" d="M1.5 1.5v13M14.5 1.5v13L4.5 8z" />,
  },
  mailPrev: {
    box: 16,
    body: () => <path className="wd-s-blue" d="M12.5 1.5v13L2.5 8z" />,
  },
  mailNext: {
    box: 16,
    body: () => <path className="wd-s-blue" d="M3.5 1.5v13l10-6.5z" />,
  },
  mailLast: {
    box: 16,
    body: () => <path className="wd-s-blue" d="M1.5 1.5v13l10-6.5zM14.5 1.5v13" />,
  },
  mailFindRecipient: {
    box: 16,
    // a small recipient table, a blue magnifier over its lower right
    body: () => (
      <>
        <rect className="wd-f-paper" x="1.5" y="1.5" width="12" height="12" />
        <rect className="wd-f-shade" x="1.5" y="1.5" width="12" height="2.5" style={NO_STROKE} />
        <path style={GREY} d="M4.5 4v9.5M1.5 7.5h12M1.5 10.5h12" />
        <path d="M1.5 1.5h12v12h-12zM1.5 4h12" />
      </>
    ),
    // the whole lens and handle are cleared: no table line shows through the glass
    knock: () => (
      <>
        <circle cx="10" cy="10" r="3" style={KNOCK_16} />
        <path d="M12.2 12.2l2.3 2.3" style={KNOCK_16} />
      </>
    ),
    badge: () => (
      <path className="wd-s-blue" d="M13 10a3 3 0 1 1-6 0 3 3 0 0 1 6 0zM12.2 12.2l2.3 2.3" />
    ),
  },

  // ---- Merge range ----
  mailRange: {
    box: 16,
    body: () => <path className="wd-f-blue-soft wd-s-blue" d="M1.5 2.5h13l-5 6v4.5l-3 1.5v-6z" />,
  },

  // ---- Finish ----
  mailFinishMerge: {
    box: 32,
    // two stacked sheets, a blue arrow running in from the left into the front one
    body: () => (
      <>
        <path d={STACK_BACK} />
        <path className="wd-f-paper" d={STACK_PAGE} />
        <path d={STACK_FOLD} />
      </>
    ),
    knock: () => <path d={FINISH_ARROW} fill="none" style={KNOCK} />,
    badge: () => <path className="wd-s-blue" d={FINISH_ARROW} />,
  },
} satisfies Record<string, Glyph>
