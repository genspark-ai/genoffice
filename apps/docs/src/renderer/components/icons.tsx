/** Small monochrome SVG icons approximating Word's ribbon glyphs. */

import type { ReactNode } from 'react'

interface IconProps {
  size?: number
  /** painted stroke px override (see pinnedStroke); the status bar passes the
   *  1.17px chrome-icon line */
  paint?: number
}

/** Constant painted stroke instead of proportional scaling: ~1.5px lines on
 *  20px+ glyphs, ~1.25px on the 13-19px ones, ~1.1px below (a proportional
 *  1-unit stroke would paint 1.75px at 28px and hairlines at small sizes).
 *  stroke-width is in 16-canvas units: units = painted-px × 16 / rendered-px.
 *  `paint` overrides the painted px: diagonal-heavy letterform icons pass 1.4
 *  as optical compensation — a slanted stroke's anti-aliasing spreads its ink
 *  over a wider footprint, so at an equal nominal width it reads a touch
 *  fatter than the axis-aligned line icons (pixel-measured on the ribbon). */
function pinnedStroke(size: number, paint?: number): number {
  const painted = paint ?? (size >= 20 ? 1.5 : size >= 13 ? 1.25 : 1.1)
  return (painted * 16) / size
}

function Svg({ size = 20, paint, children }: IconProps & { paint?: number; children: ReactNode }) {
  return (
    <svg
      width={size}
      height={size}
      viewBox="0 0 16 16"
      fill="none"
      stroke="currentColor"
      strokeWidth={pinnedStroke(size, paint)}
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden
    >
      {children}
    </svg>
  )
}

export function IconBullets(props: IconProps) {
  return (
    <Svg {...props}>
      {/* rows on the lines family's ink band (y 3.44 → 12.98) */}
      <circle cx="3.66" cy="3.44" r="0.85" fill="currentColor" stroke="none" />
      <circle cx="3.66" cy="8.21" r="0.85" fill="currentColor" stroke="none" />
      <circle cx="3.66" cy="12.98" r="0.85" fill="currentColor" stroke="none" />
      <path d="M 6.42 3.44 h 6.56 M 6.42 8.21 h 6.56 M 6.42 12.98 h 6.56" />
    </Svg>
  )
}

/* small bold numerals centred on the bullets' dot column, nudged inside the
   band so their cap height doesn't overshoot the line rows */
// The font's bold stem paints ~0.55 units; a 0.7 outline brings the numerals
// up to the ribbon's one line weight (same as the list rules beside them).
const NUMERAL = {
  fontSize: 4.4,
  fontWeight: 700,
  fill: 'currentColor',
  stroke: 'currentColor',
  strokeWidth: 0.7,
  strokeLinejoin: 'round',
  textAnchor: 'middle',
  fontFamily: '-apple-system, "Segoe UI", sans-serif',
} as const

export function IconNumbered(props: IconProps) {
  return (
    <Svg {...props}>
      <text x="3.66" y="5.65" {...NUMERAL}>
        1
      </text>
      <text x="3.66" y="9.96" {...NUMERAL}>
        2
      </text>
      <text x="3.66" y="14.27" {...NUMERAL}>
        3
      </text>
      <path d="M 6.42 3.44 h 6.56 M 6.42 8.21 h 6.56 M 6.42 12.98 h 6.56" />
    </Svg>
  )
}

export function IconMultilevel(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="2.61" y="2.72" width="1.44" height="1.44" fill="currentColor" stroke="none" />
      <path d="M 5.69 3.44 h 7.29" />
      <rect x="4.54" y="7.49" width="1.44" height="1.44" fill="currentColor" stroke="none" />
      <path d="M 7.62 8.21 h 5.36" />
      <rect x="6.46" y="12.26" width="1.44" height="1.44" fill="currentColor" stroke="none" />
      <path d="M 9.54 12.98 h 3.44" />
    </Svg>
  )
}

export function IconIndentDec(props: IconProps) {
  return (
    <Svg {...props}>
      {/* same four-row rhythm as the alignment icons beside it */}
      <path d="M 3.02 3.44 h 9.96 M 8 6.62 h 4.98 M 8 9.8 h 4.98 M 3.02 12.98 h 9.96" />
      <path d="M 5.4 6.62 3.4 8.21 5.4 9.8" />
    </Svg>
  )
}

export function IconIndentInc(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 3.02 3.44 h 9.96 M 8 6.62 h 4.98 M 8 9.8 h 4.98 M 3.02 12.98 h 9.96" />
      <path d="M 3.4 6.62 5.4 8.21 3.4 9.8" />
    </Svg>
  )
}

/* the whole "lines" family (align/indent/spacing/lists) shares the ink band
   y 3.44→12.98 so the row reads as one height */
export function IconAlignLeft(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 3.02 3.44 h 9.96 M 3.02 6.62 h 6.64 M 3.02 9.8 h 9.96 M 3.02 12.98 h 6.64" />
    </Svg>
  )
}

export function IconAlignCenter(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 3.02 3.44 h 9.96 M 4.68 6.62 h 6.64 M 3.02 9.8 h 9.96 M 4.68 12.98 h 6.64" />
    </Svg>
  )
}

export function IconAlignRight(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 3.02 3.44 h 9.96 M 6.34 6.62 h 6.64 M 3.02 9.8 h 9.96 M 6.34 12.98 h 6.64" />
    </Svg>
  )
}

export function IconAlignJustify(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 3.02 3.44 h 9.96 M 3.02 6.62 h 9.96 M 3.02 9.8 h 9.96 M 3.02 12.98 h 9.96" />
    </Svg>
  )
}

export function IconDirLtr(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 3.02 3.85 h 9.96 M 3.02 6.34 h 6.64 M 3.02 11.32 h 7.1" />
      <path d="M 10.2 9.6 12.6 11.32 10.2 13.04" />
    </Svg>
  )
}

export function IconDirRtl(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 3.02 3.85 h 9.96 M 6.34 6.34 h 6.64 M 5.88 11.32 h 7.1" />
      <path d="M 5.8 9.6 3.4 11.32 5.8 13.04" />
    </Svg>
  )
}

export function IconLineSpacing(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 8 3.44 h 4.92 M 8 6.62 h 4.92 M 8 9.8 h 4.92 M 8 12.98 h 4.92" />
      <path d="M 4.31 3.75 v 8.9 M 2.92 5.39 l 1.39 -1.64 1.39 1.64 M 2.92 11.01 l 1.39 1.64 1.39 -1.64" />
    </Svg>
  )
}

export function IconClearFormat(props: IconProps) {
  return (
    <Svg {...props} paint={1.4}>
      {/* the shared letter A with a wiped-off stroke at its top left */}
      <LetterA dx={-0.45} />
      <path d="M 2.45 5.9 l 1.2 -1.2" />
      {/* compact diagonal eraser at the lower right, outline only, band facing the A;
          monochrome per the toolbar's uniform-ink rule. Kept high enough that its
          rotated corner doesn't sink the icon below the shared A baseline band */}
      <g transform="rotate(45 11.55 11.05)">
        <rect x="8.95" y="9.15" width="5.2" height="3.8" rx="0.55" />
        <path d="M 10.5 9.15 v 3.8" />
      </g>
    </Svg>
  )
}

/* THE letter A — one canonical path shared by grow/shrink font, clear
   formatting, change case and font color, so every A in the ribbon is
   literally the same glyph (apex y4 → baseline y12.5, cap ≈ the 15px letter
   glyphs' cap height). dx slides it horizontally to make room for the
   companion element (arrow, eraser, lowercase a, …). */
function LetterA({ dx = 0 }: { dx?: number }) {
  return <path d={`M${2.43 + dx} 12.5 ${5.67 + dx} 4l3.25 8.5M${3.55 + dx} 9.56h4.24`} />
}

/** phonetic guide: the shared A with a reading set above it */
export function IconPhoneticGuide(props: IconProps) {
  return (
    <Svg {...props} paint={1.4}>
      <path d="M2.6 13.4 5.67 6.2l3.07 7.2M3.7 11.1h3.94" />
      <path d="M3.3 3.2h4.74" />
      <path d="M10.9 13.4V6.2M10.9 9.2h2.6M13.5 6.2v7.2" />
    </Svg>
  )
}

/** character border: the shared A in a box */
export function IconCharBorder(props: IconProps) {
  return (
    <Svg {...props} paint={1.4}>
      {/* frame on the lines family's footprint (~11 units incl. stroke) */}
      <rect x="3" y="3" width="10" height="10" rx="1" />
      <path d="M5.6 11 8 5l2.4 6M6.45 9.05h3.1" />
    </Svg>
  )
}

/** text effects: the shared A in outline with a glint */
export function IconTextEffects(props: IconProps) {
  return (
    <Svg {...props} paint={1.4}>
      <path d="M2.2 13 6.4 3.2 10.6 13M3.75 9.6h5.3" />
      <path d="M12.6 3v3M11.1 4.5h3M12.6 9.4v2.2M11.5 10.5h2.2" />
    </Svg>
  )
}

/** character shading: the shared A on a tinted ground */
export function IconCharShading(props: IconProps) {
  return (
    <Svg {...props} paint={1.4}>
      <rect
        x="2.5"
        y="2.5"
        width="11"
        height="11"
        rx="1"
        fill="currentColor"
        fillOpacity="0.18"
        stroke="none"
      />
      <path d="M5.25 11.4 8 4.6l2.75 6.8M6.2 9.05h3.6" />
    </Svg>
  )
}

/** enclose characters: the shared A in a ring */
export function IconEncloseChars(props: IconProps) {
  return (
    <Svg {...props} paint={1.4}>
      <circle cx="8" cy="8" r="5.35" />
      <path d="M5.9 10.75 8 5.35l2.1 5.4M6.65 8.95h2.7" />
    </Svg>
  )
}

/** Asian layout: a line of text turned to run down the page */
export function IconAsianLayout(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 3.02 3.44 h 6.2 M 3.02 6.62 h 6.2 M 3.02 9.8 h 6.2 M 3.02 12.98 h 6.2" />
      <path d="M 12.2 3.44 v 9.54 M 10.6 11.38 l 1.6 1.6 1.6 -1.6" />
    </Svg>
  )
}

/** distributed: full lines held between two margins */
export function IconAlignDistributed(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 2.75 3.44 v 9.54 M 13.25 3.44 v 9.54" />
      <path d="M 5 4.85 h 6 M 5 8.21 h 6 M 5 11.57 h 6" />
    </Svg>
  )
}

/** icons: a few simple pictograms side by side */
export function IconIconSet(props: IconProps) {
  return (
    <Svg {...props}>
      <circle cx="4.87" cy="5.06" r="2.12" />
      <rect x="8.92" y="3.03" width="4.14" height="4.14" rx="1" />
      <path d="M 2.85 12.78 4.96 9.1 7.08 12.78 z" />
      <circle cx="11.04" cy="10.94" r="1.93" />
    </Svg>
  )
}

/** date and time: a calendar leaf with a clock at its corner */
export function IconDateTime(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M3.74 4.43H10.76A1 1 0 0 1 11.76 5.43V7.44M3.74 4.43A1 1 0 0 0 2.74 5.43V11.14A1 1 0 0 0 3.74 12.14H6.88M2.74 6.87H11.76M5.18 2.92V5.36M9.32 2.92V5.36" />
      <circle cx="10.82" cy="10.82" r="2.73" />
      <path d="M 10.82 9.5 V 10.82 l 0.94 0.75" />
    </Svg>
  )
}

export function IconNumberSign(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M6.2 2.6 4.8 13.4M11.2 2.6 9.8 13.4M2.8 6h10.6M2.6 10h10.6" />
    </Svg>
  )
}

export function IconGlobe(props: IconProps) {
  return (
    <Svg {...props}>
      <circle cx="8" cy="8" r="5.15" />
      <path d="M 2.85 8 h 10.3 M 8 2.85 c 1.75 1.47 2.58 3.22 2.58 5.15 S 9.75 11.68 8 13.15 C 6.25 11.68 5.42 9.93 5.42 8 S 6.25 4.32 8 2.85" />
    </Svg>
  )
}

/** resolve: a comment balloon with a tick */
export function IconResolveComment(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M3.6 3H12.4A1 1 0 0 1 13.4 4V9.4A1 1 0 0 1 12.4 10.4H7.4L4.6 13V10.4H2.6V4A1 1 0 0 1 3.6 3Z" />
      <path d="M5.8 6.8 7.4 8.4l3-3" />
    </Svg>
  )
}

/** always open read-only: a page with a lock */
export function IconReadOnlyDoc(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M8 13.04H4.86A1 1 0 0 1 3.86 12.04V3.96A1 1 0 0 1 4.86 2.96H9.26L11.96 5.66V7.64M9.08 3.14V5.84H11.78" />
      <rect x="8.9" y="10.16" width="4.14" height="3.06" rx="0.45" />
      <path d="M 9.8 10.16 V 9.35 a 1.17 1.17 0 0 1 2.34 0 v 0.81" />
    </Svg>
  )
}

/** draft: the text alone, without the page */
export function IconDraftView(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M2.6 3.2h10.8M2.6 6.4h10.8M2.6 9.6h10.8M2.6 12.8h6.4" />
    </Svg>
  )
}

/** focus: the page alone between four corner marks */
export function IconFocusView(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 3.32 5.49 V 3.32 H 5.49 M 10.51 3.32 h 2.17 V 5.49 M 12.68 10.51 v 2.17 H 10.51 M 5.49 12.68 H 3.32 V 10.51" />
      <rect x="5.83" y="5.15" width="4.35" height="5.69" rx="1" />
    </Svg>
  )
}

/** set as default: a tick in a ring */
export function IconSetDefault(props: IconProps) {
  return (
    <Svg {...props}>
      <circle cx="8" cy="8" r="5.6" />
      <path d="M5.4 8.2 7.2 10l3.4-3.6" />
    </Svg>
  )
}

export function IconTextDirection(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M3 3.2h6M6 3.2v7" />
      <path d="M11.6 3v9.6M9.8 10.8l1.8 1.8 1.8-1.8" />
    </Svg>
  )
}

export function IconLineNumbers(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M2.8 2.3v3.1M2.2 10.8c.9-.7 1.6-.2 1.2.6l-1.3 1.6h1.6" />
      <path d="M6.2 3.44h6.78M6.2 8.21h6.78M6.2 12.98h6.78" />
    </Svg>
  )
}

export function IconHyphenation(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M3.02 3.44h4.4M3.02 12.98h4.4M9.2 3.44h3.78M9.2 12.98h3.78M6.6 8.21h2.8" />
    </Svg>
  )
}

export function IconSelectionPane(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="2.96" y="3.32" width="10.08" height="9.36" rx="1" />
      <path d="M 9.26 3.32 v 9.36 M 10.61 5.84 h 1.26 M 10.61 8 h 1.26 M 10.61 10.16 h 1.26" />
    </Svg>
  )
}

export function IconAlignObjects(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 3.14 2.96 v 10.08" />
      <rect x="5.12" y="4.22" width="6.84" height="2.7" rx="0.5" />
      <rect x="5.12" y="9.08" width="4.14" height="2.7" rx="0.5" />
    </Svg>
  )
}

export function IconGroupObjects(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="4.32" y="4.32" width="4.6" height="4.6" rx="1" />
      <rect x="7.08" y="7.08" width="4.6" height="4.6" rx="1" />
      <path d="M 2.85 4.32 V 2.85 H 4.32 M 11.68 2.85 h 1.47 V 4.32 M 13.15 11.68 v 1.47 H 11.68 M 4.32 13.15 H 2.85 V 11.68" />
    </Svg>
  )
}

export function IconAddText(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M2.6 3.4h8M2.6 6.6h8M2.6 9.8h4.4" />
      <path d="M11.4 9.6v4M9.4 11.6h4" />
    </Svg>
  )
}

export function IconNextFootnote(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M2.6 12.6h6M3.4 3.4h3.4M5.1 3.4v6" />
      <path d="M9.4 5.6h4M11.6 3.6l2 2-2 2" />
    </Svg>
  )
}

export function IconShowNotes(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="2.92" y="2.74" width="10.15" height="10.53" rx="1" />
      <path d="M 2.92 9.32 h 10.15 M 4.8 11.2 h 4.7" />
    </Svg>
  )
}

export function IconCitationsPane(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="2.96" y="3.32" width="10.08" height="9.36" rx="1" />
      <path d="M 4.94 6.56 c 0 -0.81 0.45 -1.26 1.26 -1.26 M 7.46 6.56 c 0 -0.81 0.45 -1.26 1.26 -1.26 M 4.94 9.26 h 6.12 M 4.94 10.88 h 3.96" />
    </Svg>
  )
}

export function IconMarkCitation(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M3 6.6C3 5 3.9 4 5.4 4M7.6 6.6C7.6 5 8.5 4 10 4" />
      <path d="M3 10.4h5M11.6 8.6v4.8M9.2 11h4.8" />
    </Svg>
  )
}

/** table of authorities: a page of entries with their page numbers */
export function IconToa(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3" y="2.4" width="10" height="11.2" rx="1" />
      <path d="M5.2 5.4h5.6M5.2 8h3M10 8h.8M5.2 10.6h3M10 10.6h.8" />
    </Svg>
  )
}

export function IconEnvelope(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="2.2" y="3.8" width="11.6" height="8.4" rx="1" />
      <path d="M2.6 4.4 8 8.6l5.4-4.2" />
    </Svg>
  )
}

export function IconLabels(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="2.96" y="3.14" width="4.5" height="4.14" rx="1" />
      <rect x="8.54" y="3.14" width="4.5" height="4.14" rx="1" />
      <rect x="2.96" y="8.72" width="4.5" height="4.14" rx="1" />
      <rect x="8.54" y="8.72" width="4.5" height="4.14" rx="1" />
    </Svg>
  )
}

export function IconRecipients(props: IconProps) {
  return (
    <Svg {...props}>
      <circle cx="6.2" cy="5.66" r="1.98" />
      <path d="M 2.78 12.5 c 0.27 -2.16 1.53 -3.24 3.42 -3.24 s 3.15 1.08 3.42 3.24" />
      <path d="M 10.34 3.86 a 1.89 1.89 0 0 1 0 3.6 M 11.24 9.44 c 1.17 0.45 1.8 1.44 1.98 3.06" />
    </Svg>
  )
}

export function IconEditList(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M2.6 3.6h7M2.6 6.8h5M2.6 10h3.4" />
      <path d="M8.2 13.2l.5-2.2 4-4 1.7 1.7-4 4z" />
    </Svg>
  )
}

export function IconFilter(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M2.4 3h11.2L9.4 8v4.6l-2.8-1.4V8z" />
    </Svg>
  )
}

/** rules: one path that forks in two */
export function IconRules(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M8 2.6v3M8 5.6 4 9v3.6M8 5.6 12 9v3.6" />
      <circle cx="8" cy="2.6" r="0.6" />
      <path d="M2.8 12.6h2.4M10.8 12.6h2.4" />
    </Svg>
  )
}

export function IconChevronFirst(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M4 3.4v9.2M11.6 3.6 7 8l4.6 4.4" />
    </Svg>
  )
}

export function IconChevronLast(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M12 3.4v9.2M4.4 3.6 9 8l-4.6 4.4" />
    </Svg>
  )
}

/** finish and merge: a page with a tick */
export function IconFinishMerge(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M9.4 13.6H4.4A1 1 0 0 1 3.4 12.6V3.4A1 1 0 0 1 4.4 2.4H9.4L12.4 5.4V7.8M9.2 2.6V5.6H12.2" />
      <path d="M8.6 11.2l1.8 1.8 3.2-3.6" />
    </Svg>
  )
}

export function IconGrowFont(props: IconProps) {
  return (
    <Svg {...props} paint={1.4}>
      <LetterA />
      <path d="M12 12.1V4.6M9.93 6.67 12 4.6l2.07 2.07" />
    </Svg>
  )
}

export function IconShrinkFont(props: IconProps) {
  return (
    <Svg {...props} paint={1.4}>
      <LetterA />
      <path d="M12 4.6v7.5M9.93 10.03 12 12.1l2.07-2.07" />
    </Svg>
  )
}

/** change case (Aa): the shared A + a stroke-drawn lowercase a on the same baseline */
export function IconChangeCase(props: IconProps) {
  return (
    <Svg {...props} paint={1.4}>
      <LetterA dx={-0.9} />
      <circle cx="11.3" cy="10.55" r="1.95" fill="none" />
      <path d="M13.25 8.15v4.35" />
    </Svg>
  )
}

/** font color: the shared A alone, centered; the color bar is rendered by the button */
export function IconFontColorA(props: IconProps) {
  return (
    <Svg {...props} paint={1.4}>
      <LetterA dx={2.33} />
    </Svg>
  )
}

/* Fluent-style sub/superscript: lowercase-x strokes + a stroked digit 2 in the
   corner (replaces the old HTML x<sub>2</sub> text glyphs that rendered smaller
   and thinner than the neighbouring 15px B/I/U letterforms) */
export function IconSuperscript(props: IconProps) {
  return (
    <Svg {...props} paint={1.4}>
      <path d="M2.7 6.6 8.3 13M8.3 6.6 2.7 13" />
      <path d="M10.6 4.7a1.5 1.5 0 0 1 3 0c0 .9-.85 1.6-3 3.1h3.15" />
    </Svg>
  )
}

export function IconSubscript(props: IconProps) {
  return (
    <Svg {...props} paint={1.4}>
      <path d="M2.7 4.6 8.3 11M8.3 4.6 2.7 11" />
      <path d="M10.6 9.9a1.5 1.5 0 0 1 3 0c0 .9-.85 1.6-3 3.1h3.15" />
    </Svg>
  )
}

export function IconHighlight(props: IconProps) {
  return (
    <Svg {...props} paint={1.4}>
      <path d="M3 10.5 9.5 4a1.4 1.4 0 0 1 2 0l0.5 0.5a1.4 1.4 0 0 1 0 2L5.5 13H3z" fill="none" />
      <path d="M2.2 13h4" />
    </Svg>
  )
}

/* ---------- shared shapes ---------- */

/** page outline used by many icons */
const PAGE = (
  <path d="M5.92 3H9.54L11.47 4.93V12.02A1 1 0 0 1 10.47 13.02H5.92A1 1 0 0 1 4.92 12.02V4A1 1 0 0 1 5.92 3Z" />
)

function TextGlyph({
  x,
  y,
  s,
  children,
  bold,
}: {
  x: number
  y: number
  s: number
  children: string
  bold?: boolean
}) {
  return (
    <text
      x={x}
      y={y}
      fontSize={s}
      fill="currentColor"
      stroke="none"
      fontFamily="Segoe UI, sans-serif"
      fontWeight={bold ? 700 : 400}
    >
      {children}
    </text>
  )
}

/* ---------- clipboard (Home) ---------- */

export function IconPaste(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M5.74 11.62H3.81A0.5 0.5 0 0 1 3.31 11.12V4.95C3.31 4.33 3.8 3.83 4.42 3.83H5.25M11.09 5.5V4.95C11.09 4.33 10.59 3.83 9.98 3.83H9.14" />
      <rect x="5.53" y="2.72" width="3.34" height="1.66" rx="0.55" />
      <path d="M11.75 5.5H6.53A1 1 0 0 0 5.53 6.5V12.28A1 1 0 0 0 6.53 13.28H10.04L12.75 10.36V6.5A1 1 0 0 0 11.75 5.5Z" />
      <path d="M 7.2 7.45 H 11.09 M 7.2 9.39 H 9.42" />
      <path d="M 9.98 13.28 V 10.78 C 9.98 10.47 10.23 10.23 10.53 10.23 H 12.75" />
    </Svg>
  )
}

const PASTE_BOARD = (
  <>
    <path d="M5.43 12.11H3.17A0.5 0.5 0 0 1 2.67 11.61V4.53C2.67 3.83 3.23 3.26 3.93 3.26H4.88M11.51 5.16V4.53C11.51 3.83 10.94 3.26 10.25 3.26H9.3" />
    <rect x="5.19" y="2" width="3.79" height="1.89" rx="0.63" />
    <path d="M12.4 5.16H6.19A1 1 0 0 0 5.19 6.16V13A1 1 0 0 0 6.19 14H12.4A1 1 0 0 0 13.4 13V6.16A1 1 0 0 0 12.4 5.16Z" />
  </>
)

/** Keep Source Formatting: clipboard with a paintbrush */
export function IconPasteSource(props: IconProps) {
  return (
    <Svg {...props}>
      {PASTE_BOARD}
      <path d="M 11.6 6.9 L 8.6 9.9 M 8.6 9.9 C 7.6 9.9 7.1 10.6 7.1 11.7 C 7.9 11.9 9 11.6 9.2 10.5" />
    </Svg>
  )
}

/** Merge Formatting: clipboard with two arrows joining */
export function IconPasteMerge(props: IconProps) {
  return (
    <Svg {...props}>
      {PASTE_BOARD}
      <path d="M 7 7.2 L 9.3 9.5 L 7 11.8 M 11.6 7.2 L 9.3 9.5 L 11.6 11.8" />
    </Svg>
  )
}

/** Keep Text Only: clipboard with a plain A */
export function IconPasteText(props: IconProps) {
  return (
    <Svg {...props}>
      {PASTE_BOARD}
      <path d="M 7.2 12 L 9.3 7 L 11.4 12 M 7.9 10.4 H 10.7" />
    </Svg>
  )
}

export function IconCut(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 5.27 12.85 L 5.94 11.71 L 11.32 2.4 M 4.68 2.33 L 10.05 11.65 L 10.73 12.85" />
      <circle cx="3.89" cy="12.08" r="1.58" />
      <circle cx="12.11" cy="12.08" r="1.58" />
    </Svg>
  )
}

export function IconCopy(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="4.87" y="4.87" width="8.77" height="8.77" rx="1" />
      <path d="M9.57 2.99H3.99A1 1 0 0 0 2.99 3.99V9.57" />
    </Svg>
  )
}

export function IconFormatPainter(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="7.1" y="2.7" width="1.8" height="3.4" rx="0.9" />
      <rect x="3" y="6.1" width="10" height="7.2" rx="1" />
      <path d="M 3 8.9 H 13" />
      <path d="M 6.2 10.9 V 12.1 M 9.8 10.9 V 12.1" />
    </Svg>
  )
}

/* ---------- Insert ---------- */

export function IconTable(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3.02" y="3.44" width="9.96" height="9.13" rx="1" />
      <path d="M 3.02 6.51 h 9.96 M 3.02 9.58 h 9.96 M 6.34 3.44 v 9.13 M 9.66 3.44 v 9.13" />
    </Svg>
  )
}

export function IconPicture(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3.02" y="3.85" width="9.96" height="8.3" rx="1" />
      <circle cx="5.84" cy="6.51" r="0.91" />
      <path d="M 3.44 11.32 6.76 8 l 2.49 2.49 1.66 -1.66 1.66 1.66" />
    </Svg>
  )
}

export function IconRotateRight(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 12.4 6.2 a 4.6 4.6 0 1 0 0.6 3.3" />
      <path d="M 12.7 3.2 v 3 h -3" />
    </Svg>
  )
}

export function IconRotateLeft(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 3.6 6.2 a 4.6 4.6 0 1 1 -0.6 3.3" />
      <path d="M 3.3 3.2 v 3 h 3" />
    </Svg>
  )
}

export function IconFlipH(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 8 2.6 v 10.8" strokeDasharray="1.7 1.5" />
      <path d="M 6 5.2 L 2.6 8 L 6 10.8 Z" />
      <path d="M 10 5.2 L 13.4 8 L 10 10.8 Z" fill="currentColor" />
    </Svg>
  )
}

export function IconFlipV(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 2.6 8 h 10.8" strokeDasharray="1.7 1.5" />
      <path d="M 5.2 6 L 8 2.6 L 10.8 6 Z" />
      <path d="M 5.2 10 L 8 13.4 L 10.8 10 Z" fill="currentColor" />
    </Svg>
  )
}

export function IconChart(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M3.02 3.02V11.98A1 1 0 0 0 4.02 12.98H12.98" />
      {/* bars as round-capped strokes, not solid blocks */}
      <path d="M 6 10.9 V 8.4 M 8.9 10.9 V 5.6 M 11.8 10.9 V 7" />
    </Svg>
  )
}

export function IconShapes(props: IconProps) {
  return (
    <Svg {...props}>
      {/* the circle is drawn only where it shows behind the square: no
          background-coloured fill to hide the rest, which reads as a white
          patch on the band */}
      <path d="M9.1 7.57A3.1 3.1 0 1 0 7.57 9.1" />
      <rect x="7.57" y="7.57" width="5.59" height="5.59" rx="1" />
    </Svg>
  )
}

export function IconSearch(props: IconProps) {
  return (
    <Svg {...props}>
      <circle cx="6.9" cy="6.9" r="4.2" />
      <path d="M 10 10 13.4 13.4" />
    </Svg>
  )
}

export function IconLink(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 6.83 9.17 9.17 6.83" />
      <path d="M 7.52 4.89 8.97 3.42 a 2.54 2.54 0 0 1 3.61 3.61 L 11.11 8.49" />
      <path d="M 8.49 11.11 7.03 12.58 a 2.54 2.54 0 0 1 -3.61 -3.61 l 1.47 -1.46" />
    </Svg>
  )
}

export function IconUnlink(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 7.55 5.09 8.91 3.72 a 2.37 2.37 0 0 1 3.37 3.37 L 10.91 8.46" />
      <path d="M 8.46 10.91 7.09 12.28 a 2.37 2.37 0 0 1 -3.37 -3.37 l 1.37 -1.36" />
      <path d="M 3 3 13 13" />
    </Svg>
  )
}

export function IconComment(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M3.99 3.91H12A1 1 0 0 1 13 4.91V9.74A1 1 0 0 1 12 10.74H7.54L4.81 13.46V10.73H2.99V4.91A1 1 0 0 1 3.99 3.91Z" />
      <path d="M 5.27 6.18 h 5.46 M 5.27 8.46 h 3.64" />
    </Svg>
  )
}

export function IconCommentPrev(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M3.99 3.91H12A1 1 0 0 1 13 4.91V9.74A1 1 0 0 1 12 10.74H7.54L4.81 13.46V10.73H2.99V4.91A1 1 0 0 1 3.99 3.91Z" />
      <path d="M 9 5.5 L 7 7.33 L 9 9.15" />
    </Svg>
  )
}

export function IconCommentNext(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M3.99 3.91H12A1 1 0 0 1 13 4.91V9.74A1 1 0 0 1 12 10.74H7.54L4.81 13.46V10.73H2.99V4.91A1 1 0 0 1 3.99 3.91Z" />
      <path d="M 7 5.5 L 9 7.33 L 7 9.15" />
    </Svg>
  )
}

export function IconComments(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M5.75 3.45H12.03A1 1 0 0 1 13.03 4.45V8.91H11.35" />
      <path d="M3.99 5.75H10.18A1 1 0 0 1 11.18 6.75V10.21A1 1 0 0 1 10.18 11.21H7.08L4.81 13.5V11.21H2.99V6.75A1 1 0 0 1 3.99 5.75Z" />
      <path d="M 5.27 8.2 h 3.9" />
    </Svg>
  )
}

/** The page of the small Pages buttons: a 10-unit page reads as a narrow
 *  sliver at 14px beside the square small glyphs (Link, Bookmark), so these
 *  take a taller, wider sheet, as Word's 16px Cover Page / Blank Page do */
const SMALL_PAGE = (
  <path d="M5.39 2.9H9.58L11.6 4.92V12.1A1 1 0 0 1 10.6 13.1H5.39A1 1 0 0 1 4.39 12.1V3.9A1 1 0 0 1 5.39 2.9Z" />
)
const SMALL_PAGE_FOLD = <path d="M 9.58 2.9 v 2.02 h 2.02" />

/** drop cap: a large A sunk into the first lines, text running beside and
 *  under it — drawn in the ribbon's line (was a bold underlined text "A") */
export function IconDropCap(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M2.7 10.4 5.25 3.5l2.55 6.9M3.55 8.1h3.4" />
      <path d="M10 4h3M10 7.2h3M10 10.4h3M3 13h10" />
    </Svg>
  )
}

export function IconCoverPage(props: IconProps) {
  return (
    <Svg {...props}>
      {SMALL_PAGE}
      {/* title band as a rule across the page plus one text line, no grey fill */}
      <path d="M 4.39 6.6 h 7.22 M 5.89 9.8 h 4.22" />
    </Svg>
  )
}

export function IconBlankPage(props: IconProps) {
  return (
    <Svg {...props}>
      {SMALL_PAGE}
      {SMALL_PAGE_FOLD}
    </Svg>
  )
}

/** Page Break on the small Pages row: the halves take SMALL_PAGE's width */
export function IconPageBreakSmall(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M4.39 6.5V3.9a1 1 0 0 1 1-1h5.22a1 1 0 0 1 1 1v2.61M4.39 9.5v2.61a1 1 0 0 0 1 1h5.22a1 1 0 0 0 1-1V9.5" />
      <path d="M 3.07 8 h 1.58 M 5.71 8 h 1.58 M 8.35 8 h 1.58 M 10.99 8 h 1.94" />
    </Svg>
  )
}

export function IconPageBreak(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M4.92 6.47V4a1 1 0 0 1 1-1h4.16a1 1 0 0 1 1 1v2.47M4.92 9.55v2.46a1 1 0 0 0 1 1h4.16a1 1 0 0 0 1-1V9.55" />
      <path
        d="M 3 8 h 1.54 M 5.69 8 h 1.54 M 8.39 8 h 1.54 M 11.08 8 h 1.93"
        strokeDasharray="none"
      />
    </Svg>
  )
}

export function IconHeader(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="4.15" y="3" width="7.7" height="10.01" rx="1" />
      {/* one header rule, not two hairlines 1.4 units apart */}
      <path d="M 5.9 5.6 h 4.2" />
    </Svg>
  )
}

export function IconFooter(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="4.15" y="3" width="7.7" height="10.01" rx="1" />
      <path d="M 5.9 10.4 h 4.2" />
    </Svg>
  )
}

export function IconPageNumber(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="4.15" y="3" width="7.7" height="10.01" rx="1" />
      {/* drawn '#', not a font glyph: same line as the page */}
      <path d="M7.05 6.1 6.6 9.9M9.4 6.1 8.95 9.9M5.95 7.25h4.1M5.75 8.75h4.1" />
    </Svg>
  )
}

export function IconSymbol(props: IconProps) {
  return (
    <Svg {...props}>
      {/* drawn omega in the ribbon's line, not a font glyph */}
      <path d="M3.4 12.6h2.7v-1.3C4.5 10.5 3.6 9.1 3.6 7.4 3.6 4.9 5.6 3.2 8 3.2s4.4 1.7 4.4 4.2c0 1.7-.9 3.1-2.5 3.9v1.3h2.7" />
    </Svg>
  )
}

export function IconEquation(props: IconProps) {
  return (
    <Svg {...props}>
      {/* drawn pi in the ribbon's line, not a font glyph */}
      <path d="M3.3 5.6c.5-.6 1.1-.9 1.9-.9h7.5M6.4 4.7c0 3.3-.5 6-1.7 7.9M10.1 4.7v6.4c0 1 .5 1.5 1.4 1.5.5 0 .9-.2 1.2-.5" />
    </Svg>
  )
}

/* ---------- Table Design / Layout ---------- */

export function IconTableDelete(props: IconProps) {
  return (
    <Svg {...props}>
      {/* the table gives up its last cell to the cross: no background-coloured
          fill to hide it, which reads as a white patch on the band */}
      <path d="M11.29 8.51V4.62a1 1 0 0 0-1-1H4.26a1 1 0 0 0-1 1v5.3a1 1 0 0 0 1 1h4.32" />
      <path
        d="M 3.26 6.03 h 8.03 M 3.26 8.51 h 8.03 M 5.96 3.62 v 7.3 M 8.58 3.62 v 7.3"
        strokeWidth="1"
      />
      <path d="m 9.97 9.97 2.63 2.63 M 12.6 9.97 l -2.63 2.63" strokeWidth="1" />
    </Svg>
  )
}

export function IconAutoFit(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3.1" y="4" width="9.8" height="8" rx="1" />
      <path d="M 6.35 4 v 8 M 9.65 4 v 8 M 3.1 8 h 9.8" strokeWidth="1" />
      <path d="M 1.35 8 h 2.6 M 1.35 8 l 1 -1 M 1.35 8 l 1 1" />
      <path d="M 14.65 8 h -2.6 M 14.65 8 l -1 -1 M 14.65 8 l -1 1" />
    </Svg>
  )
}

export function IconRepeatHeader(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3" y="3.45" width="8.8" height="9.1" rx="1" />
      <path d="M 3 6.2 h 8.8 M 3 9.35 h 8.8 M 7.4 3.45 v 9.1" strokeWidth="1" />
      <path d="M 3.6 4.8 h 7.6" strokeWidth="1.5" />
      <path d="M 11.35 10.15 a 2.15 2.15 0 1 1 -0.5 2.25" />
      <path d="m 10.2 10.15 1.3 -0.05 -0.35 1.22" />
    </Svg>
  )
}

export function IconTableProperties(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="2.85" y="3.2" width="7.7" height="9.6" rx="1" />
      <path d="M 2.85 6.4 h 7.7 M 2.85 9.6 h 7.7 M 6.7 3.2 v 9.6" strokeWidth="1" />
      <path d="M 11.7 5.15 h 2.15 M 11.7 8 h 2.15 M 11.7 10.85 h 2.15" />
    </Svg>
  )
}

export function IconRowInsertAbove(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 8 6.18 V 2.98 M 6.63 4.35 8 2.98 l 1.37 1.37" />
      <rect x="3.44" y="7.62" width="9.12" height="5.32" rx="1" />
      <path d="M 3.44 10.28 h 9.12 M 8 7.62 v 5.32" strokeWidth="1" />
    </Svg>
  )
}

export function IconRowInsertBelow(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3.44" y="3.06" width="9.12" height="5.32" rx="1" />
      <path d="M 3.44 5.72 h 9.12 M 8 3.06 v 5.32" strokeWidth="1" />
      <path d="M 8 9.82 v 3.19 M 6.63 11.65 8 13.02 l 1.37 -1.37" />
    </Svg>
  )
}

export function IconColInsertLeft(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 6.18 8 H 2.98 M 4.35 6.63 2.98 8 l 1.37 1.37" />
      <rect x="7.62" y="3.44" width="5.32" height="9.12" rx="1" />
      <path d="M 10.28 3.44 v 9.12 M 7.62 8 h 5.32" strokeWidth="1" />
    </Svg>
  )
}

export function IconColInsertRight(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3.06" y="3.44" width="5.32" height="9.12" rx="1" />
      <path d="M 5.72 3.44 v 9.12 M 3.06 8 h 5.32" strokeWidth="1" />
      <path d="M 9.82 8 h 3.19 M 11.65 6.63 13.02 8 l -1.37 1.37" />
    </Svg>
  )
}

export function IconMergeCells(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3" y="4.15" width="10.01" height="7.7" rx="1" />
      <path d="M 8 4.15 v 1.54 M 8 10.31 v 1.54" strokeWidth="1" />
      <path d="M 4.46 8 h 2.31 M 5.77 7 6.77 8 5.77 9" />
      <path d="M 11.54 8 h -2.31 M 10.23 7 9.23 8 l 1 1" />
    </Svg>
  )
}

export function IconSplitCells(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3" y="4.15" width="10.01" height="7.7" rx="1" />
      <path d="M 8 4.15 v 7.7" strokeWidth="1" />
      <path d="M 6.92 8 h -2.31 M 5.61 7 4.61 8 l 1 1" />
      <path d="M 9.08 8 h 2.31 M 10.39 7 11.39 8 l -1 1" />
    </Svg>
  )
}

export function IconRowDelete(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3.02" y="3.44" width="9.96" height="9.13" rx="1" />
      <path d="M 3.02 6.51 h 9.96 M 3.02 9.49 h 9.96" strokeWidth="1" />
      <path d="m 6.01 6.92 3.98 2.16 M 9.99 6.92 6.01 9.08" />
    </Svg>
  )
}

export function IconColDelete(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3.44" y="3.02" width="9.13" height="9.96" rx="1" />
      <path d="M 6.51 3.02 v 9.96 M 9.49 3.02 v 9.96" strokeWidth="1" />
      <path d="m 6.92 6.01 2.16 3.98 M 9.08 6.01 6.92 9.99" />
    </Svg>
  )
}

export function IconCellAlignTop(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3.02" y="3.44" width="9.96" height="9.13" rx="1" />
      <path d="M 5.1 5.68 h 5.81 M 5.1 7.5 h 3.74" />
    </Svg>
  )
}

export function IconCellAlignMiddle(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3.02" y="3.44" width="9.96" height="9.13" rx="1" />
      <path d="M 5.1 7.09 h 5.81 M 5.1 8.91 h 3.74" />
    </Svg>
  )
}

export function IconCellAlignBottom(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3.02" y="3.44" width="9.96" height="9.13" rx="1" />
      <path d="M 5.1 8.5 h 5.81 M 5.1 10.32 h 3.74" />
    </Svg>
  )
}

export function IconBorderAll(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3.02" y="3.02" width="9.96" height="9.96" rx="1" />
      <path d="M 3.02 8 h 9.96 M 8 3.02 v 9.96" />
    </Svg>
  )
}

export function IconBorderOuter(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3.02" y="3.02" width="9.96" height="9.96" rx="1" />
      <path
        d="M 3.02 8 h 9.96 M 8 3.02 v 9.96"
        strokeWidth="1"
        strokeDasharray="1.5 1.7"
        opacity="0.55"
      />
    </Svg>
  )
}

export function IconBorderInner(props: IconProps) {
  return (
    <Svg {...props}>
      <rect
        x="3.02"
        y="3.02"
        width="9.96"
        height="9.96"
        rx="1"
        strokeWidth="1"
        strokeDasharray="1.5 1.7"
        opacity="0.55"
      />
      <path d="M 3.02 8 h 9.96 M 8 3.02 v 9.96" />
    </Svg>
  )
}

export function IconBorderNone(props: IconProps) {
  return (
    <Svg {...props}>
      <rect
        x="3.02"
        y="3.02"
        width="9.96"
        height="9.96"
        rx="1"
        strokeWidth="1"
        strokeDasharray="1.5 1.7"
        opacity="0.55"
      />
      <path
        d="M 3.02 8 h 9.96 M 8 3.02 v 9.96"
        strokeWidth="1"
        strokeDasharray="1.5 1.7"
        opacity="0.55"
      />
    </Svg>
  )
}

function IconBorderDashedFrame() {
  return (
    <rect
      x="3.02"
      y="3.02"
      width="9.96"
      height="9.96"
      rx="1"
      strokeWidth="1"
      strokeDasharray="1.5 1.7"
      opacity="0.55"
    />
  )
}

export function IconBorderTop(props: IconProps) {
  return (
    <Svg {...props}>
      <IconBorderDashedFrame />
      <path d="M 3.02 3.02 h 9.96" />
    </Svg>
  )
}

export function IconBorderBottom(props: IconProps) {
  return (
    <Svg {...props}>
      <IconBorderDashedFrame />
      <path d="M 3.02 12.98 h 9.96" />
    </Svg>
  )
}

export function IconBorderLeft(props: IconProps) {
  return (
    <Svg {...props}>
      <IconBorderDashedFrame />
      <path d="M 3.02 3.02 v 9.96" />
    </Svg>
  )
}

export function IconBorderRight(props: IconProps) {
  return (
    <Svg {...props}>
      <IconBorderDashedFrame />
      <path d="M 12.98 3.02 v 9.96" />
    </Svg>
  )
}

export function IconBorderInsideH(props: IconProps) {
  return (
    <Svg {...props}>
      <IconBorderDashedFrame />
      <path d="M 3.02 8 h 9.96" />
    </Svg>
  )
}

export function IconBorderInsideV(props: IconProps) {
  return (
    <Svg {...props}>
      <IconBorderDashedFrame />
      <path d="M 8 3.02 v 9.96" />
    </Svg>
  )
}

export function IconBorderDiagonalDown(props: IconProps) {
  return (
    <Svg {...props}>
      <IconBorderDashedFrame />
      <path d="M 3.02 3.02 L 12.98 12.98" />
    </Svg>
  )
}

export function IconBorderDiagonalUp(props: IconProps) {
  return (
    <Svg {...props}>
      <IconBorderDashedFrame />
      <path d="M 3.02 12.98 L 12.98 3.02" />
    </Svg>
  )
}

/* ---------- Design ---------- */

export function IconTheme(props: IconProps) {
  return (
    <Svg {...props}>
      {/* the shared A + a drawn lowercase a (as Change Case), underlined */}
      <LetterA dx={-0.9} />
      <circle cx="11.3" cy="10.55" r="1.95" />
      <path d="M13.25 8.15v4.35" />
      <path d="M2.2 14.6h11.6" />
    </Svg>
  )
}

export function IconThemeFonts(props: IconProps) {
  return (
    <Svg {...props}>
      {/* drawn F beside the shared A, in the ribbon's line */}
      <path d="M2.6 12.5V4h4M2.6 8.1h3.3" />
      <path d="M7.4 12.5 10.65 4l3.25 8.5M8.52 9.56h4.24" />
    </Svg>
  )
}

export function IconThemeColors(props: IconProps) {
  return (
    <Svg {...props}>
      <circle cx="4.89" cy="5.33" r="1.87" />
      <circle cx="11.11" cy="5.33" r="1.87" />
      <circle cx="4.89" cy="11.11" r="1.87" />
      <circle cx="11.11" cy="11.11" r="1.87" />
    </Svg>
  )
}

export function IconPageColor(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 8.56 3.36 4.4 7.52 a 1.04 1.04 0 0 0 0 1.44 l 2.64 2.64 a 1.04 1.04 0 0 0 1.44 0 l 4.16 -4.16 z" />
      <path d="M 8.56 3.36 7.2 4.8" />
      <path d="M 12.48 10.08 s 1.12 1.36 1.12 2.16 a 1.12 1.12 0 0 1 -2.24 0 c 0 -0.8 1.12 -2.16 1.12 -2.16 z" />
    </Svg>
  )
}

export function IconWatermark(props: IconProps) {
  return (
    <Svg {...props}>
      {PAGE}
      <path d="M 5.84 10.7 10.16 5.69" strokeWidth="1" opacity="0.45" />
    </Svg>
  )
}

export function IconPageBorders(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3.32" y="3.32" width="9.36" height="9.36" rx="1" />
      <rect x="5.19" y="5.19" width="5.62" height="5.62" rx="1" />
    </Svg>
  )
}

/* ---------- Layout ---------- */

export function IconMargins(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="4.15" y="3" width="7.7" height="10.01" rx="1" />
      <rect x="5.84" y="4.69" width="4.31" height="6.62" rx="1" strokeDasharray="1.6 1.4" />
    </Svg>
  )
}

export function IconOrientation(props: IconProps) {
  return (
    <Svg {...props}>
      {/* the portrait page is drawn only where it shows behind the landscape
          one: no background-coloured fill to hide the rest, which reads as a
          white patch on the band */}
      <path d="M9.2 7.6V5.8a1 1 0 0 0-1-1H4.2a1 1 0 0 0-1 1v6a1 1 0 0 0 1 1H7" />
      <rect x="6" y="7.6" width="7.2" height="5.2" rx="1" />
      <path d="M 10.4 3.36 a 4 4 0 0 1 2.4 2.08 M 12.8 3.6 v 2 h -2" strokeWidth="1" />
    </Svg>
  )
}

export function IconPageSize(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="4.15" y="3" width="7.7" height="10.01" rx="1" />
      <path
        d="M 6.08 8 h 3.85 M 8 6.08 v 3.85 M 7 7 6.08 6.08 m 3.85 0 -0.92 0.92 m 0 2.01 0.92 0.92 m -3.85 0 0.92 -0.92"
        strokeWidth="1"
      />
    </Svg>
  )
}

export function IconColumns(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 2.99 3.45 h 4.1 M 2.99 5.73 h 4.1 M 2.99 8 h 4.1 M 2.99 10.27 h 4.1 M 2.99 12.55 h 4.1" />
      <path d="M 8.91 3.45 h 4.1 M 8.91 5.73 h 4.1 M 8.91 8 h 4.1 M 8.91 10.27 h 4.1 M 8.91 12.55 h 4.1" />
    </Svg>
  )
}

/* ---------- References ---------- */

export function IconToc(props: IconProps) {
  return (
    <Svg {...props}>
      {PAGE}
      <path d="M 6.08 6.2 h 3.85 M 7.1 8.6 h 2.83 M 6.08 11 h 3.85" />
    </Svg>
  )
}

export function IconRefresh(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 12.68 6.65 a 4.86 4.86 0 0 0 -9 -1.08 M 3.32 9.35 a 4.86 4.86 0 0 0 9 1.08" />
      <path d="M 12.95 3.05 v 2.7 h -2.7 M 3.05 12.95 v -2.7 h 2.7" />
    </Svg>
  )
}

export function IconFootnote(props: IconProps) {
  return (
    <Svg {...props}>
      {/* drawn A, B and superscript 1 in the ribbon's line */}
      <path d="M1.6 12.5 3.95 5.5l2.35 7M2.35 10.25h3.2" />
      <path d="M7.6 5.5v7h2.1a1.85 1.85 0 0 0 0-3.7H7.6h1.75a1.65 1.65 0 0 0 0-3.3z" />
      <path d="M12.3 4.4l1.05-.85v4.2" />
    </Svg>
  )
}

export function IconEndnote(props: IconProps) {
  return (
    <Svg {...props}>
      {/* drawn A, B and superscript n in the ribbon's line */}
      <path d="M1.6 12.5 3.95 5.5l2.35 7M2.35 10.25h3.2" />
      <path d="M7.6 5.5v7h2.1a1.85 1.85 0 0 0 0-3.7H7.6h1.75a1.65 1.65 0 0 0 0-3.3z" />
      <path d="M12.2 4.6v3.2M12.2 5.7c0-.7.45-1.1 1.05-1.1s1.05.4 1.05 1.1v2.1" />
    </Svg>
  )
}

export function IconCitation(props: IconProps) {
  // drawn quote marks, not a font glyph: text quotes hug the ascender line, so
  // the old TextGlyph version floated small at the top of the canvas
  return (
    <Svg {...props}>
      {/* each mark = a ring and one rising stroke, in the ribbon's line: the
          outlined blob shapes filled in solid at ribbon size */}
      <circle cx="4.75" cy="9.79" r="1.62" />
      <path d="M 3.13 9.79 c 0 -2.58 1.18 -4.31 3.36 -5.15" />
      <circle cx="11.02" cy="9.79" r="1.62" />
      <path d="M 9.4 9.79 c 0 -2.58 1.18 -4.31 3.36 -5.15" />
    </Svg>
  )
}

export function IconBook(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 8 4.09 C 6.96 3.3 5.22 2.95 3.22 3.13 v 9.05 c 2 -0.17 3.74 0.17 4.79 0.96 1.04 -0.78 2.78 -1.13 4.79 -0.96 V 3.13 c -2 -0.17 -3.74 0.17 -4.78 0.96 z" />
      <path d="M 8 4.09 v 9.05" />
    </Svg>
  )
}

export function IconCaption(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M3.72 4.93H10.2L13.28 8L10.21 11.08H3.72A1 1 0 0 1 2.72 10.08V5.93A1 1 0 0 1 3.72 4.93Z" />
      <circle cx="5.46" cy="8" r="0.74" />
    </Svg>
  )
}

export function IconIndex(props: IconProps) {
  return (
    <Svg {...props}>
      {/* drawn A over B beside the entry lines */}
      <path d="M1.9 7.3 3.6 3l1.7 4.3M2.45 6h2.3" />
      <path d="M2.2 9v4.4h1.45a1.15 1.15 0 0 0 0-2.3H2.2h1.25a1.05 1.05 0 0 0 0-2.1z" />
      <path d="M8 4.5h5M8 8.21h5M8 11.9h5" />
    </Svg>
  )
}

/* ---------- Review ---------- */

export function IconWordCount(props: IconProps) {
  return (
    <Svg {...props}>
      {/* drawn 1 2 3 over two count lines */}
      <path d="M2.7 4.1l1-.8v4.4" />
      <path d="M5.6 4.2c.3-.6.8-.9 1.4-.9.8 0 1.35.55 1.35 1.25 0 .5-.2.85-.6 1.25L5.6 7.7h2.85" />
      <path d="M9.9 3.4h2.5l-1.35 1.6c.95 0 1.6.55 1.6 1.35s-.65 1.4-1.55 1.4c-.55 0-.95-.2-1.3-.55" />
      <path d="M2.75 10.6h10.5M2.75 13.1h7" />
    </Svg>
  )
}

export function IconSpellcheck(props: IconProps) {
  return (
    <Svg {...props}>
      {/* drawn a b c over the tick */}
      <ellipse cx="3.35" cy="5.95" rx="1.25" ry="1.45" />
      <path d="M4.6 4.5v2.9" />
      <path d="M6.3 2.9v4.5" />
      <ellipse cx="7.55" cy="5.95" rx="1.25" ry="1.45" />
      <path d="M12.3 4.95a1.35 1.45 0 1 0 0 2" />
      <path d="M5.4 11.3 7.7 13.3 12.4 8.9" />
    </Svg>
  )
}

export function IconWand(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 3.6 12.4 9.6 6.4" strokeWidth="1" />
      <path
        d="M 11.04 2.8 l 0.56 1.52 1.52 0.56 -1.52 0.56 -0.56 1.52 -0.56 -1.52 -1.52 -0.56 1.52 -0.56 z"
        fill="currentColor"
        stroke="none"
      />
      <path
        d="M 12.4 8.4 l 0.32 0.88 0.88 0.32 -0.88 0.32 -0.32 0.88 -0.32 -0.88 -0.88 -0.32 0.88 -0.32 z"
        fill="currentColor"
        stroke="none"
      />
    </Svg>
  )
}

export function IconTranslate(props: IconProps) {
  return (
    <Svg {...props}>
      <TextGlyph x={1.2} y={9} s={8.5}>
        文
      </TextGlyph>
      <path d="M8.8 13.5 11.5 6.5 14.2 13.5M9.7 11.3h3.6" strokeWidth="1" />
    </Svg>
  )
}

export function IconTrackChanges(props: IconProps) {
  return (
    <Svg {...props}>
      {/* PAGE, broken where the pencil crosses it: no background-coloured fill
          to hide the page behind, which reads as a white patch on the band */}
      <path d="M11.47 8.91V4.93L9.54 3H5.92a1 1 0 0 0-1 1v8.02a1 1 0 0 0 1 1h2.12M9.03 13.02h1.44a1 1 0 0 0 1-1v-1.26" />
      <path d="M 6.08 6.3 h 3.85" />
      <path d="M 8.38 12 12.31 8.08 l 0.92 0.92 -3.93 3.93 -1.39 0.46 z" />
    </Svg>
  )
}

export function IconAccept(props: IconProps) {
  return (
    <Svg {...props}>
      {/* centred on the canvas (sat ~0.9 right and low) */}
      <path d="M 2.7 8.85 6.07 12.23 l 7.24 -7.72" />
    </Svg>
  )
}

export function IconReject(props: IconProps) {
  return (
    <Svg {...props}>
      {/* centred on the canvas (was centred at 9,9) */}
      <path d="M 3.32 3.32 12.68 12.68 M 12.68 3.32 l -9.36 9.36" />
    </Svg>
  )
}

export function IconCompare(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3" y="4.15" width="4.24" height="7.7" rx="1" />
      <rect x="8.77" y="4.15" width="4.24" height="7.7" rx="1" />
      <path d="M 6.46 8 h 3.08 M 8.46 6.92 9.54 8 l -1.08 1.08" strokeWidth="1" />
    </Svg>
  )
}

export function IconLock(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3.97" y="7.1" width="8.07" height="6.73" rx="1" />
      <path d="M 5.76 7.1 V 5.31 a 2.24 2.24 0 0 1 4.48 0 v 1.79" />
      <circle cx="8" cy="10.24" r="0.9" fill="currentColor" stroke="none" />
    </Svg>
  )
}

export function IconKey(props: IconProps) {
  return (
    <Svg {...props}>
      <circle cx="5.4" cy="10.6" r="2.5" />
      <path d="M 7.3 8.7 L 12.9 3.1 M 10.4 5.6 l 1.7 1.7 M 12.1 3.9 l 1.4 1.4" />
    </Svg>
  )
}

export function IconEye(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 2.2 8 C 3.49 5.38 5.56 3.95 8 3.95 s 4.51 1.43 5.8 4.05 C 12.51 10.62 10.44 12.05 8 12.05 S 3.49 10.62 2.2 8 Z" />
      <circle cx="8" cy="8" r="1.79" />
    </Svg>
  )
}

export function IconEyeOff(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 3.5 4.65 C 2.78 5.5 2.18 6.62 1.7 8 c 1.4 2.85 3.65 4.4 6.3 4.4 c 1.02 0 1.97 -0.23 2.84 -0.68 M 6.4 3.82 C 6.91 3.67 7.44 3.6 8 3.6 c 2.65 0 4.9 1.55 6.3 4.4 c -0.4 0.82 -0.87 1.54 -1.4 2.15" />
      <path d="M 6.62 6.62 a 1.95 1.95 0 0 0 2.76 2.76" />
      <path d="M 2.7 2.7 l 10.6 10.6" />
    </Svg>
  )
}

export function IconAlert(props: IconProps) {
  return (
    <Svg {...props}>
      <circle cx="8" cy="8" r="6.2" />
      <path d="M 8 4.9 v 3.5" />
      <circle cx="8" cy="10.9" r="0.75" fill="currentColor" stroke="none" />
    </Svg>
  )
}

/* ---------- View ---------- */

function Magnifier({ children }: { children?: ReactNode }) {
  return (
    <>
      <circle cx="7.15" cy="7.15" r="4.08" />
      <path d="M 10.21 10.21 13.1 13.1" strokeWidth="1" />
      {children}
    </>
  )
}

export function IconZoom(props: IconProps) {
  return (
    <Svg {...props}>
      <Magnifier />
    </Svg>
  )
}

export function IconZoomOut(props: IconProps) {
  return (
    <Svg {...props}>
      <Magnifier>
        <path d="M 5.28 7.15 h 3.74" />
      </Magnifier>
    </Svg>
  )
}

export function IconZoomIn(props: IconProps) {
  return (
    <Svg {...props}>
      <Magnifier>
        <path d="M 5.28 7.15 h 3.74 M 7.15 5.28 v 3.74" />
      </Magnifier>
    </Svg>
  )
}

export function IconZoom100(props: IconProps) {
  return (
    <Svg {...props}>
      <Magnifier>
        {/* drawn 1:1 inside the lens */}
        <path d="M5.1 6.15l.75-.6v3.3M8.75 6.15l.75-.6v3.3" />
        <circle cx="7.3" cy="6.35" r="0.42" fill="currentColor" stroke="none" />
        <circle cx="7.3" cy="8.35" r="0.42" fill="currentColor" stroke="none" />
      </Magnifier>
    </Svg>
  )
}

export function IconPageWidth(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3.02" y="3.02" width="9.96" height="9.96" rx="1" />
      <path
        d="M 4.68 8 h 6.64 M 6.17 6.51 4.68 8 l 1.49 1.49 M 9.83 6.51 11.32 8 l -1.49 1.49"
        strokeWidth="1"
      />
    </Svg>
  )
}

export function IconWholePage(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="4.15" y="3" width="7.7" height="10.01" rx="1" />
      <path d="M 6.08 8 h 3.85 M 8 6.08 v 3.85" strokeWidth="1" />
    </Svg>
  )
}

export function IconMultiPage(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="2.2" y="3.5" width="5.2" height="9" rx="1" />
      <rect x="8.6" y="3.5" width="5.2" height="9" rx="1" />
    </Svg>
  )
}

export function IconAiPanel(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3" y="3.76" width="10.01" height="8.47" rx="1" />
      <path d="M 9.39 3.76 v 8.47" />
      <path
        d="M 10.31 6.61 l 0.39 1 1 0.39 -1 0.39 -0.38 1 -0.38 -1 -1 -0.38 1 -0.38 z"
        fill="currentColor"
        stroke="none"
      />
    </Svg>
  )
}

export function IconMoon(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 12.52 9.57 A 5.05 5.05 0 0 1 6.43 3.48 a 5.05 5.05 0 1 0 6.09 6.09 z" />
    </Svg>
  )
}

export function IconReadMode(props: IconProps) {
  return <IconBook {...props} />
}

export function IconOutlineView(props: IconProps) {
  return (
    <Svg {...props}>
      <circle cx="3.65" cy="3.44" r="0.85" fill="currentColor" stroke="none" />
      <path d="M 5.83 3.44 h 7.15" />
      <circle cx="5.83" cy="8.21" r="0.85" fill="currentColor" stroke="none" />
      <path d="M 8 8.21 h 4.98" />
      <circle cx="5.83" cy="12.98" r="0.85" fill="currentColor" stroke="none" />
      <path d="M 8 12.98 h 4.98" />
    </Svg>
  )
}

export function IconStoryView(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3" y="3.76" width="10.01" height="8.47" rx="1" />
      <path d="M 6.2 3.76 v 8.47" />
      <path d="M 8 6.4 h 3.4 M 8 9.4 h 2.2" />
    </Svg>
  )
}

export function IconRuler(props: IconProps) {
  return (
    <Svg {...props}>
      {/* a ruler is flat by nature; 10.5 x 6.5 keeps it optically level with
          the square gridlines / nav pane glyphs it stacks with */}
      <rect x="2.75" y="4.75" width="10.5" height="6.5" rx="1" />
      <path d="M 5.4 4.75 v 2.3 M 8 4.75 v 3.4 M 10.6 4.75 v 2.3" />
    </Svg>
  )
}

export function IconNavPane(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3" y="3.76" width="10.01" height="8.47" rx="1" />
      <path d="M 6.46 3.76 v 8.47" />
      <path d="M 4 5.69 h 1.54 M 4 7.62 h 1.54 M 4 9.54 h 1.54" strokeWidth="1" />
    </Svg>
  )
}

export function IconSplit(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3.32" y="3.32" width="9.36" height="9.36" rx="1" />
      <path d="M 3.32 8 h 9.36" strokeWidth="1" />
    </Svg>
  )
}

export function IconPrintLayout(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="4.54" y="3" width="6.93" height="10.01" rx="1" />
      {/* three text lines 2.6 units apart in the frame's own line (were four
          finer lines 1.9 apart that merged at ribbon size) */}
      <path d="M 6.3 5.9 h 3.4 M 6.3 8.5 h 3.4 M 6.3 11.1 h 2" />
    </Svg>
  )
}

export function IconWebLayout(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3" y="3.76" width="10.01" height="8.47" rx="1" />
      <path d="M 3 5.9 h 10.01" />
      <path d="M 4.9 8.3 h 6.2 M 4.9 10.5 h 3.8" />
    </Svg>
  )
}

export function IconGridlines(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3.02" y="3.02" width="9.96" height="9.96" rx="1" />
      <path
        d="M 3.02 6.34 h 9.96 M 3.02 9.66 h 9.96 M 6.34 3.02 v 9.96 M 9.66 3.02 v 9.96"
        strokeWidth="1"
      />
    </Svg>
  )
}

export function IconNewWindow(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3" y="5.31" width="7.7" height="7.7" rx="1" />
      <path d="M5.31 5.31V4A1 1 0 0 1 6.31 3H12.01A1 1 0 0 1 13.01 4V9.7A1 1 0 0 1 12.01 10.7H10.7" />
      <path d="M 6.85 9.16 h 3.08 M 8.39 7.62 v 3.08" />
    </Svg>
  )
}

export function IconArrangeAll(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3" y="3.38" width="10.01" height="4" rx="1" />
      <rect x="3" y="8.62" width="10.01" height="4" rx="1" />
    </Svg>
  )
}

export function IconMergeWindows(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3" y="3.38" width="10.01" height="9.24" rx="1" />
      <path d="M 3 6.08 h 10.01 M 6.34 3.38 v 2.7 M 9.67 3.38 v 2.7" />
    </Svg>
  )
}

export function IconSwitchWindows(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3" y="6.08" width="6.93" height="6.16" rx="1" />
      <path d="M5.69 6.08V4.77A1 1 0 0 1 6.69 3.77H12.01A1 1 0 0 1 13.01 4.77V9.7A1 1 0 0 1 12.01 10.7H9.93" />
    </Svg>
  )
}

export function IconPosition(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3.3" y="3.3" width="9.41" height="9.41" rx="1" />
      <rect x="5.83" y="5.83" width="4.34" height="4.34" rx="1" />
    </Svg>
  )
}

export function IconWrapText(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3" y="5.69" width="4.62" height="4.62" rx="1" />
      <path d="M 9.16 3.38 h 3.85 M 9.16 5.69 h 3.85 M 9.16 8 h 3.85 M 9.16 10.31 h 3.85 M 3 12.62 h 10.01 M 3 3.38 h 4.62" />
    </Svg>
  )
}

/** Shape Format Arrange ordering: one chevron = one step, two = all the way. */
export function IconBringForward(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 5.69 5.69 8 3.38 10.31 5.69" />
      <rect x="3" y="8" width="10.01" height="4.62" rx="1" />
    </Svg>
  )
}

export function IconBringToFront(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 5.69 6.46 8 4.15 10.31 6.46 M 5.69 3.38 8 1.08 10.31 3.38" />
      <rect x="3" y="9.23" width="10.01" height="3.38" rx="0.5" />
    </Svg>
  )
}

export function IconSendBackward(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3" y="3.38" width="10.01" height="4.62" rx="1" />
      <path d="M 5.69 10.31 8 12.62 10.31 10.31" />
    </Svg>
  )
}

export function IconSendToBack(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3" y="3.38" width="10.01" height="3.38" rx="0.5" />
      <path d="M 5.69 9.54 8 11.85 10.31 9.54 M 5.69 12.62 8 14.92 10.31 12.62" />
    </Svg>
  )
}

export function IconDoc(props: IconProps) {
  return (
    <Svg {...props}>
      {PAGE}
      <path d="M 9.54 3 V 4.92 h 1.93" />
      <path d="M 6.08 7.3 h 3.85 M 6.08 10 h 2.7" />
    </Svg>
  )
}

/* ---------- AI panel ---------- */

export function IconSend(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 3.01 8 12.99 3.36 10.58 12.64 7.66 9.38 z" strokeLinejoin="round" />
      <path d="M 7.66 9.38 12.99 3.36" />
    </Svg>
  )
}

export function IconStop(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3" y="3" width="10" height="10" rx="1" fill="currentColor" stroke="none" />
    </Svg>
  )
}

export function IconGear(props: IconProps) {
  return (
    <Svg {...props}>
      <circle cx="8" cy="8" r="1.78" />
      <path d="M 8 2.98 v 1.62 M 8 11.4 v 1.62 M 13.02 8 h -1.62 M 4.6 8 h -1.62 M 11.56 4.44 l -1.13 1.13 M 5.57 10.43 l -1.13 1.13 M 11.56 11.56 10.43 10.43 M 5.57 5.57 4.44 4.44" />
    </Svg>
  )
}

/** collapse the left-docked AI panel: sheets-parity glyph (16-canvas, 1.248 units =
 *  the 1.17px chrome line at 15px), self-contained so the shared Svg wrapper's pinned
 *  stroke doesn't alter its weight */
export { IconSidebarCollapse } from '@genoffice/ui'

export function IconClock(props: IconProps) {
  return (
    <Svg {...props}>
      <circle cx="8" cy="8" r="4.98" />
      <path d="M 8 5.34 V 8 l 1.91 1.33" />
    </Svg>
  )
}

export function IconPaperclip(props: IconProps) {
  return (
    <Svg {...props}>
      <path
        d="M 12.5 7.28 8.18 11.6 a 3.06 3.06 0 0 1 -4.32 -4.32 l 4.5 -4.5 a 2.07 2.07 0 0 1 2.88 2.88 l -4.5 4.5 a 0.99 0.99 0 0 1 -1.44 -1.44 l 4.14 -4.14"
        strokeLinejoin="round"
      />
    </Svg>
  )
}

export { IconNewChat } from '@genoffice/ui'

/* ---------- titlebar quick access ---------- */

/** Design-supplied glyphs on the 1:16 stroke:canvas ratio (24-canvas / 1.5 stroke):
 *  the stroke scales proportionally with size instead of the pinnedStroke policy. */
function SvgRatio({ size = 24, children }: IconProps & { children: ReactNode }) {
  return (
    <svg
      width={size}
      height={size}
      viewBox="0 0 24 24"
      fill="none"
      stroke="currentColor"
      strokeWidth={1.5}
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden
    >
      {children}
    </svg>
  )
}

export function IconSave(props: IconProps) {
  return (
    <SvgRatio {...props}>
      <path d="M19.5 21H4.5A1.5 1.5 0 0 1 3 19.5V4.5A1.5 1.5 0 0 1 4.5 3H16L21 8V19.5A1.5 1.5 0 0 1 19.5 21Z" />
      <path d="M17 21V14.5A1.5 1.5 0 0 0 15.5 13H8.5A1.5 1.5 0 0 0 7 14.5V21" />
      <path d="M7 3v4.25a.75.75 0 0 0 .75.75h6.5a.75.75 0 0 0 .75-.75V3" />
    </SvgRatio>
  )
}

export function IconUndo(props: IconProps) {
  return (
    <SvgRatio {...props}>
      <path d="M5.91026 4L2.5 7.14791L5.91026 10.8205" />
      <path d="M3.96154 7.41028H15.1636C18.5169 7.41028 21.3646 10.1484 21.4953 13.5C21.6334 17.0416 18.707 20.0769 15.1636 20.0769H6.88384" />
    </SvgRatio>
  )
}

export function IconRedo(props: IconProps) {
  return (
    <SvgRatio {...props}>
      <path d="M18.0897 4L21.5 7.14791L18.0897 10.8205" />
      <path d="M20.0385 7.41028H8.83636C5.4831 7.41028 2.63537 10.1484 2.5047 13.5C2.36657 17.0416 5.29296 20.0769 8.83636 20.0769H17.1162" />
    </SvgRatio>
  )
}

export function IconCursor(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 3.98 3.01 12.02 8.53 l -3.41 0.81 L 6.99 12.95 3.98 3.01 Z" />
    </Svg>
  )
}

export function IconPen(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="m3 13 .8-3L10.6 3.2a1.4 1.4 0 0 1 2 0l.2.2a1.4 1.4 0 0 1 0 2L6 12.2 3 13Z" />
      <path d="M9.6 4.2 11.8 6.4" />
    </Svg>
  )
}

export function IconPlus(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M8 3v10M3 8h10" />
    </Svg>
  )
}

export function IconEraser(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="m8.3 3.6 4.1 4.1a1.2 1.2 0 0 1 0 1.7L9.6 12.2H6.8L3.6 9a1.2 1.2 0 0 1 0-1.7l3-3a1.2 1.2 0 0 1 1.7 0Z" />
      <path d="M5.5 5.8 10.2 10.5" />
      <path d="M6.8 12.2h6.4" />
    </Svg>
  )
}

export function IconTextBox(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="2.99" y="3.77" width="10.01" height="8.47" rx="1" />
      <path d="M 5.69 6.07 h 4.62 M 8 6.07 v 4.23" />
    </Svg>
  )
}

export function IconWordArt(props: IconProps) {
  return (
    <Svg {...props}>
      {/* stylized A with gradient effect hint */}
      <path d="M 8 2.65 3.18 13.35 h 2.46 l 1.07 -2.68 h 2.57 l 1.07 2.68 h 2.46 L 8 2.65 Z" />
      <path d="M 5.43 9.28 h 5.14" />
    </Svg>
  )
}

export function IconPencil(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M10.9 2.9a1.1 1.1 0 0 1 1.56 0l.64.64a1.1 1.1 0 0 1 0 1.56L6.2 12l-3.1.9.9-3.1 6.9-6.9Z" />
      <path d="M9.6 4.2l2.2 2.2" />
    </Svg>
  )
}

export function IconTrash(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M3.11 4.89h9.79M6.4 4.89V3.73a.62.62 0 0 1 .62-.62h1.96a.62.62 0 0 1 .62.62v1.16" />
      <path d="M4.44 4.89l.62 7.39a.89.89 0 0 0 .89.8h4.09a.89.89 0 0 0 .89-.8l.62-7.39" />
      <path d="M6.75 7.11v3.56M9.25 7.11v3.56" />
    </Svg>
  )
}

/** Thin dropdown chevron replacing the ▾ text glyph (same path as the slides ribbon's RbCaret);
 *  1.5 stroke on a 24 viewBox keeps the 1 : 16 stroke : canvas ratio. */
export function IconCaret({ size = 10 }: IconProps) {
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

export function IconPalette(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M8 12.98a4.98 4.98 0 1 1 4.98-4.98c0 2.44-1.74 2.49-2.74 2.49-.8 0-1.25.5-1.25 1.25 0 .7-.45 1.25-1 1.25Z" />
      <circle cx="8.83" cy="4.93" r="0.71" fill="currentColor" stroke="none" />
      <circle cx="11.07" cy="6.71" r="0.71" fill="currentColor" stroke="none" />
      <circle cx="6.09" cy="5.51" r="0.71" fill="currentColor" stroke="none" />
      <circle cx="4.93" cy="8.25" r="0.71" fill="currentColor" stroke="none" />
    </Svg>
  )
}

export function IconSort(props: IconProps) {
  return (
    <Svg {...props}>
      {/* drawn A over Z beside the arrow */}
      <path d="M2.1 7.5 3.85 3.3 5.6 7.5M2.65 6.1h2.4" />
      <path d="M2.3 9.2h3.2L2.3 13.1h3.3" />
      <path d="M11.6 3.44V12.98M11.6 12.98 9.6 10.98M11.6 12.98l2-2" />
    </Svg>
  )
}

export function IconPilcrow(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 12.1 2.99 H 7.45 a 2.73 2.73 0 0 0 0 5.46 h 1.91 M 9.36 2.99 v 10.01 M 12.1 2.99 v 10.01" />
    </Svg>
  )
}

export function IconShading(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="2.99" y="3.44" width="10.01" height="9.54" rx="1" />
      <path
        d="M 2.99 7.7 7.25 3.44 M 2.99 11.9 11.45 3.44 M 5.5 12.98 13 5.48 M 9.2 12.98 13 9.18"
        opacity="0.55"
      />
    </Svg>
  )
}

export function IconCheck(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M2.8 8.6 6.2 12l7-7.5" />
    </Svg>
  )
}

export function IconCheckbox(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="2.99" y="2.99" width="10.01" height="10.01" rx="1" />
    </Svg>
  )
}

export function IconCheckboxChecked(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="2.99" y="2.99" width="10.01" height="10.01" rx="1" />
      <path d="M 5.45 8.27 l 1.91 2 3.37 -4.19" />
    </Svg>
  )
}

/** Word's Styles Pane glyph: a pane with an "A" beside a list */
/** Word's Styles button: a tall A with a brush laid across its lower right */
export function IconStyles(props: IconProps) {
  return (
    <Svg {...props} paint={1.3}>
      <path d="M 1.6 13.4 5.6 2.6 l 4 10.8 M 3 9.6 h 5.2" />
      <path d="M 9.6 12.2 l 4.3 -4.3 1.3 1.3 -4.3 4.3 q -1 0.9 -2.3 0.5 q 0.3 -1.1 1 -1.8 z" />
    </Svg>
  )
}

export function IconStylesPane(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="2.78" y="3.21" width="10.44" height="9.57" rx="1" />
      <path d="M 4.52 10.26 6.17 5.91 7.83 10.26 M 5.13 8.87 7.22 8.87" />
      <path d="M 9.39 6.26 11.65 6.26 M 9.39 8.17 11.65 8.17 M 9.39 10.09 11.65 10.09" />
    </Svg>
  )
}

export function IconClose(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M3.5 3.5l9 9M12.5 3.5l-9 9" />
    </Svg>
  )
}

/** Genspark brand mark (rounded-square sparkle badge), inline so it renders
 * crisply at device resolution instead of going through <img> rasterization */
export { GensparkMark } from '@genoffice/ui'

export function IconReplace(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 2.5 6 2.5 3.5 7 3.5" />
      <path d="M 5.3 1.9 7 3.5 5.3 5.1" />
      <path d="M 13.5 10 13.5 12.5 9 12.5" />
      <path d="M 10.7 14.1 9 12.5 10.7 10.9" />
      <rect x="8.5" y="2" width="5" height="5" rx="1" />
      <rect x="2.5" y="9" width="5" height="5" rx="1" />
    </Svg>
  )
}

export function IconSelectAll(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="2.5" y="2.5" width="11" height="11" rx="1" strokeDasharray="2 1.4" />
      <path d="M 5 8.2 7 10.2 11 6.2" />
    </Svg>
  )
}

export function IconConvert(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M3.5 6.5a5 5 0 0 1 8.8-1.4" />
      <path d="M12.4 2.8v2.6H9.8" />
      <path d="M12.5 9.5a5 5 0 0 1-8.8 1.4" />
      <path d="M3.6 13.2v-2.6h2.6" />
    </Svg>
  )
}

/** the Mailings tab: a letter */
export function IconMail(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="2.5" y="3.5" width="11" height="9" rx="1" />
      <path d="M 2.9 4.4 8 8.4 13.1 4.4" />
    </Svg>
  )
}

/** the merge field of a mail merge template: the guillemets Word writes */
export function IconMergeField(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 6.4 4.2 3.6 8l2.8 3.8" />
      <path d="M 11.2 4.2 14 8l-2.8 3.8" />
    </Svg>
  )
}

/** the previous record of a mail merge */
export function IconChevronLeft(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 10 3.5 5.5 8l4.5 4.5" />
    </Svg>
  )
}

/** the next record of a mail merge */
export function IconChevronRight(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 6 3.5 10.5 8 6 12.5" />
    </Svg>
  )
}

/** Table Design ▸ Border Styles: three line samples */
export function IconBorderStyles(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M2.5 4.2h11" />
      <path d="M2.5 8h11" strokeWidth="2" />
      <path d="M2.5 11.3h11M2.5 13h11" />
    </Svg>
  )
}

/** Table Design ▸ Border Painter: a pen over a dashed cell grid */
export function IconBorderPainter(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M2.5 2.5h7M2.5 2.5v11M2.5 13.5h4M2.5 8h4M6 2.5v4" strokeDasharray="1.2 1.2" />
      <path d="M13.6 5.4 8.3 10.7l-1.9.5.5-1.9 5.3-5.3a.95.95 0 0 1 1.4 1.4z" />
    </Svg>
  )
}

/** Track changes on the AI composer's toggle pill: a page with two lines of
 *  text and a pencil across its lower corner, the page outline left open
 *  where the pencil crosses it. Drawn on the 24 canvas at the 1.5 stroke of
 *  the other composer glyphs; the ribbon keeps IconTrackChanges, which is
 *  drawn for its own 16 canvas. */
export function IconTrackChangesPill(props: IconProps) {
  return (
    <SvgRatio {...props}>
      <path d="M17.5 10.5V5a2 2 0 0 0-2-2h-9a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h4" />
      <path d="M8 8h6M8 12h3.5" />
      <path d="M19.2 12.3a1.63 1.63 0 0 1 2.3 2.3l-6.3 6.3-3 .7.7-3z" />
    </SvgRatio>
  )
}

/* ---------- Picture Format: adjust, styles and effects ---------- */

/** a sun, half of it filled: brightness and contrast */
export function IconPicCorrections(props: IconProps) {
  return (
    <Svg {...props}>
      <circle cx="8" cy="8" r="2.9" />
      <path d="M 8 5.1 a 2.9 2.9 0 0 1 0 5.8 z" fill="currentColor" stroke="none" />
      <path d="M 8 1.9 v 1.2 M 8 12.9 v 1.2 M 1.9 8 h 1.2 M 12.9 8 h 1.2 M 3.7 3.7 l 0.85 0.85 M 11.45 11.45 l 0.85 0.85 M 3.7 12.3 l 0.85 -0.85 M 11.45 4.55 l 0.85 -0.85" />
    </Svg>
  )
}

/** three overlapping discs: saturation, tone and recolor */
export function IconPicColor(props: IconProps) {
  return (
    <Svg {...props}>
      <circle cx="6.2" cy="6.4" r="3" />
      <circle cx="9.8" cy="6.4" r="3" />
      <circle cx="8" cy="9.6" r="3" />
    </Svg>
  )
}

/** a brush laying a stroke over a frame */
export function IconPicArtistic(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 7 3.2 h -3.4 a 0.7 0.7 0 0 0 -0.7 0.7 v 8.2 a 0.7 0.7 0 0 0 0.7 0.7 h 8.8 a 0.7 0.7 0 0 0 0.7 -0.7 v -3.6" />
      <path d="M 13.4 2.6 l -5.2 5.2" />
      <path d="M 8.2 7.8 c -1.3 -0.3 -2.4 0.6 -2.3 1.9 c -0.6 0.2 -0.8 0.5 -0.9 1.1 c 1.7 0.3 3.4 -0.3 3.7 -1.6 z" />
    </Svg>
  )
}

/** a frame half filled with a checkerboard */
export function IconPicTransparency(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="3" y="3" width="10" height="10" rx="0.7" />
      <path
        d="M 8 3 h 2.5 v 2.5 h -2.5 z M 10.5 5.5 h 2.5 v 2.5 h -2.5 z M 8 8 h 2.5 v 2.5 h -2.5 z M 10.5 10.5 h 2.5 v 2.5 h -2.5 z"
        fill="currentColor"
        stroke="none"
      />
    </Svg>
  )
}

/** a frame and an arrow turning back */
export function IconPicReset(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 9.5 3.2 h 2.9 a 0.7 0.7 0 0 1 0.7 0.7 v 8.2 a 0.7 0.7 0 0 1 -0.7 0.7 h -5.4" />
      <path d="M 3.2 8.6 a 3.4 3.4 0 1 1 1.6 2.9" />
      <path d="M 2.6 5.9 l 0.6 2.7 l 2.5 -1" />
    </Svg>
  )
}

/** a frame drawn by a pen */
export function IconPicBorder(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 9 12.8 h -5.4 a 0.7 0.7 0 0 1 -0.7 -0.7 v -8.2 a 0.7 0.7 0 0 1 0.7 -0.7 h 8.8 a 0.7 0.7 0 0 1 0.7 0.7 v 3.4" />
      <path d="M 14 8.6 l -3.8 3.8 l -1.4 0.4 l 0.4 -1.4 l 3.8 -3.8 z" />
    </Svg>
  )
}

/** a frame with a four-point spark */
export function IconPicEffects(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 7.6 12.8 h -4 a 0.7 0.7 0 0 1 -0.7 -0.7 v -8.2 a 0.7 0.7 0 0 1 0.7 -0.7 h 8.8 a 0.7 0.7 0 0 1 0.7 0.7 v 3.2" />
      <path
        d="M 11.6 8.2 c 0.25 1.5 0.75 2 2.3 2.3 c -1.55 0.3 -2.05 0.8 -2.3 2.3 c -0.25 -1.5 -0.75 -2 -2.3 -2.3 c 1.55 -0.3 2.05 -0.8 2.3 -2.3 z"
        fill="currentColor"
        stroke="none"
      />
    </Svg>
  )
}

/** three sliders: the Format Picture pane */
export function IconPicFormatPane(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M 2.8 4.5 h 10.4 M 2.8 8 h 10.4 M 2.8 11.5 h 10.4" />
      <circle cx="5.6" cy="4.5" r="1.2" fill="var(--surface, #fff)" />
      <circle cx="10.2" cy="8" r="1.2" fill="var(--surface, #fff)" />
      <circle cx="7" cy="11.5" r="1.2" fill="var(--surface, #fff)" />
    </Svg>
  )
}
