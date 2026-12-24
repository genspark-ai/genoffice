import type { ReactNode } from 'react'

/**
 * The window-chrome glyphs every editor shows beside its ribbon: the quick
 * access Save / Undo / Redo, a pane's Close and a menu's check. They are the
 * drawings Docs shows today (apps/docs/src/renderer/components/icons.tsx,
 * same path data and stroke rules), so the same action wears the same glyph in
 * every app. This is the suite's only copy outside Docs: Sheets, Slides, PDF,
 * Markdown, HTML and Whiteboard all read these. Docs has not redrawn these
 * four on the ribbon grid yet; when it does, the new drawing replaces these
 * once, here, for the whole suite.
 */
export interface ChromeIconProps {
  size?: number
  /** an app's own hook for sizing / line rules (e.g. HTML's .qa-icon) */
  className?: string
}

/** Docs' constant painted stroke on the 16 grid: ~1.5px at 20px+, ~1.25px at 13-19px, ~1.1px below */
function pinnedStroke(size: number): number {
  const painted = size >= 20 ? 1.5 : size >= 13 ? 1.25 : 1.1
  return (painted * 16) / size
}

/** Docs' 16-grid line glyph */
function Svg({ size = 16, className, children }: ChromeIconProps & { children: ReactNode }) {
  return (
    <svg
      className={className}
      width={size}
      height={size}
      viewBox="0 0 16 16"
      fill="none"
      stroke="currentColor"
      strokeWidth={pinnedStroke(size)}
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden
    >
      {children}
    </svg>
  )
}

/** Docs' quick-access glyphs: 24 grid, a 1.5 line that scales with the size */
function SvgRatio({ size = 16, className, children }: ChromeIconProps & { children: ReactNode }) {
  return (
    <svg
      className={className}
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

export function IconSave(props: ChromeIconProps) {
  return (
    <SvgRatio {...props}>
      <path d="M19.5 21H4.5A1.5 1.5 0 0 1 3 19.5V4.5A1.5 1.5 0 0 1 4.5 3H16L21 8V19.5A1.5 1.5 0 0 1 19.5 21Z" />
      <path d="M17 21V14.5A1.5 1.5 0 0 0 15.5 13H8.5A1.5 1.5 0 0 0 7 14.5V21" />
      <path d="M7 3v4.25a.75.75 0 0 0 .75.75h6.5a.75.75 0 0 0 .75-.75V3" />
    </SvgRatio>
  )
}

export function IconUndo(props: ChromeIconProps) {
  return (
    <SvgRatio {...props}>
      <path d="M5.91026 4L2.5 7.14791L5.91026 10.8205" />
      <path d="M3.96154 7.41028H15.1636C18.5169 7.41028 21.3646 10.1484 21.4953 13.5C21.6334 17.0416 18.707 20.0769 15.1636 20.0769H6.88384" />
    </SvgRatio>
  )
}

export function IconRedo(props: ChromeIconProps) {
  return (
    <SvgRatio {...props}>
      <path d="M18.0897 4L21.5 7.14791L18.0897 10.8205" />
      <path d="M20.0385 7.41028H8.83636C5.4831 7.41028 2.63537 10.1484 2.5047 13.5C2.36657 17.0416 5.29296 20.0769 8.83636 20.0769H17.1162" />
    </SvgRatio>
  )
}

/** a pane's / a card's close (Docs: Styles pane, Navigation pane, Header & Footer) */
export function IconClose(props: ChromeIconProps) {
  return (
    <Svg {...props}>
      <path d="M3.5 3.5l9 9M12.5 3.5l-9 9" />
    </Svg>
  )
}

/** the AI sparkle the one-click AI menu rows carry (Docs: ribbon-ai-group.tsx) */
const AI_SPARKLE =
  'M17 14L17.2579 14.697C17.5961 15.611 17.7652 16.068 18.0986 16.4014C18.432 16.7348 18.889 16.9039 19.803 17.2421L20.5 17.5L19.803 17.7579C18.889 18.0961 18.432 18.2652 18.0986 18.5986C17.7652 18.932 17.5961 19.389 17.2579 20.303L17 21L16.7421 20.303C16.4039 19.389 16.2348 18.932 15.9014 18.5986C15.568 18.2652 15.111 18.0961 14.197 17.7579L13.5 17.5L14.197 17.2421C15.111 16.9039 15.568 16.7348 15.9014 16.4014C16.2348 16.068 16.4039 15.611 16.7421 14.697L17 14Z'

/** Genspark AI ▸ Summarize: a page of lines with the sparkle (Docs' AI menu row) */
export function IconAiSummarize(props: ChromeIconProps) {
  return (
    <SvgRatio {...props}>
      <path d="M13.88 21H12H6A1.5 1.5 0 0 1 4.5 19.5V4.5A1.5 1.5 0 0 1 6 3H18A1.5 1.5 0 0 1 19.5 4.5V9V12V13" />
      <path d="M8.00001 7H16" />
      <path d="M8.00007 10.2032H14.0001" />
      <path d="M8.00007 13.4062H12.0001" />
      <path d={AI_SPARKLE} />
    </SvgRatio>
  )
}

/**
 * Genspark AI ▸ Key Points: a bulleted list with the sparkle. Docs has no Key
 * Points; its Tidy row (stepped lines) does something else, so this is drawn
 * apart from it on the same 24 grid and line.
 */
export function IconAiKeyPoints(props: ChromeIconProps) {
  return (
    <SvgRatio {...props}>
      <path d="M9 5H20" />
      <path d="M9 10H17" />
      <path d="M9 15H11.5" />
      <circle cx="5" cy="5" r="1" fill="currentColor" stroke="none" />
      <circle cx="5" cy="10" r="1" fill="currentColor" stroke="none" />
      <circle cx="5" cy="15" r="1" fill="currentColor" stroke="none" />
      <path d={AI_SPARKLE} />
    </SvgRatio>
  )
}

/** a reply count beside a comment thread: the reply arrow, on IconClose's line */
export function IconReply(props: ChromeIconProps) {
  return (
    <Svg {...props}>
      <path d="M6 3.5 2.5 7 6 10.5" />
      <path d="M2.5 7h6.5a4.5 4.5 0 0 1 4.5 4.5V13" />
    </Svg>
  )
}

/** an empty upload slot's add mark, on IconClose's line */
export function IconPlus(props: ChromeIconProps) {
  return (
    <Svg {...props}>
      <path d="M8 2.5v11M2.5 8h11" />
    </Svg>
  )
}

/** a submenu row's ▸ / a next step (Docs: IconChevronRight, same path) */
export function IconChevronRight(props: ChromeIconProps) {
  return (
    <Svg {...props}>
      <path d="M 6 3.5 10.5 8 6 12.5" />
    </Svg>
  )
}

/** the check on a chosen menu row or a confirm button (Docs: IconCheck) */
export function IconCheck(props: ChromeIconProps) {
  return (
    <Svg {...props}>
      <path d="M2.8 8.6 6.2 12l7-7.5" />
    </Svg>
  )
}
