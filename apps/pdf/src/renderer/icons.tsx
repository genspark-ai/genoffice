import type { ReactElement, ReactNode } from 'react'

// ── ribbon icons (aligned with slides' rb-big visual language) ──

/** Constant painted stroke instead of proportional scaling — same rule as the
 *  slides icons: ~1.5px lines at 20px+, ~1.25px on 13-19px glyphs, ~1.1px below.
 *  stroke-width is in 24-canvas units: units = painted-px × 24 / rendered-px. */
export function pinnedStroke(size: number): number {
  const painted = size >= 20 ? 1.5 : size >= 13 ? 1.25 : 1.1
  return (painted * 24) / size
}

export function Icon({
  size = 28,
  children,
}: {
  size?: number
  children: ReactNode
}): ReactElement {
  return (
    <svg
      width={size}
      height={size}
      viewBox="0 0 24 24"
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

export const IconThumbs = () => (
  <Icon>
    <rect x="4.5" y="5" width="6" height="6.5" rx="1" />
    <rect x="4.5" y="14" width="6" height="5" rx="1" />
    <path d="M14 6 L19.5 6 M14 10 L19.5 10 M14 15 L19.5 15 M14 18 L19.5 18" />
  </Icon>
)
export const IconHighlight = () => (
  <Icon>
    <path d="M6.04 15.09 L13.54 7.59 L16.63 10.68 L9.13 18.18 L6.04 18.18 L6.04 15.09 Z" />
    <path d="M13.54 6.71 L15.75 4.5 L18.84 7.59 L16.63 9.79" />
    <path d="M5.16 19.5 L17.51 19.5" strokeWidth={2.2} />
  </Icon>
)
export const IconUnderline = () => (
  <Icon>
    <path d="M7.56 4.5 L7.56 11.17 A 4.44 4.44 0 0 0 16.44 11.17 L16.44 4.5" />
    <path d="M5.89 19.5 L18.11 19.5" strokeWidth={1.85} />
  </Icon>
)
/** Wavy line: three quadratic humps, the squiggly-markup glyph */
export const IconSquiggly = () => (
  <Icon>
    <path d="M4.2 13.1 C5.7 10.4 7.2 10.4 8.7 13.1 C10.2 15.8 11.7 15.8 13.2 13.1 C14.7 10.4 16.2 10.4 17.7 13.1 C19.2 15.8 20.7 15.8 22.2 13.1" />
  </Icon>
)
export const IconStrike = () => (
  <Icon>
    <path d="M16.29 7.21 C15.72 5.52 14.03 4.5 12 4.5 C9.52 4.5 7.71 5.85 7.71 7.88 C7.71 9.46 8.73 10.36 10.65 10.93" />
    <path d="M8.62 16.91 C9.18 18.48 10.87 19.5 13.02 19.5 C15.5 19.5 17.41 18.26 17.41 16.12 C17.41 15.44 17.3 14.88 16.96 14.42" />
    <path d="M4.67 12.28 L19.33 12.28" strokeWidth={1.65} />
  </Icon>
)
export const IconEditText = () => (
  <Icon>
    <path d="M5 5.5 L14.5 5.5 M9.75 5.5 L9.75 15.5 M7.5 15.5 L12 15.5" />
    <path d="M16.7 10.3 L19.7 13.3 L13.4 19.6 L10.4 20.1 L10.9 17.1 Z" />
  </Icon>
)
export const IconInk = () => (
  <Icon>
    <path d="M16.15 4.85 L19.15 7.85 L8.9 18.1 L4.9 19.1 L5.9 15.1 Z" />
    <path d="M14.15 6.85 L17.15 9.85" />
  </Icon>
)
export const IconEraser = () => (
  <Icon>
    <path d="M 13.71 4.72 L 19.28 10.29 L 11.14 18.42 H 7.51 L 4.72 15.64 a 1.5 1.5 0 0 1 0 -2.14 Z" />
    <path d="M 9.22 9.22 L 14.78 14.78" />
    <path d="M 11.14 18.42 H 19.49" />
  </Icon>
)
export const IconRect = () => (
  <Icon>
    <rect x="4.5" y="6.64" width="15" height="10.71" rx="1.07" />
  </Icon>
)
export const IconEllipse = () => (
  <Icon>
    <ellipse cx="12" cy="12" rx="7.5" ry="5.57" />
  </Icon>
)
export const IconArrow = () => (
  <Icon>
    <path d="M4.5 19.2 L19.5 4.8" />
    <path d="M12.9 4.8 L19.5 4.8 L19.5 11.4" />
  </Icon>
)
export const IconNote = () => (
  <Icon>
    <path d="M4.5 5.57 L19.5 5.57 L19.5 15.21 L10.93 15.21 L6.64 18.43 L6.64 15.21 L4.5 15.21 Z" />
    <path d="M8.25 9.32 L15.75 9.32 M8.25 12 L13.07 12" />
  </Icon>
)
/** Insertion mark: the proofreader's caret wedge */
export const IconCaret = () => (
  <Icon>
    <path d="M5.8 16.2 L12 9.4 L18.2 16.2" />
  </Icon>
)
/** Regular pentagon outline */
export const IconPolygon = () => (
  <Icon>
    <path d="M12 4.2 L19.6 9.7 L16.7 18.7 L7.3 18.7 L4.4 9.7 Z" />
  </Icon>
)
export const IconSign = () => (
  <Icon>
    <path d="M5.5 15.1 C7.8 12.3 9.5 9 9.2 7 C9 5.7 7.9 5.9 7.6 7.4 C7.2 9.6 8.6 13.4 10.5 14.9 C12 16.1 13.9 15.3 14.7 13.8 C15.1 13 15.9 13 16.3 13.8 C16.7 14.7 17.7 15 18.5 14.4" />
    <path d="M4.75 18.6 L19.25 18.6" />
  </Icon>
)
/** Certificate signing: a seal with ribbon tails */
export const IconCertSign = () => (
  <Icon>
    <circle cx="12" cy="9.3" r="4.86" />
    <path d="M 9.41 9.41 L 11.14 11.14 L 14.81 7.46" />
    <path d="M 8.76 13.51 L 7.14 20.1 L 12 17.83 L 16.86 20.1 L 15.24 13.51" />
  </Icon>
)
/** Bates numbering: a # with a page corner */
export const IconBates = () => (
  <Icon>
    <path d="M9 5 L7 19 M13 5 L11 19 M6.5 9 L17.5 9 M5.8 14 L16.8 14" />
  </Icon>
)
/** Measurement: a ruler with tick marks */
export const IconMeasure = () => (
  <Icon>
    <rect x="3.5" y="9" width="17" height="7" rx="1" />
    <path d="M7.5 9 V12 M12 9 V13.5 M16.5 9 V12" />
  </Icon>
)
/** Signature panel: a shield with a check mark */
export const IconSignatures = () => (
  <Icon>
    <path d="M12 4 L18.5 6.4 V11.4 C18.5 15 15.9 18 12 19.6 C8.1 18 5.5 15 5.5 11.4 V6.4 Z" />
    <path d="M9.2 11.8 L11.2 13.8 L15 9.9" />
  </Icon>
)
/** Document protection: a padlock */
export const IconProtect = () => (
  <Icon>
    <rect x="5.5" y="10.5" width="13" height="8.5" rx="1.5" />
    <path d="M8.5 10.5 V7.75 A3.5 3.5 0 0 1 15.5 7.75 V10.5" />
    <path d="M12 13.75 V16.25" />
  </Icon>
)
export const IconPreviousField = () => (
  <Icon>
    <rect x="6" y="4.5" width="12" height="15" rx="1.5" />
    <path d="M14.5 8 L10.5 12 L14.5 16" />
  </Icon>
)
export const IconNextField = () => (
  <Icon>
    <rect x="6" y="4.5" width="12" height="15" rx="1.5" />
    <path d="M9.5 8 L13.5 12 L9.5 16" />
  </Icon>
)
export const IconCompleteForm = () => (
  <Icon>
    <rect x="5.02" y="5.49" width="13.95" height="13.02" rx="1.4" />
    <path d="M 8.28 12 L 10.88 14.6 L 16.19 9.21" />
  </Icon>
)
export const IconFormAiFill = () => (
  <Icon>
    <path d="M5 4.5 H15 L19 8.5 V19.5 H5 Z" />
    <path d="M8 11 H13 M8 14.5 H11.5" />
    <path d="M17 12.5 L17.7 14.3 L19.5 15 L17.7 15.7 L17 17.5 L16.3 15.7 L14.5 15 L16.3 14.3 Z" />
  </Icon>
)
export const IconFormText = () => (
  <Icon>
    <path d="M5 6 H19 M12 6 V19 M8.5 19 H15.5" />
  </Icon>
)
export const IconFormCheck = () => (
  <Icon>
    <path d="M4.5 12.5 L9.5 17.5 L19.5 6.5" />
  </Icon>
)
export const IconFieldText = () => (
  <Icon>
    <rect x="3.5" y="7" width="17" height="10" rx="1.5" />
    <path d="M7 10.5 H12 M9.5 10.5 V14" />
    <path d="M15.5 10 V14.5" strokeDasharray="1.2 1.6" />
  </Icon>
)
export const IconFieldCheckbox = () => (
  <Icon>
    <rect x="5" y="5" width="14" height="14" rx="2" />
    <path d="M8.5 12 L11 14.5 L15.5 9.5" />
  </Icon>
)
export const IconFieldSignature = () => (
  <Icon>
    <rect x="4.18" y="6.02" width="15.64" height="11.96" rx="1.38" strokeDasharray="2 1.6" />
    <path d="M 6.94 14.3 C 8.32 11.54 9.24 9.7 9.42 9.06 C 9.61 9.79 9.61 12 10.9 13.47 C 11.82 14.48 12.92 13.47 13.47 12.74 C 13.84 12.28 14.3 12.46 14.58 13.01 C 14.94 13.75 15.86 14.12 17.06 13.38" />
  </Icon>
)
export const IconFieldDate = () => (
  <Icon>
    <rect x="4.78" y="6.48" width="14.45" height="11.9" rx="1.27" />
    <path d="M 4.78 9.88 H 19.23 M 8.6 4.78 V 7.75 M 15.4 4.78 V 7.75" />
    <path d="M 7.75 12.85 H 9.45 M 11.15 12.85 H 12.85 M 14.55 12.85 H 16.25 M 7.75 15.4 H 9.45 M 11.15 15.4 H 12.85" />
  </Icon>
)
export const IconFieldRadio = () => (
  <Icon>
    <circle cx="12" cy="12" r="7.5" />
    <circle cx="12" cy="12" r="3" fill="currentColor" />
  </Icon>
)
export const IconFieldChoice = () => (
  <Icon>
    <rect x="3.5" y="7" width="17" height="10" rx="1.5" />
    <path d="M7 12 H12" />
    <path d="M15 10.5 L17 13.5 L19 10.5" />
  </Icon>
)
export const IconFieldDetect = () => (
  <Icon>
    <path d="M 5.12 8.56 V 6.41 A 1.29 1.29 0 0 1 6.41 5.12 H 8.56 M 15.44 5.12 H 17.59 A 1.29 1.29 0 0 1 18.88 6.41 V 8.56 M 18.88 15.44 V 17.59 A 1.29 1.29 0 0 1 17.59 18.88 H 15.44 M 8.56 18.88 H 6.41 A 1.29 1.29 0 0 1 5.12 17.59 V 15.44" />
    <rect x="8.13" y="9.85" width="7.74" height="4.3" rx="0.86" />
  </Icon>
)
export const IconFieldArrange = () => (
  <Icon>
    <path d="M4 3.5 V20.5" />
    <rect x="7" y="6" width="13" height="4.5" rx="1" />
    <rect x="7" y="13.5" width="8" height="4.5" rx="1" />
  </Icon>
)
export const IconFieldKeep = () => (
  <Icon>
    <rect x="4.52" y="4.96" width="9.68" height="6.16" rx="1.32" />
    <rect x="9.8" y="12.88" width="9.68" height="6.16" rx="1.32" />
    <path d="M 16.4 7.16 H 19.48 M 17.94 5.62 V 8.7" />
  </Icon>
)
export const IconFieldPreview = () => (
  <Icon>
    <path d="M2.5 12 C5 7.5 8.3 5.5 12 5.5 C15.7 5.5 19 7.5 21.5 12 C19 16.5 15.7 18.5 12 18.5 C8.3 18.5 5 16.5 2.5 12 Z" />
    <circle cx="12" cy="12" r="3" />
  </Icon>
)
export const IconFormCross = () => (
  <Icon>
    <path d="M6 6 L18 18 M18 6 L6 18" />
  </Icon>
)
export const IconExportImg = () => (
  <Icon>
    <rect x="4.5" y="6.75" width="15" height="10.5" rx="1" />
    <circle cx="9" cy="10.55" r="1.2" />
    <path d="M4.8 14.95 L9 11.75 L12.4 14.35 L15 12.35 L19.2 15.75" />
  </Icon>
)
export const IconConvertPdf = () => (
  <Icon>
    <path d="M5.6 9.6 A 7.1 7.1 0 0 1 18.1 7.7" />
    <path d="M18.4 4.3 L18.4 7.9 L14.8 7.9" />
    <path d="M18.4 14.4 A 7.1 7.1 0 0 1 5.9 16.3" />
    <path d="M5.6 19.7 L5.6 16.1 L9.2 16.1" />
  </Icon>
)
export const IconInsertImage = () => (
  <Icon>
    <rect x="4.5" y="6" width="11.5" height="9.5" rx="1" />
    <circle cx="8" cy="9.2" r="1.1" />
    <path d="M4.8 13.6 L8 11.2 L11 13.4 L13.2 11.8 L15.8 13.9" />
    <path d="M18.6 13.4 V19 M15.8 16.2 H21.4" />
  </Icon>
)
export const IconEditImage = () => (
  <Icon>
    <rect x="4.5" y="6" width="12.5" height="10" rx="1" />
    <circle cx="8.3" cy="9.4" r="1.1" />
    <path d="M4.8 14 L8.3 11.4 L11.5 13.7 L13.8 12" />
    <path d="M14.2 18.9 L19.7 13.4 A1.06 1.06 0 0 0 18.2 11.9 L12.7 17.4 L12.2 19.4 Z" />
  </Icon>
)
export const IconHand = () => (
  <Icon>
    <path d="M8.5 12.5 V6.2 a1.3 1.3 0 0 1 2.6 0 V11 M11.1 10.5 V5 a1.3 1.3 0 0 1 2.6 0 V11 M13.7 10.8 V6.2 a1.3 1.3 0 0 1 2.6 0 V12 M16.3 11.5 V8.6 a1.3 1.3 0 0 1 2.6 0 V14.5 a5.5 5.5 0 0 1-5.5 5.5 h-1.2 a5 5 0 0 1-4.1-2.1 L5.4 14 a1.3 1.3 0 0 1 2.1-1.5 l1 1.3" />
  </Icon>
)
/** "Select region for AI" (genoffice#3161): a dashed region with a spark in its corner */
export const IconAiRegion = () => (
  <Icon>
    <path d="M 5.25 8.4 V 6.15 a 0.9 0.9 0 0 1 0.9 -0.9 H 8.4 M 11.1 5.25 h 1.8 M 15.6 5.25 h 2.25 a 0.9 0.9 0 0 1 0.9 0.9 V 8.4 M 18.75 11.1 v 1.8 M 5.25 11.1 v 1.8 M 5.25 15.6 v 2.25 a 0.9 0.9 0 0 0 0.9 0.9 H 8.4 M 11.1 18.75 h 1.8" />
    <path d="M 16.95 14.25 l 0.72 1.53 l 1.53 0.72 l -1.53 0.72 l -0.72 1.53 l -0.72 -1.53 l -1.53 -0.72 l 1.53 -0.72 Z" />
  </Icon>
)
export const IconLineWidth = () => (
  <Icon>
    <path d="M5 6.5 H19" strokeWidth="1" />
    <path d="M5 11 H19" strokeWidth="2" />
    <path d="M5 16.75 H19" strokeWidth="3.5" />
  </Icon>
)
export const IconNight = () => (
  <Icon>
    <path d="M19.5 13.48 A 7.58 7.58 0 0 1 10.52 4.5 A 7.58 7.58 0 1 0 19.5 13.48 Z" />
  </Icon>
)
export const IconSpread = () => (
  <Icon>
    <rect x="4.5" y="6" width="6.5" height="12" rx="1" />
    <rect x="13" y="6" width="6.5" height="12" rx="1" />
  </Icon>
)
export const IconSinglePage = () => (
  <Icon>
    <rect x="6.81" y="4.5" width="10.38" height="15" rx="1.15" />
  </Icon>
)
export const IconWatermark = () => (
  <Icon>
    <rect x="5.02" y="5.53" width="13.95" height="12.95" rx="1" />
    <path d="M 8.01 15.49 L 15.49 8.01" />
    <path d="M 8.01 11.5 L 11.5 8.01 M 12.5 15.49 L 15.99 12" />
  </Icon>
)
export const IconProps = () => (
  <Icon>
    <circle cx="12" cy="12" r="7.5" />
    <path d="M12 10.96 L12 15.65" />
    <circle cx="12" cy="8.46" r="0.94" fill="currentColor" stroke="none" />
  </Icon>
)
export const IconRotateL = () => (
  <Icon>
    <path d="M8.28 10.3 L4.53 10.3 L4.53 6.55" />
    <path d="M4.75 9.98 A 7.5 7.5 0 1 1 4.53 12.98" />
  </Icon>
)
export const IconRotateR = () => (
  <Icon>
    <path d="M15.72 10.3 L19.47 10.3 L19.47 6.55" />
    <path d="M19.25 9.98 A 7.5 7.5 0 1 0 19.47 12.98" />
  </Icon>
)
export const IconDeletePage = () => (
  <Icon>
    <path d="M7.7 4.5 H13.7 L17.2 8 V18.5 A1 1 0 0 1 16.2 19.5 H7.7 A1 1 0 0 1 6.7 18.5 V5.5 A1 1 0 0 1 7.7 4.5 Z" />
    <path d="M13.7 4.5 V8 H17.2" />
    <path d="M9.7 11.75 L14.2 16.25 M14.2 11.75 L9.7 16.25" />
  </Icon>
)
export const IconExtract = () => (
  <Icon>
    <path d="M7.2 4.5 H13.2 L16.7 8 V11.5" />
    <path d="M6.2 5.5 V18.5 A1 1 0 0 0 7.2 19.5 H11.2" />
    <path d="M14.95 13.5 V19 M12.2 16.5 L14.95 19.25 L17.7 16.5" />
  </Icon>
)
export const IconInsertPdf = () => (
  <Icon>
    <path d="M7.7 4.5 H13.7 L17.2 8 V18.5 A1 1 0 0 1 16.2 19.5 H7.7 A1 1 0 0 1 6.7 18.5 V5.5 A1 1 0 0 1 7.7 4.5 Z" />
    <path d="M13.7 4.5 V8 H17.2" />
    <path d="M11.95 11 V17 M8.95 14 H14.95" />
  </Icon>
)
export const IconInsertBlank = () => (
  <Icon>
    <rect x="6.7" y="4.5" width="10.5" height="15" rx="1" strokeDasharray="2.2 1.8" />
    <path d="M11.95 9.5 V14.5 M9.45 12 H14.45" />
  </Icon>
)
export const IconRotateAll = () => (
  <Icon>
    <rect x="8.5" y="8.5" width="7" height="9" rx="0.8" />
    <path d="M6.2 6.2 A 8.2 8.2 0 0 1 17.8 6.2" />
    <path d="M17.8 3.4 L17.8 6.4 L14.8 6.4" />
    <path d="M17.8 17.8 A 8.2 8.2 0 0 1 6.2 17.8" />
    <path d="M6.2 20.6 L6.2 17.6 L9.2 17.6" />
  </Icon>
)
export const IconReverse = () => (
  <Icon>
    <path d="M9 5.5 L9 18 M6.5 8 L9 5.5 L11.5 8" />
    <path d="M15 6 L15 18.5 M12.5 16 L15 18.5 L17.5 16" />
  </Icon>
)
export const IconSplitPdf = () => (
  <Icon>
    <rect x="4.5" y="6.5" width="6.2" height="11" rx="0.8" />
    <rect x="13.3" y="6.5" width="6.2" height="11" rx="0.8" />
    <path d="M12 4.6 V7 M12 9.4 V11.8 M12 14.2 V16.6 M12 19 V19.4" />
  </Icon>
)
export const IconMergePdf = () => (
  <Icon>
    <path d="M4.5 6.5 H8.5 V17.5 H4.5 Z" />
    <path d="M15.5 6.5 H19.5 V17.5 H15.5 Z" />
    <path d="M10 9 L12 12 L10 15 M14 9 L12 12 L14 15" />
  </Icon>
)
export const IconMergePages = () => (
  <Icon>
    <rect x="5.49" y="5.02" width="13.02" height="13.95" rx="0.93" />
    <path d="M 12 5.02 V 18.98 M 5.49 12 H 18.51" />
  </Icon>
)

export const IconReplacePages = () => (
  <Icon>
    <rect x="4.5" y="7.5" width="9" height="12" rx="1" />
    <rect x="10.5" y="4.5" width="9" height="12" rx="1" strokeDasharray="2.2 1.8" />
  </Icon>
)
export const IconSplitPages = () => (
  <Icon>
    <rect x="5.49" y="5.02" width="13.02" height="13.95" rx="0.93" />
    <path d="M 12 5.02 V 18.98" strokeDasharray="2.2 1.8" />
    <path d="M 8.47 12 L 6.23 12 M 6.98 10.88 L 5.86 12 L 6.98 13.12 M 15.53 12 L 17.77 12 M 17.02 10.88 L 18.14 12 L 17.02 13.12" />
  </Icon>
)
export const IconCropPages = () => (
  <Icon>
    <path d="M7.5 4.5 V16.5 H19.5" />
    <path d="M4.5 7.5 H16.5 V19.5" />
  </Icon>
)
export const IconPageSize = () => (
  <Icon>
    <rect x="5.25" y="5.25" width="13.5" height="13.5" rx="0.9" />
    <rect x="8.85" y="8.85" width="6.3" height="8.1" rx="0.72" strokeDasharray="2 1.6" />
  </Icon>
)
export const IconFitWidth = () => (
  <Icon>
    <path d="M4.5 5.57 L4.5 18.43 M19.5 5.57 L19.5 18.43" />
    <path d="M7.71 12 L16.29 12 M10.07 9.64 L7.71 12 L10.07 14.36 M13.93 9.64 L16.29 12 L13.93 14.36" />
  </Icon>
)
export const IconFitPage = () => (
  <Icon>
    <rect x="7" y="4.5" width="10" height="15" rx="1" />
    <path d="M12 8 L12 16 M9.8 10.2 L12 8 L14.2 10.2 M9.8 13.8 L12 16 L14.2 13.8" />
  </Icon>
)
export const IconOutline = () => (
  <Icon>
    <path d="M4.84 4.78 L19.5 4.78 M8.22 9.29 L19.5 9.29 M8.22 13.8 L19.5 13.8 M11.61 18.32 L19.5 18.32" />
    <circle cx="5.4" cy="9.29" r="0.9" fill="currentColor" stroke="none" />
    <circle cx="5.4" cy="13.8" r="0.9" fill="currentColor" stroke="none" />
    <circle cx="8.79" cy="18.32" r="0.9" fill="currentColor" stroke="none" />
  </Icon>
)
export const IconDrawColor = () => (
  <Icon>
    <path d="M12 4.5 C14.2 7.3 17.25 9.2 17.25 12.4 C17.25 15.4 14.9 17.5 12 17.5 C9.1 17.5 6.75 15.4 6.75 12.4 C6.75 9.2 9.8 7.3 12 4.5 Z" />
  </Icon>
)
/* dropdown chevron, same glyph as slides' RbCaret */
export const RbCaret = () => (
  <svg className="rb-caret" width="10" height="10" viewBox="0 0 24 24" fill="none" aria-hidden>
    <path
      d="M5.5 9.25 12 15.75l6.5-6.5"
      stroke="currentColor"
      strokeWidth="2.6"
      strokeLinecap="round"
      strokeLinejoin="round"
    />
  </svg>
)
export const IconSearch = () => (
  <Icon>
    <circle cx="10.61" cy="10.61" r="6.11" />
    <path d="M15.28 15.28 L19.5 19.5" />
  </Icon>
)
export const IconPrint = () => (
  <Icon>
    <path d="M7.71 8.79 L7.71 4.5 L16.29 4.5 L16.29 8.79" />
    <rect x="5.04" y="8.79" width="13.93" height="6.96" rx="1.07" />
    <path d="M7.71 13.07 L16.29 13.07 L16.29 19.5 L7.71 19.5 Z" />
  </Icon>
)
/** Design-supplied glyphs on the 1:16 stroke:canvas ratio (24-canvas / 1.5 stroke),
 *  geometry shared with docs/slides/sheets. */
export const IconRatio = ({ size = 16, children }: { size?: number; children: ReactNode }) => (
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
export const IconUndo = () => (
  <IconRatio>
    <path d="M5.91026 4L2.5 7.14791L5.91026 10.8205" />
    <path d="M3.96154 7.41028H15.1636C18.5169 7.41028 21.3646 10.1484 21.4953 13.5C21.6334 17.0416 18.707 20.0769 15.1636 20.0769H6.88384" />
  </IconRatio>
)
export const IconRedo = () => (
  <IconRatio>
    <path d="M18.0897 4L21.5 7.14791L18.0897 10.8205" />
    <path d="M20.0385 7.41028H8.83636C5.4831 7.41028 2.63537 10.1484 2.5047 13.5C2.36657 17.0416 5.29296 20.0769 8.83636 20.0769H17.1162" />
  </IconRatio>
)
export const IconSave = () => (
  <IconRatio>
    <path d="M19 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11l5 5v11a2 2 0 0 1-2 2z" />
    <path d="M17 21v-8H7v8" />
    <path d="M7 3v5h8V3" />
  </IconRatio>
)

// ── selection-popup icons (14px; bring-forward / send-backward / trash) ──

export const IconLayerUp = () => (
  <Icon size={18}>
    <rect x="9.5" y="4.5" width="10" height="10" rx="1" />
    <path d="M14.5 19.5 H5.5 A1 1 0 0 1 4.5 18.5 V9.5" />
  </Icon>
)
export const IconLayerDown = () => (
  <Icon size={18}>
    <rect x="4.5" y="9.5" width="10" height="10" rx="1" />
    <path d="M9.5 4.5 H18.5 A1 1 0 0 1 19.5 5.5 V14.5" />
  </Icon>
)
export const IconTrash = () => (
  <Icon size={18}>
    <path d="M4.5 6.5 H19.5" />
    <path d="M9 6.5 V5 A1 1 0 0 1 10 4 H14 A1 1 0 0 1 15 5 V6.5" />
    <path d="M6.5 6.5 L7.3 18.6 A1.4 1.4 0 0 0 8.7 19.9 H15.3 A1.4 1.4 0 0 0 16.7 18.6 L17.5 6.5" />
    <path d="M10.2 10 V16 M13.8 10 V16" />
  </Icon>
)
export const IconRotateCw = () => (
  <Icon size={18}>
    <path d="M18.5 8.5 A7.5 7.5 0 1 0 19.5 12" />
    <path d="M19 4 V8.5 H14.5" />
  </Icon>
)
export const IconRotateCcw = () => (
  <Icon size={18}>
    <path d="M5.5 8.5 A7.5 7.5 0 1 1 4.5 12" />
    <path d="M5 4 V8.5 H9.5" />
  </Icon>
)
export const IconSwapImage = () => (
  <Icon size={18}>
    <rect x="4" y="6.5" width="11" height="11" rx="1" />
    <circle cx="7.5" cy="10" r="1.2" />
    <path d="M4.5 16 L8.5 12.5 L11 15 L12.5 13.5 L15 16" />
    <path d="M17 4.5 H19 A1 1 0 0 1 20 5.5 V13" />
    <path d="M18.2 11.2 L20 13 L21.8 11.2" />
  </Icon>
)
export const IconFlipH = () => (
  <Icon size={18}>
    <path d="M12 3.5 V20.5" strokeDasharray="2.6 2.2" />
    <path d="M8.5 7 V17 L3.5 17 Z" />
    <path d="M15.5 7 V17 L20.5 17 Z" />
  </Icon>
)
export const IconFlipV = () => (
  <Icon size={18}>
    <path d="M3.5 12 H20.5" strokeDasharray="2.6 2.2" />
    <path d="M7 8.5 H17 L17 3.5 Z" />
    <path d="M7 15.5 H17 L17 20.5 Z" />
  </Icon>
)
export const IconCrop = () => (
  <Icon size={18}>
    <path d="M7 3.5 V17 H20.5" />
    <path d="M3.5 7 H17 V20.5" />
  </Icon>
)
export const IconCutout = () => (
  <Icon size={18}>
    <path d="M13.5 6.5 L17.5 10.5 L8 20 H4 V16 Z" />
    <path d="M16 4 L20 8" />
    <path d="M18.5 12.5 L19.4 14.6 L21.5 15.5 L19.4 16.4 L18.5 18.5 L17.6 16.4 L15.5 15.5 L17.6 14.6 Z" />
  </Icon>
)
export const IconOpacity = () => (
  <Icon size={18}>
    <path d="M12 3.5 C12 3.5 5.5 10 5.5 14.5 A6.5 6.5 0 0 0 18.5 14.5 C18.5 10 12 3.5 12 3.5 Z" />
    <path d="M12 18.2 A3.7 3.7 0 0 1 8.3 14.5" />
  </Icon>
)

/** One-click AI feature glyphs (same 24-canvas/1.5-stroke artwork as the docs ribbon) */
export const IconAiSummarize = () => (
  <svg
    viewBox="0 0 24 24"
    fill="none"
    stroke="currentColor"
    strokeWidth="1.5"
    strokeLinecap="round"
    strokeLinejoin="round"
    aria-hidden
  >
    <path d="M13.875 21H12H6.5C5.39543 21 4.5 20.1046 4.5 19V5C4.5 3.89543 5.39543 3 6.5 3H17.5C18.6046 3 19.5 3.89543 19.5 5V9V12V13" />
    <path d="M8.00001 7H16" />
    <path d="M8.00007 10.2032H14.0001" />
    <path d="M8.00007 13.4062H12.0001" />
    <path
      d="M17 14L17.2579 14.697C17.5961 15.611 17.7652 16.068 18.0986 16.4014C18.432 16.7348 18.889 16.9039 19.803 17.2421L20.5 17.5L19.803 17.7579C18.889 18.0961 18.432 18.2652 18.0986 18.5986C17.7652 18.932 17.5961 19.389 17.2579 20.303L17 21L16.7421 20.303C16.4039 19.389 16.2348 18.932 15.9014 18.5986C15.568 18.2652 15.111 18.0961 14.197 17.7579L13.5 17.5L14.197 17.2421C15.111 16.9039 15.568 16.7348 15.9014 16.4014C16.2348 16.068 16.4039 15.611 16.7421 14.697L17 14Z"
      strokeLinejoin="round"
    />
  </svg>
)
export const IconAiKeyPoints = () => (
  <svg
    viewBox="0 0 24 24"
    fill="none"
    stroke="currentColor"
    strokeWidth="1.5"
    strokeLinecap="round"
    strokeLinejoin="round"
    aria-hidden
  >
    <path d="M4 5H20" />
    <path d="M4 9H16" />
    <path d="M4 13H11" />
    <path d="M4 17H10" />
    <path
      d="M17 14L17.2579 14.697C17.5961 15.611 17.7652 16.068 18.0986 16.4014C18.432 16.7348 18.889 16.9039 19.803 17.2421L20.5 17.5L19.803 17.7579C18.889 18.0961 18.432 18.2652 18.0986 18.5986C17.7652 18.932 17.5961 19.389 17.2579 20.303L17 21L16.7421 20.303C16.4039 19.389 16.2348 18.932 15.9014 18.5986C15.568 18.2652 15.111 18.0961 14.197 17.7579L13.5 17.5L14.197 17.2421C15.111 16.9039 15.568 16.7348 15.9014 16.4014C16.2348 16.068 16.4039 15.611 16.7421 14.697L17 14Z"
      strokeLinejoin="round"
    />
  </svg>
)

export function IconComments({ size = 16 }: { size?: number }): ReactElement {
  return (
    <Icon size={size}>
      <path d="M21 11.5a8.38 8.38 0 0 1-.9 3.8 8.5 8.5 0 0 1-7.6 4.7 8.38 8.38 0 0 1-3.8-.9L3 21l1.9-5.7a8.38 8.38 0 0 1-.9-3.8 8.5 8.5 0 0 1 4.7-7.6 8.38 8.38 0 0 1 3.8-.9h.5a8.48 8.48 0 0 1 8 8v.5Z" />
    </Icon>
  )
}

// ── password dialog (Lucide eye / eye-off / alert, shared DS field icons) ──

export function IconEye({ size = 16 }: { size?: number }): ReactElement {
  return (
    <Icon size={size}>
      <path d="M2 12s3-7 10-7 10 7 10 7-3 7-10 7-10-7-10-7Z" />
      <circle cx="12" cy="12" r="3" />
    </Icon>
  )
}

export function IconEyeOff({ size = 16 }: { size?: number }): ReactElement {
  return (
    <Icon size={size}>
      <path d="M9.88 9.88a3 3 0 1 0 4.24 4.24" />
      <path d="M10.73 5.08A10.43 10.43 0 0 1 12 5c7 0 10 7 10 7a13.16 13.16 0 0 1-1.67 2.68" />
      <path d="M6.61 6.61A13.526 13.526 0 0 0 2 12s3 7 10 7a9.74 9.74 0 0 0 5.39-1.61" />
      <path d="M2 2l20 20" />
    </Icon>
  )
}

export function IconAlert({ size = 13 }: { size?: number }): ReactElement {
  return (
    <Icon size={size}>
      <circle cx="12" cy="12" r="10" />
      <path d="M12 8v4" />
      <path d="M12 16h.01" />
    </Icon>
  )
}

export function IconLink({ size = 16 }: { size?: number }): ReactElement {
  return (
    <Icon size={size}>
      <path d="M10 13a5 5 0 0 0 7.54.54l3-3a5 5 0 0 0-7.07-7.07l-1.72 1.71" />
      <path d="M14 11a5 5 0 0 0-7.54-.54l-3 3a5 5 0 0 0 7.07 7.07l1.71-1.71" />
    </Icon>
  )
}
