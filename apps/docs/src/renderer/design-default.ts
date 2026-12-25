import type {
  DrawingGrid,
  SectionSettings,
  StyleParaProps,
  ThemeColors,
  ThemeFonts,
  ThemeFormat,
} from '@genoffice/docx-engine'

/** Format > Document > Default…: the page setup new blank documents start with */
export interface PageDefault {
  /** margins as the layout uses them (the gutter folded in), twips */
  section: Pick<
    SectionSettings,
    | 'marginTop'
    | 'marginRight'
    | 'marginBottom'
    | 'marginLeft'
    | 'headerDist'
    | 'footerDist'
    | 'gutter'
    | 'gutterAtTop'
    | 'vAlign'
    | 'columns'
  >
  mirror: boolean
  titlePg: boolean
  evenOdd: boolean
}

/** Format > Font > Default…: the font the default paragraph style of new blank documents carries */
export interface FontDefault {
  latin?: string
  eastAsia?: string
  sizeHalfPoints?: number
  bold?: boolean
  italic?: boolean
  /** hex without '#' */
  color?: string
}

/** Design > Set as Default: the look new blank documents start with */
export interface DesignDefault {
  fonts?: ThemeFonts
  colors?: ThemeColors
  /** the theme's name and format scheme, when the look came from a whole theme */
  format?: ThemeFormat
  /** the document's styles as a style set: the w:style elements new documents take */
  styles?: string
  /** the default paragraph style's spacing */
  spacing?: { beforeTwips?: number; afterTwips: number; line: number }
  page?: PageDefault
  font?: FontDefault
  /** Paragraph > Set as Default: what the default paragraph style of new blank documents takes */
  paragraph?: StyleParaProps
  /** Drawing Grid > Default…: the grid new blank documents carry */
  drawingGrid?: DrawingGrid
}

const KEY = 'aidocs.designDefault'

export function loadDesignDefault(): DesignDefault | null {
  try {
    const raw = localStorage.getItem(KEY)
    const parsed: unknown = raw ? JSON.parse(raw) : null
    return parsed && typeof parsed === 'object' ? (parsed as DesignDefault) : null
  } catch {
    return null
  }
}

function store(value: DesignDefault): void {
  try {
    localStorage.setItem(KEY, JSON.stringify(value))
  } catch {
    /* storage unavailable: the default just does not stick */
  }
}

/** the look replaces the kept one; the kept page setup, font, paragraph and drawing grid stay */
export function saveDesignDefault(
  look: Omit<DesignDefault, 'page' | 'font' | 'paragraph' | 'drawingGrid'>,
): void {
  const kept = loadDesignDefault()
  store({
    ...look,
    ...(kept?.page ? { page: kept.page } : {}),
    ...(kept?.font ? { font: kept.font } : {}),
    ...(kept?.paragraph ? { paragraph: kept.paragraph } : {}),
    ...(kept?.drawingGrid ? { drawingGrid: kept.drawingGrid } : {}),
  })
}

/** the page setup replaces the kept one; the kept look stays */
export function savePageDefault(page: PageDefault): void {
  store({ ...loadDesignDefault(), page })
}

/** the font replaces the kept one; the kept look and page setup stay */
export function saveFontDefault(font: FontDefault): void {
  store({ ...loadDesignDefault(), font })
}

/**
 * The settings are laid over the kept ones, so a later default for the spacing
 * keeps an earlier direction. A cleared value (null, left-to-right) drops out:
 * the blank document has nothing there to remove. A kept w:jc right was the end
 * side of the right-to-left default, and goes with that direction.
 */
export function mergeParagraphDefault(
  kept: StyleParaProps | undefined,
  next: StyleParaProps,
): StyleParaProps {
  const merged: Record<string, unknown> = { ...kept, ...next }
  if (kept?.bidi && next.bidi === false && next.align === undefined && kept.align === 'right')
    delete merged.align
  if (next.lineSpacing !== undefined) delete merged.lineFixed
  else if (next.lineFixed) delete merged.lineSpacing
  for (const [key, value] of Object.entries(merged))
    if (value == null || (key === 'bidi' && value === false)) delete merged[key]
  return merged as StyleParaProps
}

export function saveParagraphDefault(next: StyleParaProps): void {
  const kept = loadDesignDefault()
  const paragraph = mergeParagraphDefault(kept?.paragraph, next)
  const { paragraph: _dropped, ...rest } = kept ?? {}
  store(Object.keys(paragraph).length > 0 ? { ...rest, paragraph } : rest)
}

/** the drawing grid replaces the kept one; everything else kept stays */
export function saveDrawingGridDefault(drawingGrid: DrawingGrid): void {
  store({ ...loadDesignDefault(), drawingGrid })
}
