/** What the RTF reader collects before it is mapped onto the .doc writer's model. */
import type { FormattedLink, UnderlineKind } from '../formatting'
import type { PictureMediaType } from '../drawings'
import type { TablePosition } from '../tables'

export interface Chp {
  bold?: boolean
  italic?: boolean
  underline?: UnderlineKind
  strike?: boolean
  vertical?: 'superscript' | 'subscript'
  /** half-points; RTF's default is 24 */
  size: number
  color: number
  highlight: number
  caps?: boolean
  smallCaps?: boolean
  hidden?: boolean
  spacingTwips?: number
  scale?: number
  positionHalfPoints?: number
  /** the font the bytes of this run are decoded with */
  font?: number
  loch?: number
  dbch?: number
  charClass?: 'loch' | 'hich' | 'dbch'
  rtl?: boolean
  /** a list level stated its own size, rather than leaving the number to the paragraph */
  sizeSet?: boolean
  style?: number
  deleted?: boolean
  lang?: number
  langFarEast?: number
}

export interface BorderDraft {
  style: string
  /** twips */
  width: number
  /** twips */
  space: number
  color: number
}

export type Side = 'top' | 'left' | 'bottom' | 'right'

export interface TabDraft {
  position: number
  alignment: 'left' | 'center' | 'right' | 'decimal' | 'bar'
  leader?: 'dot' | 'hyphen' | 'underscore' | 'heavy' | 'middleDot'
}

export interface Pap {
  /** the side of the page, whichever way the paragraph runs */
  alignment?: 'left' | 'center' | 'right' | 'justify' | 'distribute'
  bidi?: boolean
  left: number
  right: number
  firstLine: number
  before: number
  after: number
  line: number
  lineMultiple: boolean
  tabs: TabDraft[]
  keep?: boolean
  keepNext?: boolean
  pageBreakBefore?: boolean
  borders: Partial<Record<Side, BorderDraft>>
  shading?: number
  style?: number
  inTable: boolean
  nesting: number
  list?: number
  listLevel: number
}

export interface PictureDraft {
  mediaType: PictureMediaType
  bytes: Uint8Array
  widthTwips: number
  heightTwips: number
}

export interface RunDraft {
  text: string
  chp: Chp
  link?: FormattedLink
  field?: string
  note?: { kind: 'footnote' | 'endnote'; id: number }
  picture?: PictureDraft
}

export interface ParaDraft {
  runs: RunDraft[]
  pap: Pap
  mark: Chp
  /** the literal number or bullet a writer stored beside the list reference */
  listText: RunDraft[]
}

export interface CellDef {
  right: number
  borders: Partial<Record<Side, BorderDraft>>
  shading?: number
  vertical?: 'center' | 'bottom'
  mergeFirst?: boolean
  merged?: boolean
  verticalMerge?: 'restart' | 'continue'
  padding: Partial<Record<Side, number>>
}

export interface RowDef {
  cells: CellDef[]
  gap: number
  left: number
  alignment?: 'center' | 'right'
  height?: number
  header: boolean
  cantSplit: boolean
  /** top, left, bottom, right, plus the lines between rows and between cells */
  borders: Partial<Record<Side | 'horizontal' | 'vertical', BorderDraft>>
  padding: Partial<Record<Side, number>>
  /** set when the table floats */
  position?: TablePosition
}

export interface CellDraft {
  paragraphs: ParaDraft[]
  /** nested tables keyed by the index of the paragraph that follows them */
  nested: Map<number, TableDraft[]>
}

export interface RowDraft {
  cells: CellDraft[]
  def: RowDef
}

export interface TableDraft {
  rows: RowDraft[]
}

export type BlockDraft =
  { kind: 'paragraph'; paragraph: ParaDraft } | { kind: 'table'; table: TableDraft }

export interface SectionProps {
  pageWidth: number
  pageHeight: number
  left: number
  right: number
  top: number
  bottom: number
  header: number
  footer: number
  gutter: number
  landscape: boolean
  columns: number
  columnSpace: number
  columnLine: boolean
  breakType?: 'continuous' | 'column' | 'nextPage' | 'evenPage' | 'oddPage'
  titlePage: boolean
  pageStart?: number
  pageRestart?: boolean
}

export type StorySlot =
  'oddHeader' | 'evenHeader' | 'firstHeader' | 'oddFooter' | 'evenFooter' | 'firstFooter'

export interface SectionDraft {
  props: SectionProps
  stories: Partial<Record<StorySlot, BlockDraft[]>>
  /** body blocks up to (not including) this index belong to the section */
  endBlock: number
}

export interface FontDraft {
  name: string
  charset?: number
  codepage?: number
  family: 'roman' | 'swiss' | 'modern' | 'script' | 'decorative' | 'auto'
  pitch: 'default' | 'fixed' | 'variable'
}

export interface StyleDraft {
  kind: 'paragraph' | 'character'
  name: string
  chp: Chp
  pap: Pap
}

export interface ListLevelDraft {
  startAt: number
  numberFormat: number
  alignment: 'left' | 'center' | 'right'
  legal: boolean
  noRestart: boolean
  /** as stored: a length character, then text with level indexes below 9 as placeholders */
  text: string
  follow: 'tab' | 'space' | 'nothing'
  left?: number
  firstLine?: number
  chp: Chp
  fontSet: boolean
}

export interface ListDraft {
  id: number
  simple: boolean
  levels: ListLevelDraft[]
}

export interface ListOverrideDraft {
  listId: number
  index: number
  startAt: Map<number, number>
}

export interface NoteDraft {
  kind: 'footnote' | 'endnote'
  id: number
  blocks: BlockDraft[]
}

export interface RtfDocument {
  blocks: BlockDraft[]
  sections: SectionDraft[]
  fonts: Map<number, FontDraft>
  defaultFont?: number
  /** index 0 is the automatic colour; undefined entries are automatic too */
  colors: Array<string | undefined>
  styles: Map<number, StyleDraft>
  lists: Map<number, ListDraft>
  overrides: Map<number, ListOverrideDraft>
  notes: NoteDraft[]
  defaultTab?: number
  farEast: boolean
  warnings: string[]
}
