import type { PmNode as DocumentJson } from './convert'
import type { ViewportModelBlock } from './viewport-editing'
import type { ViewportDecorations } from './viewport-decorations'
import type { LayoutBox, PictureFragment } from './viewport-fragments'

export interface ViewportTableCorner {
  height: number
  rows: Array<{ position: number; height: number; chrome: string }>
}

interface PositionedBlock extends ViewportModelBlock {
  box: LayoutBox
  /** Display offset applied by the natural-flow paragraph's CSS. */
  topShift?: number
  tableCellTypography?: string
  tableCorner?: ViewportTableCorner
  pictures?: PictureFragment[]
  hidden?: boolean
  tocLeaders?: readonly (number | null)[]
}

export interface ViewportContent {
  canvas: LayoutBox
  clip?: LayoutBox
  blocks: PositionedBlock[]
  decorations?: ViewportDecorations
  model?: {
    document: DocumentJson
    from: number
    to: number
  }
}
