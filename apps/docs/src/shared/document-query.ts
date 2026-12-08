import type { IMAGE_POSITION_BASES } from './op-contracts'

/** Revision-scoped address, valid only in its issuing live document generation. */
export interface DocsEngineTarget {
  kind?: 'block' | 'cell' | 'image' | 'section' | 'header' | 'footer' | 'textbox'
  documentId: string
  revision: number
  range: { from: number; to: number }
  expectedType: string
  expectedHtml?: string
  cell?: { row: number; col: number }
  address?: {
    section: number
    kind?: 'header' | 'footer'
    view?: 'default' | 'first' | 'even'
    textboxIndex?: number
  }
}

export interface DocsImageLayout {
  /** Saved layout extents in CSS px, before zoom, rotation or viewport fitting. */
  widthPx: number | null
  heightPx: number | null
  unit: 'px'
  mode: 'inline' | 'floating'
  wrap: string | null
  /** Standalone paragraph alignment, separate from floating anchor alignment. */
  align: 'left' | 'center' | 'right' | null
  /** Optional basis presets for floating layout. Check supportedOperations for write access. */
  positionBases?: ReadonlyArray<(typeof IMAGE_POSITION_BASES)[number]>
  position: {
    horizontal: {
      relativeTo: string
      offsetPx: number | null
      alignment: 'left' | 'center' | 'right' | null
    }
    vertical: {
      relativeTo: string
      offsetPx: number | null
      alignment: 'top' | 'center' | 'bottom' | null
    }
  } | null
}

export interface DocsQueryItem {
  target: DocsEngineTarget
  type: string
  blockIndex: number
  html: string
  complete: boolean
  supportedOperations: string[]
  mediaRef?: string
  imageLayout?: DocsImageLayout
  /** An image's containing block is a separate target, never implicit image-write authority. */
  carrierTarget?: DocsEngineTarget
  limitations?: Array<{
    operation: string
    code: 'protected_content' | 'not_editable'
    reason: string
  }>
  /** Restricted HTML is not a lossless reconstruction of authored OOXML. */
  projection?: { lossless: false; contentKinds: string[] }
  structures?: Array<{ id: string; kind: string; from: number; to: number }>
  structuresComplete?: boolean
  structuresPage?: { offset: number; complete: boolean; nextCursor?: string }
}

export interface DocsQueryResult {
  documentId: string
  revision: number
  page: { complete: boolean; nextCursor?: string }
  items: DocsQueryItem[]
}
