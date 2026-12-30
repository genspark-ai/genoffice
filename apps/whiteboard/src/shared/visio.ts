export const VISIO_EXTENSIONS = ['vsdx', 'vsdm'] as const
export const VISIO_RE = /\.(vsdx|vsdm)$/i
export const LEGACY_VISIO_RE = /\.vsd$/i
export const MAX_VISIO_BYTES = 512 * 1024 * 1024

export type VisioNoteKind = 'rotated' | 'pictures' | 'boxes' | 'truncated' | 'pages'

/** Something an import left out or drew differently, and how many times. */
export interface VisioNote {
  kind: VisioNoteKind | 'mindMap'
  count: number
}
