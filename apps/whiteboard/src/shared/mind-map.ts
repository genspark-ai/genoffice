import { VISIO_RE } from './visio'

export const MIND_MAP_EXTENSIONS = ['xmind', 'mm', 'opml'] as const
export const MIND_MAP_RE = /\.(xmind|mm|opml)$/i
export const MAX_MIND_MAP_BYTES = 16 * 1024 * 1024

/** What a file of another app opens as, a board not yet saved: nothing for a board's own file. */
export function importKind(path: string): 'visio' | 'mindMap' | undefined {
  return VISIO_RE.test(path) ? 'visio' : MIND_MAP_RE.test(path) ? 'mindMap' : undefined
}
