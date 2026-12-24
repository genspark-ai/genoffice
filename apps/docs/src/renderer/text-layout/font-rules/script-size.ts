import { resolveDeclaredFace } from '../../font-resolve'
import { CJK_LETTERED_RE } from '../face-info'

// Word sizes a raised or lowered glyph by the OS/2 subscript size of the face that
// draws it (probe 2026-12-23); these faces state half an em.
const HALF_SIZE_FACES = new Set(['simsun', 'nsimsun', 'simhei', 'kaiti', 'fangsong', 'dengxian'])

/**
 * Share of its own size a raised or lowered run is drawn at. The Word export
 * of genoffice#3319 sets the scripts of 10.5pt runs in Times New Roman at
 * 7pt; the OS/2 subscript size of that face, Arial, Calibri and Cambria is
 * 0.65em.
 */
export const SCRIPT_SIZE_EM = 2 / 3

/** the size of a raised or lowered run: of the size it names, else of the text around it */
export function scriptSizeDecl(sizeHalfPoints?: number | null): string {
  const half = Number(sizeHalfPoints)
  return half > 0
    ? `font-size:${Math.round((half / 2) * SCRIPT_SIZE_EM * 100) / 100}pt`
    : `font-size:${Math.round(SCRIPT_SIZE_EM * 1000) / 1000}em`
}

/** share of the surrounding text a raised or lowered glyph of `face` is drawn at */
export function scriptFaceSizeEm(face: string | null | undefined): number {
  if (!face) return SCRIPT_SIZE_EM
  const key = (resolveDeclaredFace(face)?.canonical ?? '').replace(/\s+/g, '').toLowerCase()
  return HALF_SIZE_FACES.has(key) ? 0.5 : SCRIPT_SIZE_EM
}

export interface ScriptSizeRange {
  from: number
  to: number
  /** size relative to a span already at SCRIPT_SIZE_EM */
  scale: number
}

/** stretches of a raised or lowered run whose glyphs are not SCRIPT_SIZE_EM: each
 *  character is sized by the slot face that draws it (East Asian letters by the
 *  eastAsia face, the rest by the ascii face) */
export function scriptSizeRanges(
  text: string,
  faces: { ascii: string | null | undefined; eastAsia: string | null | undefined },
): ScriptSizeRange[] {
  const asciiEm = scriptFaceSizeEm(faces.ascii)
  const eaEm = scriptFaceSizeEm(faces.eastAsia)
  if (asciiEm === SCRIPT_SIZE_EM && eaEm === SCRIPT_SIZE_EM) return []
  const out: ScriptSizeRange[] = []
  for (let i = 0; i < text.length; i++) {
    const em = CJK_LETTERED_RE.test(text[i]) ? eaEm : asciiEm
    if (em === SCRIPT_SIZE_EM) continue
    const scale = Math.round((em / SCRIPT_SIZE_EM) * 10000) / 10000
    const last = out[out.length - 1]
    if (last && last.to === i && last.scale === scale) last.to = i + 1
    else out.push({ from: i, to: i + 1, scale })
  }
  return out
}
