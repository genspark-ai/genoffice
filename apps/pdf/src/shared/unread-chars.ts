/** Glyphs the page view's extractor could not decode: pdf.js yields U+0000 for a
    glyph the font's ToUnicode leaves out (or drops it), U+FFFD for an undecodable
    one. Line breaks and tabs are whitespace, not unread glyphs. */
// eslint-disable-next-line no-control-regex -- control chars are exactly what it matches
export const UNREAD_CHAR = /^[\u0000-\u0008\u000b\u000c\u000e-\u001f�]$/

/** How far ahead the engine may carry glyphs the page view dropped outright */
const MAX_DROPPED_RUN = 2

/**
 * The page view's text of a run with its unread glyphs filled from the engine's
 * reading of the same run: an unread char takes the engine's char at that place,
 * and a glyph the view dropped outright (at most two in a row) is put back where the
 * engine reads it. The view's own whitespace and line breaks stay as they are.
 * Null when the two readings do not line up that way — then they are not the
 * same run, or differ in more than unread glyphs.
 */
export function repairUnread(view: string, engine: string): string | null {
  const eng = [...engine].filter((c) => !/\s/.test(c))
  let k = 0
  let out = ''
  let changed = false
  for (const ch of view) {
    if (/\s/.test(ch)) {
      out += ch
      continue
    }
    if (UNREAD_CHAR.test(ch)) {
      if (k >= eng.length) return null
      out += eng[k++]
      changed = true
      continue
    }
    if (eng[k] === ch) {
      out += ch
      k++
      continue
    }
    // Glyphs the view dropped: the engine reads one or two more before this char
    let skip = 1
    while (skip <= MAX_DROPPED_RUN && eng[k + skip] !== ch) skip++
    if (skip > MAX_DROPPED_RUN || k + skip >= eng.length) return null
    out += eng.slice(k, k + skip).join('') + ch
    k += skip + 1
    changed = true
  }
  const rest = eng.length - k
  if (rest > MAX_DROPPED_RUN) return null
  if (rest > 0) {
    out += eng.slice(k).join('')
    changed = true
  }
  return changed ? out : view
}
