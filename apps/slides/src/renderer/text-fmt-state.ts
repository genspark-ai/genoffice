/**
 * The on/off character formats the Home ▸ Font buttons show pressed (PowerPoint
 * paints Bold / Italic / Underline / Strikethrough / Superscript / Subscript
 * on its grey pressed plate while the selection has them; Docs does the
 * same).
 */
export interface TextFmtState {
  bold: boolean
  italic: boolean
  underline: boolean
  strike: boolean
  superscript: boolean
  subscript: boolean
}

const KEYS = ['bold', 'italic', 'underline', 'strike', 'superscript', 'subscript'] as const

export function sameTextFmt(a: TextFmtState, b: TextFmtState): boolean {
  return KEYS.every((k) => a[k] === b[k])
}

/** the formats at the caret / selection of the text being edited (the overlay's contentEditable) */
export function liveTextFmt(): TextFmtState {
  const on = (cmd: string) => {
    try {
      return document.queryCommandState(cmd)
    } catch {
      return false
    }
  }
  return {
    bold: on('bold'),
    italic: on('italic'),
    underline: on('underline'),
    strike: on('strikeThrough'),
    superscript: on('superscript'),
    subscript: on('subscript'),
  }
}
