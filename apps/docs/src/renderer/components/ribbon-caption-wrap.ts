/**
 * A big button's caption keeps one line while it is short (Pages/Keynote
 * style); past ONE_LINE_CAP it breaks over two lines and the button is made
 * as narrow as the wider line (Word style), so long German/French labels fold
 * instead of stretching their button wide and hollow. CSS can wrap at a width
 * but cannot find that width, so it is measured here and handed over as the
 * caption's max-width.
 */

/** widest one-line caption, in px: ~5 CJK glyphs at the 11px caption size */
const ONE_LINE_CAP = 55

const HAN_OR_KANA = /[\u3040-\u30ff\u3400-\u4dbf\u4e00-\u9fff]/

/**
 * Captions that stay on one line whatever their width. CJK scripts do not
 * put spaces between words, so a space in such a caption only sets off
 * a Latin token (the "AI" in front of a feature name) and breaking there
 * strands the token on a line of its own. The product name is never broken
 * either, so it reads the same as on the Sheets and Slides ribbons, whose
 * captions never wrap.
 */
export function keepsOneLine(caption: string): boolean {
  return caption === 'Genspark AI' || HAN_OR_KANA.test(caption)
}

/** the narrowest width that still fits the words on two lines */
export function twoLineWidth(words: number[], space: number): number {
  let best = Infinity
  for (let cut = 1; cut < words.length; cut += 1) {
    const line = (part: number[]) => part.reduce((sum, w) => sum + w, 0) + space * (part.length - 1)
    best = Math.min(best, Math.max(line(words.slice(0, cut)), line(words.slice(cut))))
  }
  return best
}

/** the caption's wrap width, or null when the whole caption fits the one-line cap */
export function captionWrapWidth(words: number[], space: number, cap: number): number | null {
  const oneLine = words.reduce((sum, w) => sum + w, 0) + space * (words.length - 1)
  return oneLine <= cap ? null : twoLineWidth(words, space)
}

/** 0 = fits on one line */
const widths = new Map<string, number>()
let pen: CanvasRenderingContext2D | null = null

const BIG_CAPTION = '.rb-big > span:not(.rb-big-icon)'

export function wrapBigCaptions(root: HTMLElement, captions = BIG_CAPTION): void {
  // nothing is laid out (a hidden ribbon, a test DOM): there is nothing to measure against
  const laidOut = root.offsetWidth > 0
  for (const caption of root.querySelectorAll<HTMLElement>(captions)) {
    const text = (caption.textContent ?? '').trim()
    const words = text.split(/\s+/)
    let next = ''
    if (words.length >= 2 && !keepsOneLine(text)) {
      if (!laidOut) continue
      const font = getComputedStyle(caption).font
      const key = `${font}|${words.join(' ')}`
      let width = widths.get(key)
      if (width === undefined) {
        pen ??= document.createElement('canvas').getContext('2d')
        if (!pen) return
        pen.font = font
        const measure = (text: string) => pen!.measureText(text).width
        const wrap = captionWrapWidth(words.map(measure), measure(' '), ONE_LINE_CAP)
        width = wrap === null ? 0 : Math.ceil(wrap) + 1
        widths.set(key, width)
      }
      if (width > 0) next = `${width}px`
    }
    // this runs on every render: write only a change, so a settled ribbon is not laid out again
    if (caption.style.maxWidth !== next) caption.style.maxWidth = next
  }
}
