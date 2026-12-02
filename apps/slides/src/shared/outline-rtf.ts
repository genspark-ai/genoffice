/**
 * The paragraphs of an RTF file with what an outline needs of each: its heading
 * level (from \outlinelevel or a "heading N" style), its list level and its text.
 */
export interface RtfParagraph {
  /** 1 for Heading 1; absent for body text */
  heading?: number
  listLevel: number
  text: string
}

// groups whose content is not document text
const SKIPPED = new Set([
  'fonttbl',
  'colortbl',
  'info',
  'pict',
  'header',
  'headerl',
  'headerr',
  'headerf',
  'footer',
  'footerl',
  'footerr',
  'footerf',
  'footnote',
  'object',
  'fldinst',
  'listtable',
  'listoverridetable',
  'listtext',
  'pntext',
  'generator',
  'themedata',
  'datastore',
  'latentstyles',
  'rsidtbl',
  'xmlnstbl',
  'pgdsctbl',
  'bkmkstart',
  'bkmkend',
])

const CODE_PAGES: Record<number, string> = {
  874: 'windows-874',
  932: 'shift_jis',
  936: 'gbk',
  949: 'euc-kr',
  950: 'big5',
  10000: 'macintosh',
  65001: 'utf-8',
}

interface State {
  skip: boolean
  stylesheet: boolean
  uc: number
  style: number | null
  outline: number | null
  ilvl: number
  hidden: boolean
}

function decoderFor(codePage: number): TextDecoder {
  const label =
    CODE_PAGES[codePage] ?? (codePage >= 1250 && codePage <= 1258 ? `windows-${codePage}` : '')
  try {
    return new TextDecoder(label || 'windows-1252')
  } catch {
    return new TextDecoder('windows-1252')
  }
}

/** `rtf` is the file read byte for byte (latin1): RTF itself is 7-bit. */
export function parseRtfParagraphs(rtf: string): RtfParagraph[] | null {
  if (!/^\s*\{\\rtf/.test(rtf)) return null
  const out: RtfParagraph[] = []
  const stack: State[] = []
  let state: State = {
    skip: false,
    stylesheet: false,
    uc: 1,
    style: null,
    outline: null,
    ilvl: 0,
    hidden: false,
  }
  /** style number -> heading level, read from the stylesheet */
  const headingStyles = new Map<number, number>()
  let styleText = ''
  let styleNo: number | null = null
  let styleOutline: number | null = null
  let decoder = decoderFor(1252)
  let bytes: number[] = []
  let text = ''
  let first: { heading?: number; listLevel: number } | null = null
  let skipChars = 0

  const levelNow = (): { heading?: number; listLevel: number } => {
    const heading =
      state.outline != null && state.outline < 9
        ? state.outline + 1
        : state.style != null
          ? headingStyles.get(state.style)
          : undefined
    return { ...(heading ? { heading } : {}), listLevel: state.ilvl }
  }
  const flushBytes = () => {
    if (!bytes.length) return
    const decoded = decoder.decode(new Uint8Array(bytes))
    bytes = []
    put(decoded)
  }
  const put = (s: string) => {
    if (state.skip || state.hidden) return
    if (state.stylesheet) {
      styleText += s
      return
    }
    if (!first && s.trim()) first = levelNow()
    text += s
  }
  const endParagraph = () => {
    flushBytes()
    out.push({ ...(first ?? levelNow()), text })
    text = ''
    first = null
  }
  const endStyle = () => {
    const name = /^\s*heading\s+(\d)\s*;?\s*$/i.exec(styleText)
    const level = name ? Number(name[1]) : styleOutline != null ? styleOutline + 1 : null
    if (styleNo != null && level && level <= 9) headingStyles.set(styleNo, level)
    styleText = ''
    styleNo = null
    styleOutline = null
  }

  let i = 0
  const n = rtf.length
  while (i < n) {
    const ch = rtf[i]!
    if (ch === '{') {
      flushBytes()
      stack.push({ ...state })
      i++
    } else if (ch === '}') {
      flushBytes()
      const depth = stack.length
      const inner = state
      state = stack.pop() ?? state
      // a style's own group closes one level under the stylesheet group
      if (inner.stylesheet && state.stylesheet) endStyle()
      if (depth === 0) break
      i++
    } else if (ch === '\\') {
      const next = rtf[i + 1] ?? ''
      if (next === "'") {
        const byte = parseInt(rtf.slice(i + 2, i + 4), 16)
        i += 4
        if (skipChars > 0) skipChars--
        else if (!Number.isNaN(byte) && !state.skip) bytes.push(byte)
      } else if (/[a-zA-Z]/.test(next)) {
        const m = /^([a-zA-Z]+)(-?\d+)?( ?)/.exec(rtf.slice(i + 1, i + 64))!
        i += 1 + m[0].length
        const word = m[1]!
        const arg = m[2] === undefined ? null : Number(m[2])
        if (word !== 'u') flushBytes()
        if (word === 'u') {
          flushBytes()
          if (arg != null) put(String.fromCharCode(arg < 0 ? arg + 65536 : arg))
          skipChars = state.uc
        } else if (word === 'uc') state.uc = arg ?? 1
        else if (word === 'ansicpg') decoder = decoderFor(arg ?? 1252)
        else if (word === 'par' || word === 'cell' || word === 'row' || word === 'sect') {
          if (!state.skip && !state.stylesheet && (word === 'par' || word === 'cell' || text))
            endParagraph()
        } else if (word === 'line') put(' ')
        else if (word === 'tab') put('\t')
        else if (word === 'emdash') put('—')
        else if (word === 'endash') put('–')
        else if (word === 'lquote') put('‘')
        else if (word === 'rquote') put('’')
        else if (word === 'ldblquote') put('“')
        else if (word === 'rdblquote') put('”')
        else if (word === 'bullet') put('•')
        else if (word === 'pard') {
          state.style = null
          state.outline = null
          state.ilvl = 0
        } else if (word === 's') {
          if (state.stylesheet) styleNo = arg
          else state.style = arg
        } else if (word === 'outlinelevel') {
          if (state.stylesheet) styleOutline = arg
          else state.outline = arg
        } else if (word === 'ilvl') state.ilvl = arg ?? 0
        else if (word === 'v') state.hidden = arg !== 0
        else if (word === 'stylesheet') state.stylesheet = true
        else if (word === 'bin') i += Math.max(0, arg ?? 0)
        else if (SKIPPED.has(word)) state.skip = true
      } else {
        i += 2
        if (next === '*') state.skip = true
        else if (next === '~') put(' ')
        else if (next === '\\' || next === '{' || next === '}') {
          if (skipChars > 0) skipChars--
          else put(next)
        } else if (next === '\n' || next === '\r') {
          if (!state.skip && !state.stylesheet) endParagraph()
        }
      }
    } else {
      i++
      if (ch === '\r' || ch === '\n') continue
      if (skipChars > 0) skipChars--
      else {
        flushBytes()
        put(ch)
      }
    }
  }
  flushBytes()
  if (text.trim()) endParagraph()
  return out
}
