/**
 * Plain-text reading of an OMML fragment: the equation run's display text
 * (find, outline, `slides read`, and the drawing when no math font is at hand):
 * fractions as a/b, scripts as x^2 / x_i, radicals as √(x), n-ary operators
 * with their limits. Structure-only: anything unknown flattens to its text.
 */
interface Node {
  name: string
  attrs: string
  children: Node[]
  text: string
}

const MAX_PARSE_DEPTH = 256

function parse(xml: string): Node {
  const root: Node = { name: '', attrs: '', children: [], text: '' }
  const stack: Node[] = [root]
  let excessDepth = 0
  // quote-aware and bounded by "<", so bare ">" in attributes works without rescanning unclosed tags
  const re =
    /<\/([\w:]+)\s*>|<([\w:]+)(?![\w:])((?:[^<>'"/]|\/(?!>)|"[^"<]*"|'[^'<]*')*)(\/?)>|([^<]+)/g
  let m: RegExpExecArray | null
  while ((m = re.exec(xml)) !== null) {
    const top = stack[stack.length - 1]!
    if (m[1]) {
      if (excessDepth > 0) excessDepth--
      else if (stack.length > 1) stack.pop()
    } else if (m[2]) {
      if (excessDepth > 0 || stack.length > MAX_PARSE_DEPTH) {
        if (!m[4]) excessDepth++
      } else {
        const node: Node = { name: m[2], attrs: m[3] ?? '', children: [], text: '' }
        top.children.push(node)
        if (!m[4]) stack.push(node)
      }
    } else if (m[5] && excessDepth === 0) {
      top.text += m[5]
    }
  }
  return root
}

const NAMED_ENTITIES: Record<string, string> = {
  amp: '&',
  lt: '<',
  gt: '>',
  quot: '"',
  apos: "'",
}

function isXmlChar(c: number): boolean {
  return (
    c === 0x9 ||
    c === 0xa ||
    c === 0xd ||
    (c >= 0x20 && c <= 0xd7ff) ||
    (c >= 0xe000 && c <= 0xfffd) ||
    (c >= 0x10000 && c <= 0x10ffff)
  )
}

function unescape(s: string): string {
  if (!s.includes('&')) return s
  return s.replace(/&(#x[0-9a-fA-F]+|#\d+|amp|lt|gt|quot|apos);/g, (_, e: string) => {
    if (e[0] === '#') {
      const code = e[1] === 'x' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10)
      return isXmlChar(code) ? String.fromCodePoint(code) : ''
    }
    return NAMED_ENTITIES[e] ?? ''
  })
}

const ATTR_RE = /(?:^|\s)([\w:.-]+)\s*=\s*(?:"([^"<]*)"|'([^'<]*)')/g

const child = (n: Node, name: string) => n.children.find((c) => c.name === name)
function attr(n: Node | undefined, name: string): string | undefined {
  if (!n || !n.attrs) return undefined
  ATTR_RE.lastIndex = 0
  let m: RegExpExecArray | null
  while ((m = ATTR_RE.exec(n.attrs)) !== null) {
    if (m[1] === name) return unescape(m[2] ?? m[3] ?? '')
  }
  return undefined
}

/** Wrap multi-token operands so a/b+c and (a+b)/c stay distinguishable. */
function group(s: string): string {
  return /^[\p{L}\p{N}.]+$/u.test(s) || s === '' ? s : `(${s})`
}

function lin(n: Node): string {
  const all = () => n.children.map(lin).join('')
  const part = (name: string) => {
    const c = child(n, name)
    return c ? lin(c) : ''
  }
  switch (n.name) {
    case 'm:t':
    case 'w:t':
      return unescape(n.text)
    case 'm:rPr':
    case 'm:ctrlPr':
    case 'm:fPr':
    case 'm:sSupPr':
    case 'm:sSubPr':
    case 'm:sSubSupPr':
    case 'm:radPr':
    case 'm:dPr':
    case 'm:naryPr':
    case 'm:accPr':
    case 'm:barPr':
    case 'm:mPr':
    case 'm:funcPr':
    case 'm:limLowPr':
    case 'm:limUppPr':
    case 'm:boxPr':
    case 'm:borderBoxPr':
    case 'm:groupChrPr':
    case 'm:eqArrPr':
    case 'm:oMathParaPr':
      return ''
    case 'm:f':
      return `${group(part('m:num'))}/${group(part('m:den'))}`
    case 'm:sSup':
      return `${part('m:e')}^${group(part('m:sup'))}`
    case 'm:sSub':
      return `${part('m:e')}_${group(part('m:sub'))}`
    case 'm:sSubSup':
      return `${part('m:e')}_${group(part('m:sub'))}^${group(part('m:sup'))}`
    case 'm:sPre':
      return `${group(part('m:sub'))}${group(part('m:sup'))}${part('m:e')}`
    case 'm:rad': {
      const deg = part('m:deg')
      return `${deg ? `${deg}√` : '√'}(${part('m:e')})`
    }
    case 'm:d': {
      const pr = child(n, 'm:dPr')
      const beg = pr && child(pr, 'm:begChr') ? (attr(child(pr, 'm:begChr'), 'm:val') ?? '') : '('
      const end = pr && child(pr, 'm:endChr') ? (attr(child(pr, 'm:endChr'), 'm:val') ?? '') : ')'
      return `${beg}${n.children
        .filter((c) => c.name === 'm:e')
        .map(lin)
        .join(', ')}${end}`
    }
    case 'm:nary': {
      const pr = child(n, 'm:naryPr')
      const chr = (pr && attr(child(pr, 'm:chr'), 'm:val')) ?? '∫'
      const sub = part('m:sub')
      const sup = part('m:sup')
      return `${chr}${sub ? `_${group(sub)}` : ''}${sup ? `^${group(sup)}` : ''} ${part('m:e')}`
    }
    case 'm:func':
      return `${part('m:fName')} ${part('m:e')}`
    case 'm:limLow':
      return `${part('m:e')}_${group(part('m:lim'))}`
    case 'm:limUpp':
      return `${part('m:e')}^${group(part('m:lim'))}`
    case 'm:bar': {
      const pr = child(n, 'm:barPr')
      const pos = pr ? attr(child(pr, 'm:pos'), 'm:val') : undefined
      const mark = pos === 'bot' ? '\u0332' : '\u0304'
      return `${part('m:e')}${mark}`
    }
    case 'm:acc': {
      const pr = child(n, 'm:accPr')
      return `${part('m:e')}${(pr && attr(child(pr, 'm:chr'), 'm:val')) ?? '\u0304'}`
    }
    case 'm:m':
      return `[${n.children
        .filter((c) => c.name === 'm:mr')
        .map((r) => r.children.map(lin).join(', '))
        .join('; ')}]`
    case 'm:eqArr':
      return n.children
        .filter((c) => c.name === 'm:e')
        .map(lin)
        .join('; ')
    default:
      return all()
  }
}

const LATIN_ALPHABETS = [0x1d400, 0x1d434, 0x1d468]
const GREEK_ALPHABETS = [0x1d6a8, 0x1d6e2, 0x1d71c]

/**
 * Letters and digits of the mathematical alphabets (PowerPoint keeps its variables in
 * the italic one) as the plain characters a reader types and searches for.
 */
function plainLetters(text: string): string {
  return text.replace(/\u210e|[\u{1d400}-\u{1d7ff}]/gu, (ch) => {
    if (ch === '\u210e') return 'h'
    const cp = ch.codePointAt(0)!
    for (const base of LATIN_ALPHABETS) {
      const at = cp - base
      if (at >= 0 && at < 52) return String.fromCharCode(at < 26 ? 0x41 + at : 0x61 + at - 26)
    }
    for (const base of GREEK_ALPHABETS) {
      const at = cp - base
      if (at >= 0 && at < 25) return String.fromCodePoint(0x391 + at)
      if (at > 25 && at < 51) return String.fromCodePoint(0x3b1 + at - 26)
    }
    return cp >= 0x1d7ce && cp <= 0x1d7d7 ? String.fromCharCode(0x30 + cp - 0x1d7ce) : ch
  })
}

/** `<m:oMath>…</m:oMath>` (or bare OMML children) → one line of plain text. */
export function ommlToText(xml: string): string {
  return plainLetters(lin(parse(xml)))
    .replace(/\s+/g, ' ')
    .trim()
}
