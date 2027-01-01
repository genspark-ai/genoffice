/// The file holds `=LET(x,1,x+1)` as `_xlfn.LET(_xlpm.x,1,_xlpm.x+1)`: the
/// declaration and every use of a bound name carry `_xlpm.`. An optional
/// LAMBDA parameter, typed `[y]`, is declared `_xlop.y` and used as
/// `_xlpm.y`. The sidecar strips the markers on read.
const PARAMETER = '_xlpm.'
const OPTIONAL = '_xlop.'
const MARKED = /^_xl(?:pm|op)\./i

interface Token {
  start: number
  text: string
}

interface Frame {
  binds: 'LET' | 'LAMBDA' | null
  args: number[]
}

/// Names, bracketed runs and single other characters; literals and blanks
/// are left out.
function tokens(formula: string): Token[] {
  const found: Token[] = []
  const pattern = /"[^"]*"?|'[^']*'?|\s+|[\p{L}\p{N}_.\\$]+|./gsu
  let match: RegExpExecArray | null
  while ((match = pattern.exec(formula)) !== null) {
    let text = match[0]
    if (text === '[') {
      let depth = 0
      let end = match.index
      do {
        if (formula[end] === '[') depth += 1
        if (formula[end] === ']') depth -= 1
        end += 1
      } while (depth > 0 && end < formula.length)
      text = formula.slice(match.index, end)
      pattern.lastIndex = end
    }
    if (!/^["'\s]/.test(text)) found.push({ start: match.index, text })
  }
  return found
}

/// A name without brackets or a marker it already has.
function bare(text: string): string {
  const name = text.startsWith('[') && text.endsWith(']') ? text.slice(1, -1).trim() : text
  return name.replace(MARKED, '')
}

/// Spelt like a column of a sheet: `A`, `$XFD`.
function isColumn(text: string | undefined): boolean {
  return text !== undefined && /^\$*[A-Za-z]{1,3}$/.test(text)
}

/// Whether the name at `index` stands for itself rather than for part of a
/// sheet name, a table or a column range.
function refers(found: readonly Token[], index: number): boolean {
  const before = found[index - 1]?.text
  const after = found[index + 1]?.text
  if (before === '!' || after === '!' || after?.startsWith('[')) return false
  const ranged =
    (before === ':' && isColumn(found[index - 2]?.text)) ||
    (after === ':' && isColumn(found[index + 2]?.text))
  return !(ranged && isColumn(found[index]!.text))
}

/// Marks the declarations of one finished LET or LAMBDA and their uses.
function markBound(found: readonly Token[], frame: Frame, end: number, marks: string[]): void {
  const count = frame.args.length
  // The last argument is the calculation; LET alternates names and values.
  if (frame.binds === null || (frame.binds === 'LET' && (count < 3 || count % 2 === 0))) return
  const step = frame.binds === 'LET' ? 2 : 1
  for (let argument = 0; argument < count - 1; argument += step) {
    const at = frame.args[argument]!
    if (frame.args[argument + 1]! - 1 !== at + 1) continue
    const text = found[at]!.text
    const name = bare(text)
    if (!/^[\p{L}_\\][\p{L}\p{N}_.\\]*$/u.test(name)) continue
    const optional = frame.binds === 'LAMBDA' && (text.startsWith('[') || /^_xlop\./i.test(text))
    marks[at] = optional ? OPTIONAL : PARAMETER
    // A LET value cannot use the name it is the value of.
    const from = frame.args[frame.binds === 'LET' ? argument + 2 : count - 1]!
    for (let index = from; index < end; index += 1) {
      const use = found[index]!.text
      if (use.startsWith('[') || bare(use).toLowerCase() !== name.toLowerCase()) continue
      // An inner LET or LAMBDA is done first and keeps its own marks.
      if (refers(found, index)) marks[index] ??= PARAMETER
    }
  }
}

/// Marks the names LET and LAMBDA bind, as the file format does.
export function withParameterMarkers(formula: string): string {
  if (!/(?:LET|LAMBDA)\s*\(/i.test(formula)) return formula
  const found = tokens(formula)
  const marks: string[] = []
  const frames: Frame[] = []
  found.forEach((token, index) => {
    if (token.text === '(' || token.text === '{') {
      const called = token.text === '(' ? found[index - 1]?.text.replace(/^_xlfn\./i, '') : ''
      const name = called?.toUpperCase()
      const binds = name === 'LET' || name === 'LAMBDA' ? name : null
      frames.push({ binds, args: [index + 1] })
    }
    if (token.text === ',') frames.at(-1)?.args.push(index + 1)
    if (token.text === ')' || token.text === '}') {
      const frame = frames.pop()
      if (frame) markBound(found, frame, index, marks)
    }
  })
  let out = ''
  let cursor = 0
  found.forEach((token, index) => {
    const mark = marks[index]
    if (mark === undefined) return
    out += formula.slice(cursor, token.start) + mark + bare(token.text)
    cursor = token.start + token.text.length
  })
  return out + formula.slice(cursor)
}
