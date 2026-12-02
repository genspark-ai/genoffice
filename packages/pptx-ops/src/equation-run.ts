/**
 * Math in a slide: PowerPoint stores an equation as <a14:m> among the runs of
 * a paragraph (m:oMathPara when it is the paragraph, m:oMath inside a line) and
 * wraps the shape that holds it in mc:AlternateContent; the engine does the
 * wrapping when the shape is written. The run carries the block as
 * TextRun.rawXml, with a one-line reading as its text.
 */
import { latexToOmml, ommlToLatex } from '@genoffice/docx-engine/math'
import { ommlToText, type TextRun } from '@genoffice/pptx-engine'

const M_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
/** the run properties PowerPoint writes on every run of an equation */
const MATH_RPR =
  '<a:rPr lang="en-US" i="1"><a:latin typeface="Cambria Math" ' +
  'panose="02040503050406030204" pitchFamily="18" charset="0"/></a:rPr>'

const STRUCTURES =
  'f|rad|sSup|sSub|sSubSup|sPre|nary|d|func|m|acc|bar|limLow|limUpp|eqArr|groupChr|box|borderBox|phant'

/** A letter in the mathematical italic alphabet, where PowerPoint keeps its variables. */
function italicLetter(ch: string): string {
  const cp = ch.codePointAt(0)!
  if (ch === 'h') return '\u210e'
  if (cp >= 0x41 && cp <= 0x5a) return String.fromCodePoint(0x1d434 + cp - 0x41)
  if (cp >= 0x61 && cp <= 0x7a) return String.fromCodePoint(0x1d44e + cp - 0x61)
  if (cp >= 0x391 && cp <= 0x3a9 && cp !== 0x3a2) return String.fromCodePoint(0x1d6e2 + cp - 0x391)
  if (cp >= 0x3b1 && cp <= 0x3c9) return String.fromCodePoint(0x1d6fc + cp - 0x3b1)
  return ch
}

const LATIN = /^[A-Za-z]$/
const GREEK = /^[\u0391-\u03a1\u03a3-\u03a9\u03b1-\u03c9]$/
const LATIN_ITALIC = /^(?:[\u{1d434}-\u{1d467}]|\u210e)+$/u
const GREEK_ITALIC = /^[\u{1d6e2}-\u{1d71b}]+$/u

type RunKind = 'latin' | 'greek' | 'other'
const kindOf = (text: string): RunKind =>
  LATIN_ITALIC.test(text) ? 'latin' : GREEK_ITALIC.test(text) ? 'greek' : 'other'

/**
 * One converter run as PowerPoint keeps it: variables in the italic alphabet, Latin and
 * Greek apart, in runs of their own beside the digits and operators around them. Text
 * with a style of its own (function names, \text, bold) stays as typed.
 */
function powerPointRuns(rPr: string, text: string): string {
  if (/<m:(?:sty|nor|scr)\b/.test(rPr)) return `<m:r>${rPr}${MATH_RPR}<m:t>${text}</m:t></m:r>`
  const parts: Array<{ kind: RunKind; text: string }> = []
  // entities stay whole: the text is already escaped
  for (const ch of text.match(/&[a-z]+;|&#x?[0-9a-fA-F]+;|[\s\S]/gu) ?? []) {
    const kind = LATIN.test(ch) ? 'latin' : GREEK.test(ch) ? 'greek' : 'other'
    const last = parts[parts.length - 1]
    // PowerPoint's minus, and its space (which a reader may not collapse)
    const piece =
      kind !== 'other' ? italicLetter(ch) : ch === '-' ? '\u2212' : ch === ' ' ? '\u00a0' : ch
    if (last && last.kind === kind) last.text += piece
    else parts.push({ kind, text: piece })
  }
  return parts.map((part) => `<m:r>${rPr}${MATH_RPR}<m:t>${part.text}</m:t></m:r>`).join('')
}

/** The converter's OMML in the form PowerPoint itself saves (compared with its own re-save of our decks). */
function powerPointOmml(omml: string): string {
  let out = omml.replace(
    /<m:r>((?:<m:rPr>[\s\S]*?<\/m:rPr>|<m:rPr\/>)?)<m:t(?:\s[^>]*)?>([\s\S]*?)<\/m:t><\/m:r>/g,
    (_, rPr: string, text: string) => powerPointRuns(rPr, text),
  )
  // neighbouring runs of one kind are one run
  const plain = `<m:r>${escapeRe(MATH_RPR)}<m:t>([^<]+)</m:t></m:r>`
  out = out.replace(new RegExp(`(?:${plain}){2,}`, 'gu'), (sequence) => {
    const merged: string[] = []
    for (const m of sequence.matchAll(new RegExp(plain, 'gu'))) {
      const last = merged[merged.length - 1]
      if (last !== undefined && kindOf(last) === kindOf(m[1]!))
        merged[merged.length - 1] = last + m[1]!
      else merged.push(m[1]!)
    }
    return merged.map((text) => `<m:r>${MATH_RPR}<m:t>${text}</m:t></m:r>`).join('')
  })
  // every structure states its control properties, last in its own properties
  out = out.replace(
    new RegExp(`<m:(${STRUCTURES})>(?:<m:\\1Pr/>|<m:\\1Pr>([\\s\\S]*?)</m:\\1Pr>)?`, 'g'),
    (_, tag: string, props: string | undefined) =>
      `<m:${tag}><m:${tag}Pr>${props ?? ''}<m:ctrlPr>${MATH_RPR}</m:ctrlPr></m:${tag}Pr>`,
  )
  return (
    out
      // defaults PowerPoint leaves unsaid
      .replace(/<m:begChr m:val="\("\/>|<m:endChr m:val="\)"\/>|<m:chr m:val="\u222b"\/>/g, '')
      .replace(/<m:degHide m:val="1"\/>/g, '<m:degHide m:val="on"/>')
      .replace(/<m:e><\/m:e>/g, '<m:e/>')
      .replace(
        /<m:mPr>(?=[\s\S]*?<\/m:mPr>((?:(?!<m:mr>)[\s\S])*?)<m:mr>([\s\S]*?)<\/m:mr>)/g,
        (open, _gap, row: string) => {
          const columns = topLevelCount(row, 'm:e')
          return (
            `${open}<m:mcs><m:mc><m:mcPr><m:count m:val="${columns}"/>` +
            '<m:mcJc m:val="center"/></m:mcPr></m:mc></m:mcs>'
          )
        },
      )
  )
}

const escapeRe = (s: string) => s.replace(/[.*+?^${}()|[\]\\/]/g, '\\$&')

/** How many `<tag>` elements sit directly in this fragment (nested ones are not counted). */
function topLevelCount(xml: string, tag: string): number {
  let depth = 0
  let count = 0
  for (const m of xml.matchAll(/<(\/?)([\w:]+)[^>]*?(\/?)>/g)) {
    if (m[3]) {
      if (depth === 0 && m[2] === tag) count++
    } else if (m[1]) depth--
    else {
      if (depth === 0 && m[2] === tag) count++
      depth++
    }
  }
  return count
}

/**
 * The run for an equation typed as LaTeX: on a line of its own (`display`, the
 * default) or inside a line of text.
 */
export function equationRun(latex: string, display = true): TextRun {
  const inner = powerPointOmml(latexToOmml(latex))
  const oMath = `<m:oMath xmlns:m="${M_NS}">${inner}</m:oMath>`
  const text = ommlToText(oMath) || latex.trim()
  const rawXml = display
    ? `<a14:m><m:oMathPara xmlns:m="${M_NS}"><m:oMathParaPr><m:jc m:val="centerGroup"/>` +
      `</m:oMathParaPr>${oMath}</m:oMathPara></a14:m>`
    : `<a14:m>${oMath}</a14:m>`
  return { text, rawXml }
}

/**
 * An equation that came back from the editor as its a14:m block (a copy pasted into
 * text), as a run; null for anything that is not one equation and nothing else. The
 * block arrives through the clipboard, so only OMML and DrawingML run properties pass.
 */
export function pastedEquation(xml: string): TextRun | null {
  const rawXml = /<a14:m>[\s\S]*<\/a14:m>/.exec(xml)?.[0]
  if (!rawXml || rawXml.indexOf('<a14:m>', 1) > 0) return null
  const open: string[] = []
  for (const m of rawXml.matchAll(/<(\/?)([\w:.-]+)((?:"[^"]*"|[^">])*?)(\/?)>/g)) {
    const name = m[2]!
    if (!/^(?:m|a|a14):\w+$/.test(name) || /\br:|\son\w+=/.test(m[3]!)) return null
    if (m[1]) {
      if (open.pop() !== name) return null
    } else if (!m[4]) open.push(name)
  }
  if (open.length || /<!|<\?/.test(rawXml)) return null
  const text = ommlToText(rawXml)
  return text ? { text, rawXml } : null
}

/**
 * An equation run as LaTeX, when it is one m:oMath within what latexToOmml writes;
 * null for anything else (the run's `text` is then its only reading).
 */
export function equationLatex(run: Pick<TextRun, 'rawXml'>): string | null {
  const math = /<m:oMath\b[\s\S]*<\/m:oMath>/.exec(run.rawXml ?? '')?.[0]
  if (!math) return null
  // DrawingML run properties sit inside OMML runs here; they say nothing about the formula
  const bare = math.replace(/<a:rPr\b[^>]*\/>|<a:rPr\b[^>]*>[\s\S]*?<\/a:rPr>/g, '')
  try {
    // the converter knows plain letters and the keyboard's minus
    return ommlToLatex(plainItalics(bare).replace(/\u2212/g, '-')) || null
  } catch {
    return null
  }
}

/** PowerPoint types variables in the mathematical italic alphabet; in LaTeX they are plain letters. */
function plainItalics(latex: string): string {
  return latex.replace(/[\u{1d434}-\u{1d467}\u{1d6e2}-\u{1d71b}\u210e]/gu, (ch) => {
    if (ch === '\u210e') return 'h'
    const cp = ch.codePointAt(0)!
    if (cp >= 0x1d6fc) return String.fromCodePoint(0x3b1 + cp - 0x1d6fc)
    if (cp >= 0x1d6e2) return String.fromCodePoint(0x391 + cp - 0x1d6e2)
    const at = cp - 0x1d434
    return String.fromCharCode(at < 26 ? 0x41 + at : 0x61 + at - 26)
  })
}
