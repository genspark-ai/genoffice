/**
 * Excel reads a typed entry that starts with `+` or `-` as a formula:
 * `+20*20` is stored as `=+20*20` (genoffice#3065). Entries Excel keeps as
 * values stay values: anything the number parser takes (`-5`, `+5%`, `-$5`),
 * a lone sign, and text that is not a complete expression (`- item one`).
 */
import { getNumfmtParseValueFilter, numfmt, type IDocumentData } from '@univerjs/core'
import { sequenceNodeType } from '@univerjs/engine-formula'

import {
  CANONICAL_SEPARATORS,
  formulaToCanonical,
  localNumberToCanonical,
  type NumberSeparators,
} from './number-separators'

interface SequenceNode {
  nodeType: sequenceNodeType
  token: string
}

export interface SignedEntryDeps {
  lexer: {
    sequenceNodesBuilder(formula: string): Array<string | SequenceNode> | undefined
    treeBuilder(formula: string, transformSuffix?: boolean): unknown
    checkIfAddBracket(formula: string): number
  }
  isFunction(name: string): boolean
  isDefinedName(name: string): boolean
  separators?: NumberSeparators
}

const SIGNED = /^[+-]/
const BINARY = new Set(['+', '-', '*', '/', '^', '&', '=', '<', '>', ':'])
const OPERAND_TYPES = new Set([
  sequenceNodeType.NUMBER,
  sequenceNodeType.STRING,
  sequenceNodeType.REFERENCE,
  sequenceNodeType.ARRAY,
  sequenceNodeType.DEFINED_NAME,
  sequenceNodeType.TABLE,
])

const TIME = /^\d+:\d+(?::\d+(?:\.\d+)?)?$/

function isValueEntry(text: string): boolean {
  // `(5)` parses as an accounting negative, but `-(5)` is a bracketed expression
  if (/^[+-]\s*\(/.test(text)) return false
  if (getNumfmtParseValueFilter(text) != null || !Number.isNaN(Number(text))) return true
  // the parser takes `1,234` and `12:30` only unsigned; `-1/2` is a division, not a date
  const rest = text.slice(1).trim()
  if (TIME.test(rest)) return true
  const unsigned = SIGNED.test(rest) ? null : getNumfmtParseValueFilter(rest)
  if (unsigned == null || typeof unsigned.v !== 'number') return false
  return unsigned.z === undefined || rest.includes(':') || !numfmt.getFormatInfo(unsigned.z).isDate
}

/**
 * Stricter than the lexer, which accepts any run of text as a name: every
 * identifier has to be a known function call, a boolean or a defined name,
 * and operands have to be joined by operators.
 */
function isCompleteExpression(formula: string, deps: SignedEntryDeps): boolean {
  if (typeof deps.lexer.treeBuilder(formula, false) === 'string') return false
  const nodes = deps.lexer.sequenceNodesBuilder(formula)
  if (!nodes) return false
  const tokens = nodes
    .map((node) => (typeof node === 'string' ? node.trim() : { ...node, token: node.token.trim() }))
    .filter((node) => (typeof node === 'string' ? node : node.token) !== '')
  const groups: Array<'call' | 'group'> = []
  let wantsOperand = true
  let previous = ''
  for (let i = 0; i < tokens.length; i += 1) {
    const node = tokens[i]!
    const symbol =
      typeof node === 'string'
        ? node
        : node.nodeType === sequenceNodeType.NORMAL
          ? node.token
          : null
    if (symbol === null) {
      if (!wantsOperand || typeof node === 'string') return false
      if (node.nodeType === sequenceNodeType.FUNCTION) {
        const name = node.token.replace(/^[+\-@\s]+/, '')
        if (tokens[i + 1] === '(' && deps.isFunction(name)) {
          groups.push('call')
          i += 1
          previous = '('
          continue
        }
        if (!/^(?:true|false)$/i.test(name) && !deps.isDefinedName(name)) return false
      } else if (!OPERAND_TYPES.has(node.nodeType)) return false
      wantsOperand = false
    } else if (wantsOperand) {
      const comparisonTail =
        (symbol === '=' && (previous === '<' || previous === '>')) ||
        (symbol === '>' && previous === '<')
      const emptyArgument = groups.at(-1) === 'call' && (previous === '(' || previous === ',')
      if (symbol === '(') groups.push('group')
      else if (symbol === ')' && emptyArgument) {
        groups.pop()
        wantsOperand = false
      } else if (!(symbol === ',' && emptyArgument) && !comparisonTail && !/^[+\-@]$/.test(symbol))
        return false
    } else if (symbol === ')') {
      if (groups.pop() === undefined) return false
    } else if (symbol === ',') {
      if (groups.at(-1) !== 'call') return false
      wantsOperand = true
    } else if (BINARY.has(symbol)) wantsOperand = true
    else if (symbol !== '%' && symbol !== '#') return false
    previous = symbol ?? ''
  }
  return !wantsOperand && groups.length === 0
}

function closeBrackets(formula: string, deps: SignedEntryDeps): string {
  return formula + ')'.repeat(Math.max(0, deps.lexer.checkIfAddBracket(formula)))
}

export function signedEntryFormula(text: string, deps: SignedEntryDeps): string | null {
  if (!SIGNED.test(text) || text.length > 8192 || /[\r\n]/.test(text)) return null
  const separators = deps.separators ?? CANONICAL_SEPARATORS
  if (isValueEntry(localNumberToCanonical(text, separators) ?? text)) return null
  const formula = `=${text}`
  const canonical = closeBrackets(formulaToCanonical(formula, separators), deps)
  return isCompleteExpression(canonical, deps) ? formula : null
}

/** False after an operand (`+B1`), where Excel commits the entry instead of adding a reference. */
export function signedEntryTakesReference(
  text: string,
  caret: number,
  deps: SignedEntryDeps,
): boolean {
  if (!SIGNED.test(text) || caret < 1 || caret > text.length || /[\r\n]/.test(text)) return false
  if (text.length > 8192) return false
  const separators = deps.separators ?? CANONICAL_SEPARATORS
  const picked = `=${text.slice(0, caret)}A1${text.slice(caret)}`
  return isCompleteExpression(closeBrackets(formulaToCanonical(picked, separators), deps), deps)
}

export function signedSnapshotAsFormula<T extends Pick<IDocumentData, 'body' | 'drawingsOrder'>>(
  snapshot: T,
  deps: SignedEntryDeps,
): T {
  const body = snapshot?.body
  if (!body || snapshot.drawingsOrder?.length) return snapshot
  const formula = signedEntryFormula(body.dataStream.replace(/\r\n$/, ''), deps)
  if (formula === null) return snapshot
  return { ...snapshot, body: { ...body, dataStream: `${formula}\r\n`, textRuns: [] } }
}
