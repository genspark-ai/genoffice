/**
 * Excel's `+` / `-` formula entry (genoffice#3065): typing `+20*20` or
 * `-B1*C1` into a cell commits a formula (`=+20*20`, `=-B1*C1`), not the
 * literal text. Univer only treats a leading `=` as a formula, so this
 * rewrites such an entry before Univer's formula hook sees it.
 *
 * Only entries that read as a formula convert: signed numbers (`-5`, `+5%`)
 * stay numbers, and text such as `- note`, `-abc` or `-备注` stays text.
 * A text-formatted cell or an apostrophe-prefixed entry keeps what was
 * typed, as in Excel.
 *
 * Not covered yet: picking references with the mouse while such an entry
 * is being typed; Univer's reference selection starts only after `=`.
 */
import {
  CellValueType,
  getNumfmtParseValueFilter,
  isRealNum,
  type ICellData,
  type Nullable,
} from '@univerjs/core'
import { AFTER_CELL_EDIT, SheetInterceptorService } from '@univerjs/sheets'

import type { UniverRuntime } from './univer-state'

type Token =
  | { kind: 'num' }
  | { kind: 'ref' }
  | { kind: 'func' }
  | { kind: 'op'; text: string }
  | { kind: 'open' }
  | { kind: 'close' }
  | { kind: 'sep' }
  | { kind: 'colon' }

const TOKEN_RE =
  /\s*(?:(?<num>(?:\d+(?:[.,]\d+)?|[.,]\d+)(?:e[+-]?\d+)?%?)|(?<ref>\$?[a-z]{1,3}\$?\d+)(?![\w(])|(?<func>[a-z][a-z0-9._]*)\s*\(|(?<op><>|<=|>=|[-+*/^&=<>])|(?<open>\()|(?<close>\))|(?<sep>[,;])|(?<colon>:))/iy

function tokenize(text: string): Token[] | null {
  const tokens: Token[] = []
  TOKEN_RE.lastIndex = 0
  while (TOKEN_RE.lastIndex < text.length) {
    if (/^\s*$/.test(text.slice(TOKEN_RE.lastIndex))) break
    const match = TOKEN_RE.exec(text)
    if (!match?.groups) return null
    const g = match.groups
    if (g.num) tokens.push({ kind: 'num' })
    else if (g.ref) tokens.push({ kind: 'ref' })
    else if (g.func) tokens.push({ kind: 'func' })
    else if (g.op) tokens.push({ kind: 'op', text: g.op })
    else if (g.open) tokens.push({ kind: 'open' })
    else if (g.close) tokens.push({ kind: 'close' })
    else if (g.sep) tokens.push({ kind: 'sep' })
    else tokens.push({ kind: 'colon' })
  }
  return tokens
}

/**
 * expr    := unary* operand (binop unary* operand)*
 * operand := num | ref (':' ref)? | func expr-list ')' | '(' expr ')'
 * True when every token is consumed.
 */
function parses(tokens: readonly Token[]): boolean {
  let i = 0
  const peek = () => tokens[i]
  const isSign = (t: Token | undefined) => t?.kind === 'op' && (t.text === '+' || t.text === '-')

  function operand(): boolean {
    const t = tokens[i++]
    if (!t) return false
    if (t.kind === 'num') return true
    if (t.kind === 'ref') {
      if (peek()?.kind === 'colon') {
        i++
        return tokens[i++]?.kind === 'ref'
      }
      return true
    }
    if (t.kind === 'func') {
      if (peek()?.kind === 'close') {
        i++
        return true
      }
      if (!expr()) return false
      while (peek()?.kind === 'sep') {
        i++
        if (!expr()) return false
      }
      return tokens[i++]?.kind === 'close'
    }
    if (t.kind === 'open') return expr() && tokens[i++]?.kind === 'close'
    return false
  }

  function expr(): boolean {
    while (isSign(peek())) i++
    if (!operand()) return false
    while (peek()?.kind === 'op') {
      i++
      while (isSign(peek())) i++
      if (!operand()) return false
    }
    return true
  }

  return expr() && i === tokens.length
}

/**
 * The formula an entry starting with `+` or `-` stands for (`=` + the
 * entry), or null when it is a signed number or plain text.
 */
export function leadingSignFormula(text: string): string | null {
  const trimmed = text.trim()
  if (!/^[+-]/.test(trimmed)) return null
  // signed numbers, percentages, currency and dates are values, not formulas
  if (isRealNum(trimmed) || getNumfmtParseValueFilter(trimmed) != null) return null
  const tokens = tokenize(trimmed)
  if (!tokens || !parses(tokens)) return null
  // signs around a single number (`--5`, or `-1,5` in a decimal-comma
  // region) are a number for the separators hook to read, not a formula
  if (
    tokens.filter((t) => t.kind !== 'op').length === 1 &&
    tokens[tokens.length - 1]!.kind === 'num'
  )
    return null
  return `=${trimmed}`
}

type Cell = Nullable<ICellData>

/** The committed edit with a `+` / `-` formula entry turned into its formula. */
export function cellFromLeadingSign(cell: Cell): Cell {
  if (!cell || typeof cell.v !== 'string' || cell.p != null) return cell
  if (typeof cell.f === 'string' && cell.f !== '') return cell
  // text-formatted and apostrophe-forced cells keep what was typed
  if (cell.t === CellValueType.STRING || cell.t === CellValueType.FORCE_STRING) return cell
  const formula = leadingSignFormula(cell.v)
  return formula === null ? cell : { ...cell, v: null, f: formula }
}

export function installLeadingSignFormula(runtime: UniverRuntime): { dispose(): void } {
  const interceptorService = runtime.univer.__getInjector().get(SheetInterceptorService)
  // ahead of the number-separators hook (priority 100), so it reads the new
  // formula in the region's notation and canonicalizes it with the rest
  const remove = interceptorService.writeCellInterceptor.intercept(AFTER_CELL_EDIT, {
    priority: 200,
    handler: (value, _context, next) => next(cellFromLeadingSign(value)),
  })
  return { dispose: () => void remove() }
}
