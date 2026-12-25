/**
 * A name in a formula is one value.
 *
 * Univer puts the text of the definition in the place of the name. So with Total = A1+A2,
 * 2*Total was 2*A1+A2, and Total-Total was 2*A2.
 *
 * For its lexer, -A1 is a minus and a reference, but -Total was one word. So it was #NAME?,
 * and it stayed -Total when the name was changed.
 */
import { LexerTreeBuilder, sequenceNodeType } from '@univerjs/engine-formula'

import type { SequenceEntry } from './formula-lexer-fix'
import type { UniverRuntime } from './univer-state'

interface DefinedName {
  readonly formulaOrRefString: string
}

interface NameLookup {
  getValueByName(unitId: string, name: string): DefinedName | null | undefined
}

interface LexerInternals {
  getSequenceNode(sequence: unknown[]): SequenceEntry[]
  treeBuilder(formula: string, transformSuffix?: boolean, lookup?: NameLookup): unknown
}

const CONSTANT = /^\s*(?:(?:\d+\.?\d*|\.\d+)(?:E\d+)?|"(?:[^"]|"")*"|TRUE|FALSE)\s*$/i
const STRINGS_AND_QUOTED_SHEETS = /"(?:[^"]|"")*"|'(?:[^']|'')*'/g
const INNERMOST_BRACKETS = /\([^()]*\)|\{[^{}]*\}|\[[^[\]]*\]/g

/** The definition of a name, in parentheses if it is a constant or has an operator in it. */
export function definitionAsOperand(definition: string): string {
  const text = definition.replace(/^\s*=/, '')
  // The engine can't calculate -TRUE or -.5.
  if (CONSTANT.test(text)) return `(${text})`
  let rest = text.replace(STRINGS_AND_QUOTED_SHEETS, '')
  for (let before = ''; before !== rest;) {
    before = rest
    rest = rest.replace(INNERMOST_BRACKETS, '')
  }
  return /[-+*/^&=<>%]/.test(rest) ? `(${text})` : text
}

function lookupAsOperand(lookup: NameLookup): NameLookup {
  return {
    ...lookup,
    getValueByName(unitId, name) {
      const found = lookup.getValueByName(unitId, name)
      return (
        found && { ...found, formulaOrRefString: definitionAsOperand(found.formulaOrRefString) }
      )
    },
  }
}

function splitMinus(nodes: SequenceEntry[]): SequenceEntry[] {
  return nodes.flatMap((node, i) => {
    // The lexer has the type FUNCTION for all words.
    if (typeof node === 'string' || node.nodeType !== sequenceNodeType.FUNCTION) return [node]
    const minus = /^\s*-\s*/.exec(node.token)?.[0]
    if (!minus || nodes[i + 1] === '(') return [node]
    const { startIndex } = node
    const start = startIndex + minus.length
    return [
      { nodeType: sequenceNodeType.NORMAL, token: minus, startIndex, endIndex: start - 1 },
      { ...node, token: node.token.slice(minus.length), startIndex: start },
    ]
  })
}

export function installDefinedNameOperandFix(runtime: UniverRuntime): { dispose(): void } {
  const lexer = runtime.univer.__getInjector().get(LexerTreeBuilder) as unknown as LexerInternals
  const { getSequenceNode, treeBuilder } = lexer
  lexer.getSequenceNode = function (sequence) {
    return splitMinus(getSequenceNode.call(this, sequence))
  }
  lexer.treeBuilder = function (formula, transformSuffix, lookup) {
    return treeBuilder.call(this, formula, transformSuffix, lookup && lookupAsOperand(lookup))
  }
  return {
    dispose() {
      lexer.getSequenceNode = getSequenceNode
      lexer.treeBuilder = treeBuilder
    },
  }
}
