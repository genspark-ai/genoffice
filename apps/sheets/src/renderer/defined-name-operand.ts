/**
 * A name in a formula is one value.
 *
 * Univer puts the text of the definition in the place of the name. So with Total = A1+A2,
 * 2*Total was 2*A1+A2, and Total-Total was 2*A2.
 *
 * For its lexer, -A1 is a minus and a reference, but -Total was one word, and so was Total with
 * the space after it. There is no name for these words, so they were #NAME?, and they stayed as
 * they were when the name was changed.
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
const SIGN_WORD_SPACE = /^(\s*(?:-\s*)?)(.*?)(\s*)$/s
/** Quoted text, the brackets of a table reference, or the space after a minus that is a sign. */
const SPACE_AFTER_SIGN =
  /"(?:[^"]|"")*"|'(?:[^']|'')*'|\[(?:'.|[^[\]']|\[(?:'.|[^[\]'])*\])*\]|(?<=(?:^=?|[-+*/^&=<>(,;{])\s*-)\s+/g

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

/** The engine takes - SUM for one word, and there is no function with this name. */
export function withoutSpaceAfterSign(formula: string): string {
  return formula.replace(SPACE_AFTER_SIGN, (match) => (/["'[]/.test(match) ? match : ''))
}

/** Takes the minus before a word and the space after it out of the token of the word. */
function splitWords(nodes: SequenceEntry[]): SequenceEntry[] {
  // The lexer has the type FUNCTION for all words.
  const { FUNCTION, NORMAL } = sequenceNodeType
  return nodes.flatMap((node, i) => {
    if (typeof node === 'string' || node.nodeType !== FUNCTION || nodes[i + 1] === '(') return node
    const [, sign = '', word = '', space = ''] = SIGN_WORD_SPACE.exec(node.token) ?? []
    let { startIndex } = node
    return [
      { nodeType: NORMAL, token: sign },
      { nodeType: FUNCTION, token: word },
      { nodeType: NORMAL, token: space },
    ].flatMap((part) => {
      const { length } = part.token
      startIndex += length
      return length > 0
        ? { ...part, startIndex: startIndex - length, endIndex: startIndex - 1 }
        : []
    })
  })
}

export function installDefinedNameOperandFix(runtime: UniverRuntime): { dispose(): void } {
  const lexer = runtime.univer.__getInjector().get(LexerTreeBuilder) as unknown as LexerInternals
  const { getSequenceNode, treeBuilder } = lexer
  lexer.getSequenceNode = function (sequence) {
    return splitWords(getSequenceNode.call(this, sequence))
  }
  lexer.treeBuilder = function (formula, transformSuffix = true, lookup) {
    // Without transformSuffix, it isn't for a calculation.
    const text = transformSuffix ? withoutSpaceAfterSign(formula) : formula
    return treeBuilder.call(this, text, transformSuffix, lookup && lookupAsOperand(lookup))
  }
  return {
    dispose() {
      lexer.getSequenceNode = getSequenceNode
      lexer.treeBuilder = treeBuilder
    },
  }
}
