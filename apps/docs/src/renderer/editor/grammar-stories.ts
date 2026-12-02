/**
 * Grammar findings of the headers and footers that are not open. A part has an editor only
 * while it is edited, so its findings and what Ignore Once set aside wait here under the
 * part's name, at the positions its editor uses, and go back into the editor when it opens.
 */
import type { Editor } from '@tiptap/core'
import type { Node as PmNode } from '@tiptap/pm/model'
import type { EditorState } from '@tiptap/pm/state'
import { liveTextPieces, type GrammarFinding } from '../ai/grammar'
import { grammarState, resetIgnoredGrammarEverywhere, setGrammarFindings } from './grammar-marks'

interface KeptGrammar {
  findings: readonly GrammarFinding[]
  ignored: ReadonlySet<string>
}

const NO_FINDINGS: readonly GrammarFinding[] = []
const kept = new Map<string, KeptGrammar>()

const put = (key: string, entry: KeptGrammar) => {
  if (entry.findings.length === 0 && entry.ignored.size === 0) kept.delete(key)
  else kept.set(key, entry)
}

/** a header or footer closes: what its editor held is remembered for the part */
export function keepStoryGrammar(key: string, state: EditorState): void {
  const marks = grammarState(state)
  if (marks) put(key, { findings: marks.findings, ignored: marks.ignored })
}

/** the part opens again: the findings that still read as they did are marked in its editor */
export function restoreStoryGrammar(key: string, editor: Editor): void {
  const entry = kept.get(key)
  if (entry) setGrammarFindings(editor, entry.findings, entry.ignored)
}

/** the findings of a closed part that still read in `doc` as they did when they were made */
export function keptStoryGrammar(key: string, doc: PmNode | null): readonly GrammarFinding[] {
  const entry = kept.get(key)
  if (!entry || !doc) return NO_FINDINGS
  return entry.findings.filter(
    (f) =>
      f.to <= doc.content.size &&
      liveTextPieces(doc, f.from, f.to)
        .map((p) => p.text)
        .join('') === f.quote,
  )
}

export function setKeptStoryGrammar(key: string, findings: readonly GrammarFinding[]): void {
  put(key, { findings, ignored: kept.get(key)?.ignored ?? new Set() })
}

export const keptGrammarIgnored = (key: string): ReadonlySet<string> | undefined =>
  kept.get(key)?.ignored

/** another document: nothing of the last one's parts stays */
export function forgetStoryGrammar(): void {
  kept.clear()
}

/** Reset Ignored Words and Grammar, in every text of the document */
export function resetIgnoredGrammarInStories(): void {
  resetIgnoredGrammarEverywhere()
  for (const [key, entry] of kept) put(key, { findings: entry.findings, ignored: new Set() })
}
