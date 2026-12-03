import type { Editor } from '@tiptap/core'
import type { Node as PmNode } from '@tiptap/pm/model'
import type { GrammarFinding } from '../ai/grammar'
import { nextMisspelling, spellWords, type SpellWord } from './spell-walk'

/** a part of the document with text of its own: the body, a header or footer, a text box */
export interface ProofStory {
  /** its text as it stands; null when it is gone */
  doc(): PmNode | null
  /** the editor holding it, where one is open */
  editor(): Editor | null
  /** brings that editor up and shows it; null when the story cannot be opened */
  open(): Promise<Editor | null>
  /** the walk moved on: what `open` brought up is put back, and what was changed is handed over */
  leave?(): void
  /** Ignore Once, Ignore All or Add to Dictionary took the word out of the check */
  dismissed(word: SpellWord): boolean
  /** its grammar findings in reading order, at the positions of `doc` */
  grammar?(): readonly GrammarFinding[]
  /** takes the findings of a new check */
  setGrammar?(findings: readonly GrammarFinding[]): void
  /** what Ignore Once set aside here: a new check leaves those out */
  grammarIgnored?(): ReadonlySet<string> | undefined
}

export interface StoryWord {
  story: number
  word: SpellWord
}

type Misspelled = (word: string) => boolean

export interface StoryIssue extends StoryWord {
  grammar?: GrammarFinding
}

/** the next thing to stop on from `pos` of story `from`: a misspelled word or, with `grammar`, a finding of the story */
export function proofIssueFrom(
  stories: readonly ProofStory[],
  from: number,
  pos: number,
  misspelled: Misspelled,
  grammar: boolean,
): StoryIssue | null {
  for (let s = Math.max(from, 0); s < stories.length; s++) {
    const doc = stories[s].doc()
    if (!doc) continue
    const start = s === from ? pos : 0
    const word = nextMisspelling(doc, start, doc.content.size, misspelled, (w) =>
      stories[s].dismissed(w),
    )
    const finding = grammar
      ? stories[s].grammar?.().find((f) => f.to > start && f.to <= doc.content.size)
      : undefined
    if (finding && (!word || finding.from < word.from))
      return {
        story: s,
        word: { from: finding.from, to: finding.to, word: finding.quote },
        grammar: finding,
      }
    if (word) return { story: s, word }
  }
  return null
}

/** the first misspelled word ending after `pos` of story `from`, then in the stories after it */
export const misspellingFrom = (
  stories: readonly ProofStory[],
  from: number,
  pos: number,
  misspelled: Misspelled,
): StoryWord | null => proofIssueFrom(stories, from, pos, misspelled, false)

/**
 * Word's Next Misspelling over every story: from the caret on in the story it is in (the word
 * the caret is in counts, a selected one does not), through the other stories in order, and
 * round to the words before the caret.
 */
export function misspellingAfterCaret(
  stories: readonly ProofStory[],
  start: number,
  caret: { empty: boolean; to: number },
  misspelled: Misspelled,
): StoryWord | null {
  const known = new Map<string, boolean>()
  const firstWrong = (s: number, keep: (word: SpellWord) => boolean): StoryWord | null => {
    const doc = stories[s]?.doc()
    if (!doc) return null
    for (const word of spellWords(doc)) {
      if (!keep(word) || stories[s].dismissed(word)) continue
      let bad = known.get(word.word)
      if (bad === undefined) known.set(word.word, (bad = misspelled(word.word)))
      if (bad) return { story: s, word }
    }
    return null
  }
  const ahead = (word: SpellWord) => (caret.empty ? word.to >= caret.to : word.from >= caret.to)
  let found = firstWrong(start, ahead)
  for (let i = 1; !found && i < stories.length; i++)
    found = firstWrong((start + i) % stories.length, () => true)
  return found ?? firstWrong(start, (word) => !ahead(word))
}

/** every occurrence of `word` in the editor's text becomes `to`, keeping the format of its first letter */
export function replaceEveryWord(editor: Editor, word: string, to: string): number {
  const { doc, schema } = editor.state
  const targets = spellWords(doc).filter((w) => w.word === word)
  if (targets.length === 0) return 0
  const tr = editor.state.tr
  for (const target of targets.reverse())
    tr.replaceWith(target.from, target.to, schema.text(to, doc.nodeAt(target.from)?.marks ?? []))
  editor.view.dispatch(tr)
  return targets.length
}
