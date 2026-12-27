/**
 * Word's Spelling and Grammar dialog (Tools ▸ Spelling and Grammar): walks the misspelled words
 * and, with Check grammar ticked, the grammar findings of an AI check, from the caret on,
 * around the end of the document and back to where it started, then through the headers,
 * footers and text boxes. The findings of those are part of the same check.
 */
import { fieldLabel } from '@genoffice/ui'
import { useEffect, useRef, useState } from 'react'
import type { Editor } from '@tiptap/core'
import { useI18n } from '../i18n/locale'
import { checkGrammarStories, type GrammarFinding } from '../ai/grammar'
import {
  applyGrammarSuggestion,
  grammarState,
  ignoreGrammarFinding,
  setGrammarFindings,
} from '../editor/grammar-marks'
import { proofIssueFrom, replaceEveryWord, type ProofStory } from '../editor/proof-stories'
import { ignoreSpellingOnce, spellingDismissed } from '../editor/spell-menu'
import { nextMisspelling, spellWords, type SpellWord } from '../editor/spell-walk'
import { checkGrammarEnabled, setCheckGrammarPref } from '../grammar-pref'
import { useModalHoldsFocus, useModalKeys } from './modal-keys'

const CONTEXT_CHARS = 60

type Issue = SpellWord & { grammar?: GrammarFinding }
/** `story` 0 is the body, the others follow in `stories` order */
type Found = Issue & { editor: Editor; story: number }

interface GrammarNote {
  error?: string
  capped?: { checked: number; total: number }
}

const isMisspelled = (word: string) => window.desktop.spellIsMisspelled?.(word) ?? false

export function SpellingDialog({
  editor,
  stories,
  onClose,
  grammarAt,
}: {
  editor: Editor
  /** the stories checked after the body, as they stood when the dialog opened */
  stories?: () => ProofStory[]
  onClose: () => void
  /** the finding to open at, from Grammar… on its right-click menu: no new check is made */
  grammarAt?: string | null
}) {
  const { t, lang } = useI18n()
  const keys = useModalKeys(onClose)
  useModalHoldsFocus(keys.ref)
  const others = useRef<ProofStory[] | null>(null)
  others.current ??= stories?.() ?? []
  const opening = useRef<{ story: number; pos: number } | null | undefined>(undefined)
  if (opening.current === undefined) {
    const has = (findings?: readonly GrammarFinding[]) =>
      findings?.find((f) => f.id === grammarAt)?.from
    const texts = [
      grammarState(editor.state)?.findings,
      ...others.current.map((s) => s.grammar?.()),
    ]
    const story = grammarAt ? texts.findIndex((findings) => has(findings) !== undefined) : -1
    opening.current = story === -1 ? null : { story, pos: has(texts[story])! }
  }
  const start = opening.current?.story === 0 ? opening.current.pos : editor.state.selection.from
  /** where the check started; the walk wraps around the end and stops here */
  const stop = useRef(start)
  const skipped = useRef(new Set<string>())
  /** the story the walk brought up */
  const opened = useRef<ProofStory | null>(null)
  /** Change All answers: the stories not reached yet take them when the walk gets there */
  const changedAll = useRef(new Map<string, string>())
  // from a finding outside the body the walk goes on through the stories after it
  const [at, setAt] = useState({ story: 0, pos: start, ...opening.current, wrapped: false })
  const [found, setFound] = useState<Found | 'done' | null>(null)
  const [suggestions, setSuggestions] = useState<string[]>([])
  const [picked, setPicked] = useState<string | null>(null)
  // Grammar… on a finding walks the findings whatever the box was left at
  const [withGrammar, setWithGrammar] = useState(() => !!opening.current || checkGrammarEnabled())
  const [grammar, setGrammar] = useState<'off' | 'checking' | 'ready'>(() =>
    opening.current ? 'ready' : withGrammar ? 'checking' : 'off',
  )
  const [note, setNote] = useState<GrammarNote>({})

  useEffect(() => {
    if (grammar !== 'checking') return
    let cancelled = false
    const rest = others.current ?? []
    void checkGrammarStories(
      [editor.state.doc, ...rest.map((story) => (story.setGrammar ? story.doc() : null))],
      {
        lang,
        isMisspelled,
        ignored: (story) =>
          story === 0 ? grammarState(editor.state)?.ignored : rest[story - 1].grammarIgnored?.(),
        cancelled: () => cancelled,
      },
    ).then((result) => {
      if (cancelled || editor.isDestroyed) return
      setGrammarFindings(editor, result.findings[0])
      rest.forEach((story, i) => story.setGrammar?.(result.findings[i + 1]))
      setNote({
        error: result.error,
        capped:
          result.checked < result.total
            ? { checked: result.checked, total: result.total }
            : undefined,
      })
      setGrammar('ready')
    })
    return () => {
      cancelled = true
    }
  }, [editor, grammar, lang])

  useEffect(
    () => () => {
      opened.current?.leave?.()
      opened.current = null
    },
    [],
  )

  useEffect(() => {
    if (grammar === 'checking') return setFound(null)
    const misspelled = (word: string) => !skipped.current.has(word) && isMisspelled(word)
    const show = (target: Editor, story: number, next: Issue) => {
      const offered = next.grammar
        ? next.grammar.suggestions
        : (window.desktop.spellSuggestions?.(next.word) ?? [])
      setFound({ ...next, editor: target, story })
      setSuggestions(offered)
      setPicked(offered[0] ?? null)
      target.commands.setTextSelection({ from: next.from, to: next.to })
      const dom = target.view.domAtPos(next.from).node
      ;(dom instanceof Element ? dom : dom.parentElement)?.scrollIntoView({ block: 'center' })
    }
    const leave = (next: ProofStory | null) => {
      if (opened.current && opened.current !== next) opened.current.leave?.()
      opened.current = next
    }
    if (at.story === 0) {
      const { doc } = editor.state
      const findings = grammar === 'ready' ? (grammarState(editor.state)?.findings ?? []) : []
      const nextIssue = (from: number, to: number): Issue | null => {
        const word = nextMisspelling(doc, from, to, misspelled, (w) =>
          spellingDismissed(editor.state, w),
        )
        const finding = findings.find((f) => f.to > from && f.to <= to)
        if (finding && (!word || finding.from < word.from))
          return { from: finding.from, to: finding.to, word: finding.quote, grammar: finding }
        return word
      }
      let wrapped = at.wrapped
      let next = nextIssue(at.pos, wrapped ? stop.current : doc.content.size)
      if (!next && !wrapped) {
        wrapped = true
        next = nextIssue(0, stop.current)
      }
      if (next) {
        if (wrapped !== at.wrapped) return setAt({ story: 0, pos: next.from, wrapped })
        leave(null)
        return show(editor, 0, next)
      }
    }
    let stale = false
    // the answered word goes while a header is brought up: it takes no second answer
    setFound(null)
    const rest = others.current ?? []
    void (async () => {
      let from = Math.max(at.story, 1) - 1
      let pos = at.story === 0 ? 0 : at.pos
      for (;;) {
        const hit = proofIssueFrom(rest, from, pos, misspelled, grammar === 'ready')
        if (!hit) break
        if (hit.story !== from) pos = 0
        from = hit.story
        const story = rest[from]
        leave(story)
        const target = await story.open()
        if (stale) return
        // read again from the editor: a part that opens takes its findings with it
        const issueFrom = (): Issue | null => {
          if (!target || target.isDestroyed) return null
          const next = proofIssueFrom([story], 0, pos, misspelled, grammar === 'ready')
          return next && { ...next.word, grammar: next.grammar }
        }
        let issue = issueFrom()
        // each pass takes one answered word out of the story
        for (let i = changedAll.current.size; issue && target?.isEditable && i > 0; i--) {
          const to = issue.grammar ? undefined : changedAll.current.get(issue.word)
          if (to === undefined || replaceEveryWord(target, issue.word, to) === 0) break
          issue = issueFrom()
        }
        if (issue && target) return show(target, from + 1, issue)
        from++
        pos = 0
      }
      leave(null)
      setFound('done')
    })()
    return () => {
      stale = true
    }
  }, [editor, at, grammar])

  const word = found && found !== 'done' ? found : null
  const finding = word?.grammar ?? null
  const target = word?.editor ?? editor
  const resume = (pos: number) =>
    setAt((cur) => ({ story: word?.story ?? cur.story, pos, wrapped: cur.wrapped }))
  const toggleGrammar = (on: boolean) => {
    setCheckGrammarPref(on)
    setWithGrammar(on)
    setNote({})
    setGrammar(on ? 'checking' : 'off')
    if (found === 'done') setAt({ story: 0, pos: stop.current, wrapped: false })
  }
  const ignoreOnce = () => {
    if (!word) return
    if (finding) ignoreGrammarFinding(target, finding.id)
    else ignoreSpellingOnce(target, word)
    resume(word.to)
  }
  const skipAll = (remember?: (word: string) => Promise<unknown> | undefined) => {
    if (!word || finding) return
    skipped.current.add(word.word)
    void remember?.(word.word)
    resume(word.to)
  }
  const change = (all: boolean) => {
    if (!word || picked === null || !target.isEditable) return
    if (finding) {
      const before = target.state.doc.content.size
      // the body takes the focus as before; a header or a text box is changed where it stands
      if (!applyGrammarSuggestion(target, finding.id, picked, word.story === 0))
        return resume(word.to)
      const grown = target.state.doc.content.size - before
      if (word.story === 0 && stop.current >= word.to) stop.current += grown
      return resume(word.to + grown)
    }
    const { doc, schema } = target.state
    const hits = all ? spellWords(doc).filter((w) => w.word === word.word) : [word]
    const tr = target.state.tr
    for (const hit of hits.reverse())
      tr.replaceWith(hit.from, hit.to, schema.text(picked, doc.nodeAt(hit.from)?.marks ?? []))
    if (word.story === 0) stop.current = tr.mapping.map(stop.current)
    if (all && picked !== word.word) changedAll.current.set(word.word, picked)
    target.view.dispatch(tr)
    resume(tr.mapping.map(word.to))
  }

  let context: [string, string, string] | null = null
  if (word) {
    const $from = target.state.doc.resolve(word.from)
    const offset = word.from - $from.start()
    const text = $from.parent.textBetween(0, $from.parent.content.size, undefined, ' ')
    context = [
      text.slice(Math.max(0, offset - CONTEXT_CHARS), offset),
      text.slice(offset, offset + word.to - word.from),
      text.slice(offset + word.to - word.from, offset + word.to - word.from + CONTEXT_CHARS),
    ]
  }
  const checkedGrammar = grammar === 'ready' && note.error === undefined

  return (
    <div
      className="modal-backdrop manual-hyphenation-backdrop"
      ref={keys.ref}
      onKeyDown={keys.onKeyDown}
    >
      <form
        className="modal dlg review-dlg gs-form tco-dialog spelling-dialog"
        role="dialog"
        aria-label={t('appSpellingTitle')}
        noValidate
        onSubmit={(e) => {
          e.preventDefault()
          if (found === 'done') onClose()
          else change(false)
        }}
      >
        <h2>{t('appSpellingTitle')}</h2>
        <div className="dlg-body">
          {found === 'done' ? (
            <p className="spelling-done">
              {t(checkedGrammar ? 'appSpellingGrammarComplete' : 'appSpellingComplete')}
            </p>
          ) : (
            <div className="spelling-body">
              <div className="spelling-fields">
                <span className="spelling-problem">
                  {grammar === 'checking'
                    ? t('appGrammarChecking')
                    : finding
                      ? finding.message
                      : fieldLabel(t('appSpellingNotInDictionary'))}
                </span>
                <div
                  className={`dlg-preview spelling-context${finding ? ' grammar' : ''}`}
                  aria-busy={!word}
                >
                  {context && (
                    <>
                      {context[0]}
                      <b>{context[1]}</b>
                      {context[2]}
                    </>
                  )}
                </div>
                <div className="spelling-actions dlg-buttons">
                  <button type="button" disabled={!word} onClick={ignoreOnce}>
                    {t('appSpellingIgnoreOnce')}
                  </button>
                  <button
                    type="button"
                    disabled={!word || !!finding}
                    onClick={() => skipAll(window.desktop.spellIgnoreWord)}
                  >
                    {t('appSpellIgnoreAll')}
                  </button>
                  <button
                    type="button"
                    disabled={!word || !!finding}
                    onClick={() => skipAll(window.desktop.spellAddWord)}
                  >
                    {t('appSpellAddToDictionary')}
                  </button>
                </div>
                <span className="spelling-label">{fieldLabel(t('appSpellingSuggestions'))}</span>
                <div className="dlg-list spelling-suggestions" role="listbox">
                  {suggestions.length === 0 && word ? (
                    <div className="spelling-none">{t('appSpellNoSuggestions')}</div>
                  ) : (
                    suggestions.map((s) => (
                      <div
                        key={s}
                        role="option"
                        aria-selected={s === picked}
                        className={s === picked ? 'active' : undefined}
                        onClick={() => setPicked(s)}
                      >
                        {s}
                      </div>
                    ))
                  )}
                </div>
                <div className="spelling-actions dlg-buttons">
                  <button
                    type="submit"
                    className="primary"
                    disabled={!word || picked === null || !target.isEditable}
                  >
                    {t('appSpellingChange')}
                  </button>
                  <button
                    type="button"
                    disabled={!word || !!finding || picked === null || !target.isEditable}
                    onClick={() => change(true)}
                  >
                    {t('appSpellingChangeAll')}
                  </button>
                </div>
              </div>
            </div>
          )}
          <label className="dlg-check tco-check spelling-check-grammar">
            <input
              type="checkbox"
              name="checkGrammar"
              checked={withGrammar}
              onChange={(e) => toggleGrammar(e.target.checked)}
            />
            {t('appGrammarCheck')}
          </label>
          {note.error !== undefined && (
            <p className="spelling-grammar-note" role="status">
              {t('appGrammarUnavailable')}
              {note.error ? ` (${note.error})` : ''}
            </p>
          )}
          {note.capped && (
            <p className="spelling-grammar-note" role="status">
              {t('appGrammarCapped', note.capped)}
            </p>
          )}
        </div>
        <div className="modal-actions">
          {found === 'done' ? (
            <button type="submit" className="primary" autoFocus>
              {t('appOk')}
            </button>
          ) : (
            <button type="button" onClick={onClose}>
              {t('appClose')}
            </button>
          )}
        </div>
      </form>
    </div>
  )
}
