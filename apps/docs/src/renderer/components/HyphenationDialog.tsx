import { fieldLabel, SpinField } from '@genoffice/ui'
import { useEffect, useLayoutEffect, useRef, useState } from 'react'
import type { Editor } from '@tiptap/core'
import { useI18n } from '../i18n/locale'
import {
  docHyphenation,
  hasHyphenWords,
  hyphenationLoading,
  hyphenationOf,
  hyphenationReady,
  nextManualCandidate,
  skipManualWord,
  type HyphenationSettings,
  type ManualCandidate,
} from '../editor/hyphenation'
import type { ProofStory } from '../editor/proof-stories'
import { LengthInput } from './LengthInput'
import { useModalHoldsFocus, useModalKeys } from './modal-keys'

type HyphenationChoice = HyphenationSettings & { auto: boolean }

const LIMITS = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10]

/** Word's Tools > Hyphenation: whether and how words break at line ends through the whole document */
export function HyphenationDialog({
  auto,
  settings,
  hasPatterns,
  zoneApplies,
  canEdit,
  onApply,
  onManual,
  onClose,
}: {
  auto: boolean
  settings: HyphenationSettings
  /** false when no hyphenation patterns exist for the document's language: Chromium breaks the words by its own rule */
  hasPatterns: boolean
  /** false in a document laid out the Word 2013+ way, which has no zone */
  zoneApplies: boolean
  canEdit: boolean
  onApply: (next: HyphenationChoice) => void
  onManual: (next: HyphenationChoice) => void
  onClose: () => void
}) {
  const { t } = useI18n()
  const keys = useModalKeys(onClose)
  const [on, setOn] = useState(auto)
  const [caps, setCaps] = useState(settings.caps)
  const [limit, setLimit] = useState(settings.limit)
  const [zoneTwips, setZoneTwips] = useState(settings.zoneTwips)
  const choice = { auto: on, caps, limit, zoneTwips }
  const noPatterns = hasPatterns ? undefined : t('ribbonHyphNoPatterns')
  return (
    <div className="modal-backdrop" ref={keys.ref} onKeyDown={keys.onKeyDown}>
      <form
        className="modal gs-form tco-dialog hlc-dialog hyphenation-dialog dlg pg-dlg pg-one"
        noValidate
        onSubmit={(e) => {
          e.preventDefault()
          onClose()
          onApply(choice)
        }}
      >
        <h2>{t('ribbonHyphenation')}</h2>
        <div className="dlg-body">
          <div className="dlg-panel">
            <div className="dlg-check-list pg-wide">
              <label className="tco-check dlg-check">
                <input type="checkbox" checked={on} onChange={(e) => setOn(e.target.checked)} />
                {t('ribbonHyphAuto')}
              </label>
              <label className="tco-check dlg-check" title={noPatterns}>
                <input
                  type="checkbox"
                  checked={caps}
                  disabled={!hasPatterns}
                  onChange={(e) => setCaps(e.target.checked)}
                />
                {t('ribbonHyphCaps')}
              </label>
            </div>
            <div className="modal-row margin-row dlg-grid">
              <label
                className="dlg-field"
                title={noPatterns ?? (zoneApplies ? undefined : t('ribbonHyphZoneUnused'))}
              >
                <span className="dlg-label">{t('ribbonHyphZone')}</span>
                <SpinField disabled={!hasPatterns || !zoneApplies}>
                  <LengthInput
                    value={zoneTwips}
                    onCommit={(twips) => twips !== null && setZoneTwips(twips)}
                    live
                    max={31680}
                    disabled={!hasPatterns || !zoneApplies}
                  />
                </SpinField>
              </label>
            </div>
            <div className="modal-row margin-row dlg-grid">
              <label className="dlg-field" title={noPatterns}>
                <span className="dlg-label">{t('ribbonHyphLimit')}</span>
                <select
                  disabled={!hasPatterns}
                  value={limit}
                  onChange={(e) => setLimit(Number(e.target.value))}
                >
                  <option value={0}>{t('ribbonHyphNoLimit')}</option>
                  {(LIMITS.includes(limit) || limit === 0 ? LIMITS : [...LIMITS, limit]).map(
                    (n) => (
                      <option key={n} value={n}>
                        {n}
                      </option>
                    ),
                  )}
                </select>
              </label>
            </div>
          </div>
        </div>
        <div className="modal-actions">
          <button
            type="button"
            disabled={!hasPatterns || !canEdit}
            title={noPatterns}
            onClick={() => {
              onClose()
              onManual(choice)
            }}
          >
            {t('ribbonHyphManual')}
          </button>
          <div className="tco-actions-right">
            <button type="button" onClick={onClose}>
              {t('ribbonCancel')}
            </button>
            <button type="submit" className="primary">
              {t('ribbonOk')}
            </button>
          </div>
        </div>
      </form>
    </div>
  )
}

const frame = () => new Promise<void>((resolve) => requestAnimationFrame(() => resolve()))

/** the page has the break points of the current answers laid out */
async function probeSettled(editor: Editor): Promise<void> {
  for (let i = 0; i < 180; i++) {
    await frame()
    const { on, dict } = hyphenationOf(editor)
    if (on && !hyphenationLoading() && (!dict || hyphenationReady(dict))) break
  }
  await frame()
  await frame()
}

/** `story` 0 is the body, the others follow in `stories` order */
type ManualWord = ManualCandidate & { editor: Editor; story: number }

/**
 * Word's Manual Hyphenation: stops at each word that could break at a line end and asks where,
 * through the body and then the headers, footers and text boxes.
 */
export function ManualHyphenationDialog({
  editor,
  stories,
  onClose,
}: {
  editor: Editor
  /** the stories gone through after the body, as they stood when the dialog opened */
  stories?: () => ProofStory[]
  onClose: () => void
}) {
  const { t } = useI18n()
  const keys = useModalKeys(onClose)
  useModalHoldsFocus(keys.ref)
  const others = useRef<ProofStory[] | null>(null)
  others.current ??= stories?.() ?? []
  const opened = useRef<ProofStory | null>(null)
  const [at, setAt] = useState({ story: 0, after: 0 })
  const [found, setFound] = useState<ManualWord | 'done' | null>(null)
  const [point, setPoint] = useState(0)
  const form = useRef<HTMLFormElement>(null)
  // the answers wait for the first word: the focus must not go to Cancel, the only live button
  useLayoutEffect(() => form.current?.focus(), [])

  useEffect(
    () => () => {
      opened.current?.leave?.()
      opened.current = null
    },
    [],
  )

  useEffect(() => {
    let stale = false
    setFound(null)
    const rest = others.current ?? []
    const leave = (next: ProofStory | null) => {
      if (opened.current && opened.current !== next) opened.current.leave?.()
      opened.current = next
    }
    void (async () => {
      for (let s = at.story; s <= rest.length; s++) {
        const story = s === 0 ? null : rest[s - 1]
        if (story) {
          const text = story.doc()
          // a story with nothing to break is not brought up
          if (!text || !hasHyphenWords(text, docHyphenation())) continue
        }
        leave(story)
        const target = story ? await story.open() : editor
        if (stale) return
        if (!target || target.isDestroyed || !target.isEditable) continue
        await probeSettled(target)
        if (stale) return
        if (target.isDestroyed) continue
        const next = nextManualCandidate(target, s === at.story ? at.after : 0)
        if (!next) continue
        setFound({ ...next, editor: target, story: s })
        setPoint(next.chosen)
        next.el.scrollIntoView({ block: 'center' })
        return
      }
      leave(null)
      setFound('done')
    })()
    return () => {
      stale = true
    }
  }, [editor, at])

  const word = found && found !== 'done' ? found : null
  const answer = (yes: boolean) => {
    if (!word) return
    // the answered word goes at once: it must not take a second answer while the next is looked for
    setFound(null)
    if (yes) {
      word.editor.view.dispatch(word.editor.state.tr.insertText('\u00ad', word.from + point))
      setAt({ story: word.story, after: word.to + 1 })
    } else {
      skipManualWord(word.editor, word.from)
      setAt({ story: word.story, after: word.to })
    }
  }
  const step = (by: 1 | -1) => {
    if (!word) return
    const i = word.points.indexOf(point) + by
    if (i >= 0 && i < word.points.length) setPoint(word.points[i])
  }
  const pieces: string[] = []
  if (word) {
    let from = 0
    for (const p of word.points) {
      pieces.push(word.text.slice(from, p))
      from = p
    }
    pieces.push(word.text.slice(from))
  }

  return (
    <div
      className="modal-backdrop manual-hyphenation-backdrop"
      ref={keys.ref}
      onKeyDown={(e) => {
        if (e.key === 'ArrowLeft') step(-1)
        else if (e.key === 'ArrowRight') step(1)
        else keys.onKeyDown(e)
      }}
    >
      <form
        ref={form}
        tabIndex={-1}
        className="modal gs-form tco-dialog hlc-dialog manual-hyphenation-dialog pg-dlg"
        noValidate
        onSubmit={(e) => {
          e.preventDefault()
          if (word) answer(true)
          else if (found === 'done') onClose()
        }}
      >
        <h2>{t('ribbonHyphManualTitle')}</h2>
        {found === 'done' ? (
          <p className="manual-hyphenation-done">{t('ribbonHyphDone')}</p>
        ) : (
          <div className="manual-hyphenation-row">
            <span>{fieldLabel(t('ribbonHyphAt'))}</span>
            <div className="manual-hyphenation-word" aria-busy={!word}>
              {pieces.map((piece, i) => (
                <span key={i}>
                  {i > 0 && (
                    <button
                      type="button"
                      className={
                        word!.points[i - 1] === point
                          ? 'manual-hyphenation-point active'
                          : 'manual-hyphenation-point'
                      }
                      aria-pressed={word!.points[i - 1] === point}
                      onClick={() => setPoint(word!.points[i - 1])}
                    >
                      -
                    </button>
                  )}
                  {piece}
                </span>
              ))}
            </div>
          </div>
        )}
        <div className="modal-actions">
          {found === 'done' ? (
            <button type="submit" className="primary" autoFocus>
              {t('ribbonOk')}
            </button>
          ) : (
            <>
              <button type="button" onClick={onClose}>
                {t('ribbonCancel')}
              </button>
              <button type="button" disabled={!word} onClick={() => answer(false)}>
                {t('ribbonPropNo')}
              </button>
              <button type="submit" className="primary" disabled={!word}>
                {t('ribbonPropYes')}
              </button>
            </>
          )}
        </div>
      </form>
    </div>
  )
}
