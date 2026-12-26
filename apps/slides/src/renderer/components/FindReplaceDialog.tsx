/**
 * Find/replace floating panel (⌘F) — modeled on PowerPoint "Home → Find/Replace".
 * Find works on render-tree text (element-granularity hits, page jump + select); replace goes
 * through the main-process model layer (in-run matching, byte-faithful patches), and on success
 * changed slides refresh.
 */
import { useEffect, useId, useRef, useState } from 'react'
import { fieldLabel } from '@genoffice/ui'
import { useI18n } from '../i18n/locale'
import type { SlideUpdate } from '../../shared/ipc'
import type {
  GroupRenderNode,
  RenderNode,
  RenderSlide,
  RenderTextLayout,
  ShapeRenderNode,
  TableRenderNode,
} from '@genoffice/pptx-render'

export interface FindMatch {
  slideIndex: number
  sourceId: string
  count: number
}

/** Laid-out text → plain text (skip bullet glyphs; restore spaces swallowed by wrapping; newline between paragraphs). */
function layoutText(text?: RenderTextLayout): string {
  if (!text) return ''
  let out = ''
  text.lines.forEach((l, i) => {
    if (i > 0 && l.paraStart !== false) out += '\n'
    out += l.runs
      // an equation is not text to find: a break in the line, as replace sees it
      .map((r) => (r.isBullet ? '' : r.equation ? '\n' : r.text))
      .join('')
    if (l.trailingSpace) out += l.trailingText ?? ' '
  })
  return out
}

/**
 * Searchable text aggregated from a node (including group children/table cells).
 *
 * Deliberately the **raw** view, unlike the model's read path: a span withheld
 * from a model is the reader's own text, and their find-and-replace has to
 * reach it. This is the reader acting as the owner, not the model being handed
 * something it was not shown.
 */
function nodeText(n: RenderNode): string {
  if (n.type === 'text' || n.type === 'shape') return layoutText((n as ShapeRenderNode).text)
  if (n.type === 'table')
    return (n as TableRenderNode).cells.map((c) => layoutText(c.text)).join('\n')
  if (n.type === 'group') return (n as GroupRenderNode).children.map(nodeText).join('\n')
  return ''
}

function countHits(hay: string, needle: string, matchCase: boolean): number {
  if (!needle) return 0
  const h = matchCase ? hay : hay.toLowerCase()
  const q = matchCase ? needle : needle.toLowerCase()
  let n = 0
  for (let i = h.indexOf(q); i >= 0; i = h.indexOf(q, i + q.length)) n++
  return n
}

export function buildMatches(
  slides: RenderSlide[],
  query: string,
  matchCase: boolean,
): FindMatch[] {
  const out: FindMatch[] = []
  if (!query) return out
  slides.forEach((sl, si) => {
    for (const n of sl.nodes) {
      if (n.decoration) continue
      const count = countHits(nodeText(n), query, matchCase)
      if (count > 0) out.push({ slideIndex: si, sourceId: n.sourceId, count })
    }
  })
  return out
}

export function FindReplaceDialog({
  slides,
  onNavigate,
  onReplaced,
  onClose,
}: {
  slides: RenderSlide[]
  onNavigate: (slideIndex: number, sourceId: string) => void
  onReplaced: (update: SlideUpdate) => void
  onClose: () => void
}) {
  const { t } = useI18n()
  const [query, setQuery] = useState('')
  const [replaceText, setReplaceText] = useState('')
  const [matchCase, setMatchCase] = useState(false)
  const [cursor, setCursor] = useState(-1)
  const [status, setStatus] = useState('')
  const findRef = useRef<HTMLInputElement>(null)
  const titleId = useId()

  useEffect(() => findRef.current?.focus(), [])

  // Recompute the hit list when slides change (refresh after replace) or conditions change; the cursor is invalidated
  const matches = buildMatches(slides, query, matchCase)
  const total = matches.reduce((a, m) => a + m.count, 0)

  const findNext = () => {
    if (!matches.length) {
      setStatus(t('paneFrNotFound'))
      return
    }
    const next = (cursor + 1) % matches.length
    setCursor(next)
    const m = matches[next]!
    onNavigate(m.slideIndex, m.sourceId)
    setStatus(t('paneFrMatchPos', { i: String(next + 1), n: String(matches.length) }))
  }

  const doReplace = async (all: boolean) => {
    if (!query) return
    const cur = !all && cursor >= 0 ? matches[cursor] : undefined
    if (!all && !cur) {
      findNext()
      return
    }
    const r = await window.slidesApi.findReplace({
      find: query,
      replace: replaceText,
      matchCase,
      ...(all ? {} : { firstOnly: true, slideIndex: cur!.slideIndex, elementId: cur!.sourceId }),
    })
    if (!r || !r.count || !r.update) {
      setStatus(t('paneFrNotFound'))
      return
    }
    onReplaced(r.update)
    setStatus(t('paneFrReplaced', { n: String(r.count) }))
    if (!all) setCursor(cursor - 1) // The current item is consumed; the next findNext lands on the following one
  }

  // no backdrop and no focus trap: the slide stays editable beside it
  return (
    <div
      className="modal dlg dialog-floating find-panel"
      role="dialog"
      aria-labelledby={titleId}
      onKeyDown={(e) => e.key === 'Escape' && onClose()}
    >
      <h2 id={titleId}>{t('paneFrTitle')}</h2>
      <button
        type="button"
        className="find-panel-close"
        onClick={onClose}
        data-tip="Esc"
        aria-label={t('paneCsdClose')}
      >
        ×
      </button>
      <div
        className="dlg-body"
        onKeyDown={(e) => {
          if (
            e.key === 'Enter' &&
            !e.nativeEvent.isComposing &&
            e.target instanceof HTMLInputElement
          )
            findNext()
        }}
      >
        <div className="dlg-panel">
          <section className="dlg-group">
            <div className="dlg-grid">
              <label className="dlg-field">
                <span className="dlg-label">{fieldLabel(t('paneFrFind'))}</span>
                <input
                  ref={findRef}
                  type="text"
                  value={query}
                  onChange={(e) => {
                    setQuery(e.target.value)
                    setCursor(-1)
                    setStatus('')
                  }}
                />
              </label>
              <div className="find-panel-opts">
                <label className="dlg-check">
                  <input
                    type="checkbox"
                    checked={matchCase}
                    onChange={(e) => setMatchCase(e.target.checked)}
                  />
                  {t('paneFrMatchCase')}
                </label>
                <span className="find-panel-status">
                  {status ||
                    (query
                      ? t('paneFrMatchPos', {
                          i: String(Math.max(cursor + 1, 0)),
                          n: String(matches.length),
                        })
                      : '')}
                </span>
              </div>
              <label className="dlg-field">
                <span className="dlg-label">{fieldLabel(t('paneFrReplaceWith'))}</span>
                <input
                  type="text"
                  value={replaceText}
                  onChange={(e) => setReplaceText(e.target.value)}
                />
              </label>
            </div>
          </section>
        </div>
      </div>
      <div className="modal-actions">
        <button onClick={() => void doReplace(false)} disabled={!query}>
          {t('paneFrReplace')}
        </button>
        <button onClick={() => void doReplace(true)} disabled={!query || !total}>
          {t('paneFrReplaceAll')}
        </button>
        <button className="primary" onClick={findNext} disabled={!query}>
          {t('paneFrFindNext')}
        </button>
      </div>
    </div>
  )
}
