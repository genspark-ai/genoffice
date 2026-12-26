import { useEffect, useRef, useState } from 'react'
import type { CSSProperties, ReactElement } from 'react'
import { Dropdown } from '@genoffice/ui'
import { useI18n } from '../i18n/locale'
import type { StringKey } from '../i18n/locale'
import type { Brief, BriefSection, BriefStyle } from '../document/brief'
import type { BriefDecision, PlanMode } from '../ai/tools'

const DENSITIES = ['compact', 'regular', 'airy'] as const
const PALETTE_KEYS = ['primary', 'accent', 'bg', 'surface', 'text'] as const
type PaletteKey = (typeof PALETTE_KEYS)[number]
type TokenKey = 'radius' | 'shadow'
const PALETTE_LABEL: Record<PaletteKey, StringKey> = {
  primary: 'briefPrimary',
  accent: 'briefAccent',
  bg: 'briefBg',
  surface: 'briefSurface',
  text: 'briefText',
}
const DENSITY_LABEL: Record<(typeof DENSITIES)[number], StringKey> = {
  compact: 'briefDensityCompact',
  regular: 'briefDensityRegular',
  airy: 'briefDensityAiry',
}
const TOKEN_LABEL: Record<TokenKey, StringKey> = {
  radius: 'briefRadius',
  shadow: 'briefShadow',
}

/**
 * What a person can actually choose between. A stack or a shadow written out
 * in CSS is not something anyone types from memory, so each of these is a
 * short menu; the value sent on is still the CSS the page writer expects.
 */
interface Preset {
  label: StringKey
  value: string
}
const FONT_PRESETS: Preset[] = [
  {
    label: 'briefFontSans',
    value: '-apple-system, "PingFang SC", "Microsoft YaHei", "Noto Sans SC", sans-serif',
  },
  {
    label: 'briefFontSerif',
    value: '"Songti SC", "Noto Serif SC", "Source Han Serif SC", Georgia, serif',
  },
  { label: 'briefFontRounded', value: 'ui-rounded, "Yuanti SC", "PingFang SC", sans-serif' },
  { label: 'briefFontMono', value: 'ui-monospace, "SF Mono", Menlo, Consolas, monospace' },
]
const RADIUS_PRESETS: Preset[] = [
  { label: 'briefRadiusNone', value: '0' },
  { label: 'briefRadiusSmall', value: '6px' },
  { label: 'briefRadiusLarge', value: '16px' },
]
const SHADOW_PRESETS: Preset[] = [
  { label: 'briefShadowNone', value: 'none' },
  { label: 'briefShadowSoft', value: '0 2px 8px rgba(0, 0, 0, 0.08)' },
  { label: 'briefShadowStrong', value: '0 12px 32px rgba(0, 0, 0, 0.18)' },
]

/** First family of a font stack, without its quotes: the name a person would call the font by. */
function firstFamily(stack: string): string {
  return (stack.split(',')[0] ?? '').trim().replace(/^["']|["']$/g, '')
}

function isHex(v: string | undefined): v is string {
  return !!v && /^#[0-9a-fA-F]{6}$/.test(v)
}

let colorProbe: CanvasRenderingContext2D | null | undefined
const hexCache = new Map<string, string | undefined>()
/**
 * Any opaque CSS colour as #rrggbb, for showing it: the model is asked for hex
 * but may answer `royalblue` or `rgb(20, 80, 200)`, and a swatch that falls
 * back to grey would show a colour the plan does not have. Display only — the
 * value sent on stays as written unless the user changes it.
 */
function hexOf(v: string | undefined): string | undefined {
  if (!v) return undefined
  if (isHex(v)) return v
  if (hexCache.has(v)) return hexCache.get(v)
  if (colorProbe === undefined)
    colorProbe =
      typeof document === 'undefined' ? null : document.createElement('canvas').getContext('2d')
  let hex: string | undefined
  if (colorProbe) {
    // an unparsable value leaves fillStyle untouched: two different sentinels tell that apart
    colorProbe.fillStyle = '#000001'
    colorProbe.fillStyle = v
    const a = colorProbe.fillStyle
    colorProbe.fillStyle = '#000002'
    colorProbe.fillStyle = v
    const b = colorProbe.fillStyle
    if (a === b && isHex(a)) hex = a
  }
  hexCache.set(v, hex)
  return hex
}

/** The density the menu knows for a word the model may have used instead. */
function densityOf(v: string | undefined): string {
  const word = (v ?? '').trim().toLowerCase()
  if (!word) return 'regular'
  if (/^(compact|dense|tight|condensed)$/.test(word)) return 'compact'
  if (/^(airy|spacious|loose|relaxed|roomy|generous)$/.test(word)) return 'airy'
  if (/^(regular|normal|medium|default|standard|comfortable)$/.test(word)) return 'regular'
  return v!
}

function luminance(hex: string): number {
  const n = parseInt(hex.slice(1), 16)
  const [r, g, b] = [n >> 16, (n >> 8) & 255, n & 255].map((v) => {
    const c = v / 255
    return c <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4
  }) as [number, number, number]
  return 0.2126 * r + 0.7152 * g + 0.0722 * b
}

function contrast(a: string, b: string): number {
  const [hi, lo] = [luminance(a), luminance(b)].sort((x, y) => y - x) as [number, number]
  return (hi + 0.05) / (lo + 0.05)
}

/** The first candidate that can be read on `bg`; a proposal whose colours vanish into each other still gets a legible sample. */
function legible(bg: string, ...candidates: string[]): string {
  return (
    candidates.find((c) => contrast(c, bg) >= 3) ?? (luminance(bg) > 0.4 ? '#000000' : '#ffffff')
  )
}

function cloneStyle(s: BriefStyle): BriefStyle {
  return {
    ...s,
    palette: { ...s.palette },
    typography: { ...s.typography },
    tokens: { ...s.tokens },
  }
}

/**
 * Leading CSS length of a token the model may have written as prose ("4px,
 * almost square"). A bare 0 counts: it is the one length CSS takes without a
 * unit, and what the square-corners preset writes.
 */
function tokenLength(v: string | undefined, fallback: number, max: number): number {
  const s = (v ?? '').trim()
  const m = /^(\d+(?:\.\d+)?)px/.exec(s)
  const length = m ? Number(m[1]) : /^0(?![\d.])/.test(s) ? 0 : fallback
  return Math.min(length, max)
}

/**
 * One direction as a miniature page drawn from its own palette / fonts /
 * tokens — a nav strip, a heading sample, a button and a row of cards, so it
 * reads as a page and not a diagram. Everything inside the thumbnail is a
 * document color, not chrome; the ring and the name under it are chrome.
 */
function StyleTile({
  style,
  selected,
  onSelect,
}: {
  style: BriefStyle
  selected: boolean
  onSelect: () => void
}): ReactElement {
  const p = style.palette
  const bg = hexOf(p.bg) ?? '#ffffff'
  const text = hexOf(p.text) ?? legible(bg, '#1f2328', '#f5f5f5')
  const primary = hexOf(p.primary) ?? text
  const accent = hexOf(p.accent) ?? primary
  const surface = hexOf(p.surface) ?? bg
  const body = legible(bg, text)
  const heading = legible(bg, primary, accent, text)
  // the miniature is about a quarter of the real thing, and so are its corners
  const radius = tokenLength(style.tokens?.radius, 8, 16) / 4
  const shadow = style.tokens?.shadow?.trim()
  const page: CSSProperties = {
    background: bg,
    color: body,
    boxShadow: `inset 0 0 0 1px ${body}1f`,
  }
  const card: CSSProperties = {
    background: surface,
    borderRadius: radius,
    boxShadow:
      shadow && shadow !== 'none'
        ? `0 0 0 1px ${body}14, 0 1px 2px ${body}26`
        : `0 0 0 1px ${body}1f`,
  }
  return (
    <button
      type="button"
      className="brief-tile"
      role="radio"
      aria-checked={selected}
      onClick={onSelect}
      title={style.tone}
    >
      <span className="brief-tile-page" style={page}>
        <span className="brief-tile-nav">
          <i style={{ background: heading }} />
          <b />
          <b />
        </span>
        <span
          className="brief-tile-sample"
          style={{ fontFamily: style.typography.heading, color: heading }}
        >
          Aa
        </span>
        <i className="brief-tile-cta" style={{ background: accent, borderRadius: radius }} />
        <span className="brief-tile-cards">
          <i style={card} />
          <i style={card} />
          <i style={card} />
        </span>
      </span>
      <span className="brief-tile-name">{style.name || style.tone}</span>
    </button>
  )
}

/**
 * Proposal shown while plan_page waits: the pitch, the direction, the page
 * structure. Whatever can be changed sits in a frame — a field, a dropdown,
 * a section row — and whatever has no frame is a label. The finer style
 * settings stay folded behind "More". Every field the user touches is recorded so the
 * model keeps it verbatim; "another plan" hands a note back.
 */
export function BriefCard({
  brief,
  mode,
  onDecide,
}: {
  brief: Brief
  /** what confirming does: generate a page (new / redesign), change its style only, or just pin the plan */
  mode: PlanMode
  onDecide: (decision: BriefDecision) => void
}): ReactElement {
  const { t } = useI18n()
  const [styles, setStyles] = useState<BriefStyle[]>(() =>
    [brief.style, ...(brief.alternatives ?? [])].map(cloneStyle),
  )
  const [sel, setSel] = useState(0)
  const [draft, setDraft] = useState<Omit<Brief, 'style' | 'alternatives'>>(() => ({
    core_hook: brief.core_hook,
    sections: brief.sections.map((s) => ({ ...s })),
    meta: { ...brief.meta },
    version: 1,
  }))
  const [edited, setEdited] = useState<Set<string>>(new Set())
  const [redoNote, setRedoNote] = useState<string | null>(null)
  const [tuneOpen, setTuneOpen] = useState(false)
  const [metaOpen, setMetaOpen] = useState(false)
  // The section whose description is open for editing. Closing waits a moment
  // after the caret leaves: the row gets shorter when it closes, and a click
  // that took the caret away must land before the rows below move up.
  const [openDesc, setOpenDesc] = useState<number | null>(null)
  const closeTimer = useRef<ReturnType<typeof setTimeout> | undefined>(undefined)
  const openDescription = (i: number) => {
    clearTimeout(closeTimer.current)
    setOpenDesc(i)
  }
  const closeDescriptionSoon = () => {
    clearTimeout(closeTimer.current)
    closeTimer.current = setTimeout(() => setOpenDesc(null), 200)
  }
  useEffect(() => () => clearTimeout(closeTimer.current), [])

  // Whether the plan runs on below the fold. The card is half the window at
  // most, and where it cuts off can fall in the space between two parts,
  // where neither the fade nor a hidden scrollbar says anything.
  const bodyRef = useRef<HTMLDivElement>(null)
  const [moreBelow, setMoreBelow] = useState(false)
  const measureBody = () => {
    const b = bodyRef.current
    if (b) setMoreBelow(b.scrollHeight - b.scrollTop - b.clientHeight > 12)
  }
  // after every render: what is shown (and so how tall it is) only changes with state
  useEffect(measureBody)

  // The scrollbar behaves like the system's: it shows while the plan is being
  // scrolled or the pointer is moving over it, and goes after a moment of
  // stillness — also when the pointer simply stays where it is. Set on the
  // element directly: this fires on every pointer move and needs no render.
  const idleTimer = useRef<ReturnType<typeof setTimeout> | undefined>(undefined)
  const restScrollbar = () => {
    clearTimeout(idleTimer.current)
    delete bodyRef.current?.dataset.scrollbar
  }
  const wakeScrollbar = () => {
    const b = bodyRef.current
    if (!b) return
    b.dataset.scrollbar = 'on'
    clearTimeout(idleTimer.current)
    idleTimer.current = setTimeout(restScrollbar, 1200)
  }
  useEffect(() => () => clearTimeout(idleTimer.current), [])
  useEffect(() => {
    const b = bodyRef.current
    if (!b || typeof ResizeObserver === 'undefined') return
    const observer = new ResizeObserver(measureBody)
    observer.observe(b)
    return () => observer.disconnect()
  }, [])
  const style = styles[sel] ?? styles[0]!
  const proposed = [brief.style, ...(brief.alternatives ?? [])][sel] ?? brief.style

  /** The way into a part's secondary settings: the same control on the pitch and on the direction. */
  const tuneToggle = (open: boolean, toggle: () => void, controls: string): ReactElement => (
    <button
      type="button"
      className="brief-tune-toggle"
      aria-expanded={open}
      aria-controls={controls}
      onClick={toggle}
    >
      {t('briefMore')}
      <svg viewBox="0 0 12 12" aria-hidden="true">
        <path d="M2.5 4.5 6 8l3.5-3.5" />
      </svg>
    </button>
  )

  /**
   * A menu over one free-text style value: what the chosen direction came
   * with first, named in plain words, then the presets. Choosing writes the
   * CSS value.
   */
  const presetSelect = (
    name: string,
    current: string | undefined,
    own: string | undefined,
    ownName: string,
    presets: Preset[],
    onPick: (value: string) => void,
  ): ReactElement => {
    const value = current ?? ''
    const ownValue = own ?? ''
    const listed = presets.some((p) => p.value === value)
    return (
      <Dropdown
        className="brief-dd"
        ariaLabel={name}
        value={value}
        onPick={onPick}
        options={[
          // listed even when the proposal left it out: an empty menu would show nothing at all
          ...(presets.some((p) => p.value === ownValue)
            ? []
            : [{ value: ownValue, label: ownName }]),
          ...(!listed && value !== ownValue ? [{ value, label: value || '—' }] : []),
          ...presets.map((p) => ({ value: p.value, label: t(p.label) })),
        ]}
      />
    )
  }

  const touch = (field: string) => setEdited((prev) => new Set(prev).add(field))
  const patchStyle = (fn: (s: BriefStyle) => BriefStyle, field: string) => {
    setStyles((all) => all.map((s, i) => (i === sel ? fn(s) : s)))
    touch(field)
  }
  const setStyle = (patch: Partial<BriefStyle>, field: string) =>
    patchStyle((s) => ({ ...s, ...patch }), field)
  const setPalette = (key: PaletteKey, value: string) =>
    patchStyle((s) => ({ ...s, palette: { ...s.palette, [key]: value } }), `style.palette.${key}`)
  const setTypography = (key: 'heading' | 'body', value: string) =>
    patchStyle(
      (s) => ({ ...s, typography: { ...s.typography, [key]: value } }),
      `style.typography.${key}`,
    )
  const setToken = (key: TokenKey, value: string) =>
    patchStyle((s) => ({ ...s, tokens: { ...s.tokens, [key]: value } }), `style.tokens.${key}`)
  const pickDirection = (i: number) => {
    setSel(i)
    if (i !== 0) touch('style')
  }
  const setSection = (i: number, patch: Partial<BriefSection>) => {
    setDraft((d) => ({
      ...d,
      sections: d.sections.map((s, k) => (k === i ? { ...s, ...patch } : s)),
    }))
    touch(`sections[${i}]`)
  }
  const removeSection = (i: number) => {
    setOpenDesc(null)
    setDraft((d) => ({ ...d, sections: d.sections.filter((_, k) => k !== i) }))
    touch('sections')
  }
  const addSection = () => {
    setDraft((d) => ({ ...d, sections: [...d.sections, { title: '', brief: '' }] }))
    touch('sections')
  }
  const setMeta = (key: 'title' | 'audience' | 'length' | 'language', value: string) => {
    setDraft((d) => ({ ...d, meta: { ...d.meta, [key]: value } }))
    touch(`meta.${key}`)
  }

  const canGenerate =
    draft.core_hook.trim().length > 0 && draft.sections.some((s) => s.title.trim())

  const confirm = () =>
    onDecide({
      kind: 'confirmed',
      brief: {
        ...draft,
        style,
        sections: draft.sections.filter((s) => s.title.trim() || s.brief.trim()),
        user_edited: [...edited],
      },
    })

  // A restyle keeps the page's structure and text, so only the direction is on
  // offer; an extract generates nothing and only records the plan it shows.
  const restyle = mode === 'restyle'
  const hint = restyle ? 'briefHintRestyle' : mode === 'extract' ? 'briefHintExtract' : 'briefHint'
  const confirmLabel = restyle
    ? 'briefApplyStyle'
    : mode === 'extract'
      ? 'briefConfirm'
      : 'briefGenerate'

  return (
    <div className="brief-card brief-form" role="form" aria-label={t('briefTitle')}>
      <div className="brief-head">
        <span className="brief-title">{t('briefTitle')}</span>
        <span className="brief-hint">{t(hint)}</span>
        <button
          type="button"
          className="brief-close"
          aria-label={t('briefDismiss')}
          data-tip={t('briefDismiss')}
          onClick={() => onDecide({ kind: 'cancelled' })}
        >
          <svg viewBox="0 0 12 12" aria-hidden="true">
            <path d="M2.5 2.5l7 7M9.5 2.5l-7 7" />
          </svg>
        </button>
      </div>

      <div
        className="brief-body"
        ref={bodyRef}
        onScroll={() => {
          measureBody()
          wakeScrollbar()
        }}
        onPointerMove={wakeScrollbar}
        onPointerLeave={restScrollbar}
      >
        {!restyle && (
          <section className="brief-part">
            <div className="brief-part-head">
              <label className="brief-label" htmlFor="brief-hook">
                {t('briefCoreHook')}
              </label>
              {tuneToggle(metaOpen, () => setMetaOpen((open) => !open), 'brief-meta')}
            </div>
            <textarea
              id="brief-hook"
              className="brief-prop"
              rows={1}
              value={draft.core_hook}
              onChange={(e) => {
                setDraft((d) => ({ ...d, core_hook: e.target.value }))
                touch('core_hook')
              }}
            />
            {metaOpen && (
              <div className="brief-props" id="brief-meta">
                <label htmlFor="brief-audience">{t('briefAudience')}</label>
                <textarea
                  id="brief-audience"
                  className="brief-prop"
                  rows={1}
                  value={draft.meta?.audience ?? ''}
                  onChange={(e) => setMeta('audience', e.target.value)}
                />
                <label htmlFor="brief-length">{t('briefLength')}</label>
                <input
                  id="brief-length"
                  className="brief-prop"
                  type="text"
                  value={draft.meta?.length ?? ''}
                  onChange={(e) => setMeta('length', e.target.value)}
                />
              </div>
            )}
          </section>
        )}

        <section className="brief-part">
          <div className="brief-part-head">
            <span className="brief-label" id="brief-directions-label">
              {t('briefDirections')}
            </span>
            {tuneToggle(tuneOpen, () => setTuneOpen((open) => !open), 'brief-tune')}
          </div>
          <div
            className="brief-directions"
            role="radiogroup"
            aria-labelledby="brief-directions-label"
          >
            {styles.map((s, i) => (
              <StyleTile key={i} style={s} selected={i === sel} onSelect={() => pickDirection(i)} />
            ))}
          </div>
          {tuneOpen && (
            <div className="brief-props" id="brief-tune">
              <label htmlFor="brief-tone">{t('briefTone')}</label>
              <textarea
                id="brief-tone"
                className="brief-prop"
                rows={1}
                value={style.tone}
                onChange={(e) => setStyle({ tone: e.target.value }, 'style.tone')}
              />
              <label htmlFor="brief-layout">{t('briefLayout')}</label>
              <textarea
                id="brief-layout"
                className="brief-prop"
                rows={1}
                value={style.layout ?? ''}
                onChange={(e) => setStyle({ layout: e.target.value }, 'style.layout')}
              />

              <span>{t('briefPalette')}</span>
              <div className="brief-palette">
                {PALETTE_KEYS.map((key) => {
                  const value = style.palette[key]
                  return (
                    <label key={key} className="brief-swatch" data-tip={t(PALETTE_LABEL[key])}>
                      <input
                        type="color"
                        value={
                          hexOf(value) ??
                          (key === 'bg' || key === 'surface' ? '#ffffff' : '#333333')
                        }
                        aria-label={t(PALETTE_LABEL[key])}
                        onChange={(e) => setPalette(key, e.target.value)}
                      />
                    </label>
                  )
                })}
              </div>

              <div className="brief-prop-grid">
                <div className="brief-prop-cell">
                  <span>{t('briefHeadingFont')}</span>
                  {presetSelect(
                    t('briefHeadingFont'),
                    style.typography.heading,
                    proposed.typography.heading,
                    firstFamily(proposed.typography.heading ?? '') || t('briefDefault'),
                    FONT_PRESETS,
                    (v) => setTypography('heading', v),
                  )}
                </div>
                <div className="brief-prop-cell">
                  <span>{t('briefBodyFont')}</span>
                  {presetSelect(
                    t('briefBodyFont'),
                    style.typography.body,
                    proposed.typography.body,
                    firstFamily(proposed.typography.body ?? '') || t('briefDefault'),
                    FONT_PRESETS,
                    (v) => setTypography('body', v),
                  )}
                </div>
              </div>
              <div className="brief-prop-grid brief-prop-grid-3">
                <div className="brief-prop-cell">
                  <span>{t(TOKEN_LABEL.radius)}</span>
                  {presetSelect(
                    t(TOKEN_LABEL.radius),
                    style.tokens?.radius,
                    proposed.tokens?.radius,
                    t('briefDefault'),
                    RADIUS_PRESETS,
                    (v) => setToken('radius', v),
                  )}
                </div>
                <div className="brief-prop-cell">
                  <span>{t(TOKEN_LABEL.shadow)}</span>
                  {presetSelect(
                    t(TOKEN_LABEL.shadow),
                    style.tokens?.shadow,
                    proposed.tokens?.shadow,
                    t('briefDefault'),
                    SHADOW_PRESETS,
                    (v) => setToken('shadow', v),
                  )}
                </div>
                <div className="brief-prop-cell">
                  <span>{t('briefDensity')}</span>
                  <Dropdown
                    className="brief-dd"
                    ariaLabel={t('briefDensity')}
                    value={densityOf(style.density)}
                    onPick={(v) => setStyle({ density: v }, 'style.density')}
                    options={DENSITIES.map((d) => ({
                      value: d as string,
                      label: t(DENSITY_LABEL[d]),
                    }))}
                  />
                </div>
              </div>
              <label className="brief-prop-check gs-controls" htmlFor="brief-docx">
                <input
                  id="brief-docx"
                  type="checkbox"
                  checked={style.docx_friendly === true}
                  onChange={(e) =>
                    setStyle({ docx_friendly: e.target.checked }, 'style.docx_friendly')
                  }
                />
                {t('briefDocxFriendly')}
              </label>
            </div>
          )}
        </section>

        {!restyle && (
          <section className="brief-part">
            <div className="brief-part-head">
              <span className="brief-label">{t('briefSections')}</span>
            </div>
            <div className="brief-sections">
              {draft.sections.map((s, i) => (
                <div key={i} className="brief-section">
                  <input
                    type="text"
                    value={s.title}
                    onChange={(e) => setSection(i, { title: e.target.value })}
                    aria-label={t('briefSections')}
                  />
                  <button
                    type="button"
                    className="brief-section-remove"
                    aria-label={t('briefRemoveSection')}
                    title={t('briefRemoveSection')}
                    onClick={() => removeSection(i)}
                  >
                    <svg viewBox="0 0 10 10" aria-hidden="true">
                      <path d="M2.5 2.5l5 5M7.5 2.5l-5 5" />
                    </svg>
                  </button>
                  {openDesc === i ? (
                    <textarea
                      className="brief-section-desc"
                      autoFocus
                      rows={1}
                      value={s.brief}
                      placeholder={t('briefSectionBrief')}
                      onChange={(e) => setSection(i, { brief: e.target.value })}
                      onBlur={closeDescriptionSoon}
                    />
                  ) : (
                    <span
                      className={`brief-section-desc${s.brief ? '' : ' brief-placeholder'}`}
                      tabIndex={0}
                      onFocus={() => openDescription(i)}
                      onClick={() => openDescription(i)}
                    >
                      {s.brief || t('briefSectionBrief')}
                    </span>
                  )}
                </div>
              ))}
            </div>
            <button type="button" className="brief-add" onClick={addSection}>
              {t('briefAddSection')}
            </button>
          </section>
        )}
      </div>

      <div className="brief-foot">
        {moreBelow && (
          <button
            type="button"
            className="brief-more-below"
            tabIndex={-1}
            aria-hidden="true"
            onClick={() => {
              const b = bodyRef.current
              b?.scrollBy({ top: b.clientHeight * 0.8, behavior: 'smooth' })
            }}
          >
            <svg viewBox="0 0 12 12">
              <path d="M2.5 4.5 6 8l3.5-3.5" />
            </svg>
          </button>
        )}
        <div className="brief-actions">
          {redoNote !== null ? (
            <>
              <input
                className="brief-redo-input"
                autoFocus
                value={redoNote}
                placeholder={t('briefRedoPlaceholder')}
                onChange={(e) => setRedoNote(e.target.value)}
                onKeyDown={(e) => {
                  if (e.key === 'Enter') onDecide({ kind: 'redo', note: redoNote.trim() })
                  if (e.key === 'Escape') setRedoNote(null)
                }}
              />
              <button
                type="button"
                className="brief-btn"
                onClick={() => onDecide({ kind: 'redo', note: redoNote.trim() })}
              >
                {t('briefRedo')}
              </button>
            </>
          ) : (
            <>
              <button type="button" className="brief-btn" onClick={() => setRedoNote('')}>
                {t('briefRedo')}
              </button>
              <button
                type="button"
                className="brief-btn primary"
                disabled={!canGenerate}
                onClick={confirm}
              >
                {t(confirmLabel)}
              </button>
            </>
          )}
        </div>
      </div>
    </div>
  )
}
