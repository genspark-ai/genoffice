import { Fragment, useEffect, useId, useMemo, useRef, useState, useSyncExternalStore } from 'react'
import type { ComponentProps, CSSProperties, ReactNode } from 'react'
import type { Editor } from '@tiptap/core'
import type { TextGlow, TextReflection, TextShadow, ThemeColors } from '@genoffice/docx-engine'
import { fieldLabel, rangeAt, useDismissablePopover, useEscapeLayer } from '@genoffice/ui'
import type { ActionCommandId } from '../../shared/commands'
import { NONE } from '../commands/menu-commands'
import { withStepName } from '../commands/undo-names'
import { getActiveSubEditor } from '../editor/active-editor'
import { setInactiveSelectionShown } from '../editor/inactive-selection'
import { declStyle, textFillGradientCss } from '../editor/text-effects'
import {
  GRADIENT_PRESETS,
  GRADIENT_PRESET_ACCENTS,
  GRADIENT_TYPES,
  MAX_GRADIENT_STOPS,
  MIN_GRADIENT_STOPS,
  NO_FX,
  REFLECTION_PRESETS,
  SHADOW_PRESETS,
  TEXT_FX_PRESETS,
  accentHexOf,
  changeTextFx,
  fxStart,
  glowPresetsOf,
  gradientDirectionOf,
  gradientDirectionsOf,
  gradientPresetOf,
  gradientTypeOf,
  reflectionPresetOf,
  sameGradient,
  shadowPresetOf,
  textFxDecls,
  textFxPresetOf,
  textFxShown,
  withAddedStop,
  withGradientAngle,
  withGradientDirection,
  withGradientType,
  withStop,
  withoutStop,
  type GradientDirection,
  type GradientFill,
  type TextFx,
  type TextFxChange,
  type TextFxShown,
} from '../editor/text-fx'
import { useI18n, type StringKey } from '../i18n/locale'
import { ColorDropdown } from './ColorDropdown'
import {
  FormatPaneFrame,
  PaneDropdown,
  PaneSection,
  Row,
  UnitField,
  useFormatPane,
} from './format-pane-parts'
import {
  DIRECTION_LABELS,
  PRESET_LABELS,
  REFLECTION_LABELS,
  SHADOW_LABELS,
  TYPE_LABELS,
} from './TextEffectsDialog'

export const TEXT_PANE_SECTIONS = {
  fill: ['presets', 'fill', 'outline'],
  effects: ['shadow', 'reflection', 'glow'],
} as const
type PaneTab = keyof typeof TEXT_PANE_SECTIONS
export type TextPaneSection = (typeof TEXT_PANE_SECTIONS)[PaneTab][number]

const TITLES: Record<TextPaneSection, StringKey> = {
  presets: 'ribbonColPresets',
  fill: 'ribbonTfxTextFill',
  outline: 'ribbonTfxTextOutline',
  shadow: 'ribbonPbShadow',
  reflection: 'ribbonTfxReflection',
  glow: 'ribbonTfxGlow',
}

interface PaneView {
  tab: PaneTab
  folded: ReadonlySet<TextPaneSection>
}

/** as Word has them at first: the effects folded. Kept from text to picture and back, and when the pane reopens */
let view: PaneView = { tab: 'fill', folded: new Set(TEXT_PANE_SECTIONS.effects) }
const watchers = new Set<() => void>()
const setView = (next: Partial<PaneView>) => {
  view = { ...view, ...next }
  watchers.forEach((told) => told())
}
const watchView = (told: () => void) => {
  watchers.add(told)
  return () => void watchers.delete(told)
}

/** turns the pane to a section and unfolds it, open or about to be */
export function turnTextPaneTo(section: string | undefined): void {
  for (const tab of Object.keys(TEXT_PANE_SECTIONS) as PaneTab[]) {
    const found = TEXT_PANE_SECTIONS[tab].find((id) => id === section)
    if (found) setView({ tab, folded: new Set([...view.folded].filter((id) => id !== found)) })
  }
}

const AUTO_BASE = '000000'
/** the widest line and the largest glow Word's own fields take */
const OUTLINE_PT_MAX = 1584
const GLOW_PT_MAX = 150
const SHADOW_BLUR_PT_MAX = 100
const SHADOW_DISTANCE_PT_MAX = 200
const REFLECTION_DISTANCE_PT_MAX = 100

type Change = (label: StringKey, change: TextFxChange, held?: boolean) => void

/** Word's Format Text Effects pane, with the effects this editor has; each control acts at once */
export function TextFormatPane({
  editor,
  editable,
  theme,
  onCommand,
  onClose,
}: {
  editor: Editor
  editable: boolean
  /** the colours of the document's theme: its accents are the columns of the preset gradients */
  theme: ThemeColors | null | undefined
  onCommand: (id: ActionCommandId) => void
  onClose: () => void
}) {
  const { t } = useI18n()
  const { tab, folded } = useSyncExternalStore(watchView, () => view)
  const target = getActiveSubEditor() ?? editor
  const { state } = target
  const { selection } = state
  const shown = useMemo(() => textFxShown(target), [target, state]) // eslint-disable-line react-hooks/exhaustive-deps
  const pane = useFormatPane({ editor, home: target, inBody: target === editor, onCommand })
  const { typedRef, redraw, working, toDocument } = pane

  // the text being formatted stays marked while a field of the pane has the focus
  useEffect(() => {
    if (!working) return
    setInactiveSelectionShown(target, true)
    return () => setInactiveSelectionShown(target, false)
  }, [working, target])

  const change: Change = (label, next, held) => {
    typedRef.current = false
    const live = getActiveSubEditor() ?? editor
    // only the text the fields were drawn from
    if (live !== target || !live.state.selection.eq(selection)) return
    withStepName(`label:${label}`, () => changeTextFx(live, next))
    // at a caret the effect is for what is typed next: a press of a key there must be typed
    // (once the list the press was in has put the focus back on its button)
    if (live.state.selection.empty && !held) queueMicrotask(toDocument)
  }

  const at = `${selection.from}:${selection.to}:${redraw}`
  const fields = { shown, change, onEnter: toDocument }
  const bodies: Record<TextPaneSection, () => ReactNode> = {
    presets: () => <LookTiles {...fields} />,
    fill: () => <FillFields {...fields} theme={theme} />,
    outline: () => <OutlineFields {...fields} />,
    shadow: () => <ShadowFields {...fields} />,
    reflection: () => <ReflectionFields {...fields} />,
    glow: () => <GlowFields {...fields} theme={theme} />,
  }
  const fold = (id: TextPaneSection) => {
    const next = new Set(folded)
    if (!next.delete(id)) next.add(id)
    setView({ folded: next })
  }
  return (
    <FormatPaneFrame
      pane={pane}
      className="text-format-pane"
      title={t('ribbonFormatTextEffects')}
      tabs={[
        {
          id: 'fill',
          label: `${t('ribbonTfxTextFill')} · ${t('ribbonTfxTextOutline')}`,
          icon: 'paneTextFill',
        },
        { id: 'effects', label: t('ribbonTextEffects'), icon: 'paneTextEffects' },
      ]}
      shownTab={tab}
      onTab={(id: PaneTab) => setView({ tab: id })}
      disabled={!editable}
      onClose={onClose}
    >
      {TEXT_PANE_SECTIONS[tab].map((id) => (
        <PaneSection
          key={id}
          id={id}
          title={t(TITLES[id])}
          open={!folded.has(id)}
          onFold={() => fold(id)}
        >
          {/* other text, other fields: nothing half-typed goes along */}
          <div key={at}>{bodies[id]()}</div>
        </PaneSection>
      ))}
    </FormatPaneFrame>
  )
}

interface FieldsProps {
  shown: TextFxShown
  change: Change
  onEnter: () => void
}

function Radios({
  label,
  options,
}: {
  label: string
  options: ReadonlyArray<{ label: string; checked: boolean; onPick: () => void }>
}) {
  const name = useId()
  return (
    <div className="pfp-radios" role="radiogroup" aria-label={label}>
      {options.map((option) => (
        <label key={option.label}>
          <input type="radio" name={name} checked={option.checked} onChange={option.onPick} />
          {option.label}
        </label>
      ))}
    </div>
  )
}

function ColorRow({
  value,
  autoLabel,
  onPick,
}: {
  /** undefined where the selected text has several */
  value: string | null | undefined
  autoLabel?: string
  onPick: (hex: string | null) => void
}) {
  const { t } = useI18n()
  return (
    <Row label={t('ribbonPbColor')}>
      <span
        className={`pfp-color${autoLabel ? ' auto' : ''}${value === undefined ? ' mixed' : ''}`}
      >
        <ColorDropdown
          value={value ?? null}
          autoLabel={autoLabel}
          ariaLabel={t('ribbonPbColor')}
          onPick={onPick}
        />
      </span>
    </Row>
  )
}

/** A slider with its number beside it. A drag is one change, made when it is let go. */
function SliderRow({
  label,
  value,
  min = 0,
  max = 100,
  unit = '%',
  onCommit,
  onEnter,
}: {
  label: string
  /** null: the selected text has several, or none; the field is empty and the slider at its start */
  value: number | null
  min?: number
  max?: number
  /** a length keeps the fraction typed for it; percents and degrees are whole */
  unit?: ComponentProps<typeof UnitField>['unit']
  onCommit: (value: number) => void
  onEnter: () => void
}) {
  const [draft, setDraft] = useState<number | null>(null)
  const ref = useRef<HTMLInputElement>(null)
  const commitRef = useRef(onCommit)
  commitRef.current = onCommit
  useEffect(() => {
    const slider = ref.current
    const onChange = () => {
      setDraft(null)
      commitRef.current(Number(slider!.value))
    }
    // React's onChange is every move of the thumb; the DOM's is where it was let go
    slider?.addEventListener('change', onChange)
    return () => slider?.removeEventListener('change', onChange)
  }, [])
  return (
    <div className="pfp-row pfp-slider">
      <span className="pfp-label">{label}</span>
      <input
        ref={ref}
        type="range"
        min={min}
        max={max}
        value={draft ?? value ?? min}
        aria-label={label}
        style={rangeAt(draft ?? value ?? min, min, max)}
        onChange={(e) => setDraft(Number(e.target.value))}
      />
      <UnitField
        value={draft ?? (value === null ? null : Math.round(value * 100) / 100)}
        unit={unit}
        step={1}
        min={min}
        max={max}
        ariaLabel={label}
        onCommit={(next) => onCommit(unit === ' pt' ? next : Math.round(next))}
        onEnter={onEnter}
      />
    </div>
  )
}

interface Tile {
  id: string
  label: string
  /** document colours, not chrome: of the tile itself, or of the letter it shows an effect on */
  look: CSSProperties
}

interface TileGroup {
  title?: string
  columns: number
  tiles: readonly Tile[]
}

/** Word's galleries: a button with a picture of what it chooses, and the choices under it. */
function TileMenu({
  label,
  name = label,
  now,
  groups,
  letters,
  isOn,
  onPick,
}: {
  label: string
  /** its name for a screen reader, where the label alone is not enough */
  name?: string
  /** the picture on the button */
  now: ReactNode
  groups: readonly TileGroup[]
  /** the tiles show this effect on a letter */
  letters?: 'shadow' | 'reflection' | 'glow'
  isOn: (tile: Tile) => boolean
  onPick: (tile: Tile) => void
}) {
  const [open, setOpen] = useState(false)
  const wrap = useRef<HTMLSpanElement>(null)
  const trigger = useRef<HTMLButtonElement>(null)
  const close = () => {
    setOpen(false)
    trigger.current?.focus()
  }
  useDismissablePopover(open, () => setOpen(false), { inside: () => [wrap.current] })
  useEscapeLayer(open, close)
  return (
    <Row label={label}>
      <span
        ref={wrap}
        className={`pfp-dd pfp-tiles${letters ? ` letters ${letters}` : ''}`}
        onBlur={(e) => {
          if (e.relatedTarget && !wrap.current?.contains(e.relatedTarget)) setOpen(false)
        }}
      >
        <span className="gs-dd">
          <button
            ref={trigger}
            type="button"
            className="gs-dd-btn"
            aria-label={name}
            aria-haspopup="dialog"
            aria-expanded={open}
            // command-exempt: opens the gallery
            onClick={() => setOpen(!open)}
          >
            {now}
            <span className="gs-dd-caret" aria-hidden="true">
              <svg width="11" height="11" viewBox="0 0 24 24" fill="none">
                <path
                  d="M5.5 9.25 12 15.75l6.5-6.5"
                  stroke="currentColor"
                  strokeWidth="2.6"
                  strokeLinecap="round"
                  strokeLinejoin="round"
                />
              </svg>
            </span>
          </button>
          {open && (
            <div className="gs-dd-pop pfp-tile-pop" role="radiogroup" aria-label={name}>
              {groups.map((group, i) => (
                <Fragment key={i}>
                  {group.title && <div className="pfp-tile-title">{group.title}</div>}
                  <div
                    className="pfp-tile-grid"
                    style={{ gridTemplateColumns: `repeat(${group.columns}, max-content)` }}
                  >
                    {group.tiles.map((tile) => (
                      <button
                        key={tile.id}
                        type="button"
                        role="radio"
                        aria-checked={isOn(tile)}
                        aria-label={tile.label}
                        data-tip={tile.label}
                        data-tile={tile.id}
                        className="pfp-tile"
                        style={letters ? undefined : tile.look}
                        onClick={() => {
                          close()
                          onPick(tile)
                        }}
                      >
                        {letters && (
                          <span className="pfp-tile-letter" style={tile.look} aria-hidden="true">
                            A
                          </span>
                        )}
                      </button>
                    ))}
                  </div>
                </Fragment>
              ))}
            </div>
          )}
        </span>
      </span>
    </Row>
  )
}

/** the ready-made looks: a colour with the effects that go with it, put on together */
function LookTiles({ shown, change }: FieldsProps) {
  const { t } = useI18n()
  const at = textFxPresetOf(shown)
  return (
    <div className="pfp-row pfp-looks" role="radiogroup" aria-label={t('ribbonColPresets')}>
      {TEXT_FX_PRESETS.map(({ id, color, fx }, i) => (
        <button
          key={id}
          type="button"
          role="radio"
          aria-checked={id === at}
          aria-label={`${t('ribbonColPresets')} ${i + 1}`}
          data-preset={id}
          onClick={() => change('ribbonTextEffects', { ...fx, color })}
        >
          {/* a document colour, not chrome */}
          <span style={{ ...letterLook(fx), color: `#${color}` }}>A</span>
        </button>
      ))}
    </div>
  )
}

const gradientLook = (fill: GradientFill): CSSProperties => ({
  backgroundImage: textFillGradientCss(fill),
})

function FillFields({
  shown,
  change,
  onEnter,
  theme,
}: FieldsProps & { theme: ThemeColors | null | undefined }) {
  const { t } = useI18n()
  const { color, fill } = shown
  const gradient = fill?.kind === 'gradient' ? fill : null
  const solid = fill === null || fill?.kind === 'solid'
  const see = fill?.kind === 'solid' ? Math.round((1 - (fill.alpha ?? 1)) * 100) : 0
  const put = (next: TextFxChange, held?: boolean) => change('ribbonTfxTextFill', next, held)
  return (
    <>
      <Radios
        label={t('ribbonTfxTextFill')}
        options={[
          {
            label: t('ribbonPicNoFill'),
            checked: fill?.kind === 'none',
            onPick: () => put({ fill: { kind: 'none' } }),
          },
          { label: t('ribbonTfxSolidFill'), checked: solid, onPick: () => put({ fill: null }) },
          {
            label: t('ribbonTfxGradientFill'),
            checked: !!gradient,
            // Word starts a gradient fill as the light gradient of the first accent colour
            onPick: () => put({ fill: gradientPresetOf('light', accentHexOf(theme, 0)) }),
          },
        ]}
      />
      {solid && (
        <>
          <ColorRow
            value={color}
            autoLabel={t('ribbonAutomatic')}
            onPick={(hex) =>
              put(hex && see > 0 ? { color: hex, transparency: see } : { color: hex })
            }
          />
          <SliderRow
            label={fieldLabel(t('ribbonWatermarkTransparency'))}
            value={see}
            onCommit={(transparency) => put({ transparency }, true)}
            onEnter={onEnter}
          />
        </>
      )}
      {gradient && <GradientFields {...{ gradient, theme, put, onEnter }} />}
    </>
  )
}

function GradientFields({
  gradient,
  theme,
  put,
  onEnter,
}: {
  gradient: GradientFill
  theme: ThemeColors | null | undefined
  put: (change: TextFxChange, held?: boolean) => void
  onEnter: () => void
}) {
  const { t } = useI18n()
  const [stopAt, setStopAt] = useState(0)
  const index = Math.min(stopAt, gradient.stops.length - 1)
  const stop = gradient.stops[index]!
  const editStops = (edited: { fill: GradientFill; index: number }, held?: boolean) => {
    setStopAt(edited.index)
    if (!sameGradient(edited.fill, gradient)) put({ fill: edited.fill }, held)
  }
  const type = gradientTypeOf(gradient)
  const directions = gradientDirectionsOf(gradient)
  const presets = GRADIENT_PRESETS.flatMap((kind) =>
    Array.from({ length: GRADIENT_PRESET_ACCENTS }, (_, column) => ({
      id: `${kind}-${column + 1}`,
      label: t(PRESET_LABELS[kind], { n: column + 1 }),
      fill: gradientPresetOf(kind, accentHexOf(theme, column)),
    })),
  )
  const presetOf = (id: string) => presets.find((item) => item.id === id)!.fill
  const now = <span className="pfp-tile-now" style={gradientLook(gradient)} />
  return (
    <>
      <TileMenu
        label={t('ribbonTfxGradientPresets')}
        now={now}
        groups={[
          {
            columns: GRADIENT_PRESET_ACCENTS,
            tiles: presets.map(({ fill, ...tile }) => ({ ...tile, look: gradientLook(fill) })),
          },
        ]}
        isOn={(tile) => sameGradient(presetOf(tile.id), gradient)}
        onPick={(tile) => editStops({ fill: presetOf(tile.id), index: 0 })}
      />
      <Row label={t('ribbonSortType')}>
        <PaneDropdown
          wide
          value={type}
          options={GRADIENT_TYPES.map((value) => ({ value, label: t(TYPE_LABELS[value]) }))}
          ariaLabel={t('ribbonSortType')}
          onPick={(next) => editStops({ fill: withGradientType(gradient, next), index })}
        />
      </Row>
      {directions.length > 0 && (
        <TileMenu
          label={t('ribbonDocDirection')}
          now={now}
          groups={[
            {
              columns: 4,
              tiles: directions.map((id) => ({
                id,
                label: t(DIRECTION_LABELS[id]),
                look: gradientLook(withGradientDirection(gradient, id)),
              })),
            },
          ]}
          isOn={(tile) => tile.id === gradientDirectionOf(gradient)}
          onPick={(tile) =>
            editStops({
              fill: withGradientDirection(gradient, tile.id as GradientDirection),
              index,
            })
          }
        />
      )}
      {type === 'linear' && (
        <Row label={t('ribbonTfxGradientAngle')}>
          <UnitField
            value={gradient.angleDeg}
            unit="°"
            step={1}
            min={-3600}
            max={3600}
            ariaLabel={t('ribbonTfxGradientAngle')}
            onCommit={(deg) => editStops({ fill: withGradientAngle(gradient, deg), index }, true)}
            onEnter={onEnter}
          />
        </Row>
      )}
      <div className="pfp-row pfp-group-title">{t('ribbonTfxGradientStops')}</div>
      <div className="pfp-row pfp-stops">
        {/* document colours, not chrome */}
        <div
          className="pfp-stop-bar"
          role="radiogroup"
          aria-label={t('ribbonTfxGradientStops')}
          style={{
            backgroundImage: textFillGradientCss({
              kind: 'gradient',
              stops: gradient.stops,
              angleDeg: 0,
            }),
          }}
        >
          {gradient.stops.map((item, i) => (
            <button
              key={i}
              type="button"
              role="radio"
              aria-checked={i === index}
              aria-label={`${Math.round(item.pos * 100)}% #${item.color}`}
              className="pfp-stop"
              style={{ left: `${item.pos * 100}%`, background: `#${item.color}` }}
              // command-exempt: which stop the fields below are of
              onClick={() => setStopAt(i)}
            />
          ))}
        </div>
        <button
          type="button"
          className="gs-btn icon"
          data-stop="add"
          aria-label={t('ribbonTfxGradientAddStop')}
          data-tip={t('ribbonTfxGradientAddStop')}
          disabled={gradient.stops.length >= MAX_GRADIENT_STOPS}
          onClick={() => editStops(withAddedStop(gradient))}
        >
          +
        </button>
        <button
          type="button"
          className="gs-btn icon"
          data-stop="remove"
          aria-label={t('ribbonTfxGradientRemoveStop')}
          data-tip={t('ribbonTfxGradientRemoveStop')}
          disabled={gradient.stops.length <= MIN_GRADIENT_STOPS}
          onClick={() => editStops({ fill: withoutStop(gradient, index), index: 0 })}
        >
          −
        </button>
      </div>
      <ColorRow
        value={(stop.base ?? stop.color).toUpperCase()}
        onPick={(hex) => hex && editStops(withStop(gradient, index, { color: hex.toLowerCase() }))}
      />
      <SliderRow
        key={`pos-${index}`}
        label={t('ribbonPosition')}
        value={Math.round(stop.pos * 100)}
        onCommit={(pos) => editStops(withStop(gradient, index, { pos: pos / 100 }), true)}
        onEnter={onEnter}
      />
      <SliderRow
        key={`see-${index}`}
        label={fieldLabel(t('ribbonWatermarkTransparency'))}
        value={Math.round((1 - (stop.alpha ?? 1)) * 100)}
        onCommit={(transparency) => editStops(withStop(gradient, index, { transparency }), true)}
        onEnter={onEnter}
      />
      <SliderRow
        key={`light-${index}`}
        label={t('ribbonTfxBrightness')}
        value={Math.round(stop.brightness ?? 0)}
        min={-100}
        onCommit={(brightness) => editStops(withStop(gradient, index, { brightness }), true)}
        onEnter={onEnter}
      />
    </>
  )
}

function OutlineFields({ shown, change, onEnter }: FieldsProps) {
  const { t } = useI18n()
  const { outline } = shown
  const put = (next: TextFxShown['outline'], held?: boolean) =>
    change('ribbonTfxTextOutline', { outline: next }, held)
  return (
    <>
      <Radios
        label={t('ribbonTfxTextOutline')}
        options={[
          { label: t('ribbonTfxNoOutline'), checked: outline === null, onPick: () => put(null) },
          {
            label: t('ribbonTfxSolidLine'),
            checked: !!outline,
            onPick: () => put({ color: AUTO_BASE, widthPt: 0.75 }),
          },
        ]}
      />
      {outline && (
        <>
          <ColorRow
            value={outline.color.toUpperCase()}
            onPick={(color) => color && put({ ...outline, color })}
          />
          <SliderRow
            label={fieldLabel(t('ribbonWatermarkTransparency'))}
            value={percentClear(outline.alpha ?? 1)}
            onCommit={(clear) => {
              const { alpha: _was, ...line } = outline
              put(clear > 0 ? { ...line, alpha: (100 - clear) / 100 } : line, true)
            }}
            onEnter={onEnter}
          />
          <Row label={t('ribbonPbWidth')}>
            <UnitField
              value={outline.widthPt}
              unit=" pt"
              step={0.25}
              min={0.25}
              max={OUTLINE_PT_MAX}
              ariaLabel={t('ribbonPbWidth')}
              onCommit={(widthPt) => put({ ...outline, widthPt }, true)}
              onEnter={onEnter}
            />
          </Row>
        </>
      )}
    </>
  )
}

const same = (a: TextGlow, b: TextGlow): boolean =>
  a.color === b.color && a.radiusPt === b.radiusPt && a.alpha === b.alpha

/** how a tile's letter shows an effect */
const letterLook = (fx: Partial<TextFx>): CSSProperties =>
  declStyle(textFxDecls({ ...NO_FX, ...fx }))

const percentClear = (alpha: number | undefined): number | null =>
  alpha === undefined ? null : Math.round((1 - alpha) * 100)

function ShadowFields({ shown, change, onEnter }: FieldsProps) {
  const { t } = useI18n()
  const { shadow, parts } = shown
  const { color, alpha, blurPt, dirDeg, distPt } = parts.shadow
  const put = (part: Partial<TextShadow>, held = true) =>
    change('ribbonPbShadow', { parts: { shadow: part } }, held)
  const at = shadow === null ? NONE : shadow && shadowPresetOf(shadow)
  return (
    <>
      <TileMenu
        label={t('ribbonColPresets')}
        name={`${t('ribbonPbShadow')}: ${t('ribbonColPresets')}`}
        now={<span className="pfp-fx-icon shadow" />}
        letters="shadow"
        groups={[
          {
            title: t('ribbonTfxNoShadow'),
            columns: 3,
            tiles: [{ id: NONE, label: t('ribbonTfxNoShadow'), look: {} }],
          },
          {
            title: t('ribbonTfxShadowOuter'),
            columns: 3,
            tiles: SHADOW_PRESETS.map((item) => ({
              id: item.id,
              label: t(SHADOW_LABELS[item.id]),
              look: letterLook({ shadow: item.shadow }),
            })),
          },
        ]}
        isOn={(tile) => tile.id === at}
        onPick={(tile) => {
          const picked = SHADOW_PRESETS.find((item) => item.id === tile.id)?.shadow
          if (!picked) return change('ribbonPbShadow', { shadow: null })
          // a colour chosen before stays, and a scale of the last preset goes
          const { color: _black, ...numbers } = picked
          put({ shape: undefined, ...numbers }, false)
        }}
      />
      <ColorRow value={color?.toUpperCase()} onPick={(hex) => hex && put({ color: hex }, false)} />
      <SliderRow
        label={fieldLabel(t('ribbonWatermarkTransparency'))}
        value={percentClear(alpha)}
        onCommit={(clear) => put({ alpha: (100 - clear) / 100 })}
        onEnter={onEnter}
      />
      <SliderRow
        label={t('ribbonTfxBlur')}
        value={blurPt ?? null}
        unit=" pt"
        max={SHADOW_BLUR_PT_MAX}
        onCommit={(pt) => put({ blurPt: pt })}
        onEnter={onEnter}
      />
      <SliderRow
        label={t('ribbonTfxGradientAngle')}
        value={dirDeg ?? null}
        unit="°"
        max={359}
        onCommit={(deg) => put({ dirDeg: deg })}
        onEnter={onEnter}
      />
      <SliderRow
        label={t('ribbonTfxDistance')}
        value={distPt ?? null}
        unit=" pt"
        max={SHADOW_DISTANCE_PT_MAX}
        onCommit={(pt) => put({ distPt: pt })}
        onEnter={onEnter}
      />
    </>
  )
}

function ReflectionFields({ shown, change, onEnter }: FieldsProps) {
  const { t } = useI18n()
  const { reflection } = shown
  // Word's numbers for text without one: nothing of it to see
  const { startAlpha, endPos, distPt } =
    reflection === null ? { startAlpha: 0, endPos: 0, distPt: 0 } : shown.parts.reflection
  const put = (part: Partial<TextReflection>, held = true) =>
    change('ribbonTfxReflection', { parts: { reflection: part } }, held)
  const at = reflection === null ? NONE : reflection && reflectionPresetOf(reflection)
  return (
    <>
      <TileMenu
        label={t('ribbonColPresets')}
        name={`${t('ribbonTfxReflection')}: ${t('ribbonColPresets')}`}
        now={<span className="pfp-fx-icon reflection" />}
        letters="reflection"
        groups={[
          {
            title: t('ribbonTfxNoReflection'),
            columns: 3,
            tiles: [{ id: NONE, label: t('ribbonTfxNoReflection'), look: {} }],
          },
          {
            title: t('ribbonTfxReflectVariations'),
            columns: 3,
            tiles: REFLECTION_PRESETS.map((item) => ({
              id: item.id,
              label: `${t(REFLECTION_LABELS[item.kind])}: ${
                item.offsetPt
                  ? t('ribbonTfxReflectOffset', { n: item.offsetPt })
                  : t('ribbonTfxReflectTouching')
              }`,
              look: letterLook({ reflection: item.reflection }),
            })),
          },
        ]}
        isOn={(tile) => tile.id === at}
        onPick={(tile) =>
          change('ribbonTfxReflection', {
            reflection: REFLECTION_PRESETS.find((item) => item.id === tile.id)?.reflection ?? null,
          })
        }
      />
      <SliderRow
        label={fieldLabel(t('ribbonWatermarkTransparency'))}
        value={percentClear(startAlpha)}
        onCommit={(clear) => put({ startAlpha: (100 - clear) / 100 })}
        onEnter={onEnter}
      />
      <SliderRow
        label={t('ribbonGroupSize')}
        value={endPos === undefined ? null : Math.round(endPos * 100)}
        onCommit={(size) => put({ endPos: size / 100 })}
        onEnter={onEnter}
      />
      {/* no Blur, as Word has here: the page does not draw a reflection's blur */}
      <SliderRow
        label={t('ribbonTfxDistance')}
        value={distPt ?? null}
        unit=" pt"
        max={REFLECTION_DISTANCE_PT_MAX}
        onCommit={(pt) => put({ distPt: pt })}
        onEnter={onEnter}
      />
    </>
  )
}

function GlowFields({
  shown,
  change,
  onEnter,
  theme,
}: FieldsProps & { theme: ThemeColors | null | undefined }) {
  const { t } = useI18n()
  const { glow } = shown
  // Word's numbers for text without one
  const { color, radiusPt, alpha } =
    glow === null ? { ...fxStart(theme).glow, radiusPt: 0, alpha: 1 } : shown.parts.glow
  const put = (part: Partial<TextGlow>, held = true) =>
    change('ribbonTfxGlow', { parts: { glow: part }, theme }, held)
  const presets = glowPresetsOf(theme)
  const at = glow === null ? NONE : glow && presets.find((item) => same(item.glow, glow))?.id
  return (
    <>
      <TileMenu
        label={t('ribbonColPresets')}
        name={`${t('ribbonTfxGlow')}: ${t('ribbonColPresets')}`}
        now={<span className="pfp-fx-icon glow" />}
        letters="glow"
        groups={[
          {
            title: t('ribbonTfxNoGlow'),
            columns: 6,
            tiles: [{ id: NONE, label: t('ribbonTfxNoGlow'), look: {} }],
          },
          {
            title: t('ribbonTfxGlowVariations'),
            columns: 6,
            tiles: presets.map((item) => ({
              id: item.id,
              label: t('ribbonTfxGlowItem', { n: item.radiusPt, k: item.accent }),
              // the letter is small: so is its halo
              look: letterLook({ glow: { ...item.glow, radiusPt: item.radiusPt / 2 } }),
            })),
          },
        ]}
        isOn={(tile) => tile.id === at}
        onPick={(tile) =>
          change('ribbonTfxGlow', {
            glow: presets.find((item) => item.id === tile.id)?.glow ?? null,
          })
        }
      />
      <ColorRow value={color?.toUpperCase()} onPick={(hex) => hex && put({ color: hex }, false)} />
      <SliderRow
        label={t('ribbonGroupSize')}
        value={radiusPt ?? null}
        unit=" pt"
        max={GLOW_PT_MAX}
        onCommit={(pt) => put({ radiusPt: pt })}
        onEnter={onEnter}
      />
      <SliderRow
        label={fieldLabel(t('ribbonWatermarkTransparency'))}
        value={percentClear(alpha)}
        onCommit={(clear) => put({ alpha: (100 - clear) / 100 })}
        onEnter={onEnter}
      />
    </>
  )
}
