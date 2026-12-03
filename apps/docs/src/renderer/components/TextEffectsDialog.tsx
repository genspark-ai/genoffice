import { useState, type CSSProperties } from 'react'
import { DEFAULT_THEME_COLORS, type TextFill, type ThemeColors } from '@genoffice/docx-engine'
import {
  FX_COLORS,
  GLOW_SIZES_PT,
  GRADIENT_PRESETS,
  GRADIENT_PRESET_ACCENTS,
  GRADIENT_TYPES,
  OUTLINE_WIDTHS_PT,
  REFLECTION_PRESETS,
  SHADOW_PRESETS,
  TEXT_FX_PRESETS,
  glowOf,
  gradientDirectionOf,
  gradientDirectionsOf,
  gradientPresetOf,
  gradientTypeOf,
  sameGradient,
  sameTextFx,
  textFxDecls,
  withAddedStop,
  withGradientAngle,
  withGradientDirection,
  withGradientType,
  withStop,
  withoutStop,
  MAX_GRADIENT_STOPS,
  MIN_GRADIENT_STOPS,
  type GradientDirection,
  type GradientFill,
  type GradientPreset,
  type GradientType,
  type TextFx,
} from '../editor/text-fx'
import { declStyle, textFillGradientCss } from '../editor/text-effects'
import { useI18n, type StringKey } from '../i18n/locale'
import { useModalKeys } from './modal-keys'

const SHADOW_LABELS: Record<(typeof SHADOW_PRESETS)[number]['id'], StringKey> = {
  right: 'ribbonTfxShadowRight',
  below: 'ribbonTfxShadowBelow',
  left: 'ribbonTfxShadowLeft',
}

const REFLECTION_LABELS: Record<(typeof REFLECTION_PRESETS)[number]['id'], StringKey> = {
  tight: 'ribbonTfxReflectTight',
  half: 'ribbonTfxReflectHalf',
  full: 'ribbonTfxReflectFull',
}

const TYPE_LABELS: Record<GradientType, StringKey> = {
  linear: 'ribbonTfxGradientLinear',
  radial: 'ribbonTfxGradientRadial',
  rectangular: 'ribbonTfxGradientRectangular',
  path: 'ribbonTfxGradientPath',
}

const DIRECTION_LABELS: Record<GradientDirection, StringKey> = {
  downRight: 'ribbonTfxGradientDownRight',
  down: 'ribbonTfxGradientDown',
  downLeft: 'ribbonTfxGradientDownLeft',
  right: 'ribbonTfxGradientRight',
  left: 'ribbonTfxGradientLeft',
  upRight: 'ribbonTfxGradientUpRight',
  up: 'ribbonTfxGradientUp',
  upLeft: 'ribbonTfxGradientUpLeft',
  fromBottomRight: 'ribbonTfxGradientFromBottomRight',
  fromBottomLeft: 'ribbonTfxGradientFromBottomLeft',
  fromCenter: 'ribbonTfxGradientCenter',
  fromTopRight: 'ribbonTfxGradientFromTopRight',
  fromTopLeft: 'ribbonTfxGradientFromTopLeft',
}

const PRESET_LABELS: Record<GradientPreset, StringKey> = {
  light: 'ribbonTfxPresetLight',
  topSpotlight: 'ribbonTfxPresetTopSpotlight',
  medium: 'ribbonTfxPresetMedium',
  bottomSpotlight: 'ribbonTfxPresetBottomSpotlight',
  radial: 'ribbonTfxPresetRadial',
}

const ACCENT_SLOTS = ['accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6'] as const

const AUTO_BASE = '000000'

/** CSS declarations ("name:value") as a React style object */
export const styleOf = (decls: string[]): CSSProperties => declStyle(decls)

/** Word's Format > Text Effects: presets, a fill, an outline, a shadow, a reflection and a glow on the selected text */
export function TextEffectsDialog({
  fx,
  color,
  shown,
  theme,
  onApply,
  onClose,
}: {
  /** the effects the selected text has now */
  fx: TextFx
  /** the colour it is filled with now, hex without '#'; null for the automatic colour */
  color: string | null
  /** the fill it shows where that is more than a colour: a gradient, a transparent colour */
  shown: TextFill | null
  /** the colours of the document's theme: its accents are the columns of the preset gradients */
  theme?: ThemeColors | null
  /** `color` is the fill that was picked, alone or with a preset; `fill` a gradient put on (null: taken off) */
  onApply: (fx: TextFx, color?: string, fill?: TextFill | null) => void
  onClose: () => void
}) {
  const { t } = useI18n()
  const keys = useModalKeys(onClose)
  const [next, setNextFx] = useState<TextFx>(fx)
  const [fill, setFill] = useState(color)
  const opened = shown?.kind === 'gradient' ? shown : null
  const accentOf = (index: number) => {
    const slot = ACCENT_SLOTS[index]
    const hex = (theme?.[slot] ?? '').replace(/^#/, '').toUpperCase()
    return /^[0-9A-F]{6}$/.test(hex) ? hex : DEFAULT_THEME_COLORS[slot]!.toUpperCase()
  }
  const [gradientOn, setGradientOn] = useState(!!opened)
  // Word starts a gradient fill as the light gradient of the first accent colour
  const [gradientValue, setGradientValue] = useState<GradientFill>(
    () => opened ?? gradientPresetOf('light', accentOf(0)),
  )
  const custom: GradientFill | null = gradientOn ? gradientValue : null
  const gradient: TextFill | null = custom
  const [stopAt, setStopAt] = useState(0)
  const stop = custom?.stops[stopAt] ?? custom?.stops[0]
  const stopIndex = custom && stop ? custom.stops.indexOf(stop) : 0
  const editStops = (edit: (fill: GradientFill) => { fill: GradientFill; index: number }) => {
    if (!custom) return
    const edited = edit(custom)
    setPreset(null)
    setGradientValue(edited.fill)
    setStopAt(edited.index)
  }
  const editGradient = (edit: (fill: GradientFill) => GradientFill) =>
    editStops((fill) => ({ fill: edit(fill), index: stopIndex }))
  const percent = (value: string, min = 0) =>
    Math.max(min, Math.min(100, Math.round(Number(value)) || 0))
  const gradientType = custom ? gradientTypeOf(custom) : 'linear'
  const direction = custom ? gradientDirectionOf(custom) : null
  const gradientChanged = !sameGradient(gradient, opened)
  // Word's Text Fill > Transparency: how much of a solid fill lets the page through
  const openedTransparency =
    shown?.kind === 'solid' ? Math.round((1 - (shown.alpha ?? 1)) * 100) : 0
  const [transparency, setTransparency] = useState(openedTransparency)
  const seeThrough: TextFill | null =
    !gradient && transparency > 0
      ? { kind: 'solid', color: fill ?? AUTO_BASE, alpha: (100 - transparency) / 100 }
      : null
  const seeThroughChanged =
    !gradient &&
    (transparency !== openedTransparency || (transparency > 0 && (fill !== color || !!opened)))
  const [preset, setPreset] = useState<(typeof TEXT_FX_PRESETS)[number] | null>(null)
  const setNext = (value: TextFx) => {
    setPreset(null)
    setNextFx(value)
  }
  const picked = preset || fill !== color ? (fill ?? undefined) : undefined
  const outlineColor = next.outline?.color ?? '000000'
  const glowColor = next.glow?.color ?? '4472C4'
  const choice = (active: boolean, label: string, onClick: () => void, key?: string) => (
    <button
      key={key ?? label}
      type="button"
      role="radio"
      aria-checked={active}
      className={`text-fx-choice${active ? ' active' : ''}`}
      onClick={onClick}
    >
      {label}
    </button>
  )
  const swatches = (
    label: string,
    current: string | null,
    pick: (color: string) => void,
    colors: readonly string[] = FX_COLORS,
  ) => (
    <div className="text-fx-colors" role="radiogroup" aria-label={label}>
      {colors.map((color) => (
        <button
          key={color}
          type="button"
          role="radio"
          aria-checked={current === color}
          aria-label={`#${color}`}
          className={`text-fx-swatch${current === color ? ' active' : ''}`}
          // a document colour, not chrome
          style={{ background: `#${color}` }}
          onClick={() => pick(color)}
        />
      ))}
    </div>
  )
  return (
    <div
      className="modal-backdrop"
      ref={keys.ref}
      onKeyDown={keys.onKeyDown}
      onMouseDown={(e) => e.target === e.currentTarget && onClose()}
    >
      <form
        className="modal gs-form tco-dialog hlc-dialog text-fx-dialog"
        noValidate
        onSubmit={(e) => {
          e.preventDefault()
          onClose()
          if (picked || gradientChanged || seeThroughChanged || !sameTextFx(next, fx))
            onApply(
              next,
              // a see-through fill lies over a colour: the automatic colour becomes the one it was drawn in
              picked ?? (seeThrough && !fill ? AUTO_BASE : undefined),
              seeThroughChanged ? seeThrough : gradientChanged ? gradient : undefined,
            )
        }}
      >
        <h2>{t('ribbonTextEffects')}</h2>
        <fieldset className="text-fx-group" data-fx="presets">
          <legend>{t('ribbonColPresets')}</legend>
          <div className="text-fx-choices" role="radiogroup" aria-label={t('ribbonColPresets')}>
            {TEXT_FX_PRESETS.map((item, index) => (
              <button
                key={item.id}
                type="button"
                role="radio"
                data-preset={item.id}
                aria-checked={preset === item}
                aria-label={`${t('ribbonColPresets')} ${index + 1}`}
                className={`text-fx-preset${preset === item ? ' active' : ''}`}
                onClick={() => {
                  setNextFx(item.fx)
                  setFill(item.color)
                  setGradientOn(false)
                  setTransparency(0)
                  setPreset(item)
                }}
              >
                {/* a document colour, not chrome */}
                <span style={{ ...styleOf(textFxDecls(item.fx)), color: `#${item.color}` }}>A</span>
              </button>
            ))}
          </div>
        </fieldset>
        <fieldset className="text-fx-group" data-fx="fill">
          <legend>{t('ribbonTfxFill')}</legend>
          <div className="text-fx-choices" role="radiogroup" aria-label={t('ribbonTfxFill')}>
            {choice(!gradient, t('ribbonTfxSolidFill'), () => setGradientOn(false), 'solid')}
            {choice(
              !!gradient,
              t('ribbonTfxGradientFill'),
              () => {
                setPreset(null)
                setGradientOn(true)
              },
              'gradient',
            )}
          </div>
          {!gradient &&
            swatches(
              t('ribbonPbColor'),
              fill,
              (hex) => {
                setPreset(null)
                setFill(hex)
              },
              // a colour from the file that the palette does not hold is offered beside it
              color && !FX_COLORS.some((hex) => hex === color) ? [color, ...FX_COLORS] : FX_COLORS,
            )}
          {custom && stop && (
            <div className="text-fx-gradient">
              <div className="text-fx-row" data-row="presets">
                <span className="text-fx-label">{t('ribbonTfxGradientPresets')}</span>
                <div
                  className="text-fx-gradient-grid"
                  role="radiogroup"
                  aria-label={t('ribbonTfxGradientPresets')}
                >
                  {GRADIENT_PRESETS.flatMap((kind) =>
                    Array.from({ length: GRADIENT_PRESET_ACCENTS }, (_, column) => {
                      const made = gradientPresetOf(kind, accentOf(column))
                      const active = sameGradient(custom, made)
                      const label = t(PRESET_LABELS[kind], { n: column + 1 })
                      return (
                        <button
                          key={`${kind}-${column}`}
                          type="button"
                          role="radio"
                          aria-checked={active}
                          aria-label={label}
                          data-tip={label}
                          data-gradient-preset={`${kind}-${column + 1}`}
                          className={`text-fx-gradient-tile${active ? ' active' : ''}`}
                          // document colours, not chrome
                          style={{ backgroundImage: textFillGradientCss(made) }}
                          onClick={() => editStops(() => ({ fill: made, index: 0 }))}
                        />
                      )
                    }),
                  )}
                </div>
              </div>
              <label className="text-fx-label" data-row="type">
                {t('ribbonSortType')}
                <select
                  name="gradientType"
                  value={gradientType}
                  onChange={(e) =>
                    editGradient((fill) => withGradientType(fill, e.target.value as GradientType))
                  }
                >
                  {GRADIENT_TYPES.map((type) => (
                    <option key={type} value={type}>
                      {t(TYPE_LABELS[type])}
                    </option>
                  ))}
                </select>
              </label>
              <div className="text-fx-row" data-row="direction">
                <span className="text-fx-label">{t('ribbonDocDirection')}</span>
                <div
                  className="text-fx-gradient-grid"
                  role="radiogroup"
                  aria-label={t('ribbonDocDirection')}
                >
                  {gradientDirectionsOf(custom).map((id) => {
                    const turned = withGradientDirection(custom, id)
                    const label = t(DIRECTION_LABELS[id])
                    return (
                      <button
                        key={id}
                        type="button"
                        role="radio"
                        aria-checked={direction === id}
                        aria-label={label}
                        data-tip={label}
                        data-gradient-direction={id}
                        className={`text-fx-gradient-tile${direction === id ? ' active' : ''}`}
                        // document colours, not chrome
                        style={{ backgroundImage: textFillGradientCss(turned) }}
                        onClick={() => editGradient(() => turned)}
                      />
                    )
                  })}
                </div>
              </div>
              <label className="text-fx-label" data-row="angle">
                {t('ribbonTfxGradientAngle')}
                <input
                  type="number"
                  className="wm-pct"
                  name="gradientAngle"
                  min={0}
                  max={359.9}
                  step={0.1}
                  value={custom.angleDeg}
                  disabled={gradientType !== 'linear'}
                  onChange={(e) =>
                    editGradient((fill) => withGradientAngle(fill, Number(e.target.value)))
                  }
                />
                °
              </label>
              <div className="text-fx-row" data-row="stops">
                <span className="text-fx-label">{t('ribbonTfxGradientStops')}</span>
                <div
                  className="text-fx-colors"
                  role="radiogroup"
                  aria-label={t('ribbonTfxGradientStops')}
                >
                  {custom.stops.map((item, index) => (
                    <button
                      key={index}
                      type="button"
                      role="radio"
                      aria-checked={item === stop}
                      aria-label={`${Math.round(item.pos * 100)}% #${item.color}`}
                      className={`text-fx-stop${item === stop ? ' active' : ''}`}
                      // a document colour, not chrome
                      style={{ background: `#${item.color}` }}
                      onClick={() => setStopAt(index)}
                    />
                  ))}
                </div>
                <button
                  type="button"
                  className="text-fx-choice"
                  data-stop="add"
                  aria-label={t('ribbonTfxGradientAddStop')}
                  data-tip={t('ribbonTfxGradientAddStop')}
                  disabled={custom.stops.length >= MAX_GRADIENT_STOPS}
                  onClick={() => editStops(withAddedStop)}
                >
                  +
                </button>
                <button
                  type="button"
                  className="text-fx-choice"
                  data-stop="remove"
                  aria-label={t('ribbonTfxGradientRemoveStop')}
                  data-tip={t('ribbonTfxGradientRemoveStop')}
                  disabled={custom.stops.length <= MIN_GRADIENT_STOPS}
                  onClick={() =>
                    editStops((fill) => ({ fill: withoutStop(fill, stopIndex), index: 0 }))
                  }
                >
                  −
                </button>
              </div>
              <label className="text-fx-label" data-row="color">
                {t('ribbonPbColor')}
                <input
                  type="color"
                  name="stopColor"
                  value={`#${(stop.base ?? stop.color).toLowerCase()}`}
                  onChange={(e) =>
                    editStops((fill) =>
                      withStop(fill, stopIndex, { color: e.target.value.replace('#', '') }),
                    )
                  }
                />
              </label>
              <label className="text-fx-label" data-row="position">
                {t('ribbonPosition')}
                <input
                  type="number"
                  className="wm-pct"
                  name="stopPosition"
                  min={0}
                  max={100}
                  value={Math.round(stop.pos * 100)}
                  onChange={(e) =>
                    editStops((fill) =>
                      withStop(fill, stopIndex, { pos: percent(e.target.value) / 100 }),
                    )
                  }
                />
                %
              </label>
              <label className="text-fx-label" data-row="transparency">
                {t('ribbonWatermarkTransparency')}
                <input
                  type="number"
                  className="wm-pct"
                  name="stopTransparency"
                  min={0}
                  max={100}
                  value={Math.round((1 - (stop.alpha ?? 1)) * 100)}
                  onChange={(e) =>
                    editStops((fill) =>
                      withStop(fill, stopIndex, { transparency: percent(e.target.value) }),
                    )
                  }
                />
                %
              </label>
              <label className="text-fx-label" data-row="brightness">
                {t('ribbonTfxBrightness')}
                {/* the slider reaches the negative values a typed minus sign alone cannot start */}
                <input
                  type="range"
                  name="stopBrightnessSlider"
                  aria-label={t('ribbonTfxBrightness')}
                  min={-100}
                  max={100}
                  value={Math.round(stop.brightness ?? 0)}
                  onChange={(e) =>
                    editStops((fill) =>
                      withStop(fill, stopIndex, { brightness: percent(e.target.value, -100) }),
                    )
                  }
                />
                <input
                  type="number"
                  className="wm-pct"
                  name="stopBrightness"
                  min={-100}
                  max={100}
                  value={Math.round(stop.brightness ?? 0)}
                  onChange={(e) =>
                    editStops((fill) =>
                      withStop(fill, stopIndex, { brightness: percent(e.target.value, -100) }),
                    )
                  }
                />
                %
              </label>
            </div>
          )}
          {!gradient && (
            <div className="text-fx-choices text-fx-transparency">
              <span className="text-fx-label">{t('ribbonWatermarkTransparency')}</span>
              <input
                type="range"
                min={0}
                max={100}
                value={transparency}
                onChange={(e) => setTransparency(Number(e.target.value))}
                aria-label={t('ribbonWatermarkTransparency')}
              />
              <input
                type="number"
                className="wm-pct"
                name="fillTransparency"
                min={0}
                max={100}
                value={transparency}
                onChange={(e) =>
                  setTransparency(
                    Math.max(0, Math.min(100, Math.round(Number(e.target.value)) || 0)),
                  )
                }
                aria-label={t('ribbonWatermarkTransparency')}
              />
              <span className="text-fx-label">%</span>
            </div>
          )}
        </fieldset>
        <fieldset className="text-fx-group" data-fx="outline">
          <legend>{t('ribbonTfxOutline')}</legend>
          <div className="text-fx-choices" role="radiogroup" aria-label={t('ribbonPbWidth')}>
            {choice(!next.outline, t('ribbonNone'), () => setNext({ ...next, outline: null }))}
            {OUTLINE_WIDTHS_PT.map((widthPt) =>
              choice(next.outline?.widthPt === widthPt, `${widthPt} pt`, () =>
                setNext({ ...next, outline: { color: outlineColor, widthPt } }),
              ),
            )}
          </div>
          {next.outline &&
            swatches(t('ribbonPbColor'), outlineColor, (color) =>
              setNext({ ...next, outline: { ...next.outline!, color } }),
            )}
        </fieldset>
        <fieldset className="text-fx-group" data-fx="shadow">
          <legend>{t('ribbonPbShadow')}</legend>
          <div className="text-fx-choices" role="radiogroup" aria-label={t('ribbonPbShadow')}>
            {choice(!next.shadow, t('ribbonNone'), () => setNext({ ...next, shadow: null }))}
            {SHADOW_PRESETS.map((preset) =>
              choice(
                next.shadow?.dirDeg === preset.shadow.dirDeg,
                t(SHADOW_LABELS[preset.id]),
                () => setNext({ ...next, shadow: preset.shadow }),
                preset.id,
              ),
            )}
          </div>
        </fieldset>
        <fieldset className="text-fx-group" data-fx="reflection">
          <legend>{t('ribbonTfxReflection')}</legend>
          <div className="text-fx-choices" role="radiogroup" aria-label={t('ribbonTfxReflection')}>
            {choice(!next.reflection, t('ribbonNone'), () =>
              setNext({ ...next, reflection: null }),
            )}
            {REFLECTION_PRESETS.map((item) =>
              choice(
                next.reflection?.endPos === item.reflection.endPos,
                t(REFLECTION_LABELS[item.id]),
                () => setNext({ ...next, reflection: item.reflection }),
                item.id,
              ),
            )}
          </div>
        </fieldset>
        <fieldset className="text-fx-group" data-fx="glow">
          <legend>{t('ribbonTfxGlow')}</legend>
          <div className="text-fx-choices" role="radiogroup" aria-label={t('appFontSizeLabel')}>
            {choice(!next.glow, t('ribbonNone'), () => setNext({ ...next, glow: null }))}
            {GLOW_SIZES_PT.map((radiusPt) =>
              choice(next.glow?.radiusPt === radiusPt, `${radiusPt} pt`, () =>
                setNext({ ...next, glow: glowOf(glowColor, radiusPt) }),
              ),
            )}
          </div>
          {next.glow &&
            swatches(t('ribbonPbColor'), glowColor, (color) =>
              setNext({ ...next, glow: glowOf(color, next.glow!.radiusPt) }),
            )}
        </fieldset>
        <div className="text-fx-preview" aria-label={t('ribbonPbPreview')}>
          <span
            style={{
              ...(fill ? { color: `#${fill}` } : {}),
              ...styleOf(
                textFxDecls(
                  next,
                  gradient ??
                    seeThrough ??
                    (fill === color && shown?.kind === 'none' ? shown : null),
                ),
              ),
            }}
          >
            AaBbCc
          </span>
        </div>
        <div className="modal-actions">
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
