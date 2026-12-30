import React, { useEffect, useState, type CSSProperties, type ReactNode } from 'react'
import { Dropdown, fieldLabel } from '@genoffice/ui'
import { formatLength, parseLengthEmu } from '@genoffice/ui/measurement'

import type { PictureFormatPatch, PictureImageEffects } from '../../shared/ipc'
import {
  effectItemLabel,
  type EffectPaneSection,
  type EffectPick,
  type EffectSection,
} from '../effect-presets'
import { onMenuArrowKeys, RbSubmenu } from './RibbonSubmenu'
import { useI18n } from '../i18n/locale'
import { unitSuffixes, useMeasurementUnit } from '../measurement-unit'
import { renderImageEffects } from '../picture-effects'
import { mergeEffects, type CropCommand } from '../picture-format-actions'
import {
  ARTISTIC_PRESETS,
  ASPECT_RATIOS,
  CORRECTION_STEPS,
  correctionFilter,
  hueName,
  lockedSize,
  PICTURE_STYLES,
  QUALITY_CHOICES,
  RECOLOR_ACCENTS,
  RECOLOR_PRESETS,
  SATURATION_STEPS,
  signedPercent,
  TONE_STEPS,
  TRANSPARENCY_STEPS,
  type PictureStylePreset,
} from '../picture-presets'
import { recolorKey } from '../menu-marks'
import { EFFECT_TILES, EffectPreview } from './effect-previews'
import { MenuGlyph, Mg, ratioGlyph, rowGlyph, type RowGlyphName } from './menu-glyphs'
import { useModalDialog } from './modal-dialog'
import { ShapeGalleryContent } from './ShapeGalleryPopover'
import { Tile } from './tile-galleries'

/** a pick must not take the focus: the menu closes on it, nothing else moves */
const keepFocus = (e: React.MouseEvent) => e.preventDefault()

function Thumb({ url, style }: { url?: string; style?: CSSProperties }) {
  return (
    <span
      className="rb-pic-thumb"
      style={{ ...(url ? { backgroundImage: `url("${url}")` } : {}), ...style }}
    />
  )
}

export function CorrectionsMenu({
  url,
  current,
  onPick,
}: {
  url?: string
  current?: { bright: number; contrast: number }
  onPick: (lum: { bright: number; contrast: number }) => void
}) {
  const { t } = useI18n()
  return (
    <div className="rb-pic-menu">
      <div className="rb-drop-title">{t('ribbonPicBrightnessContrast')}</div>
      <div className="rb-pic-grid rb-pic-grid-5">
        {CORRECTION_STEPS.map((contrast) =>
          CORRECTION_STEPS.map((bright) => {
            const step = (v: number) => (v === 0 ? t('ribbonPicNormalStep') : signedPercent(v))
            const tip = t('ribbonPicBrightnessContrastTip', { b: step(bright), c: step(contrast) })
            const on = (current?.bright ?? 0) === bright && (current?.contrast ?? 0) === contrast
            return (
              <button
                key={`${bright}/${contrast}`}
                className={`rb-pic-cell${on ? ' active' : ''}`}
                data-tip={tip}
                aria-label={tip}
                onMouseDown={keepFocus}
                onClick={() => onPick({ bright, contrast })}
              >
                <Thumb url={url} style={{ filter: correctionFilter(bright, contrast) }} />
              </button>
            )
          }),
        )}
      </div>
    </div>
  )
}

type EffectChange = Parameters<typeof mergeEffects>[1]

/** What the Color and Artistic Effects galleries need of the picture they are opened on */
export interface PictureEffectHost {
  /** the image the effects are applied to, and the effects the picture has now */
  loadBase: () => Promise<{
    image: HTMLImageElement
    effects: PictureImageEffects | null
  } | null>
  onPick: (change: EffectChange) => void
  /** null ends the preview */
  onPreview: (change: EffectChange | null) => void
}

const THUMB_SIDE = 96

/** One miniature per cell, rendered by the same pixel code that renders the picture */
function useEffectThumbs(
  host: PictureEffectHost,
  cells: ReadonlyArray<{ key: string; change: EffectChange }>,
): { thumbs: Map<string, string>; current: PictureImageEffects | null } {
  const [state, setState] = useState<{
    thumbs: Map<string, string>
    current: PictureImageEffects | null
  }>({ thumbs: new Map(), current: null })
  useEffect(() => {
    let live = true
    void host.loadBase().then((base) => {
      if (!live || !base) return
      const small = renderImageEffects(base.image, {}, THUMB_SIDE)
      const thumbs = new Map<string, string>()
      for (const cell of cells)
        thumbs.set(
          cell.key,
          renderImageEffects(small, mergeEffects(base.effects, cell.change)).toDataURL(),
        )
      setState({ thumbs, current: base.effects })
    })
    return () => {
      live = false
      host.onPreview(null)
    }
    // the cells are fixed tables and the host's callbacks change identity every render
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [])
  return state
}

function EffectCell({
  label,
  thumb,
  active,
  change,
  host,
}: {
  label: string
  thumb?: string
  active: boolean
  change: EffectChange
  host: PictureEffectHost
}) {
  return (
    <button
      className={`rb-pic-cell${active ? ' active' : ''}`}
      data-tip={label}
      aria-label={label}
      aria-pressed={active}
      onMouseDown={keepFocus}
      onMouseEnter={() => host.onPreview(change)}
      onMouseLeave={() => host.onPreview(null)}
      onClick={() => host.onPick(change)}
    >
      <Thumb url={thumb} />
    </button>
  )
}

const SATURATION_CELLS = SATURATION_STEPS.map((saturation) => ({
  key: `sat${saturation}`,
  change: { saturation },
}))
const TONE_CELLS = TONE_STEPS.map((colorTemp) => ({
  key: `tone${colorTemp}`,
  change: { colorTemp },
}))

export function ColorMenu({
  url,
  look,
  host,
  single,
  onRecolor,
  onMoreVariations,
  onSetTransparent,
  onOptions,
}: {
  url?: string
  /** the picture's pixel adjustments: which Recolor cell it is on */
  look: Parameters<typeof recolorKey>[0]
  host: PictureEffectHost
  /** one picture on the slide itself: what Set Transparent Color needs */
  single: boolean
  onRecolor: (recolor: PictureFormatPatch['recolor']) => void
  /** a colour of the user's own for the Dark variation */
  onMoreVariations: (hex: string) => void
  onSetTransparent: () => void
  onOptions: () => void
}) {
  const { t } = useI18n()
  const { thumbs, current } = useEffectThumbs(host, [...SATURATION_CELLS, ...TONE_CELLS])
  // the deck theme's colours by scheme name (dk2, lt2, accent1…): they name the two-tone rows
  const [theme, setTheme] = useState<Record<string, string> | null>(null)
  useEffect(() => {
    let live = true
    void window.slidesApi.getThemeColors().then((r) => live && setTheme(r?.colors ?? null))
    return () => {
      live = false
    }
  }, [])
  const accentHex = (accent: number, kind: 'dark' | 'light') =>
    theme?.[accent ? `accent${accent}` : kind === 'dark' ? 'dk2' : 'lt2']
  const recolored = recolorKey(look, accentHex)
  const accentLabel = (accent: number, kind: 'dark' | 'light') => {
    const hex = accentHex(accent, kind)
    const plain =
      accent === 0
        ? t(kind === 'dark' ? 'ribbonPicText2Dark' : 'ribbonPicBg2Light')
        : t(kind === 'dark' ? 'ribbonPicAccentDark' : 'ribbonPicAccentLight', { n: String(accent) })
    return hex ? t('ribbonPicHueNamed', { color: t(hueName(hex)), name: plain }) : plain
  }
  return (
    <div className="rb-pic-menu rb-pic-color">
      <div className="rb-drop-title">{t('ribbonPicSaturation')}</div>
      <div className="rb-pic-grid rb-pic-grid-7">
        {SATURATION_CELLS.map((cell) => (
          <EffectCell
            key={cell.key}
            label={t('ribbonPicSaturationTip', {
              n: String(Math.round(cell.change.saturation * 100)),
            })}
            thumb={thumbs.get(cell.key)}
            active={(current?.saturation ?? 1) === cell.change.saturation}
            change={cell.change}
            host={host}
          />
        ))}
      </div>
      <div className="rb-drop-title">{t('ribbonPicTone')}</div>
      <div className="rb-pic-grid rb-pic-grid-7">
        {TONE_CELLS.map((cell) => (
          <EffectCell
            key={cell.key}
            label={t('ribbonPicToneTip', { n: String(cell.change.colorTemp) })}
            thumb={thumbs.get(cell.key)}
            active={(current?.colorTemp ?? 6500) === cell.change.colorTemp}
            change={cell.change}
            host={host}
          />
        ))}
      </div>
      <div className="rb-drop-title">{t('ribbonPicRecolor')}</div>
      <div className="rb-pic-grid rb-pic-grid-7">
        {RECOLOR_PRESETS.map((p) => {
          const label = t(p.label, {
            n: p.recolor?.kind === 'blackWhite' ? String(p.recolor.thresh * 100) : '',
          })
          return (
            <button
              key={p.key}
              className={`rb-pic-cell${recolored === p.key ? ' active' : ''}`}
              data-tip={label}
              aria-label={label}
              aria-pressed={recolored === p.key}
              onMouseDown={keepFocus}
              onClick={() => onRecolor(p.recolor)}
            >
              <Thumb url={url} style={{ filter: p.filter }} />
            </button>
          )
        })}
        {(['dark', 'light'] as const).flatMap((kind) =>
          RECOLOR_ACCENTS.map((accent) => {
            const label = accentLabel(accent, kind)
            const hex = accentHex(accent, kind)
            return (
              <button
                key={`${kind}${accent}`}
                className={`rb-pic-cell rb-pic-duotone${recolored === `${kind}${accent}` ? ' active' : ''}`}
                data-tip={label}
                aria-label={label}
                aria-pressed={recolored === `${kind}${accent}`}
                onMouseDown={keepFocus}
                onClick={() => onRecolor({ kind, accent })}
              >
                <Thumb
                  url={url}
                  style={{ filter: 'grayscale(1)', ...(hex ? { backgroundColor: hex } : {}) }}
                />
                {/* the theme colour over the grey picture stands for the two-tone result */}
                {hex && (
                  <span
                    className={`rb-pic-tint rb-pic-tint-${kind}`}
                    style={{ backgroundColor: hex }}
                  />
                )}
              </button>
            )
          }),
        )}
      </div>
      <div className="rb-menu-sep" />
      <div className="rb-menu rb-pic-menu-items">
        <label className="rb-menu-input">
          <Mg name="moreColors" />
          {t('ribbonPicMoreVariations')}
          <input
            type="color"
            aria-label={t('ribbonPicMoreVariations')}
            defaultValue="#4472C4"
            onChange={(e) => onMoreVariations(e.target.value)}
          />
        </label>
        <button disabled={!single} onMouseDown={keepFocus} onClick={onSetTransparent}>
          <Mg name="transparentColor" />
          {t('ribbonPicSetTransparent')}
        </button>
        <button onMouseDown={keepFocus} onClick={onOptions}>
          <Mg name="options" />
          {t('ribbonPicColorOptions')}
        </button>
      </div>
    </div>
  )
}

const ARTISTIC_CELLS = ARTISTIC_PRESETS.map((p) => ({
  key: p.name ?? 'none',
  label: p.label,
  change: { artistic: p.name ? { name: p.name } : null } as EffectChange,
}))

export function ArtisticEffectsMenu({
  host,
  onOptions,
}: {
  host: PictureEffectHost
  onOptions: () => void
}) {
  const { t } = useI18n()
  const { thumbs, current } = useEffectThumbs(host, ARTISTIC_CELLS)
  return (
    <div className="rb-pic-menu rb-pic-artistic">
      <div className="rb-pic-grid rb-pic-grid-5">
        {ARTISTIC_CELLS.map((cell) => (
          <EffectCell
            key={cell.key}
            label={t(cell.label)}
            thumb={thumbs.get(cell.key)}
            active={(current?.artistic?.name ?? 'none') === cell.key}
            change={cell.change}
            host={host}
          />
        ))}
      </div>
      <div className="rb-menu-sep" />
      <div className="rb-menu rb-pic-menu-items">
        <button onMouseDown={keepFocus} onClick={onOptions}>
          <Mg name="options" />
          {t('ribbonPicArtisticOptions')}
        </button>
      </div>
    </div>
  )
}

export function TransparencyMenu({
  url,
  current,
  onPick,
  onOptions,
}: {
  url?: string
  /** 0..1 opacity */
  current?: number
  onPick: (opacity: number) => void
  onOptions: () => void
}) {
  const { t } = useI18n()
  const now = Math.round((1 - (current ?? 1)) * 100)
  return (
    <div className="rb-pic-menu rb-pic-transparency">
      <div className="rb-pic-grid rb-pic-grid-7">
        {TRANSPARENCY_STEPS.map((pct) => {
          const label = t('ribbonPicTransparencyTip', { n: String(pct) })
          return (
            <button
              key={pct}
              className={`rb-pic-cell rb-pic-checker${now === pct ? ' active' : ''}`}
              data-tip={label}
              aria-label={label}
              aria-pressed={now === pct}
              onMouseDown={keepFocus}
              onClick={() => onPick(1 - pct / 100)}
            >
              <Thumb url={url} style={{ opacity: 1 - pct / 100 }} />
            </button>
          )
        })}
      </div>
      <div className="rb-menu-sep" />
      <div className="rb-menu rb-pic-menu-items">
        <button onMouseDown={keepFocus} onClick={onOptions}>
          <Mg name="options" />
          {t('ribbonPicTransparencyOptions')}
        </button>
      </div>
    </div>
  )
}

const CROP_GLYPH = {
  crop: 'crop',
  auto: 'cropAuto',
  fill: 'cropFill',
  fit: 'cropFit',
  reset: 'cropReset',
} as const

/** Crop ▾ in PowerPoint's order, with its two submenus */
export function CropMenu({
  cropping,
  cropped,
  single,
  croppable,
  onCommand,
}: {
  cropping: boolean
  cropped: boolean
  /** one picture on the slide itself: what the crop handles need */
  single: boolean
  /** pictures on the slide itself, one or more: what every other item but Crop to Shape needs */
  croppable: boolean
  onCommand: (cmd: CropCommand) => void
}) {
  const { t } = useI18n()
  const row = (kind: 'crop' | 'auto' | 'fill' | 'fit' | 'reset', label: string, off = false) => (
    <button
      className={kind === 'crop' && cropping ? 'active' : ''}
      disabled={!(kind === 'crop' ? single : croppable) || off}
      onMouseDown={keepFocus}
      onClick={() => onCommand({ kind })}
    >
      <Mg name={CROP_GLYPH[kind]} />
      {label}
    </button>
  )
  return (
    <div className="rb-menu rb-pic-crop" data-rb-menu="" onKeyDown={onMenuArrowKeys}>
      {row('crop', t('ribbonCrop'))}
      {row('auto', t('ribbonCropAuto'))}
      <RbSubmenu
        label={t('ribbonCropToShape')}
        glyph={rowGlyph('cropToShape')}
        panelClass="rb-pic-crop-shapes"
      >
        <ShapeGalleryContent
          ribbon
          sharedOrder
          onPick={(prst) => onCommand({ kind: 'shape', prst })}
        />
      </RbSubmenu>
      <RbSubmenu
        label={t('ribbonCropAspect')}
        glyph={rowGlyph('cropAspect')}
        disabled={!croppable}
        panelClass="rb-pic-ratios"
      >
        {ASPECT_RATIOS.map((group) => (
          <React.Fragment key={group.title}>
            <div className="rb-drop-title">{t(group.title)}</div>
            {group.ratios.map(([w, h]) => (
              <button
                key={`${w}:${h}`}
                onMouseDown={keepFocus}
                onClick={() => onCommand({ kind: 'aspect', w, h })}
              >
                <MenuGlyph glyph={ratioGlyph(w, h)} />
                {`${w}:${h}`}
              </button>
            ))}
          </React.Fragment>
        ))}
      </RbSubmenu>
      <div className="rb-menu-sep" />
      {row('fill', t('ribbonCropFill'))}
      {row('fit', t('ribbonCropFit'))}
      <div className="rb-menu-sep" />
      {row('reset', t('ribbonCropReset'), !cropped)}
    </div>
  )
}

/** Change Picture ▾: the two sources that are files on this machine */
export function ChangePictureMenu({ onPick }: { onPick: (from: 'file' | 'clipboard') => void }) {
  const { t } = useI18n()
  const [hasImage, setHasImage] = useState(false)
  useEffect(() => {
    let live = true
    void window.slidesApi.clipboardContents().then((c) => live && setHasImage(c.image))
    return () => {
      live = false
    }
  }, [])
  return (
    <div className="rb-menu">
      <button onMouseDown={keepFocus} onClick={() => onPick('file')}>
        <Mg name="pictureFile" />
        {t('ribbonPicChangeFile')}
      </button>
      <button disabled={!hasImage} onMouseDown={keepFocus} onClick={() => onPick('clipboard')}>
        <Mg name="pictureClipboard" />
        {t('ribbonPicChangeClipboard')}
      </button>
    </div>
  )
}

/** Picture Quality ▾ */
export function PictureQualityMenu({ onCompress }: { onCompress: () => void }) {
  const { t } = useI18n()
  return (
    <div className="rb-menu">
      <button onMouseDown={keepFocus} onClick={onCompress}>
        <Mg name="pictureCompress" />
        {t('ribbonPicCompressMenu')}
      </button>
    </div>
  )
}

/** PowerPoint's dialog opens on the choices it was last closed with, until the app quits */
let lastCompressChoice = { quality: 0, deleteCropped: true, selectedOnly: false }

export function CompressPicturesDialog({
  hasSelection,
  onApply,
  onClose,
}: {
  hasSelection: boolean
  onApply: (choice: {
    ppi: number | null
    deleteCropped: boolean
    selectedOnly: boolean
    original?: true
  }) => void
  onClose: () => void
}) {
  const { t } = useI18n()
  const [quality, setQuality] = useState(lastCompressChoice.quality)
  const [deleteCropped, setDeleteCropped] = useState(lastCompressChoice.deleteCropped)
  const [selectedOnly, setSelectedOnly] = useState(hasSelection && lastCompressChoice.selectedOnly)
  const { titleId, dialogProps } = useModalDialog(onClose)
  const qualityLabel = fieldLabel(t('ribbonPicCompressQuality'))
  const optionsLabel = t('ribbonPicCompressOptions')
  const scopeLabel = fieldLabel(t('ribbonPicCompressApplyTo'))
  const apply = () => {
    const { ppi, original } = QUALITY_CHOICES[quality]!
    lastCompressChoice = {
      quality,
      deleteCropped,
      // with nothing selected the choice could not be made: the last one stands
      selectedOnly: hasSelection ? selectedOnly : lastCompressChoice.selectedOnly,
    }
    onApply({ ppi, deleteCropped, selectedOnly, ...(original ? { original } : {}) })
  }
  return (
    <div className="modal-backdrop">
      <div className="modal dlg file-dlg rb-pic-compress" {...dialogProps}>
        <h2 id={titleId}>{t('ribbonPicCompressTitle')}</h2>
        <p className="modal-note">{t('ribbonPicCompressIntro')}</p>
        <div
          className="dlg-body"
          onKeyDown={(e) => {
            if (e.key !== 'Enter' || !(e.target instanceof HTMLInputElement)) return
            e.preventDefault()
            apply()
          }}
        >
          <div className="dlg-panel">
            <section className="dlg-group" role="group" aria-label={optionsLabel}>
              <h3>{optionsLabel}</h3>
              <div className="dlg-grid">
                <label className="dlg-field">
                  <span className="dlg-label">{qualityLabel}</span>
                  <Dropdown
                    value={String(quality)}
                    ariaLabel={qualityLabel}
                    options={QUALITY_CHOICES.map((q, i) => ({
                      value: String(i),
                      label: t(q.label),
                    }))}
                    onPick={(v) => setQuality(Number(v))}
                  />
                </label>
                <label className="dlg-check compress-under">
                  <input
                    type="checkbox"
                    checked={deleteCropped}
                    onChange={(e) => setDeleteCropped(e.target.checked)}
                  />
                  {t('ribbonPicCompressDeleteCropped')}
                </label>
                <div className="dlg-field">
                  <span className="dlg-label">{scopeLabel}</span>
                  <div className="dlg-check-list" role="radiogroup" aria-label={scopeLabel}>
                    <label className="dlg-check">
                      <input
                        type="radio"
                        name="rb-pic-compress-scope"
                        checked={!selectedOnly}
                        onChange={() => setSelectedOnly(false)}
                      />
                      {t('ribbonPicCompressAll')}
                    </label>
                    <label className="dlg-check">
                      <input
                        type="radio"
                        name="rb-pic-compress-scope"
                        checked={selectedOnly}
                        disabled={!hasSelection}
                        onChange={() => setSelectedOnly(true)}
                      />
                      {t('ribbonPicCompressSelected')}
                    </label>
                  </div>
                </div>
              </div>
            </section>
          </div>
        </div>
        <div className="modal-actions">
          <button onClick={onClose}>{t('ribbonCancel')}</button>
          <button className="primary" onClick={apply}>
            {t('ribbonOk')}
          </button>
        </div>
      </div>
    </div>
  )
}

/** a miniature of the style: frame shape, outline and a hint of its effects */
function styleThumb(style: PictureStylePreset['style']): CSSProperties {
  const o = style.outline
  const radius =
    style.prst === 'ellipse'
      ? '50%'
      : style.prst === 'roundRect'
        ? '5px'
        : style.prst === 'round2DiagRect'
          ? '7px 0'
          : undefined
  return {
    ...(radius ? { borderRadius: radius } : {}),
    ...(style.prst === 'snip2DiagRect'
      ? { clipPath: 'polygon(0 0, 78% 0, 100% 22%, 100% 100%, 22% 100%, 0 78%)' }
      : {}),
    ...(o
      ? {
          border: `${o.w > 100000 ? 4 : 2}px ${o.cmpd ? 'double' : 'solid'} ${o.color}`,
          ...(o.cmpd ? { borderWidth: 4 } : {}),
        }
      : {}),
    ...(style.shadow ? { boxShadow: '1px 2px 4px var(--rb-pic-thumb-shadow)' } : {}),
    ...(style.softEdge
      ? { maskImage: 'radial-gradient(closest-side, #000 55%, transparent 100%)' }
      : {}),
  }
}

export function PictureStylesMenu({
  url,
  current,
  onPick,
}: {
  url?: string
  /** key of the style the picture has */
  current: string | null
  onPick: (style: PictureStylePreset['style']) => void
}) {
  const { t } = useI18n()
  return (
    <div className="rb-pic-menu">
      <div className="rb-pic-grid rb-pic-grid-4 rb-pic-styles">
        {PICTURE_STYLES.map((p) => (
          <button
            key={p.key}
            className={`rb-pic-cell${current === p.key ? ' active' : ''}`}
            data-tip={t(p.label)}
            aria-label={t(p.label)}
            aria-pressed={current === p.key}
            onMouseDown={keepFocus}
            onClick={() => onPick(p.style)}
          >
            <Thumb url={url} style={styleThumb(p.style)} />
          </button>
        ))}
      </div>
    </div>
  )
}

export const EFFECT_GLYPH: Record<EffectSection['id'], RowGlyphName> = {
  preset: 'fxPreset',
  shadow: 'fxShadow',
  reflection: 'fxReflection',
  glow: 'fxGlow',
  softEdges: 'fxSoftEdges',
  bevel: 'fxBevel',
  rotation: 'fxRotation',
  transform: 'fxTransform',
}

/** Shape, Picture or Text Effects: PowerPoint's categories, each opening its gallery beside it. */
export function EffectsMenu({
  sections,
  onPick,
  onOptions,
}: {
  sections: EffectSection[]
  onPick: (effects: EffectPick) => void
  onOptions?: (pane: EffectPaneSection) => void
}) {
  const { t } = useI18n()
  return (
    <div className="rb-menu rb-pic-effects" data-rb-menu="" onKeyDown={onMenuArrowKeys}>
      {sections.map((s) => {
        const tiles = EFFECT_TILES[s.id]
        return (
          <React.Fragment key={s.id}>
            <RbSubmenu
              label={t(s.title)}
              glyph={rowGlyph(EFFECT_GLYPH[s.id])}
              panelClass="rb-fx-items"
            >
              {s.groups.map((g, i) => (
                <div key={i}>
                  {g.title && <div className="rb-drop-title">{t(g.title)}</div>}
                  {tiles ? (
                    <div className={`rb-tiles ${tiles.grid}`}>
                      {g.items.map((item) => (
                        <Tile
                          key={item.key}
                          name={effectItemLabel(item, t)}
                          onMouseDown={keepFocus}
                          onClick={() => onPick(item.effects)}
                        >
                          <EffectPreview
                            effects={item.effects}
                            side={tiles.side}
                            scale={tiles.scale}
                          />
                        </Tile>
                      ))}
                    </div>
                  ) : (
                    <div
                      className={g.cols ? 'rb-pic-effects-grid' : undefined}
                      style={
                        g.cols
                          ? { gridTemplateColumns: `repeat(${g.cols}, max-content)` }
                          : undefined
                      }
                    >
                      {g.items.map((item) => (
                        <button
                          key={item.key}
                          onMouseDown={keepFocus}
                          onClick={() => onPick(item.effects)}
                        >
                          {effectItemLabel(item, t)}
                        </button>
                      ))}
                    </div>
                  )}
                </div>
              ))}
              {s.options && onOptions && (
                <>
                  <div className="rb-menu-sep" />
                  <button onMouseDown={keepFocus} onClick={() => onOptions(s.options!.pane)}>
                    {t(s.options.label)}
                  </button>
                </>
              )}
            </RbSubmenu>
            {s.id === 'preset' && <div className="rb-menu-sep" />}
          </React.Fragment>
        )
      })}
    </div>
  )
}

/** Height / Width in the app-wide unit, with Lock Aspect Ratio */
export function PictureSizeFields({
  box,
  scale,
  disabled,
  aspectLocked,
  onAspectLock,
  onCommit,
}: {
  /** the object's own Lock aspect ratio; ticking writes it */
  aspectLocked: boolean
  onAspectLock?: (locked: boolean) => void
  /** view px */
  box: { w: number; h: number } | null
  /** view px per slide px */
  scale: number
  disabled: boolean
  onCommit: (size: { w: number; h: number }) => void
}) {
  const { t } = useI18n()
  const unit = useMeasurementUnit()
  const suffixes = unitSuffixes(t)
  const [lock, setLock] = useState(aspectLocked)
  useEffect(() => setLock(aspectLocked), [aspectLocked])
  const [draft, setDraft] = useState<{ side: 'w' | 'h'; text: string } | null>(null)
  useEffect(() => setDraft(null), [box?.w, box?.h])
  const shown = (side: 'w' | 'h') =>
    draft?.side === side
      ? draft.text
      : box
        ? formatLength((box[side] / scale) * 15, unit, suffixes[unit])
        : ''
  const commit = (side: 'w' | 'h') => {
    const text = draft?.side === side ? draft.text : null
    setDraft(null)
    if (text === null || !box) return
    const emu = parseLengthEmu(text, unit, suffixes)
    if (emu === null || emu <= 0) return
    onCommit(lockedSize(box, { [side]: (emu / 9525) * scale }, lock))
  }
  const field = (side: 'w' | 'h', label: string): ReactNode => (
    <label className="rb-pic-size">
      <span>{label}</span>
      <input
        className="rb-input-sm"
        aria-label={label}
        disabled={disabled || !box}
        value={shown(side)}
        onChange={(e) => setDraft({ side, text: e.target.value })}
        onBlur={() => commit(side)}
        onKeyDown={(e) => {
          if (e.key === 'Enter') commit(side)
          else if (e.key === 'Escape') setDraft(null)
        }}
      />
    </label>
  )
  return (
    <div className="rb-col rb-pic-size-col">
      {field('h', t('paneSizeHeight'))}
      {field('w', t('paneSizeWidth'))}
      <label className="rb-pic-size rb-pic-lock">
        <input
          type="checkbox"
          checked={lock}
          disabled={disabled || !box}
          onChange={(e) => {
            setLock(e.target.checked)
            onAspectLock?.(e.target.checked)
          }}
        />
        <span>{t('paneSizeLockRatio')}</span>
      </label>
    </div>
  )
}

export function AltTextDialog({
  initial,
  onSave,
  onClose,
}: {
  initial: string
  onSave: (text: string) => void
  onClose: () => void
}) {
  const { t } = useI18n()
  const [text, setText] = useState(initial)
  const { titleId, dialogProps } = useModalDialog(onClose)
  return (
    <div className="modal-backdrop">
      <div className="modal dlg file-dlg rb-pic-alt" {...dialogProps}>
        <h2 id={titleId}>{t('ribbonPicAltText')}</h2>
        <p className="modal-note">{t('ribbonPicAltTextHint')}</p>
        <div className="dlg-body">
          <textarea
            className="dlg-input"
            autoFocus
            rows={5}
            value={text}
            aria-label={t('ribbonPicAltText')}
            onChange={(e) => setText(e.target.value)}
          />
        </div>
        <div className="modal-actions">
          <button onClick={onClose}>{t('ribbonCancel')}</button>
          <button className="primary" onClick={() => onSave(text)}>
            {t('ribbonOk')}
          </button>
        </div>
      </div>
    </div>
  )
}
