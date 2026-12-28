/**
 * The Picture Format tab's Adjust tools (Corrections, Color, Artistic Effects,
 * Transparency, Reset Picture) and Picture Styles group (style gallery,
 * Picture Border, Picture Effects). Every gallery item shows the selected
 * picture drawn with it, and previews on the picture while the pointer rests
 * on it.
 */
import { useEffect, useState, type ReactNode } from 'react'
import type { Editor } from '@tiptap/core'
import {
  applyPictureOps,
  ARTISTIC_EFFECTS,
  BEVEL_PRESETS,
  BRIGHT_CONTRAST_STEPS,
  CAMERA_PARALLEL,
  CAMERA_PERSPECTIVE,
  GLOW_SIZES,
  LINE_DASHES,
  LINE_WEIGHTS_PT,
  PERSPECTIVE_SHADOW_IDS,
  PICTURE_STYLE_PRESETS,
  RECOLOR_DARK_SLOTS,
  RECOLOR_LIGHT_SLOTS,
  SATURATION_STEPS,
  SHADOW_DIRECTIONS,
  SHARPEN_STEPS,
  SOFT_EDGE_SIZES,
  TEMPERATURE_STEPS,
  TRANSPARENCY_STEPS,
  pictureFormatState,
  type PictureFormatState,
  type PictureOp,
} from '@genoffice/docx-engine/picture-fx'
import { getActiveSubEditor } from '../editor/active-editor'
import { previewPictureFormat, selectedPicture } from '../editor/picture-format'
import { renderPictureThumb } from '../editor/picture-fx-view'
import { useI18n, type StringKey } from '../i18n/locale'
import { useRunCommand } from './ribbon-command'
import { RibbonColorPalette } from './ribbon-color-palette'
import {
  IconCaret,
  IconPicArtistic,
  IconPicBorder,
  IconPicColor,
  IconPicCorrections,
  IconPicEffects,
  IconPicFormatPane,
  IconPicReset,
  IconPicTransparency,
} from './icons'
import { BIG, toggleDropdown, type SetDropdown } from './ribbon-tabs'

type T = ReturnType<typeof useI18n>['t']

interface Item {
  key: string
  ops: PictureOp[]
  tip: string
  active?: boolean
}

const pct = (v: number) => Math.round(v * 100)

/** the editor that holds the selected picture (a header, footer or text box has its own) */
const pictureEditor = (editor: Editor): Editor => getActiveSubEditor() ?? editor

/** gallery thumbnails of the selected picture, one per item, drawn as they come */
function usePictureThumbs(editor: Editor, items: Item[], size: number) {
  const [thumbs, setThumbs] = useState<Record<string, { url: string; w: number; h: number }>>({})
  const target = pictureEditor(editor)
  const pic = selectedPicture(target)
  const node = pic?.node
  const signature = items.map((i) => i.key).join('|')
  useEffect(() => {
    if (!pic || !node) return
    let live = true
    setThumbs({})
    // one at a time: the first items show soon and the worker is not flooded
    void (async () => {
      for (const item of items) {
        if (!live) return
        try {
          const format = applyPictureOps(pic.format, item.ops)
          const r = await renderPictureThumb(pic.kind, node.attrs, format, size)
          if (!live) return
          setThumbs((prev) => ({ ...prev, [item.key]: { url: r.url, w: r.width, h: r.height } }))
        } catch {
          // the item keeps its blank cell
        }
      }
    })()
    return () => {
      live = false
    }
    // the picture node and the item list decide the thumbnails
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [node, signature, size])
  return thumbs
}

/** a grid of gallery items showing the selected picture */
function ThumbGrid({
  editor,
  items,
  cols,
  size = 64,
  pick,
}: {
  editor: Editor
  items: Item[]
  cols: number
  size?: number
  /** applies the item: runs the picture-format command */
  pick: (ops: PictureOp[]) => void
}) {
  const thumbs = usePictureThumbs(editor, items, size)
  return (
    <div
      className="pic-gallery-grid"
      style={{ gridTemplateColumns: `repeat(${cols}, ${size + 10}px)` }}
      role="listbox"
    >
      {items.map((item) => {
        const thumb = thumbs[item.key]
        return (
          <button
            key={item.key}
            type="button"
            role="option"
            aria-selected={!!item.active}
            className={`pic-gallery-item${item.active ? ' active' : ''}`}
            style={{ width: size + 10, height: size + 10 }}
            data-tip={item.tip}
            aria-label={item.tip}
            onMouseEnter={() => previewPictureFormat(pictureEditor(editor), item.ops)}
            onMouseLeave={() => previewPictureFormat(pictureEditor(editor), null)}
            onClick={() => pick(item.ops)}
          >
            {thumb ? (
              <img src={thumb.url} alt="" style={{ width: thumb.w, height: thumb.h }} />
            ) : (
              <span className="pic-gallery-pending" />
            )}
          </button>
        )
      })}
    </div>
  )
}

function Heading({ children }: { children: ReactNode }) {
  return <div className="pic-gallery-heading">{children}</div>
}

/** the link at the foot of a gallery that opens the Format Picture pane */
function PaneLink({ label, pickPane }: { label: string; pickPane: () => void }) {
  return (
    <button type="button" className="pic-gallery-link" onClick={() => pickPane()}>
      <IconPicFormatPane size={16} />
      <span>{label}</span>
    </button>
  )
}

/** a big ribbon button that opens one of this tab's galleries */
function GalleryButton({
  name,
  label,
  tip,
  icon,
  disabled,
  dropdown,
  setDropdown,
  onLeave,
  children,
}: {
  name: string
  label: string
  tip: string
  icon: ReactNode
  disabled: boolean
  dropdown: string | null
  setDropdown: SetDropdown
  /** the pointer left the gallery: the picture shows as it is again */
  onLeave: () => void
  children: ReactNode
}) {
  const open = dropdown === name
  return (
    <div className="rb-split-wrap">
      <button
        className={`rb-big${open ? ' active' : ''}`}
        disabled={disabled}
        data-tip={tip}
        aria-expanded={open}
        onClick={() => toggleDropdown(setDropdown, name)}
      >
        <span className="rb-big-icon">
          {icon}
          <IconCaret />
        </span>
        <span>{label}</span>
      </button>
      {open && (
        <div data-rb-panel="" className="pic-gallery-panel" onMouseLeave={onLeave}>
          {children}
        </div>
      )}
    </div>
  )
}

// ---------- gallery items ----------

const COLOR_SLOT_KEYS: Record<string, StringKey> = {
  tx2: 'ribbonPicText2',
  bg2: 'ribbonPicBackground2',
}

function slotName(t: T, slot: string): string {
  const accent = /^accent(\d)$/.exec(slot)
  return accent
    ? t('ribbonPicAccent', { n: accent[1]! })
    : t(COLOR_SLOT_KEYS[slot] ?? 'ribbonPicText2')
}

function correctionItems(t: T, st: PictureFormatState) {
  const sharpen: Item[] = SHARPEN_STEPS.map((v) => ({
    key: `s${v}`,
    ops: [{ op: 'sharpen', value: v }],
    tip:
      v < 0 ? t('ribbonPicSoftenValue', { n: pct(-v) }) : t('ribbonPicSharpenValue', { n: pct(v) }),
    active: Math.abs(st.sharpen - v) < 0.01,
  }))
  const bc: Item[] = []
  for (const c of BRIGHT_CONTRAST_STEPS)
    for (const b of BRIGHT_CONTRAST_STEPS)
      bc.push({
        key: `b${b}c${c}`,
        ops: [{ op: 'brightContrast', bright: b, contrast: c }],
        tip: t('ribbonPicBrightContrastValue', { b: pct(b), c: pct(c) }),
        active: Math.abs(st.bright - b) < 0.01 && Math.abs(st.contrast - c) < 0.01,
      })
  return { sharpen, bc }
}

function colorItems(t: T, st: PictureFormatState) {
  const saturation: Item[] = SATURATION_STEPS.map((v) => ({
    key: `sat${v}`,
    ops: [{ op: 'saturation', value: v }],
    tip: t('ribbonPicSaturationValue', { n: pct(v) }),
    active: Math.abs(st.saturation - v) < 0.01,
  }))
  const tone: Item[] = TEMPERATURE_STEPS.map((v) => ({
    key: `k${v}`,
    ops: [{ op: 'temperature', value: v }],
    tip: t('ribbonPicToneValue', { n: v }),
    active: Math.abs(st.temperature - v) < 1,
  }))
  const basic: [string, string][] = [
    ['none', t('ribbonPicNoRecolor')],
    ['grayscale', t('ribbonPicGrayscale')],
    ['sepia', t('ribbonPicSepia')],
    ['washout', t('ribbonPicWashout')],
    ['bw25', t('ribbonPicBlackWhite', { n: 25 })],
    ['bw50', t('ribbonPicBlackWhite', { n: 50 })],
    ['bw75', t('ribbonPicBlackWhite', { n: 75 })],
  ]
  const recolor: Item[] = [
    ...basic.map(([kind, tip]) => ({ kind, tip })),
    ...RECOLOR_DARK_SLOTS.map((slot) => ({
      kind: `dark:${slot}`,
      tip: t('ribbonPicDarkVariant', { color: slotName(t, slot) }),
    })),
    ...RECOLOR_LIGHT_SLOTS.map((slot) => ({
      kind: `light:${slot}`,
      tip: t('ribbonPicLightVariant', { color: slotName(t, slot) }),
    })),
  ].map(({ kind, tip }) => ({
    key: kind,
    ops: [{ op: 'recolor', kind }],
    tip,
    active: (st.recolor || 'none') === kind,
  }))
  return { saturation, tone, recolor }
}

const ARTISTIC_KEYS: Record<(typeof ARTISTIC_EFFECTS)[number], StringKey> = {
  artisticBlur: 'ribbonPicArtBlur',
  artisticCement: 'ribbonPicArtCement',
  artisticChalkSketch: 'ribbonPicArtChalkSketch',
  artisticCrisscrossEtching: 'ribbonPicArtCrisscrossEtching',
  artisticCutout: 'ribbonPicArtCutout',
  artisticFilmGrain: 'ribbonPicArtFilmGrain',
  artisticGlass: 'ribbonPicArtGlass',
  artisticGlowDiffused: 'ribbonPicArtGlowDiffused',
  artisticGlowEdges: 'ribbonPicArtGlowEdges',
  artisticLightScreen: 'ribbonPicArtLightScreen',
  artisticLineDrawing: 'ribbonPicArtLineDrawing',
  artisticMarker: 'ribbonPicArtMarker',
  artisticMosiaicBubbles: 'ribbonPicArtMosaicBubbles',
  artisticPaintStrokes: 'ribbonPicArtPaintStrokes',
  artisticPaintBrush: 'ribbonPicArtPaintBrush',
  artisticPastelsSmooth: 'ribbonPicArtPastelsSmooth',
  artisticPencilGrayscale: 'ribbonPicArtPencilGrayscale',
  artisticPencilSketch: 'ribbonPicArtPencilSketch',
  artisticPhotocopy: 'ribbonPicArtPhotocopy',
  artisticPlasticWrap: 'ribbonPicArtPlasticWrap',
  artisticTexturizer: 'ribbonPicArtTexturizer',
  artisticWatercolorSponge: 'ribbonPicArtWatercolorSponge',
}

function artisticItems(t: T, st: PictureFormatState): Item[] {
  return [
    { kind: 'none', tip: t('ribbonNone') },
    ...ARTISTIC_EFFECTS.map((kind) => ({ kind, tip: t(ARTISTIC_KEYS[kind]) })),
  ].map(({ kind, tip }) => ({
    key: kind,
    ops: [{ op: 'artistic', kind }],
    tip,
    active: st.artistic === kind,
  }))
}

function transparencyItems(t: T, st: PictureFormatState): Item[] {
  return TRANSPARENCY_STEPS.map((v) => ({
    key: `tr${v}`,
    ops: [{ op: 'transparency', value: v }],
    tip: t('ribbonPicTransparencyValue', { n: pct(v) }),
    active: Math.abs(st.transparency - v) < 0.01,
  }))
}

const STYLE_KEYS: Record<string, StringKey> = {
  simpleFrameWhite: 'ribbonPicStyleSimpleFrameWhite',
  beveledMatteWhite: 'ribbonPicStyleBeveledMatteWhite',
  metalFrame: 'ribbonPicStyleMetalFrame',
  dropShadowRectangle: 'ribbonPicStyleDropShadowRectangle',
  roundedDiagonalCornerWhite: 'ribbonPicStyleRoundedDiagonalCornerWhite',
  snipDiagonalCornerWhite: 'ribbonPicStyleSnipDiagonalCornerWhite',
  moderateFrameWhite: 'ribbonPicStyleModerateFrameWhite',
  rotatedWhite: 'ribbonPicStyleRotatedWhite',
  perspectiveShadowWhite: 'ribbonPicStylePerspectiveShadowWhite',
  relaxedPerspectiveWhite: 'ribbonPicStyleRelaxedPerspectiveWhite',
  softEdgeRectangle: 'ribbonPicStyleSoftEdgeRectangle',
  doubleFrameBlack: 'ribbonPicStyleDoubleFrameBlack',
  thickMatteBlack: 'ribbonPicStyleThickMatteBlack',
  simpleFrameBlack: 'ribbonPicStyleSimpleFrameBlack',
  bevelOvalBlack: 'ribbonPicStyleBevelOvalBlack',
  compoundFrameBlack: 'ribbonPicStyleCompoundFrameBlack',
  moderateFrameBlack: 'ribbonPicStyleModerateFrameBlack',
  centerShadowRectangle: 'ribbonPicStyleCenterShadowRectangle',
  roundedRectangle: 'ribbonPicStyleRoundedRectangle',
  reflectedRoundedRectangle: 'ribbonPicStyleReflectedRoundedRectangle',
  softEdgeOval: 'ribbonPicStyleSoftEdgeOval',
  reflectedBevelWhite: 'ribbonPicStyleReflectedBevelWhite',
  reflectedBevelBlack: 'ribbonPicStyleReflectedBevelBlack',
  metalRoundedRectangle: 'ribbonPicStyleMetalRoundedRectangle',
  metalOval: 'ribbonPicStyleMetalOval',
  bevelPerspective: 'ribbonPicStyleBevelPerspective',
  bevelPerspectiveLeftWhite: 'ribbonPicStyleBevelPerspectiveLeftWhite',
  bevelRectangle: 'ribbonPicStyleBevelRectangle',
}

function styleItems(t: T): Item[] {
  return PICTURE_STYLE_PRESETS.map((p, index) => ({
    key: p.id,
    ops: [{ op: 'style', index }],
    tip: STYLE_KEYS[p.id] ? t(STYLE_KEYS[p.id]!) : p.id,
  }))
}

const DIRECTION_KEYS: Record<string, StringKey> = {
  bottomRight: 'ribbonPicDirBottomRight',
  bottom: 'ribbonPicDirBottom',
  bottomLeft: 'ribbonPicDirBottomLeft',
  right: 'ribbonPicDirRight',
  center: 'ribbonPicDirCenter',
  left: 'ribbonPicDirLeft',
  topRight: 'ribbonPicDirTopRight',
  top: 'ribbonPicDirTop',
  topLeft: 'ribbonPicDirTopLeft',
  upperLeft: 'ribbonPicDirTopLeft',
  upperRight: 'ribbonPicDirTopRight',
  below: 'ribbonPicDirBottom',
  lowerLeft: 'ribbonPicDirBottomLeft',
  lowerRight: 'ribbonPicDirBottomRight',
}

const BEVEL_KEYS: Record<(typeof BEVEL_PRESETS)[number], StringKey> = {
  circle: 'ribbonPicBevelCircle',
  relaxedInset: 'ribbonPicBevelRelaxedInset',
  cross: 'ribbonPicBevelCross',
  coolSlant: 'ribbonPicBevelCoolSlant',
  angle: 'ribbonPicBevelAngle',
  softRound: 'ribbonPicBevelSoftRound',
  convex: 'ribbonPicBevelConvex',
  slope: 'ribbonPicBevelSlope',
  divot: 'ribbonPicBevelDivot',
  riblet: 'ribbonPicBevelRiblet',
  hardEdge: 'ribbonPicBevelHardEdge',
  artDeco: 'ribbonPicBevelArtDeco',
}

type EffectKind = 'preset' | 'shadow' | 'reflection' | 'glow' | 'softEdge' | 'bevel' | 'rotation'

const EFFECT_KINDS: [EffectKind, StringKey][] = [
  ['preset', 'ribbonPicPreset'],
  ['shadow', 'ribbonPbShadow'],
  ['reflection', 'ribbonTfxReflection'],
  ['glow', 'ribbonTfxGlow'],
  ['softEdge', 'ribbonPicSoftEdges'],
  ['bevel', 'ribbonShapeBevel'],
  ['rotation', 'ribbonPic3dRotation'],
]

/** the galleries of one Picture Effects kind: [heading, items, columns] */
function effectSections(t: T, kind: EffectKind): [string, Item[], number][] {
  const none = (op: PictureOp, tip: string): Item => ({ key: 'none', ops: [op], tip })
  switch (kind) {
    case 'preset':
      return [
        [
          t('ribbonPicPreset'),
          Array.from({ length: 12 }, (_, i) => ({
            key: `p${i}`,
            ops: [{ op: 'effectsPreset', index: i }],
            tip: i === 0 ? t('ribbonPicNoPreset') : t('ribbonPicPresetN', { n: i }),
          })),
          4,
        ],
      ]
    case 'shadow': {
      const dirs = (k: 'outer' | 'inner', label: StringKey): Item[] =>
        SHADOW_DIRECTIONS.map((d, i) => ({
          key: `${k}${i}`,
          ops: [{ op: 'shadow', kind: k, index: i }],
          tip: t(label, { dir: t(DIRECTION_KEYS[d.id]!) }),
        }))
      return [
        [t('ribbonPicNoShadow'), [none({ op: 'shadow', kind: 'none' }, t('ribbonPicNoShadow'))], 1],
        [t('ribbonPicOuter'), dirs('outer', 'ribbonPicOffsetDir'), 3],
        [t('ribbonPicInner'), dirs('inner', 'ribbonPicInsideDir'), 3],
        [
          t('ribbonStyleSetPerspective'),
          PERSPECTIVE_SHADOW_IDS.map((id, i) => ({
            key: `persp${i}`,
            ops: [{ op: 'shadow', kind: 'perspective', index: i }],
            tip: t('ribbonPicPerspectiveDir', { dir: t(DIRECTION_KEYS[id]!) }),
          })),
          3,
        ],
      ]
    }
    case 'reflection': {
      const sizes: StringKey[] = [
        'ribbonTfxReflectTight',
        'ribbonTfxReflectHalf',
        'ribbonTfxReflectFull',
      ]
      const gaps = [
        t('ribbonPicTouching'),
        t('ribbonPicPtOffset', { n: 4 }),
        t('ribbonPicPtOffset', { n: 8 }),
      ]
      return [
        [
          t('ribbonPicNoReflection'),
          [none({ op: 'reflection', index: null }, t('ribbonPicNoReflection'))],
          1,
        ],
        [
          t('ribbonPicReflectionVariations'),
          Array.from({ length: 9 }, (_, i) => ({
            key: `r${i}`,
            ops: [{ op: 'reflection', index: i }],
            tip: `${t(sizes[i % 3]!)}, ${gaps[Math.floor(i / 3)]}`,
          })),
          3,
        ],
      ]
    }
    case 'glow': {
      const slots = ['accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6']
      const items: Item[] = []
      GLOW_SIZES.forEach((size, s) =>
        slots.forEach((slot) =>
          items.push({
            key: `g${s}${slot}`,
            ops: [{ op: 'glow', index: s, slot }],
            tip: t('ribbonPicGlowItem', { n: Math.round(size / 12700), color: slotName(t, slot) }),
          }),
        ),
      )
      return [
        [t('ribbonPicNoGlow'), [none({ op: 'glow', index: null }, t('ribbonPicNoGlow'))], 1],
        [t('ribbonPicGlowVariations'), items, 6],
      ]
    }
    case 'softEdge':
      return [
        [
          t('ribbonPicSoftEdges'),
          [
            none({ op: 'softEdge', index: null }, t('ribbonPicNoSoftEdges')),
            ...SOFT_EDGE_SIZES.map((size, i) => ({
              key: `se${i}`,
              ops: [{ op: 'softEdge', index: i } as PictureOp],
              tip: t('ribbonPicPt', { n: size / 12700 }),
            })),
          ],
          4,
        ],
      ]
    case 'bevel':
      return [
        [t('ribbonPicNoBevel'), [none({ op: 'bevel', index: null }, t('ribbonPicNoBevel'))], 1],
        [
          t('ribbonShapeBevel'),
          BEVEL_PRESETS.map((prst, i) => ({
            key: prst,
            ops: [{ op: 'bevel', index: i }],
            tip: t(BEVEL_KEYS[prst]),
          })),
          4,
        ],
      ]
    case 'rotation':
      return [
        [
          t('ribbonPicNoRotation'),
          [none({ op: 'camera', preset: 'none' }, t('ribbonPicNoRotation'))],
          1,
        ],
        [
          t('ribbonPicParallel'),
          CAMERA_PARALLEL.map((preset, i) => ({
            key: preset,
            ops: [{ op: 'camera', preset }],
            tip: t('ribbonPicGalleryItem', { group: t('ribbonPicParallel'), n: i + 1 }),
          })),
          4,
        ],
        [
          t('ribbonStyleSetPerspective'),
          CAMERA_PERSPECTIVE.map((preset, i) => ({
            key: preset,
            ops: [{ op: 'camera', preset }],
            tip: t('ribbonPicGalleryItem', { group: t('ribbonStyleSetPerspective'), n: i + 1 }),
          })),
          4,
        ],
      ]
  }
}

const DASH_KEYS: Record<(typeof LINE_DASHES)[number], StringKey> = {
  solid: 'ribbonPicDashSolid',
  sysDot: 'ribbonPicDashRoundDot',
  sysDash: 'ribbonPicDashSquareDot',
  dash: 'ribbonPicDashDash',
  dashDot: 'ribbonPicDashDashDot',
  lgDash: 'ribbonPicDashLongDash',
  lgDashDot: 'ribbonPicDashLongDashDot',
  lgDashDotDot: 'ribbonPicDashLongDashDotDot',
}

/** a dash pattern drawn as a short line */
function DashSample({ dash, weight = 2 }: { dash: string; weight?: number }) {
  const pattern: Record<string, string> = {
    solid: '',
    sysDot: '2 2',
    sysDash: '6 2',
    dash: '8 6',
    dashDot: '8 6 2 6',
    lgDash: '16 6',
    lgDashDot: '16 6 2 6',
    lgDashDotDot: '16 6 2 6 2 6',
  }
  return (
    <svg width="64" height="8" aria-hidden className="pic-line-sample">
      <line
        x1="1"
        y1="4"
        x2="63"
        y2="4"
        stroke="currentColor"
        strokeWidth={weight}
        strokeDasharray={pattern[dash] ?? ''}
      />
    </svg>
  )
}

// ---------- the groups ----------

interface Props {
  editor: Editor
  canEdit: boolean
  dropdown: string | null
  setDropdown: SetDropdown
}

/** the picture as it is again, once no gallery item is under the pointer */
const endPreview = (editor: Editor) => () => previewPictureFormat(pictureEditor(editor), null)

/** Corrections, Color, Artistic Effects, Transparency and Reset Picture */
export function PictureAdjustTools({ editor, canEdit, dropdown, setDropdown }: Props) {
  const { t } = useI18n()
  const runCommand = useRunCommand()
  const pic = selectedPicture(pictureEditor(editor))
  const st = pictureFormatState(pic?.format)
  const disabled = !canEdit || !pic
  const close = () => {
    previewPictureFormat(pictureEditor(editor), null)
    setDropdown(() => null)
  }
  const pick = (ops: PictureOp[]) => {
    previewPictureFormat(pictureEditor(editor), null)
    runCommand('picture-format', JSON.stringify(ops))
    setDropdown(() => null)
  }
  const openPane = () => {
    close()
    runCommand('picture-format-pane', 'open')
  }
  const corrections = correctionItems(t, st)
  const colors = colorItems(t, st)
  const [moreColor, setMoreColor] = useState(false)
  const shared = { disabled, dropdown, setDropdown, onLeave: endPreview(editor) }
  return (
    <>
      <GalleryButton
        name="picCorrections"
        label={t('ribbonPicCorrections')}
        tip={t('ribbonPicCorrectionsTip')}
        icon={<IconPicCorrections size={BIG} />}
        {...shared}
      >
        <Heading>{t('ribbonPicSharpenSoften')}</Heading>
        <ThumbGrid editor={editor} items={corrections.sharpen} cols={5} pick={pick} />
        <Heading>{t('ribbonPicBrightnessContrast')}</Heading>
        <ThumbGrid editor={editor} items={corrections.bc} cols={5} pick={pick} />
        <PaneLink label={t('ribbonPicFormatPane')} pickPane={openPane} />
      </GalleryButton>
      <GalleryButton
        name="picColor"
        label={t('ribbonPicColor')}
        tip={t('ribbonPicColorTip')}
        icon={<IconPicColor size={BIG} />}
        {...shared}
      >
        <Heading>{t('ribbonPicSaturation')}</Heading>
        <ThumbGrid editor={editor} items={colors.saturation} cols={7} size={52} pick={pick} />
        <Heading>{t('ribbonPicTone')}</Heading>
        <ThumbGrid editor={editor} items={colors.tone} cols={7} size={52} pick={pick} />
        <Heading>{t('ribbonPicRecolor')}</Heading>
        <ThumbGrid editor={editor} items={colors.recolor} cols={7} size={52} pick={pick} />
        <button
          type="button"
          className="pic-gallery-link"
          // command-exempt: shows this gallery's own colour picker
          onClick={() => setMoreColor((v) => !v)}
        >
          <span className="pic-gallery-swatch" />
          <span>{t('ribbonPicMoreVariations')}</span>
        </button>
        {moreColor && (
          <RibbonColorPalette
            current={null}
            onPick={(hex) => pick([{ op: 'recolor', kind: hex ? `color:${hex}` : 'none' }])}
          />
        )}
        <button
          type="button"
          className="pic-gallery-link"
          data-tip={t('ribbonPicSetTransparentColorTip')}
          onClick={() => {
            close()
            // the screen's own eyedropper picks the colour
            const Dropper = (
              window as { EyeDropper?: new () => { open(): Promise<{ sRGBHex: string }> } }
            ).EyeDropper
            if (!Dropper) return
            void new Dropper()
              .open()
              .then((r) =>
                runCommand(
                  'picture-format',
                  JSON.stringify([{ op: 'transparentColor', color: r.sRGBHex.replace('#', '') }]),
                ),
              )
              .catch(() => {})
          }}
        >
          <IconPicTransparency size={16} />
          <span>{t('ribbonPicSetTransparentColor')}</span>
        </button>
        <PaneLink label={t('ribbonPicFormatPane')} pickPane={openPane} />
      </GalleryButton>
      <GalleryButton
        name="picArtistic"
        label={t('ribbonPicArtistic')}
        tip={t('ribbonPicArtisticTip')}
        icon={<IconPicArtistic size={BIG} />}
        {...shared}
      >
        <ThumbGrid editor={editor} items={artisticItems(t, st)} cols={5} pick={pick} />
        <PaneLink label={t('ribbonPicFormatPane')} pickPane={openPane} />
      </GalleryButton>
      <GalleryButton
        name="picTransparency"
        label={t('ribbonPicTransparency')}
        tip={t('ribbonPicTransparencyTip')}
        icon={<IconPicTransparency size={BIG} />}
        {...shared}
      >
        <ThumbGrid
          editor={editor}
          items={transparencyItems(t, st)}
          cols={7}
          size={52}
          pick={pick}
        />
        <PaneLink label={t('ribbonPicFormatPane')} pickPane={openPane} />
      </GalleryButton>
      <div className="rb-split-wrap">
        <button
          className={`rb-big${dropdown === 'picReset' ? ' active' : ''}`}
          disabled={disabled}
          data-tip={t('ribbonPicResetTip')}
          onClick={() => toggleDropdown(setDropdown, 'picReset')}
        >
          <span className="rb-big-icon">
            <IconPicReset size={BIG} />
            <IconCaret />
          </span>
          <span>{t('ribbonPicReset')}</span>
        </button>
        {dropdown === 'picReset' && (
          <div data-rb-panel="" className="layout-menu">
            <button onClick={() => pick([{ op: 'reset' }])}>
              <b>{t('ribbonPicReset')}</b>
            </button>
            <button
              onClick={() => {
                previewPictureFormat(pictureEditor(editor), null)
                setDropdown(() => null)
                runCommand('picture-reset-size', 'picture')
              }}
            >
              <b>{t('ribbonPicResetSize')}</b>
            </button>
          </div>
        )}
      </div>
    </>
  )
}

/** the Picture Styles group: style gallery, Picture Border and Picture Effects */
export function PictureStylesTools({ editor, canEdit, dropdown, setDropdown }: Props) {
  const { t } = useI18n()
  const runCommand = useRunCommand()
  const pic = selectedPicture(pictureEditor(editor))
  const disabled = !canEdit || !pic
  const [effect, setEffect] = useState<EffectKind>('shadow')
  const pick = (ops: PictureOp[], keepOpen = false) => {
    previewPictureFormat(pictureEditor(editor), null)
    runCommand('picture-format', JSON.stringify(ops))
    if (!keepOpen) setDropdown(() => null)
  }
  const openPane = () => {
    previewPictureFormat(pictureEditor(editor), null)
    setDropdown(() => null)
    runCommand('picture-format-pane', 'open')
  }
  const styles = styleItems(t)
  const shared = { disabled, dropdown, setDropdown, onLeave: endPreview(editor) }
  return (
    <>
      <div className="pic-style-strip">
        {pic && !disabled ? (
          <ThumbGrid editor={editor} items={styles.slice(0, 6)} cols={6} size={46} pick={pick} />
        ) : (
          <div className="pic-style-strip-empty" />
        )}
        <button
          className="pic-style-more"
          disabled={disabled}
          data-tip={t('ribbonGroupPictureStyles')}
          aria-label={t('ribbonGroupPictureStyles')}
          aria-expanded={dropdown === 'picStyles'}
          onClick={() => toggleDropdown(setDropdown, 'picStyles')}
        >
          <IconCaret />
        </button>
        {dropdown === 'picStyles' && (
          <div data-rb-panel="" className="pic-gallery-panel" onMouseLeave={endPreview(editor)}>
            <ThumbGrid editor={editor} items={styles} cols={7} pick={pick} />
          </div>
        )}
      </div>
      <GalleryButton
        name="picBorder"
        label={t('ribbonPicBorder')}
        tip={t('ribbonPicBorderTip')}
        icon={<IconPicBorder size={BIG} />}
        {...shared}
      >
        <div className="pic-border-menu">
          <RibbonColorPalette
            current={null}
            noneLabel={t('ribbonNoOutline')}
            onPick={(hex) => pick(hex ? [{ op: 'lineColor', color: hex }] : [{ op: 'lineNone' }])}
          />
          <Heading>{t('ribbonPicWeight')}</Heading>
          {LINE_WEIGHTS_PT.map((w) => (
            <button
              key={w}
              type="button"
              className="pic-line-item"
              onClick={() => pick([{ op: 'lineWeight', value: w }])}
            >
              <span className="pic-line-label">{t('ribbonPicPt', { n: w })}</span>
              <DashSample dash="solid" weight={Math.max(1, Math.min(6, w * 1.33))} />
            </button>
          ))}
          <Heading>{t('ribbonPicDashes')}</Heading>
          {LINE_DASHES.map((d) => (
            <button
              key={d}
              type="button"
              className="pic-line-item"
              onClick={() => pick([{ op: 'lineDash', value: d }])}
            >
              <span className="pic-line-label">{t(DASH_KEYS[d])}</span>
              <DashSample dash={d} />
            </button>
          ))}
          <PaneLink label={t('ribbonPicFormatPane')} pickPane={openPane} />
        </div>
      </GalleryButton>
      <GalleryButton
        name="picEffects"
        label={t('ribbonPicEffects')}
        tip={t('ribbonPicEffectsTip')}
        icon={<IconPicEffects size={BIG} />}
        {...shared}
      >
        <div className="pic-effects-menu">
          <div className="pic-effects-kinds" role="tablist">
            {EFFECT_KINDS.map(([kind, label]) => (
              <button
                key={kind}
                type="button"
                role="tab"
                aria-selected={effect === kind}
                className={effect === kind ? 'active' : ''}
                // command-exempt: shows that kind's gallery in this menu
                onClick={() => setEffect(kind)}
                onMouseEnter={() => setEffect(kind)}
              >
                {t(label)}
              </button>
            ))}
            <PaneLink label={t('ribbonPicFormatPane')} pickPane={openPane} />
          </div>
          <div className="pic-effects-gallery">
            {effectSections(t, effect).map(([heading, items, cols]) => (
              <div key={heading}>
                <Heading>{heading}</Heading>
                <ThumbGrid editor={editor} items={items} cols={cols} size={56} pick={pick} />
              </div>
            ))}
          </div>
        </div>
      </GalleryButton>
    </>
  )
}
