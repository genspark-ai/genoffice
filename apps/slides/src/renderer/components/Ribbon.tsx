/**
 * Ribbon: tab bar + grouped buttons. Same mechanism as the apps/docs Ribbon
 * (local state switches tabs, .ribbon-body dispatches); content is trimmed to slide capabilities,
 * unimplemented items are grayed placeholders.
 */
import {
  accentColors,
  pictureEffectSections,
  shapeEffectSections,
  textEffectSections,
  type EffectPaneSection,
} from '../effect-presets'
import { confirmAiRewrite as confirmAiRewriteOnce } from '../ai-rewrite-ack'
import React, {
  useCallback,
  useContext,
  useEffect,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
  type ReactNode,
} from 'react'
import type {
  GradientFillSpec,
  PictureFormatPatch,
  SchemeFillSpec,
  TransitionKind,
} from '../../shared/ipc'
import type { ChartStyleInfo } from '@genoffice/pptx-render'
import {
  useDismissablePopover,
  useEscapeLayer,
  useRibbonCollapse,
  RibbonAiButton,
  RibbonEdgeScroll,
  ColorPicker,
  ColorPickerThemeContext,
  Dropdown,
  THEME_COLORS,
  THEME_COLOR_SHADES,
  STANDARD_COLORS,
  type ThemeColorPick,
  type ThemePaletteCell,
} from '@genoffice/ui'
import {
  createRecentColorSession,
  getRecentColors,
  type RecentColorSession,
} from '../recent-colors'
import { ICON_COLORS, isChartexKind } from '../insert-presets'
import { THEME_PRESETS, type SlideThemePreset } from '../themes'
import { sameColors, schemeKey, variantsFor } from '../theme-variants'
import { VariantSwatch } from './VariantSwatch'
import { restoreEditSelection } from '../TextEditOverlay'
import { armColorInput, toPickerHex } from '../color-input'
import { nextPreset, prevPreset } from '../zoom-steps'
import {
  animGalleryFor,
  MOTION_PATH_CUSTOM,
  MOTION_PATH_GALLERY,
  animGalleryStrip,
  motionPathFamilyEntry,
  type AnimGalleryClass,
  type AnimGalleryEntry,
  type MotionPathFamilyEntry,
} from '../anim-gallery'
import { animClassOf } from '../animation-play'
import { transitionSoundLabel } from '../transition-sounds'
import { TABLE_SHADING_COLORS } from './table-shading-colors'
import { useI18n, type StringKey } from '../i18n/locale'
import { RibbonDrawTab, type PenPanel } from './DrawTab'
import { IconRedo, IconSave, IconUndo, IconAiTranslate } from './icons'
import { WordGlyph } from '@genoffice/ui/word-glyph'
import {
  GALLERY_SMALL_GLYPHS,
  TRANSITION_GLYPHS,
  animEffectGlyph,
  motionPathGlyph,
} from './slides-gallery-glyphs'
import { RibbonNarrateTab } from './RibbonNarrateTab'
import { Fl, Og, Sg, GLYPH_ROW, FL_SMALL, type SlidesGlyphName } from './ribbon-glyphs'
import { TableSizeField } from './TableSizeField'
import { MenuCheck } from './menu-check'
import { QuickLayoutPreview } from './quick-layout-preview'
import { ShapeStyleTiles } from './tile-galleries'
import {
  LinePreview,
  MenuGlyph,
  Mg,
  animOptionGlyph,
  transitionVariantGlyph,
  type RowGlyphName,
} from './menu-glyphs'
import { currentThemeId } from '../menu-marks'
import {
  GRADIENT_DIR_ORDER,
  OUTLINE_DASH_ORDER,
  SLIDE_SIZE_ORDER,
  TEXTURE_ORDER,
  type FillTexture,
  type OutlineDash,
} from '../menu-orders'
// brand-supplied Review AI icon art (44px = 22px @2x), color baked in
import texPaper from '../assets/textures/paper.png'
import texCanvas from '../assets/textures/canvas.png'
import texWood from '../assets/textures/wood.png'
import texMarble from '../assets/textures/marble.png'
import texGranite from '../assets/textures/granite.png'
import texDenim from '../assets/textures/denim.png'
import texCork from '../assets/textures/cork.png'
import texParchment from '../assets/textures/parchment.png'
import { ChartTypeDialog, isSurfaceKind, readsColumnsByPosition } from './ChartTypeDialog'
import {
  quickLayoutActive,
  quickLayoutFamily,
  quickLayoutOp,
  quickLayoutsFor,
} from '../chart-quick-layouts'
import {
  BIG,
  STACK_ICON,
  Group,
  RbCaret,
  RIBBON_SHAPE_STYLES,
  closeSiblingPanels,
  type Props,
  type InsertDropKey,
  type RibbonPanelKey,
  type RibbonTabCtx,
} from './ribbon-shared'
import { TextDirectionMenu } from './ribbon-shared'
export type { FormatCmd, SlidesViewMode } from './ribbon-shared'
import type { FormatCmd } from './ribbon-shared'
import {
  TRANSITION_CATEGORY_LABEL,
  TRANSITION_GALLERY,
  TRANSITION_KINDS,
  TRANSITION_LABEL,
  TRANSITION_VARIANT_LABEL,
  transitionDurationMs,
  transitionVariantsOf,
} from '../transition-options'
import { animGalleryKindOf, animOptionGroups } from '../anim-effect-options'
import { RibbonAiCard, RibbonHomeTab } from './RibbonHomeTab'
import { ArrangeRows } from './ArrangeMenu'
import { onMenuArrowKeys } from './RibbonSubmenu'
import { CELL_MARGIN_PRESETS } from '../table-actions'
import {
  ALIGN_ROWS,
  ALIGN_TARGET_ROWS,
  ARRANGE_ROWS,
  REORDER_ROWS,
  ROTATE_ENTRIES,
  type ArrangeEntry,
} from '../commands/arrange-menu'
import {
  CorrectionsMenu,
  ArtisticEffectsMenu,
  ChangePictureMenu,
  PictureQualityMenu,
  ColorMenu,
  CropMenu,
  EffectsMenu,
  PictureSizeFields,
  PictureStylesMenu,
  TransparencyMenu,
} from './RibbonPictureMenus'
import { RibbonInsertTab } from './RibbonInsertTab'
import { GalleryFrame } from './GalleryFrame'
import { RibbonSmartArtTab } from './RibbonSmartArtTab'
import { ShapeGalleryContent } from './ShapeGalleryPopover'
import {
  autoContextTabForElement,
  contextTabForElement,
  contextTabsForElement,
  type ContextTab,
} from './context-tabs'
import { MODEL3D_VIEWS } from '../model3d/views'
import { installRibbonFit } from './ribbon-fit'
import {
  defaultNewSlideSize,
  isPortrait,
  matchSlideSizePreset,
  presetSize,
  saveDefaultNewSlideSize,
} from '../slide-size'
import { NO_ROTATION } from '@genoffice/pptx-engine/model3d'

const IS_MAC = navigator.platform.toLowerCase().includes('mac')
/** shell tab mode: the tab strip above owns traffic lights / caption buttons */
const IN_TAB = new URLSearchParams(window.location.search).get('mode') === 'tab'

type MainTab =
  | 'file'
  | 'home'
  | 'insert'
  | 'draw'
  | 'design'
  | 'transitions'
  | 'animations'
  | 'slideShow'
  | 'record'
  | 'narrate'
  | 'review'
  | 'view'

// Mac has no "File" tab (file operations go through the native menu), Windows does
const TABS: readonly MainTab[] = IS_MAC
  ? [
      'home',
      'insert',
      'draw',
      'design',
      'transitions',
      'animations',
      'slideShow',
      'record',
      'narrate',
      'review',
      'view',
    ]
  : [
      'file',
      'home',
      'insert',
      'draw',
      'design',
      'transitions',
      'animations',
      'slideShow',
      'record',
      'narrate',
      'review',
      'view',
    ]

const TAB_LABEL: Record<MainTab | ContextTab, StringKey> = {
  file: 'ribbonTabFile',
  home: 'ribbonTabHome',
  insert: 'ribbonTabInsert',
  draw: 'ribbonTabDraw',
  design: 'ribbonTabDesign',
  transitions: 'ribbonTabTransitions',
  animations: 'ribbonTabAnimations',
  slideShow: 'ribbonTabSlideShow',
  record: 'ribbonRecord',
  narrate: 'narrTab',
  review: 'ribbonTabReview',
  view: 'ribbonTabView',
  tableDesign: 'ribbonTabTableDesign',
  tableLayout: 'ribbonTabTableLayout',
  chartDesign: 'ribbonTabChartDesign',
  pictureFormat: 'ribbonTabPictureFormat',
  model3dFormat: 'ribbonTabModel3d',
  smartArtDesign: 'ribbonTabSmartArtDesign',
  shapeFormat: 'ribbonTabShapeFormat',
}

// display names only — tp.name stays as written into theme*.xml
const THEME_NAME: Record<string, StringKey> = {
  office: 'ribbonThemeOffice',
  ember: 'ribbonThemeEmber',
  indigo: 'ribbonThemeIndigo',
  forest: 'ribbonThemeForest',
  cream: 'ribbonThemeCream',
  rose: 'ribbonThemeRose',
  graphite: 'ribbonThemeGraphite',
  midnight: 'ribbonThemeMidnight',
}
const themeDisplayName = (tp: SlideThemePreset, t: (key: StringKey) => string): string =>
  THEME_NAME[tp.id] ? t(THEME_NAME[tp.id]) : tp.name

/** Translation target languages (for AI proofread/translate presets) */
export const TRANSLATE_TARGETS: StringKey[] = [
  'ribbonLangEnglish',
  'ribbonLangSimplifiedChinese',
  'ribbonLangJapanese',
  'ribbonLangKorean',
  'ribbonLangFrench',
  'ribbonLangGerman',
  'ribbonLangSpanish',
  'ribbonLangThai',
  'ribbonLangIndonesian',
  'ribbonLangRussian',
  'ribbonLangArabic',
  'ribbonLangPortuguese',
  'ribbonLangItalian',
  'ribbonLangPolish',
  'ribbonLangCzech',
  'ribbonLangDutch',
  'ribbonLangMalay',
  'ribbonLangHebrew',
  'ribbonLangHindi',
  'ribbonLangTraditionalChinese',
  'ribbonLangVietnamese',
]

/** One-time "AI rewrites the whole document" acknowledgement */

/** 3D Model ▸ Views: the glyph of each view (the face turned to the camera) */
const MODEL3D_VIEW_GLYPH: Partial<Record<StringKey, SlidesGlyphName>> = {
  ribbonModel3dFront: 'model3dFront',
  ribbonModel3dBack: 'model3dBack',
  ribbonModel3dLeft: 'model3dLeft',
  ribbonModel3dRight: 'model3dRight',
  ribbonModel3dTop: 'model3dTop',
  ribbonModel3dBottom: 'model3dBottom',
  ribbonModel3dAboveFrontLeft: 'model3dAboveFrontLeft',
}

/** Transitions shown on the ribbon itself; the rest are in the gallery's drop-down. */
const TRANS_STRIP = 14
/** Theme cards the Design ▸ Themes frame shows on a wide band (the ⌄ opens them all) */
const THEME_STRIP = 10
/** each animation gallery on a wide band */
const ANIM_CARDS = 8

const SLIDE_SIZE_ROWS = {
  '4:3': { label: 'ribbonSlideSize43', glyph: 'size43' },
  '16:9': { label: 'ribbonSlideSize169', glyph: 'size169' },
  A4: { label: 'ribbonSlideSizeA4', glyph: 'sizeA4' },
  A3: { label: 'ribbonSlideSizeA3', glyph: 'sizeA3' },
} as const satisfies Record<
  (typeof SLIDE_SIZE_ORDER)[number],
  { label: StringKey; glyph: RowGlyphName }
>

const MERGE_MODES = [
  ['union', 'ribbonMergeUnion', 'mergeUnion'],
  ['combine', 'ribbonMergeCombine', 'mergeCombine'],
  ['fragment', 'ribbonMergeFragment', 'mergeFragment'],
  ['intersect', 'ribbonMergeIntersect', 'mergeIntersect'],
  ['subtract', 'ribbonMergeSubtract', 'mergeSubtract'],
] as const

const ANIM_CLS_TITLE: Record<AnimGalleryClass, StringKey> = {
  entr: 'ribbonAnimEntrance',
  emph: 'ribbonAnimEmphasis',
  exit: 'ribbonAnimExit',
  media: 'ribbonAnimMedia',
}

/** A preset motion path drawn as its own icon. */
function MotionPathIcon({ path, size }: { path: string; size: number }) {
  return <WordGlyph glyph={motionPathGlyph(path)} size={size} />
}

// ── Constants + helper components used by contextual tabs ─────────────────────

/** Mini table thumbnail of a preset style (colors match the engine-side TABLE_STYLE_PRESETS literals) */
function TableMiniPreview({
  header,
  band,
  rowLine,
  gridLine,
  outline,
}: {
  /** Header row background color */
  header?: string
  /** Banded stripe color (rows 2/4) */
  band?: string
  /** Horizontal line color between rows */
  rowLine?: string
  /** All-gridlines color (horizontal + vertical) */
  gridLine?: string
  /** Outer border color */
  outline?: string
}) {
  const W = 44
  const H = 26
  const rows = 4
  const cols = 3
  const rh = H / rows
  const cw = W / cols
  const hLines = [1, 2, 3].map((i) => i * rh)
  const line = gridLine ?? rowLine
  return (
    <svg width={W} height={H} shapeRendering="crispEdges" aria-hidden>
      <rect x={0} y={0} width={W} height={H} fill="#fff" />
      {band &&
        [1, 3].map((r) => <rect key={r} x={0} y={r * rh} width={W} height={rh} fill={band} />)}
      {header && <rect x={0} y={0} width={W} height={rh} fill={header} />}
      {line &&
        hLines.map((y) => (
          <line key={y} x1={0} y1={y} x2={W} y2={y} stroke={line} strokeWidth={1} />
        ))}
      {gridLine &&
        [1, 2].map((c) => (
          <line key={c} x1={c * cw} y1={0} x2={c * cw} y2={H} stroke={gridLine} strokeWidth={1} />
        ))}
      <rect
        x={0.5}
        y={0.5}
        width={W - 1}
        height={H - 1}
        fill="none"
        stroke={outline ?? '#E3E3E3'}
        strokeWidth={1}
      />
    </svg>
  )
}

/** UI descriptions of the 8 table preset styles */
const TABLE_STYLE_PRESETS_UI: Array<{
  key: string
  label: StringKey
  preview: { header?: string; band?: string; rowLine?: string; gridLine?: string; outline?: string }
}> = [
  { key: 'none', label: 'ribbonTableStyleNone', preview: {} },
  {
    key: 'lightGrid',
    label: 'ribbonTableStyleLightGrid',
    preview: { gridLine: '#BFBFBF', outline: '#BFBFBF' },
  },
  {
    key: 'zebraBlue',
    label: 'ribbonTableStyleZebraBlue',
    preview: { header: '#4472C4', band: '#D6E4F0', outline: '#C9D8EA' },
  },
  {
    key: 'zebraGray',
    label: 'ribbonTableStyleZebraGray',
    preview: { header: '#595959', band: '#EDEDED', outline: '#D0D0D0' },
  },
  {
    key: 'headerDarkBlue',
    label: 'ribbonTableStyleHeaderDarkBlue',
    preview: { header: '#1F3864', rowLine: '#D9D9D9', outline: '#D0D0D0' },
  },
  {
    key: 'headerOrange',
    label: 'ribbonTableStyleHeaderOrange',
    preview: { header: '#ED7D31', rowLine: '#D9D9D9', outline: '#D0D0D0' },
  },
  { key: 'noBorder', label: 'ribbonTableStyleNoBorder', preview: { band: '#F2F2F2' } },
  {
    key: 'fullBorder',
    label: 'ribbonTableStyleFullBorder',
    preview: { gridLine: '#595959', outline: '#595959' },
  },
]

/** Chart style presets (legend/gridlines/data labels/bar width combinations, applied to the same-named EditChartOp fields) */
interface ChartStylePreset {
  key: string
  label: StringKey
  style: {
    legendPos: 'b' | 't' | 'r' | 'l' | 'none'
    dataLabels: boolean
    gridlines: boolean
    gapWidthPct: number
  }
}
const CHART_STYLE_PRESETS: ChartStylePreset[] = [
  {
    key: 'classic',
    label: 'ribbonChartStyleClassic',
    style: { legendPos: 'b', dataLabels: false, gridlines: false, gapWidthPct: 150 },
  },
  {
    key: 'grid',
    label: 'ribbonChartStyleGrid',
    style: { legendPos: 'b', dataLabels: false, gridlines: true, gapWidthPct: 150 },
  },
  {
    key: 'labeled',
    label: 'ribbonDataLabels',
    style: { legendPos: 'b', dataLabels: true, gridlines: false, gapWidthPct: 150 },
  },
  {
    key: 'detail',
    label: 'ribbonChartStyleDetail',
    style: { legendPos: 'b', dataLabels: true, gridlines: true, gapWidthPct: 150 },
  },
  {
    key: 'minimal',
    label: 'ribbonChartStyleMinimal',
    style: { legendPos: 'none', dataLabels: false, gridlines: false, gapWidthPct: 150 },
  },
  {
    key: 'minimal-labeled',
    label: 'ribbonChartStyleMinimalLabeled',
    style: { legendPos: 'none', dataLabels: true, gridlines: false, gapWidthPct: 150 },
  },
  {
    key: 'bold',
    label: 'ribbonChartStyleBold',
    style: { legendPos: 'b', dataLabels: false, gridlines: true, gapWidthPct: 50 },
  },
  {
    key: 'slim',
    label: 'ribbonChartStyleSlim',
    style: { legendPos: 'b', dataLabels: false, gridlines: true, gapWidthPct: 300 },
  },
  {
    key: 'legend-top',
    label: 'ribbonChartStyleLegendTop',
    style: { legendPos: 't', dataLabels: false, gridlines: true, gapWidthPct: 150 },
  },
  {
    key: 'legend-right',
    label: 'ribbonChartStyleLegendRight',
    style: { legendPos: 'r', dataLabels: false, gridlines: true, gapWidthPct: 150 },
  },
]

/** Whether the current chart style matches a preset (bar width compared only for bar-family charts). */
function chartPresetActive(info: ChartStyleInfo | null | undefined, p: ChartStylePreset): boolean {
  if (!info) return false
  const s = p.style
  const barKind =
    info.kind === 'bar' ||
    info.kind === 'bar3D' ||
    info.kind === 'barStacked' ||
    info.kind === 'comboBarLine'
  return (
    info.legendPos === s.legendPos &&
    info.dataLabels === s.dataLabels &&
    info.gridlines === s.gridlines &&
    (!barKind || (info.gapWidthPct ?? 150) === s.gapWidthPct)
  )
}

/** Style preset thumbnail (draws a bar/line/pie sample per the current chart type). */
function ChartStyleThumb({
  kind,
  style,
}: {
  kind?: ChartStyleInfo['kind']
  style: ChartStylePreset['style']
}) {
  const W = 64
  const H = 40
  const C1 = '#4472C4'
  const C2 = '#ED7D31'
  const plot = { x: 5, y: 4, w: W - 10, h: H - 9 }
  if (style.legendPos === 'b') plot.h -= 6
  else if (style.legendPos === 't') {
    plot.y += 7
    plot.h -= 7
  } else if (style.legendPos === 'r') plot.w -= 13
  else if (style.legendPos === 'l') {
    plot.x += 13
    plot.w -= 13
  }
  const els: ReactNode[] = []
  const family =
    kind === 'line' || kind === 'area' || kind === 'scatter' || kind === 'radar'
      ? 'line'
      : kind === 'pie' || kind === 'pie3D' || kind === 'doughnut'
        ? 'pie'
        : 'bar'
  if (style.gridlines && family !== 'pie') {
    for (let i = 1; i <= 3; i++) {
      const y = plot.y + (plot.h * i) / 4
      els.push(
        <line
          key={`g${i}`}
          x1={plot.x}
          y1={y}
          x2={plot.x + plot.w}
          y2={y}
          stroke="#DADADA"
          strokeWidth={0.8}
        />,
      )
    }
  }
  if (family === 'bar') {
    const vals: Array<[number, number]> = [
      [0.55, 0.35],
      [0.8, 0.5],
      [0.65, 0.9],
    ]
    const slot = plot.w / 3
    const barW = Math.min(slot / (2 + style.gapWidthPct / 100), slot * 0.45)
    vals.forEach(([a, b], i) => {
      const gx = plot.x + i * slot + (slot - barW * 2) / 2
      const draw = (v: number, off: number, color: string, key: string) => {
        const h = plot.h * v
        els.push(
          <rect
            key={key}
            x={gx + off}
            y={plot.y + plot.h - h}
            width={barW}
            height={h}
            fill={color}
          />,
        )
        if (style.dataLabels)
          els.push(
            <circle
              key={`${key}d`}
              cx={gx + off + barW / 2}
              cy={plot.y + plot.h - h - 2.5}
              r={1.1}
              fill="#777"
            />,
          )
      }
      draw(a, 0, C1, `b${i}a`)
      draw(b, barW, C2, `b${i}b`)
    })
  } else if (family === 'line') {
    const mk = (vals: number[], color: string, key: string) => {
      const pts = vals.map(
        (v, i) => [plot.x + (plot.w * (i + 0.5)) / vals.length, plot.y + plot.h * (1 - v)] as const,
      )
      els.push(
        <polyline
          key={key}
          points={pts.map((p) => p.join(',')).join(' ')}
          fill="none"
          stroke={color}
          strokeWidth={1.5}
        />,
      )
      if (style.dataLabels)
        pts.forEach((p, i) =>
          els.push(<circle key={`${key}d${i}`} cx={p[0]} cy={p[1] - 2.5} r={1.1} fill="#777" />),
        )
    }
    mk([0.3, 0.55, 0.45, 0.8], C1, 'l1')
    mk([0.15, 0.35, 0.6, 0.5], C2, 'l2')
  } else {
    const cx = plot.x + plot.w / 2
    const cy = plot.y + plot.h / 2
    const r = Math.min(plot.w, plot.h) / 2 - 1
    // Main circle + 120° sector (clockwise from 12 o'clock)
    els.push(<circle key="p1" cx={cx} cy={cy} r={r} fill={C1} />)
    const a = ((-90 + 120) * Math.PI) / 180
    els.push(
      <path
        key="p2"
        d={`M ${cx} ${cy} L ${cx} ${cy - r} A ${r} ${r} 0 0 1 ${cx + Math.cos(a) * r} ${cy + Math.sin(a) * r} Z`}
        fill={C2}
      />,
    )
    if (kind === 'doughnut')
      els.push(<circle key="ph" cx={cx} cy={cy} r={r * 0.45} fill="var(--surface, #fff)" />)
    if (style.dataLabels) {
      els.push(<circle key="pd1" cx={cx - r * 0.45} cy={cy + r * 0.2} r={1.1} fill="#fff" />)
      els.push(<circle key="pd2" cx={cx + r * 0.5} cy={cy - r * 0.3} r={1.1} fill="#fff" />)
    }
  }
  // Legend dots
  if (style.legendPos !== 'none') {
    const horiz = style.legendPos === 'b' || style.legendPos === 't'
    const ly = style.legendPos === 'b' ? H - 4 : style.legendPos === 't' ? 4 : H / 2 - 3
    const lx = style.legendPos === 'r' ? W - 9 : style.legendPos === 'l' ? 4 : W / 2 - 7
    els.push(<rect key="lg1" x={lx} y={ly - 1.5} width={5} height={3} fill={C1} />)
    els.push(
      <rect
        key="lg2"
        x={horiz ? lx + 9 : lx}
        y={horiz ? ly - 1.5 : ly + 4.5}
        width={5}
        height={3}
        fill={C2}
      />,
    )
  }
  return (
    <svg width={W} height={H} viewBox={`0 0 ${W} ${H}`} aria-hidden>
      {els}
    </svg>
  )
}

/** Chart color schemes */
const CHART_COLOR_SCHEME_UI: Array<{ key: string; label: StringKey; colors: string[] }> = [
  { key: 'default', label: 'ribbonSchemeDefault', colors: [] },
  { key: 'blue', label: 'ribbonSchemeBlue', colors: ['#2E75B6', '#4472C4', '#5B9BD5', '#70AD47'] },
  { key: 'warm', label: 'ribbonSchemeWarm', colors: ['#ED7D31', '#FFC000', '#FF0000', '#C55A11'] },
  { key: 'cool', label: 'ribbonSchemeCool', colors: ['#0070C0', '#00B0F0', '#00B0A0', '#7030A0'] },
  { key: 'mono', label: 'ribbonSchemeMono', colors: ['#404040', '#666666', '#888888', '#AAAAAA'] },
]

/** Table option toggle button (state can't be displayed, click only toggles). */
function TableToggleBtn({
  label,
  on,
  disabled,
  onClick,
  offClick,
}: {
  label: string
  on: boolean
  disabled?: boolean
  onClick: () => void
  offClick: () => void
}) {
  const { t } = useI18n()
  return (
    <button
      className={`rb-icon ${on ? 'active' : ''}`}
      disabled={disabled}
      data-tip={t(on ? 'ribbonToggleOffTip' : 'ribbonToggleOnTip', { name: label })}
      onClick={() => (on ? offClick() : onClick())}
    >
      {label}
    </button>
  )
}

const CELL_MARGIN_LABELS = {
  normal: 'ribbonBulletHangNormal',
  none: 'ribbonNone',
  narrow: 'ribbonBulletHangNarrow',
  wide: 'ribbonBulletHangWide',
} as const satisfies Record<string, StringKey>

const CELL_MARGIN_GLYPHS = {
  normal: 'marginsNormal',
  none: 'marginsNone',
  narrow: 'marginsNarrow',
  wide: 'marginsWide',
} as const satisfies Record<string, RowGlyphName>

/** Checkbox row for toggle commands (View tab's Show group) */
function RbCheck({
  label,
  on,
  disabled,
  title,
  onClick,
}: {
  label: string
  on: boolean
  disabled?: boolean
  title?: string
  onClick: () => void
}) {
  return (
    <button
      className={`rb-check${on ? ' on' : ''}`}
      disabled={disabled}
      data-tip={title}
      onClick={onClick}
    >
      <span className="rb-check-box">
        {on && (
          <svg width="12" height="12" viewBox="0 0 24 24" aria-hidden="true">
            <path
              d="M5 12.4 10 17.4l9-10.8"
              fill="none"
              stroke="currentColor"
              strokeWidth="1.5"
              strokeLinecap="round"
              strokeLinejoin="round"
            />
          </svg>
        )}
      </span>
      <span>{label}</span>
    </button>
  )
}

/** Bundled seamless texture-fill presets (tiled at natural size when applied). */
const FILL_TEXTURES: Record<FillTexture, { url: string; tipKey: StringKey }> = {
  paper: { url: texPaper, tipKey: 'ribbonTexturePaper' },
  canvas: { url: texCanvas, tipKey: 'ribbonTextureCanvas' },
  wood: { url: texWood, tipKey: 'ribbonTextureWood' },
  marble: { url: texMarble, tipKey: 'ribbonTextureMarble' },
  granite: { url: texGranite, tipKey: 'ribbonTextureGranite' },
  denim: { url: texDenim, tipKey: 'ribbonTextureDenim' },
  cork: { url: texCork, tipKey: 'ribbonTextureCork' },
  parchment: { url: texParchment, tipKey: 'ribbonTextureParchment' },
}

/** Bundled asset → raw base64 (for shipping texture bytes over IPC). */
async function urlToBase64(url: string): Promise<string> {
  const bytes = new Uint8Array(await (await fetch(url)).arrayBuffer())
  let bin = ''
  for (let i = 0; i < bytes.length; i += 0x8000)
    bin += String.fromCharCode(...bytes.subarray(i, i + 0x8000))
  return btoa(bin)
}

/** Trigger menu: the slide's objects under "On Click of"; the ticked one, picked again, lets go of the effect. */
function TriggerMenu({
  current,
  listObjects,
  onPick,
}: {
  current: string | null
  listObjects: () => Promise<Array<{ sourceId: string; name: string }>>
  onPick: (triggerId: string | null) => void
}) {
  const { t } = useI18n()
  const [rows, setRows] = useState<Array<{ sourceId: string; name: string }>>([])
  const list = useRef(listObjects)
  useEffect(() => {
    let stale = false
    void list.current().then((r) => {
      if (!stale) setRows(r)
    })
    return () => {
      stale = true
    }
  }, [])
  return (
    <div className="rb-menu" data-testid="anim-trigger-menu">
      <div className="rb-drop-title">{t('ribbonAnimTriggerOnClickOf')}</div>
      {rows.map((row) => (
        <button
          key={row.sourceId}
          className={row.sourceId === current ? 'active' : ''}
          onClick={() => onPick(row.sourceId === current ? null : row.sourceId)}
        >
          {row.name}
        </button>
      ))}
    </div>
  )
}

/** Right-pointing chevron on the gradient/texture submenu rows. */
/** Table border weight picker (the old <select> was uncontrolled; the picked value lives here). */
function BorderWeightDropdown({
  tip,
  onPick,
}: {
  readonly tip?: string
  readonly onPick: (pt: number) => void
}) {
  const [val, setVal] = useState('1')
  return (
    <Dropdown
      className="rb-border-weight-dd"
      value={val}
      tip={tip}
      options={['0.5', '1', '1.5', '2.25', '3'].map((v) => ({ value: v, label: `${v}pt` }))}
      onPick={(v) => {
        setVal(v)
        onPick(Number(v))
      }}
    />
  )
}

function RbSubCaret() {
  return (
    <svg
      className="rbf-sub-caret"
      width="10"
      height="10"
      viewBox="0 0 24 24"
      fill="none"
      aria-hidden="true"
    >
      <path
        d="M9.25 5.5 15.75 12l-6.5 6.5"
        stroke="currentColor"
        strokeWidth="2.6"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
    </svg>
  )
}

/** #RRGGBB blended toward `to` by t (0..1); gradient preset variants. */
function mixHex(from: string, to: string, t: number): string {
  const pf = parseInt(from.slice(1), 16)
  const pt = parseInt(to.slice(1), 16)
  const ch = (shift: number) => {
    const a = (pf >> shift) & 255
    const b = (pt >> shift) & 255
    return Math.round(a + (b - a) * t)
  }
  return `#${((ch(16) << 16) | (ch(8) << 8) | ch(0)).toString(16).padStart(6, '0').toUpperCase()}`
}

/**
 * PowerPoint-style shape fill popup: no-fill, theme colors + shades, standard
 * colors, recent colors, more-colors native picker, then picture / gradient
 * variants / texture. Color sections reuse the shared picker's gcp-* styling
 * (the popup root carries .gcp-palette); previews/values are document colors,
 * set inline.
 */
function ShapeFillMenu({
  currentFill,
  onPickFill,
  onPreviewFill,
  onPickImage,
  onMoreGradient,
  onClose,
}: {
  /** Selected shape's solid fill #RRGGBB, 'none' when the shape has no fill (null = non-solid) */
  currentFill: string | null | undefined
  onPickFill: (fill: string | GradientFillSpec | SchemeFillSpec) => void
  /** Hover preview of a solid fill / 'none'; null restores the shape's own fill */
  onPreviewFill?: (fill: string | 'none' | null) => void
  onPickImage:
    ((mode: 'stretch' | 'tile', source?: { base64: string; ext: string }) => void) | undefined
  /** "More Gradients…": opens the format pane's gradient editor */
  onMoreGradient: (() => void) | undefined
  onClose: () => void
}) {
  const { t } = useI18n()
  const recent = getRecentColors()
  const isNoFill = currentFill === 'none'
  const current = !currentFill || isNoFill ? null : currentFill.toUpperCase()
  // Gradient/texture preset flyout: opens beside its row on hover, survives the
  // pointer crossing the gap via a short close delay
  const [flyout, setFlyout] = useState<{
    kind: 'gradient' | 'texture'
    x: number
    y: number
  } | null>(null)
  const flyoutTimer = useRef<number | null>(null)
  const cancelFlyoutClose = () => {
    if (flyoutTimer.current) window.clearTimeout(flyoutTimer.current)
    flyoutTimer.current = null
  }
  const scheduleFlyoutClose = () => {
    cancelFlyoutClose()
    flyoutTimer.current = window.setTimeout(() => setFlyout(null), 150)
  }
  const openFlyout = (kind: 'gradient' | 'texture', e: React.MouseEvent<HTMLElement>) => {
    cancelFlyoutClose()
    const r = e.currentTarget.getBoundingClientRect()
    setFlyout({
      kind,
      x: Math.min(r.right + 4, window.innerWidth - 270),
      y: Math.min(r.top - 8, window.innerHeight - (kind === 'texture' ? 160 : 250)),
    })
  }
  useEffect(() => cancelFlyoutClose, [])
  // The native input previews a color per drag movement of the OS panel;
  // recording each one would flood the whole recents row with the drag trail
  // of a single pick. The session records only the final value,
  // on whichever path closes the menu.
  const recentSession = useRef<RecentColorSession | null>(null)
  if (recentSession.current === null) recentSession.current = createRecentColorSession()
  useEffect(() => () => recentSession.current?.close(), [])
  const palette = useContext(ColorPickerThemeContext)
  const pickHex = (hex: string, theme?: ThemeColorPick) => {
    onPreviewFill?.(null)
    onClose()
    recentSession.current?.commit(hex)
    onPickFill(theme ? { ...theme, hex } : hex)
  }
  const themeSwatch = ({ hex, ...theme }: ThemePaletteCell, key: string) => {
    const bare = hex.slice(1).toUpperCase()
    return swatch(bare, hex.toUpperCase(), `${key}-${bare}`, theme)
  }
  const swatch = (bare: string, title: string, key?: string, theme?: ThemeColorPick) => (
    <button
      key={key ?? bare}
      type="button"
      className={`gcp-swatch ${current === `#${bare.toUpperCase()}` ? 'selected' : ''}`}
      title={title}
      style={{ background: `#${bare}` }}
      onMouseDown={(e) => e.preventDefault()}
      onMouseEnter={() => onPreviewFill?.(`#${bare}`)}
      onMouseLeave={() => onPreviewFill?.(null)}
      onClick={() => pickHex(`#${bare}`, theme)}
    />
  )
  // Gradient variants: light/dark rows built from the shape's color (fallback: last used, then Office blue)
  const base = current ?? recent[0] ?? '#4472C4'
  const variants = [
    { from: mixHex(base, '#FFFFFF', 0.7), to: base, tip: t('ribbonGradientLight') },
    { from: base, to: mixHex(base, '#000000', 0.5), tip: t('ribbonGradientDark') },
  ]
  // OOXML angle (0°=left→right, 90°=top→bottom) with its CSS preview equivalent
  const dirByName: Record<
    (typeof GRADIENT_DIR_ORDER)[number],
    { angleDeg?: number; radial?: boolean; css: string; tip: string }
  > = {
    diag: { angleDeg: 45, css: 'linear-gradient(135deg', tip: t('ribbonGradientDirDiag') },
    down: { angleDeg: 90, css: 'linear-gradient(180deg', tip: t('ribbonGradientDirDown') },
    right: { angleDeg: 0, css: 'linear-gradient(90deg', tip: t('ribbonGradientDirRight') },
    radial: { radial: true, css: 'radial-gradient(circle', tip: t('ribbonGradientDirRadial') },
  }
  const dirs = GRADIENT_DIR_ORDER.map((name) => dirByName[name])
  return (
    <div className="rb-drop gcp-palette rb-fill-menu" onMouseDown={(e) => e.stopPropagation()}>
      <button
        type="button"
        className={`gcp-auto ${isNoFill ? 'selected' : ''}`}
        onMouseDown={(e) => e.preventDefault()}
        onMouseEnter={() => onPreviewFill?.('none')}
        onMouseLeave={() => onPreviewFill?.(null)}
        onClick={() => {
          onPreviewFill?.(null)
          onClose()
          onPickFill('none')
        }}
      >
        {t('paneFormatNoFill')}
      </button>
      <div className="gcp-section-title">{t('ribbonThemeColorsSection')}</div>
      <div className="gcp-theme-base">
        {palette
          ? palette[0]?.map((cell, c) => themeSwatch(cell, `0-${c}`))
          : THEME_COLORS.map((c) => swatch(c.hex, c.name))}
      </div>
      <div className="gcp-theme-shades">
        {palette
          ? palette
              .slice(1)
              .flatMap((row, r) => row.map((cell, c) => themeSwatch(cell, `${r + 1}-${c}`)))
          : THEME_COLOR_SHADES.flatMap((row, r) =>
              row.map((hex, c) => swatch(hex, `#${hex}`, `${r}-${c}-${hex}`)),
            )}
      </div>
      <div className="gcp-section-title">{t('ribbonStandardColors')}</div>
      <div className="gcp-standard-row">{STANDARD_COLORS.map((c) => swatch(c.hex, c.name))}</div>
      {recent.length > 0 && (
        <>
          <div className="gcp-section-title">{t('ribbonRecentColors')}</div>
          <div className="gcp-standard-row">
            {recent.map((hex, i) => swatch(hex.slice(1), hex, `recent-${i}-${hex}`))}
          </div>
        </>
      )}
      <div className="rbf-actions">
        <label className="rbf-row">
          <Mg name="moreColors" />
          {t('ribbonMoreFillColors')}
          <input
            type="color"
            defaultValue={(current ?? '#ffffff').toLowerCase()}
            onPointerDown={(e) => armColorInput(e.currentTarget)}
            onChange={(e) => {
              recentSession.current?.preview(e.target.value)
              onPickFill(e.target.value)
            }}
          />
        </label>
        {onPickImage && (
          <button
            type="button"
            className="rbf-row"
            onClick={() => {
              onClose()
              onPickImage('stretch')
            }}
          >
            <Mg name="fillPicture" />
            {t('ribbonFillPicture')}
          </button>
        )}
        <button
          type="button"
          className="rbf-row rbf-row-sub"
          onMouseEnter={(e) => openFlyout('gradient', e)}
          onMouseLeave={scheduleFlyoutClose}
          onClick={(e) => openFlyout('gradient', e)}
        >
          <Mg name="fillGradient" />
          {t('paneFormatGradient')}
          <RbSubCaret />
        </button>
        {onPickImage && (
          <button
            type="button"
            className="rbf-row rbf-row-sub"
            onMouseEnter={(e) => openFlyout('texture', e)}
            onMouseLeave={scheduleFlyoutClose}
            onClick={(e) => openFlyout('texture', e)}
          >
            <Mg name="fillTexture" />
            {t('ribbonFillTexture')}
            <RbSubCaret />
          </button>
        )}
      </div>
      {flyout && (
        <div
          className="rbf-flyout"
          style={{ left: flyout.x, top: flyout.y }}
          onMouseEnter={cancelFlyoutClose}
          onMouseLeave={scheduleFlyoutClose}
        >
          {flyout.kind === 'gradient' ? (
            <>
              <div className="rbf-actions rbf-actions-top">
                <button
                  type="button"
                  className="rbf-row"
                  onClick={() => {
                    onClose()
                    onPickFill(base)
                  }}
                >
                  <Mg name="fillSolid" />
                  {t('ribbonNoGradient')}
                </button>
              </div>
              {variants.map((v, vi) => (
                <React.Fragment key={vi}>
                  <div className="gcp-section-title">{v.tip}</div>
                  <div className="rb-tiles rb-tiles-gradient">
                    {dirs.map((d, di) => (
                      <button
                        key={`${vi}-${di}`}
                        type="button"
                        className="rb-tile rbf-gradient-tile"
                        title={d.tip}
                        aria-label={`${v.tip}: ${d.tip}`}
                        onMouseDown={(e) => e.preventDefault()}
                        onClick={() => {
                          onClose()
                          onPickFill({
                            gradient: {
                              from: v.from,
                              to: v.to,
                              ...(d.radial ? { radial: true } : { angleDeg: d.angleDeg! }),
                            },
                          })
                        }}
                      >
                        <span
                          className="rbf-gradient-sample"
                          style={{ background: `${d.css}, ${v.from}, ${v.to})` }}
                        />
                      </button>
                    ))}
                  </div>
                </React.Fragment>
              ))}
              {onMoreGradient && (
                <div className="rbf-actions">
                  <button
                    type="button"
                    className="rbf-row"
                    onClick={() => {
                      onClose()
                      onMoreGradient()
                    }}
                  >
                    <Mg name="options" />
                    {t('ribbonGradientMore')}
                  </button>
                </div>
              )}
            </>
          ) : (
            <>
              <div className="rbf-textures">
                {TEXTURE_ORDER.map((name) => FILL_TEXTURES[name]).map((tex) => (
                  <button
                    key={tex.tipKey}
                    type="button"
                    className="rbf-texture-tile"
                    title={t(tex.tipKey)}
                    style={{ backgroundImage: `url(${tex.url})`, backgroundSize: '64px 64px' }}
                    onMouseDown={(e) => e.preventDefault()}
                    onClick={() => {
                      onClose()
                      void urlToBase64(tex.url).then((base64) =>
                        onPickImage?.('tile', { base64, ext: 'png' }),
                      )
                    }}
                  />
                ))}
              </div>
              <div className="rbf-actions">
                <button
                  type="button"
                  className="rbf-row"
                  onClick={() => {
                    onClose()
                    onPickImage?.('tile')
                  }}
                >
                  <Mg name="options" />
                  {t('ribbonTextureMore')}
                </button>
              </div>
            </>
          )}
        </div>
      )}
    </div>
  )
}

export function Ribbon({
  hasDoc,
  readOnlyRecommended,
  locked,
  deckEmpty,
  canUndo,
  canRedo,
  dirty,
  editing,
  autoSave,
  onAutoSaveChange,
  onOpen,
  onSave,
  onUndo,
  onRedo,
  onSaveAs,
  onNameWithAi,
  onExportPdf,
  onPrint,
  onExportImages,
  onExportImagesJpg,
  onExportVideo,
  onFormat,
  zoom,
  onZoom,
  showThumbs,
  onToggleThumbs,
  aiOpen,
  onToggleAi,
  onAiPreset,
  onPickShape,
  onInsertImage,
  onFormatBackground,
  onApplyTheme,
  themeScheme,
  onApplyVariant,
  onAddSlide,
  onAddSlideWithLayout,
  onAddSection,
  layouts,
  layoutSize,
  formatOpen,
  onToggleFormat,
  hasSelection,
  hasTextSelection,
  canPaste,
  onCopy,
  onCut,
  onPaste,
  hasBrushFormat,
  brushMode,
  onFormatBrushClick,
  onFormatBrushDoubleClick,
  onTextColor,
  curBulletChar,
  curAlign,
  curRtl,
  curTextFmt,
  onTextFmtChanged,
  curFontFamily,
  curFontSizePt,
  curFontSizeMixed,
  onFontFamily,
  onFontSize,
  onAlign,
  onDirection,
  onStrike,
  onTextToggle,
  onElementTextColor,
  onFindReplace,
  animSequence,
  onAnimSequence,
  animHasText,
  autoPreview,
  onToggleAutoPreview,
  onSetLayout,
  onSlideSize,
  getSlideSize,
  onCustomSlideSize,
  onParagraphFormat,
  onInsertTable,
  transition,
  onTransition,
  transitionInfo,
  onTransitionSound,
  onTransitionOptions,
  onTransitionApplyAll,
  selectedAnimEffect,
  animRowsSelected,
  selectionIsMedia,
  selectionAnimText,
  timingAnim,
  timingMixed,
  onApplyAnimation,
  onAddAnimation,
  onApplyMotionPath,
  onAnimMotionPath,
  onAnimReversePath,
  onAnimPathLocked,
  onDrawMotionPath,
  pathDrawing,
  animPathEditing,
  onAnimEditPath,
  onActiveTab,
  onAnimTiming,
  animPaneOpen,
  onToggleAnimPane,
  onAnimTrigger,
  onListObjects,
  animCount,
  animPainterOn,
  canPaintAnimation,
  onAnimPreview,
  onSlideShow,
  onPresenterView,
  onCustomShow,
  onRehearse,
  onRecord,
  onClearNarration,
  narration,
  narrPaneOpen,
  onToggleNarrPane,
  onNarrGenerate,
  onFilm,
  currentHidden,
  onToggleHidden,
  inkTool,
  onInkTool,
  inkPresets,
  inkActiveId,
  onInkPresets,
  onInkActivate,
  inkCount,
  inkTotal,
  inkEraser,
  inkHidden,
  viewMode,
  onViewMode,
  onSlideMaster,
  onPageMaster,
  onZoomFit,
  showRuler,
  onToggleRuler,
  showGrid,
  onToggleGrid,
  showGuides,
  onToggleGuides,
  showNotes,
  onToggleNotes,
  commentsOpen,
  onToggleComments,
  onNewComment,
  commentCount,
  onInsertIcon,
  onInsertChart,
  onInsertSmartArt,
  onInsertWordArt,
  onInsertField,
  onOpenLink,
  onOpenZoom,
  hasSections,
  currentInSection,
  slideCount,
  currentSlide,
  onOpenHeaderFooter,
  onOpenEquation,
  onInsertEquation,
  onEquationPress,
  onInsertMedia,
  onInsertModel3d,
  recording,
  onToggleScreenRecord,
  contextElementType,
  smartArt,
  smartArtPick,
  smartArtPaneOpen,
  chartPickActive,
  onModel3dView,
  tabRequest,
  videoTabRequest = 0,
  contextElementId: _contextElementId,
  contextSlideIndex: _contextSlideIndex,
  contextChartStyle,
  chartColorSchemes,
  chartScheme,
  contextPictureCanCutout,
  contextPictureStroke,
  onPictureStroke,
  onChangeShape,
  onShapeStyle,
  onPreviewStyle,
  onShapeFill,
  onShapeFillImage,
  contextShapeFill,
  onPictureCropCommand,
  onPictureTransparentColor,
  onPictureOptions,
  onPictureCompress,
  pictureFillSelected,
  pictureEffectHost,
  cropActive,
  onPictureOpacity,
  onPictureFormat,
  onPictureResetSize,
  onPictureEffects,
  onPictureAltText,
  onPictureSize,
  contextPicture,
  onShapeEffects,
  hasEffectTargets,
  onTextOutline,
  onEditPoints,
  onRerouteConnectors,
  onMergeShapes,
  onTextEffects,
  onEffectOptions,
  onObjectAltText,
  onObjectSize,
  contextObject,
  onAspectLock,
  onPictureCutout,
  onPictureReplace,
  onPictureRotate,
  onEditTableStyle,
  tableStyleFlags,
  tableActiveCell,
  tableInfo,
  tableGridlines = false,
  textBody,
  textMarks,
  canConvertSmartArt,
  viewScale = 1,
  onTableSize,
  onEditChart,
  onOpenChartDataDialog,
  onArrange,
  onFlip,
  onCommand,
  arrange,
}: Props) {
  const { t } = useI18n()
  const contextTab = contextTabForElement(contextElementType ?? null)
  const autoContextTab = autoContextTabForElement(contextElementType ?? null)
  // a real diagram has SmartArt Design before its format tab, as PowerPoint does
  const contextTabs: ContextTab[] = [
    ...(smartArt ? (['smartArtDesign'] as const) : []),
    ...contextTabsForElement(contextElementType ?? null),
    ...(pictureFillSelected && contextTab === 'shapeFormat' ? (['pictureFormat'] as const) : []),
  ]

  const [tab, setTab] = useState<MainTab | ContextTab>('home')
  const onActiveTabRef = useRef(onActiveTab)
  onActiveTabRef.current = onActiveTab
  useEffect(() => onActiveTabRef.current?.(tab), [tab])
  const [fileOpen, setFileOpen] = useState(false)
  const [colorOpen, setColorOpen] = useState(false)
  const [fontOpen, setFontOpen] = useState(false)
  const [sizeOpen, setSizeOpen] = useState(false)
  const [lineSpacingOpen, setLineSpacingOpen] = useState(false)
  const [paraOpen, setParaOpen] = useState(false)
  const [layoutPickOpen, setLayoutPickOpen] = useState(false)
  const [slideSizeOpen, setSlideSizeOpen] = useState(false)
  const variants = useMemo(() => variantsFor(themeScheme), [themeScheme])
  const shapeFx = useMemo(() => shapeEffectSections(accentColors(themeScheme)), [themeScheme])
  const picFx = useMemo(() => pictureEffectSections(accentColors(themeScheme)), [themeScheme])
  const textFx = useMemo(() => textEffectSections(accentColors(themeScheme)), [themeScheme])
  const [deckSize, setDeckSize] = useState<{ cx: number; cy: number } | null>(null)
  const [transparencyOpen, setTransparencyOpen] = useState(false)
  const [pictureBorderOpen, setPictureBorderOpen] = useState(false)
  const [changeShapeOpen, setChangeShapeOpen] = useState(false)
  const [shapeStyleOpen, setShapeStyleOpen] = useState(false)
  const [shapeFillOpen, setShapeFillOpen] = useState(false)
  // Debounced picture-border commit: color drags fire repeatedly, and a pending
  // color commit must not clobber a width click landing meanwhile
  const pictureBorderTimer = useRef<number | null>(null)
  const pictureBorderDraft = useRef<{ color: string; widthPt: number } | null>(null)
  const commitPictureBorder = (
    patch: Partial<{ color: string; widthPt: number }>,
    immediate = false,
  ) => {
    if (pictureBorderTimer.current) window.clearTimeout(pictureBorderTimer.current)
    const base = pictureBorderDraft.current ?? {
      color: toPickerHex(contextPictureStroke?.color) ?? '#000000',
      widthPt: contextPictureStroke?.widthPt ?? 1,
    }
    const draft = { ...base, ...patch }
    pictureBorderDraft.current = draft
    const fire = () => {
      pictureBorderTimer.current = null
      onPictureStroke?.({
        ...draft,
        ...(contextPictureStroke?.dashPreset ? { dash: contextPictureStroke.dashPreset } : {}),
      })
    }
    if (immediate) fire()
    else pictureBorderTimer.current = window.setTimeout(fire, 200)
  }
  const [lastColor, setLastColor] = useState('#C43E1C')
  // Bullet color "more colors" native picker echo
  const [lastBulletColor, setLastBulletColor] = useState('#C43E1C')
  // Font-size combobox draft: non-null while the input is focused (typed but not yet applied)
  const [sizeDraft, setSizeDraft] = useState<string | null>(null)
  // Font-family combobox draft: free-typed names cover weight variants absent from the list
  const [fontDraft, setFontDraft] = useState<string | null>(null)
  const [tableOpen, setTableOpen] = useState(false)
  const [tableHover, setTableHover] = useState({ r: 0, c: 0 })
  const [tableDialogOpen, setTableDialogOpen] = useState(false)
  const [layoutOpen, setLayoutOpen] = useState(false)
  const [translateOpen, setTranslateOpen] = useState(false)
  const [arrangeOpen, setArrangeOpen] = useState(false)
  const [slideShowOpen, setSlideShowOpen] = useState(false)
  const [recordOpen, setRecordOpen] = useState(false)
  const [slideShowFromStart, setSlideShowFromStart] = useState(false)
  // Insert tab dropdown galleries (at most one open at a time)
  const [insertDrop, setInsertDrop] = useState<InsertDropKey | null>(null)
  const galleryWasOpen = useRef(false)
  // Chart design: dropdown panels (add chart element / change colors, at most one open at a time)
  const [chartDrop, setChartDrop] = useState<'elements' | 'layouts' | 'colors' | null>(null)
  const [penPanel, setPenPanel] = useState<PenPanel | null>(null)
  const [chartTypeDlgOpen, setChartTypeDlgOpen] = useState(false)
  // a chart of the 2014 extension keeps only its title, data and type editable
  const chartEx = isChartexKind(contextChartStyle?.kind)
  const columnsByPosition = readsColumnsByPosition(contextChartStyle?.presetKind)
  const surfaceChart = isSurfaceKind(contextChartStyle?.presetKind)
  // a stock chart's marks and a surface's bands are not coloured series by series
  const noSeriesColors =
    chartEx ||
    surfaceChart ||
    contextChartStyle?.presetKind === 'stockHLC' ||
    contextChartStyle?.presetKind === 'stockOHLC'
  const chartTitleRef = useRef<HTMLInputElement>(null)
  const catAxisRef = useRef<HTMLInputElement>(null)
  const valAxisRef = useRef<HTMLInputElement>(null)
  const [iconColor, setIconColor] = useState(ICON_COLORS[0]!)

  // One ribbon popup at a time: every dropdown trigger closes its siblings on
  // mousedown (via closeSiblingPanels) before its own click-toggle runs, so
  // popups never stack. `keep` names the popups that must survive the sweep —
  // the trigger's own (its toggle decides) and, for nested triggers, the panel
  // anchoring them.
  const closePanels = useCallback((keep: RibbonPanelKey[] = []) => {
    if (!keep.includes('file')) setFileOpen(false)
    if (!keep.includes('color')) setColorOpen(false)
    if (!keep.includes('font')) setFontOpen(false)
    if (!keep.includes('size')) setSizeOpen(false)
    if (!keep.includes('lineSpacing')) setLineSpacingOpen(false)
    if (!keep.includes('para')) setParaOpen(false)
    if (!keep.includes('layoutPick')) setLayoutPickOpen(false)
    if (!keep.includes('slideSize')) setSlideSizeOpen(false)
    if (!keep.includes('transparency')) setTransparencyOpen(false)
    if (!keep.includes('pictureBorder')) setPictureBorderOpen(false)
    if (!keep.includes('changeShape')) setChangeShapeOpen(false)
    if (!keep.includes('shapeStyle')) setShapeStyleOpen(false)
    if (!keep.includes('shapeFill')) setShapeFillOpen(false)
    if (!keep.includes('table')) setTableOpen(false)
    if (!keep.includes('layout')) setLayoutOpen(false)
    if (!keep.includes('translate')) setTranslateOpen(false)
    if (!keep.includes('arrange')) setArrangeOpen(false)
    if (!keep.includes('insert')) setInsertDrop(null)
    if (!keep.includes('chart')) setChartDrop(null)
    if (!keep.includes('pen')) setPenPanel(null)
    if (!keep.includes('slideShow')) setSlideShowOpen(false)
    if (!keep.includes('record')) setRecordOpen(false)
  }, [])

  // Any ribbon popup open? Drives outside-press dismissal AND suspends the
  // ribbon-tabs window drag region (drag regions swallow mousedown, so a
  // press there could never dismiss otherwise)
  // the paragraph panel can hold another menu's trigger
  const menuOpen =
    tableOpen ||
    colorOpen ||
    translateOpen ||
    insertDrop != null ||
    fontOpen ||
    sizeOpen ||
    layoutOpen ||
    chartDrop != null ||
    arrangeOpen ||
    slideShowOpen ||
    pictureBorderOpen ||
    changeShapeOpen ||
    shapeStyleOpen ||
    shapeFillOpen ||
    layoutPickOpen ||
    slideSizeOpen ||
    transparencyOpen ||
    lineSpacingOpen ||
    recordOpen ||
    penPanel != null
  const anyPanelOpen = menuOpen || paraOpen

  // Clicking elsewhere collapses every popup (the font color palette uses
  // onMouseDown without stealing focus, collapsing naturally when the edit
  // commits). The shared installer covers outside mousedown, window blur and
  // the shell app:chrome-pressed relay; panels survive via stopPropagation.
  useDismissablePopover(anyPanelOpen, closePanels)
  // Escape closes the innermost: a menu before the panel it was opened from
  useEscapeLayer(anyPanelOpen || fileOpen, () => closePanels(menuOpen ? ['para'] : []))

  // ── Responsive fit (ribbon-fit.ts): galleries, spacing, then the groups give up room
  const collapse = useRibbonCollapse('ai-slides-ribbon-collapsed', {
    collapse: t('ribbonCollapse'),
    expand: t('ribbonExpand'),
    // ⌥⌘K / Ctrl+Alt+K: the icon-only middle density (docs parity, see #362)
    compact: t('ribbonCompact'),
    expandFull: t('ribbonExpand'),
  })
  const bodyRef = useRef<HTMLDivElement | null>(null)
  // a window narrower than the tab row scrolls it: keep the shown tab in view
  const tabScrollRef = useRef<HTMLDivElement | null>(null)
  const contextTabKey = contextTabs.join(',')
  useLayoutEffect(() => {
    tabScrollRef.current
      ?.querySelector('.ribbon-tab.active')
      ?.scrollIntoView({ block: 'nearest', inline: 'nearest' })
  }, [tab, contextTabKey])
  const ribbonRoot = collapse.rootRef
  useLayoutEffect(() => {
    const root = ribbonRoot.current
    return root ? installRibbonFit(root) : undefined
  }, [ribbonRoot])

  // Contextual tab auto-switch: pictures/tables/charts jump to their format
  // tab; shapes only reveal Shape Format (PowerPoint parity, so Home stays put for
  // text formatting). Leaving a tab that is no longer offered falls back to Home.
  const prevContextTab = useRef<ContextTab | null>(null)
  const previousElementType = useRef(contextElementType ?? null)
  useEffect(() => {
    const previousContextTab = prevContextTab.current
    if (contextTab !== previousContextTab) {
      if (autoContextTab) {
        setTab(autoContextTab)
      } else if (previousContextTab) {
        const offered = contextTabsForElement(previousElementType.current)
        setTab((cur) => (offered.some((tb) => tb === cur) ? 'home' : cur))
      }
    }
    prevContextTab.current = contextTab
    previousElementType.current = contextElementType ?? null
  }, [contextTab, autoContextTab, contextElementType])

  // shapes with pictures offer Shape Format beside Picture Format; a picture alone does not
  const shapeTabOffered = contextTabs.includes('shapeFormat')
  useEffect(() => {
    if (shapeTabOffered) return
    setTab((cur) => (cur === 'shapeFormat' ? (autoContextTab ?? 'home') : cur))
  }, [shapeTabOffered, autoContextTab])

  const pictureTabOffered = contextTabs.includes('pictureFormat')
  useEffect(() => {
    if (pictureTabOffered) return
    setTab((cur) => (cur === 'pictureFormat' ? (autoContextTab ?? 'home') : cur))
  }, [pictureTabOffered, autoContextTab])

  const hasSmartArt = !!smartArt
  useEffect(() => {
    if (!hasSmartArt) setTab((cur) => (cur === 'smartArtDesign' ? 'home' : cur))
  }, [hasSmartArt])

  const handledTabRequest = useRef(0)
  useEffect(() => {
    if (!tabRequest || tabRequest.seq === handledTabRequest.current) return
    handledTabRequest.current = tabRequest.seq
    if (tabRequest.tab === contextTab) setTab(tabRequest.tab)
  }, [tabRequest, contextTab])

  const handledVideoTab = useRef(videoTabRequest)
  useEffect(() => {
    if (videoTabRequest === handledVideoTab.current) return
    handledVideoTab.current = videoTabRequest
    setTab('narrate')
  }, [videoTabRequest])

  /** Insert tab dropdown big button (click toggles, content stopPropagation) */
  const dropBig = (
    key: NonNullable<typeof insertDrop>,
    icon: ReactNode,
    label: string,
    title: string,
    content: ReactNode,
    disabled = !hasDoc,
    /** one of the tall buttons PowerPoint lays out as a small row when space runs out (ribbon-fit.ts) */
    fitRow = false,
  ) => (
    <div className="rb-drop-wrap" data-fit-row={fitRow ? '' : undefined}>
      <button
        className={`rb-big ${insertDrop === key ? 'active' : ''}`}
        disabled={disabled}
        data-tip={title}
        onMouseDown={(e) => {
          e.stopPropagation()
          closeSiblingPanels(e, closePanels, 'insert')
        }}
        onClick={() => setInsertDrop((v) => (v === key ? null : key))}
      >
        <span className="rb-big-icon">
          {icon}
          <RbCaret />
        </span>
        <span>{label}</span>
      </button>
      {insertDrop === key && (
        <div className="rb-drop" onMouseDown={(e) => e.stopPropagation()}>
          {content}
        </div>
      )}
    </div>
  )
  // Apply a typed font size: any positive value, 0.5pt steps, clamped to 1-999.
  // While text-editing, restore the selection saved when the input took focus so the size applies
  // to the selection instead of element-level
  const commitSizeDraft = () => {
    const v = parseFloat((sizeDraft ?? '').replace(',', '.'))
    if (!Number.isFinite(v) || v <= 0) return
    const pt = Math.min(999, Math.max(1, Math.round(v * 2) / 2))
    if (editing) restoreEditSelection()
    onFontSize(pt)
  }

  // Apply a free-typed font name, same selection dance as commitSizeDraft
  const commitFontDraft = () => {
    const v = (fontDraft ?? '').trim()
    if (!v) return
    if (editing) restoreEditSelection()
    onFontFamily(v)
  }

  // Custom font color via the native picker: debounced (the picker fires onChange
  // continuously while dragging). The picker steals focus, so while editing the
  // saved selection is restored before each apply
  const customColorTimer = useRef<number | null>(null)
  const onCustomTextColor = (value: string) => {
    const hex = value.toUpperCase()
    setLastColor(hex)
    if (customColorTimer.current) window.clearTimeout(customColorTimer.current)
    customColorTimer.current = window.setTimeout(() => {
      if (editing) {
        restoreEditSelection()
        onTextColor(hex)
      } else onElementTextColor(hex)
    }, 200)
  }

  const transButton = (kind: TransitionKind) => (
    <button
      key={kind}
      className={`rb-big ${transition === kind ? 'active' : ''}`}
      disabled={!hasDoc}
      data-transition={kind}
      onClick={() => {
        onTransition(kind, false)
        setInsertDrop(null)
      }}
      data-tip={
        kind === 'none'
          ? t('ribbonTransNoneTip')
          : t('ribbonTransApplyTip', { name: t(TRANSITION_LABEL[kind]) })
      }
    >
      <span className="rb-big-icon rb-trans-glyph">
        <WordGlyph glyph={TRANSITION_GLYPHS[kind]} size={BIG} />
      </span>
      <span>{t(TRANSITION_LABEL[kind])}</span>
    </button>
  )
  const transitionMs = transitionDurationMs(transition, transitionInfo.durationMs)
  const transitionSound = transitionInfo.sound ?? { kind: 'none' as const }
  const transitionSeconds = transitionMs == null ? null : (transitionMs / 1000).toFixed(2)
  const animOptions = timingAnim ? animOptionGroups(timingAnim) : []
  const animIsPath = timingAnim?.effect === 'motionPath' && !!timingAnim.motionPath
  const animPathFamily = timingAnim ? motionPathFamilyEntry(timingAnim) : undefined
  const galleryAnimEffect = selectedAnimEffect && animGalleryKindOf(selectedAnimEffect)
  const canPickAnim = hasSelection || !!animRowsSelected
  const animButton = (cls: AnimGalleryClass, a: AnimGalleryEntry, inDrop = false) => (
    <button
      key={a.kind}
      className={`rb-big ${galleryAnimEffect === a.kind ? 'active' : ''}`}
      disabled={!hasDoc || !canPickAnim || (cls === 'media' && !selectionIsMedia)}
      data-anim-effect={a.kind}
      onClick={() => {
        onApplyAnimation(a.kind)
        if (inDrop) setInsertDrop(null)
      }}
      data-tip={t('ribbonAnimApplyTip', { cls: t(ANIM_CLS_TITLE[cls]), name: t(a.label) })}
    >
      <span className={`rb-big-icon rb-anim-glyph rb-anim-${cls}`}>
        <WordGlyph glyph={animEffectGlyph(a.kind)} size={BIG} />
      </span>
      <span>{t(a.label)}</span>
    </button>
  )
  const pathFamilyButton = (family: MotionPathFamilyEntry) => {
    const first = family.variants[0]!
    return (
      <button
        key={family.id}
        className={`rb-big${animPathFamily?.id === family.id ? ' active' : ''}`}
        disabled={!hasDoc || !canPickAnim}
        data-anim-path-family={family.id}
        onClick={() => {
          onApplyMotionPath(first.path)
          setInsertDrop(null)
        }}
        data-tip={t('ribbonMotionPathTip', { name: t(family.label) })}
      >
        <span className="rb-big-icon rb-anim-glyph rb-anim-path">
          <MotionPathIcon path={first.path} size={BIG} />
        </span>
        <span>{t(family.label)}</span>
      </button>
    )
  }

  // Custom bullet color via the native picker: same debounce as font color
  const bulletColorTimer = useRef<number | null>(null)
  const onCustomBulletColor = (value: string) => {
    const hex = value.toUpperCase()
    setLastBulletColor(hex)
    if (bulletColorTimer.current) window.clearTimeout(bulletColorTimer.current)
    bulletColorTimer.current = window.setTimeout(() => onParagraphFormat({ bulletColor: hex }), 200)
  }

  const confirmAiRewrite = () => confirmAiRewriteOnce(t('ribbonAiRewriteConfirm'))

  // Format buttons use onMouseDown+preventDefault, avoiding stealing contentEditable focus and triggering a commit
  const fmtBtn = (
    cmd: FormatCmd,
    label: ReactNode,
    title: string,
    className?: string,
    /** an on/off format (superscript, subscript): the grey pressed plate while it is on */
    pressed?: boolean,
  ) => (
    <button
      className={`rb-icon${className ? ` ${className}` : ''}${pressed ? ' active' : ''}`}
      disabled={!editing}
      data-tip={editing ? title : t('ribbonEditableHint', { title })}
      aria-label={title}
      aria-pressed={pressed === undefined ? undefined : pressed}
      onMouseDown={(e) => {
        e.preventDefault()
        if (editing) {
          onFormat(cmd)
          onTextFmtChanged?.()
        }
      }}
    >
      {label}
    </button>
  )

  /** a dropdown trigger in the big (own group) or small (stacked row) form */
  const dropTrigger = (o: {
    small: boolean
    open: boolean
    disabled: boolean
    panel: RibbonPanelKey
    onToggle: () => void
    icon: ReactNode
    label: string
    tip: string
  }) => (
    <button
      className={`${o.small ? 'rb-small' : 'rb-big'} ${o.open ? 'active' : ''}`}
      disabled={o.disabled}
      data-tip={o.tip}
      aria-label={o.label}
      onMouseDown={(e) => {
        // opening the menu leaves the caret in the text being edited
        e.preventDefault()
        e.stopPropagation()
        closeSiblingPanels(e, closePanels, o.panel)
      }}
      onClick={o.onToggle}
    >
      {o.small ? (
        <>
          {o.icon}
          <span>{o.label}</span>
          <RbCaret />
        </>
      ) : (
        <>
          <span className="rb-big-icon">
            {o.icon}
            <RbCaret />
          </span>
          <span>{o.label}</span>
        </>
      )}
    </button>
  )
  // every picture of the selection takes the galleries; a mixed selection keeps them for its pictures
  const pictureOnly = !!contextPicture
  const picDrop = (
    key: InsertDropKey,
    small: boolean,
    icon: ReactNode,
    label: string,
    content: ReactNode,
  ) => (
    <div className="rb-drop-wrap">
      {dropTrigger({
        small,
        open: insertDrop === key,
        disabled: !onPictureFormat || !pictureOnly,
        panel: 'insert',
        onToggle: () => setInsertDrop((v) => (v === key ? null : key)),
        icon,
        label,
        tip: label,
      })}
      {insertDrop === key && (
        <div className="rb-drop" onMouseDown={(e) => e.stopPropagation()}>
          {content}
        </div>
      )}
    </div>
  )
  const pickPicture = (patch: PictureFormatPatch) => {
    setInsertDrop(null)
    onPictureFormat?.(patch)
  }
  /** a keyed dropdown in the small (stacked row) or big form */
  const keyDrop = (
    key: InsertDropKey,
    small: boolean,
    icon: ReactNode,
    label: string,
    disabled: boolean,
    content: ReactNode,
    /** the shared color palette draws its own panel */
    palette = false,
  ) => (
    <div className="rb-drop-wrap">
      {dropTrigger({
        small,
        open: insertDrop === key,
        disabled,
        panel: 'insert',
        onToggle: () => setInsertDrop((v) => (v === key ? null : key)),
        icon,
        label,
        tip: label,
      })}
      {insertDrop === key && (
        <div
          className={palette ? 'rb-color-pop' : 'rb-drop'}
          data-keep-edit=""
          onMouseDown={(e) => e.stopPropagation()}
        >
          {content}
        </div>
      )}
    </div>
  )
  const shapeTextTarget = editing || contextElementType === 'textShape'
  const effectOptions = (text: boolean) =>
    onEffectOptions
      ? (pane: EffectPaneSection) => {
          setInsertDrop(null)
          onEffectOptions(pane, text)
        }
      : undefined
  const arrangeRows = (rows: ReadonlyArray<ArrangeEntry>, bare = false) => {
    const body = (
      <ArrangeRows
        rows={rows}
        state={arrange}
        onRun={(cmd, payload) => {
          setInsertDrop(null)
          onCommand(cmd, payload)
        }}
      />
    )
    return bare ? (
      body
    ) : (
      <div className="rb-menu rb-menu-wide" data-rb-menu="" onKeyDown={onMenuArrowKeys}>
        {body}
      </div>
    )
  }
  const arrangeRow = (cmd: string) => ARRANGE_ROWS.find((r) => r.cmd === cmd)!
  const colorStrings = {
    themeColors: t('ribbonThemeColorsSection'),
    standardColors: t('ribbonStandardColors'),
    moreColors: t('ribbonMoreColors'),
  }
  const isShapeStyle = (s: (typeof RIBBON_SHAPE_STYLES)[number]): boolean =>
    contextShapeFill?.toUpperCase() === s.fill &&
    toPickerHex(contextPictureStroke?.color)?.toUpperCase() === s.stroke &&
    (contextPictureStroke?.dashPreset ?? 'solid') === (s.dash ?? 'solid')
  const isStrokeDash = (dash: OutlineDash): boolean =>
    !!contextPictureStroke &&
    (dash === 'solid' ? !contextPictureStroke.dashPreset : contextPictureStroke.dashPreset === dash)
  const dashLabels: Record<OutlineDash, string> = {
    solid: t('ribbonLineSolid'),
    sysDot: t('ribbonLineDot'),
    dash: t('ribbonLineDash'),
    dashDot: t('ribbonLineDashDot'),
  }
  const shapeStyleControl = (small: boolean, enabled: boolean, label: string) => (
    <div className="rb-drop-wrap">
      {dropTrigger({
        small,
        open: shapeStyleOpen,
        disabled: !enabled,
        panel: 'shapeStyle',
        onToggle: () => setShapeStyleOpen((v) => !v),
        icon: small ? (
          <Sg name="quickStyles16" size={STACK_ICON} />
        ) : (
          <Sg name="quickStyles" size={BIG} />
        ),
        label,
        tip: t('ribbonShapeStyleTip'),
      })}
      {shapeStyleOpen && (
        <div
          className="rb-drop rb-menu rb-tiles rb-tiles-style"
          onMouseDown={(e) => e.stopPropagation()}
        >
          <ShapeStyleTiles
            styles={RIBBON_SHAPE_STYLES}
            isActive={isShapeStyle}
            onPreview={(s) => onPreviewStyle?.(s ? { kind: 'shapeStyle', preset: s } : null)}
            onPick={(s) => {
              onPreviewStyle?.(null)
              setShapeStyleOpen(false)
              onShapeStyle?.(s)
            }}
          />
        </div>
      )}
    </div>
  )
  const shapeFillControl = (small: boolean, enabled: boolean, label: string) => (
    <div className="rb-drop-wrap">
      {dropTrigger({
        small,
        open: shapeFillOpen,
        disabled: !enabled,
        panel: 'shapeFill',
        onToggle: () => setShapeFillOpen((v) => !v),
        icon: <Fl name="shapeFill" size={small ? STACK_ICON : BIG} />,
        label,
        tip: label,
      })}
      {shapeFillOpen && (
        <ShapeFillMenu
          currentFill={contextShapeFill ?? null}
          onPickFill={(fill) => onShapeFill?.(fill)}
          onPreviewFill={(fill) => onPreviewStyle?.(fill === null ? null : { kind: 'fill', fill })}
          onPickImage={onShapeFillImage}
          onMoreGradient={() => {
            if (!formatOpen) onToggleFormat()
          }}
          onClose={() => setShapeFillOpen(false)}
        />
      )}
    </div>
  )
  const shapeOutlineControl = (small: boolean, enabled: boolean, label: string) => (
    <div className="rb-drop-wrap">
      {dropTrigger({
        small,
        open: pictureBorderOpen,
        disabled: !enabled,
        panel: 'pictureBorder',
        onToggle: () => {
          pictureBorderDraft.current = null
          setPictureBorderOpen((v) => !v)
        },
        icon: <Fl name="shapeOutline" size={small ? STACK_ICON : BIG} />,
        label,
        tip: label,
      })}
      {pictureBorderOpen && (
        <div className="rb-drop rb-menu" onMouseDown={(e) => e.stopPropagation()}>
          <button
            className={`rb-none-row${!contextPictureStroke ? ' active' : ''}`}
            onMouseDown={(e) => e.preventDefault()}
            onClick={() => {
              setPictureBorderOpen(false)
              // A pending debounced color commit still holds the prior draft
              // in its closure and would re-apply the border after the clear
              if (pictureBorderTimer.current) {
                window.clearTimeout(pictureBorderTimer.current)
                pictureBorderTimer.current = null
              }
              pictureBorderDraft.current = null
              onPictureStroke?.(null)
            }}
          >
            {t('paneFormatNoOutline')}
          </button>
          <div className="rb-menu-sep" />
          <label className="rb-menu-input">
            <Mg name="moreColors" />
            {t('paneFormatOutlineColor')}
            <input
              type="color"
              defaultValue={toPickerHex(contextPictureStroke?.color) ?? '#000000'}
              onPointerDown={(e) => armColorInput(e.currentTarget)}
              onChange={(e) => commitPictureBorder({ color: e.target.value })}
            />
          </label>
          <div className="rb-menu-sep" />
          {[0.5, 1, 1.5, 2.25, 3, 4.5, 6].map((pt) => (
            <button
              key={pt}
              className={`rb-choice-row${contextPictureStroke?.widthPt === pt ? ' active' : ''}`}
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => {
                setPictureBorderOpen(false)
                commitPictureBorder({ widthPt: pt }, true)
              }}
            >
              {`${pt} pt`}
              <LinePreview widthPt={pt} />
            </button>
          ))}
          <div className="rb-menu-sep" />
          {OUTLINE_DASH_ORDER.map((dash) => (
            <button
              key={dash}
              className={`rb-choice-row${isStrokeDash(dash) ? ' active' : ''}`}
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => {
                setPictureBorderOpen(false)
                onPictureStroke?.({
                  color: toPickerHex(contextPictureStroke?.color) ?? '#000000',
                  widthPt: contextPictureStroke?.widthPt ?? 1,
                  dash,
                })
              }}
            >
              {dashLabels[dash]}
              <LinePreview dash={dash} />
            </button>
          ))}
        </div>
      )}
    </div>
  )
  const shapeSelected = contextElementType === 'shape' || contextElementType === 'textShape'
  const outlineTarget =
    shapeSelected ||
    contextElementType === 'picture' ||
    contextElementType === 'pictures' ||
    contextElementType === 'mixed'
  const homeShapeControls =
    tab === 'home' ? (
      <>
        {shapeStyleControl(true, shapeSelected && !!onShapeStyle, t('ribbonQuickStyles'))}
        {shapeFillControl(
          true,
          (shapeSelected || !!chartPickActive) && !!onShapeFill,
          t('ribbonShapeFill'),
        )}
        {shapeOutlineControl(true, outlineTarget && !!onPictureStroke, t('ribbonShapeOutline'))}
      </>
    ) : null
  const tabCtx: RibbonTabCtx = {
    homeShapeControls,
    insertDrop,
    onCommand,
    contextElementType,
    aiOpen,
    brushMode,
    arrange,
    canPaste,
    closePanels,
    curBulletChar,
    curAlign,
    curRtl,
    curTextFmt,
    onTextFmtChanged,
    textBody,
    textMarks,
    canConvertSmartArt,
    curFontFamily,
    curFontSizeMixed,
    curFontSizePt,
    currentSlide,
    deckEmpty,
    editing,
    formatOpen,
    hasBrushFormat,
    hasDoc,
    hasSelection,
    hasTextSelection,
    layouts,
    layoutSize,
    onAddSection,
    onAddSlide,
    onAddSlideWithLayout,
    onAiPreset,
    onNarrGenerate,
    onFilm,
    onAlign,
    onDirection,
    onArrange,
    onFlip,
    onCopy,
    onCut,
    onElementTextColor,
    onFindReplace,
    onFontFamily,
    onFontSize,
    onFormat,
    onFormatBrushClick,
    onFormatBrushDoubleClick,
    onPickShape,
    onInsertChart,
    onInsertField,
    onInsertIcon,
    onInsertImage,
    onInsertMedia,
    onInsertModel3d,
    onInsertSmartArt,
    onInsertTable,
    onInsertWordArt,
    onOpenZoom,
    hasSections,
    currentInSection,
    onNewComment,
    onOpenEquation,
    onInsertEquation,
    onEquationPress,
    onOpenHeaderFooter,
    onOpenLink,
    onParagraphFormat,
    onPreviewStyle,
    onPaste,
    onSetLayout,
    onSlideShow,
    onStrike,
    onTextColor,
    onTextToggle,
    onToggleAi,
    onToggleFormat,
    onToggleScreenRecord,
    recording,
    slideCount,
    zoom,
    arrangeOpen,
    colorOpen,
    commitFontDraft,
    commitSizeDraft,
    dropBig,
    fontDraft,
    setFontDraft,
    fmtBtn,
    fontOpen,
    iconColor,
    lastBulletColor,
    lastColor,
    layoutOpen,
    layoutPickOpen,
    lineSpacingOpen,
    onCustomBulletColor,
    onCustomTextColor,
    paraOpen,
    setArrangeOpen,
    setColorOpen,
    setFontOpen,
    setIconColor,
    setInsertDrop,
    setLastColor,
    setLayoutOpen,
    setLayoutPickOpen,
    setLineSpacingOpen,
    setParaOpen,
    setSizeDraft,
    setSizeOpen,
    setSlideShowFromStart,
    setSlideShowOpen,
    setTableDialogOpen,
    setTableHover,
    setTableOpen,
    sizeDraft,
    sizeOpen,
    slideShowFromStart,
    slideShowOpen,
    t,
    tableDialogOpen,
    tableHover,
    tableOpen,
  }

  const themeId = currentThemeId(themeScheme)
  /** a Design ▸ Themes card: "Aa" in the theme's heading font, its accents and name (document colours) */
  const themeCard = (tp: SlideThemePreset, inMenu = false) => (
    <button
      key={tp.id}
      className={`theme-card${tp.id === themeId ? ' active' : ''}`}
      aria-pressed={tp.id === themeId}
      disabled={!hasDoc}
      data-tip={t('ribbonApplyThemeTip', { name: themeDisplayName(tp, t) })}
      onClick={() => {
        if (inMenu) setInsertDrop(null)
        onApplyTheme(tp)
      }}
      style={{ background: `#${tp.colors.lt1}`, color: `#${tp.colors.dk1}` }}
    >
      <span className="theme-card-aa" style={{ fontFamily: tp.majorFont }}>
        Aa
      </span>
      <span className="theme-card-dots">
        {['accent1', 'accent2', 'accent3', 'accent4'].map((k) => (
          <span key={k} className="theme-card-dot" style={{ background: `#${tp.colors[k]}` }} />
        ))}
      </span>
      <span className="theme-card-name">{themeDisplayName(tp, t)}</span>
    </button>
  )

  return (
    <div className={`ribbon ${collapse.rootClass}`} ref={collapse.rootRef}>
      <div
        className={`ribbon-tabs ${IN_TAB ? '' : IS_MAC ? 'ribbon-tabs-mac' : 'ribbon-tabs-win'}${
          anyPanelOpen ? ' ribbon-tabs-nodrag' : ''
        }`}
        onDoubleClick={collapse.onTabsDoubleClick}
      >
        <RibbonAiButton
          state={collapse}
          open={aiOpen}
          tip={t('aiOpenAssistant')}
          disabled={locked}
          onToggle={() => onToggleAi()}
        />
        {!IS_MAC && (
          <div className="file-tab-wrap">
            <button
              className={`ribbon-tab ribbon-tab-file ${fileOpen ? 'open' : ''}`}
              onMouseDown={(e) => {
                e.stopPropagation()
                closeSiblingPanels(e, closePanels, 'file')
              }}
              onClick={() => setFileOpen((v) => !v)}
            >
              {t('ribbonTabFile')}
            </button>
            {fileOpen && (
              <div className="file-menu">
                <button
                  onClick={() => {
                    setFileOpen(false)
                    onOpen()
                  }}
                >
                  {t('ribbonFileOpen')} <span className="file-menu-key">Ctrl+O</span>
                </button>
                <button
                  disabled={!hasDoc}
                  onClick={() => {
                    setFileOpen(false)
                    onSave()
                  }}
                >
                  {t('ribbonFileSave')} <span className="file-menu-key">Ctrl+S</span>
                </button>
                <button
                  disabled={!hasDoc}
                  onClick={() => {
                    setFileOpen(false)
                    onSaveAs()
                  }}
                >
                  {t('ribbonFileSaveAs')} <span className="file-menu-key">Ctrl+Shift+S</span>
                </button>
                <button
                  disabled={!hasDoc}
                  onClick={() => {
                    setFileOpen(false)
                    onNameWithAi()
                  }}
                >
                  {t('aiNameFile')}
                </button>
                <button
                  disabled={!hasDoc}
                  onClick={() => {
                    setFileOpen(false)
                    onExportPdf()
                  }}
                >
                  {t('ribbonFileExportPdf')}
                </button>
                <button
                  disabled={!hasDoc}
                  onClick={() => {
                    setFileOpen(false)
                    onPrint()
                  }}
                >
                  {t('ribbonFilePrint')} <span className="file-menu-key">Ctrl+P</span>
                </button>
                <button
                  disabled={!hasDoc}
                  onClick={() => {
                    setFileOpen(false)
                    onExportImages()
                  }}
                >
                  {t('ribbonFileExportImages')}
                </button>
                <button
                  disabled={!hasDoc}
                  onClick={() => {
                    setFileOpen(false)
                    onExportImagesJpg()
                  }}
                >
                  {t('ribbonFileExportImagesJpg')}
                </button>
                <button
                  disabled={!hasDoc}
                  onClick={() => {
                    setFileOpen(false)
                    onExportVideo()
                  }}
                >
                  {t('ribbonFileExportVideo')}
                </button>
              </div>
            )}
          </div>
        )}
        <label
          className={`autosave-toggle ${autoSave ? 'on' : ''}`}
          data-tip={t('ribbonAutoSaveTip')}
        >
          <span className="autosave-text">{t('ribbonAutoSave')}</span>
          <span className="autosave-knob" />
          <input
            type="checkbox"
            aria-label={t('ribbonAutoSave')}
            checked={autoSave}
            onChange={(e) => onAutoSaveChange(e.target.checked)}
          />
        </label>
        <button
          className="qa-btn"
          data-tip={t('ribbonSaveTip')}
          aria-label={t('ribbonSaveTip')}
          disabled={!dirty}
          onClick={onSave}
        >
          <IconSave size={16} />
        </button>
        {/* onMouseDown+preventDefault like the format buttons: keep contentEditable focus so undo/redo reaches
            the active text edit. onClick with detail===0 covers keyboard activation (Enter/Space emit only click). */}
        <button
          className="qa-btn"
          data-tip={t('ribbonUndo')}
          aria-label={t('ribbonUndo')}
          disabled={!hasDoc || (!canUndo && !editing)}
          onMouseDown={(e) => {
            e.preventDefault()
            onUndo()
          }}
          onClick={(e) => {
            if (e.detail === 0) onUndo()
          }}
        >
          <IconUndo size={16} />
        </button>
        <button
          className="qa-btn"
          data-tip={t('ribbonRedo')}
          aria-label={t('ribbonRedo')}
          disabled={!hasDoc || (!canRedo && !editing)}
          onMouseDown={(e) => {
            e.preventDefault()
            onRedo()
          }}
          onClick={(e) => {
            if (e.detail === 0) onRedo()
          }}
        >
          <IconRedo size={16} />
        </button>
        <span className="qa-sep" aria-hidden="true" />
        <div className="ribbon-tab-scroller" ref={tabScrollRef}>
          {TABS.filter((tb) => tb !== 'file').map((tb) => (
            <button
              key={tb}
              className={`ribbon-tab ${collapse.tabClass(tab === tb)}`}
              data-tip={collapse.tabTip(tab === tb)}
              // a tab never takes focus: the text or cell being edited stays open
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => {
                collapse.onTabPress(tab === tb)
                setTab(tb)
                setFileOpen(false)
              }}
            >
              {t(TAB_LABEL[tb])}
            </button>
          ))}
          {contextTabs.map((ctxTab) => (
            <button
              key={ctxTab}
              className={`ribbon-tab ribbon-tab-context ${collapse.tabClass(tab === ctxTab)}`}
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => {
                collapse.onTabPress(tab === ctxTab)
                setTab(ctxTab)
              }}
              data-tip={collapse.tabTip(tab === ctxTab) ?? t(TAB_LABEL[ctxTab])}
            >
              {t(TAB_LABEL[ctxTab])}
            </button>
          ))}
        </div>
        <span className="ribbon-tabs-spacer" />
      </div>

      <RibbonAiCard rb={tabCtx} locked={locked} />
      <div className="ribbon-body" data-ribbon-body={tab} ref={bodyRef} inert={locked}>
        {tab === 'home' ? (
          <RibbonHomeTab rb={tabCtx} />
        ) : tab === 'insert' ? (
          <RibbonInsertTab rb={tabCtx} />
        ) : tab === 'draw' ? (
          <RibbonDrawTab
            hasDoc={hasDoc}
            tool={inkTool}
            onTool={onInkTool}
            presets={inkPresets}
            activeId={inkActiveId}
            onPresets={onInkPresets}
            onActivate={onInkActivate}
            eraser={inkEraser}
            onCommand={onCommand}
            panel={penPanel}
            setPanel={setPenPanel}
            closePanels={closePanels}
          />
        ) : tab === 'design' ? (
          <>
            {/* Design ▸ Themes in the Docs gallery frame:
                a white frame, the ⌄ at its end opening every theme */}
            <Group
              label={t('ribbonGroupThemes')}
              groupId="designThemes"
              icon={<Og name="designThemes" size={BIG} />}
            >
              <GalleryFrame
                className="rb-theme-frame"
                visible={THEME_STRIP}
                least={4}
                cards={THEME_PRESETS.map((tp) => themeCard(tp))}
                moreLabel={t('ribbonGroupThemes')}
                moreOpen={insertDrop === 'themesMore'}
                moreDisabled={!hasDoc}
                onMoreMouseDown={(e) => {
                  e.stopPropagation()
                  closeSiblingPanels(e, closePanels, 'insert')
                }}
                onMore={() => setInsertDrop((v) => (v === 'themesMore' ? null : 'themesMore'))}
                menu={
                  insertDrop === 'themesMore' && (
                    <div
                      className="rb-drop rb-gallery-menu rb-theme-menu"
                      onMouseDown={(e) => e.stopPropagation()}
                    >
                      <div className="rb-drop-title">{t('ribbonGroupThemes')}</div>
                      <div className="rb-gallery-menu-grid">
                        {THEME_PRESETS.map((tp) => themeCard(tp, true))}
                      </div>
                    </div>
                  )
                }
              />
            </Group>
            {/* Design ▸ Variants: one big menu button, as PowerPoint 16.118 has it;
                the menu is our variant swatches. The group stays hidden
                when the deck has no theme colour scheme. */}
            {variants.length > 0 && (
              <>
                <div className="ribbon-sep" />
                <Group label={t('ribbonGroupVariants')} groupId="designVariants">
                  {dropBig(
                    'variants',
                    <Sg name="variants" size={BIG} />,
                    t('ribbonGroupVariants'),
                    t('ribbonGroupVariants'),
                    <div className="rb-menu variant-gallery" role="menu">
                      {variants.map((v, i) => (
                        <button
                          key={schemeKey(v)}
                          role="menuitemradio"
                          aria-checked={!!themeScheme && sameColors(v, themeScheme)}
                          className={`variant-card ${themeScheme && sameColors(v, themeScheme) ? 'active' : ''}`}
                          aria-label={t('ribbonVariantTip', { n: i + 1 })}
                          data-tip={t('ribbonVariantTip', { n: i + 1 })}
                          onClick={() => {
                            setInsertDrop(null)
                            onApplyVariant(v)
                          }}
                        >
                          <VariantSwatch scheme={v} />
                        </button>
                      ))}
                    </div>,
                  )}
                </Group>
              </>
            )}
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupCustomize')} groupId="designCustomize">
              <div className="rb-drop-wrap">
                <button
                  className={`rb-big ${slideSizeOpen ? 'active' : ''}`}
                  disabled={!hasDoc}
                  onMouseDown={(e) => {
                    e.stopPropagation()
                    closeSiblingPanels(e, closePanels, 'slideSize')
                  }}
                  onClick={() => {
                    if (!slideSizeOpen) void getSlideSize().then(setDeckSize)
                    setSlideSizeOpen((v) => !v)
                  }}
                  data-tip={t('ribbonSlideSizeTip')}
                >
                  <span className="rb-big-icon">
                    <Sg name="slideSize" size={BIG} />
                    <RbCaret />
                  </span>
                  <span>{t('ribbonSlideSize')}</span>
                </button>
                {slideSizeOpen && (
                  <div className="rb-drop rb-menu" onMouseDown={(e) => e.stopPropagation()}>
                    {SLIDE_SIZE_ORDER.map((key) => (
                      <button
                        key={key}
                        className={`rb-choice-row${deckSize && matchSlideSizePreset(deckSize) === key ? ' active' : ''}`}
                        onClick={() => {
                          setSlideSizeOpen(false)
                          // a preset keeps the deck's orientation
                          const { cx, cy } = presetSize(key, !!deckSize && isPortrait(deckSize))
                          onSlideSize(cx, cy)
                        }}
                      >
                        <Mg name={SLIDE_SIZE_ROWS[key].glyph} />
                        {t(SLIDE_SIZE_ROWS[key].label)}
                      </button>
                    ))}
                    <div className="rb-menu-sep" />
                    {(
                      [
                        [false, t('ribbonSlideSizeLandscape')],
                        [true, t('ribbonSlideSizePortrait')],
                      ] as const
                    ).map(([portrait, label]) => (
                      <button
                        key={label}
                        className={`rb-choice-row${deckSize && isPortrait(deckSize) === portrait ? ' active' : ''}`}
                        disabled={!deckSize}
                        onClick={() => {
                          setSlideSizeOpen(false)
                          if (deckSize && isPortrait(deckSize) !== portrait)
                            onSlideSize(deckSize.cy, deckSize.cx)
                        }}
                      >
                        <Mg name={portrait ? 'sizePortrait' : 'sizeLandscape'} />
                        {label}
                      </button>
                    ))}
                    <div className="rb-menu-sep" />
                    <button
                      onClick={() => {
                        setSlideSizeOpen(false)
                        onCustomSlideSize()
                      }}
                    >
                      <Mg name="sizeCustom" />
                      {t('ribbonSlideSizeCustom')}
                    </button>
                    <button
                      className={
                        deckSize &&
                        defaultNewSlideSize()?.cx === deckSize.cx &&
                        defaultNewSlideSize()?.cy === deckSize.cy
                          ? 'active'
                          : ''
                      }
                      disabled={!deckSize}
                      onClick={() => {
                        setSlideSizeOpen(false)
                        if (deckSize) saveDefaultNewSlideSize(deckSize)
                      }}
                    >
                      <Mg name="sizeDefault" />
                      {t('ribbonSlideSizeUseForNew')}
                    </button>
                  </div>
                )}
              </div>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupBackground')}>
              <button
                className="rb-big"
                disabled={!hasDoc}
                onClick={onFormatBackground}
                data-tip={t('ribbonFormatBackgroundTip')}
              >
                <span className="rb-big-icon">
                  <Og name="designPageColor" size={BIG} />
                </span>
                <span>{t('ribbonFormatBackground')}</span>
              </button>
            </Group>
          </>
        ) : tab === 'transitions' ? (
          <>
            <Group label={t('ribbonPreview')}>
              <button
                className="rb-big"
                disabled={!hasDoc || transition === 'none'}
                onClick={() => onCommand('preview-transition')}
                data-tip={t('ribbonTransPreviewTip')}
              >
                <span className="rb-big-icon">
                  <Sg name="preview" size={BIG} />
                </span>
                <span>{t('ribbonPreview')}</span>
              </button>
            </Group>
            <div className="ribbon-sep" />
            {/* the transitions in the Docs gallery frame:
                PowerPoint's first ones on the row, the ⌄ at its end opening all */}
            <Group label={t('ribbonGroupTransitionToThis')} groupId="transGallery">
              <GalleryFrame
                className="rb-trans-frame"
                visible={TRANS_STRIP}
                least={3}
                pinned={TRANSITION_KINDS.indexOf(transition)}
                cards={TRANSITION_KINDS.map((kind) => transButton(kind))}
                moreLabel={t('ribbonTransMore')}
                moreOpen={insertDrop === 'transMore'}
                moreDisabled={!hasDoc}
                onMoreMouseDown={(e) => {
                  e.stopPropagation()
                  closeSiblingPanels(e, closePanels, 'insert')
                }}
                onMore={() => setInsertDrop((v) => (v === 'transMore' ? null : 'transMore'))}
                menu={
                  insertDrop === 'transMore' && (
                    <div
                      className="rb-drop rb-trans-gallery"
                      onMouseDown={(e) => e.stopPropagation()}
                    >
                      {(
                        Object.keys(TRANSITION_GALLERY) as Array<keyof typeof TRANSITION_GALLERY>
                      ).map((category) => (
                        <React.Fragment key={category}>
                          <div className="rb-drop-title">
                            {t(TRANSITION_CATEGORY_LABEL[category])}
                          </div>
                          <div className="rb-trans-grid">
                            {TRANSITION_GALLERY[category].map(transButton)}
                          </div>
                        </React.Fragment>
                      ))}
                    </div>
                  )
                }
              />
            </Group>
            <Group label={t('ribbonEffectOptions')}>
              {dropBig(
                'transEffect',
                <Sg name="effectOptions" size={BIG} />,
                t('ribbonEffectOptions'),
                t('ribbonEffectOptions'),
                <div className="rb-menu">
                  {transitionVariantsOf(transition).map((variant) => (
                    <button
                      key={variant}
                      className={transitionInfo.variant === variant ? 'active' : ''}
                      onClick={() => {
                        onTransitionOptions({ variant })
                        setInsertDrop(null)
                      }}
                    >
                      <MenuGlyph glyph={transitionVariantGlyph(variant)} />
                      {t(TRANSITION_VARIANT_LABEL[variant])}
                    </button>
                  ))}
                </div>,
                !hasDoc || transitionVariantsOf(transition).length === 0,
              )}
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupTiming')} icon={<Sg name="rehearseTimings" size={BIG} />}>
              {/* PowerPoint's order: Duration on the first row, Sound under it */}
              <div className="rb-anim-timing rb-trans-timing">
                <label>
                  {t('ribbonAnimDuration')}
                  <input
                    key={`tdur-${currentSlide}-${transition}-${transitionInfo.durationMs ?? ''}`}
                    type="number"
                    min={0}
                    step={0.25}
                    disabled={!hasDoc || transitionSeconds == null}
                    defaultValue={transitionSeconds ?? ''}
                    onBlur={(e) => {
                      const ms = Math.round(parseFloat(e.target.value) * 1000)
                      if (Number.isFinite(ms) && ms >= 0 && ms / 1000 !== Number(transitionSeconds))
                        onTransitionOptions({ durationMs: ms })
                    }}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter') (e.target as HTMLInputElement).blur()
                    }}
                  />
                  {t('ribbonSecondsUnit')}
                </label>
                <label>
                  {t('ribbonTransSound')}
                  <Dropdown
                    disabled={!hasDoc}
                    ariaLabel={t('ribbonTransSound')}
                    value={transitionSound.kind === 'file' ? 'current' : transitionSound.kind}
                    options={[
                      ...(transitionSound.kind === 'file'
                        ? [
                            {
                              value: 'current' as const,
                              label: transitionSoundLabel(transitionSound.name),
                            },
                          ]
                        : []),
                      { value: 'none' as const, label: t('ribbonTransSoundNone') },
                      { value: 'stop' as const, label: t('ribbonTransSoundStop') },
                      { value: 'other' as const, label: t('ribbonTransSoundOther') },
                      // a loop belongs to a sound: without one there is nothing to offer
                      ...(transitionSound.kind === 'file'
                        ? [
                            {
                              value: 'loop' as const,
                              label: t('ribbonTransSoundLoop'),
                              // the tick is Docs' IconCheck (MenuCheck), not a "✓" character
                              render: (
                                <span className="rb-sound-loop">
                                  <span className="rb-sound-loop-check" aria-hidden>
                                    {transitionSound.loop && <MenuCheck size={14} />}
                                  </span>
                                  {t('ribbonTransSoundLoop')}
                                </span>
                              ),
                            },
                          ]
                        : []),
                    ]}
                    onPick={(choice) => {
                      if (choice === 'loop') {
                        onTransitionSound({
                          loop: !(transitionSound.kind === 'file' && transitionSound.loop),
                        })
                      } else if (choice !== 'current') onTransitionSound(choice)
                    }}
                  />
                </label>
              </div>
              <div className="rb-anim-timing rb-trans-timing">
                <RbCheck
                  label={t('ribbonOnMouseClick')}
                  on={transitionInfo.advanceOnClick}
                  disabled={!hasDoc}
                  title={t('ribbonOnMouseClick')}
                  onClick={() =>
                    onTransitionOptions({ advanceOnClick: !transitionInfo.advanceOnClick })
                  }
                />
                <div className="rb-trans-row">
                  <RbCheck
                    label={t('ribbonAdvanceAfter')}
                    on={transitionInfo.advanceMs != null}
                    disabled={!hasDoc}
                    title={t('ribbonAdvanceAfter')}
                    onClick={() =>
                      onTransitionOptions({
                        advanceMs: transitionInfo.advanceMs == null ? 0 : null,
                      })
                    }
                  />
                  <input
                    key={`tadv-${currentSlide}-${transitionInfo.advanceMs ?? ''}`}
                    type="number"
                    min={0}
                    step={0.5}
                    disabled={!hasDoc}
                    defaultValue={
                      transitionInfo.advanceMs == null
                        ? ''
                        : (transitionInfo.advanceMs / 1000).toFixed(2)
                    }
                    onBlur={(e) => {
                      const ms = Math.round(parseFloat(e.target.value) * 1000)
                      if (Number.isFinite(ms) && ms >= 0 && ms !== transitionInfo.advanceMs)
                        onTransitionOptions({ advanceMs: ms })
                    }}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter') (e.target as HTMLInputElement).blur()
                    }}
                  />
                  {t('ribbonSecondsUnit')}
                </div>
              </div>
              <button
                className="rb-big"
                disabled={!hasDoc}
                onClick={onTransitionApplyAll}
                data-tip={t('ribbonTransApplyAllTip')}
              >
                <span className="rb-big-icon">
                  <Sg name="applyAll" size={BIG} />
                </span>
                <span>{t('ribbonApplyToAll')}</span>
              </button>
            </Group>
          </>
        ) : tab === 'animations' ? (
          <>
            <Group label={t('ribbonPreview')}>
              <div className="rb-drop-wrap">
                <button
                  className="rb-big rb-split"
                  disabled={!hasDoc}
                  // nothing to play on this slide: the button opens its menu,
                  // where AutoPreview can still be set
                  aria-haspopup={animCount === 0 ? 'menu' : undefined}
                  aria-expanded={animCount === 0 ? insertDrop === 'animPreview' : undefined}
                  onMouseDown={(e) => {
                    if (animCount > 0) return
                    e.stopPropagation()
                    closeSiblingPanels(e, closePanels, 'insert')
                  }}
                  onClick={() => {
                    if (animCount > 0) onAnimPreview()
                    else setInsertDrop((v) => (v === 'animPreview' ? null : 'animPreview'))
                  }}
                  data-tip={t('ribbonAnimPreviewTip')}
                >
                  <span className="rb-big-icon">
                    <span className="rb-split-main">
                      <Sg name="previewAnimation" size={BIG} />
                    </span>
                    <span
                      className={`rb-caret-hit${insertDrop === 'animPreview' ? ' active' : ''}`}
                      onMouseDown={(e) => {
                        e.stopPropagation()
                        closeSiblingPanels(e, closePanels, 'insert')
                      }}
                      onClick={(e) => {
                        e.stopPropagation()
                        setInsertDrop((v) => (v === 'animPreview' ? null : 'animPreview'))
                      }}
                    >
                      <RbCaret />
                    </span>
                  </span>
                  <span>{t('ribbonPreview')}</span>
                </button>
                {insertDrop === 'animPreview' && (
                  <div className="rb-drop" onMouseDown={(e) => e.stopPropagation()}>
                    <div className="rb-menu" role="menu">
                      <button
                        role="menuitem"
                        disabled={animCount === 0}
                        onClick={() => {
                          onAnimPreview()
                          setInsertDrop(null)
                        }}
                      >
                        <Mg name="preview" />
                        {t('ribbonPreview')}
                      </button>
                      <button
                        role="menuitemcheckbox"
                        aria-checked={autoPreview}
                        className={autoPreview ? 'active' : ''}
                        onClick={() => {
                          onToggleAutoPreview()
                          setInsertDrop(null)
                        }}
                      >
                        <Mg name="autoPreview" />
                        {t('ribbonAutoPreview')}
                      </button>
                    </div>
                  </div>
                )}
              </div>
            </Group>
            <div className="ribbon-sep" />
            {(
              [
                ['entr', 'animEntr'],
                ['emph', 'animEmph'],
                ['exit', 'animExit'],
                // PowerPoint offers the media effects only for a video or sound
                ...(selectionIsMedia ? ([['media', 'animMedia']] as const) : []),
              ] as const
            ).map(([cls, groupId], i) => (
              <React.Fragment key={cls}>
                {i > 0 && <div className="ribbon-sep" />}
                {/* each effect class in the Docs gallery frame:
                    the row shows the class's first effects, the ⌄ opens all of them; the
                    effect in use pages into view */}
                <Group label={t(ANIM_CLS_TITLE[cls])} groupId={groupId}>
                  {cls === 'media' ? (
                    animGalleryStrip(cls, galleryAnimEffect, selectionAnimText).map((a) =>
                      animButton(cls, a),
                    )
                  ) : (
                    <GalleryFrame
                      className="rb-anim-frame"
                      visible={ANIM_CARDS}
                      least={2}
                      pinned={animGalleryFor(cls, selectionAnimText)
                        .flatMap((section) => section.entries)
                        .findIndex((a) => a.kind === galleryAnimEffect)}
                      cards={animGalleryFor(cls, selectionAnimText)
                        .flatMap((section) => section.entries)
                        .map((a) => animButton(cls, a))}
                      moreLabel={t(ANIM_CLS_TITLE[cls])}
                      moreData={{ 'data-anim-more': cls }}
                      moreOpen={insertDrop === `animMore-${cls}`}
                      moreDisabled={!hasDoc || !canPickAnim}
                      onMoreMouseDown={(e) => {
                        e.stopPropagation()
                        closeSiblingPanels(e, closePanels, 'insert')
                      }}
                      onMore={() =>
                        setInsertDrop((v) => (v === `animMore-${cls}` ? null : `animMore-${cls}`))
                      }
                      menu={
                        insertDrop === `animMore-${cls}` && (
                          <div
                            className="rb-drop rb-trans-gallery rb-anim-gallery"
                            data-anim-gallery={cls}
                            onMouseDown={(e) => e.stopPropagation()}
                          >
                            {animGalleryFor(cls, selectionAnimText).map((section, si) => (
                              <React.Fragment key={si}>
                                {section.title && (
                                  <div className="rb-drop-title">{t(section.title)}</div>
                                )}
                                <div className="rb-trans-grid">
                                  {section.entries.map((a) => animButton(cls, a, true))}
                                </div>
                              </React.Fragment>
                            ))}
                          </div>
                        )
                      }
                    />
                  )}
                </Group>
              </React.Fragment>
            ))}
            <div className="ribbon-sep" />
            <Group label={t('ribbonPathAnimation')} groupId="motionPaths">
              <div className="rb-drop-wrap">
                <button
                  className={`rb-big ${insertDrop === 'animMore-path' ? 'active' : ''}`}
                  disabled={!hasDoc || !canPickAnim}
                  data-anim-more="path"
                  data-tip={t('ribbonPathAnimation')}
                  onMouseDown={(e) => {
                    e.stopPropagation()
                    closeSiblingPanels(e, closePanels, 'insert')
                  }}
                  onClick={() =>
                    setInsertDrop((v) => (v === 'animMore-path' ? null : 'animMore-path'))
                  }
                >
                  <span className="rb-big-icon rb-anim-glyph rb-anim-path">
                    <Sg name="pathAnimation" size={BIG} />
                    <RbCaret />
                  </span>
                  <span>{t('ribbonPathAnimation')}</span>
                </button>
                {insertDrop === 'animMore-path' && (
                  <div
                    className="rb-drop rb-trans-gallery rb-anim-gallery"
                    data-anim-gallery="path"
                    onMouseDown={(e) => e.stopPropagation()}
                  >
                    <div className="rb-drop-title">{t('ribbonPathCatCustom')}</div>
                    <div className="rb-trans-grid">
                      {MOTION_PATH_CUSTOM.map((c) => (
                        <button
                          key={c.kind}
                          className={`rb-big${pathDrawing === c.kind ? ' active' : ''}`}
                          disabled={!onDrawMotionPath}
                          data-anim-path-draw={c.kind}
                          onClick={() => {
                            onDrawMotionPath?.(c.kind)
                            setInsertDrop(null)
                          }}
                          data-tip={t(c.label)}
                        >
                          <span className="rb-big-icon rb-anim-glyph rb-anim-path">
                            <MotionPathIcon path={c.icon} size={BIG} />
                          </span>
                          <span>{t(c.label)}</span>
                        </button>
                      ))}
                    </div>
                    {MOTION_PATH_GALLERY.map((section) => (
                      <React.Fragment key={section.title}>
                        <div className="rb-drop-title">{t(section.title)}</div>
                        <div className="rb-trans-grid">{section.entries.map(pathFamilyButton)}</div>
                      </React.Fragment>
                    ))}
                  </div>
                )}
              </div>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupAdvancedAnim')} groupId="animAdvanced">
              {dropBig(
                'addanim',
                <Sg name="addAnimation" size={BIG} />,
                t('ribbonAddAnimation'),
                t('ribbonAddAnimationTip'),
                <div className="rb-menu rb-anim-menu">
                  {(
                    [
                      'entr',
                      'emph',
                      'exit',
                      ...(selectionIsMedia ? (['media'] as const) : []),
                    ] as const
                  ).map((cls) => (
                    <React.Fragment key={cls}>
                      <div className="rb-drop-title">{t(ANIM_CLS_TITLE[cls])}</div>
                      {animGalleryFor(cls, selectionAnimText)
                        .flatMap((section) => section.entries)
                        .map((a) => (
                          <button
                            key={a.kind}
                            data-anim-add={a.kind}
                            onClick={() => {
                              onAddAnimation(a.kind)
                              setInsertDrop(null)
                            }}
                          >
                            <span className={`rb-anim-glyph rb-anim-${cls}`}>
                              <WordGlyph glyph={animEffectGlyph(a.kind)} size={16} />
                            </span>
                            {t(a.label)}
                          </button>
                        ))}
                    </React.Fragment>
                  ))}
                </div>,
                !hasDoc || !canPickAnim,
              )}
              {dropBig(
                'animEffect',
                <Sg name="effectOptionsAnimation" size={BIG} />,
                t('ribbonEffectOptions'),
                t('ribbonEffectOptions'),
                <div className="rb-menu" data-anim-effect-options>
                  {animPathFamily && (
                    <>
                      <div className="rb-drop-title">{t(animPathFamily.heading)}</div>
                      {animPathFamily.variants.map((mp) => (
                        <button
                          key={mp.id}
                          data-anim-path={mp.id}
                          className={timingAnim?.pathPreset === mp.id ? 'active' : ''}
                          onClick={() => {
                            onAnimMotionPath(mp.path)
                            setInsertDrop(null)
                          }}
                        >
                          <span className="rb-menu-glyph" aria-hidden="true">
                            <MotionPathIcon path={mp.path} size={16} />
                          </span>
                          {t(mp.label)}
                        </button>
                      ))}
                      <div className="rb-menu-sep" />
                    </>
                  )}
                  {animIsPath && (
                    <>
                      <div className="rb-drop-title">{t('ribbonPathHeadOrigin')}</div>
                      {([true, false] as const).map((locked) => (
                        <button
                          key={String(locked)}
                          data-anim-path-origin={locked ? 'locked' : 'unlocked'}
                          className={!!timingAnim?.pathLocked === locked ? 'active' : ''}
                          onClick={() => {
                            onAnimPathLocked(locked)
                            setInsertDrop(null)
                          }}
                        >
                          <Mg name={locked ? 'pathLocked' : 'pathUnlocked'} />
                          {t(locked ? 'ribbonPathLocked' : 'ribbonPathUnlocked')}
                        </button>
                      ))}
                      <div className="rb-menu-sep" />
                      <div className="rb-drop-title">{t('ribbonPathHeadPath')}</div>
                      <button
                        data-anim-path-edit
                        className={animPathEditing ? 'active' : ''}
                        onClick={() => {
                          onAnimEditPath()
                          setInsertDrop(null)
                        }}
                      >
                        <Mg name="editPoints" />
                        {t('appCtxEditPoints')}
                      </button>
                      <button
                        data-anim-path-reverse
                        onClick={() => {
                          onAnimReversePath()
                          setInsertDrop(null)
                        }}
                      >
                        <Mg name="pathReverse" />
                        {t('ribbonPathReverse')}
                      </button>
                      {animHasText && <div className="rb-menu-sep" />}
                    </>
                  )}
                  {animOptions.map((group, i) => (
                    <React.Fragment key={group.id}>
                      <div className="rb-drop-title">{t(group.title)}</div>
                      {group.rows.map((row) => (
                        <button
                          key={row.id}
                          data-anim-option={`${group.id}:${row.id}`}
                          className={row.active ? 'active' : ''}
                          onClick={() => {
                            onAnimTiming(row.patch)
                            setInsertDrop(null)
                          }}
                        >
                          <MenuGlyph glyph={animOptionGlyph(row)} />
                          {row.label ? t(row.label) : row.text}
                        </button>
                      ))}
                      {(animHasText || i < animOptions.length - 1) && (
                        <div className="rb-menu-sep" />
                      )}
                    </React.Fragment>
                  ))}
                  {animHasText && (
                    <>
                      <div className="rb-drop-title">{t('ribbonEffectSequence')}</div>
                      {(
                        [
                          ['asOne', 'ribbonSeqAsOneObject', 'seqOne'],
                          ['allAtOnce', 'ribbonSeqAllAtOnce', 'seqAll'],
                          ['byParagraph', 'ribbonAnimByPara', 'seqParagraph'],
                        ] as const
                      ).map(([mode, label, glyph]) => (
                        <button
                          key={mode}
                          className={animSequence === mode ? 'active' : ''}
                          onClick={() => {
                            onAnimSequence(mode)
                            setInsertDrop(null)
                          }}
                        >
                          <Mg name={glyph} />
                          {t(label)}
                        </button>
                      ))}
                    </>
                  )}
                </div>,
                !hasDoc || (animOptions.length === 0 && !animHasText && !animIsPath),
              )}
              <button
                className={`rb-big ${animPaneOpen ? 'active' : ''}`}
                disabled={!hasDoc}
                onClick={onToggleAnimPane}
                data-tip={t('ribbonAnimPaneTip')}
                data-fit-row
              >
                <span className="rb-big-icon">
                  <Sg name="animPane" size={BIG} />
                </span>
                <span>{t('ribbonAnimPane')}</span>
              </button>
              {dropBig(
                'animTrigger',
                <Sg name="trigger" size={BIG} />,
                t('ribbonAnimTrigger'),
                t('ribbonAnimTrigger'),
                <TriggerMenu
                  current={timingMixed?.triggerId ? null : (timingAnim?.triggerId ?? null)}
                  listObjects={onListObjects}
                  onPick={(id) => {
                    onAnimTrigger(id)
                    setInsertDrop(null)
                  }}
                />,
                !hasDoc || !timingAnim || animClassOf(timingAnim.effect) === 'media',
                true,
              )}
              <button
                className={`rb-big ${animPainterOn ? 'active' : ''}`}
                disabled={!hasDoc || !canPaintAnimation}
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => onCommand('animation-painter')}
                data-tip={t('ribbonAnimPainterTip')}
                data-fit-row
              >
                <span className="rb-big-icon">
                  <Sg name="animPainter" size={BIG} />
                </span>
                <span>{t('ribbonAnimPainter')}</span>
              </button>
            </Group>
            <div className="ribbon-sep" />
            <Group
              label={t('ribbonGroupTiming')}
              groupId="animTiming"
              icon={<Sg name="rehearseTimings" size={BIG} />}
            >
              <div className="rb-anim-timing">
                <label>
                  {t('ribbonAnimStart')}
                  <Dropdown
                    disabled={!timingAnim}
                    value={timingMixed?.trigger ? '' : (timingAnim?.trigger ?? 'onClick')}
                    tip={t('ribbonAnimTriggerTip')}
                    options={(
                      [
                        ['onClick', t('ribbonAnimOnClick')],
                        ['withPrev', t('ribbonAnimWithPrev')],
                        ['afterPrev', t('ribbonAnimAfterPrev')],
                      ] as const
                    ).map(([k, label]) => ({ value: k, label }))}
                    onPick={(trigger) => trigger && onAnimTiming({ trigger })}
                  />
                </label>
                <label>
                  {t('ribbonAnimDuration')}
                  <input
                    key={`dur-${timingAnim?.sourceId ?? ''}-${timingMixed?.durationMs ? 'mixed' : (timingAnim?.durationMs ?? '')}`}
                    type="number"
                    min={0}
                    step={0.1}
                    disabled={!timingAnim}
                    defaultValue={
                      timingAnim && !timingMixed?.durationMs
                        ? (timingAnim.durationMs / 1000).toFixed(2)
                        : ''
                    }
                    onBlur={(e) => {
                      const v = parseFloat(e.target.value)
                      if (
                        timingAnim &&
                        Number.isFinite(v) &&
                        (timingMixed?.durationMs || Math.round(v * 1000) !== timingAnim.durationMs)
                      )
                        onAnimTiming({ durationMs: Math.max(0, Math.round(v * 1000)) })
                    }}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter') (e.target as HTMLInputElement).blur()
                    }}
                    title={t('ribbonAnimDurationTip')}
                  />
                  {t('ribbonSecondsUnit')}
                </label>
                <label>
                  {t('ribbonAnimDelay')}
                  <input
                    key={`delay-${timingAnim?.sourceId ?? ''}-${timingMixed?.delayMs ? 'mixed' : (timingAnim?.delayMs ?? '')}`}
                    type="number"
                    min={0}
                    step={0.1}
                    disabled={!timingAnim}
                    defaultValue={
                      timingAnim && !timingMixed?.delayMs
                        ? (timingAnim.delayMs / 1000).toFixed(2)
                        : ''
                    }
                    onBlur={(e) => {
                      const v = parseFloat(e.target.value)
                      if (
                        timingAnim &&
                        Number.isFinite(v) &&
                        (timingMixed?.delayMs || Math.round(v * 1000) !== timingAnim.delayMs)
                      )
                        onAnimTiming({ delayMs: Math.max(0, Math.round(v * 1000)) })
                    }}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter') (e.target as HTMLInputElement).blur()
                    }}
                    title={t('ribbonAnimDelayTip')}
                  />
                  {t('ribbonSecondsUnit')}
                </label>
              </div>
            </Group>
          </>
        ) : tab === 'slideShow' ? (
          <>
            <Group label={t('ribbonGroupStartShow')} groupId="showStart">
              <button
                className="rb-big"
                disabled={!hasDoc}
                onClick={() => onSlideShow(true)}
                data-tip={t('ribbonFromBeginningTip')}
              >
                <span className="rb-big-icon">
                  <Sg name="playFromStart" size={BIG} />
                </span>
                <span>{t('ribbonFromBeginning')}</span>
              </button>
              <button
                className="rb-big"
                disabled={!hasDoc}
                onClick={() => onSlideShow(false)}
                data-tip={t('ribbonFromCurrentTip')}
              >
                <span className="rb-big-icon">
                  <Sg name="playFromCurrent" size={BIG} />
                </span>
                <span>{t('ribbonFromCurrent')}</span>
              </button>
              <button
                className="rb-big"
                disabled={!hasDoc}
                onClick={() => onPresenterView(true)}
                data-tip={t('ribbonPresenterViewTip')}
              >
                <span className="rb-big-icon">
                  <Sg name="presenterView" size={BIG} />
                </span>
                <span>{t('ribbonPresenterView')}</span>
              </button>
              <button
                className="rb-big"
                disabled={!hasDoc}
                onClick={onCustomShow}
                data-tip={t('ribbonCustomShowTip')}
                data-fit-row
              >
                <span className="rb-big-icon">
                  <Sg name="customShow" size={BIG} />
                </span>
                <span>{t('ribbonCustomShow')}</span>
              </button>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupSetUp')} groupId="showSetUp">
              <button
                className="rb-big"
                disabled={!hasDoc}
                onClick={() => onCommand('set-up-show')}
                data-tip={t('ribbonSetUpShowTip')}
              >
                <span className="rb-big-icon">
                  <Sg name="setUpShow" size={BIG} />
                </span>
                <span>{t('ribbonSetUpShow')}</span>
              </button>
              <button
                className={`rb-big ${currentHidden ? 'active' : ''}`}
                disabled={!hasDoc}
                onClick={onToggleHidden}
                data-tip={currentHidden ? t('ribbonUnhideSlideTip') : t('ribbonHideSlideTip')}
                data-fit-row
              >
                <span className="rb-big-icon">
                  <Sg name="hideSlide" size={BIG} />
                </span>
                <span>{t('ribbonHideSlide')}</span>
              </button>
              <button
                className="rb-big"
                disabled={!hasDoc}
                onClick={onRehearse}
                data-tip={t('ribbonRehearseTip')}
                data-fit-row
              >
                <span className="rb-big-icon">
                  <Sg name="rehearseTimings" size={BIG} />
                </span>
                <span>{t('ribbonRehearse')}</span>
              </button>
              <div className="rb-drop-wrap" data-fit-row>
                <button
                  className={`rb-big${recordOpen ? ' active' : ''}`}
                  disabled={!hasDoc}
                  onMouseDown={(e) => closeSiblingPanels(e, closePanels, 'record')}
                  onClick={() => setRecordOpen((v) => !v)}
                  data-tip={t('ribbonRecordTip')}
                  aria-haspopup="menu"
                  aria-expanded={recordOpen}
                >
                  {/* it opens a menu, so it draws the ⌄ like every other menu button */}
                  <span className="rb-big-icon">
                    <Sg name="recordNarration" size={BIG} />
                    <RbCaret />
                  </span>
                  <span>{t('ribbonRecord')}</span>
                </button>
                {recordOpen && (
                  <div className="rb-drop rb-menu" onMouseDown={(e) => e.stopPropagation()}>
                    <button
                      onClick={() => {
                        setRecordOpen(false)
                        onRecord(true)
                      }}
                    >
                      <span className="rb-menu-glyph">
                        <Sg name="recordFromStart" size={STACK_ICON} />
                      </span>
                      {t('ribbonRecordFromBeginning')}
                    </button>
                    <button
                      onClick={() => {
                        setRecordOpen(false)
                        onRecord(false)
                      }}
                    >
                      <span className="rb-menu-glyph">
                        <Sg name="recordFromCurrent" size={STACK_ICON} />
                      </span>
                      {t('ribbonRecordFromCurrent')}
                    </button>
                    <div className="rb-menu-sep" />
                    <button
                      onClick={() => {
                        setRecordOpen(false)
                        onClearNarration(false)
                      }}
                    >
                      <Mg name="clearCurrent" />
                      {t('ribbonClearNarrationCurrent')}
                    </button>
                    <button
                      onClick={() => {
                        setRecordOpen(false)
                        onClearNarration(true)
                      }}
                    >
                      <Mg name="clearAll" />
                      {t('ribbonClearNarrationAll')}
                    </button>
                  </div>
                )}
              </div>
            </Group>
          </>
        ) : tab === 'record' ? (
          <Group label={t('ribbonRecord')}>
            <button
              className="rb-big"
              disabled={!hasDoc}
              onClick={() => onRecord(true)}
              data-tip={t('ribbonRecordTip')}
            >
              <span className="rb-big-icon">
                <Sg name="recordFromStart" size={BIG} />
              </span>
              <span>{t('ribbonRecFromBeginning')}</span>
            </button>
            <button
              className="rb-big"
              disabled={!hasDoc}
              onClick={() => onRecord(false)}
              data-tip={t('ribbonRecordTip')}
            >
              <span className="rb-big-icon">
                <Sg name="recordFromCurrent" size={BIG} />
              </span>
              <span>{t('ribbonRecFromCurrent')}</span>
            </button>
            {dropBig(
              'clearRecording',
              <Sg name="clearRecording" size={BIG} />,
              t('ribbonClearRecording'),
              t('ribbonClearRecording'),
              <div className="rb-menu">
                <button
                  onClick={() => {
                    setInsertDrop(null)
                    onClearNarration(false)
                  }}
                >
                  <Mg name="clearCurrent" />
                  {t('ribbonClearNarrationCurrent')}
                </button>
                <button
                  onClick={() => {
                    setInsertDrop(null)
                    onClearNarration(true)
                  }}
                >
                  <Mg name="clearAll" />
                  {t('ribbonClearNarrationAll')}
                </button>
              </div>,
            )}
          </Group>
        ) : tab === 'narrate' ? (
          <RibbonNarrateTab
            hasDoc={hasDoc}
            canFilm={hasDoc && !deckEmpty}
            narration={narration}
            paneOpen={narrPaneOpen}
            drop={insertDrop}
            setDrop={setInsertDrop}
            onTogglePane={onToggleNarrPane}
            onGenerate={onNarrGenerate}
            onFilm={onFilm}
            onPreview={() => onSlideShow(true)}
            onExportVideo={onExportVideo}
          />
        ) : tab === 'review' ? (
          <>
            <Group label={t('ribbonGroupProofing')} groupId="reviewProofing">
              <button
                className="rb-big"
                disabled={!hasDoc}
                data-tip={`${t('ribbonSpellCheckTip')} — ${t('ribbonAiCreditNote')}`}
                onClick={() => {
                  if (confirmAiRewrite()) onAiPreset(t('ribbonSpellCheckPrompt'))
                }}
              >
                <span className="rb-big-icon">
                  <Sg name="spellingAi" size={BIG} />
                </span>
                <span>{t('ribbonSpellCheck')}</span>
              </button>
              <button
                className="rb-big"
                disabled={!hasDoc}
                data-keep-edit=""
                data-tip={t('appThesaurusTitle')}
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => onCommand('thesaurus')}
              >
                <span className="rb-big-icon">
                  <Og name="reviewThesaurus" size={BIG} />
                </span>
                <span>{t('appThesaurusTitle')}</span>
              </button>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('appLangTitle')} groupId="reviewLanguage">
              <div className="rb-drop-wrap">
                <button
                  className={`rb-big ${translateOpen ? 'active' : ''}`}
                  disabled={!hasDoc}
                  data-tip={`${t('ribbonTranslateTip')} — ${t('ribbonAiCreditNote')}`}
                  onMouseDown={(e) => {
                    e.stopPropagation()
                    closeSiblingPanels(e, closePanels, 'translate')
                  }}
                  onClick={() => setTranslateOpen((v) => !v)}
                >
                  <span className="rb-big-icon">
                    <span className="ai-feature-icon" aria-hidden="true">
                      <IconAiTranslate />
                    </span>
                    <RbCaret />
                  </span>
                  <span>{t('ribbonTranslate')}</span>
                </button>
                {translateOpen && (
                  <div className="rb-drop rb-menu" onMouseDown={(e) => e.stopPropagation()}>
                    {TRANSLATE_TARGETS.map((lang) => (
                      <button
                        key={lang}
                        onClick={() => {
                          setTranslateOpen(false)
                          if (confirmAiRewrite()) {
                            onAiPreset(t('ribbonTranslatePrompt', { lang: t(lang) }))
                          }
                        }}
                      >
                        {t(lang)}
                      </button>
                    ))}
                  </div>
                )}
              </div>
              <button
                className="rb-big"
                disabled={!hasDoc}
                data-keep-edit=""
                data-tip={t('appLangTitle')}
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => onCommand('proofing-language')}
              >
                <span className="rb-big-icon">
                  <Og name="reviewLanguage" size={BIG} />
                </span>
                <span>{t('appLangTitle')}</span>
              </button>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupComments')} groupId="reviewComments">
              <button
                className="rb-big"
                disabled={!hasDoc}
                onClick={onNewComment}
                data-tip={t('ribbonNewCommentTip')}
              >
                <span className="rb-big-icon">
                  <Og name="comment" size={BIG} />
                </span>
                <span>{t('ribbonNewComment')}</span>
              </button>
              <button
                className={`rb-big ${commentsOpen ? 'active' : ''}`}
                disabled={!hasDoc}
                onClick={onToggleComments}
                data-tip={t('ribbonCommentsPaneTip')}
              >
                <span className="rb-big-icon">
                  <Og name="reviewShowComments" size={BIG} />
                </span>
                <span>
                  {t('ribbonCommentsPane')}
                  {commentCount > 0 ? t('ribbonCountSuffix', { n: commentCount }) : ''}
                </span>
              </button>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupProtect')} groupId="reviewProtect">
              <button
                className={`rb-big ${readOnlyRecommended ? 'active' : ''}`}
                role="checkbox"
                aria-checked={!!readOnlyRecommended}
                disabled={!hasDoc}
                data-tip={t('ribbonAlwaysReadOnly')}
                onClick={() => onCommand('always-read-only')}
              >
                <span className="rb-big-icon">
                  <Og name="reviewReadOnly" size={BIG} />
                </span>
                <span>{t('ribbonAlwaysReadOnly')}</span>
              </button>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupInk')}>
              {dropBig(
                'hideInk',
                <Sg name="hideInk" size={BIG} />,
                t('ribbonHideInk'),
                t('ribbonHideInkTip'),
                <div className="rb-menu" role="menu">
                  <button
                    role="menuitemcheckbox"
                    aria-checked={inkHidden}
                    className={inkHidden ? 'active' : ''}
                    onClick={() => {
                      setInsertDrop(null)
                      onCommand('hide-ink')
                    }}
                  >
                    <Mg name="inkHide" />
                    {t('ribbonHideInk')}
                  </button>
                  <button
                    role="menuitem"
                    disabled={inkCount === 0}
                    onClick={() => {
                      setInsertDrop(null)
                      onCommand('delete-ink', 'slide')
                    }}
                  >
                    <Mg name="inkDeleteSlide" />
                    {t('ribbonDeleteInkSlide')}
                  </button>
                  <button
                    role="menuitem"
                    disabled={inkTotal === 0}
                    onClick={() => {
                      setInsertDrop(null)
                      onCommand('delete-ink', 'presentation')
                    }}
                  >
                    <Mg name="inkDeleteAll" />
                    {t('ribbonDeleteInkPresentation')}
                  </button>
                </div>,
              )}
            </Group>
          </>
        ) : tab === 'view' ? (
          <>
            <Group label={t('ribbonGroupPresentationViews')}>
              {(
                [
                  [
                    'normal',
                    <Sg key="n" name="viewNormal" size={BIG} />,
                    t('ribbonViewNormal'),
                    t('ribbonViewNormalTip'),
                  ],
                  [
                    'outline',
                    <Og key="o" name="viewOutline32" size={BIG} />,
                    t('ribbonViewOutline'),
                    t('ribbonViewOutlineTip'),
                  ],
                  [
                    'sorter',
                    <Sg key="s" name="viewSorter" size={BIG} />,
                    t('ribbonViewSorter'),
                    t('ribbonViewSorterTip'),
                  ],
                  [
                    'notes',
                    <Sg key="p" name="viewNotesPage" size={BIG} />,
                    t('ribbonViewNotesPage'),
                    t('ribbonViewNotesPageTip'),
                  ],
                  [
                    'reading',
                    <Og key="r" name="viewRead" size={BIG} />,
                    t('ribbonViewReading'),
                    t('ribbonViewReadingTip'),
                  ],
                ] as const
              ).map(([mode, icon, label, title]) => (
                <button
                  key={mode}
                  className={`rb-big ${viewMode === mode ? 'active' : ''}`}
                  disabled={!hasDoc}
                  onClick={() => onViewMode(mode)}
                  data-tip={title}
                >
                  <span className="rb-big-icon">{icon}</span>
                  <span>{label}</span>
                </button>
              ))}
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('appMasterThumbMaster')} groupId="viewMaster">
              <button
                className="rb-big"
                disabled={!hasDoc}
                onClick={onSlideMaster}
                data-tip={t('ribbonViewMasterTip')}
              >
                <span className="rb-big-icon">
                  <Sg name="slideMaster" size={BIG} />
                </span>
                <span>{t('ribbonViewMaster')}</span>
              </button>
              <button
                className="rb-big"
                disabled={!hasDoc}
                onClick={() => onPageMaster('handout')}
                data-tip={t('ribbonViewHandoutMaster')}
              >
                <span className="rb-big-icon">
                  <Sg name="handoutMaster" size={BIG} />
                </span>
                <span>{t('ribbonViewHandoutMaster')}</span>
              </button>
              <button
                className="rb-big"
                disabled={!hasDoc}
                onClick={() => onPageMaster('notes')}
                data-tip={t('ribbonViewNotesMaster')}
              >
                <span className="rb-big-icon">
                  <Sg name="notesMaster" size={BIG} />
                </span>
                <span>{t('ribbonViewNotesMaster')}</span>
              </button>
            </Group>
            <div className="ribbon-sep" />
            <Group
              label={t('ribbonGroupShow')}
              groupId="viewShow"
              icon={<Og name="viewNavPane" size={BIG} />}
            >
              <div className="rb-check-grid">
                <RbCheck
                  label={t('ribbonRuler')}
                  on={showRuler}
                  disabled={!hasDoc}
                  title={t('ribbonRulerTip')}
                  onClick={onToggleRuler}
                />
                <RbCheck
                  label={t('ribbonGridlines')}
                  on={showGrid}
                  disabled={!hasDoc}
                  title={t('ribbonGridlinesTip')}
                  onClick={onToggleGrid}
                />
                <RbCheck
                  label={t('ribbonGuides')}
                  on={showGuides}
                  disabled={!hasDoc}
                  title={t('ribbonGuidesTip')}
                  onClick={onToggleGuides}
                />
                <RbCheck
                  label={t('ribbonNotes')}
                  on={showNotes}
                  disabled={!hasDoc}
                  title={t('ribbonNotesTip')}
                  onClick={onToggleNotes}
                />
                <RbCheck
                  label={t('ribbonThumbnailPane')}
                  on={showThumbs}
                  title={t('ribbonThumbnailPaneTip')}
                  onClick={onToggleThumbs}
                />
              </div>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupZoom')} groupId="viewZoom">
              <button
                className="rb-big"
                disabled={!hasDoc}
                onClick={() => onCommand('zoom-dialog')}
              >
                <span className="rb-big-icon">
                  <Og name="viewZoom" size={BIG} />
                </span>
                <span>{t('ribbonGroupZoom')}</span>
              </button>
              {/* where no menu bar shows, these are the only visible zoom steps */}
              {!IS_MAC && (
                <div className="rb-col">
                  <button
                    className="rb-small"
                    disabled={!hasDoc}
                    onClick={() => onZoom(nextPreset)}
                  >
                    <Og name="viewZoomIn" size={GLYPH_ROW} />
                    <span>{t('ribbonZoomIn')}</span>
                  </button>
                  <button
                    className="rb-small"
                    disabled={!hasDoc}
                    onClick={() => onZoom(prevPreset)}
                  >
                    <Og name="viewZoomOut" size={GLYPH_ROW} />
                    <span>{t('ribbonZoomOut')}</span>
                  </button>
                  <button className="rb-small" disabled={!hasDoc} onClick={() => onZoom(1)}>
                    <Og name="viewZoom100" size={GLYPH_ROW} />
                    <span>100%</span>
                  </button>
                </div>
              )}
              <button
                className="rb-big"
                disabled={!hasDoc}
                onClick={onZoomFit}
                data-tip={t('ribbonFitWindowTip')}
              >
                <span className="rb-big-icon">
                  <Sg name="fitWindow" size={BIG} />
                </span>
                <span>{t('ribbonFitWindow')}</span>
              </button>
            </Group>
          </>
        ) : tab === 'tableDesign' ? (
          <>
            <Group label={t('ribbonGroupTableStyles')} groupId="tblStyles">
              {TABLE_STYLE_PRESETS_UI.map((p) => (
                <button
                  key={p.key}
                  className="rb-table-style-card"
                  data-tip={t(p.label)}
                  disabled={!onEditTableStyle}
                  onClick={() => onEditTableStyle?.({ styleName: p.key })}
                >
                  <span className="rb-table-style-preview">
                    <TableMiniPreview {...p.preview} />
                  </span>
                  <span className="rb-table-style-label">{t(p.label)}</span>
                </button>
              ))}
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupTableOptions')}>
              <TableToggleBtn
                label={t('ribbonHeaderRow')}
                on={tableStyleFlags?.firstRow ?? false}
                disabled={!onEditTableStyle}
                onClick={() => onEditTableStyle?.({ firstRow: true })}
                offClick={() => onEditTableStyle?.({ firstRow: false })}
              />
              <TableToggleBtn
                label={t('ribbonBandedRows')}
                on={tableStyleFlags?.bandRow ?? false}
                disabled={!onEditTableStyle}
                onClick={() => onEditTableStyle?.({ bandRow: true })}
                offClick={() => onEditTableStyle?.({ bandRow: false })}
              />
              <TableToggleBtn
                label={t('ribbonTableRtl')}
                on={tableStyleFlags?.rtl ?? false}
                disabled={!onEditTableStyle}
                onClick={() => onEditTableStyle?.({ rtl: true })}
                offClick={() => onEditTableStyle?.({ rtl: false })}
              />
            </Group>
            <div className="ribbon-sep" />
            <Group label={tableActiveCell ? t('ribbonGroupShadingCell') : t('ribbonGroupShading')}>
              <div className="rb-table-shading">
                {TABLE_SHADING_COLORS.map((c) => (
                  <button
                    key={c}
                    className="rb-color-swatch"
                    style={{ background: c }}
                    data-tip={c}
                    aria-label={c}
                    disabled={!onEditTableStyle}
                    // preventDefault keeps a cell text-edit session alive so shading targets that cell
                    onMouseDown={(e) => e.preventDefault()}
                    onClick={() =>
                      onEditTableStyle?.({
                        shadingColor: c,
                        ...(tableInfo?.cells ? { cells: tableInfo.cells } : {}),
                      })
                    }
                  />
                ))}
                <button
                  className="rb-color-swatch rb-color-none"
                  data-tip={t('ribbonNoShading')}
                  aria-label={t('ribbonNoShading')}
                  disabled={!onEditTableStyle}
                  onMouseDown={(e) => e.preventDefault()}
                  onClick={() =>
                    onEditTableStyle?.({
                      shadingColor: 'none',
                      ...(tableInfo?.cells ? { cells: tableInfo.cells } : {}),
                    })
                  }
                >
                  <WordGlyph glyph={GALLERY_SMALL_GLYPHS.noColor} size={14} />
                </button>
              </div>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupBorders')} groupId="tblBorders">
              <div className="rb-table-border-row">
                <button
                  className="rb-icon"
                  data-tip={t('ribbonAllBordersTip')}
                  aria-label={t('ribbonAllBordersTip')}
                  disabled={!onEditTableStyle}
                  onClick={() =>
                    onEditTableStyle?.({
                      borderPreset: 'all',
                      borderColor: '#000000',
                      borderWidthPt: 1,
                    })
                  }
                >
                  <Fl name="bordersAll" size={FL_SMALL} />
                </button>
                <button
                  className="rb-icon"
                  data-tip={t('ribbonClearBordersTip')}
                  aria-label={t('ribbonClearBordersTip')}
                  disabled={!onEditTableStyle}
                  onClick={() => onEditTableStyle?.({ borderPreset: 'none' })}
                >
                  <Fl name="bordersNone" size={FL_SMALL} />
                </button>
              </div>
              <div className="rb-table-border-row">
                <span className="rb-label">{t('ribbonBorderColorLabel')}</span>
                <input
                  type="color"
                  defaultValue="#000000"
                  className="rb-color-input"
                  data-tip={t('ribbonBorderColorTip')}
                  onPointerDown={(e) => armColorInput(e.currentTarget)}
                  onChange={(e) => onEditTableStyle?.({ borderColor: e.target.value })}
                />
                <span className="rb-label">{t('ribbonBorderWeightLabel')}</span>
                <BorderWeightDropdown
                  tip={t('ribbonBorderWeightTip')}
                  onPick={(pt) => onEditTableStyle?.({ borderWidthPt: pt })}
                />
              </div>
            </Group>
          </>
        ) : tab === 'tableLayout' ? (
          <>
            {/* the cell being edited or the picked cells are the target; mousedown keeps an editor open until the click */}
            <Group label={t('ribbonTblSelect')}>
              {dropBig(
                'tableSelect',
                <Sg name="tableSelect" size={BIG} />,
                t('ribbonTblSelect'),
                t('ribbonTblSelect'),
                <div className="rb-menu">
                  {(
                    [
                      ['table', 'ribbonTblSelectTable', 'selectTable'],
                      ['cols', 'ribbonTblSelectColumn', 'selectColumn'],
                      ['rows', 'ribbonTblSelectRow', 'selectRow'],
                    ] as const
                  ).map(([what, key, glyph]) => (
                    <button
                      key={what}
                      disabled={what !== 'table' && !tableActiveCell}
                      onClick={() => {
                        setInsertDrop(null)
                        onCommand('table-select', what)
                      }}
                    >
                      <Mg name={glyph} />
                      {t(key)}
                    </button>
                  ))}
                </div>,
                !tableInfo,
              )}
              <div className="rb-check-grid">
                <RbCheck
                  label={t('ribbonTblViewGridlines')}
                  on={tableGridlines}
                  disabled={!hasDoc}
                  onClick={() => onCommand('table-view-gridlines')}
                />
              </div>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupRowsCols')} groupId="tblRows">
              <div className="rb-drop-wrap">
                <button
                  className={`rb-big ${insertDrop === 'tableDelete' ? 'active' : ''}`}
                  disabled={!hasDoc}
                  data-tip={t('appCtxDelete')}
                  onMouseDown={(e) => {
                    e.preventDefault()
                    e.stopPropagation()
                    closeSiblingPanels(e, closePanels, 'insert')
                  }}
                  onClick={() => setInsertDrop((v) => (v === 'tableDelete' ? null : 'tableDelete'))}
                >
                  <span className="rb-big-icon">
                    <Sg name="tableDelete" size={BIG} />
                    <RbCaret />
                  </span>
                  <span>{t('appCtxDelete')}</span>
                </button>
                {insertDrop === 'tableDelete' && (
                  <div
                    className="rb-drop rb-menu"
                    onMouseDown={(e) => {
                      e.preventDefault()
                      e.stopPropagation()
                    }}
                  >
                    <button
                      disabled={!tableActiveCell}
                      onClick={() => {
                        setInsertDrop(null)
                        onCommand('table-delete-col')
                      }}
                    >
                      <Mg name="deleteColumns" />
                      {t('ribbonTblDeleteCols')}
                    </button>
                    <button
                      disabled={!tableActiveCell}
                      onClick={() => {
                        setInsertDrop(null)
                        onCommand('table-delete-row')
                      }}
                    >
                      <Mg name="deleteRows" />
                      {t('ribbonTblDeleteRows')}
                    </button>
                    <button
                      disabled={false}
                      onClick={() => {
                        setInsertDrop(null)
                        onCommand('table-delete')
                      }}
                    >
                      <Mg name="deleteTable" />
                      {t('ribbonTblDeleteTable')}
                    </button>
                  </div>
                )}
              </div>
              <button
                className="rb-big"
                disabled={!tableActiveCell}
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => onCommand('table-insert-row-above')}
                data-tip={t('appCtxInsertRowAbove')}
              >
                <span className="rb-big-icon">
                  <Sg name="insertRowAbove" size={BIG} />
                </span>
                <span>{t('appCtxInsertRowAbove')}</span>
              </button>
              <button
                className="rb-big"
                disabled={!tableActiveCell}
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => onCommand('table-insert-row-below')}
                data-tip={t('appCtxInsertRowBelow')}
              >
                <span className="rb-big-icon">
                  <Sg name="insertRowBelow" size={BIG} />
                </span>
                <span>{t('appCtxInsertRowBelow')}</span>
              </button>
              <button
                className="rb-big"
                disabled={!tableActiveCell}
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => onCommand('table-insert-col-left')}
                data-tip={t('ribbonTblInsertColLeft')}
              >
                <span className="rb-big-icon">
                  <Sg name="insertColLeft" size={BIG} />
                </span>
                <span>{t('ribbonTblInsertColLeft')}</span>
              </button>
              <button
                className="rb-big"
                disabled={!tableActiveCell}
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => onCommand('table-insert-col-right')}
                data-tip={t('ribbonTblInsertColRight')}
              >
                <span className="rb-big-icon">
                  <Sg name="insertColRight" size={BIG} />
                </span>
                <span>{t('ribbonTblInsertColRight')}</span>
              </button>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupMerge')} groupId="tblMerge">
              <button
                className="rb-big"
                disabled={!tableInfo?.canMerge}
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => onCommand('table-merge-cells')}
                data-tip={t('ribbonTblMergeCells')}
              >
                <span className="rb-big-icon">
                  <Sg name="mergeCells" size={BIG} />
                </span>
                <span>{t('ribbonTblMergeCells')}</span>
              </button>
              <button
                className="rb-big"
                disabled={!tableActiveCell}
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => onCommand('table-split-cell')}
                data-tip={t('ribbonTblSplitCells')}
              >
                <span className="rb-big-icon">
                  <Sg name="splitCells" size={BIG} />
                </span>
                <span>{t('ribbonTblSplitCells')}</span>
              </button>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupTblCellSize')} groupId="tblCellSize">
              <div className="rb-col">
                <TableSizeField
                  label={t('ribbonTblRowSize')}
                  icon={<Fl name="rowHeight" size={STACK_ICON} />}
                  px={tableInfo?.rowHeightPx ?? null}
                  viewScale={viewScale}
                  onCommit={(px) => onTableSize?.('rows', px)}
                />
                <TableSizeField
                  label={t('ribbonTblColSize')}
                  icon={<Fl name="colWidth" size={STACK_ICON} />}
                  px={tableInfo?.colWidthPx ?? null}
                  viewScale={viewScale}
                  onCommit={(px) => onTableSize?.('cols', px)}
                />
              </div>
              <div className="rb-col">
                <button
                  className="rb-small"
                  disabled={!tableInfo}
                  onMouseDown={(e) => e.preventDefault()}
                  onClick={() => onCommand('table-distribute-rows')}
                  data-tip={t('ribbonTblDistributeRows')}
                  aria-label={t('ribbonTblDistributeRows')}
                >
                  <Fl name="distributeV" size={STACK_ICON} />
                  <span>{t('ribbonTblDistributeRows')}</span>
                </button>
                <button
                  className="rb-small"
                  disabled={!tableInfo}
                  onMouseDown={(e) => e.preventDefault()}
                  onClick={() => onCommand('table-distribute-cols')}
                  data-tip={t('ribbonTblDistributeCols')}
                  aria-label={t('ribbonTblDistributeCols')}
                >
                  <Fl name="distributeH" size={STACK_ICON} />
                  <span>{t('ribbonTblDistributeCols')}</span>
                </button>
              </div>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupAlignment')} groupId="tblAlign">
              <div className="rb-col rb-stack3">
                <button
                  className="rb-small"
                  disabled={!tableInfo}
                  onMouseDown={(e) => e.preventDefault()}
                  onClick={() => onCommand('align-left')}
                  data-tip={t('ribbonAlignLeft')}
                  aria-label={t('ribbonAlignLeft')}
                >
                  <Og name="alignLeft" size={STACK_ICON} />
                  <span>{t('ribbonAlignLeft')}</span>
                </button>
                <button
                  className="rb-small"
                  disabled={!tableInfo}
                  onMouseDown={(e) => e.preventDefault()}
                  onClick={() => onCommand('align-center')}
                  data-tip={t('ribbonAlignCenter')}
                  aria-label={t('ribbonAlignCenter')}
                >
                  <Og name="alignCenter" size={STACK_ICON} />
                  <span>{t('ribbonAlignCenter')}</span>
                </button>
                <button
                  className="rb-small"
                  disabled={!tableInfo}
                  onMouseDown={(e) => e.preventDefault()}
                  onClick={() => onCommand('align-right')}
                  data-tip={t('ribbonAlignRight')}
                  aria-label={t('ribbonAlignRight')}
                >
                  <Og name="alignRight" size={STACK_ICON} />
                  <span>{t('ribbonAlignRight')}</span>
                </button>
              </div>
              <div className="rb-col rb-stack3">
                <button
                  className="rb-small"
                  disabled={!tableInfo}
                  onMouseDown={(e) => e.preventDefault()}
                  onClick={() => onCommand('table-cell-top')}
                  data-tip={t('ribbonAlignTop')}
                  aria-label={t('ribbonAlignTop')}
                >
                  <Fl name="textAlignTop" size={STACK_ICON} />
                  <span>{t('ribbonAlignTop')}</span>
                </button>
                <button
                  className="rb-small"
                  disabled={!tableInfo}
                  onMouseDown={(e) => e.preventDefault()}
                  onClick={() => onCommand('table-cell-middle')}
                  data-tip={t('ribbonTblCenterVertically')}
                  aria-label={t('ribbonTblCenterVertically')}
                >
                  <Fl name="textAlignMiddle" size={STACK_ICON} />
                  <span>{t('ribbonTblCenterVertically')}</span>
                </button>
                <button
                  className="rb-small"
                  disabled={!tableInfo}
                  onMouseDown={(e) => e.preventDefault()}
                  onClick={() => onCommand('table-cell-bottom')}
                  data-tip={t('ribbonAlignBottom')}
                  aria-label={t('ribbonAlignBottom')}
                >
                  <Fl name="textAlignBottom" size={STACK_ICON} />
                  <span>{t('ribbonAlignBottom')}</span>
                </button>
              </div>
              {keyDrop(
                'textDirection',
                false,
                <Og name="layoutTextDirection" size={BIG} />,
                t('ribbonTextDirection'),
                !tableInfo,
                <TextDirectionMenu
                  vert={textBody?.vert ?? null}
                  onPick={(payload) => {
                    setInsertDrop(null)
                    onCommand('text-direction', payload)
                  }}
                />,
              )}
              {keyDrop(
                'cellMargins',
                false,
                <Sg name="cellMargins" size={BIG} />,
                t('ribbonCellMargins'),
                !tableInfo,
                <div className="rb-menu" role="menu">
                  {CELL_MARGIN_PRESETS.map((p) => (
                    <button
                      key={p.key}
                      role="menuitemradio"
                      aria-checked={tableInfo?.cellMargins === p.key}
                      className={`rb-choice-row${tableInfo?.cellMargins === p.key ? ' active' : ''}`}
                      onMouseDown={(e) => e.preventDefault()}
                      onClick={() => {
                        setInsertDrop(null)
                        onCommand('table-cell-margins', p.key)
                      }}
                    >
                      <Mg name={CELL_MARGIN_GLYPHS[p.key]} />
                      {t(CELL_MARGIN_LABELS[p.key])}
                    </button>
                  ))}
                  <div className="rb-menu-sep" />
                  <button
                    role="menuitem"
                    onMouseDown={(e) => e.preventDefault()}
                    onClick={() => {
                      setInsertDrop(null)
                      onCommand('table-cell-margins', 'custom')
                    }}
                  >
                    <Mg name="marginsCustom" />
                    {t('ribbonCustomMargins')}
                  </button>
                </div>,
              )}
            </Group>
          </>
        ) : tab === 'smartArtDesign' ? (
          smartArt && (
            <RibbonSmartArtTab
              node={smartArt}
              pick={smartArtPick ?? null}
              paneOpen={!!smartArtPaneOpen}
              accents={accentColors(themeScheme)}
              theme={themeScheme?.colors ?? {}}
              onCommand={onCommand}
              insertDrop={insertDrop}
              setInsertDrop={setInsertDrop}
              closePanels={closePanels}
            />
          )
        ) : tab === 'chartDesign' ? (
          <>
            {/* Chart Design group order: chart layout | chart styles | data | type */}
            <Group label={t('ribbonGroupChartLayouts')}>
              <div className="rb-drop-wrap">
                <button
                  className={`rb-big ${chartDrop === 'elements' ? 'active' : ''}`}
                  disabled={!onEditChart}
                  data-tip={t('ribbonAddChartElementTip')}
                  onMouseDown={(e) => {
                    e.stopPropagation()
                    closeSiblingPanels(e, closePanels, 'chart')
                  }}
                  onClick={() => setChartDrop((v) => (v === 'elements' ? null : 'elements'))}
                >
                  <span className="rb-big-icon">
                    <Sg name="addChartElement" size={BIG} />
                    <RbCaret />
                  </span>
                  <span>{t('ribbonAddChartElement')}</span>
                </button>
                {chartDrop === 'elements' && (
                  <div
                    className="rb-drop rb-chart-elem-drop"
                    onMouseDown={(e) => e.stopPropagation()}
                  >
                    <div className="rb-drop-title">{t('ribbonChartTitle')}</div>
                    <div className="rb-row">
                      <input
                        ref={chartTitleRef}
                        className="rb-input-sm"
                        defaultValue={contextChartStyle?.title ?? ''}
                        placeholder={t('ribbonEmptyHidden')}
                      />
                      <button
                        className="rb-icon"
                        onClick={() =>
                          onEditChart?.({ title: chartTitleRef.current?.value.trim() ?? '' })
                        }
                      >
                        {t('ribbonApply')}
                      </button>
                    </div>
                    <div className="rb-drop-title">{t('ribbonAxisTitles')}</div>
                    <label className="rb-row">
                      <span className="rb-label">{t('ribbonCatAxis')}</span>
                      <input
                        ref={catAxisRef}
                        className="rb-input-sm"
                        defaultValue={contextChartStyle?.catAxisTitle ?? ''}
                        placeholder={t('ribbonEmptyHidden')}
                      />
                    </label>
                    <label className="rb-row">
                      <span className="rb-label">{t('ribbonValAxis')}</span>
                      <input
                        ref={valAxisRef}
                        className="rb-input-sm"
                        defaultValue={contextChartStyle?.valAxisTitle ?? ''}
                        placeholder={t('ribbonEmptyHidden')}
                      />
                    </label>
                    <div className="rb-row">
                      <button
                        className="rb-icon"
                        disabled={chartEx}
                        onClick={() =>
                          onEditChart?.({
                            catAxisTitle: catAxisRef.current?.value.trim() ?? '',
                            valAxisTitle: valAxisRef.current?.value.trim() ?? '',
                          })
                        }
                      >
                        {t('ribbonApply')}
                      </button>
                    </div>
                    <div className="rb-drop-title">{t('ribbonLegend')}</div>
                    <div className="rb-row">
                      {(
                        [
                          ['none', t('ribbonNone')],
                          ['b', t('ribbonLegendBottom')],
                          ['t', t('ribbonLegendTop')],
                          ['r', t('ribbonLegendRight')],
                          ['l', t('ribbonLegendLeft')],
                        ] as const
                      ).map(([pos, label]) => (
                        <button
                          key={pos}
                          className={`rb-icon ${(contextChartStyle?.legendPos ?? 'b') === pos ? 'active' : ''}`}
                          disabled={chartEx}
                          onClick={() => onEditChart?.({ legendPos: pos })}
                        >
                          {label}
                        </button>
                      ))}
                    </div>
                    <div className="rb-drop-title">{t('ribbonElementToggles')}</div>
                    <div className="rb-row">
                      <button
                        className={`rb-icon ${contextChartStyle?.dataLabels ? 'active' : ''}`}
                        disabled={chartEx || surfaceChart}
                        onClick={() =>
                          onEditChart?.({ dataLabels: !contextChartStyle?.dataLabels })
                        }
                      >
                        {t('ribbonDataLabels')}
                      </button>
                      <button
                        className={`rb-icon ${contextChartStyle?.gridlines ? 'active' : ''}`}
                        disabled={chartEx}
                        onClick={() => onEditChart?.({ gridlines: !contextChartStyle?.gridlines })}
                      >
                        {t('ribbonGridlines')}
                      </button>
                    </div>
                  </div>
                )}
              </div>
              <div className="rb-drop-wrap">
                <button
                  className={`rb-big ${chartDrop === 'layouts' ? 'active' : ''}`}
                  disabled={!onEditChart || chartEx || surfaceChart}
                  data-tip={t('ribbonQuickLayout')}
                  onMouseDown={(e) => {
                    e.stopPropagation()
                    closeSiblingPanels(e, closePanels, 'chart')
                  }}
                  onClick={() => setChartDrop((v) => (v === 'layouts' ? null : 'layouts'))}
                >
                  <span className="rb-big-icon">
                    <Sg name="quickLayout" size={BIG} />
                    <RbCaret />
                  </span>
                  <span>{t('ribbonQuickLayout')}</span>
                </button>
                {chartDrop === 'layouts' && (
                  <div
                    className="rb-drop rb-menu rb-layout-menu"
                    onMouseDown={(e) => e.stopPropagation()}
                  >
                    {quickLayoutsFor(contextChartStyle ?? null).map((layout) => (
                      <button
                        key={layout.n}
                        className={`rb-layout-row${quickLayoutActive(layout, contextChartStyle ?? null) ? ' active' : ''}`}
                        onClick={() => {
                          setChartDrop(null)
                          onEditChart?.(
                            quickLayoutOp(layout, contextChartStyle ?? null, {
                              title: t('ribbonChartTitle'),
                              axisTitle: t('ribbonAxisTitlePlaceholder'),
                            }),
                          )
                        }}
                      >
                        <span className="rb-menu-glyph">
                          {quickLayoutActive(layout, contextChartStyle ?? null) ? (
                            <MenuCheck />
                          ) : null}
                        </span>
                        <QuickLayoutPreview
                          layout={layout}
                          family={quickLayoutFamily(contextChartStyle ?? null)}
                        />
                        {t('ribbonQuickLayoutN', { n: layout.n })}
                      </button>
                    ))}
                  </div>
                )}
              </div>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupChartStyles')} groupId="chartStyles">
              <div className="rb-drop-wrap">
                <button
                  className={`rb-big ${chartDrop === 'colors' ? 'active' : ''}`}
                  disabled={!onEditChart || noSeriesColors}
                  data-tip={t('ribbonChangeColorsTip')}
                  onMouseDown={(e) => {
                    e.stopPropagation()
                    closeSiblingPanels(e, closePanels, 'chart')
                  }}
                  onClick={() => setChartDrop((v) => (v === 'colors' ? null : 'colors'))}
                >
                  <span className="rb-big-icon">
                    <Sg name="changeColors" size={BIG} />
                    <RbCaret />
                  </span>
                  <span>{t('ribbonChangeColors')}</span>
                </button>
                {chartDrop === 'colors' && (
                  <div
                    className="rb-drop rb-chart-colors-drop"
                    onMouseDown={(e) => e.stopPropagation()}
                  >
                    {(
                      chartColorSchemes ??
                      CHART_COLOR_SCHEME_UI.map((s) => ({ ...s, label: t(s.label) }))
                    ).map((s) => (
                      <button
                        key={s.key}
                        className={`rb-chart-scheme-card${s.key === chartScheme ? ' active' : ''}`}
                        aria-pressed={s.key === chartScheme}
                        data-tip={s.label}
                        onClick={() => {
                          setChartDrop(null)
                          onEditChart?.({ colorScheme: s.key })
                        }}
                      >
                        <span className="rb-chart-scheme-swatches">
                          {s.colors.slice(0, 4).map((c) => (
                            <span
                              key={c}
                              className="rb-chart-scheme-dot"
                              style={{ background: c }}
                            />
                          ))}
                        </span>
                        <span className="rb-chart-scheme-label">{s.label}</span>
                      </button>
                    ))}
                  </div>
                )}
              </div>
              <div className="rb-chart-style-row">
                {CHART_STYLE_PRESETS.map((p) => (
                  <button
                    key={p.key}
                    className={`rb-chart-style-card ${chartPresetActive(contextChartStyle, p) ? 'active' : ''}`}
                    data-tip={t(p.label)}
                    disabled={!onEditChart || chartEx || surfaceChart}
                    onClick={() => onEditChart?.({ ...p.style })}
                  >
                    <ChartStyleThumb kind={contextChartStyle?.kind} style={p.style} />
                    <span className="rb-chart-scheme-label">{t(p.label)}</span>
                  </button>
                ))}
              </div>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupData')}>
              <button
                className="rb-big"
                data-tip={t('ribbonSwitchRowColTip')}
                disabled={!onEditChart || chartEx || columnsByPosition}
                onClick={() => onEditChart?.({ switchRowCol: true })}
              >
                <span className="rb-big-icon">
                  <Og name="switchRowCol" size={BIG} />
                </span>
                <span>{t('ribbonSwitchRowCol')}</span>
              </button>
              <button
                className="rb-big"
                data-tip={t('ribbonEditDataTip')}
                disabled={!onOpenChartDataDialog}
                onClick={onOpenChartDataDialog}
              >
                <span className="rb-big-icon">
                  <Sg name="editData" size={BIG} />
                </span>
                <span>{t('ribbonEditData')}</span>
              </button>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupType')}>
              <button
                className="rb-big"
                disabled={!onEditChart}
                data-tip={t('ribbonChangeChartType')}
                onClick={() => setChartTypeDlgOpen(true)}
              >
                <span className="rb-big-icon">
                  <Sg name="changeChartType" size={BIG} />
                </span>
                <span>{t('ribbonChangeChartType')}</span>
              </button>
            </Group>
            {chartTypeDlgOpen && (
              <ChartTypeDialog
                info={contextChartStyle}
                onClose={() => setChartTypeDlgOpen(false)}
                onConfirm={(kind) => {
                  setChartTypeDlgOpen(false)
                  onEditChart?.({ kind })
                }}
              />
            )}
          </>
        ) : tab === 'pictureFormat' ? (
          <>
            <Group label={t('ribbonGroupAdjust')} groupId="picAdjust">
              <button
                className="rb-big"
                data-tip={
                  contextPictureCanCutout ? t('ribbonRemoveBgTip') : t('ribbonRemoveBgDisabledTip')
                }
                disabled={!onPictureCutout || !contextPictureCanCutout}
                onClick={onPictureCutout}
              >
                <span className="rb-big-icon">
                  {/* BIG, not BIG+2: the shared 28px glyph size keeps this button's
                      icon-row height (and label line) identical to its neighbors */}
                  <Sg name="removeBackground" size={BIG} />
                </span>
                <span>{t('ribbonRemoveBg')}</span>
              </button>
              {picDrop(
                'picCorrections',
                false,
                <Sg name="corrections" size={BIG} />,
                t('ribbonPicCorrections'),
                <CorrectionsMenu
                  url={contextPicture?.url}
                  current={contextPicture?.lum}
                  onPick={(lum) => pickPicture({ lum })}
                />,
              )}
              {picDrop(
                'picColor',
                false,
                <Sg name="changeColors" size={BIG} />,
                t('ribbonPicColor'),
                pictureEffectHost && (
                  <ColorMenu
                    url={contextPicture?.url}
                    look={contextPicture ?? {}}
                    host={{
                      ...pictureEffectHost,
                      onPick: (change) => {
                        setInsertDrop(null)
                        pictureEffectHost.onPick(change)
                      },
                    }}
                    onRecolor={(recolor) => pickPicture({ recolor })}
                    onMoreVariations={(color) =>
                      onPictureFormat?.({ recolor: { kind: 'custom', color } })
                    }
                    single={!!contextPicture?.single}
                    onSetTransparent={() => {
                      setInsertDrop(null)
                      onPictureTransparentColor?.()
                    }}
                    onOptions={() => {
                      setInsertDrop(null)
                      onPictureOptions?.('picture')
                    }}
                  />
                ),
              )}
              {picDrop(
                'picArtistic',
                false,
                <Sg name="artisticEffects" size={BIG} />,
                t('ribbonPicArtistic'),
                pictureEffectHost && (
                  <ArtisticEffectsMenu
                    host={{
                      ...pictureEffectHost,
                      onPick: (change) => {
                        setInsertDrop(null)
                        pictureEffectHost.onPick(change)
                      },
                    }}
                    onOptions={() => {
                      setInsertDrop(null)
                      onPictureOptions?.('artistic')
                    }}
                  />
                ),
              )}
              <div className="rb-drop-wrap">
                <button
                  className={`rb-big ${transparencyOpen ? 'active' : ''}`}
                  disabled={!onPictureOpacity || !pictureOnly}
                  onMouseDown={(e) => {
                    e.stopPropagation()
                    closeSiblingPanels(e, closePanels, 'transparency')
                  }}
                  onClick={() => setTransparencyOpen((v) => !v)}
                  data-tip={t('ribbonTransparency')}
                  aria-label={t('ribbonTransparency')}
                >
                  <span className="rb-big-icon">
                    <Sg name="transparency" size={BIG} />
                    <RbCaret />
                  </span>
                  <span>{t('ribbonTransparency')}</span>
                </button>
                {transparencyOpen && (
                  <div className="rb-drop" onMouseDown={(e) => e.stopPropagation()}>
                    <TransparencyMenu
                      url={contextPicture?.url}
                      current={contextPicture?.opacity}
                      onPick={(opacity) => {
                        setTransparencyOpen(false)
                        onPictureOpacity?.(opacity)
                      }}
                      onOptions={() => {
                        setTransparencyOpen(false)
                        onPictureOptions?.('picture')
                      }}
                    />
                  </div>
                )}
              </div>
              <div className="rb-col rb-stack3">
                {keyDrop(
                  'picQuality',
                  true,
                  <Sg name="compressPictures" size={STACK_ICON} />,
                  t('ribbonPicQuality'),
                  !onPictureCompress,
                  <PictureQualityMenu
                    onCompress={() => {
                      setInsertDrop(null)
                      onPictureCompress?.()
                    }}
                  />,
                )}
                {keyDrop(
                  'picChange',
                  true,
                  <Fl name="changePicture" size={STACK_ICON} />,
                  t('ribbonReplacePicture'),
                  !onPictureReplace || !contextPicture?.single,
                  <ChangePictureMenu
                    onPick={(from) => {
                      setInsertDrop(null)
                      onPictureReplace?.(from)
                    }}
                  />,
                )}
                {picDrop(
                  'picReset',
                  true,
                  <Fl name="reset" size={STACK_ICON} />,
                  t('ribbonPicReset'),
                  <div className="rb-menu">
                    <button onClick={() => pickPicture({ reset: true })}>
                      <Mg name="pictureReset" />
                      {t('ribbonPicReset')}
                    </button>
                    <button
                      disabled={!contextPicture?.single}
                      onClick={() => {
                        setInsertDrop(null)
                        onPictureResetSize?.()
                      }}
                    >
                      <Mg name="pictureResetSize" />
                      {t('ribbonPicResetSize')}
                    </button>
                  </div>,
                )}
              </div>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonPicStyles')} groupId="picStyles">
              {picDrop(
                'picStyles',
                false,
                <Sg name="quickStyles" size={BIG} />,
                t('ribbonQuickStyles'),
                <PictureStylesMenu
                  url={contextPicture?.url}
                  current={contextPicture?.styleKey ?? null}
                  onPick={(style) => pickPicture({ style })}
                />,
              )}
              <div className="rb-col">
                <div className="rb-drop-wrap">
                  {dropTrigger({
                    small: true,
                    open: pictureBorderOpen,
                    disabled: !onPictureStroke,
                    panel: 'pictureBorder',
                    onToggle: () => {
                      pictureBorderDraft.current = null
                      setPictureBorderOpen((v) => !v)
                    },
                    icon: <Fl name="shapeOutline" size={STACK_ICON} />,
                    label: t('ribbonPicBorder'),
                    tip: t('ribbonPicBorder'),
                  })}
                  {pictureBorderOpen && (
                    <div
                      className="rb-drop rb-menu rb-pic-border"
                      onMouseDown={(e) => e.stopPropagation()}
                    >
                      <ColorPicker
                        value={toPickerHex(contextPictureStroke?.color) ?? null}
                        strings={{ ...colorStrings, auto: t('paneFormatNoOutline') }}
                        moreInputProps={{
                          onPointerDown: (e) => armColorInput(e.currentTarget),
                          onChange: (e) => commitPictureBorder({ color: e.currentTarget.value }),
                        }}
                        onPick={(hex) => {
                          setPictureBorderOpen(false)
                          // A pending debounced color commit still holds the prior draft
                          // in its closure and would re-apply the border after the clear
                          if (pictureBorderTimer.current) {
                            window.clearTimeout(pictureBorderTimer.current)
                            pictureBorderTimer.current = null
                          }
                          pictureBorderDraft.current = null
                          if (hex) commitPictureBorder({ color: hex }, true)
                          else onPictureStroke?.(null)
                        }}
                      />
                      <div className="rb-drop-title">{t('ribbonPicBorderWeight')}</div>
                      {[0.25, 0.5, 0.75, 1, 1.5, 2.25, 3, 4.5, 6].map((pt) => (
                        <button
                          key={pt}
                          className={`rb-choice-row${contextPictureStroke?.widthPt === pt ? ' active' : ''}`}
                          onClick={() => {
                            setPictureBorderOpen(false)
                            commitPictureBorder({ widthPt: pt }, true)
                          }}
                        >
                          {`${pt} pt`}
                          <LinePreview widthPt={pt} />
                        </button>
                      ))}
                      <div className="rb-drop-title">{t('ribbonPicBorderDashes')}</div>
                      {(
                        [
                          ['solid', t('ribbonLineSolid')],
                          ['dash', t('ribbonLineDash')],
                          ['sysDot', t('ribbonLineDot')],
                          ['dashDot', t('ribbonLineDashDot')],
                        ] as const
                      ).map(([dash, label]) => (
                        <button
                          key={dash}
                          className={`rb-choice-row${isStrokeDash(dash) ? ' active' : ''}`}
                          onClick={() => {
                            setPictureBorderOpen(false)
                            // a colour still waiting to be sent would land after this and undo the dash
                            if (pictureBorderTimer.current) {
                              window.clearTimeout(pictureBorderTimer.current)
                              pictureBorderTimer.current = null
                            }
                            onPictureStroke?.({
                              color:
                                pictureBorderDraft.current?.color ??
                                toPickerHex(contextPictureStroke?.color) ??
                                '#000000',
                              widthPt:
                                pictureBorderDraft.current?.widthPt ??
                                contextPictureStroke?.widthPt ??
                                1,
                              dash,
                            })
                          }}
                        >
                          {label}
                          <LinePreview dash={dash} />
                        </button>
                      ))}
                    </div>
                  )}
                </div>
                {keyDrop(
                  'picEffects',
                  true,
                  <Fl name="pictureEffects" size={STACK_ICON} />,
                  t('ribbonPicEffects'),
                  !onPictureEffects || !hasEffectTargets,
                  <EffectsMenu
                    sections={picFx}
                    onPick={(effects) => {
                      setInsertDrop(null)
                      onPictureEffects?.(effects)
                    }}
                    onOptions={effectOptions(false)}
                  />,
                )}
              </div>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonPicAccessibility')}>
              <button
                className="rb-big"
                disabled={!onPictureAltText || !contextPicture?.single}
                onClick={onPictureAltText}
              >
                <span className="rb-big-icon">
                  <Og name="altText" size={BIG} />
                </span>
                <span>{t('ribbonPicAltText')}</span>
              </button>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupArrange')} groupId="picArrange">
              <button
                className="rb-big"
                disabled={!hasDoc}
                onClick={() => onCommand('selection-pane')}
              >
                <span className="rb-big-icon">
                  <Og name="arrangeSelectionPane" size={BIG} />
                </span>
                <span>{t('paneSelTitle')}</span>
              </button>
              <div className="rb-col">
                {(
                  [
                    // Rotate Right 90° shares the Rotate menu's glyph (one action, its menu)
                    [
                      90,
                      'ribbonRotateRight',
                      <Og key="r" name="arrangeRotate" size={STACK_ICON} />,
                    ],
                    [
                      -90,
                      'ribbonRotateLeft',
                      <Sg key="l" name="arrangeRotateLeft" size={STACK_ICON} />,
                    ],
                  ] as const
                ).map(([delta, key, Icon]) => (
                  <button
                    key={key}
                    className="rb-small"
                    disabled={!onPictureRotate || contextElementType !== 'picture'}
                    onClick={() => onPictureRotate?.(delta)}
                  >
                    {Icon}
                    <span>{t(key)}</span>
                  </button>
                ))}
              </div>
              <div className="rb-col">
                {(
                  [
                    ['h', 'ribbonFlipH', 'flipHorizontal'],
                    ['v', 'ribbonFlipV', 'flipVertical'],
                  ] as const
                ).map(([axis, key, Icon]) => (
                  <button
                    key={key}
                    className="rb-small"
                    disabled={!onFlip || contextElementType !== 'picture'}
                    onClick={() => onFlip?.(axis)}
                  >
                    <Fl name={Icon} size={STACK_ICON} />
                    <span>{t(key)}</span>
                  </button>
                ))}
              </div>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupSize')}>
              {keyDrop(
                'picCrop',
                false,
                <Og name="crop" size={BIG} />,
                t('ribbonCrop'),
                !onPictureCropCommand || !pictureOnly,
                <CropMenu
                  cropping={!!cropActive}
                  cropped={!!contextPicture?.cropped}
                  single={!!contextPicture?.cropSingle}
                  croppable={!!contextPicture?.croppable}
                  onCommand={(cmd) => {
                    setInsertDrop(null)
                    onPictureCropCommand?.(cmd)
                  }}
                />,
              )}
              <PictureSizeFields
                box={contextPicture?.box ?? null}
                scale={contextPicture?.scale ?? 1}
                disabled={!onPictureSize || !contextPicture?.single}
                aspectLocked={!!contextPicture?.aspectLocked}
                onAspectLock={(locked) =>
                  contextPicture && onAspectLock?.(contextPicture.sourceId, locked)
                }
                onCommit={(size) => onPictureSize?.(size)}
              />
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupPanes')}>
              <button
                className={`rb-big ${formatOpen ? 'active' : ''}`}
                disabled={!hasDoc}
                onClick={onToggleFormat}
              >
                <span className="rb-big-icon">
                  <Sg name="formatPane" size={BIG} />
                </span>
                <span>{t('ribbonFormatPane')}</span>
              </button>
            </Group>
          </>
        ) : tab === 'model3dFormat' ? (
          <Group label={t('ribbonModel3dViews')}>
            <button
              className="rb-big"
              disabled={!onModel3dView}
              onClick={() => onModel3dView?.(NO_ROTATION)}
            >
              <span className="rb-big-icon">
                <Sg name="model3dReset" size={BIG} />
              </span>
              <span>{t('ribbonModel3dReset')}</span>
            </button>
            {[0, 3, 6].map((start) => (
              <div key={start} className="rb-col">
                {MODEL3D_VIEWS.slice(start, start + 3).map(({ label, rot }) => (
                  <button
                    key={label}
                    className="rb-small"
                    disabled={!onModel3dView}
                    onClick={() => onModel3dView?.(rot)}
                  >
                    {/* each view its own cube, the face it turns to the camera lit */}
                    <Sg name={MODEL3D_VIEW_GLYPH[label] ?? 'model3dFront'} size={STACK_ICON} />
                    <span>{t(label)}</span>
                  </button>
                ))}
              </div>
            ))}
          </Group>
        ) : tab === 'shapeFormat' ? (
          <>
            <Group label={t('ribbonShapes')} groupId="shpInsert">
              <div className="rb-col rb-stack3">
                <button
                  className="rb-small"
                  disabled={!hasDoc}
                  onClick={() => onPickShape('textbox')}
                >
                  <Og name="textBox" size={STACK_ICON} />
                  <span>{t('ribbonTextBox')}</span>
                </button>
                <div
                  className="rb-drop-wrap"
                  // the trigger's mousedown sweeps the gallery shut before its click runs
                  onMouseDownCapture={() => (galleryWasOpen.current = changeShapeOpen)}
                >
                  {dropTrigger({
                    small: true,
                    open: insertDrop === 'shpEdit' || changeShapeOpen,
                    disabled: !onChangeShape && !onEditPoints && !onRerouteConnectors,
                    panel: 'insert',
                    onToggle: () => {
                      setChangeShapeOpen(false)
                      setInsertDrop((v) =>
                        v === 'shpEdit' || galleryWasOpen.current ? null : 'shpEdit',
                      )
                    },
                    icon: <Sg name="editShape" size={STACK_ICON} />,
                    label: t('ribbonEditShape'),
                    tip: t('ribbonEditShape'),
                  })}
                  {insertDrop === 'shpEdit' && (
                    <div className="rb-drop rb-menu" onMouseDown={(e) => e.stopPropagation()}>
                      <button
                        disabled={!onChangeShape}
                        onMouseDown={(e) => e.preventDefault()}
                        onClick={() => {
                          setInsertDrop(null)
                          setChangeShapeOpen(true)
                        }}
                      >
                        <Mg name="changeShape" />
                        {t('ribbonChangeShape')}
                      </button>
                      <div className="rb-menu-sep" />
                      <button
                        disabled={!onEditPoints}
                        onMouseDown={(e) => e.preventDefault()}
                        onClick={() => {
                          setInsertDrop(null)
                          onEditPoints?.()
                        }}
                      >
                        <Mg name="editPoints" />
                        {t('appCtxEditPoints')}
                      </button>
                      <button
                        disabled={!onRerouteConnectors}
                        onMouseDown={(e) => e.preventDefault()}
                        onClick={() => {
                          setInsertDrop(null)
                          onRerouteConnectors?.()
                        }}
                      >
                        <Mg name="reroute" />
                        {t('ribbonRerouteConnectors')}
                      </button>
                    </div>
                  )}
                  {changeShapeOpen && (
                    <div className="rb-drop" onMouseDown={(e) => e.stopPropagation()}>
                      <ShapeGalleryContent
                        ribbon
                        onPick={(prst) => {
                          setChangeShapeOpen(false)
                          onChangeShape?.(prst)
                        }}
                      />
                    </div>
                  )}
                </div>
                {keyDrop(
                  'mergeShapes',
                  true,
                  <Fl name="mergeShapes" size={STACK_ICON} />,
                  t('ribbonMergeShapes'),
                  !onMergeShapes,
                  <div className="rb-menu">
                    {MERGE_MODES.map(([mode, label, glyph]) => (
                      <button
                        key={mode}
                        onMouseDown={(e) => e.preventDefault()}
                        onClick={() => {
                          setInsertDrop(null)
                          onMergeShapes?.(mode)
                        }}
                      >
                        <Mg name={glyph} />
                        {t(label)}
                      </button>
                    ))}
                  </div>,
                )}
              </div>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupShapeStyle')} groupId="shpStyles">
              {shapeStyleControl(false, !!onShapeStyle, t('ribbonQuickStyles'))}
              <div className="rb-col rb-stack3">
                {shapeFillControl(true, !!onShapeFill, t('ribbonShapeFill'))}
                {shapeOutlineControl(true, !!onPictureStroke, t('ribbonShapeOutline'))}
                {keyDrop(
                  'shapeEffects',
                  true,
                  <Fl name="pictureEffects" size={STACK_ICON} />,
                  t('ribbonShapeEffects'),
                  !onShapeEffects || !hasEffectTargets,
                  <EffectsMenu
                    sections={shapeFx}
                    onPick={(effects) => {
                      setInsertDrop(null)
                      onShapeEffects?.(effects)
                    }}
                    onOptions={effectOptions(false)}
                  />,
                )}
              </div>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupWordArt')} groupId="shpWordArt">
              <div className="rb-col rb-stack3">
                {keyDrop(
                  'textFill',
                  true,
                  <Og name="fontColor" size={STACK_ICON} />,
                  t('ribbonTextFill'),
                  !shapeTextTarget,
                  <ColorPicker
                    value={null}
                    strings={colorStrings}
                    onPick={(hex, theme) => {
                      if (!hex) return
                      setInsertDrop(null)
                      if (editing) onTextColor(hex, theme)
                      else onElementTextColor(hex, theme)
                    }}
                  />,
                  true,
                )}
                {keyDrop(
                  'textOutline',
                  true,
                  <Sg name="textOutline" size={STACK_ICON} />,
                  t('ribbonTextOutline'),
                  !onTextOutline || !shapeTextTarget,
                  <div className="rb-menu">
                    <button
                      className="rb-none-row"
                      onMouseDown={(e) => e.preventDefault()}
                      onClick={() => {
                        setInsertDrop(null)
                        onTextOutline?.(null)
                      }}
                    >
                      {t('paneFormatNoOutline')}
                    </button>
                    <div className="rb-menu-sep" />
                    <ColorPicker
                      value={null}
                      strings={colorStrings}
                      onPick={(hex) => {
                        if (!hex) return
                        setInsertDrop(null)
                        onTextOutline?.({ color: hex })
                      }}
                    />
                    <div className="rb-menu-sep" />
                    {[0.75, 1, 1.5, 2.25, 3].map((pt) => (
                      <button
                        key={pt}
                        className="rb-choice-row"
                        onMouseDown={(e) => e.preventDefault()}
                        onClick={() => {
                          setInsertDrop(null)
                          onTextOutline?.({ widthPt: pt })
                        }}
                      >
                        {`${pt} pt`}
                        <LinePreview widthPt={pt} />
                      </button>
                    ))}
                  </div>,
                )}
                {keyDrop(
                  'textEffects',
                  true,
                  <Og name="textEffects" size={STACK_ICON} />,
                  t('ribbonTextEffects'),
                  !onTextEffects || !shapeTextTarget,
                  <EffectsMenu
                    sections={textFx}
                    onPick={({ shadow, glow, reflection, warp, camera, bevel, extrusion }) => {
                      setInsertDrop(null)
                      onTextEffects?.({
                        ...(shadow !== undefined ? { shadow } : {}),
                        ...(glow !== undefined ? { glow } : {}),
                        ...(reflection !== undefined ? { reflection } : {}),
                        ...(warp !== undefined ? { warp } : {}),
                        ...(camera !== undefined ? { camera } : {}),
                        ...(bevel !== undefined ? { bevel } : {}),
                        ...(extrusion !== undefined ? { extrusion } : {}),
                      })
                    }}
                    onOptions={effectOptions(true)}
                  />,
                )}
              </div>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonPicAccessibility')}>
              <button
                className="rb-big"
                disabled={!onObjectAltText || !contextObject}
                onClick={onObjectAltText}
              >
                <span className="rb-big-icon">
                  <Og name="altText" size={BIG} />
                </span>
                <span>{t('ribbonPicAltText')}</span>
              </button>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupArrange')} groupId="shpArrange">
              <div className="rb-col rb-stack3">
                {keyDrop(
                  'shpForward',
                  true,
                  <Og name="arrangeForward" size={STACK_ICON} />,
                  t('appCtxBringForward'),
                  !hasDoc,
                  arrangeRows([arrangeRow('bring-forward'), arrangeRow('bring-to-front')]),
                )}
                {keyDrop(
                  'shpBackward',
                  true,
                  <Og name="arrangeBackward" size={STACK_ICON} />,
                  t('appCtxSendBackward'),
                  !hasDoc,
                  arrangeRows([arrangeRow('send-backward'), arrangeRow('send-to-back')]),
                )}
                <button
                  className="rb-small"
                  disabled={!hasDoc}
                  onMouseDown={(e) => e.preventDefault()}
                  onClick={() => onCommand('selection-pane')}
                >
                  <Og name="arrangeSelectionPane" size={STACK_ICON} />
                  <span>{t('paneSelTitle')}</span>
                </button>
              </div>
              <div className="rb-col rb-stack3">
                {keyDrop(
                  'shpReorder',
                  true,
                  <Fl name="reorderObjects" size={STACK_ICON} />,
                  t('ribbonReorderObjects'),
                  !hasDoc,
                  arrangeRows(REORDER_ROWS),
                )}
                {keyDrop(
                  'shpAlign',
                  true,
                  <Og name="arrangeAlign" size={STACK_ICON} />,
                  t('ribbonAlignMenu'),
                  !hasDoc,
                  <div className="rb-menu rb-menu-wide" data-rb-menu="" onKeyDown={onMenuArrowKeys}>
                    {(
                      [
                        ['paneTextDirH', ALIGN_ROWS.slice(0, 3)],
                        ['paneTextDirV', ALIGN_ROWS.slice(3, 6)],
                        ['ribbonShpDistribute', ALIGN_ROWS.slice(6, 8)],
                      ] as const
                    ).map(([title, rows], i) => (
                      <React.Fragment key={title}>
                        {i > 0 && <div className="rb-menu-sep" />}
                        <div className="rb-drop-title">{t(title)}</div>
                        {arrangeRows(rows, true)}
                      </React.Fragment>
                    ))}
                    <div className="rb-menu-sep" />
                    {arrangeRows(ALIGN_TARGET_ROWS, true)}
                  </div>,
                )}
                {keyDrop(
                  'shpGroup',
                  true,
                  <Og name="arrangeGroup" size={STACK_ICON} />,
                  t('appCtxGroup'),
                  !hasDoc,
                  arrangeRows([arrangeRow('group'), arrangeRow('regroup'), arrangeRow('ungroup')]),
                )}
              </div>
              <div className="rb-col rb-stack3">
                {keyDrop(
                  'shpRotate',
                  true,
                  <Og name="arrangeRotate" size={STACK_ICON} />,
                  t('appCtxRotate'),
                  !hasDoc,
                  arrangeRows(ROTATE_ENTRIES),
                )}
              </div>
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupSize')} groupId="shpSize">
              <PictureSizeFields
                box={contextObject?.box ?? null}
                scale={contextObject?.scale ?? 1}
                disabled={!onObjectSize || !contextObject}
                aspectLocked={!!contextObject?.aspectLocked}
                onAspectLock={(locked) =>
                  contextObject && onAspectLock?.(contextObject.sourceId, locked)
                }
                onCommit={(size) => onObjectSize?.(size)}
              />
            </Group>
            <div className="ribbon-sep" />
            <Group label={t('ribbonGroupPanes')}>
              <button
                className={`rb-big ${formatOpen ? 'active' : ''}`}
                disabled={!hasDoc}
                onClick={onToggleFormat}
              >
                <span className="rb-big-icon">
                  <Sg name="formatPane" size={BIG} />
                </span>
                <span>{t('ribbonFormatPane')}</span>
              </button>
            </Group>
          </>
        ) : null}
      </div>
      <RibbonEdgeScroll />
    </div>
  )
}
