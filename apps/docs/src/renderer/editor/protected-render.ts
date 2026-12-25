import type { Node as PmNode } from '@tiptap/pm/model'
import {
  asciiFamilyResolver,
  eaFamilyResolver,
  runFaceDecls,
  type FaceOf,
} from '../text-layout/run-faces'
import {
  inlineRunsOf,
  runIsRtl,
  inlineSegments,
  segmentsOfRun,
  type InlineSegments,
} from '../text-layout/inline-segments'
import {} from '@tiptap/pm/state'
import type { EditorView } from '@tiptap/pm/view'
import {} from '@tiptap/pm/tables'
import { WORDART_PRESETS, wordArtStrokePx } from '@genoffice/ui'
import {
  autospaceMode,
  cssAutoLineMult,
  balancedSpaceWideningOn,
  docEastAsiaLang,
  cssInheritedLineBase,
  cssLineHeight,
  isCjk,
  mixedLatinLineFactor,
  paraLineFactorCss,
  runLetterSpacingCss,
  fontKerningCss,
  textHasComplexScript,
  SPACE_ONLY_RE,
  inlineLiftLineMultiple,
} from '../line-metrics'
import {
  cjkDeclaredLineFactor,
  cssFontFamily,
  lineHeightFactor,
  scriptSizeDecl,
} from '../text-layout/font-rules'
import {
  custGeomBackgroundCss,
  isStraightLineKind,
  shapeBackgroundCss,
  shapePaths,
  shapeTextInsetsPx,
} from './shape-svg'
import {
  pictureFilterCss,
  pictureLayerDecls,
  runPicturePaintDecls,
  pictureTransformFns,
  quarterTurnInsetPx,
  quarterTurnMarginCss,
} from './image-rotation'
import {
  DK_SIDE,
  dkBackground,
  dkBackgroundImage,
  dkBorder,
  dkColor,
  type DkBorderSide,
} from './dark-page'
import { hfCellGeometry, hfCellParaBox, hfRowStyle } from './hf-dom'
import {
  resolveAnchor,
  tableFloatAnchor,
  tableFloatCss,
  tableFloatDistancePx,
  textboxAnchor,
} from './anchor-geometry'
import { fromRuns, wrapsLtrRuns } from './para-layout-spec'
import { INLINE_RULE_CLASS, inlineRuleDecls } from './inline-rule'
import { fillInk } from './shading-ink'
import { textColorDecls } from './text-color'
import { textOutlineDecl } from './text-outline'
import { drawChartStage } from './chart-stage'
import { staticRunReflections } from './text-reflection'
import {
  doubleStrikeDecl,
  glowDecl,
  paperColorEffect,
  positionDecl,
  textEffectDecls,
  textFillDecls,
} from './text-effects'
import { t } from '../i18n/locale'
import {
  effectiveCellBorders,
  effectiveCellFill,
  lumHex,
  type ChartDisplay,
  type FieldDisplay,
  type FormulaDisplay,
  type ParaFormat,
  type Run,
  type TableModel,
  type TableParagraph,
  type TextboxDisplay,
  type TextboxParaDisplay,
  type AutoSpace,
} from '@genoffice/docx-engine'

/**
 * Custom schema mirroring the docx-engine Block model 1:1.
 * Every top-level node carries `docxIndex` (patch anchor, null = new) and
 * `aiChanged` (diff highlighting for AI edits).
 */

import {
  DomSpec,
  ProtectedContentEditor,
  TableBordersAttr,
  bdDeltaCss,
  borderLineCss,
  cellClipStyle,
  borderWidthPx,
  cellPadCss,
  type AsciiFamilyOf,
  type ListNumberingStorage,
  modelEdgeBorders,
  outerBorderPx,
  cellVAlignGridCss,
  cellWritingMode,
  preventProtectedLineBreak,
  protectedText,
  rowHeightCss,
  rowPadVarsCss,
  tableBordersCss,
  tableRowEatCss,
} from './extensions'
import {
  cellClipTwips,
  cellSpacingBorderPx,
  cellSpacingGridSharesTwips,
  collapsedCellBw,
} from './convert'
import { modelWidthInput, tablePositionCss, tableWidthCss } from './table-geometry'
import { cellDiagonalCss, cellPadPx } from './border-metrics'
import { effectiveRPrCss } from './effective-css'

// Word: links and TOC entries jump on modifier+click only
const jumpHint = () =>
  navigator.platform.toLowerCase().includes('mac') ? t('editorJumpHintMac') : t('editorJumpHintWin')

/** w:leader glyphs Word repeats at their natural advance (heavy = bold underscores) */
const TOC_LEADER_GLYPH: Record<NonNullable<FieldDisplay['leader']>, string> = {
  none: '',
  dot: '.',
  hyphen: '-',
  underscore: '_',
  heavy: '_',
  middleDot: '\u00b7',
}

/** a direct exact/atLeast rule pins the field line's auto multiple to 1 (autoLineMultOf) */
function fixedLineRule(field: FieldDisplay): boolean {
  return (field.lineRule === 'exact' && !!field.lineRawTwips) || field.lineRule === 'atLeast'
}

/** what follows a TOC entry's title: nothing, the page after a separator, or leader + page behind the right tab */
function tocTailSpec(field: FieldDisplay): DomSpec[] {
  if (field.noPage) return []
  const page: DomSpec = [
    'span',
    { class: 'doc-toc-page', contenteditable: 'false' },
    ...(field.rightRuns?.length
      ? field.rightRuns.map((r): DomSpec => [
          'span',
          {
            style: `${r.bold ? 'font-weight:bold;' : ''}${r.italic ? 'font-style:italic;' : ''}`,
          },
          r.text,
        ])
      : [field.right ?? '']),
  ]
  if (field.pageSep !== undefined)
    return field.right
      ? [['span', { class: 'doc-toc-sep', contenteditable: 'false' }, field.pageSep], page]
      : [page]
  return [
    [
      'span',
      { class: 'doc-toc-tail', contenteditable: 'false' },
      // real leader glyphs (clipped to the free width), not a border decoration:
      // Word/LO leader dots are text, and exported-PDF text comparison sees them
      [
        'span',
        {
          class: `doc-toc-dots${field.leader === 'heavy' ? ' doc-toc-leader-heavy' : ''}`,
          contenteditable: 'false',
        },
        TOC_LEADER_GLYPH[field.leader ?? 'dot'].repeat(220),
      ],
      page,
    ],
  ]
}

/** Rendering of a field result; safe visible text becomes editable on double-click. */
export function renderFieldSpec(field: FieldDisplay): DomSpec | null {
  if (field.kind === 'tocLine') {
    const attrs: Record<string, string> = {
      class: `doc-toc-line doc-toc-l${Math.min(field.level ?? 1, 4)}${field.deleted ? ' doc-del' : ''}`,
      'data-toc-title': field.left ?? '',
      ...(field.noLink ? { 'data-toc-nolink': '' } : { title: jumpHint() }),
    }
    if (field.anchor) attrs['data-toc-anchor'] = field.anchor
    const titleAttrs: Record<string, string> = { class: 'doc-toc-title', contenteditable: 'false' }
    if (field.runStyleId) titleAttrs['data-style'] = field.runStyleId
    // direct pPr/run metrics of the entry paragraph beat the inherited body size
    const tocStyles: string[] = []
    if (field.fontFamily) {
      // a CJK run behind a Latin leading run ("1.1 " + KaiTi title) still sets
      // the line: Word meters it by the tallest face on it (36pt, not 18pt, on
      // an 18pt grid)
      const ea = field.eaFontFamily
      const factor = Math.max(
        field.pageFontFamily || field.numFontFamily
          ? mixedLatinLineFactor(
              [field.fontFamily, field.pageFontFamily, field.numFontFamily].filter(
                (f): f is string => !!f,
              ),
            )
          : lineHeightFactor(field.fontFamily),
        ea ? (cjkDeclaredLineFactor(ea) ?? lineHeightFactor(ea)) : 0,
      )
      tocStyles.push(`--doc-line-factor:${factor}`)
    } else {
      // style-only face: the entry's script picks the per-style factor var like
      // any paragraph (Arial TOC1 under a Calibri body: 1.15, not the body's 1.22)
      tocStyles.push(
        `--doc-line-factor:${paraLineFactorCss(`${field.num ?? ''}${field.left ?? ''}${field.right ?? ''}`)}`,
      )
    }
    tocStyles.push(...effectiveRPrCss({ sizeHalfPoints: field.szHalfPoints, ...field }))
    const tocLh = cssLineHeight(field.lineRule, field.lineRawTwips, field.lineSpacing)
    // an own factor needs its own strut: the inherited computed line-height
    // would carry the body face's factor; the inherited multiple still applies
    // (same --doc-line-max contract as cssLineHeight)
    if (tocLh) tocStyles.push(`line-height:${tocLh}`)
    else
      tocStyles.push(
        'line-height:var(--doc-line-max, calc(var(--doc-line-factor,1.2) * var(--doc-line-mult,1)))',
      )
    // --doc-line-max reads the multiple from this var on the same element
    const tocMult = cssAutoLineMult(field.lineRule, field.lineRawTwips, field.lineSpacing)
    if (tocMult && tocMult !== 1) tocStyles.push(`--doc-line-mult:${tocMult}`)
    else if (fixedLineRule(field)) tocStyles.push('--doc-line-fixed:1')
    if (tocStyles.length > 0) attrs.style = tocStyles.join(';')
    const numAttrs: Record<string, string> = { class: 'doc-toc-num', contenteditable: 'false' }
    const bodyAttrs: Record<string, string> = { class: 'doc-toc-body', contenteditable: 'false' }
    const bodyStyles: string[] = []
    if (field.indentLeftTwips != null)
      bodyStyles.push(`--doc-toc-indent:${field.indentLeftTwips / 20}pt`)
    // Word: the number's tab jumps to the left stop, so the number is a cell at
    // least as wide as the stop; the first line keeps the paragraph's (hanging) indent
    const numStyles: string[] = []
    if (field.num && field.numTabTwips) numStyles.push(`min-width:${field.numTabTwips / 20}pt`)
    // the strut already holds the union of the faces on the line; the number's own box must not add to it
    if (field.numFontFamily)
      numStyles.push(`font-family:${cssFontFamily(field.numFontFamily)}`, 'line-height:0')
    if (numStyles.length > 0) numAttrs.style = numStyles.join(';')
    if (field.hangTwips) bodyStyles.push(`--doc-toc-hang:${field.hangTwips / 20}pt`)
    if (field.rightTabTwips) bodyStyles.push(`--doc-toc-stop:${field.rightTabTwips / 20}pt`)
    if (bodyStyles.length > 0) bodyAttrs.style = bodyStyles.join(';')
    const num: DomSpec[] = field.num ? [['span', numAttrs, field.num]] : []
    // Word: the title wraps across the full column; the right tab's leader and
    // page close the LAST line when they fit after it, else they take a line of
    // their own. The body is an inline flow doing that; TabLayoutView measures
    // the last title line and sizes --doc-toc-gap on the tail.
    return [
      'div',
      attrs,
      [
        'span',
        bodyAttrs,
        ...num,
        [
          'span',
          titleAttrs,
          ...(field.leftRuns?.length
            ? field.leftRuns.map((r): DomSpec => [
                'span',
                {
                  style: `${r.bold ? 'font-weight:bold;' : ''}${r.italic ? 'font-style:italic;' : ''}${r.underline ? 'text-decoration:underline;' : ''}`,
                },
                r.text,
              ])
            : [field.left || '\u00a0']),
        ],
        ...tocTailSpec(field),
      ],
    ]
  }
  if (field.kind === 'pageBreak') {
    return ['div', { class: 'doc-field-pagebreak' }, ['span', {}, t('editorPageBreak')]]
  }
  if (field.kind === 'text' && (field.left || field.emptyLine)) {
    // carry the result runs' face/size: the passthrough div otherwise inherits
    // the document default and mis-snaps on a typed line grid. Spaces must
    // survive inline: prosemirror-view injects a higher-specificity
    // `.ProseMirror [contenteditable=false] { white-space: normal }`
    const styles: string[] = ['white-space:pre-wrap']
    if (field.align) styles.push(`text-align:${field.align}`)
    if (field.fontFamily) styles.push(`--doc-line-factor:${lineHeightFactor(field.fontFamily)}`)
    styles.push(
      ...effectiveRPrCss({ sizeHalfPoints: field.szHalfPoints, fontFamily: field.fontFamily }),
    )
    if (field.szHalfPoints || field.fontFamily || field.lineRule) {
      // explicit w:spacing beats the single-spacing snap; either way the line
      // strut must recompute from the field's own size/face, not the
      // wrapper's document-default computed box
      styles.push(
        `line-height:${cssLineHeight(field.lineRule, field.lineRawTwips, field.lineSpacing) ?? cssInheritedLineBase()}`,
      )
      const mult = cssAutoLineMult(field.lineRule, field.lineRawTwips, field.lineSpacing)
      if (mult && mult !== 1) styles.push(`--doc-line-mult:${mult}`)
      else if (fixedLineRule(field)) styles.push('--doc-line-fixed:1')
    }
    const attrs: Record<string, string> = {
      class: 'doc-field-text',
      contenteditable: 'false',
      style: styles.join(';'),
    }
    // formatted result runs (italic citations, a drop-cap letter before body
    // text); the wrapper keeps the dominant size for the line strut
    // EQ layouts: the MathML host is empty in the spec; buildProtectedDom fills it
    if (field.emptyLine) return ['div', attrs, '\u00a0']
    if (field.runs) {
      const segs = loneRunSegments(field.runs)
      return [
        'div',
        attrs,
        ...field.runs.flatMap((r, k) => {
          if (!r.math) return runSpanSpecs(r, undefined, segs[k])
          const [, style] = textSpanSpec({ ...r, link: undefined }) as [string, object]
          const attrs = {
            ...style,
            class: 'doc-inline-math doc-field-math',
            'data-omml': r.math.omml,
          }
          return [['span', attrs, r.text] as DomSpec]
        }),
      ]
    }
    return ['div', attrs, field.left]
  }
  return null
}

export function renderFormulaSpec(formula: FormulaDisplay): DomSpec {
  const sizeCss = effectiveRPrCss(formula)
  const size: Record<string, string> = sizeCss.length ? { style: sizeCss.join(';') } : {}
  const tokenStrip: DomSpec = [
    'span',
    { class: 'doc-formula' + (formula.mathml ? ' doc-formula-has-math' : ''), ...size },
    ...formula.tokens.map((token, index): DomSpec => [
      'span',
      {
        class: 'doc-formula-token',
        'data-token-index': String(index),
        contenteditable: 'false',
      },
      token || '\u00a0',
    ]),
  ]
  if (!formula.mathml) return tokenStrip
  // the MathML host is empty in the spec; buildProtectedDom injects the markup
  // (renderSpec cannot emit raw MathML)
  return [
    'span',
    { class: 'doc-formula-wrap' },
    ['span', { class: 'doc-formula-math', contenteditable: 'false', ...size }],
    tokenStrip,
  ]
}

// ---- embedded charts: SVG preview + editable data grid ----

/** Office theme default accent colors, used for new charts / theme-less docs */
const CHART_PALETTE = ['4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47']

/** series/point cycle color; repeat rounds darken like Word (accentN lumMod 60%) */
function chartColor(chart: ChartDisplay, i: number): string {
  const palette = chart.palette?.length ? chart.palette : CHART_PALETTE
  const base = palette[i % palette.length]
  const round = Math.floor(i / palette.length)
  return `#${round > 0 ? lumHex(base, 0.6 ** round, 0) : base}`
}

/** explicit c:ser fill beats the style cycle */
function seriesColor(chart: ChartDisplay, s: number): string {
  const explicit = chart.series[s]?.color
  return explicit ? `#${explicit}` : chartColor(chart, s)
}

/** per-point fill (pie slices): c:dPt beats the cycle */
function pointColor(chart: ChartDisplay, s: number, i: number): string {
  const explicit = chart.series[s]?.pointColors?.[i]
  return explicit ? `#${explicit}` : chartColor(chart, i)
}

/**
 * Iterative max/min, for arrays whose length comes from the document. A chart
 * part may declare up to MAX_CHART_CACHE_POINTS cached points while carrying a
 * handful of <c:pt>, and cachePoints densifies the array to the declared count,
 * so `categories` and the series `values` reach this file a million long.
 * Spreading one of those into a Math.max/Math.min call overflows the argument
 * limit (V8 throws at roughly 200k arguments). `seed` carries the extra value
 * the spread call mixed in, and keeps the empty-array results of a bare
 * Math.max() / Math.min() (-Infinity / Infinity).
 */
function maxNum(values: ArrayLike<number>, seed: number): number {
  let out = seed
  for (let i = 0; i < values.length; i++) out = Math.max(out, values[i])
  return out
}

function minNum(values: ArrayLike<number>, seed: number): number {
  let out = seed
  for (let i = 0; i < values.length; i++) out = Math.min(out, values[i])
  return out
}

/**
 * Chart preview + data grid. The grid is a chart data sheet
 * (rows = series, columns = categories); its cells and the title become
 * editable on double-click, everything else stays protected.
 */
export function renderChartSpec(chart: ChartDisplay): DomSpec {
  const frame: DomSpec[] = []
  if (chart.title !== undefined) {
    const titleStyle: Record<string, string> =
      chart.titleFontPt !== undefined
        ? {
            style:
              `font-size:${chart.titleFontPt}pt;height:${chartTitleRowPx(chart)}px;` +
              `line-height:${Math.round(chart.titleFontPt * PT_TO_PX * 1.2)}px`,
          }
        : {}
    frame.push([
      'div',
      { class: 'doc-chart-title', contenteditable: 'false', ...titleStyle },
      chart.title || '\u00a0',
    ])
  }
  // SVG preview drawn imperatively after mount (renderSpec has no SVG namespace)
  frame.push(['div', { class: 'doc-chart-canvas' }])
  // the chart-area border encloses title + plot; an inset shadow keeps the
  // wp:extent box size, which a CSS border would grow
  const children: DomSpec[] = [
    [
      'div',
      {
        class: 'doc-chart-frame',
        style:
          `width:${chartPlotWidth(chart)}px` +
          (chart.frameLine ? `;box-shadow:inset 0 0 0 1px #${chart.frameLine}` : ''),
      },
      ...frame,
    ],
  ]

  const colCount = maxNum(
    chart.series.map((s) => s.values.length),
    chart.categories.length,
  )
  const headCells: DomSpec[] = [['th', { class: 'doc-chart-corner' }, '\u00a0']]
  for (let c = 0; c < colCount; c++) {
    headCells.push([
      'th',
      { class: 'doc-chart-cell doc-chart-cat', 'data-cat': String(c), contenteditable: 'false' },
      chart.categories[c] || '\u00a0',
    ])
  }
  const rows: DomSpec[] = [['tr', {}, ...headCells]]
  chart.series.forEach((ser, s) => {
    const cells: DomSpec[] = [
      [
        'th',
        {
          class: `doc-chart-name${ser.name !== undefined ? ' doc-chart-cell' : ''}`,
          'data-ser': String(s),
          contenteditable: 'false',
          style: `border-left-color:${seriesColor(chart, s)}`,
        },
        ser.name ?? t('editorChartSeries', { num: s + 1 }),
      ],
    ]
    for (let c = 0; c < colCount; c++) {
      const value = ser.values[c]
      cells.push([
        'td',
        {
          // cache gaps have no pt to patch; they stay read-only
          class: value === null ? 'doc-chart-gap' : 'doc-chart-cell doc-chart-val',
          'data-ser': String(s),
          'data-val': String(c),
          contenteditable: 'false',
        },
        value === null || value === undefined ? '' : String(value),
      ])
    }
    rows.push(['tr', {}, ...cells])
  })
  children.push(['table', { class: 'doc-chart-data' }, ...rows])

  return ['div', { class: 'doc-chart' }, ...children]
}

const SVG_NS = 'http://www.w3.org/2000/svg'

/** round up to a 1/2/5×10ⁿ "nice" axis step */
function niceStep(target: number): number {
  const pow = 10 ** Math.floor(Math.log10(Math.max(target, 1e-9)))
  const n = target / pow
  return (n <= 1 ? 1 : n <= 2 ? 2 : n <= 5 ? 5 : 10) * pow
}

interface ChartGeom {
  width: number
  height: number
  left: number
  right: number
  top: number
  bottom: number
  /** side-legend gutters; pies center in the remaining box (axes use left/right) */
  sideLeft?: number
  sideRight?: number
  /** a data table under the plot carries the category texts */
  noCatLabels?: boolean
  /** axis tick-label size in px (explicit c:txPr sz, else 10) */
  labelPx?: number
}

export function chartPlotWidth(chart: ChartDisplay): number {
  // an authored wp:extent is kept as-is: Word renders the drawn width even when
  // it exceeds the column (the cap bounds only the default and the resize UI)
  return chart.widthPx ?? Math.min(560, CHART_MAX_WIDTH_PX)
}

/** c:marker/c:size default (5pt) in px */
const MARKER_PX = (5 * 96) / 72

/** Office's automatic marker symbol sequence by series index */
const MARKER_SHAPES = ['diamond', 'square', 'triangle', 'x', 'star', 'circle', 'plus', 'dash']

function drawMarker(svg: Element, x: number, y: number, s: number, color: string): void {
  const h = MARKER_PX / 2
  const shape = MARKER_SHAPES[s % MARKER_SHAPES.length]
  const line = (x1: number, y1: number, x2: number, y2: number) =>
    svgEl(svg, 'line', {
      x1: String(x1),
      y1: String(y1),
      x2: String(x2),
      y2: String(y2),
      stroke: color,
      'stroke-width': '1.5',
    })
  if (shape === 'square') {
    svgEl(svg, 'rect', {
      x: String(x - h),
      y: String(y - h),
      width: String(MARKER_PX),
      height: String(MARKER_PX),
      fill: color,
    })
  } else if (shape === 'diamond') {
    svgEl(svg, 'polygon', {
      points: `${x},${y - h} ${x + h},${y} ${x},${y + h} ${x - h},${y}`,
      fill: color,
    })
  } else if (shape === 'triangle') {
    svgEl(svg, 'polygon', {
      points: `${x},${y - h} ${x + h},${y + h} ${x - h},${y + h}`,
      fill: color,
    })
  } else if (shape === 'circle') {
    svgEl(svg, 'circle', { cx: String(x), cy: String(y), r: String(h), fill: color })
  } else if (shape === 'dash') {
    svgEl(svg, 'rect', {
      x: String(x - h),
      y: String(y - 1.5),
      width: String(MARKER_PX),
      height: '3',
      fill: color,
    })
  } else {
    if (shape !== 'plus') {
      line(x - h, y - h, x + h, y + h)
      line(x - h, y + h, x + h, y - h)
    }
    if (shape !== 'x') {
      line(x - h, y, x + h, y)
      line(x, y - h, x, y + h)
    }
  }
}

/** widest a chart draws at; the resize handle clamps to this too so mouseup never snaps back */
export const CHART_MAX_WIDTH_PX = 660

/** height of the title row above the plot SVG; heightPx = title row + plot,
 * so the resize write-back must add it before storing the measured SVG height */
export const CHART_TITLE_ROW_PX = 22
const PT_TO_PX = 96 / 72

/** estimated text advance at a font size: CJK glyphs ~1em, Latin ~0.7em (0.55em at title sizes) */
function chartTextPx(text: string, fontPx: number, latinEm = 0.7): number {
  return [...text].reduce((w, ch) => w + fontPx * (isCjk(ch.codePointAt(0) ?? 0) ? 1 : latinEm), 0)
}

/** greedy word wrap (CJK breaks anywhere) for category labels that overflow their slot */
function wrapChartText(text: string, maxPx: number, fontPx: number): string[] {
  const lines: string[] = []
  let cur = ''
  for (const ch of text) {
    if (cur && chartTextPx(cur + ch, fontPx) > maxPx && lines.length < 2) {
      const space = cur.lastIndexOf(' ')
      if (space > 0 && !isCjk(ch.codePointAt(0) ?? 0)) {
        lines.push(cur.slice(0, space))
        cur = cur.slice(space + 1) + ch
      } else {
        lines.push(cur)
        cur = ch
      }
    } else cur += ch
  }
  if (cur) lines.push(cur)
  return lines.length ? lines : [text]
}

/** title row height; an explicit c:title size wraps inside the chart width like Word */
export function chartTitleRowPx(chart: ChartDisplay): number {
  if (chart.title === undefined) return 0
  if (chart.titleFontPt === undefined) return CHART_TITLE_ROW_PX
  const fontPx = chart.titleFontPt * PT_TO_PX
  const lines = Math.max(
    1,
    Math.ceil(chartTextPx(chart.title, fontPx, 0.55) / Math.max(1, chartPlotWidth(chart) - 16)),
  )
  return Math.round(lines * fontPx * 1.2 + 6)
}

/** inline size/color of document-authored chart text (beats the class defaults) */
function chartTextStyle(fontPt?: number, color?: string): Record<string, string> {
  const decls: string[] = []
  if (fontPt !== undefined) decls.push(`font-size:${Math.round(fontPt * PT_TO_PX * 10) / 10}px`)
  if (color) decls.push(`fill:#${color}`)
  return decls.length ? { style: decls.join(';') } : {}
}

/** c:numFmt subset for data labels: decimals from the 0s after '.', ',' switches grouping on */
function formatDataLabel(value: number, fmt?: string): string {
  if (!fmt || fmt === 'General') return formatAxisValue(value)
  const decimals = /\.(0+)/.exec(fmt)?.[1].length ?? 0
  const [int, frac] = Math.abs(value).toFixed(decimals).split('.')
  const grouped = fmt.includes(',') ? int.replace(/\B(?=(\d{3})+(?!\d))/g, ',') : int
  return (value < 0 ? '-' : '') + grouped + (frac ? `.${frac}` : '')
}

/** draw the read-only SVG preview into the node's .doc-chart-canvas */
export function drawChartSvg(dom: HTMLElement, chart: ChartDisplay | null): void {
  const canvas = dom.querySelector<HTMLElement>('.doc-chart-canvas')
  if (!canvas || !chart?.series.length) return
  // series-name legend inside the SVG: the data grid is an editing affordance
  // (hidden unless the block is selected), so the printed chart must carry the
  // legend itself, like Word/LibreOffice output. Pie legends list the
  // categories (one colored slice each), not the series.
  const isPie = chart.kind === 'pie'
  const isRadar = chart.kind === 'radar'
  // a surface is keyed by its value bands, not its series: the series are the rows of the grid
  const bands = chart.kind === 'surface' ? surfaceBands(chart) : null
  const legendNames = bands
    ? bands.labels
    : isPie
      ? chart.categories
      : chart.series.map((s, i) => s.name ?? t('editorChartSeries', { num: i + 1 }))
  // a stock chart draws every series in the one line colour, so its keys are that colour too
  const legendColor = (i: number) =>
    chart.kind === 'stock'
      ? STOCK_LINE.stroke
      : bands
        ? chartColor(chart, i)
        : isPie
          ? pointColor(chart, 0, i)
          : seriesColor(chart, i)
  const showLegend =
    !chart.noLegend &&
    (bands || isPie
      ? legendNames.length > 0
      : chart.series.length > 1 || chart.series.some((s) => s.name))
  // the title row renders above the SVG but Word draws the title inside the
  // drawing extent; shrink the plot so title + plot together fill heightPx,
  // or pagination gains ~22px per titled chart and drifts
  const titleRowPx = chartTitleRowPx(chart)
  const axisPt = chart.xAxis?.fontPt ?? chart.yAxis?.fontPt
  const labelPx = axisPt !== undefined ? axisPt * PT_TO_PX : 10
  const legendPx = chart.legendFontPt !== undefined ? chart.legendFontPt * PT_TO_PX : 10
  // horizontal bars put category labels on the y axis; reserve room for the longest one
  const catLabelPx = (s: string) => chartTextPx(s, labelPx)
  const legendTextPx = (s: string) => chartTextPx(s, legendPx)
  const maxCatPx = maxNum(chart.categories.map(catLabelPx), 0)
  const width = chartPlotWidth(chart)
  // l/r/tr legends stack vertically in a side gutter, like Word; other
  // positions (and legacy models without legendPos) keep the bottom row
  const sideLegend =
    showLegend && (chart.legendPos === 'l' || chart.legendPos === 'r' || chart.legendPos === 'tr')
  const topLegend = showLegend && chart.legendPos === 't'
  const legendW = sideLegend
    ? Math.min(Math.round(width * 0.35), 20 + maxNum(legendNames.map(legendTextPx), 0))
    : 0
  // bottom legends wrap into centered rows when the entries overflow the width, like Word
  const legendEntryW = (i: number) => 14 + legendTextPx(legendNames[i]) + 12
  const legendEntryH = Math.max(18, Math.round(legendPx * 1.8))
  const legendRows: number[][] = []
  if (showLegend && !sideLegend && !topLegend) {
    let row: number[] = []
    let rowW = 0
    legendNames.forEach((_, i) => {
      if (row.length > 0 && rowW + legendEntryW(i) > width - 8) {
        legendRows.push(row)
        row = []
        rowW = 0
      }
      row.push(i)
      rowW += legendEntryW(i)
    })
    if (row.length > 0) legendRows.push(row)
  }
  const bottomLegendPx = legendRows.length * legendEntryH
  const legendLeft = sideLegend && chart.legendPos === 'l'
  const cartesian = !isPie && !isRadar
  const xTitle = cartesian && !chart.xAxis?.deleted ? chart.xAxis?.title : undefined
  const yTitle = cartesian && !chart.yAxis?.deleted ? chart.yAxis?.title : undefined
  const tableRowH = 14
  const dataTable =
    chart.dataTable &&
    cartesian &&
    chart.kind !== 'scatter' &&
    chart.kind !== 'bubble' &&
    !(chart.kind === 'bar' && chart.horizontal)
      ? chart.dataTable
      : undefined
  const tableH = dataTable ? (chart.series.length + 1) * tableRowH : 0
  const geom: ChartGeom = {
    width,
    height: (chart.heightPx ?? 240) - titleRowPx,
    // also capped against the chart's own width: resize allows 120px-wide
    // charts, and a gutter wider than the plot would flip plotW negative
    left:
      (chart.kind === 'bar' && chart.horizontal
        ? Math.min(140, width * 0.4, 16 + maxCatPx)
        : Math.round(4.6 * labelPx)) +
      (legendLeft ? legendW : 0) +
      (yTitle ? 14 : 0),
    right: 12 + (sideLegend && !legendLeft ? legendW : 0),
    top: 12 + (topLegend ? 18 : 0),
    bottom:
      (dataTable ? 4 + tableH : Math.round(2.6 * labelPx)) + bottomLegendPx + (xTitle ? 14 : 0),
    ...(sideLegend ? (legendLeft ? { sideLeft: legendW } : { sideRight: legendW }) : {}),
    ...(dataTable ? { noCatLabels: true } : {}),
    labelPx,
  }
  // column charts wrap overflowing category labels inside their slot like Word
  // (a chart of the extension is sized by the labels it draws there, which are not always its
  // categories: a histogram's bins, a box and whisker's series)
  const slotLabels = chart.layout ? chartexSlotLabels(chart, chart.layout) : chart.categories
  if (
    cartesian &&
    !(chart.kind === 'bar' && chart.horizontal) &&
    !geom.noCatLabels &&
    slotLabels.length > 0
  ) {
    const slotW = (geom.width - geom.left - geom.right) / slotLabels.length
    const lines = maxNum(
      slotLabels.map((c) => wrapChartText(c, slotW - 4, labelPx).length),
      1,
    )
    geom.bottom += (lines - 1) * Math.round(labelPx * 1.2)
  }
  const svg = document.createElementNS(SVG_NS, 'svg')
  svg.setAttribute('viewBox', `0 0 ${geom.width} ${geom.height}`)
  svg.setAttribute('class', 'doc-chart-svg')
  svg.style.width = `${geom.width}px`
  svg.style.height = `${geom.height}px`

  // a 3-D chart is drawn whole on its stage, legend and axis texts included
  if (drawChartStage(svg, chart, geom.width, geom.height)) {
    canvas.replaceChildren(svg)
    return
  }
  if (chart.layout) drawChartex(svg, chart, geom, chart.layout)
  else if (isPie) drawPie(svg, chart, geom)
  else if (isRadar) drawRadar(svg, chart, geom)
  else if (chart.kind === 'scatter' || chart.kind === 'bubble') drawScatter(svg, chart, geom)
  else if (chart.kind === 'surface') drawSurface(svg, chart, geom, bands!)
  else if (chart.kind === 'bar' && chart.horizontal) drawAxesHorizontal(svg, chart, geom)
  else drawAxes(svg, chart, geom)
  if (dataTable) drawDataTable(svg, chart, geom, dataTable, tableRowH)

  const plotMidY = geom.top + (geom.height - geom.top - geom.bottom) / 2
  if (yTitle) {
    const x = (legendLeft ? legendW : 0) + 10
    svgEl(
      svg,
      'text',
      {
        x: String(x),
        y: String(plotMidY),
        class: 'doc-chart-axis-title',
        'text-anchor': 'middle',
        transform: `rotate(-90 ${x} ${plotMidY})`,
      },
      yTitle,
    )
  }
  if (xTitle) {
    const legendRow = bottomLegendPx
    svgEl(
      svg,
      'text',
      {
        x: String(geom.left + (geom.width - geom.left - geom.right) / 2),
        y: String(geom.height - legendRow - 4),
        class: 'doc-chart-axis-title',
        'text-anchor': 'middle',
      },
      xTitle,
    )
  }

  // line-like series get a line key (with the marker); fills get a swatch
  const lineKey =
    chart.kind === 'line' ||
    (isRadar && chart.radarStyle !== 'filled') ||
    (chart.kind === 'scatter' && chart.series.some((s) => s.line))
  const drawKey = (x: number, y: number, i: number) => {
    if (lineKey) {
      svgEl(svg, 'line', {
        x1: String(x - 3),
        y1: String(y + 4),
        x2: String(x + 11),
        y2: String(y + 4),
        stroke: legendColor(i),
        'stroke-width': '2',
      })
      if (chart.markers) drawMarker(svg, x + 4, y + 4, i, legendColor(i))
    } else {
      svgEl(svg, 'rect', {
        x: String(x),
        y: String(y),
        width: '8',
        height: '8',
        fill: legendColor(i),
      })
    }
  }
  // stacked charts list the top series first in a side legend, like Word
  const order = legendNames.map((_, i) => i)
  if (sideLegend && chart.grouping && !(chart.kind === 'bar' && chart.horizontal)) order.reverse()
  if (sideLegend) {
    const entryH = 16
    const x0 = legendLeft ? 4 : geom.width - legendW + 4
    const y0 =
      chart.legendPos === 'tr'
        ? geom.top
        : Math.max(geom.top, (geom.height - legendNames.length * entryH) / 2)
    order.forEach((i, row) => {
      const y = y0 + entryH * row
      drawKey(x0, y, i)
      svgEl(
        svg,
        'text',
        { x: String(x0 + 12), y: String(y + 8), class: 'doc-chart-axis-label' },
        legendNames[i],
      )
    })
  } else if (showLegend && !topLegend) {
    legendRows.forEach((row, r) => {
      const rowW = row.reduce((w, i) => w + legendEntryW(i), 0) - 12
      let x = (geom.width - rowW) / 2
      const y = geom.height - bottomLegendPx + r * legendEntryH + 3
      for (const i of row) {
        drawKey(x, y, i)
        svgEl(
          svg,
          'text',
          {
            x: String(x + 14),
            y: String(y + 8),
            class: 'doc-chart-axis-label',
            ...chartTextStyle(chart.legendFontPt),
          },
          legendNames[i],
        )
        x += legendEntryW(i)
      }
    })
  } else if (showLegend) {
    const slot = geom.width / legendNames.length
    const rowY = 4
    legendNames.forEach((name, i) => {
      const cx = slot * i + slot / 2
      drawKey(cx - Math.min(name.length * 3.2, slot / 2 - 14) - 12, rowY, i)
      svgEl(
        svg,
        'text',
        {
          x: String(cx),
          y: String(rowY + 8),
          class: 'doc-chart-axis-label',
          'text-anchor': 'middle',
        },
        name,
      )
    })
  }

  canvas.replaceChildren(svg)
}

/** axis lines: value axis at the plot edge, category axis on the zero line */
function drawAxisLines(
  svg: SVGElement,
  chart: ChartDisplay,
  geom: ChartGeom,
  zeroY: number,
  zeroX: number,
): void {
  const xLine = chart.xAxis && !chart.xAxis.deleted ? chart.xAxis.line : undefined
  const yLine = chart.yAxis && !chart.yAxis.deleted ? chart.yAxis.line : undefined
  if (xLine) {
    svgEl(svg, 'line', {
      x1: String(geom.left),
      y1: String(zeroY),
      x2: String(geom.width - geom.right),
      y2: String(zeroY),
      stroke: `#${xLine}`,
      'stroke-width': '1',
    })
  }
  if (yLine) {
    svgEl(svg, 'line', {
      x1: String(zeroX),
      y1: String(geom.top),
      x2: String(zeroX),
      y2: String(geom.height - geom.bottom),
      stroke: `#${yLine}`,
      'stroke-width': '1',
    })
  }
}

/** c:dTable under the category axis: category header row, one row per series, keys in the row header */
function drawDataTable(
  svg: SVGElement,
  chart: ChartDisplay,
  geom: ChartGeom,
  table: NonNullable<ChartDisplay['dataTable']>,
  rowH: number,
): void {
  const cols = maxNum(
    chart.series.map((s) => s.values.length),
    Math.max(chart.categories.length, 1),
  )
  const x0 = 4
  const x1 = geom.left
  const xEnd = geom.width - geom.right
  const slotW = (xEnd - x1) / cols
  const yTop = geom.height - geom.bottom
  const yEnd = yTop + rowH * (chart.series.length + 1)
  const stroke = `#${table.line ?? '000000'}`
  const line = (xa: number, ya: number, xb: number, yb: number) =>
    svgEl(svg, 'line', {
      x1: String(xa),
      y1: String(ya),
      x2: String(xb),
      y2: String(yb),
      stroke,
      'stroke-width': '1',
    })
  if (table.outline) {
    // the empty corner cell above the row header has no border, like Word
    line(x1, yTop, xEnd, yTop)
    line(x0, yTop + rowH, x0, yEnd)
    line(x0, yEnd, xEnd, yEnd)
    line(xEnd, yTop, xEnd, yEnd)
  }
  if (table.horz) {
    for (let r = 1; r <= chart.series.length; r++) line(x0, yTop + rowH * r, xEnd, yTop + rowH * r)
  }
  if (table.vert) {
    for (let c = 0; c < cols; c++) line(x1 + slotW * c, yTop, x1 + slotW * c, yEnd)
  }
  const cell = (x: number, y: number, text: string, anchor: string) =>
    svgEl(
      svg,
      'text',
      {
        x: String(x),
        y: String(y + rowH - 4),
        class: 'doc-chart-axis-label',
        'text-anchor': anchor,
      },
      text,
    )
  chart.categories.forEach((cat, c) => {
    if (c < cols) cell(x1 + slotW * c + slotW / 2, yTop, cat, 'middle')
  })
  chart.series.forEach((ser, s) => {
    const y = yTop + rowH * (s + 1)
    if (table.keys) {
      svgEl(svg, 'rect', {
        x: String(x0 + 3),
        y: String(y + 3),
        width: '8',
        height: '8',
        fill: seriesColor(chart, s),
      })
    }
    cell(x0 + (table.keys ? 14 : 4), y, ser.name ?? t('editorChartSeries', { num: s + 1 }), 'start')
    ser.values.forEach((v, c) => {
      if (v !== null && c < cols) cell(x1 + slotW * c + slotW / 2, y, String(v), 'middle')
    })
  })
}

function svgEl(
  parent: Element,
  tag: string,
  attrs: Record<string, string>,
  text?: string,
): Element {
  const el = document.createElementNS(SVG_NS, tag)
  for (const [key, value] of Object.entries(attrs)) el.setAttribute(key, value)
  if (text !== undefined) el.textContent = text
  parent.appendChild(el)
  return el
}

/** per-category positive/negative stack sums plus the absolute total (percentStacked base) */
function stackSums(
  chart: ChartDisplay,
  cols: number,
): { pos: number[]; neg: number[]; abs: number[] } {
  const pos = new Array<number>(cols).fill(0)
  const neg = new Array<number>(cols).fill(0)
  const abs = new Array<number>(cols).fill(0)
  for (const ser of chart.series) {
    ser.values.forEach((v, c) => {
      if (v === null || c >= cols) return
      if (v >= 0) pos[c] += v
      else neg[c] += v
      abs[c] += Math.abs(v)
    })
  }
  return { pos, neg, abs }
}

/** bar / line / area charts share the same axes and scale */
function drawAxes(svg: SVGElement, chart: ChartDisplay, geom: ChartGeom): void {
  const cols = maxNum(
    chart.series.map((s) => s.values.length),
    Math.max(chart.categories.length, 1),
  )
  const stacked =
    (chart.kind === 'bar' || chart.kind === 'area' || chart.kind === 'line') &&
    chart.grouping !== undefined
  const pct = stacked && chart.grouping === 'percentStacked'
  const sums = stacked ? stackSums(chart, cols) : null
  // percentStacked: each value becomes its share of the category's absolute total
  const norm = (value: number, c: number) =>
    pct ? (sums!.abs[c] > 0 ? (value / sums!.abs[c]) * 100 : 0) : value
  const values = stacked
    ? [...sums!.pos.map(norm), ...sums!.neg.map(norm)]
    : chart.series.flatMap((s) => s.values).filter((v): v is number => v !== null)
  // "nice" axis bounds (1/2/5×10ⁿ step, integer-friendly labels like Word/LO)
  const rawMax = maxNum(values, 0)
  const rawMin = minNum(values, 0)
  const step = niceStep((rawMax - rawMin) / 5 || 1)
  const min = Math.floor(rawMin / step) * step
  // Word/LO leave headroom: the top tick sits strictly above the data maximum
  // (percent axes stop at 100%)
  let max = Math.ceil(rawMax / step) * step || step
  if (!pct && rawMax > 0 && max <= rawMax + 1e-9) max += step
  const span = max - min || 1
  const plotW = geom.width - geom.left - geom.right
  const plotH = geom.height - geom.top - geom.bottom
  const yOf = (v: number) => geom.top + plotH - ((v - min) / span) * plotH
  const slotW = plotW / cols

  // horizontal gridlines with value labels; a parsed value axis without
  // c:majorGridlines draws none, like Word
  const grid = chart.yAxis?.gridLine
  const labelPx = geom.labelPx ?? 10
  const yStyle = chartTextStyle(chart.yAxis?.fontPt, chart.yAxis?.color)
  const xStyle = chartTextStyle(chart.xAxis?.fontPt, chart.xAxis?.color)
  const steps = Math.max(1, Math.round(span / step))
  for (let i = 0; i <= steps; i++) {
    const v = min + step * i
    const y = yOf(v)
    if (!chart.yAxis || grid !== undefined) {
      svgEl(svg, 'line', {
        x1: String(geom.left),
        y1: String(y),
        x2: String(geom.width - geom.right),
        y2: String(y),
        class: 'doc-chart-grid',
        ...(grid ? { style: `stroke:#${grid}` } : {}),
      })
    }
    if (chart.yAxis?.deleted) continue
    svgEl(
      svg,
      'text',
      {
        x: String(geom.left - 6),
        y: String(y + labelPx * 0.3),
        class: 'doc-chart-axis-label',
        'text-anchor': 'end',
        ...yStyle,
      },
      formatAxisValue(v) + (pct ? '%' : ''),
    )
  }
  drawAxisLines(svg, chart, geom, yOf(0), geom.left)

  // category labels
  chart.categories.forEach((cat, c) => {
    if (c >= cols || geom.noCatLabels || chart.xAxis?.deleted) return
    wrapChartText(cat, slotW - 4, labelPx).forEach((line, k) => {
      svgEl(
        svg,
        'text',
        {
          x: String(geom.left + slotW * c + slotW / 2),
          y: String(
            geom.height - geom.bottom + Math.round(labelPx * 1.4) + k * Math.round(labelPx * 1.2),
          ),
          class: 'doc-chart-axis-label',
          'text-anchor': 'middle',
          ...xStyle,
        },
        line,
      )
    })
  })

  // c:showVal on bars: clustered labels sit above the bar, stacked ones in the segment
  const valueLabels = chart.dataLabels?.val ? chart.dataLabels : undefined
  const labelStyle = chartTextStyle(valueLabels?.fontPt, valueLabels?.color)
  const valueLabelPx = valueLabels?.fontPt !== undefined ? valueLabels.fontPt * PT_TO_PX : 10
  const drawValueLabel = (cx: number, y: number, value: number) => {
    svgEl(
      svg,
      'text',
      {
        x: String(cx),
        y: String(y),
        class: 'doc-chart-axis-label',
        'text-anchor': 'middle',
        ...labelStyle,
      },
      formatDataLabel(value, valueLabels?.numFmt),
    )
  }

  if (chart.kind === 'bar' && stacked) {
    // one bar per category, series segments cumulated up (down for negatives)
    const posBase = new Array<number>(cols).fill(0)
    const negBase = new Array<number>(cols).fill(0)
    const barPad = slotW * 0.2
    chart.series.forEach((ser, s) => {
      ser.values.forEach((value, c) => {
        if (value === null || c >= cols) return
        const v = norm(value, c)
        const from = v >= 0 ? posBase[c] : negBase[c]
        const to = from + v
        const y0 = yOf(from)
        const y1 = yOf(to)
        svgEl(svg, 'rect', {
          x: String(geom.left + slotW * c + barPad),
          y: String(Math.min(y0, y1)),
          width: String(slotW - barPad * 2),
          height: String(Math.max(1, Math.abs(y0 - y1))),
          fill: seriesColor(chart, s),
        })
        if (valueLabels && Math.abs(y0 - y1) >= valueLabelPx) {
          drawValueLabel(
            geom.left + slotW * c + slotW / 2,
            (y0 + y1) / 2 + valueLabelPx * 0.35,
            value,
          )
        }
        if (v >= 0) posBase[c] = to
        else negBase[c] = to
      })
    })
  } else if (chart.kind === 'bar') {
    const groupPad = slotW * 0.15
    const barW = (slotW - groupPad * 2) / chart.series.length
    chart.series.forEach((ser, s) => {
      ser.values.forEach((value, c) => {
        if (value === null) return
        const x = geom.left + slotW * c + groupPad + barW * s
        const y0 = yOf(0)
        const y1 = yOf(value)
        svgEl(svg, 'rect', {
          x: String(x + barW * 0.08),
          y: String(Math.min(y0, y1)),
          width: String(barW * 0.84),
          height: String(Math.max(1, Math.abs(y0 - y1))),
          fill: seriesColor(chart, s),
        })
        if (valueLabels) {
          drawValueLabel(
            x + barW / 2,
            value >= 0 ? Math.min(y0, y1) - 3 : Math.max(y0, y1) + valueLabelPx,
            value,
          )
        }
      })
    })
  } else if (chart.kind === 'stock') {
    // per category: a line from the highest to the lowest value, a tick to the right at
    // the close (the last series) and, with four series, one to the left at the open
    const tick = Math.max(3, Math.min(slotW * 0.18, 8))
    const closeSer = chart.series[chart.series.length - 1]
    const openSer = chart.series.length >= 4 ? chart.series[0] : undefined
    for (let c = 0; c < cols; c++) {
      const vals = chart.series.map((s) => s.values[c]).filter((v): v is number => v != null)
      if (vals.length === 0) continue
      const x = geom.left + slotW * c + slotW / 2
      const mark = (x1: number, x2: number, v: number) =>
        svgEl(svg, 'line', {
          x1: String(x1),
          y1: String(yOf(v)),
          x2: String(x2),
          y2: String(yOf(v)),
          ...STOCK_LINE,
        })
      svgEl(svg, 'line', {
        x1: String(x),
        y1: String(yOf(maxNum(vals, -Infinity))),
        x2: String(x),
        y2: String(yOf(minNum(vals, Infinity))),
        ...STOCK_LINE,
      })
      const close = closeSer?.values[c]
      if (close != null) mark(x, x + tick, close)
      const open = openSer?.values[c]
      if (open != null) mark(x - tick, x, open)
    }
  } else if (chart.kind === 'area' && stacked) {
    // stacked / 100% stacked area: each band fills between the running total
    // below it and its own cumulated top (empty cells count as 0, like Excel)
    const bases = new Array<number>(cols).fill(0)
    const xAt = (c: number) => geom.left + slotW * c + slotW / 2
    chart.series.forEach((ser, s) => {
      const tops = bases.map((b, c) => b + norm(ser.values[c] ?? 0, c))
      const upper = tops.map((v, c) => `${xAt(c)},${yOf(v)}`)
      const lower = bases.map((v, c) => `${xAt(c)},${yOf(v)}`).reverse()
      svgEl(svg, 'polygon', {
        points: [...upper, ...lower].join(' '),
        fill: seriesColor(chart, s),
        'fill-opacity': '0.35',
        stroke: 'none',
      })
      svgEl(svg, 'polyline', {
        points: upper.join(' '),
        fill: 'none',
        stroke: seriesColor(chart, s),
        'stroke-width': '2',
      })
      tops.forEach((v, c) => (bases[c] = v))
    })
  } else {
    // line / area / other: one polyline per series through slot centers;
    // stacked lines climb on the running total of the series below
    const bases = new Array<number>(cols).fill(0)
    chart.series.forEach((ser, s) => {
      const points = ser.values
        .map((value, c) => {
          if (value === null || c >= cols) return null
          const v = stacked ? bases[c] + norm(value, c) : value
          if (stacked) bases[c] = v
          return `${geom.left + slotW * c + slotW / 2},${yOf(v)}`
        })
        .filter((p): p is string => p !== null)
      if (points.length === 0) return
      if (chart.kind === 'area' && points.length > 1) {
        const first = points[0].split(',')[0]
        const last = points[points.length - 1].split(',')[0]
        svgEl(svg, 'polygon', {
          points: `${first},${yOf(0)} ${points.join(' ')} ${last},${yOf(0)}`,
          fill: seriesColor(chart, s),
          'fill-opacity': '0.35',
          stroke: 'none',
        })
      }
      svgEl(svg, 'polyline', {
        points: points.join(' '),
        fill: 'none',
        stroke: seriesColor(chart, s),
        'stroke-width': '2',
      })
      if (chart.markers) {
        for (const p of points) {
          const [x, y] = p.split(',')
          drawMarker(svg, Number(x), Number(y), s, seriesColor(chart, s))
        }
      }
    })
  }
}

/** radar: one spoke per category, polygon rings at the value steps, series as closed outlines (filled: opaque) */
function drawRadar(svg: SVGElement, chart: ChartDisplay, geom: ChartGeom): void {
  const cols = maxNum(
    chart.series.map((s) => s.values.length),
    Math.max(chart.categories.length, 1),
  )
  const values = chart.series.flatMap((s) => s.values).filter((v): v is number => v !== null)
  const rawMax = maxNum(values, 0)
  const rawMin = minNum(values, 0)
  const step = niceStep((rawMax - rawMin) / 5 || 1)
  const min = Math.floor(rawMin / step) * step
  let max = Math.ceil(rawMax / step) * step || step
  if (rawMax > 0 && max <= rawMax + 1e-9) max += step
  const span = max - min || 1
  const availW = geom.width - (geom.sideLeft ?? 0) - (geom.sideRight ?? 0)
  const plotH = geom.height - geom.top - geom.bottom
  const cx = (geom.sideLeft ?? 0) + availW / 2
  const cy = geom.top + plotH / 2
  // category labels sit outside the outer ring
  const r = Math.max(10, Math.min(availW, plotH) / 2 - 24)
  const angleOf = (c: number) => -Math.PI / 2 + (Math.PI * 2 * c) / cols
  const rOf = (v: number) => (r * (v - min)) / span
  const pt = (c: number, v: number) => {
    const rr = rOf(v)
    return `${cx + rr * Math.cos(angleOf(c))},${cy + rr * Math.sin(angleOf(c))}`
  }

  const steps = Math.max(1, Math.round(span / step))
  for (let i = 1; i <= steps; i++) {
    const v = min + step * i
    const ring = Array.from({ length: cols }, (_, c) => pt(c, v)).join(' ')
    svgEl(svg, 'polygon', { points: ring, fill: 'none', class: 'doc-chart-grid' })
  }
  for (let c = 0; c < cols; c++) {
    const [x, y] = pt(c, max).split(',')
    svgEl(svg, 'line', { x1: String(cx), y1: String(cy), x2: x, y2: y, class: 'doc-chart-grid' })
  }
  if (!chart.yAxis?.deleted) {
    for (let i = 0; i <= steps; i++) {
      const v = min + step * i
      svgEl(
        svg,
        'text',
        {
          x: String(cx - 4),
          y: String(cy - rOf(v) + 3),
          class: 'doc-chart-axis-label',
          'text-anchor': 'end',
        },
        formatAxisValue(v),
      )
    }
  }
  if (!chart.xAxis?.deleted) {
    chart.categories.forEach((cat, c) => {
      if (c >= cols) return
      const a = angleOf(c)
      const cos = Math.cos(a)
      const sin = Math.sin(a)
      svgEl(
        svg,
        'text',
        {
          x: String(cx + (r + 6) * cos),
          y: String(cy + (r + 6) * sin + (sin > 0.1 ? 10 : sin < -0.1 ? -2 : 3)),
          class: 'doc-chart-axis-label',
          'text-anchor': cos > 0.1 ? 'start' : cos < -0.1 ? 'end' : 'middle',
        },
        cat,
      )
    })
  }

  chart.series.forEach((ser, s) => {
    const vertices = Array.from({ length: cols }, (_, c) => {
      const v = ser.values[c]
      return v === null || v === undefined ? null : pt(c, v)
    })
    const points = vertices.filter((p): p is string => p !== null)
    if (points.length === 0) return
    const color = seriesColor(chart, s)
    if (chart.radarStyle === 'filled') {
      // a gap pulls the filled outline to the center instead of skipping the spoke
      svgEl(svg, 'polygon', {
        points: vertices.map((p) => p ?? `${cx},${cy}`).join(' '),
        fill: color,
        stroke: color,
        'stroke-width': '1',
      })
    } else if (points.length === cols) {
      svgEl(svg, 'polygon', {
        points: points.join(' '),
        fill: 'none',
        stroke: color,
        'stroke-width': '2',
      })
    } else {
      // gaps break the outline (dispBlanksAs gap); runs wrap around the last spoke
      const runs: string[][] = []
      const start = vertices.findIndex((p) => p === null)
      let run: string[] = []
      for (let i = 1; i <= cols; i++) {
        const p = vertices[(start + i) % cols]
        if (p === null) {
          if (run.length > 1) runs.push(run)
          run = []
        } else run.push(p)
      }
      if (run.length > 1) runs.push(run)
      for (const r of runs) {
        svgEl(svg, 'polyline', {
          points: r.join(' '),
          fill: 'none',
          stroke: color,
          'stroke-width': '2',
        })
      }
    }
    if (chart.markers) {
      for (const p of points) {
        const [x, y] = p.split(',')
        drawMarker(svg, Number(x), Number(y), s, color)
      }
    }
  })
}

/** scatter / bubble: numeric x-y plot; bubble radius scales by point size (area-true) */
// ---- charts of the 2014 extension (cx:): one drawer per layout ----

/** text drawn on a filled shape: chart content, the same on every page colour */
const ON_FILL = { style: 'fill:#ffffff' }

interface PlotBox {
  x: number
  y: number
  w: number
  h: number
}

const plotBoxOf = (geom: ChartGeom): PlotBox => ({
  x: geom.left,
  y: geom.top,
  w: geom.width - geom.left - geom.right,
  h: geom.height - geom.top - geom.bottom,
})

const numbersOf = (values: (number | null)[] | undefined): number[] =>
  (values ?? []).filter((v): v is number => v !== null)

/**
 * Horizontal gridlines with value labels over `values`; hands back the
 * value-to-y mapping. Bars grow from zero, so their axis always holds it;
 * `fromData` is for marks that do not (a box and whisker): zero stays only
 * while the data sits near it, as Excel's automatic minimum decides.
 */
function drawValueAxis(
  svg: SVGElement,
  chart: ChartDisplay,
  geom: ChartGeom,
  values: number[],
  fromData = false,
): (v: number) => number {
  const box = plotBoxOf(geom)
  let rawMax = maxNum(values, fromData ? -Infinity : 0)
  let rawMin = minNum(values, fromData ? Infinity : 0)
  if (!Number.isFinite(rawMax) || !Number.isFinite(rawMin)) rawMax = rawMin = 0
  if (fromData) {
    if (rawMin > 0 && rawMin <= rawMax - rawMin) rawMin = 0
    if (rawMax < 0 && -rawMax <= rawMax - rawMin) rawMax = 0
  }
  const step = niceStep((rawMax - rawMin) / 5 || 1)
  const min = Math.floor(rawMin / step) * step
  let max = Math.ceil(rawMax / step) * step || step
  if (rawMax > 0 && max <= rawMax + 1e-9) max += step
  const span = max - min || 1
  const yOf = (v: number) => box.y + box.h - ((v - min) / span) * box.h
  const labelPx = geom.labelPx ?? 10
  const yStyle = chartTextStyle(chart.yAxis?.fontPt, chart.yAxis?.color)
  const steps = Math.max(1, Math.round(span / step))
  for (let i = 0; i <= steps; i++) {
    const v = min + step * i
    const y = yOf(v)
    svgEl(svg, 'line', {
      x1: String(box.x),
      y1: String(y),
      x2: String(box.x + box.w),
      y2: String(y),
      class: 'doc-chart-grid',
    })
    svgEl(
      svg,
      'text',
      {
        x: String(box.x - 6),
        y: String(y + labelPx * 0.3),
        class: 'doc-chart-axis-label',
        'text-anchor': 'end',
        ...yStyle,
      },
      formatAxisValue(v),
    )
  }
  // the category axis sits on zero, or on the end of the axis nearest it
  drawAxisLines(svg, chart, geom, yOf(Math.min(Math.max(0, min), max)), box.x)
  return yOf
}

/** one label under each slot of the plot */
function drawSlotLabels(
  svg: SVGElement,
  chart: ChartDisplay,
  geom: ChartGeom,
  labels: string[],
): void {
  if (geom.noCatLabels || labels.length === 0) return
  const box = plotBoxOf(geom)
  const slotW = box.w / labels.length
  const labelPx = geom.labelPx ?? 10
  const xStyle = chartTextStyle(chart.xAxis?.fontPt, chart.xAxis?.color)
  labels.forEach((label, c) => {
    wrapChartText(label, slotW - 4, labelPx).forEach((line, k) => {
      svgEl(
        svg,
        'text',
        {
          x: String(box.x + slotW * c + slotW / 2),
          y: String(box.y + box.h + Math.round(labelPx * 1.4) + k * Math.round(labelPx * 1.2)),
          class: 'doc-chart-axis-label',
          'text-anchor': 'middle',
          ...xStyle,
        },
        line,
      )
    })
  })
}

/** each value as a step from the running total: up in the first colour, down in the second */
function drawWaterfall(svg: SVGElement, chart: ChartDisplay, geom: ChartGeom): void {
  const values = chart.series[0]?.values ?? []
  const ends: number[] = []
  let total = 0
  for (const v of values) ends.push((total += v ?? 0))
  const yOf = drawValueAxis(svg, chart, geom, [0, ...ends])
  const box = plotBoxOf(geom)
  const slotW = box.w / Math.max(values.length, 1)
  const barW = slotW * 0.6
  values.forEach((v, c) => {
    if (v === null) return
    const from = ends[c] - v
    const x = box.x + slotW * c + (slotW - barW) / 2
    svgEl(svg, 'rect', {
      x: String(x),
      y: String(Math.min(yOf(from), yOf(ends[c]))),
      width: String(barW),
      height: String(Math.abs(yOf(from) - yOf(ends[c]))),
      fill: chartColor(chart, v >= 0 ? 0 : 1),
      class: 'doc-chartex-step',
    })
    // the line that carries the running total to the next step
    if (c + 1 < values.length)
      svgEl(svg, 'line', {
        x1: String(x + barW),
        y1: String(yOf(ends[c])),
        x2: String(x + slotW),
        y2: String(yOf(ends[c])),
        class: 'doc-chart-grid',
      })
  })
  drawSlotLabels(svg, chart, geom, chartexSlotLabels(chart, 'waterfall'))
}

/** one centred bar per category, as wide as its value is to the largest */
function drawFunnel(svg: SVGElement, chart: ChartDisplay, geom: ChartGeom): void {
  const values = chart.series[0]?.values ?? []
  const largest = maxNum(numbersOf(values), 0)
  if (values.length === 0 || largest <= 0) return
  const labelPx = geom.labelPx ?? 10
  // the margin is sized for value labels; the category names beside the bars may need more
  const full = plotBoxOf(geom)
  const widest = maxNum(
    chart.categories.slice(0, values.length).map((c) => c.length * labelPx * 0.6),
    0,
  )
  const pad = Math.min(Math.max(widest + 10 - full.x, 0), full.w / 3)
  const box = { ...full, x: full.x + pad, w: full.w - pad }
  const rowH = box.h / values.length
  const barH = rowH * 0.8
  const style = chartTextStyle(chart.yAxis?.fontPt, chart.yAxis?.color)
  values.forEach((v, c) => {
    const y = box.y + rowH * c + (rowH - barH) / 2
    svgEl(
      svg,
      'text',
      {
        x: String(box.x - 6),
        y: String(y + barH / 2 + labelPx * 0.3),
        class: 'doc-chart-axis-label',
        'text-anchor': 'end',
        ...style,
      },
      chart.categories[c] ?? '',
    )
    if (v === null || v <= 0) return
    const w = (v / largest) * box.w
    svgEl(svg, 'rect', {
      x: String(box.x + (box.w - w) / 2),
      y: String(y),
      width: String(w),
      height: String(barH),
      fill: seriesColor(chart, 0),
      class: 'doc-chartex-stage',
    })
    svgEl(
      svg,
      'text',
      {
        x: String(box.x + box.w / 2),
        y: String(y + barH / 2 + labelPx * 0.3),
        class: 'doc-chart-axis-label',
        'text-anchor': 'middle',
        ...ON_FILL,
      },
      formatAxisValue(v),
    )
  })
}

export interface TreemapCell extends PlotBox {
  /** the point's position in the series */
  i: number
}

/**
 * Rectangles whose areas are in proportion to `values`, filling `box`: the
 * largest first, the list halved by weight along the longer side each time.
 */
export function treemapCells(values: (number | null)[], box: PlotBox): TreemapCell[] {
  const items = values
    .map((v, i) => ({ v: v ?? 0, i }))
    .filter((item) => item.v > 0)
    .sort((a, b) => b.v - a.v)
  const out: TreemapCell[] = []
  const place = (list: typeof items, r: PlotBox) => {
    if (list.length === 0) return
    if (list.length === 1) {
      out.push({ ...r, i: list[0].i })
      return
    }
    const sum = list.reduce((acc, item) => acc + item.v, 0)
    let head = 0
    let split = 0
    // the first part takes items until it holds half the weight (at least one, never all)
    while (split < list.length - 1 && (split === 0 || head + list[split].v <= sum / 2)) {
      head += list[split].v
      split++
    }
    const share = head / sum
    const [a, b] =
      r.w >= r.h
        ? [
            { ...r, w: r.w * share },
            { ...r, x: r.x + r.w * share, w: r.w * (1 - share) },
          ]
        : [
            { ...r, h: r.h * share },
            { ...r, y: r.y + r.h * share, h: r.h * (1 - share) },
          ]
    place(list.slice(0, split), a)
    place(list.slice(split), b)
  }
  place(items, box)
  return out
}

function drawTreemap(svg: SVGElement, chart: ChartDisplay, geom: ChartGeom): void {
  const labelPx = geom.labelPx ?? 10
  for (const cell of treemapCells(chart.series[0]?.values ?? [], plotBoxOf(geom))) {
    svgEl(svg, 'rect', {
      x: String(cell.x),
      y: String(cell.y),
      width: String(cell.w),
      height: String(cell.h),
      fill: pointColor(chart, 0, cell.i),
      // the gap between cells: chart content, the same on every page colour
      stroke: '#ffffff',
      'stroke-width': '1',
      class: 'doc-chartex-cell',
    })
    const label = chart.categories[cell.i] ?? ''
    if (!label || cell.h < labelPx * 1.6 || cell.w < labelPx * 2) continue
    svgEl(
      svg,
      'text',
      {
        x: String(cell.x + 4),
        y: String(cell.y + labelPx * 1.3),
        class: 'doc-chart-axis-label',
        ...ON_FILL,
      },
      wrapChartText(label, cell.w - 8, labelPx)[0] ?? '',
    )
  }
}

/**
 * The value at fraction `q` of the sorted values, by Excel's exclusive quartile
 * (QUARTILE.EXC): the rank is (n + 1) * q, counted from one and read between its
 * neighbours. It is the method Word gives a new box and whisker, and the one a
 * new chart is saved with, so the page and the file agree.
 */
export function quantile(sorted: number[], q: number): number {
  if (sorted.length === 0) return 0
  const rank = Math.min(Math.max((sorted.length + 1) * q, 1), sorted.length)
  const low = Math.floor(rank)
  const high = Math.min(low + 1, sorted.length)
  return sorted[low - 1] + (sorted[high - 1] - sorted[low - 1]) * (rank - low)
}

/** one box per series: the middle half of its values, the median across it, whiskers to the ends */
function drawBoxWhisker(svg: SVGElement, chart: ChartDisplay, geom: ChartGeom): void {
  const sets = chart.series.map((s) => numbersOf(s.values).sort((a, b) => a - b))
  const yOf = drawValueAxis(svg, chart, geom, sets.flat(), true)
  const box = plotBoxOf(geom)
  const slotW = box.w / Math.max(sets.length, 1)
  const boxW = slotW * 0.4
  sets.forEach((set, s) => {
    if (set.length === 0) return
    const cx = box.x + slotW * s + slotW / 2
    const [q1, median, q3] = [0.25, 0.5, 0.75].map((q) => quantile(set, q))
    const line = (x1: number, y1: number, x2: number, y2: number) =>
      svgEl(svg, 'line', {
        x1: String(x1),
        y1: String(y1),
        x2: String(x2),
        y2: String(y2),
        ...STOCK_LINE,
      })
    line(cx, yOf(set[set.length - 1]), cx, yOf(q3))
    line(cx, yOf(q1), cx, yOf(set[0]))
    line(cx - boxW / 4, yOf(set[set.length - 1]), cx + boxW / 4, yOf(set[set.length - 1]))
    line(cx - boxW / 4, yOf(set[0]), cx + boxW / 4, yOf(set[0]))
    svgEl(svg, 'rect', {
      x: String(cx - boxW / 2),
      y: String(yOf(q3)),
      width: String(boxW),
      height: String(Math.max(yOf(q1) - yOf(q3), 1)),
      fill: seriesColor(chart, s),
      class: 'doc-chartex-box',
    })
    line(cx - boxW / 2, yOf(median), cx + boxW / 2, yOf(median))
  })
  drawSlotLabels(svg, chart, geom, chartexSlotLabels(chart, 'boxWhisker'))
}

export interface HistogramBin {
  from: number
  to: number
  count: number
}

/** the values counted into bins of equal width: Scott's rule for the width, as Excel's automatic bins */
export function histogramBins(values: number[]): HistogramBin[] {
  if (values.length === 0) return []
  const min = minNum(values, Infinity)
  const max = maxNum(values, -Infinity)
  const mean = values.reduce((acc, v) => acc + v, 0) / values.length
  const sd = Math.sqrt(
    values.reduce((acc, v) => acc + (v - mean) ** 2, 0) / Math.max(values.length - 1, 1),
  )
  const width = (3.49 * sd) / Math.cbrt(values.length)
  const count = width > 0 ? Math.min(Math.max(Math.ceil((max - min) / width), 1), 50) : 1
  const step = (max - min) / count || 1
  const bins = Array.from({ length: count }, (_, i) => ({
    from: min + step * i,
    to: min + step * (i + 1),
    count: 0,
  }))
  for (const v of values) bins[Math.min(Math.floor((v - min) / step), count - 1)].count++
  return bins
}

function drawHistogram(svg: SVGElement, chart: ChartDisplay, geom: ChartGeom): void {
  const bins = histogramBins(numbersOf(chart.series[0]?.values))
  if (bins.length === 0) return
  const yOf = drawValueAxis(
    svg,
    chart,
    geom,
    bins.map((b) => b.count),
  )
  const box = plotBoxOf(geom)
  const slotW = box.w / bins.length
  bins.forEach((bin, c) => {
    svgEl(svg, 'rect', {
      x: String(box.x + slotW * c + 1),
      y: String(yOf(bin.count)),
      width: String(Math.max(slotW - 2, 1)),
      height: String(yOf(0) - yOf(bin.count)),
      fill: seriesColor(chart, 0),
      class: 'doc-chartex-bin',
    })
  })
  drawSlotLabels(svg, chart, geom, chartexSlotLabels(chart, 'histogram'))
}

/** the categories from the largest value down, each with the share of the total reached by then */
export function paretoOrder(
  values: (number | null)[],
): Array<{ i: number; value: number; cumulativePct: number }> {
  const items = values
    .map((v, i) => ({ i, value: v ?? 0 }))
    .filter((item) => item.value > 0)
    .sort((a, b) => b.value - a.value)
  const total = items.reduce((acc, item) => acc + item.value, 0)
  let running = 0
  return items.map((item) => ({ ...item, cumulativePct: ((running += item.value) / total) * 100 }))
}

function drawPareto(svg: SVGElement, chart: ChartDisplay, geom: ChartGeom): void {
  const order = paretoOrder(chart.series[0]?.values ?? [])
  if (order.length === 0) return
  const yOf = drawValueAxis(
    svg,
    chart,
    geom,
    order.map((o) => o.value),
  )
  const box = plotBoxOf(geom)
  const slotW = box.w / order.length
  const barW = slotW * 0.7
  order.forEach((o, c) => {
    svgEl(svg, 'rect', {
      x: String(box.x + slotW * c + (slotW - barW) / 2),
      y: String(yOf(o.value)),
      width: String(barW),
      height: String(yOf(0) - yOf(o.value)),
      fill: seriesColor(chart, 0),
      class: 'doc-chartex-bin',
    })
  })
  // the cumulative line runs on its own scale: the full height of the plot is 100%
  svgEl(svg, 'polyline', {
    points: order
      .map(
        (o, c) =>
          `${box.x + slotW * c + slotW / 2},${box.y + box.h - (o.cumulativePct / 100) * box.h}`,
      )
      .join(' '),
    fill: 'none',
    stroke: chartColor(chart, 1),
    'stroke-width': '2',
    class: 'doc-chartex-cumulative',
  })
  drawSlotLabels(svg, chart, geom, chartexSlotLabels(chart, 'pareto'))
}

/**
 * The labels a chart of the extension draws under its plot, one per slot: the
 * plot's bottom margin is sized by these, and the drawers write them.
 */
export function chartexSlotLabels(
  chart: ChartDisplay,
  layout: NonNullable<ChartDisplay['layout']>,
): string[] {
  const values = chart.series[0]?.values ?? []
  switch (layout) {
    case 'boxWhisker':
      return chart.series.map((s, i) => s.name ?? t('editorChartSeries', { num: i + 1 }))
    case 'histogram':
      return histogramBins(numbersOf(values)).map(
        (b) => `[${formatAxisValue(b.from)}, ${formatAxisValue(b.to)}]`,
      )
    case 'pareto':
      return paretoOrder(values).map((o) => chart.categories[o.i] ?? '')
    case 'waterfall':
      return chart.categories.slice(0, values.length)
    // a funnel names its stages beside them; a treemap and a sunburst inside them or in the legend
    default:
      return []
  }
}

function drawChartex(
  svg: SVGElement,
  chart: ChartDisplay,
  geom: ChartGeom,
  layout: NonNullable<ChartDisplay['layout']>,
): void {
  switch (layout) {
    case 'waterfall':
      return drawWaterfall(svg, chart, geom)
    case 'funnel':
      return drawFunnel(svg, chart, geom)
    case 'treemap':
      return drawTreemap(svg, chart, geom)
    // one ring of the categories; the inner rings of a hierarchy are not read
    case 'sunburst':
      return drawPie(svg, { ...chart, holePct: chart.holePct ?? 40 }, geom)
    case 'boxWhisker':
      return drawBoxWhisker(svg, chart, geom)
    case 'histogram':
      return drawHistogram(svg, chart, geom)
    case 'pareto':
      return drawPareto(svg, chart, geom)
  }
}

/** the high-low line and its ticks: chart content, the same on every page colour */
const STOCK_LINE = { stroke: '#404040', 'stroke-width': '1.5' }

interface SurfaceBands {
  min: number
  step: number
  /** one label per band, lowest first */
  labels: string[]
}

/** the value bands a surface is coloured by: "nice" steps over the data, as the value axis has */
export function surfaceBands(chart: ChartDisplay): SurfaceBands {
  const values = chart.series.flatMap((s) => s.values).filter((v): v is number => v !== null)
  if (values.length === 0) return { min: 0, step: 1, labels: [] }
  const rawMax = maxNum(values, 0)
  const rawMin = minNum(values, 0)
  const step = niceStep((rawMax - rawMin) / 5 || 1)
  const min = Math.floor(rawMin / step) * step
  const count = Math.max(1, Math.ceil((rawMax - min) / step - 1e-9))
  const labels = Array.from(
    { length: count },
    (_, i) => `${formatAxisValue(min + step * i)}-${formatAxisValue(min + step * (i + 1))}`,
  )
  return { min, step, labels }
}

/** the band a value falls in; the top edge belongs to the last band */
export const surfaceBandOf = (bands: SurfaceBands, value: number): number =>
  Math.min(
    Math.max(Math.floor((value - bands.min) / bands.step + 1e-9), 0),
    Math.max(bands.labels.length - 1, 0),
  )

/**
 * A surface seen from above (Word's Contour): one cell per category and series,
 * filled with the colour of the band its value falls in. Word draws the bands'
 * boundaries interpolated between the points; here each point fills its cell.
 */
function drawSurface(
  svg: SVGElement,
  chart: ChartDisplay,
  geom: ChartGeom,
  bands: SurfaceBands,
): void {
  const cols = maxNum(
    chart.series.map((s) => s.values.length),
    Math.max(chart.categories.length, 1),
  )
  const rows = Math.max(chart.series.length, 1)
  const plotW = geom.width - geom.left - geom.right
  const plotH = geom.height - geom.top - geom.bottom
  const cellW = plotW / cols
  const cellH = plotH / rows
  const labelPx = geom.labelPx ?? 10
  const xStyle = chartTextStyle(chart.xAxis?.fontPt, chart.xAxis?.color)
  const yStyle = chartTextStyle(chart.yAxis?.fontPt, chart.yAxis?.color)
  chart.series.forEach((ser, s) => {
    // the first series is the front row: at the bottom, as the value axis grows upward
    const y = geom.top + plotH - cellH * (s + 1)
    ser.values.forEach((value, c) => {
      if (value === null || c >= cols) return
      svgEl(svg, 'rect', {
        x: String(geom.left + cellW * c),
        y: String(y),
        width: String(cellW),
        height: String(cellH),
        fill: chartColor(chart, surfaceBandOf(bands, value)),
        class: 'doc-chart-surface',
      })
    })
    svgEl(
      svg,
      'text',
      {
        x: String(geom.left - 6),
        y: String(y + cellH / 2 + labelPx * 0.3),
        class: 'doc-chart-axis-label',
        'text-anchor': 'end',
        ...yStyle,
      },
      ser.name ?? t('editorChartSeries', { num: s + 1 }),
    )
  })
  drawAxisLines(svg, chart, geom, geom.top + plotH, geom.left)
  chart.categories.forEach((cat, c) => {
    if (c >= cols || geom.noCatLabels || chart.xAxis?.deleted) return
    wrapChartText(cat, cellW - 4, labelPx).forEach((line, k) => {
      svgEl(
        svg,
        'text',
        {
          x: String(geom.left + cellW * c + cellW / 2),
          y: String(
            geom.height - geom.bottom + Math.round(labelPx * 1.4) + k * Math.round(labelPx * 1.2),
          ),
          class: 'doc-chart-axis-label',
          'text-anchor': 'middle',
          ...xStyle,
        },
        line,
      )
    })
  })
}

function drawScatter(svg: SVGElement, chart: ChartDisplay, geom: ChartGeom): void {
  interface Pt {
    x: number
    y: number
    size: number | null
    c: number
  }
  const pts: Pt[][] = chart.series.map((ser) =>
    ser.values
      .map((y, c) => {
        // no xVal cache at all → 1-based index axis; a null inside the cache is a gap
        const x = ser.xValues ? (ser.xValues[c] ?? null) : c + 1
        return y === null || x === null ? null : { x, y, size: ser.sizes?.[c] ?? null, c }
      })
      .filter((p): p is Pt => p !== null),
  )
  const all = pts.flat()
  if (all.length === 0) return
  const axis = (vals: number[]) => {
    let rawMax = maxNum(vals, -Infinity)
    let rawMin = minNum(vals, Infinity)
    // Excel-style auto minimum: anchor at 0 unless the data sits far above it
    // (date-serial x values must not squash the points against the right edge)
    if (rawMin > 0 && rawMin <= rawMax - rawMin) rawMin = 0
    if (rawMax < 0) rawMax = 0
    const step = niceStep((rawMax - rawMin) / 5 || 1)
    const min = Math.floor(rawMin / step) * step
    let max = Math.ceil(rawMax / step) * step || step
    if (rawMax > 0 && max <= rawMax + 1e-9) max += step
    return { min, max, step, span: max - min || 1 }
  }
  const ax = axis(all.map((p) => p.x))
  const ay = axis(all.map((p) => p.y))
  const plotW = geom.width - geom.left - geom.right
  const plotH = geom.height - geom.top - geom.bottom
  const xOf = (v: number) => geom.left + ((v - ax.min) / ax.span) * plotW
  const yOf = (v: number) => geom.top + plotH - ((v - ay.min) / ay.span) * plotH

  // horizontal gridlines with value labels, like the category charts
  const ySteps = Math.max(1, Math.round(ay.span / ay.step))
  for (let i = 0; i <= ySteps; i++) {
    const v = ay.min + ay.step * i
    const y = yOf(v)
    svgEl(svg, 'line', {
      x1: String(geom.left),
      y1: String(y),
      x2: String(geom.width - geom.right),
      y2: String(y),
      class: 'doc-chart-grid',
    })
    if (chart.yAxis?.deleted) continue
    svgEl(
      svg,
      'text',
      {
        x: String(geom.left - 6),
        y: String(y + 3),
        class: 'doc-chart-axis-label',
        'text-anchor': 'end',
      },
      formatAxisValue(v),
    )
  }
  drawAxisLines(svg, chart, geom, yOf(Math.max(ay.min, 0)), xOf(Math.max(ax.min, 0)))

  // x labels: date/text categories sit under their own data points (Word puts
  // the cached texts along the axis); numeric x gets plain scale ticks
  const catNumeric =
    chart.categories.length === 0 ||
    chart.categories.every((c) => c === '' || Number.isFinite(Number(c)))
  const labelY = String(geom.height - geom.bottom + 14)
  if (chart.xAxis?.deleted) {
    // no labels
  } else if (catNumeric) {
    const xSteps = Math.max(1, Math.round(ax.span / ax.step))
    for (let i = 0; i <= xSteps; i++) {
      const v = ax.min + ax.step * i
      svgEl(
        svg,
        'text',
        { x: String(xOf(v)), y: labelY, class: 'doc-chart-axis-label', 'text-anchor': 'middle' },
        formatAxisValue(v),
      )
    }
  } else {
    const anchor = pts[0] ?? []
    let lastEnd = -Infinity
    chart.categories.forEach((cat, c) => {
      const p = anchor.find((pt) => pt.c === c)
      if (!p) return
      // greedy label thinning: drop labels that would overlap the previous one
      const x = xOf(p.x)
      const half = cat.length * 2.6
      if (x - half < lastEnd + 4) return
      lastEnd = x + half
      svgEl(
        svg,
        'text',
        { x: String(x), y: labelY, class: 'doc-chart-axis-label', 'text-anchor': 'middle' },
        cat,
      )
    })
  }

  const maxSize = maxNum(
    all.map((p) => p.size ?? 0),
    0,
  )
  const rMax = Math.min(plotW, plotH) * 0.125
  pts.forEach((points, s) => {
    const color = seriesColor(chart, s)
    if (chart.series[s]?.line && points.length > 1) {
      svgEl(svg, 'polyline', {
        points: points.map((p) => `${xOf(p.x)},${yOf(p.y)}`).join(' '),
        fill: 'none',
        stroke: color,
        'stroke-width': '2',
      })
    }
    // scatterStyle "line"/"smooth" draws no point markers on lined series
    if (chart.kind === 'scatter' && !chart.markers && chart.series[s]?.line) return
    for (const p of points) {
      const bubble = chart.kind === 'bubble' && p.size !== null && maxSize > 0
      if (!bubble && chart.kind === 'scatter') {
        drawMarker(svg, xOf(p.x), yOf(p.y), s, color)
        continue
      }
      const r = bubble ? Math.max(3, rMax * Math.sqrt(Math.abs(p.size!) / maxSize)) : 3
      svgEl(svg, 'circle', {
        cx: String(xOf(p.x)),
        cy: String(yOf(p.y)),
        r: String(r),
        fill: color,
        ...(bubble ? { 'fill-opacity': '0.85', stroke: '#fff', 'stroke-width': '1' } : {}),
      })
    }
  })
}

/** horizontal bar charts (c:barDir="bar"): value axis on x, categories on y,
 * first category in the bottom row and series 1 at the bottom of each group, like Word */
function drawAxesHorizontal(svg: SVGElement, chart: ChartDisplay, geom: ChartGeom): void {
  const rows = maxNum(
    chart.series.map((s) => s.values.length),
    Math.max(chart.categories.length, 1),
  )
  const stacked = chart.grouping !== undefined
  const pct = chart.grouping === 'percentStacked'
  const sums = stacked ? stackSums(chart, rows) : null
  const norm = (value: number, c: number) =>
    pct ? (sums!.abs[c] > 0 ? (value / sums!.abs[c]) * 100 : 0) : value
  const values = stacked
    ? [...sums!.pos.map(norm), ...sums!.neg.map(norm)]
    : chart.series.flatMap((s) => s.values).filter((v): v is number => v !== null)
  const rawMax = maxNum(values, 0)
  const rawMin = minNum(values, 0)
  const step = niceStep((rawMax - rawMin) / 5 || 1)
  const min = Math.floor(rawMin / step) * step
  let max = Math.ceil(rawMax / step) * step || step
  if (!pct && rawMax > 0 && max <= rawMax + 1e-9) max += step
  const span = max - min || 1
  const plotW = geom.width - geom.left - geom.right
  const plotH = geom.height - geom.top - geom.bottom
  const xOf = (v: number) => geom.left + ((v - min) / span) * plotW
  const slotH = plotH / rows

  // vertical gridlines with value labels along the bottom
  const steps = Math.max(1, Math.round(span / step))
  for (let i = 0; i <= steps; i++) {
    const v = min + step * i
    const x = xOf(v)
    svgEl(svg, 'line', {
      x1: String(x),
      y1: String(geom.top),
      x2: String(x),
      y2: String(geom.height - geom.bottom),
      class: 'doc-chart-grid',
    })
    if (chart.xAxis?.deleted) continue
    svgEl(
      svg,
      'text',
      {
        x: String(x),
        y: String(geom.height - geom.bottom + 14),
        class: 'doc-chart-axis-label',
        'text-anchor': 'middle',
      },
      formatAxisValue(v) + (pct ? '%' : ''),
    )
  }
  drawAxisLines(svg, chart, geom, geom.height - geom.bottom, xOf(0))

  chart.categories.forEach((cat, c) => {
    if (c >= rows || chart.yAxis?.deleted) return
    svgEl(
      svg,
      'text',
      {
        x: String(geom.left - 6),
        y: String(geom.top + plotH - slotH * c - slotH / 2 + 3),
        class: 'doc-chart-axis-label',
        'text-anchor': 'end',
      },
      cat,
    )
  })

  if (stacked) {
    const posBase = new Array<number>(rows).fill(0)
    const negBase = new Array<number>(rows).fill(0)
    const barPad = slotH * 0.2
    chart.series.forEach((ser, s) => {
      ser.values.forEach((value, c) => {
        if (value === null || c >= rows) return
        const v = norm(value, c)
        const from = v >= 0 ? posBase[c] : negBase[c]
        const to = from + v
        const x0 = xOf(from)
        const x1 = xOf(to)
        svgEl(svg, 'rect', {
          x: String(Math.min(x0, x1)),
          y: String(geom.top + plotH - slotH * (c + 1) + barPad),
          width: String(Math.max(1, Math.abs(x0 - x1))),
          height: String(slotH - barPad * 2),
          fill: seriesColor(chart, s),
        })
        if (v >= 0) posBase[c] = to
        else negBase[c] = to
      })
    })
    return
  }

  const groupPad = slotH * 0.15
  const barH = (slotH - groupPad * 2) / chart.series.length
  chart.series.forEach((ser, s) => {
    ser.values.forEach((value, c) => {
      if (value === null) return
      const y = geom.top + plotH - slotH * c - groupPad - barH * (s + 1)
      const x0 = xOf(0)
      const x1 = xOf(value)
      svgEl(svg, 'rect', {
        x: String(Math.min(x0, x1)),
        y: String(y + barH * 0.08),
        width: String(Math.max(1, Math.abs(x0 - x1))),
        height: String(barH * 0.84),
        fill: seriesColor(chart, s),
      })
    })
  })
}

/** pie / doughnut preview renders the first series only */
function drawPie(svg: SVGElement, chart: ChartDisplay, geom: ChartGeom): void {
  const values = chart.series[0].values.map((v) => (v === null || v < 0 ? 0 : v))
  const total = values.reduce((a, b) => a + b, 0)
  if (total <= 0) return
  const availW = geom.width - (geom.sideLeft ?? 0) - (geom.sideRight ?? 0)
  // only a top legend row shifts the pie; the default margins keep the old centering
  const topRow = geom.top - 12
  const availH = geom.height - topRow
  const cx0 = (geom.sideLeft ?? 0) + availW / 2
  const cy0 = topRow + availH / 2
  const labels = chart.dataLabels
  const explode = Math.min(Math.max(chart.explosionPct ?? 0, 0), 400) / 100
  // exploded slices and outside labels stay within the box: shrink the radius
  const r = Math.max(8, (Math.min(availW, availH) / 2 - (labels ? 28 : 16)) / (1 + explode))
  const ri = (r * Math.min(Math.max(chart.holePct ?? 0, 0), 90)) / 100
  const single = values.filter((v) => v > 0).length === 1
  let angle = -Math.PI / 2
  values.forEach((value, i) => {
    if (value === 0) return
    const sweep = (value / total) * Math.PI * 2
    const mid = angle + sweep / 2
    const cx = cx0 + r * explode * Math.cos(mid)
    const cy = cy0 + r * explode * Math.sin(mid)
    const x1 = cx + r * Math.cos(angle)
    const y1 = cy + r * Math.sin(angle)
    const ix1 = cx + ri * Math.cos(angle)
    const iy1 = cy + ri * Math.sin(angle)
    angle += sweep
    const x2 = cx + r * Math.cos(angle)
    const y2 = cy + r * Math.sin(angle)
    const ix2 = cx + ri * Math.cos(angle)
    const iy2 = cy + ri * Math.sin(angle)
    const large = sweep > Math.PI ? 1 : 0
    let d: string
    if (single) {
      d = `M ${cx - r} ${cy} A ${r} ${r} 0 1 1 ${cx - r} ${cy - 0.01} Z`
      // reverse-sweep inner circle cuts the hole under the nonzero fill rule
      if (ri > 0) d += ` M ${cx - ri} ${cy} A ${ri} ${ri} 0 1 0 ${cx - ri} ${cy - 0.01} Z`
    } else if (ri > 0) {
      d =
        `M ${ix1} ${iy1} L ${x1} ${y1} A ${r} ${r} 0 ${large} 1 ${x2} ${y2} ` +
        `L ${ix2} ${iy2} A ${ri} ${ri} 0 ${large} 0 ${ix1} ${iy1} Z`
    } else {
      d = `M ${cx} ${cy} L ${x1} ${y1} A ${r} ${r} 0 ${large} 1 ${x2} ${y2} Z`
    }
    svgEl(svg, 'path', { d, fill: pointColor(chart, 0, i), stroke: '#fff', 'stroke-width': '1' })
    if (!labels) return
    const parts: string[] = []
    if (labels.cat) parts.push(chart.categories[i] ?? '')
    if (labels.val) parts.push(String(value))
    if (labels.pct) parts.push(`${Math.round((value / total) * 100)}%`)
    const text = parts.join(', ')
    const labelPx = labels.fontPt !== undefined ? labels.fontPt * PT_TO_PX : 10
    // bestFit: inside the slice when the arc at the label radius fits the text, else just outside
    const inside = sweep * r * 0.65 >= text.length * labelPx * 0.6 && !single
    const lr = inside ? Math.max(ri, r * 0.65) : r + 10
    svgEl(
      svg,
      'text',
      {
        x: String(cx + lr * Math.cos(mid)),
        y: String(cy + lr * Math.sin(mid) + 3),
        class: inside ? 'doc-chart-axis-label doc-chart-label-in' : 'doc-chart-axis-label',
        ...chartTextStyle(labels.fontPt, labels.color),
        'text-anchor': inside
          ? 'middle'
          : Math.cos(mid) > 0.1
            ? 'start'
            : Math.cos(mid) < -0.1
              ? 'end'
              : 'middle',
      },
      text,
    )
  })
}

function formatAxisValue(v: number): string {
  const rounded = Math.round(v * 100) / 100
  return Math.abs(rounded) >= 1000 ? String(Math.round(rounded)) : String(rounded)
}

/** Edit chart title / series names / category labels / cached values in place. */
export function wireChartEditing(
  dom: HTMLElement,
  getNode: () => PmNode,
  getPos: () => number | undefined,
  view: EditorView,
): (ProtectedContentEditor & { cleanup(): void }) | null {
  const chart = getNode().attrs.chartDisplay as ChartDisplay | null
  if (!chart) return null
  const targets = Array.from(dom.querySelectorAll<HTMLElement>('.doc-chart-cell, .doc-chart-title'))
  if (targets.length === 0) return null

  const setEditable = (editable: boolean) => {
    for (const target of targets)
      target.setAttribute('contenteditable', editable ? 'true' : 'false')
  }
  const commit = () => {
    const current = getNode()
    const model = current.attrs.chartDisplay as ChartDisplay | null
    if (!model) return
    const next: ChartDisplay = {
      ...model,
      categories: [...model.categories],
      series: model.series.map((s) => ({ ...s, values: [...s.values] })),
    }
    const title = dom.querySelector<HTMLElement>('.doc-chart-title')
    if (title && next.title !== undefined) next.title = protectedText(title).trim()
    for (const cat of Array.from(dom.querySelectorAll<HTMLElement>('.doc-chart-cat'))) {
      const c = parseInt(cat.dataset.cat ?? '', 10)
      if (c >= 0 && c < next.categories.length) next.categories[c] = protectedText(cat).trim()
    }
    for (const name of Array.from(
      dom.querySelectorAll<HTMLElement>('.doc-chart-name.doc-chart-cell'),
    )) {
      const s = parseInt(name.dataset.ser ?? '', 10)
      if (next.series[s]) next.series[s].name = protectedText(name).trim()
    }
    for (const cell of Array.from(dom.querySelectorAll<HTMLElement>('.doc-chart-val'))) {
      const s = parseInt(cell.dataset.ser ?? '', 10)
      const c = parseInt(cell.dataset.val ?? '', 10)
      const ser = next.series[s]
      if (!ser || c < 0 || c >= ser.values.length) continue
      const parsed = Number(protectedText(cell).trim().replace(/,/g, ''))
      // unparseable input keeps the original number instead of corrupting the cache
      if (Number.isFinite(parsed)) ser.values[c] = parsed
    }
    if (JSON.stringify(next) === JSON.stringify(model)) return
    const pos = getPos()
    if (typeof pos !== 'number') return
    view.dispatch(
      view.state.tr.setNodeMarkup(pos, undefined, { ...current.attrs, chartDisplay: next }),
    )
  }
  for (const target of targets) target.addEventListener('keydown', preventProtectedLineBreak)
  window.addEventListener('ai-docs-commit-tables', commit)
  return {
    setEditable,
    commit,
    cleanup: () => {
      for (const target of targets) target.removeEventListener('keydown', preventProtectedLineBreak)
      window.removeEventListener('ai-docs-commit-tables', commit)
    },
  }
}

/** rendering of an anchored textbox (code box / callout card); text is editable in place */
/**
 * WordArt preset CSS approximation applied to the entire textbox container.
 * color: used as -webkit-text-fill-color; stroke: optional -webkit-text-stroke.
 * Derived from the shared cross-app presets; the wordArt-N entries keep
 * sessions with blocks inserted by the old docs-only gallery rendering.
 */
const WORDART_CSS: Record<string, { color: string; stroke?: string; textShadow?: string }> = {
  'wordArt-1': { color: '#4472C4' },
  'wordArt-2': { color: '#7B2FBE', stroke: '1px #4472C4' },
  'wordArt-3': { color: 'transparent', stroke: '2px #4472C4' },
  'wordArt-4': { color: '#1F3864', textShadow: '2px 2px 4px rgba(0,0,0,0.5)' },
  'wordArt-5': { color: '#ED7D31', textShadow: '0 0 8px #ED7D31, 0 0 16px #ED7D31' },
  'wordArt-6': { color: '#C00000' },
}
for (const p of WORDART_PRESETS) {
  WORDART_CSS[p.id] = {
    color: p.fill,
    stroke: p.outline ? `${wordArtStrokePx(p.outline.widthEmu)}px ${p.outline.color}` : undefined,
  }
}

/**
 * A box with its own fill (solid or picture) is drawing content: its text
 * contrasts with that fill, not with the paper, so the dark page leaves every
 * color inside it authored (`.doc-textbox-filled` exclusion in styles.css).
 * Unfilled boxes sit directly on the paper and follow the page like body text.
 */
export function textboxIsFilled(box: TextboxDisplay): boolean {
  return Boolean(box.fill || box.fillImageDataUrl)
}

/**
 * Word-floating placement of a box as inline CSS (position + left/top slot).
 * Word keeps floating drawing objects on the page: a column-relative X that
 * would hang past a paper edge is pulled back on (Word-authored files carry
 * far-negative posOffsets; drawn literally the box leaves the page and cuts
 * across the body text). The floor is the page left edge (a float may sit in
 * the margin), the cap the page right edge; a box wider than the page pins at
 * the left edge like Word. Page-frame offsets (pagePinned / pageRelX) already
 * measure from the page and stay raw, and the authored offset is never
 * rewritten — the clamp is display-only. Cell-anchored boxes resolve against
 * the zero-width .doc-cell-boxes strut (100% = 0px collapses the cap below the
 * floor, pinning every in-cell float at the page edge) and position from the
 * cell anyway: no clamp.
 *
 * The editor's chrome rotator mirrors this slot (the box itself goes static
 * inside it), so a turned shape pivots about its own centre.
 */
export function textboxFloatPlacement(box: TextboxDisplay, opts?: { inCell?: boolean }): string {
  if (!box.floating) return ''
  // Word keeps floating drawing objects on the page: a column-relative X that
  // would hang past a paper edge is pulled back on (Word-authored files carry
  // far-negative posOffsets; drawn literally the box leaves the page and cuts
  // across the body text). The floor is the page left edge (a
  // float may sit in the margin), the cap the page right edge; a box wider
  // than the page pins at the left edge like Word. Page-frame offsets
  // (pagePinned / pageRelX) already measure from the page and stay raw, and
  // the authored offset is never rewritten — the clamp is display-only.
  // Cell-anchored boxes resolve against the zero-width .doc-cell-boxes strut
  // (100% = 0px collapses the cap below the floor, pinning every in-cell
  // float at the page edge) and position from the cell anyway: no clamp.
  const geom = resolveAnchor(textboxAnchor(box), {}, TEXTBOX_CTX)
  // a vertical line's band straddles the stroke
  const rawLeftPx = ((geom.x ?? 0) - (box.lineVert ? (box.widthPx ?? 0) / 2 : 0)).toFixed(1)
  const leftCss =
    box.widthPx && !box.pagePinned && !box.pageRelX && !opts?.inCell
      ? `clamp(calc(0px - var(--doc-margin-left,0px)), ${rawLeftPx}px, ` +
        `calc(var(--doc-content-w,100%) - ${box.widthPx}px + var(--doc-margin-right,0px)))`
      : `${rawLeftPx}px`
  // and a level line's band, its y
  const topPx = (geom.y ?? 0) - (box.lineFlat ? (box.heightPx ?? 0) / 2 : 0)
  return `position:absolute;left:${leftCss};top:${topPx.toFixed(1)}px`
}

/** two opposite insets, scaled down together when they exceed the box's extent */
export function fitInsets(start: number, end: number, extent?: number): [number, number] {
  const r2 = (v: number): number => Math.round(v * 100) / 100
  const over = extent && start + end > extent ? extent / (start + end) : 1
  return [r2(start * over), r2(end * over)]
}

export function textboxBoxStyle(
  box: TextboxDisplay,
  opts?: { inCell?: boolean; editorChrome?: boolean },
): string {
  const boxW = box.widthPx ?? 189
  const boxH = box.heightPx ?? 113
  // Word keeps shape text inside the preset's text rectangle (e.g. the
  // ellipse's inscribed rect); bodyPr insets apply within that rect
  const geomInset = box.prst ? shapeTextInsetsPx(box.prst, boxW, boxH) : null
  // a textless shape smaller than its insets keeps its size: the insets give way
  const textless = box.paras.length === 0
  const [insetLeft, insetRight] = fitInsets(
    (box.insetLeftPx ?? 9.6) + (geomInset?.l ?? 0),
    (box.insetRightPx ?? 9.6) + (geomInset?.r ?? 0),
    textless ? box.widthPx : undefined,
  )
  const [insetTop, insetBottom] = fitInsets(
    (box.insetTopPx ?? 4.8) + (geomInset?.t ?? 0),
    (box.insetBottomPx ?? 4.8) + (geomInset?.b ?? 0),
    textless ? box.heightPx : undefined,
  )
  // a translucent solid fill rides along as an 8-digit hex (svg and css alike)
  const fill =
    box.fill && box.fillAlpha !== undefined
      ? box.fill +
        Math.round(box.fillAlpha * 255)
          .toString(16)
          .padStart(2, '0')
      : box.fill
  // preset/custom geometry renders as an SVG background so the border follows
  // the outline (a clip-path would clip a CSS outline away with the box corners)
  // a picture drawn in a preset geometry (pic:spPr prstGeom) is the photo
  // clipped to the outline, not a shape under a rectangular photo
  const picClip =
    box.fillImageDataUrl && box.prst && !box.pathData
      ? (shapePaths(box.prst, boxW, boxH)?.main ?? null)
      : null
  // a:xfrm flipH / flipV: the outline is mirrored and the text stays upright,
  // as in Word. A picture can only turn over with its whole box, so a picture
  // box without text is mirrored whole. A straight line's flips pick its ends
  const flipped = (box.flipH || box.flipV) && !isStraightLineKind(box.prst)
  const flipsWhole = flipped && !!box.fillImageDataUrl && box.paras.length === 0
  const mirror = flipped && !flipsWhole ? { h: box.flipH, v: box.flipV } : undefined
  const geomCss = picClip
    ? null
    : box.pathData
      ? custGeomBackgroundCss(
          box.pathData,
          boxW,
          boxH,
          fill,
          box.borderColor,
          box.borderWidthPx,
          mirror,
          box.borderDash,
        )
      : box.prst
        ? shapeBackgroundCss(
            box.prst,
            boxW,
            boxH,
            fill,
            box.borderColor,
            {
              diag: box.lineDiag,
              vert: box.lineVert,
              flipH: box.flipH,
              flipV: box.flipV,
              dash: box.borderDash,
              hatch: box.borderPattern,
              adjust: box.prstAdjust,
              ends: box.lineEnds,
              endSizes: box.lineEndSizes,
              // a box with text keeps its clip, and its heads stay in the background
              headsOverlay: box.paras.every(
                (para) => !para.cells && para.runs.every((r) => !r.text && !r.image),
              ),
            },
            box.borderWidthPx,
            mirror,
          )
        : null
  const waStyle = box.wordArtId ? WORDART_CSS[box.wordArtId] : undefined
  // picture fill (photo boxes / a:blipFill): tiles repeat at natural size,
  // stretch fills cover the whole box. Document data, hence inline.
  const fillImage = box.fillImageDataUrl
    ? `background-image:url("${box.fillImageDataUrl}");` +
      (box.fillTile
        ? 'background-repeat:repeat'
        : 'background-repeat:no-repeat;background-size:100% 100%')
    : ''
  // a filter recolours the whole box, so only a bare picture takes one
  const fillRecolor =
    box.picture && box.fillImageDuotone && !box.borderColor && box.paras.length === 0
      ? pictureFilterCss({ duotone: box.fillImageDuotone })
      : ''
  // the editor's chrome layer (.box-rotator) carries the rotation so the
  // selection handles turn with the box; the box itself stays unturned there
  const transforms = [
    box.rotDeg && !opts?.editorChrome ? `rotate(${box.rotDeg}deg)` : '',
    flipsWhole && box.flipH ? 'scaleX(-1)' : '',
    flipsWhole && box.flipV ? 'scaleY(-1)' : '',
  ]
  // the float slot normally lives on the box; in the editor's chrome the
  // rotator mirrors it and the box goes static inside (see textboxFloatPlacement)
  const floatPos = opts?.editorChrome ? '' : textboxFloatPlacement(box, opts)
  // the head layer hangs off the box and reaches past its edges
  const headsOver = !!geomCss?.includes('--shape-heads:')
  return [
    geomCss ?? '',
    headsOver ? `overflow:visible${floatPos ? '' : ';position:relative'}` : '',
    !geomCss && fill ? `background-color:#${fill}` : '',
    !geomCss && box.borderColor ? `border-color:#${box.borderColor}` : '',
    !geomCss && box.borderColor ? `border-width:${box.borderWidthPx ?? 1}px` : '',
    !geomCss && box.borderColor && box.borderDash ? `border-style:${box.borderDash}` : '',
    fillImage,
    fillRecolor,
    picClip ? `clip-path:path("${picClip}")` : '',
    // shape-style fontRef color: the box default, so runs carrying their own
    // w:color still override it through the run spans (+ dark-page twin)
    box.textColor ? `color:#${box.textColor};${dkColor(box.textColor)}` : '',
    floatPos,
    box.widthPx ? `width:${box.widthPx}px` : '',
    // Word clips fixed-height (noAutofit) boxes instead of growing them
    box.heightPx ? `height:${box.heightPx}px` : '',
    `padding:${insetTop}px ${insetRight}px ${insetBottom}px ${insetLeft}px`,
    transforms.filter(Boolean).length > 0
      ? `transform:${transforms.filter(Boolean).join(' ')}`
      : '',
    waStyle?.color ? `-webkit-text-fill-color:${waStyle.color}` : '',
    waStyle?.stroke ? `-webkit-text-stroke:${waStyle.stroke}` : '',
    // imported VML WordArt outline (document data, not chrome)
    !waStyle?.stroke && box.textOutline
      ? `-webkit-text-stroke:${box.textOutline.widthPx}px #${box.textOutline.colorHex}`
      : '',
    // behindDoc anchor: under the body text (per box, so paragraphs mixing
    // behind and front drawings keep the split); the relativeHeight rank
    // orders overlapping floats within each band like the image z bands
    box.behind
      ? `z-index:${Math.min(-1, -1000 + (box.z ?? 0))}`
      : box.floating && box.z !== undefined
        ? `z-index:${Math.max(1, 2 + box.z)}`
        : '',
    // WordArt strings never wrap; spill instead of clipping when the
    // font-size approximation runs slightly wide
    box.nowrap ? 'white-space:nowrap;overflow:visible' : '',
    // wps:bodyPr anchor="ctr|b": text body hugs the box middle/bottom; content
    // taller than the box starts at the top and spills down like Word (never
    // pushed above the box top where the clip would hide the first lines)
    box.vAlign && box.heightPx
      ? `display:flex;flex-direction:column;justify-content:${
          box.vAlign === 'bottom' ? 'safe flex-end' : 'safe center'
        }`
      : '',
    waStyle?.textShadow ? `text-shadow:${waStyle.textShadow}` : '',
  ]
    .filter(Boolean)
    .join(';')
}

const KR_WJ_SPEC = ['span', { class: 'doc-kr-wj' }]

/** paragraph styleId -> inherited ascii face of the open document (the editor's
 *  asciiOf; static runs without a face of their own scale their pads by it) */
let staticAsciiOf: AsciiFamilyOf = () => null
export function setStaticAsciiResolver(getStorage: () => ListNumberingStorage | undefined): void {
  staticAsciiOf = asciiFamilyResolver(getStorage)
  staticEaOf = eaFamilyResolver(getStorage)
}
let staticEaOf: FaceOf = () => null

/** faces a run without its own inherits from its paragraph style, for the editors
 *  that hold no style table (text boxes, headers and footers) */
export function staticInheritedFaces(styleId: unknown): {
  ascii: string | null
  eastAsia: string | null
} {
  return { ascii: staticAsciiOf(styleId), eastAsia: staticEaOf(styleId) }
}

const EMPTY_SEGMENTS: InlineSegments = { segments: [], joiners: [] }

/** a plain cell paragraph (one unstyled run) with its inline segments applied */
function plainTextSpecs(text: string): unknown[] {
  const run = { text, offset: 0, size: text.length, attrs: null }
  return splitBySegments(
    text,
    inlineSegments({
      runs: [run],
      autospace: true,
      inheritedAscii: staticAsciiOf(undefined),
      inheritedEa: null,
      wordWrap: true,
      eaLang: docEastAsiaLang(),
      balancedSpaces: balancedSpaceWideningOn(),
      justified: false,
      simsunGapLineHeight: null,
      lineMultiple: 'inherited',
    }),
  )
}

/** text split by the inline segments of its run: wrapped class/style spans and
 *  U+2060 word-joiner spans (static-DOM counterpart of the editor's decorations) */
function splitBySegments(text: string, segs: InlineSegments): unknown[] {
  const wraps = [...segs.segments].sort((x, y) => x.from - y.from)
  const joiners = segs.joiners
  if (wraps.length === 0 && joiners.length === 0) return [text]
  const out: unknown[] = []
  let start = 0
  let j = 0
  const emitJoinersBefore = (at: number) => {
    for (; j < joiners.length && joiners[j] <= at; j++) {
      if (joiners[j] > start) out.push(text.slice(start, joiners[j]))
      start = joiners[j]
      out.push(KR_WJ_SPEC)
    }
  }
  for (const seg of wraps) {
    emitJoinersBefore(seg.from)
    if (seg.from > start) out.push(text.slice(start, seg.from))
    const attrs: Record<string, string> = {}
    if (seg.cls) attrs.class = seg.cls
    if (seg.style) attrs.style = seg.style
    out.push(['span', attrs, text.slice(seg.from, seg.to)])
    start = seg.to
  }
  emitJoinersBefore(text.length)
  if (start < text.length) out.push(text.slice(start))
  return out
}

/** run → styled <span> (+ inline <img>) specs, shared by textbox and table-cell rendering */
export function runSpanSpecs(run: Run, autoSpace?: AutoSpace, segs?: InlineSegments): DomSpec[] {
  const out: DomSpec[] = []
  // a run can carry both w:t text and a w:drawing; the text renders before the
  // image (generate.ts / the editable path keep the same order)
  if (run.text !== '' || !run.image)
    out.push(textSpanSpec(run, autoSpace, segs ?? runSegments([run], autoSpace)[0]))
  if (run.image?.rule) {
    const decls = inlineRuleDecls({ ...run.image.rule, sizeHalfPoints: run.sizeHalfPoints })
    out.push([
      'span',
      { class: INLINE_RULE_CLASS, ...(decls.length ? { style: decls.join(';') } : {}) },
    ])
  } else if (run.image) {
    const attrs: Record<string, string> = { class: 'doc-inline-img', src: run.image.dataUrl }
    const { widthPx, heightPx, rotDeg, flipH, flipV } = run.image
    const styles: string[] = []
    if (widthPx)
      styles.push(`width:${widthPx}px`, heightPx ? `height:${heightPx}px` : 'height:auto')
    styles.push(...pictureLayerDecls(run.image.layers))
    styles.push(...runPicturePaintDecls(run.image))
    const xf = pictureTransformFns(rotDeg, flipH, flipV)
    if (xf.length) styles.push(`transform:${xf.join(' ')}`)
    const qtMargin = quarterTurnMarginCss(quarterTurnInsetPx(widthPx ?? 0, heightPx ?? 0, rotDeg))
    if (qtMargin) styles.push(qtMargin)
    if (styles.length) attrs.style = styles.join(';')
    const revClass = runRevClass(run)
    // a tracked picture follows the Markup views and takes the cue of the editable one
    out.push(
      revClass
        ? ['span', { class: revClass }, ['span', { class: 'doc-inline-pic' }, ['img', attrs]]]
        : ['img', attrs],
    )
  }
  return out
}

function runRevClass(run: Run): string {
  return [run.ins && 'doc-ins', run.del && 'doc-del'].filter(Boolean).join(' ')
}

function textSpanSpec(
  run: Run,
  autoSpace?: AutoSpace,
  segs: InlineSegments = EMPTY_SEGMENTS,
): DomSpec {
  // the cs chain sizes complex-script text, and every character of an rtl run (marks.ts)
  const cs = run.csFont && (run.cs || textHasComplexScript(run.text)) ? run.csFont : undefined
  const face = runFaceDecls(run, cs ?? null)
  const letterSpacing = runLetterSpacingCss(run)
  const kerning = fontKerningCss(run)
  const runStyle = [
    // authored color stays the declaration; the --dk-c twin feeds the dark page (dark-page.ts)
    run.color && !paperColorEffect(run.textEffect) ? textColorDecls(run.color).join(';') : '',
    run.bold ? 'font-weight:700' : run.bold === false ? 'font-weight:normal' : '',
    run.italic ? 'font-style:italic' : run.italic === false ? 'font-style:normal' : '',
    run.underline ? 'text-decoration:underline' : '',
    ...face.decls,
    run.sizeHalfPoints ? `font-size:${run.sizeHalfPoints / 2}pt` : '',
    // after the size, which it replaces (scriptSizeDecl); glyphs of a face with its own
    // script size are resized by the paragraph's segments (scriptSizeSegments)
    run.vertAlign === 'superscript'
      ? `vertical-align:super;${scriptSizeDecl(run.sizeHalfPoints)}`
      : '',
    run.vertAlign === 'subscript' ? `vertical-align:sub;${scriptSizeDecl(run.sizeHalfPoints)}` : '',
    letterSpacing ? `letter-spacing:${letterSpacing}` : '',
    kerning ? `font-kerning:${kerning}` : '',
    run.textOutline ? textOutlineDecl(run.textOutline) : '',
    run.textEffect ? textEffectDecls(run.textEffect).join(';') : '',
    run.dstrike ? doubleStrikeDecl() : '',
    run.glow ? glowDecl(run.glow) : '',
    run.textFill && !paperColorEffect(run.textEffect) ? textFillDecls(run.textFill).join(';') : '',
    run.positionHalfPoints ? positionDecl(run.positionHalfPoints, !!run.vertAlign) : '',
    run.caps === 'all' ? 'text-transform:uppercase' : '',
    run.caps === 'small' ? 'font-variant-caps:small-caps' : '',
    run.caps === 'none' ? 'text-transform:none;font-variant-caps:normal' : '',
    // explicit autoSpaceDE/DN off also disables the browser's native gap (same as the editor path)
    autoSpace != null && autoSpace !== true ? 'text-autospace:no-autospace' : '',
  ]
    .filter(Boolean)
    .join(';')
  const content = splitBySegments(run.text, segs)
  // hyperlink runs keep the editable path's look (.doc-link) and real href;
  // App-level click handling prevents in-place navigation (jump on mod+click)
  const attrs: Record<string, string> = {}
  if (runStyle) attrs.style = runStyle
  if (run.styleId) attrs['data-style'] = run.styleId
  const revClass = [runRevClass(run), run.offGrid && 'doc-off-grid'].filter(Boolean).join(' ')
  if (revClass) attrs.class = revClass
  // cs-slot run: styles.css .doc-cs-mixed collapses its line box
  if (cs) attrs['data-cs'] = ''
  // bold/italic cut of a per-cut size-adjusted alias: .doc-cut-adjusted collapses its line box
  if (face.cutAdjusted) attrs['data-cut-adj'] = ''
  if (run.link?.href) {
    attrs.class = [run.link.plain ? 'doc-link doc-link-plain' : 'doc-link', revClass]
      .filter(Boolean)
      .join(' ')
    attrs.href = run.link.href
    if (run.link.tooltip) attrs.title = run.link.tooltip
    return ['a', attrs, ...content]
  }
  return ['span', attrs, ...content]
}

/** run spans with the paragraph's inline segments applied (pads at CJK-Latin seams,
 *  balanced spaces, Korean no-break joiners, hinted quotes); para = the paragraph's style
 *  id (inherited ascii face) and wordWrap */
export function runSpansWithPads(runs: Run[], autoSpace?: AutoSpace, para?: StaticPara): DomSpec[] {
  const segs = runSegments(runs, autoSpace, para)
  return runs.flatMap((run, k) => runSpanSpecs(run, autoSpace, segs[k]))
}

/** the paragraph-level segments of a run list, split per run; a run rendered
 *  alone (field result, stray line) is its own one-run paragraph */
type StaticPara = { styleId?: string } & Partial<
  Pick<ParaFormat, 'wordWrap' | 'lineRule' | 'lineRawTwips' | 'lineSpacing' | 'eastAsiaLang'>
>

function runSegments(
  runs: Run[],
  autoSpace?: AutoSpace,
  para?: StaticPara,
  line?: { before: Run[]; after: Run[] },
): InlineSegments[] {
  const { runs: inline, byRun } = inlineRunsOf(runs)
  const all = inlineSegments({
    runs: inline,
    lineBefore: line && inlineRunsOf(line.before).runs,
    lineAfter: line && inlineRunsOf(line.after).runs,
    autospace: autospaceMode(autoSpace),
    inheritedAscii: staticAsciiOf(para?.styleId),
    inheritedEa: staticEaOf(para?.styleId),
    wordWrap: para?.wordWrap !== false,
    eaLang: para?.eastAsiaLang ?? docEastAsiaLang(),
    balancedSpaces: balancedSpaceWideningOn(),
    justified: false,
    simsunGapLineHeight: null,
    lineMultiple: inlineLiftLineMultiple(para?.lineRule, para?.lineRawTwips, para?.lineSpacing),
  })
  return byRun.map((r) => segmentsOfRun(all, r))
}

/** segments of runs rendered one at a time: each stays its own paragraph and sees the
 *  run on either side, where a date separator can sit on the run boundary */
export function loneRunSegments(runs: Run[]): (InlineSegments | undefined)[] {
  if (!runs.some(runIsRtl)) return runs.map(() => undefined)
  const inked = (r: Run) => r.text !== '' || !!r.image
  return runs.map(
    (run, k) =>
      runSegments([run], undefined, undefined, {
        before: runs.slice(0, k).filter(inked).slice(-1),
        after: runs
          .slice(k + 1)
          .filter(inked)
          .slice(0, 1),
      })[0],
  )
}

/** camelCase style record (hf-dom helpers) as inline CSS text */
function styleText(style: Record<string, string>): string {
  return Object.entries(style)
    .map(([k, v]) => `${k.replace(/[A-Z]/g, (c) => `-${c.toLowerCase()}`)}:${v}`)
    .join(';')
}

/** table row inside a textbox: the header/footer layout-table row markup
 *  (flex columns sized by the cells, per-cell borders / shading / margins) */
function textboxRowSpec(para: TextboxParaDisplay): DomSpec {
  const cells = (para.cells ?? []).map((cell): DomSpec => {
    const geom = hfCellGeometry(cell)
    const decls = [styleText(geom.style)]
    // document content colors (w:shd / borders) plus their dark-page twins
    if (cell.fill) decls.push(`background-color:#${cell.fill}`, dkBackground(`#${cell.fill}`))
    for (const [side, css] of Object.entries(geom.borders)) {
      decls.push(dkBorder(side as DkBorderSide, css))
    }
    if (geom.diagonals) decls.push(dkBackgroundImage(geom.diagonals))
    const lines = (cell.paras.length > 0 ? cell.paras : [[]]).map((runs, k): DomSpec => {
      const box = hfCellParaBox(cell.paraProps?.[k], undefined, runs, para.row)
      const attrs: Record<string, string> = {
        class: ['page-hf-cell-para', ...box.classes].join(' '),
      }
      const style = styleText(box.style)
      if (style) attrs.style = style
      return runs.length === 0
        ? ['div', attrs, ' ']
        : ['div', attrs, ...runSpansWithPads(runs, undefined, cell.paraProps?.[k])]
    })
    return ['div', { class: 'page-hf-cell', style: decls.filter(Boolean).join(';') }, ...lines]
  })
  const attrs: Record<string, string> = { class: 'doc-textbox-row page-hf-row' }
  const style = styleText(hfRowStyle(para.row))
  if (style) attrs.style = style
  return ['div', attrs, ...cells]
}

export function renderTextboxSpec(
  box: TextboxDisplay,
  opts?: { inCell?: boolean; editorChrome?: boolean },
): DomSpec {
  const style = textboxBoxStyle(box, opts)
  const boxAttrs: Record<string, string> = {
    class: textboxIsFilled(box) ? 'doc-textbox doc-textbox-filled' : 'doc-textbox',
  }
  if (box.picture) {
    boxAttrs.class += ' doc-textbox-picture'
  }
  if (box.vert) boxAttrs.class += ` doc-textbox-vert doc-textbox-${box.vert.toLowerCase()}`
  if (style) boxAttrs.style = style
  // page-absolute V rendered from the anchor: syncFloatShifts re-pins it
  if (box.floating && box.pageRelV) {
    boxAttrs['data-page-rel-v'] = '1'
    if (box.pageRelVFrom === 'page') boxAttrs['data-page-rel-from'] = 'page'
  }
  // page-absolute X: the column-layout counter-translate keys on this
  if (box.floating && box.pageRelX) {
    boxAttrs['data-page-rel-x'] = '1'
    if (box.pageRelXFrom === 'page') boxAttrs['data-page-rel-x-from'] = 'page'
  }
  // layoutInCell="0" page-positioned cell box: pinCellBoxesToPage lands it on
  // the page from these raw offsets instead of the cell origin
  if (opts?.inCell && cellBoxOnPage(box)) {
    boxAttrs['data-cell-page'] = '1'
    boxAttrs['data-cell-page-x'] = ((box.offsetXEmu ?? 0) / 9525).toFixed(1)
    boxAttrs['data-cell-page-y'] = ((box.offsetYEmu ?? 0) / 9525).toFixed(1)
  }
  // wrapNone/front/behind boxes never open pages: Word clips them at their
  // anchor's page edge (a letterhead's page-tall art box must not add a page)
  if (box.floating && !box.bandTopPx && !box.bandBottomPx && !box.wrapSide) {
    boxAttrs['data-no-spill'] = '1'
  }
  if (box.floating && box.pageBand && box.pageRelV) boxAttrs['data-page-band'] = '1'
  // side-wrapped floating box: a page obstacle for every later line (syncWrapObstacles)
  if (box.floating && box.wrapSides) {
    boxAttrs['data-wrap-side'] = '1'
    const d = box.wrapDistPx
    if (d) boxAttrs['data-wrap-dist'] = `${d.l} ${d.r} ${d.t} ${d.b}`
  }

  const paras: DomSpec[] = box.paras.map((para) => {
    if (para.cells) return textboxRowSpec(para)
    const spans: DomSpec[] = runSpansWithPads(para.runs, para.autoSpace, para)
    const text = para.runs.map((r) => r.text).join('')
    // same line box as body/cell paragraphs (para-layout-spec); inheriting the
    // page's computed line-height instead inflated every CJK textbox line to
    // the body's pixel value
    const line = fromRuns(para, para.runs, text, 'textbox')
    const pStyles = [
      // .doc-textbox-para's pre-wrap would still wrap a nowrap (WordArt) box
      box.nowrap ? 'white-space:nowrap' : '',
      // undeclared spacing inherits the document default via the
      // .doc-textbox-para stylesheet rule (an inline base would override it)
      ...line.styles,
    ]
      .filter(Boolean)
      .join(';')
    const pAttrs: Record<string, string> = {
      class: [
        'doc-textbox-para',
        ...(spans.length === 0 ? ['doc-textbox-para-empty'] : []),
        ...line.classes,
      ].join(' '),
    }
    if (para.styleId) pAttrs['data-style'] = para.styleId
    if (pStyles) pAttrs.style = pStyles
    const mirrored = staticRunReflections(para.runs)
    if (mirrored) pAttrs['data-refl-runs'] = mirrored
    // empty paragraphs hold a <br> so the caret can land on them while editing
    if (spans.length === 0) return ['div', pAttrs, ['br', {}]]
    return wrapsLtrRuns(para, para.runs)
      ? ['div', pAttrs, ['span', { class: 'doc-ltr-runs' }, ...spans]]
      : ['div', pAttrs, ...spans]
  })

  return ['div', boxAttrs, ...paras]
}

/**
 * Cell paragraph block: the shared line box (para-layout-spec fromRuns) plus
 * the cell-only classes and the LTR-runs wrapper. Block divs keep innerText's
 * one-\n-per-paragraph semantics that cell edit write-back depends on.
 */
function cellParaSpec(
  content: unknown[],
  text: string,
  runs: Run[] | null,
  fmt?: TableParagraph,
): DomSpec {
  const line = fromRuns(fmt, runs, text, 'cell')
  const styles = line.styles
  const extraClasses = line.classes
  // a space-only paragraph is sized by its mark like an empty one (Word probe 2026-09-11)
  const markSized = !text || SPACE_ONLY_RE.test(text)
  // a picture-only paragraph is exactly the image tall (no strut/descender
  // slack), like the body image block
  const pictureOnly = !text && !!runs?.some((r) => r.image && !r.image.rule)
  const attrs: Record<string, string> = { style: styles.join(';') }
  const classes: string[] = ['doc-cell-para', ...extraClasses]
  if (fmt?.styleId) attrs['data-style'] = fmt.styleId
  const mirrored = staticRunReflections(runs)
  if (mirrored) attrs['data-refl-runs'] = mirrored
  // empty paragraphs get the Latin factor (.doc-table .doc-p-empty) and a <br> line box
  if (pictureOnly) classes.push('doc-p-picture')
  else if (markSized) classes.push('doc-p-empty')
  attrs.class = classes.join(' ')
  if (content.length === 0) return ['div', attrs, ['br', {}]]
  return wrapsLtrRuns(fmt, runs)
    ? ['div', attrs, ['span', { class: 'doc-ltr-runs' }, ...content]]
    : ['div', attrs, ...content]
}

/** anchored shapes/textboxes of a table cell: a zero-width float strut whose
 * height reserves the lowest box bottom (Word grows the row to hold them);
 * wrapNone boxes overlay the cell without growing it */
export function cellBoxesSpec(boxes: TextboxDisplay[]): DomSpec {
  if (boxes.length === 0) return ['div', { class: 'doc-cell-boxes' }]
  // a page-positioned group (splitCellBoxGroup) gets its own strut: the
  // preview un-positions it so the boxes resolve against the page box like
  // top-level page-relative floats; Word does not grow the row for them
  const onPage = boxes.every(cellBoxOnPage)
  let bottom = 0
  for (const b of boxes) {
    if (b.noWrap || onPage) continue
    bottom = Math.max(bottom, (b.offsetYEmu ?? 0) / 9525 + (b.heightPx ?? b.minHeightPx ?? 0))
  }
  return [
    'div',
    {
      class: onPage ? 'doc-cell-boxes doc-cell-boxes-page' : 'doc-cell-boxes',
      contenteditable: 'false',
      style: bottom > 0 ? `height:${bottom.toFixed(1)}px` : '',
    },
    ...boxes.map((b): DomSpec => {
      const spec = renderTextboxSpec(b, { inCell: true })
      if (b.floating) return spec
      const left = (b.offsetXEmu ?? 0) / 9525
      const top = (b.offsetYEmu ?? 0) / 9525
      return [
        'div',
        { style: `position:absolute;left:${left.toFixed(1)}px;top:${top.toFixed(1)}px` },
        spec,
      ]
    }),
  ]
}

/** one anchor paragraph's boxes split into page-positioned and in-cell struts */
export function splitCellBoxGroup(group: TextboxDisplay[]): TextboxDisplay[][] {
  const onPage = group.filter(cellBoxOnPage)
  const inCell = group.filter((b) => !cellBoxOnPage(b))
  return [onPage, inCell].filter((g) => g.length > 0)
}

/** a layoutInCell="0" box with a page/margin-relative offset: Word positions it
 *  on the page, not in the cell (resume templates: avatar and header bar
 *  anchored in the first cell of a page-anchored floating table) */
export function cellBoxOnPage(box: TextboxDisplay): boolean {
  return !!box.outsideCell && !!box.floating && !!box.pageRelV
}

/** read-only <table> DOM spec from the display model (vMerge -> rowSpan);
 *  nested = rendered inside a cell, capped at the cell instead of spilling into page margins */
export function renderTableSpec(model: TableModel, nested = false): DomSpec {
  // grid positions per row (accounting for colSpan) so vertical merges line up
  const positions: number[][] = model.rows.map((row) => {
    let col = 0
    return row.map((cell) => {
      const at = col
      col += cell.colSpan ?? 1
      return at
    })
  })

  const bodyRows: DomSpec[] = model.rows.map((row, ri) => {
    const tds: DomSpec[] = []
    row.forEach((cell, ci) => {
      if (cell.vMerge === 'continue') return
      let rowSpan = 1
      if (cell.vMerge === 'restart') {
        const gridCol = positions[ri][ci]
        for (let r = ri + 1; r < model.rows.length; r++) {
          const idx = positions[r].indexOf(gridCol)
          if (idx === -1 || model.rows[r][idx].vMerge !== 'continue') break
          rowSpan++
        }
      }
      const collapsedBw = collapsedCellBw(row, ci)
      // the cell's own shading and lines over its table style's
      const fill = effectiveCellFill(cell)
      const lines = effectiveCellBorders(cell)
      const style = [
        // gridBefore/gridAfter placeholder: bare grid space, never bordered/filled
        cell.gridGap ? 'border:none;background:none' : '',
        // vertical-text cells: writing-mode rides the .cell-vert/.cell-clip wrapper below
        cell.textDirection ? 'position:relative' : '',
        // authored colors stay the declarations; --dk-* twins feed the dark page (dark-page.ts)
        cell.styleColor ? `color:#${cell.styleColor};${dkColor(cell.styleColor)}` : '',
        cell.styleBold ? 'font-weight:600' : '',
        fill ? `background-color:#${fill};${dkBackground(`#${fill}`)}` : '',
        cell.align ? `text-align:${cell.align}` : '',
        cell.vAlign && cell.vAlign !== 'top'
          ? `vertical-align:${cell.vAlign === 'center' ? 'middle' : 'bottom'}`
          : '',
        // w:tcBorders — nested/read-only tables get no default gridlines, so
        // per-cell borders are the only line source for style-less documents
        ...(['top', 'left', 'bottom', 'right'] as const).map((side) => {
          const v = borderLineCss(lines?.[side])
          const collapsed =
            side === 'left' ? collapsedBw?.l : side === 'right' ? collapsedBw?.r : undefined
          const bw =
            side === 'left' || side === 'right'
              ? (collapsed ?? borderWidthPx(lines?.[side]))
              : undefined
          if (!v) return collapsed !== undefined ? `--cell-bw-${DK_SIDE[side]}:${collapsed}px` : ''
          const css = `border-${side}:${v};${dkBorder(DK_SIDE[side], v)}`
          return side === 'left' || side === 'right'
            ? `${css};--cell-bw-${DK_SIDE[side]}:${bw}px`
            : `${css};${bdDeltaCss(side, lines?.[side])}`
        }),
        (() => {
          const layers = (['tl2br', 'tr2bl'] as const)
            .map((d) => cellDiagonalCss(lines?.[d], d))
            .filter((v): v is string => v !== null)
            .join(',')
          return layers ? `background-image:${layers};${dkBackgroundImage(layers)}` : ''
        })(),
        ...(['left', 'right'] as const).map((side) =>
          cell.cellMarTwips?.[side] !== undefined
            ? `--doc-cell-pad-${DK_SIDE[side]}:${cellPadPx(cell.cellMarTwips[side]!)}`
            : '',
        ),
      ]
        .filter(Boolean)
        .join(';')
      const tdAttrs: Record<string, string> = {}
      if (style) tdAttrs.style = style
      {
        const ink = fillInk(fill)
        if (ink) tdAttrs['data-ink'] = ink
      }
      // not in-flow evidence for the .cell-vert switch (same as tableCellHtml)
      if (cell.gridGap) tdAttrs['data-grid-gap'] = '1'
      if (cell.hideMark) tdAttrs['data-hide-mark'] = '1'
      if (cell.colSpan && cell.colSpan > 1) tdAttrs.colspan = String(cell.colSpan)
      if (rowSpan > 1) tdAttrs.rowspan = String(rowSpan)
      const paraBlocks: DomSpec[] = cell.richParas?.length
        ? cell.richParas.map((p) => {
            const runs = p.runs.filter((run) => run.text !== '' || run.image)
            return cellParaSpec(
              runSpansWithPads(runs, p.autoSpace, p),
              runs.map((r) => r.text).join(''),
              runs,
              p,
            )
          })
        : cell.paras.map((p) => cellParaSpec(p === '' ? [] : plainTextSpecs(p), p, null))
      // nested tables spliced in at their paragraph anchors (cells with them are never editable)
      const nested = cell.nestedTables ?? []
      const anchorOf = (i: number) =>
        Math.min(cell.nestedTableAnchors?.[i] ?? paraBlocks.length, paraBlocks.length)
      // anchored shapes group before their anchor paragraph (same strut as the
      // editable docCellBoxes node), so read-only and nested cells draw them too
      const boxGroups = new Map<number, TextboxDisplay[]>()
      ;(cell.anchoredBoxes ?? []).forEach((b, i) => {
        const at = Math.min(cell.anchoredBoxAnchors?.[i] ?? 0, paraBlocks.length)
        boxGroups.set(at, [...(boxGroups.get(at) ?? []), b])
      })
      const content: unknown[] = []
      let ni = 0
      const boxesAt = (pi: number) => {
        const group = boxGroups.get(pi)
        if (group) for (const g of splitCellBoxGroup(group)) content.push(cellBoxesSpec(g))
      }
      paraBlocks.forEach((blk, pi) => {
        while (ni < nested.length && anchorOf(ni) <= pi)
          content.push(renderTableSpec(nested[ni++], true))
        boxesAt(pi)
        content.push(blk)
      })
      while (ni < nested.length) content.push(renderTableSpec(nested[ni++], true))
      boxesAt(paraBlocks.length)
      if (content.length === 0) content.push('\u00a0')
      const clip = cellClipTwips(model, ri, cell, rowSpan)
      const wm = cellWritingMode(cell.textDirection ?? null)
      if (clip !== null) {
        const clipStyle = cellClipStyle(cell.vAlign ?? null, clip)
        tds.push([
          'td',
          tdAttrs,
          ['div', { class: 'cell-clip', style: wm ? `${clipStyle};${wm}` : clipStyle }, ...content],
        ])
      } else if (wm) {
        // rotated text wraps into the row height the horizontal cells produce
        // instead of stretching the row (same rule as tableCellSpec); rows with
        // no other height source drop the wrapper back into flow via the
        // cell-vert-host :has() switch in styles.css
        tdAttrs.class = tdAttrs.class ? `${tdAttrs.class} cell-vert-host` : 'cell-vert-host'
        const av = cellVAlignGridCss(cell.vAlign ?? null)
        tds.push([
          'td',
          tdAttrs,
          ['div', { class: 'cell-vert', style: av ? `${wm};${av}` : wm }, ...content],
        ])
      } else {
        tds.push(['td', tdAttrs, ...content])
      }
    })
    const trAttrs: Record<string, string> = {}
    const inFlow = row.filter((cell) => !cell.gridGap)
    const trStyles = rowPadVarsCss(inFlow.map((cell) => cell.cellMarTwips))
    const rh = model.rowHeightsTwips?.[ri]
    if (rh) {
      trStyles.push(
        rowHeightCss(
          rh,
          inFlow.map((cell) => effectiveCellBorders(cell)),
          inFlow.map((cell) => cell.cellMarTwips),
          model.rowHeightRules?.[ri] ?? null,
        ),
      )
    }
    if (trStyles.length > 0) trAttrs.style = trStyles.join(';')
    return ['tr', trAttrs, ...tds]
  })

  const tableChildren: unknown[] = []
  const spacingShares = model.cellSpacingTwips
    ? cellSpacingGridSharesTwips(model.colWidthsTwips?.length ?? 1, model.cellSpacingTwips)
    : null
  const spacingBorders = model.cellSpacingTwips
    ? cellSpacingBorderPx(model.colWidthsTwips?.length ?? 1, model.borders)
    : null
  const colPx = !model.widthPct
    ? model.colWidthsTwips?.map((w, i) =>
        Math.max(1, Math.round((w - (spacingShares?.[i] ?? 0)) / 15) + (spacingBorders?.[i] ?? 0)),
      )
    : undefined
  if (colPx) {
    tableChildren.push(['colgroup', {}, ...colPx.map((w) => ['col', { style: `width:${w}px` }])])
  } else if (model.colWidthsPct) {
    tableChildren.push([
      'colgroup',
      {},
      ...model.colWidthsPct.map((w) => ['col', { style: `width:${w.toFixed(2)}%` }]),
    ])
  }
  tableChildren.push(['tbody', {}, ...bodyRows])
  const tableAttrs: Record<string, string> = { class: 'doc-table' }
  if (model.bidiVisual) tableAttrs.dir = 'rtl'
  const tableStyles: string[] = []
  const widthPx = colPx
    ? colPx.reduce((sum, w) => sum + w, 0) +
      (model.cellSpacingTwips
        ? Math.round(((colPx.length + 1) * 2 * model.cellSpacingTwips) / 15)
        : outerBorderPx(model.borders ?? null, modelEdgeBorders(model)))
    : null
  const widthInput = modelWidthInput(model, widthPx)
  const widthCss = tableWidthCss(widthInput, {
    kind: nested ? 'nested' : 'body',
    surface: 'static',
  })
  tableStyles.push(...widthCss.styles)
  tableStyles.push(...cellPadCss(model.cellMarTwips ?? null))
  // w:tblCellSpacing: the CSS gap is twice the per-cell-side value (see DocTable.renderHTML)
  if (model.cellSpacingTwips) {
    const gapPx = ((model.cellSpacingTwips * 2) / 15).toFixed(1)
    tableStyles.push(
      'border-collapse:separate',
      `border-spacing:${gapPx}px`,
      '--doc-bw-share:0',
      '--doc-bd-share:1',
    )
  }
  if (model.fill) tableStyles.push(`background-color:#${model.fill}`)
  // a borderless nested table must not inherit the host table's --doc-b-* lines
  tableStyles.push(
    ...tableBordersCss(
      (model.borders as TableBordersAttr | undefined) ?? (nested ? ({} as TableBordersAttr) : null),
    ),
  )
  tableStyles.push(
    ...tableRowEatCss(
      (model.borders as TableBordersAttr | undefined) ?? null,
      Boolean(model.cellSpacingTwips),
    ),
  )
  const nestedFloat = nested ? nestedFloatCss(model) : null
  if (nestedFloat) tableStyles.push(...nestedFloat)
  else tableStyles.push(...tablePositionCss(widthInput, widthCss))
  if (tableStyles.length > 0) tableAttrs.style = tableStyles.join(';')
  return ['table', tableAttrs, ...tableChildren]
}

/** Floating table inside a cell. Word keeps the w:tblpPr float but positions it
 *  relative to the cell: the table top sits w:tblpY below the cell content top
 *  (measured 13.08pt for tblpY=261 under vertAnchor=page), the cell's own
 *  paragraphs wrap beside it and the cell grows around it. The float is given
 *  up (inline flow) for tables too tall to float on one page, like top-level
 *  ones (DocTable minHeightTwips cap). */
const NESTED_FLOAT_CTX = { kind: 'nested', surface: 'static' } as const
const TEXTBOX_CTX = { kind: 'textbox', surface: 'static' } as const

export function nestedFloatCss(model: TableModel): string[] | null {
  const pos = model.floatPos
  const side = model.floatSide
  if (!pos || !side) return null
  const minHeightTwips = model.rows.reduce(
    (sum, _row, i) => sum + Math.max(model.rowHeightsTwips?.[i] ?? 0, 240),
    0,
  )
  if (minHeightTwips > 12960) return null
  const widthPx = (model.colWidthsTwips?.reduce((a, b) => a + b, 0) ?? 0) / 15
  return tableFloatCss(
    {
      anchor: tableFloatAnchor(pos, side, widthPx),
      side,
      widthPx,
      distance: tableFloatDistancePx(pos.distanceTwips),
      hasX: true,
      xPx: pos.xTwips / 15,
    },
    NESTED_FLOAT_CTX,
  ).styles
}

// ---- marks ----
