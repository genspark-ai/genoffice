import { readFileSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { createElement } from 'react'
import { renderToStaticMarkup } from 'react-dom/server'
import { describe, expect, it } from 'vitest'
import {
  addChart,
  addPicture,
  createBlankPptx,
  editChartElement,
  formatPicture,
  getChartElementData,
  openPptx,
  savePptx,
} from '@genoffice/pptx-engine'
import { buildRenderSlide, type PictureRenderNode } from '@genoffice/pptx-render'
import type { ActionCtx } from '../src/renderer/action-context'
import { ALIGN_ENTRIES, ROTATE_ENTRIES, arrangeRowKey } from '../src/renderer/commands/arrange-menu'
import {
  LinePreview,
  MENU_PREVIEWS,
  MENU_ROW_GLYPHS,
  MenuPreview,
  animOptionGlyph,
  effectOptionGlyph,
  transitionVariantGlyph,
  type MenuPreviewName,
} from '../src/renderer/components/menu-glyphs'
import { ChartTiles } from '../src/renderer/components/chart-tiles'
import { EFFECT_TILES, EffectPreview } from '../src/renderer/components/effect-previews'
import { QuickLayoutPreview } from '../src/renderer/components/quick-layout-preview'
import {
  AlignTextMenu,
  RIBBON_SHAPE_STYLES,
  TextDirectionMenu,
} from '../src/renderer/components/ribbon-shared'
import { ShapeStyleTiles, SmartArtTiles } from '../src/renderer/components/tile-galleries'
import { quickLayoutFamily, quickLayoutsFor } from '../src/renderer/chart-quick-layouts'
import {
  SHADOW_GAL_INNER,
  SHADOW_GAL_OUTER,
  SHADOW_GAL_PERSP,
  shapeEffectSections,
  textEffectSections,
} from '../src/renderer/effect-presets'
import { ShapeGalleryContent } from '../src/renderer/components/ShapeGalleryPopover'
import {
  CHART_CATEGORIES,
  CONVERT_SMARTART,
  SHAPE_GALLERY,
  SMARTART_GALLERY,
  TOOLBAR_SHAPE_GALLERY,
} from '../src/renderer/insert-presets'
import { t } from '../src/renderer/i18n/locale'
import {
  chartSchemeKey,
  currentThemeId,
  pictureStyleKey,
  readTextMarks,
  recolorKey,
} from '../src/renderer/menu-marks'
import {
  GRADIENT_DIR_ORDER,
  OUTLINE_DASH_ORDER,
  SLIDE_SIZE_ORDER,
  TEXTURE_ORDER,
} from '../src/renderer/menu-orders'
import { PICTURE_STYLES, RECOLOR_PRESETS } from '../src/renderer/picture-presets'
import { TEXT_DIRECTIONS } from '../src/renderer/text-direction'
import { BUILTIN_VARIANTS } from '../src/renderer/theme-variants'
import { THEME_PRESETS } from '../src/renderer/themes'
import {
  TRANSITION_KINDS,
  TRANSITION_VARIANT_LABEL,
  transitionVariantsOf,
} from '../src/renderer/transition-options'

const here = dirname(fileURLToPath(import.meta.url))
const read = (rel: string) => readFileSync(join(here, '..', 'src/renderer', rel), 'utf8')
const css = read('styles.css')
const office = read('ribbon-office.css')
const ribbon = read('components/Ribbon.tsx')
const home = read('components/RibbonHomeTab.tsx')

const inOrder = (all: readonly string[], want: string) => {
  const names = want.split(' ')
  expect(all.filter((x) => names.includes(x))).toEqual(names)
}

describe('the order of dropdown rows', () => {
  it('lists the slide sizes, dashes, gradients and textures in menu order', () => {
    expect(SLIDE_SIZE_ORDER).toEqual(['4:3', '16:9', 'A4', 'A3'])
    expect(OUTLINE_DASH_ORDER).toEqual(['solid', 'sysDot', 'dash', 'dashDot'])
    expect(GRADIENT_DIR_ORDER).toEqual(['diag', 'down', 'right', 'radial'])
    inOrder(TEXTURE_ORDER, 'canvas denim granite parchment cork')
    expect(new Set(TEXTURE_ORDER).size).toBe(8)
  })

  it('reorders the toolbar shape galleries without gaining or losing a shape', () => {
    const prsts = (g: typeof SHAPE_GALLERY) => g.flatMap((x) => x.shapes.map((s) => s.prst))
    const toolbar = prsts(TOOLBAR_SHAPE_GALLERY)
    expect([...toolbar].sort()).toEqual([...prsts(SHAPE_GALLERY)].sort())
    inOrder(
      toolbar,
      'rect ellipse octagon teardrop plus plaque can cube bevel line lineCurved rightArrow ' +
        'homePlate chevron wedgeRectCallout flowChartConnector flowChartPunchedTape flowChartMerge ' +
        'flowChartDelay flowChartDisplay irregularSeal1 star4 star32 ribbon2 ribbon wave ' +
        'actionButtonBackPrevious actionButtonBlank',
    )
  })

  it('gives Crop to Shape the toolbar look and leaves its own order', () => {
    const html = (props: object) =>
      renderToStaticMarkup(createElement(ShapeGalleryContent, { onPick: () => {}, ...props }))
    const order = (s: string) => [...s.matchAll(/data-prst="(\w+)"/g)].map((m) => m[1])
    const crop = html({ ribbon: true, sharedOrder: true })
    expect(crop).toContain('rb-shape-gallery-filled')
    expect(order(crop)).toEqual(order(html({})))
    expect(order(html({ ribbon: true }))).not.toEqual(order(crop))
  })

  it('parts Align and Rotate into their blocks', () => {
    const keys = (rows: typeof ALIGN_ENTRIES) =>
      rows.map((r) => (r ? arrangeRowKey(r) : '|')).join(' ')
    expect(keys(ALIGN_ENTRIES)).toBe(
      'left center-h right | top center-v bottom | distribute-h distribute-v | ' +
        'align-to-slide align-selected-objects',
    )
    expect(keys(ROTATE_ENTRIES)).toBe(
      'rotate-right rotate-left flip-vertical flip-horizontal | size',
    )
  })

  it('opens Shape Outline with No Outline', () => {
    const menu = ribbon.slice(
      ribbon.indexOf('const shapeOutlineControl'),
      ribbon.indexOf('const shapeSelected ='),
    )
    const at = [
      "t('paneFormatNoOutline')",
      "t('paneFormatOutlineColor')",
      'widthPt={pt}',
      'dash={dash}',
    ].map((m) => menu.indexOf(m))
    expect(at.every((i) => i > 0)).toBe(true)
    expect([...at].sort((a, b) => a - b)).toEqual(at)
  })
})

describe('glyphs and previews of the rows', () => {
  it('draws every row glyph on the 16 or 32 grid, none twice within a menu', () => {
    const svg = Object.entries(MENU_ROW_GLYPHS).map(([name, glyph]) => {
      const html = renderToStaticMarkup(createElement('g', null, glyph.body(), glyph.badge?.()))
      expect([16, 32], name).toContain(glyph.box)
      expect(html, name).toMatch(/<(path|rect|circle)/)
      expect(html, name).not.toMatch(/#[0-9a-f]{3,6}\b|NaN|undefined/i)
      return html
    })
    expect(new Set(svg).size).toBe(svg.length)
  })

  it('has a glyph for every transition option', () => {
    for (const kind of TRANSITION_KINDS)
      for (const variant of transitionVariantsOf(kind)) {
        expect(TRANSITION_VARIANT_LABEL[variant]).toBeTruthy()
        expect(effectOptionGlyph(variant), variant).toBeTruthy()
        expect(transitionVariantGlyph(variant)).toBe(effectOptionGlyph(variant))
      }
    // "from" a side travels away from it
    expect(effectOptionGlyph('fromLeft')).toBe(effectOptionGlyph('right'))
    const side = (label: string) => animOptionGlyph({ id: 'left', label })
    expect(side('ribbonFromLeft')).toBe(effectOptionGlyph('right'))
    expect(side('ribbonToLeft')).toBe(effectOptionGlyph('left'))
    expect(animOptionGlyph({ id: '150' })).toBeUndefined()
  })

  it('frames a 44 x 32 preview for text direction, text alignment and columns', () => {
    const names = Object.keys(MENU_PREVIEWS) as MenuPreviewName[]
    expect(names).toEqual([
      ...TEXT_DIRECTIONS,
      ...['top', 'middle', 'bottom', 'columns1', 'columns2', 'columns3'],
    ])
    const drawn = names.map((name) => renderToStaticMarkup(createElement(MenuPreview, { name })))
    for (const html of drawn) {
      expect(html).toContain('width="44" height="32"')
      expect(html).toContain('aria-hidden="true"')
      expect(html).toContain('wd-f-paper')
      expect(html).not.toContain('<text')
    }
    expect(new Set(drawn).size).toBe(names.length)
    expect(css).toMatch(/\.rb-preview-row \{[^}]*min-height: 54px;/s)
    expect(css).toMatch(/\.rb-preview-small \{[^}]*min-height: 38px;/s)
    // a plain row is 24px: an 18px line between 3px paddings
    expect(css).toMatch(/\.rb-menu button \{[^}]*line-height: 18px;\s*padding: 3px 12px 3px 9px;/s)
    // three bulleted lines each
    for (const name of ['top', 'middle', 'bottom'] as const)
      expect(
        renderToStaticMarkup(createElement(MenuPreview, { name })).match(/wd-f-blue-mark/g),
      ).toHaveLength(3)
  })

  it('leads Text Direction and Align Text with the previews and marks the current row', () => {
    const direction = renderToStaticMarkup(
      createElement(TextDirectionMenu, { vert: 'vert', onPick: () => {} }),
    )
    expect(direction.match(/rb-menu-preview/g)).toHaveLength(4)
    expect(direction).toMatch(/aria-checked="true" class="rb-preview-row active"/)
    expect(direction.match(/ active"/g)).toHaveLength(1)
    const align = renderToStaticMarkup(
      createElement(AlignTextMenu, { anchor: null, onPick: () => {} }),
    )
    expect(align.match(/rb-menu-preview/g)).toHaveLength(3)
    expect(align).not.toContain(' active"')
    // the options row has a small glyph
    for (const html of [direction, align])
      expect(html.slice(html.indexOf('rb-menu-sep')).match(/rb-menu-glyph/g)).toHaveLength(1)
  })

  it('draws an outline at its weight and dash', () => {
    const line = (props: object) => renderToStaticMarkup(createElement(LinePreview, props))
    expect(line({ widthPt: 3 })).toContain('stroke-width="4"')
    expect(line({ dash: 'dashDot' })).toContain('stroke-dasharray="8 6 2 6"')
    expect(line({})).not.toContain('dasharray')
  })
})

describe('the current row', () => {
  it('is grey under either class name, at the weight of the others', () => {
    expect(css).toMatch(
      /\.rb-menu button:is\(\.active, \.on\) \{\s*background: var\(--active-bg\);\s*\}/,
    )
    expect(css).toMatch(/\.rb-menu button \{[^}]*font-weight: 400;/s)
    expect(css).toMatch(/\.rb-menu-glyph \{[^}]*width: 16px;/s)
    expect(home).toContain("textMarks?.lineSpacingPct === pct ? 'active' : ''")
    expect(home).toContain("textMarks?.columns === Number(count) ? ' active' : ''")
  })

  const text = (id: string, lineSpacingPct: number, count = 1, lineExactPt?: number) => ({
    sourceId: id,
    type: 'text',
    text: {
      lines: [{ para: { lineSpacingPct, ...(lineExactPt ? { lineExactPt } : {}) } }, {}],
      ...(count > 1 ? { columns: { count, gapEmu: 0 } } : {}),
    },
  })
  const nodes = [text('a', 150, 2), text('b', 150), text('c', 100), text('d', 100, 1, 20)]
  const ctx = (selectedIds: string[], editing: { sourceId: string } | null = null) =>
    ({
      selectedIds,
      editing,
      findNodeCtx: (id: string) => {
        const node = nodes.find((n) => n.sourceId === id)
        return node && { node }
      },
    }) as unknown as ActionCtx

  it('reads line spacing and columns where the selected text agrees', () => {
    expect(readTextMarks(ctx(['a']))).toEqual({ lineSpacingPct: 150, columns: 2 })
    expect(readTextMarks(ctx(['a', 'b']))).toEqual({ lineSpacingPct: 150, columns: null })
    expect(readTextMarks(ctx(['b', 'c']))).toEqual({ lineSpacingPct: null, columns: 1 })
    // an exact spacing is none of the listed ones, and an open edit may hold a newer one
    expect(readTextMarks(ctx(['d'])).lineSpacingPct).toBeNull()
    expect(readTextMarks(ctx([], { sourceId: 'a' }))).toEqual({ lineSpacingPct: null, columns: 2 })
    expect(readTextMarks(ctx([]))).toEqual({ lineSpacingPct: null, columns: null })
  })

  it('finds the theme by its colours, on any of its variants', () => {
    for (const tp of THEME_PRESETS)
      for (const v of BUILTIN_VARIANTS.get(tp.name)!) expect(currentThemeId(v)).toBe(tp.id)
    expect(currentThemeId({ name: 'Office', colors: { dk1: '123456' } })).toBeNull()
    expect(currentThemeId(null)).toBeNull()
  })

  it('finds the colour scheme of a chart', () => {
    const accents = ['#4472C4', '#ED7D31', '#A5A5A5']
    const schemes = [
      { key: 'default', colors: [] },
      { key: 'colorful', colors: accents },
      { key: 'mono-accent1', colors: ['#335593', '#4472C4'] },
    ]
    const key = (seriesColors: Array<string | undefined>, points?: string[]) =>
      chartSchemeKey({ seriesColors, pointColors: [points], sizeRows: [] }, schemes)
    expect(key([undefined, undefined])).toBe('default')
    expect(key(accents)).toBe('default')
    expect(key(['#335593', '#4472C4', '#335593'])).toBe('mono-accent1')
    expect(key(['#335593', undefined])).toBeNull()
    // slices with colours of their own win over the series colour
    expect(key(['#4472C4'], ['#335593', '#4472C4'])).toBe('mono-accent1')
    expect(key(['#4472C4'], ['#123456', '#4472C4'])).toBeNull()
    expect(chartSchemeKey(null, schemes)).toBeNull()
  })

  it('finds the scheme a real column or pie chart was given', async () => {
    const accents = ['#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5', '#70AD47']
    const schemes = [
      { key: 'default', colors: [] },
      { key: 'colorful', colors: accents },
      { key: 'colorful2', colors: [...accents.slice(3), ...accents.slice(0, 3)] },
      { key: 'mono', colors: ['#B25F25', '#ED7D31', '#F19D64'] },
    ]
    for (const kind of ['bar', 'pie'] as const) {
      let opened = await openPptx(await createBlankPptx())
      addChart(opened, 0, {
        kind,
        categories: ['a', 'b', 'c'],
        series: [{ name: 's', values: [3, 2, 1] }],
        offset: { x: 0, y: 0, cx: 4000000, cy: 3000000 },
      })
      const chartId = () => opened.deck.slides[0]!.elements.find((e) => e.type === 'chart')!.id
      for (const { key, colors } of schemes.slice(2)) {
        expect(editChartElement(opened, 0, chartId(), { colorScheme: colors })).toBe(true)
        // the edit is in the file; the slide has it once it is read again
        opened = await openPptx(await savePptx(opened))
        const now = getChartElementData(opened.deck.slides[0]!, chartId(), opened)
        expect(chartSchemeKey(now, schemes), `${kind} ${key}`).toBe(key)
      }
    }
  })

  const PNG = new Uint8Array(
    Buffer.from(
      'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
      'base64',
    ),
  )
  const pictureWith = async (
    patch: Parameters<typeof formatPicture>[3] | null,
  ): Promise<{ node: PictureRenderNode; scale: number }> => {
    const opened = await openPptx(await createBlankPptx())
    const slide = opened.deck.slides[0]!
    const added = addPicture(opened, slide, {
      bytes: PNG,
      ext: 'png',
      offset: { x: 0, y: 0, cx: 1828800, cy: 1371600 },
    })!
    const edited = patch ? (formatPicture(opened, 0, added.id, patch)?.slide ?? slide) : slide
    const drawn = buildRenderSlide(edited, opened.deck.size, { fitWidthPx: 960 })
    const node = drawn.nodes.find((n) => n.type === 'picture') as PictureRenderNode
    return { node, scale: drawn.scale }
  }

  it('recognises each picture style once it is applied, and none on a plain picture', async () => {
    for (const { key, style } of PICTURE_STYLES) {
      const { node, scale } = await pictureWith({ style })
      expect(pictureStyleKey(node, scale), key).toBe(key)
    }
    const plain = await pictureWith(null)
    expect(pictureStyleKey(plain.node, plain.scale)).toBeNull()
  })

  it('recognises each recolor once it is applied', async () => {
    const accent = () => '4472C4'
    for (const { key, recolor } of RECOLOR_PRESETS) {
      const { node } = await pictureWith({ recolor })
      expect(recolorKey(node, accent), key).toBe(key)
    }
    // the blank deck's own accents, through the two-tone the engine writes
    const blank = await openPptx(await createBlankPptx())
    const xml = blank.archive.readText('ppt/theme/theme1.xml')!
    const slot = (n: number, kind: 'dark' | 'light') => {
      const name = n ? `accent${n}` : kind === 'dark' ? 'dk2' : 'lt2'
      return new RegExp(`<a:${name}>.*?(?:val|lastClr)="([0-9A-F]{6})"`, 's').exec(xml)?.[1]
    }
    for (const kind of ['dark', 'light'] as const)
      for (const n of [0, 1, 2, 3, 4, 5, 6] as const) {
        const { node } = await pictureWith({ recolor: { kind, accent: n } })
        expect(recolorKey(node, slot), `${kind}${n}`).toBe(`${kind}${n}`)
      }
    const theme = (n: number) => (n === 1 ? '4472C4' : n === 2 ? 'ED7D31' : undefined)
    expect(recolorKey({ duotone: ['#000000', '#123456'] }, theme)).toBeNull()
  })
})

describe('the galleries of tiles', () => {
  const unescape = (x: string) =>
    x
      .replace(/&#x27;/g, "'")
      .replace(/&quot;/g, '"')
      .replace(/&amp;/g, '&')
  /** the tiles of a rendered gallery: name, and the picture before it */
  const tilesOf = (html: string) =>
    [...html.matchAll(/<button[^>]*?>.*?<\/button>/gs)].map(([tile]) => {
      const name = unescape(/class="rb-tile-name">([^<]*)</.exec(tile)![1]!)
      expect(unescape(/aria-label="([^"]*)"/.exec(tile)![1]!)).toBe(name)
      expect(unescape(/data-tip="([^"]*)"/.exec(tile)![1]!)).toBe(name)
      const art =
        /class="rb-tile-art" aria-hidden="true">(.*)<\/span><span class="rb-tile-name"/s.exec(
          tile,
        )![1]!
      expect(art, name).toMatch(/<(path|rect|circle|polygon|polyline)|rb-style-sample/)
      expect(art, name).not.toMatch(/NaN|undefined|<text/)
      return { name, art, tag: /<button[^>]*>/.exec(tile)![0] }
    })
  const names = (html: string) => tilesOf(html).map((x) => x.name)

  it('lists every chart kind once, in the order of its categories', () => {
    const html = renderToStaticMarkup(createElement(ChartTiles, { onPick: () => {} }))
    expect(names(html)).toEqual(
      CHART_CATEGORIES.flatMap((c) =>
        c.groups.flatMap((g) => g.kinds.map(([, label]) => t(label))),
      ),
    )
    expect(html.match(/rb-menu-cat/g)).toHaveLength(CHART_CATEGORIES.length)
    expect(html.match(/rb-menu-subhead/g)).toHaveLength(
      CHART_CATEGORIES.flatMap((c) => c.groups).length,
    )
  })

  it('lists the diagrams to insert and to convert to', () => {
    const insert = renderToStaticMarkup(
      createElement(SmartArtTiles<(typeof SMARTART_GALLERY)[number]>, {
        items: SMARTART_GALLERY,
        label: (d) => d.label,
        tileProps: () => ({}),
      }),
    )
    expect(names(insert)).toEqual(SMARTART_GALLERY.map((d) => d.label))
    const convert = renderToStaticMarkup(
      createElement(SmartArtTiles<(typeof CONVERT_SMARTART)[number]>, {
        items: CONVERT_SMARTART,
        label: (d) => t(d.key),
        tileProps: (d) => ({ 'data-layout': d.layout }),
      }),
    )
    expect(names(convert)).toEqual(CONVERT_SMARTART.map((d) => t(d.key)))
    expect([...convert.matchAll(/data-layout="(\w+)"/g)].map((m) => m[1])).toEqual(
      CONVERT_SMARTART.map((d) => d.layout),
    )
  })

  it('draws the shape styles in their own colours and marks the current one', () => {
    const now = RIBBON_SHAPE_STYLES[9]!
    const html = renderToStaticMarkup(
      createElement(ShapeStyleTiles, {
        styles: RIBBON_SHAPE_STYLES,
        isActive: (s) => s === now,
        onPick: () => {},
      }),
    )
    const tiles = tilesOf(html)
    expect(tiles).toHaveLength(32)
    tiles.forEach(({ art, tag }, i) => {
      const s = RIBBON_SHAPE_STYLES[i]!
      expect(art).toContain(`background:${s.fill};border-color:${s.stroke}`)
      expect(art).toContain(`border-style:${s.dash ? 'dashed' : 'solid'}`)
      expect(tag.includes(' active')).toBe(i === 9)
      // the hook the end-to-end tests pick a style by
      expect(tag).toContain('ctx-style-cell')
    })
  })

  it('draws each preset, bevel and shadow from what it writes, no two alike', () => {
    const accents = ['4472C4']
    const seen = Object.keys(EFFECT_TILES)
    expect(seen).toEqual(['preset', 'bevel', 'shadow'])
    for (const section of [...shapeEffectSections(accents), ...textEffectSections(accents)]) {
      const tile = EFFECT_TILES[section.id]
      if (!tile) continue
      const items = section.groups.flatMap((g) => g.items)
      const drawn = items.map(({ effects, key }) => {
        const html = renderToStaticMarkup(createElement(EffectPreview, { effects, ...tile }))
        expect(html, key).not.toMatch(/NaN|undefined|Infinity/)
        expect(html, key).toContain(`width="${tile.side}" height="${tile.side}"`)
        expect(html.includes('<filter'), key).toBe(!!effects.shadow)
        return html
      })
      expect(new Set(drawn).size, section.id).toBe(items.length)
    }
    const shadows = shapeEffectSections(accents).find((s) => s.id === 'shadow')!
    expect(shadows.groups.flatMap((g) => g.items.map((i) => i.key))).toEqual([
      'shadow-none',
      ...[...SHADOW_GAL_OUTER, ...SHADOW_GAL_INNER, ...SHADOW_GAL_PERSP].map((k) => `shadow-${k}`),
    ])
  })

  it('draws every quick layout of every chart family, each its own way', () => {
    const kinds = [
      ['bar', 'bar'],
      ['bar', 'barH'],
      ['line', 'lineNoMarkers'],
      ['pie', 'pie'],
      ['doughnut', 'doughnut'],
      ['area', 'area'],
      ['scatter', 'scatterMarkers'],
      ['line', 'stockHLC'],
      ['comboBarLine', 'comboBarLinePrimary'],
      ['bar3D', 'bar3D'],
    ] as const
    // a radar chart is offered none, so it has no picture to draw
    expect(quickLayoutsFor({ kind: 'radar', presetKind: 'radar' })).toEqual([])
    for (const [kind, presetKind] of kinds) {
      const info = { kind, presetKind }
      const layouts = quickLayoutsFor(info)
      expect(layouts.length, presetKind).toBeGreaterThan(0)
      const drawn = layouts.map((layout) => {
        const html = renderToStaticMarkup(
          createElement(QuickLayoutPreview, { layout, family: quickLayoutFamily(info) }),
        )
        expect(html, `${presetKind} ${layout.n}`).not.toMatch(
          /NaN|undefined|="-?Infinity|(width|height)="-/,
        )
        return html
      })
      expect(new Set(drawn).size, presetKind).toBe(layouts.length)
    }
  })

  it('has the tiles at their sizes', () => {
    const size = (name: string, w: number, h: number) =>
      expect(office).toMatch(new RegExp(`\\.${name} \\{\\s*--tile-w: ${w}px;\\s*--tile-h: ${h}px;`))
    size('rb-tiles', 52, 52)
    size('rb-tiles-chart', 108, 108)
    size('rb-tiles-smartart', 94, 68)
    size('rb-tiles-style', 60, 60)
    size('rb-tiles-shadow', 68, 68)
    size('rb-tiles-gradient', 48, 48)
    expect(office).toMatch(/\.rb-big\.rb-big \{[^}]*width: 76px;[^}]*height: 90px;/s)
    expect(office).toMatch(/\.rb-big\.rb-big\.active \{\s*background: var\(--active-bg\);/)
    expect(css).toMatch(/\.rb-menu button\.rb-choice-row \{\s*min-height: 29px;/)
    expect(css).toMatch(/\.rb-table-cell \{[^}]*width: 22px;\s*height: 22px;/s)
    // weights, dashes, slide sizes, orientations and margins keep their current mark
    expect(ribbon.match(/`rb-choice-row\$\{[^`]*' active' : ''\}`/g)).toHaveLength(7)
    expect(ribbon).toMatch(/`rb-layout-row\$\{quickLayoutActive\([^`]*' active' : ''\}`/)
  })
})
