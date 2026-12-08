import { describe, it, expect } from 'vitest'
import { readFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { dirname, join } from 'node:path'
import { openPptx } from '@genoffice/pptx-engine'
import { buildRenderSlide, extrusionShadowCaster, type ShapeRenderNode } from '../src/index'
import type { TextElement } from '@genoffice/pptx-engine'

const here = dirname(fileURLToPath(import.meta.url))
const enginePptx = (name: string) =>
  readFileSync(join(here, '..', '..', 'pptx-engine', 'tests', 'fixtures', name))

describe('buildRenderSlide (end-to-end on real fixture)', () => {
  it('builds a RenderSlide with correct viewport + positioned nodes', async () => {
    const { deck } = await openPptx(enginePptx('01_standard_business.pptx'))
    const slide = deck.slides[0]!
    const rs = buildRenderSlide(slide, deck.size, { fitWidthPx: 1280 })

    // 16:9 viewport
    expect(rs.widthPx).toBe(1280)
    expect(rs.heightPx).toBeCloseTo(720, 0)
    expect(rs.nodes.length).toBeGreaterThan(0)

    // Placeholder title/body geometry has been backfilled → render boxes are non-zero and inside the canvas
    const textNodes = rs.nodes.filter((n) => n.type === 'text' || n.type === 'shape')
    expect(textNodes.length).toBeGreaterThan(0)
    for (const n of textNodes) {
      expect(n.box.w).toBeGreaterThan(0)
      expect(n.box.h).toBeGreaterThan(0)
      expect(n.box.x).toBeGreaterThanOrEqual(0)
      expect(n.box.x).toBeLessThan(rs.widthPx)
    }
  })

  it('lays out text for title placeholder into lines with glyph runs', async () => {
    const { deck } = await openPptx(enginePptx('01_standard_business.pptx'))
    const rs = buildRenderSlide(deck.slides[0]!, deck.size, { fitWidthPx: 1280 })
    const withText = rs.nodes.find(
      (n) => (n.type === 'text' || n.type === 'shape') && (n as any).text?.lines.length,
    ) as any
    expect(withText).toBeTruthy()
    expect(withText.text.lines.length).toBeGreaterThan(0)
    const allRunText = withText.text.lines
      .flatMap((l: any) => l.runs)
      .map((r: any) => r.text)
      .join('')
    expect(allRunText.trim().length).toBeGreaterThan(0)
    // Every run has a positive font size and baseline
    for (const ln of withText.text.lines) {
      for (const r of ln.runs) {
        expect(r.fontSizePx).toBeGreaterThan(0)
        expect(r.baselineY).toBeGreaterThan(0)
      }
    }
  })

  it('renders CJK/emoji deck without throwing and keeps text', async () => {
    const { deck } = await openPptx(enginePptx('05_unicode_cjk_emoji.pptx'))
    let sawText = false
    for (const slide of deck.slides) {
      const rs = buildRenderSlide(slide, deck.size, { fitWidthPx: 960 })
      for (const n of rs.nodes) {
        if ((n.type === 'text' || n.type === 'shape') && (n as any).text) {
          const t = (n as any).text.lines
            .flatMap((l: any) => l.runs)
            .map((r: any) => r.text)
            .join('')
          // eslint-disable-next-line no-control-regex -- ASCII range check is intentional
          if (/[^\x00-\x7F]/.test(t)) sawText = true
        }
      }
    }
    expect(sawText).toBe(true)
  })

  it('roundRect cornerRadiusPx follows avLst adj (50000 → pill = half min edge)', async () => {
    const { deck } = await openPptx(enginePptx('01_standard_business.pptx'))
    const slide = deck.slides[0]!
    // Build a roundRect element (mutating the model directly to avoid depending on fixture content)
    const el: any = {
      id: 'sp_test',
      type: 'shape',
      anchor: { spIndex: -1, originalXml: '', range: [0, 0] },
      transform: {
        offset: { x: 0, y: 0, cx: 914400, cy: 457200 },
        rot: 0,
        flipH: false,
        flipV: false,
      },
      presetGeometry: 'roundRect',
      adjust: { adj: 50000 },
      fill: { type: 'solid', color: '#00FF00' },
    }
    const rs = buildRenderSlide({ ...slide, elements: [el], decorations: [] }, deck.size, {
      fitWidthPx: 1280,
    })
    const n = rs.nodes[0] as any
    expect(n.cornerRadiusPx).toBeCloseTo(n.box.h / 2, 1) // short side is the height → half height = pill
    // Without avLst, the default 16.667% applies
    const el2 = { ...el, adjust: undefined }
    const rs2 = buildRenderSlide({ ...slide, elements: [el2], decorations: [] }, deck.size, {
      fitWidthPx: 1280,
    })
    const n2 = rs2.nodes[0] as any
    expect(n2.cornerRadiusPx).toBeCloseTo(Math.min(n2.box.w, n2.box.h) * 0.16667, 1)
  })

  it('resolves shadow to px offsets (dir 270° → straight up)', async () => {
    const { deck } = await openPptx(enginePptx('01_standard_business.pptx'))
    const slide = deck.slides[0]!
    const el: any = {
      id: 'sp_shdw',
      type: 'shape',
      anchor: { spIndex: -1, originalXml: '', range: [0, 0] },
      transform: {
        offset: { x: 0, y: 0, cx: 914400, cy: 914400 },
        rot: 0,
        flipH: false,
        flipV: false,
      },
      presetGeometry: 'rect',
      fill: { type: 'solid', color: '#FFFFFF' },
      shadow: { color: '#00000033', blurRad: 63500, dist: 25400, dirDeg: 270 },
    }
    const rs = buildRenderSlide({ ...slide, elements: [el], decorations: [] }, deck.size, {
      fitWidthPx: 1280,
    })
    const n = rs.nodes[0] as any
    expect(n.shadow.color).toBe('#00000033')
    expect(n.shadow.blurPx).toBeGreaterThan(0)
    expect(n.shadow.offsetX).toBeCloseTo(0, 5)
    expect(n.shadow.offsetY).toBeLessThan(0) // 270° = upward
  })

  it('passes picture srcRect through to render node', async () => {
    const { deck } = await openPptx(enginePptx('01_standard_business.pptx'))
    const slide = deck.slides[0]!
    const el: any = {
      id: 'pic_crop',
      type: 'picture',
      anchor: { spIndex: -1, originalXml: '', range: [0, 0] },
      transform: {
        offset: { x: 0, y: 0, cx: 914400, cy: 914400 },
        rot: 0,
        flipH: false,
        flipV: false,
      },
      mediaRef: '',
      srcRect: { l: 0.1, t: 0.2, r: 0.3, b: 0 },
    }
    const rs = buildRenderSlide({ ...slide, elements: [el], decorations: [] }, deck.size, {
      fitWidthPx: 1280,
    })
    expect((rs.nodes[0] as any).srcRect).toEqual({ l: 0.1, t: 0.2, r: 0.3, b: 0 })
  })

  it('picture presetGeometry -> clip three channels (ellipse/roundRect/polygon/unknown fallback)', async () => {
    const { deck } = await openPptx(enginePptx('01_standard_business.pptx'))
    const slide = deck.slides[0]!
    const mk = (presetGeometry?: string, adjust?: Record<string, number>): any => ({
      id: 'pic_geom',
      type: 'picture',
      anchor: { spIndex: -1, originalXml: '', range: [0, 0] },
      transform: {
        offset: { x: 0, y: 0, cx: 914400, cy: 914400 },
        rot: 0,
        flipH: false,
        flipV: false,
      },
      mediaRef: '',
      ...(presetGeometry ? { presetGeometry } : {}),
      ...(adjust ? { adjust } : {}),
    })
    const build = (el: any) =>
      buildRenderSlide({ ...slide, elements: [el], decorations: [] }, deck.size, {
        fitWidthPx: 1280,
      }).nodes[0] as any

    const ellipse = build(mk('ellipse'))
    expect(ellipse.clip?.pathData).toMatch(/^M 0 .+ A .+ Z$/)

    const round = build(mk('roundRect', { adj: 50000 }))
    expect(round.clip?.cornerRadiusPx).toBeCloseTo(build(mk('ellipse')).box.w / 2, 1)

    const hex = build(mk('hexagon'))
    expect(hex.clip?.polygonPoints?.length).toBeGreaterThanOrEqual(12)

    expect(build(mk()).clip).toBeUndefined()
    expect(build(mk('rect')).clip).toBeUndefined()
    expect(build(mk('unknownPreset9')).clip).toBeUndefined()
  })

  it('picture custGeom -> clip pathData scaled to the box; scene3d 180° camera -> container flips', async () => {
    const { deck } = await openPptx(enginePptx('01_standard_business.pptx'))
    const slide = deck.slides[0]!
    const mk = (extra: Record<string, any>): any => ({
      id: 'pic_cg',
      type: 'picture',
      anchor: { spIndex: -1, originalXml: '', range: [0, 0] },
      transform: {
        offset: { x: 0, y: 0, cx: 914400, cy: 914400 },
        rot: 0,
        flipH: false,
        flipV: false,
      },
      mediaRef: '',
      ...extra,
    })
    const build = (el: any) =>
      buildRenderSlide({ ...slide, elements: [el], decorations: [] }, deck.size, {
        fitWidthPx: 1280,
      }).nodes[0] as any

    const cg = build(mk({ customGeometry: { path: 'M 0 1 L 0.5 0 L 1 1 Z' } }))
    const px = (n: number, dim: number) => Math.round(n * dim * 100) / 100
    expect(cg.clip?.pathData).toBe(
      `M 0 ${px(1, cg.box.h)} L ${px(0.5, cg.box.w)} 0 L ${px(1, cg.box.w)} ${px(1, cg.box.h)} Z`,
    )

    const mirrorH = build(
      mk({
        scene3d: {
          cameraPreset: 'orthographicFront',
          cameraRot: { lat: 0, lon: 10800000, rev: 0 },
        },
      }),
    )
    expect(mirrorH.box.flipH).toBe(true)
    expect(mirrorH.box.flipV).toBe(false)

    const mirrorBoth = build(
      mk({
        scene3d: {
          cameraPreset: 'orthographicFront',
          cameraRot: { lat: 10800000, lon: 10800000, rev: 0 },
        },
      }),
    )
    expect(mirrorBoth.box.flipH).toBe(true)
    expect(mirrorBoth.box.flipV).toBe(true)

    // perspective camera / non-flat angle: leave the picture untouched (no fake mirror)
    const persp = build(
      mk({
        scene3d: { cameraPreset: 'perspectiveFront', cameraRot: { lat: 0, lon: 10800000, rev: 0 } },
      }),
    )
    expect(persp.box.flipH).toBe(false)
    const tilted = build(
      mk({
        scene3d: { cameraPreset: 'orthographicFront', cameraRot: { lat: 0, lon: 5400000, rev: 0 } },
      }),
    )
    expect(tilted.box.flipH).toBe(false)
  })

  it('slidenum field displays opts.slideNo without mutating the model', async () => {
    const { deck } = await openPptx(enginePptx('01_standard_business.pptx'))
    const slide = deck.slides[0]!
    const el: any = {
      id: 'sp_fld',
      type: 'text',
      anchor: { spIndex: -1, originalXml: '', range: [0, 0] },
      transform: {
        offset: { x: 0, y: 0, cx: 914400, cy: 914400 },
        rot: 0,
        flipH: false,
        flipV: false,
      },
      text: {
        paragraphs: [
          {
            runs: [
              { text: 'Pg', fontSize: 12 },
              { text: '3', fontSize: 12, field: 'slidenum' },
            ],
          },
        ],
        insets: { l: 0, t: 0, r: 0, b: 0 },
      },
    }
    const custom = { ...slide, elements: [el], decorations: [] }
    const glyphText = (rs: any) =>
      rs.nodes[0].text.lines
        .flatMap((l: any) => l.runs)
        .map((r: any) => r.text)
        .join('')

    const withNo = buildRenderSlide(custom, deck.size, { fitWidthPx: 1280, slideNo: 5 })
    expect(glyphText(withNo)).toBe('Pg5')
    // model run text was not touched
    expect(el.text.paragraphs[0].runs[1].text).toBe('3')

    const withoutNo = buildRenderSlide(custom, deck.size, { fitWidthPx: 1280 })
    expect(glyphText(withoutNo)).toBe('Pg3')
  })

  it('a date field shows opts.now in its format, and its cached text without it', async () => {
    const { deck } = await openPptx(enginePptx('01_standard_business.pptx'))
    const run = (field: string, lang?: string) => ({ text: 'old', fontSize: 12, field, lang })
    const el: any = {
      id: 'sp_date',
      type: 'text',
      anchor: { spIndex: -1, originalXml: '', range: [0, 0] },
      transform: {
        offset: { x: 0, y: 0, cx: 9144000, cy: 914400 },
        rot: 0,
        flipH: false,
        flipV: false,
      },
      text: {
        paragraphs: [
          { runs: [run('datetime1')] },
          { runs: [run('datetime4', 'en-US')] },
          { runs: [run('datetimeFigureOut')] },
          { runs: [{ text: 'old', fontSize: 12 }] },
        ],
        insets: { l: 0, t: 0, r: 0, b: 0 },
      },
    }
    const custom = { ...deck.slides[0]!, elements: [el], decorations: [] }
    const lines = (rs: any) =>
      rs.nodes[0].text.lines.map((l: any) => l.runs.map((r: any) => r.text).join(''))
    const now = new Date(2026, 10, 29, 15, 4, 5)
    expect(lines(buildRenderSlide(custom, deck.size, { fitWidthPx: 1280, now }))).toEqual([
      '11/29/2026',
      'November 29, 2026',
      '11/29/2026',
      'old',
    ])
    expect(el.text.paragraphs[0].runs[0].text).toBe('old')
    expect(lines(buildRenderSlide(custom, deck.size, { fitWidthPx: 1280 }))).toEqual([
      'old',
      'old',
      'old',
      'old',
    ])
  })

  it('a bevelled translucentPowder shape is see-through on the face inside its bands', async () => {
    const { deck } = await openPptx(enginePptx('01_standard_business.pptx'))
    const slide = deck.slides[0]!
    const el: any = {
      id: 'sp_bev',
      type: 'text',
      anchor: { spIndex: -1, originalXml: '', range: [0, 0] },
      transform: {
        offset: { x: 0, y: 0, cx: 1800000, cy: 650000 },
        rot: 0,
        flipH: false,
        flipV: false,
      },
      fill: { type: 'solid', color: '#A5A5A5' },
      scene3d: {
        cameraPreset: 'orthographicFront',
        lightRig: 'contrasting',
        lightDir: 't',
        material: 'translucentPowder',
        bevelTop: { wEmu: 127000, hEmu: 25400, preset: 'circle' },
      },
      text: { paragraphs: [], insets: { l: 0, t: 0, r: 0, b: 0 } },
    }
    const node = buildRenderSlide({ ...slide, elements: [el], decorations: [] }, deck.size, {
      fitWidthPx: 1280,
    }).nodes[0] as any
    // the lit 165 under the rig's highlight, hiding 0.69 of what is behind it
    const faces = node.extrusion.faces
    expect(faces[faces.length - 1].color.toLowerCase()).toBe('#abababb1')
    expect(faces.length).toBeGreaterThan(4)
  })

  it('a straight-on shape with no bevel takes its material on the fill', async () => {
    const { deck } = await openPptx(enginePptx('01_standard_business.pptx'))
    const slide = deck.slides[0]!
    const fillOf = (material?: string, color = '#4472C4') => {
      const el: any = {
        id: 'sp_flat',
        type: 'text',
        anchor: { spIndex: -1, originalXml: '', range: [0, 0] },
        transform: {
          offset: { x: 0, y: 0, cx: 1800000, cy: 650000 },
          rot: 0,
          flipH: false,
          flipV: false,
        },
        fill: { type: 'solid', color },
        scene3d: {
          cameraPreset: 'orthographicFront',
          lightRig: 'threePt',
          lightDir: 't',
          material,
        },
        text: { paragraphs: [], insets: { l: 0, t: 0, r: 0, b: 0 } },
      }
      const node = buildRenderSlide({ ...slide, elements: [el], decorations: [] }, deck.size, {
        fitWidthPx: 1280,
      }).nodes[0] as any
      expect(node.extrusion).toBeUndefined()
      return node.fill.color.toLowerCase()
    }
    // PowerPoint over white: 4B7AD0, 75A4FA, ADCEFE (0.69 opaque), EDF2FA (a tenth opaque)
    expect(fillOf()).toBe('#4b7bd0')
    expect(fillOf('powder')).toBe('#75a5fa')
    expect(fillOf('translucentPowder')).toBe('#88b8ffb1')
    expect(fillOf('clear')).toBe('#4b7bd01c')
    // a fill at 50 % dims the lit colour, not the highlight: D0E8FE, and EDFDFE at 0.35 opaque
    expect(fillOf(undefined, '#4472C480')).toBe('#4b7bd080')
    expect(fillOf('powder', '#4472C480')).toBe('#9fcfff80')
    expect(fillOf('translucentPowder', '#4472C480')).toBe('#c4f4ff59')
    expect(fillOf('clear', '#4472C480')).toBe('#4b7bd00e')
  })

  it('a 3-D shape under a camera lays its shadow in its own plane, wherever the box is turned', async () => {
    const { deck } = await openPptx(enginePptx('01_standard_business.pptx'))
    const slide = deck.slides[0]!
    const laid = (transform: object, shadow: object = {}) => {
      const el: any = {
        id: 'sp_deep',
        type: 'text',
        anchor: { spIndex: -1, originalXml: '', range: [0, 0] },
        transform: {
          offset: { x: 0, y: 0, cx: 1800000, cy: 650000 },
          rot: 0,
          flipH: false,
          flipV: false,
          ...transform,
        },
        fill: { type: 'solid', color: '#4472C4' },
        shadow: { color: '#000000', blurRad: 0, dist: 571500, dirDeg: 45, ...shadow },
        // straight on with depth: the plane's axes are the slide's
        scene3d: { cameraPreset: 'orthographicFront', lightRig: 'threePt', extrusionEmu: 457200 },
        text: { paragraphs: [], insets: { l: 0, t: 0, r: 0, b: 0 } },
      }
      const node = buildRenderSlide({ ...slide, elements: [el], decorations: [] }, deck.size, {
        fitWidthPx: 1280,
      }).nodes[0] as any
      const at = node.extrusion.shadowPath.match(/-?\d+(?:\.\d+)?/g)!.map(Number)
      return { node, dx: at[0], dy: at[1] }
    }
    const flat = laid({})
    expect(flat.node.extrusion.shadowPlaced).toBe(true)
    expect(flat.dx).toBeCloseTo(flat.node.shadow.offsetX, 1)
    expect(flat.dy).toBeCloseTo(flat.node.shadow.offsetY, 1)
    // the box is turned and mirrored on the slide after it is drawn: the offset is taken back
    // through both, so the shadow still falls down and to the right there
    const turned = laid({ rot: 5400000 })
    expect(turned.dx).toBeCloseTo(flat.dx, 1)
    expect(turned.dy).toBeCloseTo(-flat.dy, 1)
    expect(laid({ flipH: true }).dx).toBeCloseTo(-flat.dx, 1)
    // an inner shadow is not laid anywhere
    expect(laid({}, { inner: true }).node.extrusion.shadowPlaced).toBeUndefined()
  })

  it('a straight-on see-through shape with a shadow casts it with its fill, under its face', async () => {
    const { deck } = await openPptx(enginePptx('01_standard_business.pptx'))
    const slide = deck.slides[0]!
    const nodeOf = (material: string | undefined, color: string, shadow = true, stroke?: any) => {
      const el: any = {
        ...(stroke ? { stroke } : {}),
        id: 'sp_flat',
        type: 'text',
        anchor: { spIndex: -1, originalXml: '', range: [0, 0] },
        transform: {
          offset: { x: 0, y: 0, cx: 1800000, cy: 650000 },
          rot: 0,
          flipH: false,
          flipV: false,
        },
        fill: { type: 'solid', color },
        ...(shadow ? { shadow: { color: '#000000', blurRad: 0, dist: 571500, dirDeg: 45 } } : {}),
        scene3d: {
          cameraPreset: 'orthographicFront',
          lightRig: 'threePt',
          lightDir: 't',
          material,
        },
        text: { paragraphs: [], insets: { l: 0, t: 0, r: 0, b: 0 } },
      }
      return buildRenderSlide({ ...slide, elements: [el], decorations: [] }, deck.size, {
        fitWidthPx: 1280,
      }).nodes[0] as any
    }
    // PowerPoint: 010101 beside a clear face and 060B13 under it, whatever the material hides
    const clear = nodeOf('clear', '#4472C4')
    expect(clear.extrusion.flat).toBe(true)
    expect(clear.extrusion.faces.map((f: any) => f.color.toLowerCase())).toEqual(['#4b7bd01c'])
    expect(extrusionShadowCaster(clear.extrusion)).toEqual({
      path: clear.extrusion.shadowPath,
      color: '#4472C4',
      alone: true,
    })
    // a fill half see-through casts half the shadow (808080 beside the face)
    expect(extrusionShadowCaster(nodeOf('translucentPowder', '#4472C480').extrusion)!.color).toBe(
      '#4472C480',
    )
    // its line is drawn as the shape's own, dashes and all
    const dashed = nodeOf('clear', '#4472C4', true, {
      fill: { type: 'solid', color: '#000000' },
      width: 38100,
      dash: 'dash',
    })
    expect(dashed.stroke.dash?.length).toBeGreaterThan(0)
    expect(dashed.extrusion.faces.at(-1).outline).toBe(true)
    // an opaque material, or no shadow to cast, leaves the flat shape as it is
    expect(nodeOf('powder', '#4472C4').extrusion).toBeUndefined()
    expect(nodeOf(undefined, '#4472C480').extrusion).toBeUndefined()
    expect(nodeOf('clear', '#4472C4', false).extrusion).toBeUndefined()
  })

  it('renders tables as table nodes with positioned cells (no more chip)', async () => {
    const { deck } = await openPptx(enginePptx('01_standard_business.pptx'))
    let sawTable = false
    for (const slide of deck.slides) {
      const rs = buildRenderSlide(slide, deck.size, { fitWidthPx: 960 })
      for (const n of rs.nodes) {
        if (n.type === 'table') {
          sawTable = true
          const cells = (n as any).cells
          expect(cells.length).toBeGreaterThan(0)
          // Cell geometry lies within the table box and cells align with each other
          for (const c of cells) {
            expect(c.w).toBeGreaterThan(0)
            expect(c.h).toBeGreaterThan(0)
            expect(c.x + c.w).toBeLessThanOrEqual(n.box.w + 0.01)
            expect(c.y + c.h).toBeLessThanOrEqual(n.box.h + 0.01)
          }
        }
      }
    }
    // The fixture contains a table → at least one table node
    expect(sawTable).toBe(true)
  })

  it('table cell spans expand across columns and merged cells are skipped', async () => {
    const { deck } = await openPptx(enginePptx('01_standard_business.pptx'))
    const slide = deck.slides[0]!
    const el: any = {
      id: 'tbl_1',
      type: 'table',
      anchor: { spIndex: -1, originalXml: '', range: [0, 0] },
      transform: {
        offset: { x: 0, y: 0, cx: 1905000, cy: 952500 },
        rot: 0,
        flipH: false,
        flipV: false,
      },
      colWidths: [952500, 952500],
      rowHeights: [476250, 476250],
      rows: [
        [{ gridSpan: 2, text: undefined }, { merged: true }],
        [{}, {}],
      ],
    }
    const rs = buildRenderSlide({ ...slide, elements: [el], decorations: [] }, deck.size, {
      fitWidthPx: 1280,
    })
    const node = rs.nodes[0] as any
    expect(node.type).toBe('table')
    // Merged placeholder cells are not emitted: 2 rows × 2 cols - 1 merged = 3
    expect(node.cells.length).toBe(3)
    // A cell spanning two columns is as wide as the whole table
    expect(node.cells[0].w).toBeCloseTo(node.box.w, 1)
    // The two cells in row 2 each take half
    expect(node.cells[1].w).toBeCloseTo(node.box.w / 2, 1)
  })

  it('table cell tiled picture fills anchor to the whole table box, not the cell', async () => {
    const { deck } = await openPptx(enginePptx('01_standard_business.pptx'))
    const slide = deck.slides[0]!
    const tileFill = {
      type: 'image',
      mediaRef: 'ppt/media/photo.png',
      mode: 'tile',
      tile: { tx: 0, ty: 0, sx: 1, sy: 1, algn: 'tl' },
    }
    const el: any = {
      id: 'tbl_1',
      type: 'table',
      anchor: { spIndex: -1, originalXml: '', range: [0, 0] },
      transform: {
        offset: { x: 0, y: 0, cx: 1905000, cy: 952500 },
        rot: 0,
        flipH: false,
        flipV: false,
      },
      colWidths: [952500, 952500],
      rowHeights: [476250, 476250],
      rows: [
        [{ fill: tileFill }, { fill: tileFill }],
        [{ fill: tileFill }, { fill: tileFill }],
      ],
    }
    const rs = buildRenderSlide({ ...slide, elements: [el], decorations: [] }, deck.size, {
      fitWidthPx: 1280,
    })
    const node = rs.nodes[0] as any
    expect(node.type).toBe('table')
    const tableW = node.gridX[node.gridX.length - 1]
    const tableH = node.gridY[node.gridY.length - 1]
    for (const cell of node.cells) {
      expect(cell.fill.kind).toBe('image')
      // The frame is the table box expressed in cell-local px: origin shifts back by the
      // cell offset, so the bottom-right cell shows the bottom-right quarter of the picture
      expect(cell.fill.tile.frame).toEqual({ x: -cell.x, y: -cell.y, w: tableW, h: tableH })
    }
    const last = node.cells[3]
    expect(last.fill.tile.frame.x).toBeCloseTo(-tableW / 2, 1)
    expect(last.fill.tile.frame.y).toBeCloseTo(-tableH / 2, 1)
  })

  it('table renders at its grid width when the frame ext is a stale placeholder', async () => {
    const { deck } = await openPptx(enginePptx('01_standard_business.pptx'))
    const slide = deck.slides[0]!
    const el: any = {
      id: 'tbl_1',
      type: 'table',
      anchor: { spIndex: -1, originalXml: '', range: [0, 0] },
      // ext cx=3000000 is stale: the grid below sums to 6593050 EMU (shape from a real deck)
      transform: {
        offset: { x: 0, y: 0, cx: 3000000, cy: 3000000 },
        rot: 0,
        flipH: false,
        flipV: false,
      },
      colWidths: [1449850, 5143200],
      rowHeights: [645100, 645100],
      rows: [
        [{}, {}],
        [{}, {}],
      ],
    }
    const rs = buildRenderSlide({ ...slide, elements: [el], decorations: [] }, deck.size, {
      fitWidthPx: 1280,
    })
    const node = rs.nodes[0] as any
    const emuPerPx = deck.size.cx / 1280
    expect(node.box.w).toBeCloseTo(6593050 / emuPerPx, 0)
    expect(node.cells[1].w / node.cells[0].w).toBeCloseTo(5143200 / 1449850, 1)
  })

  it('a table inside a scaled group keeps the group scale on its grid sizes', async () => {
    const { deck } = await openPptx(enginePptx('01_standard_business.pptx'))
    const slide = deck.slides[0]!
    const tbl: any = {
      id: 'tbl_g',
      type: 'table',
      anchor: { spIndex: -1, originalXml: '', range: [0, 0] },
      transform: {
        offset: { x: 0, y: 0, cx: 3810000, cy: 1905000 },
        rot: 0,
        flipH: false,
        flipV: false,
      },
      colWidths: [1905000, 1905000],
      rowHeights: [952500, 952500],
      rows: [
        [{}, {}],
        [{}, {}],
      ],
    }
    const grp: any = {
      id: 'grp_1',
      type: 'group',
      anchor: { spIndex: -1, originalXml: '', range: [0, 0] },
      // group is half the size of its child coordinate space -> children scale by 0.5
      transform: {
        offset: { x: 0, y: 0, cx: 1905000, cy: 952500 },
        rot: 0,
        flipH: false,
        flipV: false,
      },
      childOffset: { x: 0, y: 0, cx: 3810000, cy: 1905000 },
      children: [tbl],
    }
    const rs = buildRenderSlide({ ...slide, elements: [grp], decorations: [] }, deck.size, {
      fitWidthPx: 1280,
    })
    const node = rs.nodes[0] as any
    const table = node.children[0]
    const emuPerPx = deck.size.cx / 1280
    expect(table.box.w).toBeCloseTo(1905000 / emuPerPx, 0)
    expect(table.cells[0].w).toBeCloseTo(952500 / emuPerPx, 0)
  })

  it('rtl table mirrors the grid: logical column 1 renders rightmost, borders swap sides', async () => {
    const { deck } = await openPptx(enginePptx('01_standard_business.pptx'))
    const slide = deck.slides[0]!
    const stroke = { fill: { type: 'solid', color: '#FF0000' }, widthPt: 1 }
    const el: any = {
      id: 'tbl_rtl',
      type: 'table',
      anchor: { spIndex: -1, originalXml: '', range: [0, 0] },
      transform: {
        offset: { x: 0, y: 0, cx: 2857500, cy: 952500 },
        rot: 0,
        flipH: false,
        flipV: false,
      },
      rtl: true,
      colWidths: [952500, 1905000],
      rowHeights: [952500],
      rows: [[{ borders: { l: stroke } }, {}]],
    }
    const rs = buildRenderSlide({ ...slide, elements: [el], decorations: [] }, deck.size, {
      fitWidthPx: 1280,
    })
    const node = rs.nodes[0] as any
    const [c0, c1] = node.cells
    // logical col 0 (narrow) sits at the right edge, col 1 at x=0
    expect(c1.x).toBeCloseTo(0, 1)
    expect(c0.x).toBeCloseTo(c1.w, 1)
    expect(c0.x + c0.w).toBeCloseTo(node.box.w, 1)
    // the logical-left border of col 0 lands on its visual right edge
    expect(c0.borders?.r).toBeTruthy()
    expect(c0.borders?.l).toBeUndefined()
  })

  it('cells after a mid-row merge keep their grid position (continuation tc is not double-counted)', async () => {
    const { deck } = await openPptx(enginePptx('01_standard_business.pptx'))
    const slide = deck.slides[0]!
    const el: any = {
      id: 'tbl_1',
      type: 'table',
      anchor: { spIndex: -1, originalXml: '', range: [0, 0] },
      transform: {
        offset: { x: 0, y: 0, cx: 3810000, cy: 952500 },
        rot: 0,
        flipH: false,
        flipV: false,
      },
      colWidths: [952500, 952500, 952500, 952500],
      rowHeights: [476250, 476250],
      rows: [
        [{}, { gridSpan: 2 }, { merged: true }, {}],
        [{}, {}, {}, {}],
      ],
    }
    const rs = buildRenderSlide({ ...slide, elements: [el], decorations: [] }, deck.size, {
      fitWidthPx: 1280,
    })
    const node = rs.nodes[0] as any
    const colW = node.box.w / 4
    const row0 = node.cells.filter((c: any) => c.row === 0)
    // 3 emitted cells: [col0], [col1-2 merged], [col3]
    expect(row0.length).toBe(3)
    expect(row0[1].x).toBeCloseTo(colW, 1)
    expect(row0[1].w).toBeCloseTo(colW * 2, 1)
    // The cell after the merge sits at column 3, not shifted right off the table
    expect(row0[2].x).toBeCloseTo(colW * 3, 1)
    expect(row0[2].w).toBeCloseTo(colW, 1)
    // Grid lines exposed for the canvas resize grips
    expect(node.gridX.length).toBe(5)
    expect(node.gridY.length).toBe(3)
    expect(node.gridX[4]).toBeCloseTo(node.box.w, 1)
  })

  it('grows table rows to fit wrapped cell text (row height is a minimum)', async () => {
    const { deck } = await openPptx(enginePptx('01_standard_business.pptx'))
    const slide = deck.slides[0]!
    const longText = {
      paragraphs: [
        {
          runs: [
            {
              text: 'a long piece of cell text that definitely wraps across many lines '.repeat(4),
              fontSize: 14,
            },
          ],
        },
      ],
    }
    const mkTable = (text?: any): any => ({
      id: 'tbl_grow',
      type: 'table',
      anchor: { spIndex: -1, originalXml: '', range: [0, 0] },
      // Narrow 2-col table with two short rows
      transform: {
        offset: { x: 0, y: 0, cx: 1905000, cy: 952500 },
        rot: 0,
        flipH: false,
        flipV: false,
      },
      colWidths: [952500, 952500],
      rowHeights: [476250, 476250],
      rows: [
        [{ text }, {}],
        [{}, {}],
      ],
    })
    const build = (el: any) =>
      buildRenderSlide({ ...slide, elements: [el], decorations: [] }, deck.size, {
        fitWidthPx: 1280,
      }).nodes[0] as any

    const plain = build(mkTable())
    const grown = build(mkTable(longText))
    const cellOf = (n: any, r: number, c: number) =>
      n.cells.find((x: any) => x.row === r && x.col === c)

    // Row 0 grew to fit the wrapped text; row 1 kept its height but moved down
    expect(cellOf(grown, 0, 0).h).toBeGreaterThan(cellOf(plain, 0, 0).h)
    const layout = cellOf(grown, 0, 0).text
    expect(layout.contentHeight + layout.insets.t + layout.insets.b).toBeLessThanOrEqual(
      cellOf(grown, 0, 0).h + 0.01,
    )
    expect(cellOf(grown, 1, 0).h).toBeCloseTo(cellOf(plain, 1, 0).h, 1)
    expect(cellOf(grown, 1, 0).y).toBeCloseTo(cellOf(grown, 0, 0).h, 1)
    // The node box grew with the total so nothing is clipped
    expect(grown.box.h).toBeCloseTo(cellOf(grown, 0, 0).h + cellOf(grown, 1, 0).h, 1)
    expect(grown.box.h).toBeGreaterThan(plain.box.h)
  })

  it('maps group children into group-local coords (chOff subtracted, chExt scale baked into child boxes)', async () => {
    const { deck } = await openPptx(enginePptx('01_standard_business.pptx'))
    const slide = deck.slides[0]!
    const anchor = { spIndex: -1, originalXml: '', range: [0, 0] }
    const group: any = {
      id: 'grp1',
      type: 'group',
      anchor,
      // Group box 2×1 inch; child coordinate origin at (5,2.5) inch, size 1×0.5 inch → childScale 2
      transform: {
        offset: { x: 914400, y: 914400, cx: 1828800, cy: 914400 },
        rot: 0,
        flipH: false,
        flipV: false,
      },
      childOffset: { x: 4572000, y: 2286000, cx: 914400, cy: 457200 },
      children: [
        {
          id: 'c1',
          type: 'shape',
          anchor,
          // The child coincides with chOff → local (0,0) within the group
          transform: {
            offset: { x: 4572000, y: 2286000, cx: 457200, cy: 228600 },
            rot: 0,
            flipH: false,
            flipV: false,
          },
          presetGeometry: 'rect',
          fill: { type: 'solid', color: '#123456' },
        },
      ],
    }
    const rs = buildRenderSlide({ ...slide, elements: [group], decorations: [] }, deck.size, {
      fitWidthPx: 1280,
    })
    const g = rs.nodes[0] as any
    expect(g.type).toBe('group')
    expect(g.children).toHaveLength(1)
    // ext/chExt = 2x (metadata for edit-pipeline conversion only; render container no longer applies it)
    expect(g.childScaleX).toBeCloseTo(2, 5)
    expect(g.childScaleY).toBeCloseTo(2, 5)
    // child local coords: same point as chOff -> (0,0); width = child EMU x childScale (scaling baked into geometry)
    const c = g.children[0]
    expect(c.box.x).toBeCloseTo(0, 3)
    expect(c.box.y).toBeCloseTo(0, 3)
    expect(c.box.w).toBeCloseTo(g.box.w / 2, 1) // child cx = half of chExt, childScale already included
  })

  it('lays out group child text against the scaled box with unscaled font (non-uniform ext/chExt)', async () => {
    const { deck } = await openPptx(enginePptx('01_standard_business.pptx'))
    const slide = deck.slides[0]!
    const anchor = { spIndex: -1, originalXml: '', range: [0, 0] }
    const mkRun = (text: string) => ({ text, fontSize: 18, fontFamily: 'Arial' })
    const child = (id: string, offset: { x: number; y: number; cx: number; cy: number }) => ({
      id,
      type: 'text',
      anchor,
      transform: { offset, rot: 0, flipH: false, flipV: false },
      presetGeometry: 'rect',
      fill: { type: 'none' },
      text: {
        bodyPr: { wrap: true, anchor: 't', lIns: 0, tIns: 0, rIns: 0, bIns: 0 },
        paragraphs: [{ runs: [mkRun('word '.repeat(20).trim())], properties: {} }],
      },
    })
    const offset = { x: 0, y: 0, cx: 457200, cy: 457200 }
    const groupOf = (kids: any[], scaleX: number, scaleY: number): any => ({
      id: `grp_${scaleX}`,
      type: 'group',
      anchor,
      transform: {
        offset: { x: 0, y: 0, cx: 914400 * scaleX, cy: 914400 * scaleY },
        rot: 0,
        flipH: false,
        flipV: false,
      },
      childOffset: { x: 0, y: 0, cx: 914400, cy: 914400 },
      children: kids,
    })
    // same text: 1x group vs 3x horizontal group -- in the 3x group layout width is x3, fewer wrapped lines; font size unchanged
    const rs = buildRenderSlide(
      {
        ...slide,
        elements: [groupOf([child('t1', offset)], 1, 1), groupOf([child('t2', offset)], 3, 1)],
        decorations: [],
      },
      deck.size,
      { fitWidthPx: 1280 },
    )
    const [g1, g3] = rs.nodes as any[]
    const t1 = g1.children[0]
    const t3 = g3.children[0]
    expect(t3.box.w).toBeCloseTo(t1.box.w * 3, 1)
    expect(t3.text.lines.length).toBeLessThan(t1.text.lines.length)
    // font size does not scale with the group (group scaling only affects geometry)
    const size1 = t1.text.lines[0].runs[0].fontSizePx
    const size3 = t3.text.lines[0].runs[0].fontSizePx
    expect(size3).toBeCloseTo(size1, 3)
  })

  it('builds connectors as line render nodes with flip baked into points', async () => {
    const { deck } = await openPptx(enginePptx('01_standard_business.pptx'))
    const slide = deck.slides[0]!
    const el: any = {
      id: 'cxn1',
      type: 'shape',
      anchor: { spIndex: -1, originalXml: '', range: [0, 0] },
      transform: {
        offset: { x: 0, y: 0, cx: 914400, cy: 457200 },
        rot: 0,
        flipH: false,
        flipV: true,
      },
      presetGeometry: 'straightConnector1',
      fill: { type: 'none' },
      stroke: {
        fill: { type: 'solid', color: '#FF0000' },
        width: 12700,
        tailEnd: { type: 'triangle' },
      },
    }
    const rs = buildRenderSlide({ ...slide, elements: [el], decorations: [] }, deck.size, {
      fitWidthPx: 1280,
    })
    const n = rs.nodes[0] as any
    expect(n.line).toBeTruthy()
    expect(n.line.tailEnd).toBeTruthy()
    expect(n.line.tailEnd.type).toBe('triangle')
    expect(n.line.headEnd).toBeUndefined()
    // flipV is baked into the points: start at bottom-left, end at top-right; the box carries no flip flags anymore
    expect(n.line.points).toEqual([0, n.box.h, n.box.w, 0])
    expect(n.box.flipV).toBe(false)
  })

  it('builds preset polygons (triangle) and renders decorations as flagged nodes', async () => {
    const { deck } = await openPptx(enginePptx('01_standard_business.pptx'))
    const slide = deck.slides[0]!
    const anchor = { spIndex: -1, originalXml: '', range: [0, 0] }
    const tri: any = {
      id: 'tri1',
      type: 'shape',
      anchor,
      transform: {
        offset: { x: 0, y: 0, cx: 914400, cy: 914400 },
        rot: 0,
        flipH: false,
        flipV: false,
      },
      presetGeometry: 'triangle',
      fill: { type: 'solid', color: '#00FF00' },
    }
    const deco: any = {
      id: 'logo1',
      type: 'shape',
      anchor,
      transform: {
        offset: { x: 0, y: 0, cx: 914400, cy: 100000 },
        rot: 0,
        flipH: false,
        flipV: false,
      },
      presetGeometry: 'rect',
      fill: { type: 'solid', color: '#C43E1C' },
    }
    const rs = buildRenderSlide({ ...slide, elements: [tri], decorations: [deco] }, deck.size, {
      fitWidthPx: 1280,
    })
    // The decoration layer comes first and carries the decoration flag
    expect(rs.nodes[0]!.decoration).toBe(true)
    expect(rs.nodes[0]!.sourceId).toBe('logo1')
    const n = rs.nodes[1] as any
    expect(n.polygonPoints).toBeTruthy()
    expect(n.polygonPoints.length).toBe(6)
    expect(n.polygonPoints[0]).toBeCloseTo(n.box.w / 2, 3)
  })

  it('scales customGeometry unit path to box px (pathData)', async () => {
    const { deck } = await openPptx(enginePptx('01_standard_business.pptx'))
    const slide = deck.slides[0]!
    const el: any = {
      id: 'cg1',
      type: 'shape',
      anchor: { spIndex: -1, originalXml: '', range: [0, 0] },
      transform: {
        offset: { x: 0, y: 0, cx: 914400, cy: 457200 },
        rot: 0,
        flipH: false,
        flipV: false,
      },
      customGeometry: { path: 'M 0 1 L 0.5 0 L 1 1 Z', strokePath: 'M 0 0 L 1 1' },
      fill: { type: 'solid', color: '#00FF00' },
    }
    const rs = buildRenderSlide({ ...slide, elements: [el], decorations: [] }, deck.size, {
      fitWidthPx: 1280,
    })
    const n = rs.nodes[0] as any
    const toks = n.pathData.split(' ')
    expect(toks[0]).toBe('M')
    expect(Number(toks[1])).toBeCloseTo(0, 2)
    expect(Number(toks[2])).toBeCloseTo(n.box.h, 1)
    expect(Number(toks[4])).toBeCloseTo(n.box.w / 2, 1)
    // strokePath scales along with it
    expect(n.strokePathData.split(' ').map(Number).filter(Number.isFinite).pop()).toBeCloseTo(
      n.box.h,
      1,
    )
    expect(n.polygonPoints).toBeUndefined()
  })

  it('falls back to presetPath channel for curved presets (pie)', async () => {
    const { deck } = await openPptx(enginePptx('01_standard_business.pptx'))
    const slide = deck.slides[0]!
    const el: any = {
      id: 'pie1',
      type: 'shape',
      anchor: { spIndex: -1, originalXml: '', range: [0, 0] },
      transform: {
        offset: { x: 0, y: 0, cx: 914400, cy: 914400 },
        rot: 0,
        flipH: false,
        flipV: false,
      },
      presetGeometry: 'pie',
      fill: { type: 'solid', color: '#00FF00' },
    }
    const rs = buildRenderSlide({ ...slide, elements: [el], decorations: [] }, deck.size, {
      fitWidthPx: 1280,
    })
    const n = rs.nodes[0] as any
    expect(n.polygonPoints).toBeUndefined()
    expect(n.pathData).toMatch(/^M .* C /)
    expect(n.pathData.endsWith('Z')).toBe(true)
  })

  it('useBgFill shapes take the slide background fill (tdf93868)', async () => {
    const { deck } = await openPptx(enginePptx('01_standard_business.pptx'))
    const slide = deck.slides[0]!
    const bg = {
      type: 'gradient',
      stops: [
        { pos: 0, color: '#000000' },
        { pos: 1, color: '#3F3F3F' },
      ],
      angle: 16200000,
    }
    const el: any = {
      id: 'bgsp1',
      type: 'shape',
      anchor: { spIndex: -1, originalXml: '', range: [0, 0] },
      transform: {
        offset: { x: 0, y: 0, cx: 914400, cy: 914400 },
        rot: 0,
        flipH: false,
        flipV: false,
      },
      presetGeometry: 'roundRect',
      fill: { type: 'solid', color: '#FFFFFF' },
      useBgFill: true,
    }
    const rs = buildRenderSlide(
      { ...slide, elements: [el], decorations: [], background: bg as any },
      deck.size,
      { fitWidthPx: 1280 },
    )
    const n = rs.nodes[0] as any
    expect(n.fill.kind).toBe('gradient')
    expect(n.fill.stops).toEqual([
      { pos: 0, color: '#000000' },
      { pos: 1, color: '#3F3F3F' },
    ])
    // without a resolvable background the parsed fill stays as fallback
    const rs2 = buildRenderSlide(
      { ...slide, elements: [el], decorations: [], background: undefined },
      deck.size,
      { fitWidthPx: 1280 },
    )
    expect((rs2.nodes[0] as any).fill).toEqual({ kind: 'solid', color: '#FFFFFF' })

    // useBgFill also applies inside groups
    const group: any = {
      id: 'g1',
      type: 'group',
      anchor: { spIndex: -1, originalXml: '', range: [0, 0] },
      transform: el.transform,
      children: [{ ...el, id: 'bgsp2' }],
      childOffset: { x: 0, y: 0, cx: 914400, cy: 914400 },
    }
    const rs3 = buildRenderSlide(
      { ...slide, elements: [group], decorations: [], background: bg as any },
      deck.size,
      { fitWidthPx: 1280 },
    )
    const child = (rs3.nodes[0] as any).children[0]
    expect(child.fill.kind).toBe('gradient')
  })
})

describe('table row heights are absolute (napierone 0032: h="0" rows size to content)', () => {
  it('does not stretch a lone non-zero header row across the whole frame', async () => {
    const { deck } = await openPptx(enginePptx('01_standard_business.pptx'))
    const slide = deck.slides[0]!
    const el: any = {
      id: 'tbl_1',
      type: 'table',
      anchor: { spIndex: -1, originalXml: '', range: [0, 0] },
      transform: {
        offset: { x: 0, y: 0, cx: 8208912, cy: 4566280 },
        rot: 0,
        flipH: false,
        flipV: false,
      },
      colWidths: [4104456, 4104456],
      // header has an explicit height; the rest are h="0" (auto)
      rowHeights: [360040, 360040, 0],
      rows: [
        [{}, {}],
        [{}, {}],
        [{}, {}],
      ],
    }
    const rs = buildRenderSlide({ ...slide, elements: [el], decorations: [] }, deck.size, {
      fitWidthPx: 1280,
    })
    const node = rs.nodes[0] as any
    expect(node.type).toBe('table')
    // EMU heights convert absolutely: 360040 EMU of a 4566280 EMU frame ≈ 7.9% of box.h,
    // not box.h/2 (the old proportional split over the two non-zero rows)
    const expected = (360040 / 4566280) * node.box.h
    expect(node.gridY[1]).toBeCloseTo(expected, 1)
    expect(node.gridY[2] - node.gridY[1]).toBeCloseTo(expected, 1)
    // empty h="0" row stays at content height (zero here)
    expect(node.gridY[3]).toBeCloseTo(node.gridY[2], 1)
  })
})

describe('picture spPr fill backdrop (napierone 0027)', () => {
  it('threads a solid pic fill through to the render node', async () => {
    const { deck } = await openPptx(enginePptx('01_standard_business.pptx'))
    const slide = deck.slides[0]!
    const el: any = {
      id: 'pic_1',
      type: 'picture',
      anchor: { spIndex: -1, originalXml: '', range: [0, 0] },
      transform: {
        offset: { x: 0, y: 0, cx: 1000000, cy: 1000000 },
        rot: 0,
        flipH: false,
        flipV: false,
      },
      mediaRef: 'ppt/media/image1.png',
      opacity: 0.26,
      fill: { type: 'solid', color: '#000000' },
      duotone: ['#111111', '#EEEEEE'],
      clrChange: { from: '#000000', to: '#00000000' },
    }
    const rs = buildRenderSlide({ ...slide, elements: [el], decorations: [] }, deck.size, {
      fitWidthPx: 1280,
    })
    const node = rs.nodes[0] as any
    expect(node.type).toBe('picture')
    expect(node.fill).toEqual({ kind: 'solid', color: '#000000' })
    expect(node.opacity).toBeCloseTo(0.26, 5)
    expect(node.duotone).toEqual(['#111111', '#EEEEEE'])
    expect(node.clrChange).toEqual({ from: '#000000', to: '#00000000' })
  })
})

describe('metafile pictures get an opaque white backdrop (PlanS academy banner)', () => {
  it('sets bgColor for EMF data URLs and leaves raster images and WMF alone', async () => {
    const { deck } = await openPptx(enginePptx('01_standard_business.pptx'))
    const slide = deck.slides[0]!
    const mk = (dataUrl: string): any => ({
      id: 'pic_m',
      type: 'picture',
      anchor: { spIndex: -1, originalXml: '', range: [0, 0] },
      transform: {
        offset: { x: 0, y: 0, cx: 1000000, cy: 1000000 },
        rot: 0,
        flipH: false,
        flipV: false,
      },
      mediaRef: '',
      dataUrl,
    })
    const rs = buildRenderSlide(
      {
        ...slide,
        elements: [
          mk('data:image/x-emf;base64,AAAA'),
          mk('data:image/png;base64,AAAA'),
          mk('genoffice-slide-media://archive/emf?mime=image%2Fx-emf'),
          mk('genoffice-slide-media://archive/png?mime=image%2Fpng'),
          mk('data:image/x-wmf;base64,AAAA'),
          mk('genoffice-slide-media://archive/wmf?mime=image%2Fx-wmf'),
        ],
        decorations: [],
      },
      deck.size,
      { fitWidthPx: 1280 },
    )
    const [emf, png, lazyEmf, lazyPng, wmf, lazyWmf] = rs.nodes as any[]
    expect(emf.bgColor).toBe('#FFFFFF')
    expect(png.bgColor).toBeUndefined()
    expect(lazyEmf.bgColor).toBe('#FFFFFF')
    expect(lazyPng.bgColor).toBeUndefined()
    // a WMF plays back transparent: the shape behind it shows through
    expect(wmf.bgColor).toBeUndefined()
    expect(lazyWmf.bgColor).toBeUndefined()
  })

  it('a clrChange metafile drops the white DC backing (the recolor sees through it)', async () => {
    const { deck } = await openPptx(enginePptx('01_standard_business.pptx'))
    const slide = deck.slides[0]!
    const el: any = {
      id: 'pic_cc',
      type: 'picture',
      anchor: { spIndex: -1, originalXml: '', range: [0, 0] },
      transform: {
        offset: { x: 0, y: 0, cx: 1000000, cy: 1000000 },
        rot: 0,
        flipH: false,
        flipV: false,
      },
      mediaRef: '',
      dataUrl: 'data:image/x-emf;base64,AAAA',
      clrChange: { from: '#FFFFFF', to: '#FFFFFF00' },
    }
    const rs = buildRenderSlide({ ...slide, elements: [el], decorations: [] }, deck.size, {
      fitWidthPx: 1280,
    })
    const node = rs.nodes[0] as any
    expect(node.bgColor).toBeUndefined()
    expect(node.clrChange).toEqual({ from: '#FFFFFF', to: '#FFFFFF00' })

    // non-white keys never touch the DC; an opaque white key recolors it
    const build = (clrChange: any) =>
      buildRenderSlide({ ...slide, elements: [{ ...el, clrChange }], decorations: [] }, deck.size, {
        fitWidthPx: 1280,
      }).nodes[0] as any
    expect(build({ from: '#FF0000', to: '#00FF0000' }).bgColor).toBe('#FFFFFF')
    expect(build({ from: '#FFFFFF', to: '#00FF00' }).bgColor).toBe('#00FF00')
    // partial alpha stays on the backing (canvas accepts #RRGGBBAA)
    expect(build({ from: '#FFFFFF', to: '#00FF0080' }).bgColor).toBe('#00FF0080')
  })
})

describe('durable ids on render nodes', () => {
  it('nodes carry the durable id resolved from the element bytes', async () => {
    const { deck } = await openPptx(enginePptx('01_standard_business.pptx'))
    const slide = deck.slides[0]!
    const rs = buildRenderSlide(slide, deck.size, { fitWidthPx: 1280 })
    // Every element has at least the cNvPr fallback in its bytes
    for (const n of rs.nodes) {
      expect(n.durableId).toMatch(/^e_/)
    }
    // Ids are unique per slide
    const ids = rs.nodes.map((n) => n.durableId)
    expect(new Set(ids).size).toBe(ids.length)
  })
})

describe('durable ids on chart nodes', () => {
  it('charts (and their placeholder chips) carry durable ids too', async () => {
    const opened = await openPptx(enginePptx('01_standard_business.pptx'))
    const { addChart } = await import('@genoffice/pptx-engine')
    const r = addChart(opened, 0, {
      kind: 'bar',
      categories: ['Q1', 'Q2'],
      series: [{ name: 'Rev', values: [3, 5] }],
      offset: { x: 914400, y: 914400, cx: 4572000, cy: 2743200 },
    })
    expect(r).toBeTruthy()
    const rs = buildRenderSlide(opened.deck.slides[0]!, opened.deck.size, { fitWidthPx: 1280 })
    const chart = rs.nodes.find((n) => n.type === 'chart' || n.type === 'placeholder-chip')
    expect(chart).toBeTruthy()
    expect(chart!.durableId).toMatch(/^e_[0-9a-f]{8}$/)
  })
})

describe('shapes without geometry', () => {
  it('draw no fill or outline when the parsed spPr had none (PowerPoint leaves them invisible)', async () => {
    const { deck } = await openPptx(enginePptx('01_standard_business.pptx'))
    const slide = deck.slides[0]!
    const mk = (extra: Record<string, unknown>): any => ({
      id: 'sp_geomless',
      type: 'text',
      anchor: { spIndex: -1, originalXml: '', range: [0, 0] },
      transform: {
        offset: { x: 0, y: 0, cx: 914400, cy: 914400 },
        rot: 0,
        flipH: false,
        flipV: false,
      },
      fill: { type: 'solid', color: '#1F497D' },
      stroke: { fill: { type: 'solid', color: '#FFFFFF' }, width: 12700 },
      ...extra,
    })
    const first = (el: any) =>
      buildRenderSlide({ ...slide, elements: [el], decorations: [] }, deck.size, {
        fitWidthPx: 1280,
      }).nodes[0] as any
    const bare = first(mk({ noGeometry: true }))
    expect(bare.fill).toEqual({ kind: 'none' })
    expect(bare.stroke).toBeUndefined()
    // editor-built text boxes carry no presetGeometry either and must keep their fill
    expect(first(mk({})).fill).toEqual({ kind: 'solid', color: '#1F497D' })
    expect(first(mk({ presetGeometry: 'rect' })).fill).toEqual({ kind: 'solid', color: '#1F497D' })
  })
})

describe('table cell3D bevel', () => {
  it('shades the face and emits bevel bands for solid cells only', async () => {
    const { deck } = await openPptx(enginePptx('01_standard_business.pptx'))
    const slide = deck.slides[0]!
    const mk = (fill: any): any => ({
      id: 'tbl1',
      type: 'table',
      anchor: { spIndex: -1, originalXml: '', range: [0, 0] },
      transform: {
        offset: { x: 0, y: 0, cx: 1828800, cy: 914400 },
        rot: 0,
        flipH: false,
        flipV: false,
      },
      colWidths: [1828800],
      rowHeights: [914400],
      rows: [[{ fill, bevel: { widthEmu: 76200, lightDir: 't' } }]],
    })
    const first = (el: any) =>
      buildRenderSlide({ ...slide, elements: [el], decorations: [] }, deck.size, {
        fitWidthPx: 1280,
      }).nodes[0] as any
    const solid = first(mk({ type: 'solid', color: '#F9F5F4' }))
    expect(solid.cells[0].fill).toEqual({ kind: 'solid', color: '#D4D0CF' })
    expect(solid.cells[0].bevel.widthPx).toBeCloseTo(8, 1)
    expect(solid.cells[0].bevel.edges.l[0].color).toBe('#FFFFFF')
    const grad = first(
      mk({
        type: 'gradient',
        stops: [
          { pos: 0, color: '#000000' },
          { pos: 1, color: '#FFFFFF' },
        ],
        angle: 0,
      }),
    )
    expect(grad.cells[0].bevel).toBeUndefined()
  })
})

describe('buildRenderSlide passes the default editing language to text layout', () => {
  it('untagged Hangul words stay whole only when the default language is Korean', async () => {
    const { deck } = await openPptx(enginePptx('01_standard_business.pptx'))
    const slide = deck.slides[0]!
    const el = slide.elements.find((e) => e.type === 'text' || e.type === 'shape') as TextElement
    const word = '가나다라마바사'
    const text = Array.from({ length: 40 }, () => word).join(' ')
    const probe: TextElement = {
      ...el,
      text: { ...el.text!, autofit: undefined, paragraphs: [{ runs: [{ text, fontSize: 24 }] }] },
    }
    /** Every space-delimited piece on every line: whole words only when no word was split. */
    const pieces = (defaultEaLang?: 'ko') => {
      const rs = buildRenderSlide({ ...slide, elements: [probe], decorations: [] }, deck.size, {
        fitWidthPx: 1280,
        ...(defaultEaLang ? { defaultEaLang } : {}),
      })
      const node = rs.nodes.find((n) => n.sourceId === probe.id) as ShapeRenderNode
      const lines = node.text!.lines.map((l) =>
        l.runs
          .map((r) => r.text)
          .join('')
          .trim(),
      )
      expect(lines.length).toBeGreaterThan(2)
      return lines.flatMap((l) => l.split(' ')).filter(Boolean)
    }
    expect(pieces('ko').every((p) => p === word)).toBe(true)
    expect(pieces().some((p) => p !== word)).toBe(true)
  })
})
