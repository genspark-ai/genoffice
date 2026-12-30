/**
 * Content-bearing add ops: every additive op carries its full content and
 * style in one op (the generation subset of the vocabulary). New element ids
 * are reported via the record's `created` — additive ops are how identity is
 * born, so the journal always knows what a transaction minted.
 */
import {
  addChart,
  addDiagram,
  addElement,
  addMedia,
  addOleObject,
  isOlePackageExt,
  setOleObjectData,
  OLE_PACKAGE_KINDS,
  type OleObjectExt,
  type OlePreview,
  addInk,
  addModel3d,
  addNarration,
  addPicture,
  addSmartArt,
  addTable,
  clearNarration,
  convertTextToDiagram,
  convertTextToSmartArt,
  MAX_INSERT_TABLE_DIM,
  pasteElements,
  pasteGroupMembers,
  canPasteGroupMembers,
  findGroupMember,
  type ElementClipboardItem,
  DIAGRAM_ONLY_LAYOUTS,
  isDiagramOnlyLayout,
  realDiagramLayout,
  ownBackgroundPicture,
  ownPictureFill,
  replaceBackgroundPictureBytes,
  replaceFillPictureBytes,
  replacePictureBytes,
  setModel3dView,
  setDiagramItems,
  setShowNarration,
  setSlideAdvanceTime,
  smartArtItemsFromParagraphs,
  type NewChartKind,
  type NewChartOptions,
  type NewElementOptions,
  type NewTableOptions,
  type Paragraph,
  type Slide,
  type SlideElement,
} from '@genoffice/pptx-engine'
import {
  coerceBytes,
  dataUrlExt,
  GuidedError,
  register,
  requireFinite,
  requireHexColor,
  resolveElement,
  resolveGroup,
  resolveGroupChildId,
  resolveSlide,
  type Op,
  type OpContext,
  type OpRecord,
} from './registry'
import { unvoiceNarrationScript } from './narration-ops'

function reqRect(op: Op): { x: number; y: number; cx: number; cy: number } {
  const b = op.offset as { x?: unknown; y?: unknown; cx?: unknown; cy?: unknown } | undefined
  if (
    !b ||
    typeof b.x !== 'number' ||
    typeof b.y !== 'number' ||
    typeof b.cx !== 'number' ||
    typeof b.cy !== 'number'
  ) {
    throw new GuidedError(`op "${op.op}" needs "offset": an EMU rect {x, y, cx, cy}.`)
  }
  for (const k of ['x', 'y', 'cx', 'cy'] as const)
    requireFinite(b[k], op.op as string, `offset.${k}`)
  if (b.cx < 0 || b.cy < 0) {
    throw new GuidedError(`op "${op.op}": "offset.cx/cy" must be >= 0 (EMU).`)
  }
  return { x: b.x, y: b.y, cx: b.cx, cy: b.cy }
}

function reqBytes(op: Op, field = 'bytes'): Uint8Array {
  // JSON surfaces send base64/data URLs; decode once and write back so the
  // repeated validate/apply passes reuse the decoded bytes
  const coerced = coerceBytes(op[field], op.op, field)
  op[field] = coerced
  return coerced
}

interface InkStroke {
  tool: 'pen' | 'highlighter'
  color: string
  points: number[]
  brush?: { width: number; height: number }
  timeOffset?: number
}

function reqInkStroke(op: Record<string, unknown>, at = ''): InkStroke {
  const points = op.points
  if (!Array.isArray(points) || points.length < 2 || points.length % 2 !== 0) {
    throw new GuidedError(`op "addInk" needs "${at}points": slide EMU, alternating x, y.`)
  }
  points.forEach((v, i) => requireFinite(v, 'addInk', `${at}points[${i}]`))
  if (typeof op.color !== 'string' || !/^[0-9a-fA-F]{6}$/.test(op.color)) {
    throw new GuidedError(`op "addInk" needs "${at}color": RRGGBB.`)
  }
  const brush = op.brush as { width?: unknown; height?: unknown } | undefined
  if (brush !== undefined) {
    for (const k of ['width', 'height'] as const) {
      requireFinite(brush?.[k], 'addInk', `${at}brush.${k}`)
      if (!((brush[k] as number) > 0)) {
        throw new GuidedError(`op "addInk": "${at}brush.${k}" must be > 0 (EMU).`)
      }
    }
  }
  if (op.timeOffset !== undefined) requireFinite(op.timeOffset, 'addInk', `${at}timeOffset`)
  return {
    tool: op.tool === 'highlighter' ? 'highlighter' : 'pen',
    color: op.color,
    points: points as number[],
    ...(brush ? { brush: brush as { width: number; height: number } } : {}),
    ...(op.timeOffset !== undefined ? { timeOffset: op.timeOffset as number } : {}),
  }
}

/** One stroke on the op itself, or `strokes`: several that make one ink object. */
function reqInkStrokes(op: Op): InkStroke[] {
  if (op.strokes === undefined) return [reqInkStroke(op)]
  if (!Array.isArray(op.strokes) || !op.strokes.length) {
    throw new GuidedError('op "addInk": "strokes" must be a non-empty list of strokes.')
  }
  return op.strokes.map((s, i) => {
    if (!s || typeof s !== 'object') {
      throw new GuidedError(`op "addInk": "strokes[${i}]" must be a stroke.`)
    }
    return reqInkStroke(s as Record<string, unknown>, `strokes[${i}].`)
  })
}

/** Derive a missing ext from a data URL's mime before the bytes get decoded. */
function fillExtFromDataUrl(op: Op, field = 'bytes'): void {
  if (typeof op.ext !== 'string' || !op.ext) {
    const hint = dataUrlExt(op[field])
    if (hint) op.ext = hint
  }
}

/** New content has no source formatting to inherit: map public spacing
 * names directly, preserving explicit zero and the supplied run properties. */
function newParagraphs(paragraphs: Paragraph[]): Paragraph[] {
  return paragraphs.map((paragraph) => {
    const { lineSpacingPct, spaceBeforePt, spaceAfterPt, ...model } = paragraph as Paragraph & {
      lineSpacingPct?: number
      spaceBeforePt?: number
      spaceAfterPt?: number
    }
    return {
      ...model,
      runs: model.runs.map((run) => ({ ...run })),
      ...(lineSpacingPct != null ? { lineHeight: lineSpacingPct } : {}),
      ...(spaceBeforePt != null ? { spaceBefore: spaceBeforePt } : {}),
      ...(spaceAfterPt != null ? { spaceAfter: spaceAfterPt } : {}),
    }
  })
}

// ── addElement (textbox / preset shape / line) ──────────────────────────
register({
  name: 'addElement',
  validate(op, ctx) {
    // allowPart: the master edit view inserts text boxes and shapes onto
    // master/layout parts through the same op (their spTree is slide-shaped)
    resolveSlide(ctx, op, { allowPart: true })
    reqRect(op)
    if (typeof op.kind !== 'string' || !op.kind) {
      throw new GuidedError('op "addElement" needs "kind": "textbox" or a preset geometry name.')
    }
    if (op.adjustments !== undefined) {
      if (
        typeof op.adjustments !== 'object' ||
        op.adjustments === null ||
        Object.values(op.adjustments).some((v) => typeof v !== 'number' || !Number.isFinite(v))
      ) {
        throw new GuidedError(
          'op "addElement": "adjustments" must map avLst guide names to finite numbers, e.g. {adj: 25000} for roundRect corner radius.',
        )
      }
    }
    const autoFit = (op.bodyPr as { autoFit?: unknown } | undefined)?.autoFit
    if (autoFit !== undefined && autoFit !== 'shrink' && autoFit !== 'resize') {
      throw new GuidedError(
        'op "addElement": "bodyPr.autoFit" must be "shrink" (fit text on overflow) or "resize" (grow the shape).',
      )
    }
  },
  apply(op, ctx): OpRecord {
    const { slide } = resolveSlide(ctx, op, { allowPart: true })
    const el = addElement(slide, {
      kind: String(op.kind),
      offset: reqRect(op),
      ...(Array.isArray(op.paragraphs) && op.paragraphs.length
        ? { paragraphs: newParagraphs(op.paragraphs as Paragraph[]) }
        : {}),
      ...(typeof op.fill === 'string' ? { fillColor: op.fill } : {}),
      ...(op.stroke ? { stroke: op.stroke as NewElementOptions['stroke'] } : {}),
      ...(op.bodyPr ? { bodyPr: op.bodyPr as NewElementOptions['bodyPr'] } : {}),
      ...(op.adjustments
        ? { adjustments: op.adjustments as NewElementOptions['adjustments'] }
        : {}),
    })
    return { op, created: [el.id] }
  },
})

// ── addPicture (also serves ink strokes: name/descr carry the ink payload) ──
register({
  name: 'addPicture',
  validate(op, ctx) {
    resolveSlide(ctx, op)
    reqRect(op)
    fillExtFromDataUrl(op)
    reqBytes(op)
    if (typeof op.ext !== 'string' || !op.ext) {
      throw new GuidedError('op "addPicture" needs "ext": the image extension (png/jpg/…).')
    }
  },
  apply(op, ctx): OpRecord {
    const { slide } = resolveSlide(ctx, op)
    const el = addPicture(ctx.opened, slide, {
      bytes: reqBytes(op),
      ext: String(op.ext),
      offset: reqRect(op),
      ...(typeof op.name === 'string' && op.name ? { name: op.name } : {}),
      ...(typeof op.descr === 'string' && op.descr ? { descr: op.descr } : {}),
    })
    if (!el) {
      throw new GuidedError(
        `op "addPicture": unsupported image format ".${String(op.ext)}" (png/jpg/jpeg/gif/bmp/webp/tif supported).`,
      )
    }
    return { op, created: [el.id] }
  },
})

// ── replacePicture ──────────────────────────────────────────────────────
function tileScaleOf(op: Op): { x: number; y: number } {
  const t = op.tileScale as { x?: unknown; y?: unknown } | null
  const ok = (v: unknown): v is number => typeof v === 'number' && Number.isFinite(v) && v > 0
  if (!t || !ok(t.x) || !ok(t.y)) {
    throw new GuidedError('op "replacePicture": "tileScale" needs positive numbers {x,y}.')
  }
  return { x: t.x, y: t.y }
}

register({
  name: 'replacePicture',
  validate(op, ctx) {
    if (op.background === true) {
      if (!ownBackgroundPicture(resolveSlide(ctx, op, { allowPart: true }).slide)) {
        throw new GuidedError(
          'op "replacePicture": the page has no background picture of its own to swap.',
        )
      }
    } else if (op.group) {
      const { index, slide } = resolveSlide(ctx, op, { allowPart: true })
      resolveGroup(op, index, slide.elements)
    } else resolveElement(ctx, op, { allowPart: true })
    if (op.tileScale !== undefined) tileScaleOf(op)
    fillExtFromDataUrl(op)
    reqBytes(op)
    if (typeof op.ext !== 'string' || !op.ext) {
      throw new GuidedError('op "replacePicture" needs "ext": the image extension.')
    }
    if (op.fill === true) {
      const { slide } = resolveSlide(ctx, op, { allowPart: true })
      const groupId = op.group ? resolveGroup(op, -1, slide.elements) : undefined
      const id = groupId
        ? resolveGroupChildId(slide, groupId, String(op.target?.el ?? ''))
        : resolveElement(ctx, op, { allowPart: true }).el.id
      if (!ownPictureFill(slide, id, groupId)) {
        throw new GuidedError(
          `op "replacePicture": element "${id}" has no picture fill of its own to swap.`,
        )
      }
    }
    if (op.layerBytes !== undefined) {
      if (typeof op.layerExt !== 'string' || !op.layerExt) {
        const hint = dataUrlExt(op.layerBytes)
        if (!hint) throw new GuidedError('op "replacePicture" needs "layerExt" with "layerBytes".')
        op.layerExt = hint
      }
      reqBytes(op, 'layerBytes')
    }
  },
  apply(op, ctx): OpRecord {
    const tileScale = op.tileScale !== undefined ? tileScaleOf(op) : undefined
    if (op.background === true) {
      const { slide } = resolveSlide(ctx, op, { allowPart: true })
      const swapped = replaceBackgroundPictureBytes(
        ctx.opened,
        slide,
        reqBytes(op),
        String(op.ext),
        tileScale ? { tileScale } : {},
      )
      if (!swapped) {
        throw new GuidedError(
          `op "replacePicture": the background picture could not be swapped for ".${String(op.ext)}".`,
        )
      }
      return { op }
    }
    // a member of a group, at any depth, is named by its own id beside the group's
    const grouped = op.group ? resolveSlide(ctx, op, { allowPart: true }) : null
    const groupId = grouped ? resolveGroup(op, grouped.index, grouped.slide.elements) : undefined
    const top = grouped ? null : resolveElement(ctx, op, { allowPart: true })
    const slide = grouped ? grouped.slide : top!.slide
    const id = grouped
      ? resolveGroupChildId(slide, groupId!, String(op.target?.el ?? ''))
      : top!.el.id
    if (op.fill === true) {
      const swapped = replaceFillPictureBytes(ctx.opened, slide, id, reqBytes(op), String(op.ext), {
        ...(groupId ? { groupId } : {}),
        ...(tileScale ? { tileScale } : {}),
      })
      if (!swapped) {
        throw new GuidedError(
          `op "replacePicture": the picture fill of "${id}" could not be swapped for ".${String(op.ext)}".`,
        )
      }
      return { op }
    }
    const ok = replacePictureBytes(ctx.opened, slide, id, reqBytes(op), String(op.ext), {
      ...(op.keepSrcRect === true ? { keepSrcRect: true } : {}),
      ...(groupId ? { groupId } : {}),
      ...(op.layerBytes !== undefined
        ? { layer: { bytes: reqBytes(op, 'layerBytes'), ext: String(op.layerExt) } }
        : op.keepEffects === true
          ? { layer: 'keep' as const }
          : {}),
    })
    if (!ok) {
      throw new GuidedError(
        `op "replacePicture": element "${id}" is not a picture or the format ".${String(op.ext)}" is unsupported.`,
      )
    }
    return { op }
  },
})

// ── addTable / addChart / addSmartArt ───────────────────────────────────
register({
  name: 'addTable',
  validate(op, ctx) {
    resolveSlide(ctx, op)
    reqRect(op)
    const dimOk = (n: unknown): n is number =>
      Number.isInteger(n) && (n as number) >= 1 && (n as number) <= MAX_INSERT_TABLE_DIM
    if (!dimOk(op.rows) || !dimOk(op.cols)) {
      throw new GuidedError(
        `op "addTable" needs integer "rows" and "cols" (1..${MAX_INSERT_TABLE_DIM}).`,
      )
    }
    const reqEmuList = (key: 'colWidthsEmu' | 'rowHeightsEmu', count: number, dim: string) => {
      const v = op[key]
      if (v === undefined) return
      if (
        !Array.isArray(v) ||
        v.length !== count ||
        v.some((n) => typeof n !== 'number' || !Number.isFinite(n) || n <= 0)
      ) {
        throw new GuidedError(
          `op "addTable": "${key}" must list exactly ${count} positive EMU values (one per ${dim}).`,
        )
      }
    }
    reqEmuList('colWidthsEmu', Math.floor(op.cols), 'column')
    reqEmuList('rowHeightsEmu', Math.floor(op.rows), 'row')
    if (op.cellProps !== undefined && !Array.isArray(op.cellProps)) {
      throw new GuidedError(
        'op "addTable": "cellProps" must be a row-major array of per-cell {gridSpan?,rowSpan?,hMerge?,vMerge?,anchor?}.',
      )
    }
  },
  apply(op, ctx): OpRecord {
    const { index } = resolveSlide(ctx, op)
    const r = addTable(ctx.opened, index, {
      rows: op.rows as number,
      cols: op.cols as number,
      offset: reqRect(op),
      ...(op.colWidthsEmu ? { colWidthsEmu: op.colWidthsEmu as number[] } : {}),
      ...(op.rowHeightsEmu ? { rowHeightsEmu: op.rowHeightsEmu as number[] } : {}),
      ...(op.cellProps ? { cellProps: op.cellProps as NewTableOptions['cellProps'] } : {}),
    })
    if (!r) throw new GuidedError('op "addTable": the table could not be inserted.')
    return { op, created: [r.elementId] }
  },
})

register({
  name: 'addChart',
  validate(op, ctx) {
    resolveSlide(ctx, op)
    reqRect(op)
    if (typeof op.kind !== 'string') throw new GuidedError('op "addChart" needs "kind".')
    // The engine returns null on empty data, which reads as a generic
    // "could not be inserted" — reject with the actual reason instead
    if (!Array.isArray(op.categories) || op.categories.length === 0) {
      throw new GuidedError('op "addChart" needs "categories": at least one category label.')
    }
    if (
      !Array.isArray(op.series) ||
      op.series.length === 0 ||
      (op.series as Array<{ values?: unknown }>).some((s) => !Array.isArray(s?.values))
    ) {
      throw new GuidedError('op "addChart" needs "series": at least one {name, values[]}.')
    }
    if (op.colorScheme !== undefined) {
      if (!Array.isArray(op.colorScheme) || op.colorScheme.length === 0) {
        throw new GuidedError(
          'op "addChart": "colorScheme" must be a non-empty array of "#RRGGBB" series colors (cycled over the series).',
        )
      }
      for (const c of op.colorScheme) requireHexColor(c, 'addChart', 'colorScheme[]')
    }
    if (op.holeSizePct !== undefined) {
      requireFinite(op.holeSizePct, 'addChart', 'holeSizePct')
    }
  },
  apply(op, ctx): OpRecord {
    const { index } = resolveSlide(ctx, op)
    const r = addChart(ctx.opened, index, {
      kind: op.kind as NewChartKind,
      ...(op.barDir ? { barDir: op.barDir as 'bar' } : {}),
      ...(typeof op.title === 'string' && op.title ? { title: op.title } : {}),
      categories: op.categories as string[],
      series: op.series as NewChartOptions['series'],
      offset: reqRect(op),
      ...(op.colorScheme ? { colorScheme: op.colorScheme as string[] } : {}),
      ...(typeof op.holeSizePct === 'number' ? { holeSizePct: op.holeSizePct } : {}),
      // what an insert from the ribbon adds to look like PowerPoint's new chart
      ...(op.gridlines === true ? { gridlines: true } : {}),
      ...(typeof op.gapWidthPct === 'number' ? { gapWidthPct: op.gapWidthPct } : {}),
      ...(typeof op.overlapPct === 'number' ? { overlapPct: op.overlapPct } : {}),
      ...(op.catAxisTickOut === true ? { catAxisTickOut: true } : {}),
    })
    if (!r) throw new GuidedError('op "addChart": the chart could not be inserted.')
    return { op, created: [r.elementId] }
  },
})

const isSmartArtNode = (v: unknown): boolean => {
  const node = v as { text?: unknown; children?: unknown } | null
  return (
    typeof node === 'object' &&
    node !== null &&
    typeof node.text === 'string' &&
    (node.children === undefined ||
      (Array.isArray(node.children) && node.children.every(isSmartArtNode)))
  )
}
const isSmartArtItem = (v: unknown): boolean => typeof v === 'string' || isSmartArtNode(v)

const GROUP_LAYOUTS = ['list', 'process', 'cycle', 'hierarchy', 'pyramid', 'matrix', 'venn']
const SMARTART_LAYOUTS = [...GROUP_LAYOUTS, ...DIAGRAM_ONLY_LAYOUTS]
const REAL_LAYOUTS = GROUP_LAYOUTS.filter((layout) => realDiagramLayout(layout))
  .map((layout) => `"${layout}"`)
  .join(' / ')

/**
 * `real: true` asks for a diagram with its own parts; only some layouts have one, and the
 * layouts that exist as nothing else are one whatever `real` says.
 */
function reqRealLayout(op: Op) {
  if (isDiagramOnlyLayout(op.layout)) return realDiagramLayout(op.layout)
  if (op.real === undefined || op.real === false) return null
  const real = op.real === true ? realDiagramLayout(op.layout as string) : null
  if (!real) {
    throw new GuidedError(
      `op "${op.op}": "real": true is available for "layout": ${REAL_LAYOUTS}; leave it out for a group of shapes.`,
    )
  }
  return real
}

register({
  name: 'addSmartArt',
  validate(op, ctx) {
    resolveSlide(ctx, op)
    reqRect(op)
    if (typeof op.layout !== 'string' || !Array.isArray(op.items)) {
      throw new GuidedError('op "addSmartArt" needs "layout" and "items".')
    }
    if (!SMARTART_LAYOUTS.includes(op.layout)) {
      throw new GuidedError(`op "addSmartArt" needs "layout": ${SMARTART_LAYOUTS.join('/')}.`)
    }
    if (!op.items.every(isSmartArtItem)) {
      throw new GuidedError(
        'op "addSmartArt": each item is a string or {text: string, children?: [items]}.',
      )
    }
    reqRealLayout(op)
  },
  apply(op, ctx): OpRecord {
    const { index } = resolveSlide(ctx, op)
    const real = reqRealLayout(op)
    const items = op.items as Parameters<typeof addSmartArt>[2]['items']
    // plain texts in "hierarchy" are one item over the rest, as the group of shapes has them
    const flatTree =
      real === 'organizationChart' &&
      items.length > 1 &&
      items.every((it) => typeof it === 'string')
    const r = real
      ? addDiagram(ctx.opened, index, {
          layout: real,
          items: flatTree
            ? [
                {
                  text: items[0] as string,
                  children: items.slice(1).map((text) => ({ text: text as string })),
                },
              ]
            : items,
          offset: reqRect(op),
        })
      : addSmartArt(ctx.opened, index, {
          layout: op.layout as Parameters<typeof addSmartArt>[2]['layout'],
          items: op.items as Parameters<typeof addSmartArt>[2]['items'],
          offset: reqRect(op),
        })
    if (!r) throw new GuidedError('op "addSmartArt": the diagram could not be inserted.')
    return { op, created: [r.elementId] }
  },
})

function resolveConvertSource(ctx: OpContext, op: Op) {
  const r = resolveElement(ctx, op, { types: ['text', 'shape'] })
  if (!SMARTART_LAYOUTS.includes(op.layout as string)) {
    throw new GuidedError(`op "convertToSmartArt" needs "layout": ${SMARTART_LAYOUTS.join('/')}.`)
  }
  const paragraphs = 'text' in r.el ? r.el.text?.paragraphs : undefined
  if (!paragraphs || !smartArtItemsFromParagraphs(paragraphs).length) {
    throw new GuidedError(
      `op "convertToSmartArt": element "${r.el.id}" has no text to convert. Nothing was changed.`,
    )
  }
  return { ...r, real: reqRealLayout(op) }
}

register({
  name: 'convertToSmartArt',
  validate(op, ctx) {
    resolveConvertSource(ctx, op)
  },
  apply(op, ctx): OpRecord {
    const { index, el, real } = resolveConvertSource(ctx, op)
    const r = real
      ? convertTextToDiagram(ctx.opened, index, el.id, real)
      : convertTextToSmartArt(
          ctx.opened,
          index,
          el.id,
          op.layout as Parameters<typeof convertTextToSmartArt>[3],
        )
    if (!r) throw new GuidedError('op "convertToSmartArt": the diagram could not be built.')
    return { op, before: { removed: [el.id] }, created: [r.elementId] }
  },
})

register({
  name: 'setSmartArtItems',
  validate(op, ctx) {
    resolveElement(ctx, op)
    if (!Array.isArray(op.items) || !op.items.length || !op.items.every(isSmartArtItem)) {
      throw new GuidedError(
        'op "setSmartArtItems" needs "items": one or more strings or {text: string, children?: [items]}.',
      )
    }
  },
  apply(op, ctx): OpRecord {
    const { index, el } = resolveElement(ctx, op)
    if (el.type !== 'passthrough' || !el.diagram) {
      throw new GuidedError(
        `op "setSmartArtItems": element "${el.id}" is not a diagram this app can rewrite (a real diagram whose items it reads).`,
      )
    }
    const r = setDiagramItems(
      ctx.opened,
      index,
      el.id,
      op.items as Parameters<typeof setDiagramItems>[3],
    )
    if (!r) {
      throw new GuidedError(
        el.diagram.textOnly
          ? `op "setSmartArtItems": diagram "${el.id}" is in a layout this app cannot lay out: give the same items with other text (the number and nesting of items must stay), or it already has this text. Nothing was changed.`
          : `op "setSmartArtItems": element "${el.id}" already has these items. Nothing was changed.`,
      )
    }
    return { op, after: { elementId: r.elementId } }
  },
})

// ── addMedia / addModel3d ───────────────────────────────────────────────
register({
  name: 'addMedia',
  validate(op, ctx) {
    resolveSlide(ctx, op)
    reqRect(op)
    fillExtFromDataUrl(op)
    reqBytes(op)
    if (op.kind !== 'video' && op.kind !== 'audio') {
      throw new GuidedError('op "addMedia" needs "kind": "video" or "audio".')
    }
    if (typeof op.ext !== 'string' || !op.ext) throw new GuidedError('op "addMedia" needs "ext".')
    const poster = op.poster as { bytes?: unknown; ext?: unknown } | undefined
    if (poster) {
      if (typeof poster.ext !== 'string' || !poster.ext) {
        const hint = dataUrlExt(poster.bytes)
        if (hint) poster.ext = hint
      }
      poster.bytes = coerceBytes(poster.bytes, 'addMedia', 'poster.bytes')
      if (typeof poster.ext !== 'string' || !poster.ext) {
        throw new GuidedError('op "addMedia" needs "poster.ext" when a poster is given.')
      }
    }
  },
  apply(op, ctx): OpRecord {
    const { index } = resolveSlide(ctx, op)
    const added = addMedia(ctx.opened, index, {
      kind: op.kind as 'video' | 'audio',
      bytes: reqBytes(op),
      ext: String(op.ext),
      offset: reqRect(op),
      ...(typeof op.name === 'string' && op.name ? { name: op.name } : {}),
      ...(op.poster ? { poster: op.poster as { bytes: Uint8Array; ext: string } } : {}),
    })
    if (!added) throw new GuidedError('op "addMedia": the media could not be embedded.')
    return { op, created: [added.elementId] }
  },
})

/** `{cx, cy}` in EMU, both above zero */
function reqSize(value: unknown, opName: string, field: string): { cx: number; cy: number } {
  const size = value as { cx?: unknown; cy?: unknown } | null
  const [cx, cy] = [Number(size?.cx), Number(size?.cy)]
  if (!(cx > 0) || !(cy > 0) || !Number.isFinite(cx + cy)) {
    throw new GuidedError(`op "${opName}" needs "${field}" with cx and cy in EMU, above zero.`)
  }
  return { cx: Math.round(cx), cy: Math.round(cy) }
}

// ── addOleObject (Insert > Object from a file, as an icon or as its content) ──
register({
  name: 'addOleObject',
  validate(op, ctx) {
    resolveSlide(ctx, op)
    reqRect(op)
    reqBytes(op)
    if (typeof op.ext !== 'string' || (op.ext !== 'bin' && !isOlePackageExt(op.ext))) {
      throw new GuidedError(
        `op "addOleObject" needs "ext": one of ${Object.keys(OLE_PACKAGE_KINDS).join(', ')} (the file is embedded whole and opens in its own app), or bin for the compound file of a Package object.`,
      )
    }
    if (op.ext === 'bin' && op.content !== undefined) {
      throw new GuidedError('op "addOleObject": a Package object (bin) is shown as an icon only.')
    }
    op.icon = coerceBytes(op.icon, 'addOleObject', 'icon')
    if (op.content !== undefined) reqSize(op.content, 'addOleObject', 'content')
  },
  apply(op, ctx): OpRecord {
    const { index } = resolveSlide(ctx, op)
    const added = addOleObject(ctx.opened, index, {
      bytes: reqBytes(op),
      ext: op.ext as OleObjectExt,
      icon: op.icon as Uint8Array,
      offset: reqRect(op),
      ...(op.content ? { content: reqSize(op.content, 'addOleObject', 'content') } : {}),
    })
    if (!added) throw new GuidedError('op "addOleObject": the file could not be embedded.')
    return { op, created: [added.elementId] }
  },
})

/** The object a write-back names: a top-level element, or with `group` a member of that group at any depth. */
function oleObjectTarget(ctx: OpContext, op: Op): { slide: Slide; el: SlideElement } {
  if (!op.group) return resolveElement(ctx, op)
  const { index, slide } = resolveSlide(ctx, op)
  const groupId = resolveGroup(op, index, slide.elements)
  const id = resolveGroupChildId(slide, groupId, String(op.target?.el ?? ''))
  const el = findGroupMember(slide, groupId, id)?.chain.at(-1)
  if (!el) {
    throw new GuidedError(
      `op "setOleObjectData": no member "${id}" in group "${groupId}" on slide ${index}; target.el is a member of that group, at any depth.`,
    )
  }
  return { slide, el }
}

register({
  name: 'setOleObjectData',
  validate(op, ctx) {
    oleObjectTarget(ctx, op)
    reqBytes(op)
    if (op.preview !== undefined) {
      const preview = op.preview as Record<string, unknown>
      reqSize(preview, 'setOleObjectData', 'preview')
      preview.png = coerceBytes(preview.png, 'setOleObjectData', 'preview.png')
    }
  },
  apply(op, ctx): OpRecord {
    const { slide, el } = oleObjectTarget(ctx, op)
    const preview = op.preview as OlePreview | undefined
    if (!setOleObjectData(ctx.opened, slide, el, reqBytes(op), preview)) {
      throw new GuidedError(
        `op "setOleObjectData": element "${el.id}" is not an embedded Office file or Package object (whose bytes are a compound file), or already holds these bytes.`,
      )
    }
    return { op }
  },
})

// ── addNarration / clearNarration (Slide Show > Record) ─────────────────
register({
  name: 'addNarration',
  validate(op, ctx) {
    resolveSlide(ctx, op)
    reqBytes(op)
    if (typeof op.ext !== 'string' || !op.ext)
      throw new GuidedError('op "addNarration" needs "ext".')
    requireFinite(op.durationMs, 'addNarration', 'durationMs')
  },
  apply(op, ctx): OpRecord {
    const { index, slide } = resolveSlide(ctx, op)
    // the advance time a voiced script set was the length of the audio this one replaces
    if (unvoiceNarrationScript(ctx.opened, index)) setSlideAdvanceTime(slide, null)
    const added = addNarration(ctx.opened, index, {
      bytes: reqBytes(op),
      ext: String(op.ext),
      durationMs: Number(op.durationMs),
    })
    if (!added) throw new GuidedError('op "addNarration": the narration could not be embedded.')
    setShowNarration(ctx.opened)
    return { op, created: [added.elementId] }
  },
})

register({
  name: 'clearNarration',
  validate(op, ctx) {
    resolveSlide(ctx, op)
  },
  apply(op, ctx): OpRecord {
    const { index, slide } = resolveSlide(ctx, op)
    // the advance time a voiced script set goes with its audio
    if (unvoiceNarrationScript(ctx.opened, index)) setSlideAdvanceTime(slide, null)
    clearNarration(ctx.opened, index)
    return { op }
  },
})

register({
  name: 'addModel3d',
  validate(op, ctx) {
    resolveSlide(ctx, op)
    reqRect(op)
    reqBytes(op)
    if (typeof op.ext !== 'string' || !op.ext) throw new GuidedError('op "addModel3d" needs "ext".')
  },
  apply(op, ctx): OpRecord {
    const { index } = resolveSlide(ctx, op)
    const added = addModel3d(ctx.opened, index, {
      bytes: reqBytes(op),
      ext: String(op.ext),
      ...(op.poster ? { poster: op.poster as { bytes: Uint8Array; ext: string } } : {}),
      offset: reqRect(op),
      ...(typeof op.name === 'string' && op.name ? { name: op.name } : {}),
    })
    if (!added) throw new GuidedError('op "addModel3d": the model could not be embedded.')
    return { op, created: [added.elementId] }
  },
})

register({
  name: 'addInk',
  validate(op, ctx) {
    resolveSlide(ctx, op)
    reqBytes(op, 'picture')
    reqInkStrokes(op)
  },
  apply(op, ctx): OpRecord {
    const { index } = resolveSlide(ctx, op)
    const strokes = reqInkStrokes(op)
    const added = addInk(ctx.opened, index, {
      ...strokes[0]!,
      ...(strokes.length > 1 ? { strokes } : {}),
      picture: reqBytes(op, 'picture'),
    })
    if (!added) throw new GuidedError('op "addInk": the ink could not be written.')
    return { op, created: [added.elementId] }
  },
})

register({
  name: 'setModel3dView',
  validate(op, ctx) {
    const { el } = resolveElement(ctx, op)
    if (el.type !== 'picture' || !el.model3d) {
      throw new GuidedError(`op "setModel3dView": element "${el.id}" is not a 3D model.`)
    }
    for (const axis of ['ax', 'ay', 'az']) requireFinite(op[axis], 'setModel3dView', axis)
    if (op.poster !== undefined) {
      reqBytes(op, 'poster')
      if (typeof op.posterExt !== 'string' || !op.posterExt) {
        throw new GuidedError('op "setModel3dView" needs "posterExt" with "poster".')
      }
    }
  },
  apply(op, ctx): OpRecord {
    const { slide, el } = resolveElement(ctx, op)
    const ok = setModel3dView(ctx.opened, slide, el.id, {
      rot: { ax: Number(op.ax), ay: Number(op.ay), az: Number(op.az) },
      ...(op.poster !== undefined
        ? { poster: { bytes: reqBytes(op, 'poster'), ext: String(op.posterExt) } }
        : {}),
    })
    if (!ok) throw new GuidedError(`op "setModel3dView": element "${el.id}" could not be turned.`)
    return { op }
  },
})

// ── pasteElements (paste / duplicate-in-place share the same core) ──────
register({
  name: 'pasteElements',
  validate(op, ctx) {
    resolveSlide(ctx, op)
    if (!Array.isArray(op.items) || op.items.length === 0) {
      throw new GuidedError('op "pasteElements" needs "items": copied element data.')
    }
    // dx/dy are added to the pasted a:off attributes verbatim (no clamp in the
    // engine) — NaN/Infinity would serialize as x="NaN"/x="Infinity"
    if (
      typeof op.dx !== 'number' ||
      typeof op.dy !== 'number' ||
      !Number.isFinite(op.dx) ||
      !Number.isFinite(op.dy)
    ) {
      throw new GuidedError('op "pasteElements" needs "dx"/"dy": finite EMU offsets.')
    }
    if (op.group) {
      const { index, slide } = resolveSlide(ctx, op)
      const groupId = resolveGroup(op, index, slide.elements)
      if (!canPasteGroupMembers(slide, groupId, op.items as ElementClipboardItem[])) {
        throw new GuidedError(
          `op "pasteElements": the items are not copies of members of group "${groupId}" on this slide. Leave "group" out to paste them on the slide.`,
        )
      }
    }
  },
  apply(op, ctx): OpRecord {
    const { index, slide } = resolveSlide(ctx, op)
    if (op.group) {
      const r = pasteGroupMembers(
        ctx.opened,
        index,
        resolveGroup(op, index, slide.elements),
        op.items as ElementClipboardItem[],
        { dx: op.dx as number, dy: op.dy as number },
      )
      if (!r)
        throw new GuidedError('op "pasteElements": the items could not be pasted in the group.')
      return { op, created: r.elementIds, after: { group: r.groupId } }
    }
    const r = pasteElements(ctx.opened, index, op.items as Parameters<typeof pasteElements>[2], {
      dx: op.dx as number,
      dy: op.dy as number,
    })
    if (!r) throw new GuidedError('op "pasteElements": the clipboard items could not be pasted.')
    return { op, created: r.elementIds }
  },
})
