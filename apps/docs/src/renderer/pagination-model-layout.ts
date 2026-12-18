import type { SectionInfo } from '@genoffice/docx-engine'
import type { ModelBlockPaint } from './editor/model-paint-facts'
import { hasLineNumbering } from './editor/line-numbers'
import { appendTailCuts, buildPageCuts, type PageCutOptions } from './pagination-cuts'
import { documentFlowExtent } from './pagination-flow'
import { MAX_FOLLOW_UP_PASSES } from './pagination-loop'
import {
  measureModelFlow,
  sliceModelFlow,
  type MeasuredModelFlow,
  type ModelFlowSource,
  type PreparedModelWindow,
} from './pagination-model'
import { remeasureModelEdit, sameLayoutValue, type ModelLayoutSeed } from './pagination-model-edit'
import {
  retainPages,
  type RetainedPagePrefix,
  type RetainedPageTail,
} from './pagination-model-tail'
import {
  changedRowFillTables,
  modelRowFills,
  remeasureModelRowFillTables,
  type ModelRowFills,
  type RowFillLayout,
} from './pagination-model-tables'
import { hasRetainedTableTracks } from './pagination-table-tracks'
import { assignSections } from './pagination-sections'
import type { PageNoteItem, SectionGeom, SectionHfHeights, SliceOutputs } from './pagination-types'

export interface ModelPageSettings {
  openingOnly?: boolean
  sections: SectionInfo[]
  geoms: SectionGeom[]
  hfHeights: SectionHfHeights[]
  endnotes: PageNoteItem[]
  noteSeparatorHeight: number
  bottomOverhang: number
  cuts: Omit<PageCutOptions, 'floatSplits'>
}

/** A new set of React callbacks is not a new paper. Compare the actual
 * per-section values consumed by the solver, including the cut callbacks. */
export function sameModelPageSettings(a: ModelPageSettings, b: ModelPageSettings) {
  if (a === b) return true
  const { cuts: ac, ...left } = a
  const { cuts: bc, ...right } = b
  if (ac.evenOddHf !== bc.evenOddHf || !sameLayoutValue(left, right)) return false
  for (let i = 0; i < Math.max(1, a.sections.length, a.geoms.length); i++)
    if (
      ac.titlePgOf?.(i) !== bc.titlePgOf?.(i) ||
      ac.pageNumberFmtOf?.(i) !== bc.pageNumberFmtOf?.(i)
    )
      return false
  return true
}

type CompletedLayout = NonNullable<Awaited<ReturnType<typeof settleModelFlow>>>

/** Each publication belongs to the immutable model and page settings supplied
 * by the caller. Row fill targets are keyed by source position across passes:
 * page coordinates of all later tables may shift after any fill. */
export async function paginateModelDocument(
  source: ModelFlowSource,
  settings: ModelPageSettings,
  reuse?: {
    previous?: ModelLayoutSeed
    /** The caller has verified the previous publication's paper, plans and metadata. */
    completed?: CompletedLayout
    gridEdit?: { index: number; pos: number }
    remember(seed: ModelLayoutSeed): void
  },
  onProgress?: (
    layout: NonNullable<Awaited<ReturnType<typeof settleModelFlow>>>,
    prepared?: PreparedModelWindow,
  ) => void | Promise<void>,
  progress?: { opening?: boolean; retainPaint?: boolean },
) {
  if (hasLineNumbering(settings.sections)) source = { ...source, lineNumbers: true }
  if (progress?.retainPaint) source = { ...source, paint: new Map() }
  const canRetain = reuse && !source.rowFills?.size
  const edit =
    canRetain && reuse.previous
      ? await remeasureModelEdit(source, reuse.previous, reuse.gridEdit)
      : undefined
  if (
    edit?.matching &&
    reuse?.previous?.independentTableFills &&
    reuse.completed?.document === reuse.previous.document &&
    // An unequal-width tail also measures text at an alternative width.
    !settings.geoms.some((geom) => geom.colWidths)
  ) {
    source.signal.throwIfAborted()
    const layout = reuse.completed
    const position = (n: number) => (n > edit.pos ? n + edit.sizeDelta : n)
    const requests = layout.out.lineRequests
    const lineRequests = new Set<CompletedLayout['blocks'][number]>()
    const blocks = layout.blocks.map((block) => {
      const pos = block.sourcePos
      const next =
        pos !== undefined && pos !== position(pos) ? { ...block, sourcePos: position(pos) } : block
      if (requests?.has(block)) lineRequests.add(next)
      return next
    })
    const floats = layout.floats.map((f) => ({ ...f, sourcePos: position(f.sourcePos) }))
    const rowFills = new Map(
      Array.from(layout.rowFills, ([pos, fills]) => [position(pos), fills] as const),
    )
    reuse.remember({
      document: source.doc,
      flow: edit.flow,
      paint: source.paint,
      independentTableFills: true,
    })
    return {
      ...layout,
      document: source.doc,
      paint: undefined,
      blocks,
      floats,
      rowFills,
      retainedTail: undefined,
      retainedPrefix: undefined,
      out: { ...layout.out, lineRequests, fillMs: 0, sliceRunMs: 0 },
    }
  }
  const natural =
    edit?.flow ??
    (await measureModelFlow(
      source,
      onProgress &&
        (async (snapshot, to, prepared) => {
          // Provisional row tracks are local to this prefix. Natural paint
          // remains the input to the final document composition.
          const prefix = { ...source, doc: source.doc.cut(0, to), paint: undefined }
          const layout = await settleModelFlow(
            prefix,
            { ...settings, endnotes: [] },
            snapshot,
            true,
          )
          if (layout)
            await onProgress(
              { ...layout, document: source.doc },
              prepared?.mounted.view.isDestroyed ? undefined : prepared,
            )
        }),
      progress,
    ))
  let independentTableFills = true
  // The caller already matched page geometry, typography, plans and metadata.
  // Keep independent table tracks after a local edit. The table reader checks
  // authored identity, surrounding blocks and fill requests at their new positions.
  const previousRowLayout =
    edit &&
    reuse?.previous?.independentTableFills &&
    reuse.completed?.document === reuse.previous.document &&
    !settings.geoms.some((geom) => geom.colWidths)
      ? reuse.completed
      : undefined
  const range =
    reuse?.gridEdit && previousRowLayout && edit && !source.hasVertical && !settings.endnotes.length
      ? retainPages(
          natural,
          previousRowLayout,
          settings.geoms,
          edit.pos,
          settings.sections,
          source.prepare.sectionAt,
        )
      : undefined
  const trialSource = () => (source.paint ? { ...source, paint: new Map(source.paint) } : source)
  const retained =
    range &&
    (await settleModelFlow(
      trialSource(),
      settings,
      range.flow,
      false,
      undefined,
      previousRowLayout,
      range,
    ))
  const layout =
    retained ??
    (await settleModelFlow(
      trialSource(),
      settings,
      // Capacity-specific samples belong to the settled result, not the natural seed.
      canRetain ? { ...natural, blocks: natural.blocks.map((b) => ({ ...b })) } : natural,
      false,
      () => {
        independentTableFills = false
      },
      previousRowLayout,
    ))
  if (!layout) throw new Error('Page table row heights did not converge')
  if (canRetain)
    reuse.remember({
      document: source.doc,
      flow: natural,
      paint: source.paint,
      ...(independentTableFills && { independentTableFills: true }),
    })
  return layout
}

/** Measure the shortened table with its real surrounding blocks. Then compose
 * only up to its measured rows, resuming from the previous pagination. */
export async function paginateTablePrefix(
  source: ModelFlowSource,
  settings: ModelPageSettings,
  seed: ModelLayoutSeed,
  previous: CompletedLayout,
  grid: {
    index: number
    pos: number
    measuredRows: number
    paintFromBlock: number
    tableBlock: number
  },
) {
  if (seed.flow.floats.some(({ sourcePos }) => sourcePos <= grid.pos)) return
  const paint = new Map<number, ModelBlockPaint>()
  const trial = { ...source, paint }
  const naturalPaint = new Map<number, ModelBlockPaint>()
  const settledPaint = new Map<number, ModelBlockPaint>()
  // Keep just the source positions used to paint the requested papers.
  // The pagination restart still sees the whole preceding geometry.
  for (let i = Math.max(0, grid.paintFromBlock - 1); i < grid.tableBlock; i++) {
    const pos = previous.blocks[i].sourcePos
    if (pos === undefined) continue
    const natural = seed.paint?.get(pos)
    if (natural) naturalPaint.set(pos, natural)
    const settled = previous.paint?.get(pos)
    if (settled) settledPaint.set(pos, settled)
  }
  const edit = await remeasureModelEdit(trial, { ...seed, paint: naturalPaint }, grid)
  if (!edit) return
  const last = edit.flow.blocks.findIndex((block) => block.sourcePos === grid.pos)
  if (last < 0) return
  const blocks = edit.flow.blocks.slice(0, last + 1).map((block) => ({ ...block }))
  const tail = blocks[last]
  if (!hasRetainedTableTracks(tail)) return
  const flow = {
    ...edit.flow,
    blocks,
    floats: [],
    totalHeight: tail.top + (tail.leadFoldPx ?? 0) + tail.domHeight!,
  }
  const prefix = {
    ...previous,
    floats: [],
    blocks: previous.blocks.slice(0, last + 1),
    paint: settledPaint,
  }
  const range = retainPages(
    flow,
    prefix,
    settings.geoms,
    grid.pos,
    settings.sections,
    trial.prepare.sectionAt,
  )
  return settleModelFlow(
    trial,
    { ...settings, endnotes: [] },
    range?.flow ?? flow,
    false,
    undefined,
    previous,
    range,
  )
}

/** Apply the same line and table feedback to an already measured flow. A
 * provisional checkpoint that would require another whole-prefix DOM scan is
 * skipped; the in-progress full measurement keeps its original windows. */
async function settleModelFlow(
  source: ModelFlowSource,
  settings: ModelPageSettings,
  flow: MeasuredModelFlow,
  partial: boolean,
  onFullRemeasure?: () => void,
  previousRowLayout?: RowFillLayout,
  range?: ReturnType<typeof retainPages>,
) {
  let previousFills: ModelRowFills = source.rowFills ?? new Map()
  if (!range && settings.sections.length)
    assignSections(flow.blocks, settings.sections, 0, source.prepare.sectionAt)
  for (let pass = 0; pass <= MAX_FOLLOW_UP_PASSES; pass++) {
    const blocks = flow.blocks.slice()
    const floats = flow.floats.map((box) => ({ ...box }))
    const extent = documentFlowExtent(
      blocks,
      flow.totalHeight,
      floats,
      settings.endnotes,
      settings.noteSeparatorHeight,
      settings.bottomOverhang,
    )
    const out: SliceOutputs = {
      restartPoints: [],
      rowFills: [],
      rowSplits: [],
      floatVShifts: [],
      floatPullUps: [],
      floatCarries: [],
      floatFlows: [],
      floatSplits: [],
      oversizeClips: [],
    }
    const sample = (height: number) =>
      sliceModelFlow(source, blocks, settings.geoms, height, out, range?.range)
    let slices = await sample(extent.height)
    if (range && !range.matches(out.stoppedAtSection)) return
    const reduced = extent.afterFirstSlice(out)
    if (reduced !== undefined) {
      slices = await sample(reduced)
      extent.pull(out)
    }
    const nextFills = modelRowFills(blocks, out.rowFills ?? [])
    const changed = changedRowFillTables(previousFills, nextFills)
    // Only complete inputs are published. A provisional prefix can settle in
    // the compositor, but never mounts a duplicate window for native geometry.
    if (partial && changed.length && !source.tableTracks) return
    source = {
      ...source,
      rowFills: range?.prefixFills.size ? new Map([...range.prefixFills, ...nextFills]) : nextFills,
    }
    const next = changed.length
      ? await remeasureModelRowFillTables(
          source,
          flow,
          changed,
          previousFills,
          previousRowLayout,
          partial ? 'model' : 'native',
        )
      : flow
    source.signal.throwIfAborted()
    if (next === flow) {
      if (out.iterationsCapped) {
        if (partial || range) return
        throw new Error('Page line sampling did not converge')
      }
      const geometry = range
        ? range.join({ blocks, out, rowFills: nextFills, paint: source.paint })
        : { blocks, slices, out, rowFills: nextFills }
      const retainedTail: RetainedPageTail | undefined =
        'retainedTail' in geometry ? geometry.retainedTail : undefined
      const retainedPrefix: RetainedPagePrefix | undefined =
        'retainedPrefix' in geometry ? geometry.retainedPrefix : undefined
      const options = { ...settings.cuts, floatSplits: geometry.out.floatSplits }
      const prefixPages = retainedPrefix?.pages ?? 0
      // The first changed cut needs its preceding page for seam classification.
      const contextPage = Math.max(0, prefixPages - 1)
      const changedCuts = buildPageCuts(
        geometry.blocks,
        geometry.slices.slice(contextPage, retainedTail?.page),
        settings.geoms,
        settings.hfHeights,
        options,
        range?.previousCuts[contextPage - 1],
      )
      const cuts = prefixPages
        ? range!.previousCuts.slice(0, prefixPages).concat(changedCuts.slice(1))
        : changedCuts
      return {
        document: source.doc,
        ...geometry,
        floats,
        ...(!partial && source.paint && { paint: source.paint }),
        ...(retainedTail && { retainedTail }),
        ...(retainedPrefix && { retainedPrefix }),
        cuts: retainedTail
          ? appendTailCuts(
              cuts,
              range!.previousCuts.slice(retainedTail.oldPage),
              retainedTail.shift,
              settings.geoms,
              settings.hfHeights,
              options,
            )
          : cuts,
      }
    }
    previousFills = nextFills
    if (next) flow = next
    else {
      if (partial || range) return
      onFullRemeasure?.()
      source.paint?.clear()
      flow = await measureModelFlow(source)
      if (settings.sections.length)
        assignSections(flow.blocks, settings.sections, 0, source.prepare.sectionAt)
    }
  }
}
