/**
 * Transaction executor: plan-then-execute with snapshot rollback (semantics
 * modeled on genpptx's production-proven ops executor).
 *
 * - the WHOLE batch is validated first (plan); dryRun returns the plan and
 *   touches nothing;
 * - atomic (default): snapshot → apply all → any failure restores the snapshot,
 *   the deck is untouched and the failure carries a guided error;
 * - per_op: each op applies independently; a failed op is restored to the
 *   state before it, failures are collected per index, successes stay.
 *
 * Snapshots clone the slides deep and the archive entry map shallow — entry
 * buffers are replaced wholesale, never mutated (the same invariant the
 * app's undo history relies on). After a rollback opened.deck.slides holds a
 * cloned slide instance for element ops (or a new array for structural ops);
 * callers re-resolve the slide after the transaction.
 * Electron-free by design: callable from any executor that holds an OpenedPptx,
 * and testable in plain Node.
 */
import {
  connectorGlue,
  ensureCreationId,
  followConnectors,
  holdLockedPaths,
  lockedPathOrigins,
  materializeSlide,
  patchSlideXml,
  syncDiagramFrames,
  type ConnectorGlue,
  type OpenedPptx,
  type Slide,
} from '@genoffice/pptx-engine'
import { opUsage } from '../op-docs'
import {
  assertXmlSafeStrings,
  GuidedError,
  lookup,
  resolveElement,
  resolveSlide,
  slideDurableId,
  type Op,
  type OpRecord,
  type OpContext,
} from './registry'
import { normalizeLengthUnits } from './units'

/** Resolve the slide the op is about to act on and stamp its durable id onto the
    record. Pre-apply resolution against the live mid-txn state is the truth; a
    numeric target.slide re-resolved after the txn drifts once a later structural
    op shifts pages. Best-effort: part-targeted / deck-level ops carry no stamp. */
function applyStamped(op: Op, ctx: OpContext): OpRecord {
  let slideId: string | undefined
  let glued: { path: string; glue: ConnectorGlue } | undefined
  if (!op.target?.part && op.target?.slide != null) {
    try {
      const { slide } = resolveSlide(ctx, op)
      slideId = slideDurableId(slide)
      const glue = connectorGlue(slide)
      if (glue) glued = { path: slide.path, glue }
    } catch {
      // Non-standard slide addressing (op-specific semantics): leave unstamped.
    }
  }
  const rec = lookup(op.op).apply(op, ctx)
  // whatever the op moved, resized, turned, flipped or removed, glued connectors follow within it
  if (glued) {
    const slide = ctx.opened.deck.slides.find((s) => s.path === glued.path)
    if (slide) followConnectors(slide, glued.glue)
  }
  return slideId ? { ...rec, slideId } : rec
}

export interface TxnRequest {
  /** atomic: all-or-nothing (default). per_op: independent, failures skip. */
  isolation?: 'atomic' | 'per_op'
  /** Validate and return the plan without touching the deck. */
  dryRun?: boolean
  /**
   * Live parsed parts keyed by part path: part-addressed ops mutate THESE
   * objects (parse-time ids stay stable for the caller's render state) and
   * the flush serializes them. Mutations to seeded objects are not
   * snapshot-restored on rollback — seed only single-op transactions whose
   * ops validate before mutating.
   */
  parts?: Map<string, Slide>
  ops: Op[]
}

export interface OpFailure {
  index: number
  op: Op
  /** Guided error: states what failed AND how to fix it. */
  error: string
}

export interface TxnResult {
  applied: boolean
  dryRun?: boolean
  records?: OpRecord[]
  /** dry-run: the validated plan, one line per op */
  plan?: string[]
  failures?: OpFailure[]
}

interface Snapshot {
  slides: OpenedPptx['deck']['slides']
  entries: Map<string, unknown>
  size: OpenedPptx['deck']['size']
}

function takeSnapshot(opened: OpenedPptx): Snapshot {
  return {
    slides: structuredClone(opened.deck.slides),
    entries: new Map(opened.archive.entries as Map<string, unknown>),
    size: { ...opened.deck.size },
  }
}

function restoreSnapshot(opened: OpenedPptx, snap: Snapshot): void {
  opened.deck.slides = snap.slides
  opened.deck.size = snap.size
  const entries = opened.archive.entries as Map<string, unknown>
  entries.clear()
  for (const [k, v] of snap.entries) entries.set(k, v)
}

const STRUCTURAL_OR_DECK_OPS = new Set([
  // Structural (affects slide order or count in opened.deck.slides)
  'deleteSlide',
  'duplicateSlide',
  'addBlankSlide',
  'addSlideWithLayout',
  'pasteSlide',
  'insertSlidePptx',
  'moveSlide',
  // Deck-level (affects deck.size, entire deck, or sections)
  'setSlideSize',
  'findReplace',
  'applyHeaderFooter',
  'applyTheme',
  'replaceFont',
  'setThemeColors',
  'setShowSetup',
  'setCustomShows',
  'setMasterPlaceholder',
  'applyPageHeaderFooter',
  'setHandoutSetup',
  'setViewSettings',
  'setPartGuides',
  'setProperties',
  'setReadOnlyRecommended',
  'setTransitionSound',
  'setSections',
  'addSection',
  'renameSection',
  'removeSection',
  'moveSection',
])

interface Checkpoint {
  targetSlide?: { index: number; slide: Slide }
  fullSnap?: Snapshot
  touched: Set<string>
  parts: Map<string, Slide>
  entries: Map<string, unknown>
  size: OpenedPptx['deck']['size']
}

/** per_op: the state one op may change. Element-level ops snapshot only the
    target slide to avoid O(ops × deck size) cloning overhead; structural or
    deck-level ops fall back to a full deck snapshot. Parts an earlier op already
    edited are copied (their edits live only in the parse cache until the flush);
    seeded parts stay the caller's objects and are left alone. */
function takeCheckpoint(
  opened: OpenedPptx,
  ctx: OpContext,
  seeded: Set<string>,
  op: Op,
): Checkpoint {
  const parts = new Map<string, Slide>()
  for (const part of ctx.touchedParts) {
    const slide = ctx.parts.get(part)
    if (slide && !seeded.has(part)) parts.set(part, structuredClone(slide))
  }

  const touched = new Set(ctx.touchedParts)
  const entries = new Map(opened.archive.entries as Map<string, unknown>)
  const size = { ...opened.deck.size }

  if (STRUCTURAL_OR_DECK_OPS.has(op.op)) {
    return { fullSnap: takeSnapshot(opened), touched, parts, entries, size }
  }

  if (!op.target?.part && op.target?.slide != null) {
    try {
      const { slide, index } = resolveSlide(ctx, op)
      return {
        targetSlide: { index, slide: structuredClone(slide) },
        touched,
        parts,
        entries,
        size,
      }
    } catch {
      return { fullSnap: takeSnapshot(opened), touched, parts, entries, size }
    }
  }

  return { touched, parts, entries, size }
}

function restoreCheckpoint(
  opened: OpenedPptx,
  ctx: OpContext,
  seeded: Set<string>,
  cp: Checkpoint,
): void {
  if (cp.fullSnap) {
    restoreSnapshot(opened, cp.fullSnap)
  } else {
    if (cp.targetSlide) {
      opened.deck.slides[cp.targetSlide.index] = cp.targetSlide.slide
    }
    opened.deck.size = cp.size
    const entries = opened.archive.entries as Map<string, unknown>
    entries.clear()
    for (const [k, v] of cp.entries) entries.set(k, v)
  }

  for (const part of ctx.touchedParts) {
    if (seeded.has(part)) continue
    const copy = cp.parts.get(part)
    if (copy) ctx.parts.set(part, copy)
    else ctx.parts.delete(part)
  }
  ctx.touchedParts.clear()
  for (const part of cp.touched) ctx.touchedParts.add(part)
}

function planLine(i: number, op: Op): string {
  const t = op.target ? ` s${op.target.slide}${op.target.el ? `/${op.target.el}` : ''}` : ''
  return `[${i}] ${op.op}${t}`
}

function message(e: unknown): string {
  return e instanceof Error ? e.message : String(e)
}

/**
 * Progressive identity hardening for foreign decks: any element an op just
 * rewrote gets an a16:creationId minted into its bytes if it lacks one
 * (idempotent), so its durable id upgrades from the cNvPr fallback to a GUID
 * that survives renumbering. The executor is the single write gateway, which
 * makes this the one choke point; untouched elements keep their exact bytes.
 * Deleted targets and group children (no top-level byte slice) resolve-fail
 * and are skipped. Part-addressed targets harden too — their bytes flush with
 * the part at transaction end.
 */
function hardenTargetIdentity(op: Op, ctx: OpContext): void {
  if (typeof op.target?.el !== 'string') return
  try {
    ensureCreationId(resolveElement(ctx, op, { allowPart: true }).el)
  } catch {
    /* nothing to harden */
  }
}

/** Guided errors teach the exact signature on first contact: a failing op's
    message carries its one-line usage, so the model needs no resident field
    reference — the vocabulary in the tool description plus this is enough. */
function withUsage(op: Op, msg: string): string {
  const usage = op && typeof op.op === 'string' ? opUsage(op.op) : undefined
  return usage ? `${msg}\n${usage}` : msg
}

/** Serialize part-addressed (master/layout) edits back to entries — once per
    transaction — then re-materialize every deck slide: slides resolve
    inherited styles against the chrome, so their models are stale after it
    changes. Rolled-back transactions never reach this (mutations lived only
    in the discarded parse cache). */
function flushTouchedParts(opened: OpenedPptx, ctx: OpContext): void {
  if (ctx.touchedParts.size === 0) return
  const entries = opened.archive.entries as Map<string, unknown>
  for (const part of ctx.touchedParts) {
    const slide = ctx.parts.get(part)
    if (slide) entries.set(part, Buffer.from(patchSlideXml(slide), 'utf8'))
  }
  for (let i = 0; i < opened.deck.slides.length; i++) materializeSlide(opened, i)
}

export function runTxn(opened: OpenedPptx, req: TxnRequest): TxnResult {
  if (!Array.isArray(req.ops) || req.ops.length === 0) {
    return {
      applied: false,
      failures: [{ index: 0, op: { op: '(none)' }, error: 'ops must be a non-empty array.' }],
    }
  }
  const ctx: OpContext = { opened, parts: new Map(req.parts ?? []), touchedParts: new Set() }
  const isolation = req.isolation ?? 'atomic'

  // ── plan: validate everything up front (against the pre-transaction state) ──
  const plan: string[] = []
  const planFailures: OpFailure[] = []
  req.ops.forEach((op, i) => {
    try {
      if (typeof op !== 'object' || op === null || typeof op.op !== 'string') {
        throw new GuidedError('each op must be an object with an "op" name field.')
      }
      assertXmlSafeStrings(op)
      normalizeLengthUnits(op)
      lookup(op.op).validate(op, ctx)
      plan.push(planLine(i, op))
    } catch (e) {
      planFailures.push({ index: i, op, error: withUsage(op, message(e)) })
    }
  })

  if (req.dryRun) {
    return {
      applied: false,
      dryRun: true,
      plan,
      ...(planFailures.length ? { failures: planFailures } : {}),
    }
  }
  if (isolation === 'atomic' && planFailures.length) {
    return {
      applied: false,
      failures: planFailures.map((f) => ({
        ...f,
        error: `${f.error} Nothing was applied (atomic) — fix this op and resend the whole transaction.`,
      })),
    }
  }

  // ── execute ──
  // Parts resolved during validation were not mutated; only apply-phase
  // resolutions may dirty them, so the flush set starts clean here.
  ctx.touchedParts.clear()
  const origins = lockedPathOrigins(opened.deck.slides)
  if (isolation === 'atomic') {
    const snap = takeSnapshot(opened)
    const records: OpRecord[] = []
    for (const [i, op] of req.ops.entries()) {
      try {
        records.push(applyStamped(op, ctx))
        hardenTargetIdentity(op, ctx)
      } catch (e) {
        restoreSnapshot(opened, snap)
        return {
          applied: false,
          failures: [
            {
              index: i,
              op,
              error: withUsage(
                op,
                `${message(e)} Nothing was applied (atomic) — fix this op and resend the whole transaction.`,
              ),
            },
          ],
        }
      }
    }
    flushTouchedParts(opened, ctx)
    syncDiagramFrames(opened)
    holdLockedPaths(opened.deck.slides, origins, opened.deck.size)
    return { applied: true, records }
  }

  const seeded = new Set(req.parts?.keys())
  const records: OpRecord[] = []
  const failures: OpFailure[] = [...planFailures]
  const failedIdx = new Set(planFailures.map((f) => f.index))
  for (const [i, op] of req.ops.entries()) {
    if (failedIdx.has(i)) continue
    const checkpoint = takeCheckpoint(opened, ctx, seeded, op)
    try {
      records.push(applyStamped(op, ctx))
      hardenTargetIdentity(op, ctx)
    } catch (e) {
      restoreCheckpoint(opened, ctx, seeded, checkpoint)
      failures.push({ index: i, op, error: withUsage(op, message(e)) })
    }
  }
  if (records.length > 0) {
    flushTouchedParts(opened, ctx)
    // whatever op changed a diagram's frame, the diagram is laid out for it before the edit is over
    syncDiagramFrames(opened)
    holdLockedPaths(opened.deck.slides, origins, opened.deck.size)
  }
  failures.sort((a, b) => a.index - b.index)
  return {
    applied: records.length > 0,
    records,
    ...(failures.length ? { failures } : {}),
  }
}
