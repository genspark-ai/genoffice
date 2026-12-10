/**
 * Canonical edit-op registry — the first slice of the unified write contract:
 * the model is the executor's private property, the op is the public contract.
 * Every op supplies plan-time validation and an apply that mutates the engine
 * model and returns a before/after record for the transaction journal.
 *
 * Guided errors are a contract, not a style choice: validation failures must
 * state what is wrong AND what to do (available ids included) — models
 * self-correct from "no element X on slide N. Available: [...]" but
 * blind-retry a bare failure.
 *
 * Addressing is transitional: { slide: index, el: parse-time element id }.
 * Durable identity (a16:creationId) is the separate step-0 line; the envelope
 * shape stays the same when it lands.
 *
 * Master/layout chrome shares this vocabulary: element ops that only mutate
 * the slide model accept target.part instead of target.slide, resolved
 * through a per-transaction parse cache; the executor serializes touched
 * parts back once per transaction (the flush also re-materializes every deck
 * slide, because slides resolve inherited styles against the chrome).
 */
import { NAMED_ACTIONS, LINKABLE_SCHEME_SLOTS } from '@genoffice/pptx-engine'
import {
  cNvPrIdsInXml,
  elementDurableId,
  elementSpid,
  findGroupMember,
  groupChildDurableId,
  listMasterParts,
  pageMasterPath,
  matchesElementRef,
  diagramNodeLook,
  parseMasterPart,
  setDiagramFormat,
  setDiagramNodeFormat,
  slideDurableId,
  type DiagramFormatPatch,
} from '@genoffice/pptx-engine'
export { elementDurableId, matchesElementRef, slideDurableId }
import type { OpenedPptx, PassthroughElement, Slide, SlideElement } from '@genoffice/pptx-engine'

export class GuidedError extends Error {}

/** Color payloads go straight into srgbClr @val after a '#' strip — anything
    but 6/8 hex digits produces schema-invalid XML PowerPoint flags for repair. */
export function requireHexColor(value: unknown, opName: string, field: string): void {
  if (typeof value !== 'string' || !/^#?[0-9A-Fa-f]{6}(?:[0-9A-Fa-f]{2})?$/.test(value.trim())) {
    throw new GuidedError(
      `op "${opName}": "${field}" must be a hex color "#RRGGBB" (or "#RRGGBBAA"), got ${JSON.stringify(value)}.`,
    )
  }
}

/** A theme-linked color pick: a slot from the engine's allow-list plus optional
    whole-number shade modifiers 0..100000. The engine's writer owns the allow-list
    and the range rules; this surfaces its refusal as a guided plan-time error. */
export function requireSchemeColor(value: unknown, opName: string, field: string): void {
  if (typeof value !== 'object' || value === null || Array.isArray(value)) {
    throw new GuidedError(
      `op "${opName}": "${field}" must be { scheme, lumMod?, lumOff? } (a theme slot and optional 0..100000 modifiers).`,
    )
  }
  const spec = value as { scheme?: unknown; lumMod?: unknown; lumOff?: unknown; color?: unknown }
  if (spec.color !== undefined) {
    throw new GuidedError(
      `op "${opName}": "${field}" takes no "color": the shade is worked out from the slide's theme.`,
    )
  }
  if (!(LINKABLE_SCHEME_SLOTS as readonly unknown[]).includes(spec.scheme)) {
    throw new GuidedError(
      `op "${opName}": "${field}.scheme" must be one of ${LINKABLE_SCHEME_SLOTS.join(', ')}, got ${JSON.stringify(spec.scheme)}.`,
    )
  }
  for (const mod of ['lumMod', 'lumOff'] as const) {
    const v = spec[mod]
    if (v !== undefined && (typeof v !== 'number' || !Number.isInteger(v) || v < 0 || v > 100000)) {
      throw new GuidedError(`op "${opName}": "${field}.${mod}" must be a whole number 0..100000.`)
    }
  }
}

/** Each run's `colorScheme` in EditParagraphs, checked like a setFont theme pick. */
export function requireRunColorSchemes(paragraphs: unknown, opName: string): void {
  if (!Array.isArray(paragraphs)) return
  for (const p of paragraphs as Array<{ runs?: Array<{ colorScheme?: unknown }> }>) {
    for (const r of p?.runs ?? []) {
      if (r?.colorScheme !== undefined)
        requireSchemeColor(r.colorScheme, opName, 'runs[].colorScheme')
    }
  }
}

/** XML 1.0 forbids C0 controls (minus tab/LF/CR), U+FFFE/FFFF and lone
    surrogates even when escaped — one such byte makes the saved part
    unparseable and PowerPoint offers repair. */
// eslint-disable-next-line no-control-regex -- the forbidden chars are the subject
const XML_INVALID_RE = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]|\p{Cs}/u

/** Reject XML-forbidden characters in any string field of the op, at plan
    time: text payloads flow into XML verbatim (modulo entity escaping), and
    PDF-extracted text routinely carries \u000B. Scanned centrally so every
    op — current and future — is covered. */
export function assertXmlSafeStrings(op: Op): void {
  const walk = (value: unknown, path: string): void => {
    if (typeof value === 'string') {
      if (XML_INVALID_RE.test(value)) {
        throw new GuidedError(
          `op "${op.op}": "${path}" contains characters XML 1.0 forbids (control chars like \\u000B or a lone surrogate) — ` +
            `strip them first (PDF-extracted text often carries \\u000B; replace it with \\n).`,
        )
      }
      return
    }
    if (Array.isArray(value)) {
      value.forEach((v, i) => walk(v, `${path}[${i}]`))
      return
    }
    if (value && typeof value === 'object' && !ArrayBuffer.isView(value)) {
      for (const [k, v] of Object.entries(value)) walk(v, path ? `${path}.${k}` : k)
    }
  }
  for (const [k, v] of Object.entries(op)) {
    if (k !== 'op') walk(v, k)
  }
}

/** Numeric payloads written into XML attributes: NaN/Infinity would serialize verbatim. */
export function requireFinite(
  value: unknown,
  opName: string,
  field: string,
): asserts value is number {
  if (typeof value !== 'number' || !Number.isFinite(value)) {
    throw new GuidedError(`op "${opName}": "${field}" must be a finite number.`)
  }
}

const DATA_URL_EXT: Record<string, string> = {
  'image/png': 'png',
  'image/jpeg': 'jpg',
  'image/gif': 'gif',
  'image/bmp': 'bmp',
  'image/webp': 'webp',
  'image/tiff': 'tif',
  'video/mp4': 'mp4',
  'video/quicktime': 'mov',
  'video/webm': 'webm',
  'audio/mpeg': 'mp3',
  'audio/wav': 'wav',
  'audio/mp4': 'm4a',
}

/** File extension implied by a data URL's mime type, or null. */
export function dataUrlExt(value: unknown): string | null {
  if (typeof value !== 'string' || !value.startsWith('data:')) return null
  const semi = value.indexOf(';')
  const comma = value.indexOf(',')
  const end = semi > 0 && (comma < 0 || semi < comma) ? semi : comma
  if (end < 0) return null
  return DATA_URL_EXT[value.slice(5, end)] ?? null
}

/**
 * Media bytes arrive as Uint8Array from in-process callers, or as a base64 /
 * data-URL string from JSON surfaces — the AI tool channel cannot carry
 * binary, so without string support these ops are unreachable for the model.
 */
export function coerceBytes(value: unknown, opName: string, field: string): Uint8Array {
  if (value instanceof Uint8Array && value.length > 0) return value
  if (typeof value === 'string' && value) {
    const b64 = (value.startsWith('data:') ? value.slice(value.indexOf(',') + 1) : value).replace(
      /\s+/g,
      '',
    )
    if (/^[A-Za-z0-9+/]+={0,2}$/.test(b64)) {
      const buf = Buffer.from(b64, 'base64')
      if (buf.length > 0) return new Uint8Array(buf)
    }
  }
  throw new GuidedError(
    `op "${opName}" needs "${field}": image/media bytes (base64 string, data URL, or Uint8Array).`,
  )
}

export function requireGradientStops(stops: unknown, opName: string): void {
  if (!Array.isArray(stops) || stops.length < 2) {
    throw new GuidedError(`op "${opName}": a gradient needs "stops": at least two {pos, color}.`)
  }
  for (const s of stops as Array<{ pos?: unknown; color?: unknown }>) {
    requireFinite(s?.pos, opName, 'stops[].pos')
    if (s.pos < 0 || s.pos > 1) {
      throw new GuidedError(`op "${opName}": "stops[].pos" must be a fraction 0..1.`)
    }
    requireHexColor(s?.color, opName, 'stops[].color')
  }
}

export interface OpTarget {
  /** 0-based slide index, or the durable slide id ("s_<n>", from the part path — save never renames slide parts) */
  slide?: number | string
  /** master/layout part path ("ppt/slideMasters/slideMaster1.xml") — the op edits deck chrome instead of a slide */
  part?: string
  /** element id within the slide: the parse-time id or the durable id ("e_<guid8>" from a16:creationId, falling back to "e_<cNvPr id>" — both live in the file bytes and survive save→reopen/reparse) */
  el?: string
}

export interface Op {
  op: string
  target?: OpTarget
  [key: string]: unknown
}

/** One executed op with captured before/after — inverse ops derive from this. */
export interface OpRecord {
  op: Op
  before?: unknown
  after?: unknown
  /** ids minted by additive ops */
  created?: string[]
  /** Durable id of the slide the op acted on, stamped by the executor at apply
      time — post-txn consumers must use this, not target.slide: a numeric index
      drifts once a later structural op (delete/move/duplicate) shifts pages. */
  slideId?: string
}

export interface OpContext {
  opened: OpenedPptx
  /** Per-transaction parse cache for part-addressed (master/layout) targets. */
  parts: Map<string, Slide>
  /** Parts resolved during apply; the executor flushes these back to entries once per transaction. */
  touchedParts: Set<string>
}

export interface OpDef {
  name: string
  /** Plan-time validation; throws GuidedError. Runs against the pre-transaction state. */
  validate(op: Op, ctx: OpContext): void
  /** Execution; mutates the model and returns the record. Throws GuidedError on failure. */
  apply(op: Op, ctx: OpContext): OpRecord
}

const REGISTRY = new Map<string, OpDef>()

export function register(def: OpDef): void {
  REGISTRY.set(def.name, def)
}

export function lookup(name: string): OpDef {
  const def = REGISTRY.get(name)
  if (!def) {
    throw new GuidedError(
      `unknown op "${name}". Supported ops: [${[...REGISTRY.keys()].join(', ')}].`,
    )
  }
  return def
}

export function opNames(): string[] {
  return [...REGISTRY.keys()]
}

// ── target resolution (guided) ──────────────────────────────────────────

function resolvePart(ctx: OpContext, op: Op, part: string): Slide {
  let slide = ctx.parts.get(part)
  if (!slide) {
    // slide masters and layouts, then the notes and handout masters the deck has
    const known = [
      ...listMasterParts(ctx.opened.archive).map((p) => p.partPath),
      ...(['notes', 'handout'] as const)
        .map((kind) => pageMasterPath(ctx.opened.archive, kind))
        .filter((p): p is string => !!p),
    ]
    if (!known.includes(part)) {
      throw new GuidedError(
        `op "${op.op}": no master/layout part "${part}". Available: [${known.join(', ')}].`,
      )
    }
    const parsed = parseMasterPart(ctx.opened.archive, part)
    if (!parsed) {
      throw new GuidedError(`op "${op.op}": part "${part}" could not be parsed.`)
    }
    slide = parsed
    ctx.parts.set(part, slide)
  }
  ctx.touchedParts.add(part)
  return slide
}

export interface ResolveOpts {
  types?: SlideElement['type'][]
  /** Ops that only mutate the slide model may opt in to master/layout part targets. */
  allowPart?: boolean
}

export function resolveSlide(
  ctx: OpContext,
  op: Op,
  opts: ResolveOpts = {},
): { index: number; slide: Slide } {
  const part = op.target?.part
  if (typeof part === 'string' && part) {
    if (!opts.allowPart) {
      throw new GuidedError(
        `op "${op.op}" cannot target a master/layout part — address a slide via target.slide.`,
      )
    }
    return { index: -1, slide: resolvePart(ctx, op, part) }
  }
  const ref = op.target?.slide
  const slides = ctx.opened.deck.slides
  if (typeof ref === 'string') {
    const index = slides.findIndex((s) => slideDurableId(s) === ref)
    if (index < 0) {
      throw new GuidedError(
        `op "${op.op}": no slide "${ref}". Available: [${slides.map(slideDurableId).join(', ')}].`,
      )
    }
    return { index, slide: slides[index]! }
  }
  if (typeof ref !== 'number') {
    throw new GuidedError(
      `op "${op.op}" needs target.slide (a 0-based index or a durable "s_<n>" id; this deck has ${slides.length} slide(s)).`,
    )
  }
  const slide = slides[ref]
  if (!slide) {
    throw new GuidedError(
      `op "${op.op}": slide index ${ref} is out of range (0-${slides.length - 1}).`,
    )
  }
  return { index: ref, slide }
}

export function resolveElement(
  ctx: OpContext,
  op: Op,
  opts: ResolveOpts = {},
): { index: number; slide: Slide; el: SlideElement } {
  const { index, slide } = resolveSlide(ctx, op, opts)
  const where = op.target?.part ? `part "${op.target.part}"` : `slide ${index}`
  const id = op.target?.el
  if (typeof id !== 'string' || !id) {
    throw new GuidedError(`op "${op.op}" needs target.el (an element id on ${where}).`)
  }
  const el = slide.elements.find((x) => matchesElementRef(x, id))
  if (!el) {
    const available = slide.elements
      .map((x) => {
        const durable = elementDurableId(x)
        return durable ? `${x.id} (${durable})` : x.id
      })
      .join(', ')
    throw new GuidedError(
      `op "${op.op}": no element "${id}" on ${where}. Available: [${available}].`,
    )
  }
  if (opts.types && !opts.types.includes(el.type)) {
    throw new GuidedError(
      `op "${op.op}" targets a ${el.type} element — it only works on ${opts.types.join('/')} elements.`,
    )
  }
  return { index, slide, el }
}

/**
 * The target when it is a real diagram in one of this app's layouts: a format op
 * on it is laid on the diagram's own parts, for every step at once. Null for any
 * other element, which the op then resolves as it always did.
 */
export function resolveDiagram(
  ctx: OpContext,
  op: Op,
): { index: number; el: PassthroughElement } | null {
  if (op.group || op.target?.part) return null
  const { index, slide } = resolveSlide(ctx, op)
  const id = op.target?.el
  const el = typeof id === 'string' ? slide.elements.find((x) => matchesElementRef(x, id)) : null
  return el?.type === 'passthrough' && el.diagram && !el.diagram.textOnly ? { index, el } : null
}

/**
 * A format pick on a diagram: on the one item `op.node` names (indexes from the top), else
 * on every item at once. False when nothing changed.
 */
export function formatDiagram(
  ctx: OpContext,
  op: Op,
  diagram: { index: number; el: PassthroughElement },
  patch: DiagramFormatPatch,
): boolean {
  if (op.node === undefined)
    return setDiagramFormat(ctx.opened, diagram.index, diagram.el.id, patch)
  const path = op.node
  if (!Array.isArray(path) || !path.length || !path.every((i) => Number.isInteger(i) && i >= 0)) {
    throw new GuidedError(
      `op "${op.op}": "node" is the place of one item of the diagram as indexes from the top, e.g. [1] or [1, 0]; leave it out for every item.`,
    )
  }
  if (patch.fill || patch.lineColor) {
    const look = diagramNodeLook(ctx.opened, diagram.index, diagram.el.id, path as number[])
    if (look && !look.hasShape) {
      throw new GuidedError(
        `op "${op.op}": that item of the diagram has no shape of its own to fill or outline; it is text in the shape of the item above it.`,
      )
    }
  }
  return setDiagramNodeFormat(ctx.opened, diagram.index, diagram.el.id, path as number[], patch)
}

/** Group ops carry the group's top-level id (parse-time or durable); returns the
    parse-time id the engine matches, with a guided listing on a miss. */
export function resolveGroup(op: Op, slideIdx: number, groups: SlideElement[]): string {
  const groupId = op.group
  if (typeof groupId !== 'string' || !groupId) {
    throw new GuidedError(`op "${op.op}": "group" must be the group element's id.`)
  }
  const grp = groups.find((g) => g.type === 'group' && matchesElementRef(g, groupId))
  if (!grp) {
    const available = groups
      .filter((g) => g.type === 'group')
      .map((g) => {
        const durable = elementDurableId(g)
        return durable ? `${g.id} (${durable})` : g.id
      })
    throw new GuidedError(
      `op "${op.op}": no group "${groupId}" on slide ${slideIdx}. Available groups: [${available.join(', ')}].`,
    )
  }
  return grp.id
}

/** Group-member references may be durable too: translate to the member's parse-time
    id (what the engine matches) by walking the group's members, through the groups
    inside it. Unknown refs pass through unchanged — the engine call then fails with
    its own guided error. */
export function resolveGroupChildId(slide: Slide, groupId: string, ref: string): string {
  const grp = slide.elements.find((x) => x.id === groupId && x.type === 'group')
  const find = (children: SlideElement[] | undefined): SlideElement | undefined => {
    for (const c of children ?? []) {
      if (
        c.id === ref ||
        (grp && groupChildDurableId(grp, c) === ref) ||
        // nvId form: what children showed before creationId continuity landed
        elementDurableId(c) === ref
      )
        return c
      const below = find((c as { children?: SlideElement[] }).children)
      if (below) return below
    }
    return undefined
  }
  const child = find((grp as { children?: SlideElement[] } | undefined)?.children)
  return child ? child.id : ref
}

/**
 * The shape id an animation names for an object: a top-level element, or with `group`
 * (the top-level group's id) a member of that group at any depth. A member the model
 * leaves out because it is hidden is named `nv:<cNvPr id>`, as the Selection Pane does.
 */
export function resolveAnimTarget(
  slide: Slide,
  ref: string,
  group?: string,
): { spid: number; el: SlideElement | null } | null {
  if (!group) {
    const el = slide.elements.find((x) => matchesElementRef(x, ref))
    const spid = el ? elementSpid(el) : null
    return el && spid != null ? { spid, el } : null
  }
  const grp = slide.elements.find((g) => g.type === 'group' && matchesElementRef(g, group))
  if (!grp) return null
  const el = findGroupMember(slide, grp.id, resolveGroupChildId(slide, grp.id, ref))?.chain.at(-1)
  if (el?.nvId != null) return { spid: Number(el.nvId), el }
  const held = /^nv:(\d+)$/.exec(ref)
  if (!held || Number(held[1]) === elementSpid(grp)) return null
  const spid = Number(held[1])
  return cNvPrIdsInXml(grp.anchor.originalXml).has(spid) ? { spid, el: null } : null
}

/** A `link` value: url / slide / named show action, or null to remove. */
export function requireLinkTarget(opName: string, link: unknown, field = 'link'): void {
  if (link === null) return
  const l = link as
    { kind?: unknown; url?: unknown; slideIndex?: unknown; action?: unknown } | undefined
  const usage = `op "${opName}" "${field}" must be {kind:"url",url}, {kind:"slide",slideIndex}, {kind:"action",action} or null.`
  if (!l || typeof l !== 'object') throw new GuidedError(usage)
  if (l.kind === 'url') {
    if (typeof l.url !== 'string' || !l.url) throw new GuidedError(usage)
  } else if (l.kind === 'slide') {
    if (!Number.isInteger(l.slideIndex) || (l.slideIndex as number) < 0)
      throw new GuidedError(usage)
  } else if (l.kind === 'action') {
    if (!(NAMED_ACTIONS as readonly unknown[]).includes(l.action)) {
      throw new GuidedError(
        `op "${opName}" "${field}.action" must be one of ${NAMED_ACTIONS.join(', ')} (got ${JSON.stringify(l.action)}).`,
      )
    }
  } else throw new GuidedError(usage)
}
