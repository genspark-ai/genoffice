/**
 * Text-family ops (batch 2): setText / setFont / setParagraphFormat, extracted
 * from their IPC handlers. Session/render concerns (autofit resize, RenderSlide
 * rebuilding, undo bookkeeping) stay in the shims; model mutation, link-rel
 * upkeep, superseded-resource cleanup, and level rematerialization live here.
 */
import {
  DEFAULT_FONT_SIZE_PT,
  FONT_SIZE_PT_MIN,
  FONT_SIZE_PT_MAX,
  applyFontSizeStep,
  type FontSizeStep,
} from '../font-size'
import {
  addImageMediaAndRel,
  isSupportedImageExt,
  cleanupSupersededSlideResources,
  DEFAULT_BODY_INSETS,
  ensureRunLinkRels,
  findGroupChild,
  groupMemberXml,
  isConnectorXml,
  materializeSlide,
  patchGroupChildText,
  patchSlideXml,
  diagramLook,
  setElementFont,
  setElementParagraphFormat,
  setGroupChildFont,
  setGroupChildParagraphFormat,
  type OpenedPptx,
  type Slide,
  type ElementFontPatch,
  type Paragraph,
  type ParagraphFormatPatch,
  type TextBody,
  type TextElement,
  resolveSchemePick,
} from '@genoffice/pptx-engine'
import type { EditParagraph } from '../types'
import {
  alignsChanged,
  applyEditParagraphs,
  collectParagraphFormatPatches,
  fontSizeDriftNote,
  levelsChanged,
  type EditParagraphFormatPatch,
} from '../edit-text'
import {
  formatDiagram,
  GuidedError,
  register,
  requireFinite,
  requireHexColor,
  requireSchemeColor,
  requireRunColorSchemes,
  requireLinkTarget,
  resolveDiagram,
  resolveElement,
  resolveGroup,
  resolveGroupChildId,
  resolveSlide,
  type OpRecord,
} from './registry'

function plainText(paragraphs: Paragraph[] | undefined): string {
  if (!paragraphs) return ''
  return paragraphs.map((p) => p.runs.map((r) => r.text).join('')).join('\n')
}

// ── First text on a shape that has no <p:txBody> ────────────────────────
// The engine injects the element into the bytes on write-back; the model side just
// has to describe the body PowerPoint would have created.

/**
 * Only an autoshape gets PowerPoint's centered authoring defaults. A placeholder
 * inherits anchor and alignment from the layout/master — in a survey of 421
 * PowerPoint-authored decks ~90% of placeholders carry neither attribute, so baking
 * them in would override the template. A text box stays top-left.
 */
function isAutoShape(el: TextElement): boolean {
  return el.type === 'shape' && !el.placeholder && !el.txBox
}

/** Insets mirror the parser's <a:bodyPr> defaults, so the live render and the
 *  reopened file agree; the anchor is the vertical half of an autoshape's centering. */
function createTextBody(autoShape: boolean): TextBody {
  return {
    paragraphs: [],
    insets: { ...DEFAULT_BODY_INSETS },
    ...(autoShape ? { anchor: 'middle' as const } : {}),
  }
}

/** Connectors cannot hold text: CT_Connector has no txBody child, so anything typed
 *  into one would be dropped on save (or reopen as a repaired file). */
function refuseConnector(bytes: string, what: string): void {
  if (isConnectorXml(bytes)) {
    throw new GuidedError(`op "setText": ${what} is a connector, which cannot hold text.`)
  }
}

/** Horizontal half of an autoshape's centering; an alignment the caller asked for wins. */
function centerParagraphs(paragraphs: Paragraph[]): void {
  for (const p of paragraphs) if (!p.align) p.align = 'center'
}

/**
 * True when a traced paragraph or run landed at a different index than its source
 * (reordered, split or inserted). The in-place run patch then writes the text into
 * the old run at its new position and keeps that run's attributes, so setText flags
 * the element and save rebuilds the txBody from the traced model runs instead. The
 * flag stays set until the element is reparsed/materialized.
 */
function textMovedInPlace(paragraphs: EditParagraph[]): boolean {
  return paragraphs.some(
    (p, pi) =>
      (p.srcPara != null && p.srcPara !== pi) ||
      p.runs.some((r, ri) => r.srcRun != null && r.srcRun !== ri),
  )
}

// ── setText ─────────────────────────────────────────────────────────────
// Run-level rich-text rebuild (srcPara/srcRun back-tracing preserves unedited
// formatting). Level changes are rematerialized here (they change inherited
// defaults); the record's after.levelDirty tells the shim to skip autofit.
/**
 * Picture-bullet source → media part + slide rel, once per distinct image within a
 * transaction; the engine patch carries only the landed rel.
 */
function requireBulletImageFormat(opName: string, ext: unknown): void {
  if (typeof ext === 'string' && !isSupportedImageExt(ext)) {
    throw new GuidedError(
      `op "${opName}": unsupported picture bullet format ".${ext}" (png/jpg/jpeg/gif/bmp/webp/tif supported).`,
    )
  }
}

function landBulletImage(
  opened: OpenedPptx,
  slide: Slide,
  patch: EditParagraphFormatPatch,
  landed: Map<string, { rid: string; mediaPath: string }>,
  opName: string,
): ParagraphFormatPatch {
  const { bulletImage, ...rest } = patch
  if (!bulletImage || rest.bullet !== 'blip') return rest
  const key = `${bulletImage.ext}|${bulletImage.base64}`
  let added = landed.get(key)
  if (!added) {
    const r = addImageMediaAndRel(
      opened,
      slide,
      Buffer.from(bulletImage.base64, 'base64'),
      bulletImage.ext,
    )
    if (!r) {
      throw new GuidedError(
        `op "${opName}": unsupported picture bullet format ".${bulletImage.ext}".`,
      )
    }
    added = r
    landed.set(key, added)
  }
  return { ...rest, bulletBlip: { mediaRef: added.mediaPath, blipEmbedId: added.rid } }
}

register({
  name: 'setText',
  validate(op, ctx) {
    if (!Array.isArray(op.paragraphs)) {
      throw new GuidedError('op "setText" needs "paragraphs": an EditParagraph array.')
    }
    for (const p of op.paragraphs as Array<{
      runs?: Array<{ link?: unknown }>
      bullet?: unknown
      bulletImage?: { ext?: unknown }
    }>) {
      for (const r of p?.runs ?? []) {
        if (r && r.link !== undefined) requireLinkTarget('setText', r.link, 'runs[].link')
      }
      if (p?.bullet === 'blip') requireBulletImageFormat('setText', p.bulletImage?.ext)
    }
    requireRunColorSchemes(op.paragraphs, 'setText')
    if (op.group) {
      const { index, slide } = resolveSlide(ctx, op)
      resolveGroup(op, index, slide.elements)
      return
    }
    resolveElement(ctx, op, { types: ['text', 'shape'], allowPart: true })
  },
  apply(op, ctx): OpRecord {
    const paragraphs = op.paragraphs as EditParagraph[]
    const { index, slide } = resolveSlide(ctx, op, { allowPart: true })
    if (op.group) {
      const groupId = resolveGroup(op, index, slide.elements)
      const id = resolveGroupChildId(slide, groupId, String(op.target?.el ?? ''))
      const found = findGroupChild(slide, groupId, id)
      const child = found?.child
      if (!child || (child.type !== 'text' && child.type !== 'shape')) {
        throw new GuidedError(`op "setText": no text child "${id}" in group "${groupId}".`)
      }
      const textChild = child as TextElement
      const freshBody = !textChild.text
      let autoShape = false
      if (freshBody) {
        refuseConnector(groupMemberXml(found!.grp, found!.chain) ?? '', `group child "${id}"`)
        autoShape = isAutoShape(textChild)
        textChild.text = createTextBody(autoShape)
      }
      const childBody = textChild.text!
      const previousXml = patchSlideXml(slide)
      const before = plainText(childBody.paragraphs)
      const oldParas = childBody.paragraphs
      childBody.paragraphs = applyEditParagraphs(oldParas, paragraphs)
      // a changed alignment rebuilds the body too: the run patch leaves pPr as it was
      if (textMovedInPlace(paragraphs) || (!freshBody && alignsChanged(oldParas, paragraphs))) {
        textChild.textMoved = true
      }
      const note = freshBody
        ? undefined
        : fontSizeDriftNote(oldParas, paragraphs, childBody.paragraphs)
      if (autoShape) centerParagraphs(childBody.paragraphs)
      ensureRunLinkRels(ctx.opened, index, childBody.paragraphs)
      if (!patchGroupChildText(slide, groupId, textChild)) {
        // Executor snapshot rollback restores the already-mutated model
        throw new GuidedError(
          `op "setText": the child slice for "${id}" could not be located inside group "${groupId}".`,
        )
      }
      const landed = new Map<string, { rid: string; mediaPath: string }>()
      for (const { index: pi, patch } of collectParagraphFormatPatches(paragraphs)) {
        const fmt = landBulletImage(ctx.opened, slide, patch, landed, 'setText')
        setGroupChildParagraphFormat(slide, groupId, id, fmt, [pi])
      }
      cleanupSupersededSlideResources(ctx.opened, slide, previousXml, patchSlideXml(slide))
      return { op, before, after: { levelDirty: false, note } }
    }
    const { el } = resolveElement(ctx, op, { types: ['text', 'shape'], allowPart: true })
    const te = el as TextElement
    const freshBody = !te.text
    let autoShape = false
    if (freshBody) {
      refuseConnector(te.anchor.originalXml, `element "${te.id}"`)
      autoShape = isAutoShape(te)
      te.text = createTextBody(autoShape)
    }
    const body = te.text!
    const previousXml = patchSlideXml(slide)
    const before = plainText(body.paragraphs)
    const levelDirty = levelsChanged(body.paragraphs, paragraphs)
    const oldParas = body.paragraphs
    body.paragraphs = applyEditParagraphs(oldParas, paragraphs)
    // a changed alignment rebuilds the body too: the run patch leaves pPr as it was
    if (textMovedInPlace(paragraphs) || (!freshBody && alignsChanged(oldParas, paragraphs))) {
      te.textMoved = true
    }
    const note = freshBody ? undefined : fontSizeDriftNote(oldParas, paragraphs, body.paragraphs)
    if (autoShape) centerParagraphs(body.paragraphs)
    // Link rels and level rematerialization are deck-slide concerns (rels live on
    // the slide part; levels resolve against the chrome being edited) — skip on parts
    if (index >= 0) ensureRunLinkRels(ctx.opened, index, body.paragraphs)
    te.dirty = true
    const landed = new Map<string, { rid: string; mediaPath: string }>()
    for (const { index: pi, patch } of collectParagraphFormatPatches(paragraphs)) {
      const fmt = landBulletImage(ctx.opened, slide, patch, landed, 'setText')
      setElementParagraphFormat(slide, te.id, fmt, [pi])
    }
    cleanupSupersededSlideResources(ctx.opened, slide, previousXml, patchSlideXml(slide))
    if (levelDirty && index >= 0) {
      // Level changes affect inheritance (font size/bullet/indent take master defaults by lvl); bake into bytes then reparse
      te.dirtyPPr = { ...te.dirtyPPr, level: true, indents: true }
      materializeSlide(ctx.opened, index)
    }
    return { op, before, after: { levelDirty, note } }
  },
})

/** ST_TextUnderlineType, without "none" (the underline flag turns it off) */
const UNDERLINE_STYLES = new Set([
  'words',
  'sng',
  'dbl',
  'heavy',
  'dotted',
  'dottedHeavy',
  'dash',
  'dashHeavy',
  'dashLong',
  'dashLongHeavy',
  'dotDash',
  'dotDashHeavy',
  'dotDotDash',
  'dotDotDashHeavy',
  'wavy',
  'wavyHeavy',
  'wavyDbl',
])

const isLanguageTag = (value: unknown): value is string =>
  typeof value === 'string' && /^[A-Za-z]{2,3}(?:-[A-Za-z0-9]{2,8})*$/.test(value)

// ── setFont ─────────────────────────────────────────────────────────────
// Wholesale font/format change on one element (text/shape/table); the engine
// decides acceptance so semantics can't drift from the legacy handler. Multi-
// element selections are N ops in one per_op transaction (shim).
register({
  name: 'setFont',
  validate(op, ctx) {
    if (typeof op.font !== 'object' || op.font === null) {
      throw new GuidedError('op "setFont" needs "font": an ElementFontPatch object.')
    }
    const font = op.font as {
      color?: unknown
      colorScheme?: unknown
      fontSizePt?: unknown
      fontSizeStep?: unknown
      cap?: unknown
      letterSpacingPt?: unknown
      kernPt?: unknown
      underlineStyle?: unknown
      underlineColor?: unknown
      strikeStyle?: unknown
      baselinePct?: unknown
      eaFontFamily?: unknown
      lang?: unknown
      noProof?: unknown
      outline?: { color?: unknown; widthEmu?: unknown } | null
    }
    if (font.colorScheme !== undefined) {
      requireSchemeColor(font.colorScheme, 'setFont', 'font.colorScheme')
      if (font.color !== undefined) {
        throw new GuidedError(
          'op "setFont": pass "font.color" or "font.colorScheme", not both; a theme color\'s shade is worked out from the slide\'s theme.',
        )
      }
    }
    if (font.color !== undefined) requireHexColor(font.color, 'setFont', 'font.color')
    if (font.cap !== undefined && !['none', 'small', 'all'].includes(font.cap as string)) {
      throw new GuidedError('op "setFont": "font.cap" must be "none", "small" or "all".')
    }
    if (font.underlineStyle !== undefined && !UNDERLINE_STYLES.has(font.underlineStyle as string)) {
      throw new GuidedError(
        'op "setFont": "font.underlineStyle" must be an a:rPr u value (sng, dbl, heavy, dotted, dash, dashLong, dotDash, dotDotDash, wavy, …).',
      )
    }
    if (font.underlineColor !== undefined && font.underlineColor !== null)
      requireHexColor(font.underlineColor, 'setFont', 'font.underlineColor')
    if (
      font.strikeStyle !== undefined &&
      font.strikeStyle !== 'sngStrike' &&
      font.strikeStyle !== 'dblStrike'
    ) {
      throw new GuidedError('op "setFont": "font.strikeStyle" must be "sngStrike" or "dblStrike".')
    }
    if (font.baselinePct !== undefined) {
      requireFinite(font.baselinePct, 'setFont', 'font.baselinePct')
      if (Math.abs(font.baselinePct as number) > 100) {
        throw new GuidedError('op "setFont": "font.baselinePct" must be -100..100 (percent).')
      }
    }
    if (
      font.eaFontFamily !== undefined &&
      (typeof font.eaFontFamily !== 'string' || !font.eaFontFamily.trim())
    ) {
      throw new GuidedError('op "setFont": "font.eaFontFamily" must be a font name.')
    }
    if (font.lang !== undefined && !isLanguageTag(font.lang)) {
      throw new GuidedError('op "setFont": "font.lang" must be a language tag such as "en-US".')
    }
    if (font.noProof !== undefined && typeof font.noProof !== 'boolean') {
      throw new GuidedError('op "setFont": "font.noProof" must be true or false.')
    }
    if (font.letterSpacingPt !== undefined) {
      requireFinite(font.letterSpacingPt, 'setFont', 'font.letterSpacingPt')
      // ST_TextPoint
      if (Math.abs(font.letterSpacingPt as number) > 4000) {
        throw new GuidedError('op "setFont": "font.letterSpacingPt" must be -4000..4000 (points).')
      }
    }
    if (font.kernPt !== undefined) {
      requireFinite(font.kernPt, 'setFont', 'font.kernPt')
      // ST_TextNonNegativePoint
      if ((font.kernPt as number) < 0 || (font.kernPt as number) > 4000) {
        throw new GuidedError('op "setFont": "font.kernPt" must be 0..4000 (points; 0 = off).')
      }
    }
    if (font.outline) {
      if (font.outline.color !== undefined)
        requireHexColor(font.outline.color, 'setFont', 'font.outline.color')
      if (font.outline.widthEmu !== undefined)
        requireFinite(font.outline.widthEmu, 'setFont', 'font.outline.widthEmu')
    }
    if (font.fontSizePt !== undefined) {
      requireFinite(font.fontSizePt, 'setFont', 'font.fontSizePt')
      if (font.fontSizePt < FONT_SIZE_PT_MIN || font.fontSizePt > FONT_SIZE_PT_MAX) {
        throw new GuidedError(
          `op "setFont": "font.fontSizePt" must be ${FONT_SIZE_PT_MIN}..${FONT_SIZE_PT_MAX} (points).`,
        )
      }
    }
    if (font.fontSizeStep !== undefined) {
      const step = font.fontSizeStep as Partial<FontSizeStep> | null
      if (
        font.fontSizePt !== undefined ||
        !step ||
        (step.dir !== 1 && step.dir !== -1) ||
        (step.mode !== 'ladder' && step.mode !== 'point')
      ) {
        throw new GuidedError(
          'op "setFont": "font.fontSizeStep" must be { dir: 1 | -1, mode: "ladder" | "point" } and cannot be combined with "font.fontSizePt".',
        )
      }
    }
    if (op.group) {
      const { index, slide } = resolveSlide(ctx, op)
      resolveGroup(op, index, slide.elements)
      return
    }
    const picked = resolveDiagram(ctx, op)
    if (picked) {
      // A font op may carry a whole dialog's worth of settings. It is taken only when every one
      // of them is something a diagram's text takes or asks for nothing; anything else, a
      // setting this list does not know included, refuses the op before anything is written.
      const now = diagramLook(picked.el).text
      const f = op.font as Record<string, unknown>
      const taken = (): boolean => true
      const unset = (v: unknown): boolean =>
        v === null || v === false || v === 0 || v === '' || v === 'none'
      const carried = new Map<string, (v: unknown) => boolean>([
        ['bold', taken],
        ['italic', taken],
        ['underline', taken],
        ['color', taken],
        ['colorScheme', taken],
        ['fontFamily', taken],
        ['fontSizePt', (v) => Math.abs((v as number) - (now.fontSizePt ?? (v as number))) <= 0.01],
        // the Font dialog sends a plain underline as on, with the single style beside it
        ['underlineStyle', (v) => unset(v) || (v === 'sng' && f.underline === true)],
        ...[
          'strike',
          'cap',
          'letterSpacingPt',
          'baselinePct',
          'underlineColor',
          'strikeStyle',
          'eaFontFamily',
          'outline',
          'shadow',
          'glow',
          'reflection',
        ].map((key): [string, (v: unknown) => boolean] => [key, unset]),
      ])
      const other = Object.entries(f).some(
        ([key, v]) => v !== undefined && !(carried.get(key)?.(v) ?? false),
      )
      if (other) {
        throw new GuidedError(
          `op "setFont": the text of a diagram takes bold, italic, underline, colour and font, for all of it at once; its size is the layout's.`,
        )
      }
      return
    }
    resolveElement(ctx, op)
  },
  apply(op, ctx): OpRecord {
    const { fontSizeStep, ...picked } = op.font as ElementFontPatch & {
      fontSizeStep?: FontSizeStep
    }
    const font: ElementFontPatch = picked.colorScheme
      ? {
          ...picked,
          color: resolveSchemePick(
            ctx.opened.archive,
            resolveSlide(ctx, op).slide,
            picked.colorScheme,
          ),
        }
      : picked
    const diagram = resolveDiagram(ctx, op)
    if (diagram) {
      // what the runs of its points can say; the size is the layout's, which fits the text
      const text = {
        ...(font.bold !== undefined ? { bold: font.bold } : {}),
        ...(font.italic !== undefined ? { italic: font.italic } : {}),
        ...(font.underline !== undefined ? { underline: font.underline } : {}),
        ...(font.color !== undefined ? { color: font.color } : {}),
        ...(font.fontFamily ? { fontFamily: font.fontFamily } : {}),
      }
      if (!Object.keys(text).length || !formatDiagram(ctx, op, diagram, { text })) {
        throw new GuidedError(
          `op "setFont": diagram "${diagram.el.id}" already shows this. Nothing was changed.`,
        )
      }
      return { op, after: op.font }
    }
    const sizeMap = fontSizeStep
      ? (pt: number | undefined) => applyFontSizeStep(pt ?? DEFAULT_FONT_SIZE_PT, fontSizeStep)
      : undefined
    const { index, slide } = resolveSlide(ctx, op)
    let id = String(op.target?.el ?? '')
    let ok: boolean
    if (op.group) {
      const groupId = resolveGroup(op, index, slide.elements)
      id = resolveGroupChildId(slide, groupId, id)
      ok = setGroupChildFont(slide, groupId, id, font, sizeMap)
    } else {
      id = resolveElement(ctx, op).el.id
      const cells = Array.isArray(op.cells)
        ? (op.cells as Array<{ row: number; col: number }>)
        : undefined
      ok = setElementFont(slide, id, font, sizeMap, cells)
    }
    if (!ok) {
      throw new GuidedError(`op "setFont": element "${id}" has no editable text to format.`)
    }
    return { op, after: op.font }
  },
})

// ── setParagraphFormat ──────────────────────────────────────────────────
register({
  name: 'setParagraphFormat',
  validate(op, ctx) {
    if (typeof op.format !== 'object' || op.format === null) {
      throw new GuidedError(
        'op "setParagraphFormat" needs "format": a ParagraphFormatPatch object.',
      )
    }
    const fmt = op.format as Record<string, unknown>
    // schema ranges: ST_TextSpacingPercent / ST_TextSpacingPoint / ST_TextBulletSizePercent / ST_TextMargin
    const ranges: Record<string, [number, number]> = {
      lineSpacingPct: [0, 13200],
      spaceBeforePt: [0, 1584],
      spaceAfterPt: [0, 1584],
      bulletSizePct: [25, 400],
      bulletHangEmu: [0, 51206400],
      lineSpacingPt: [0, 1584],
      marLEmu: [0, 51206400],
      indentEmu: [-51206400, 51206400],
    }
    for (const [field, [min, max]] of Object.entries(ranges)) {
      if (fmt[field] !== undefined) {
        requireFinite(fmt[field], 'setParagraphFormat', `format.${field}`)
        const v = fmt[field] as number
        if (v < min || v > max) {
          throw new GuidedError(
            `op "setParagraphFormat": "format.${field}" must be ${min}..${max}.`,
          )
        }
      }
    }
    if (fmt.bulletColor !== undefined) {
      requireHexColor(fmt.bulletColor, 'setParagraphFormat', 'format.bulletColor')
    }
    for (const field of ['bulletChar', 'bulletFont', 'numType']) {
      if (fmt[field] !== undefined && typeof fmt[field] !== 'string') {
        throw new GuidedError(`op "setParagraphFormat": "format.${field}" must be a string.`)
      }
    }
    if (fmt.startAt !== undefined) {
      requireFinite(fmt.startAt, 'setParagraphFormat', 'format.startAt')
      if ((fmt.startAt as number) < 1 || !Number.isInteger(fmt.startAt)) {
        throw new GuidedError('op "setParagraphFormat": "format.startAt" must be an integer >= 1.')
      }
    }
    if (fmt.bullet === 'blip') {
      const img = fmt.bulletImage as { base64?: unknown; ext?: unknown } | undefined
      if (typeof img?.base64 !== 'string' || typeof img.ext !== 'string') {
        throw new GuidedError(
          'op "setParagraphFormat": bullet "blip" needs "format.bulletImage": { base64, ext }.',
        )
      }
      requireBulletImageFormat('setParagraphFormat', img.ext)
    }
    if (fmt.rtl !== undefined && typeof fmt.rtl !== 'boolean') {
      throw new GuidedError('op "setParagraphFormat": "format.rtl" must be a boolean.')
    }
    if (op.group) {
      const { index, slide } = resolveSlide(ctx, op)
      resolveGroup(op, index, slide.elements)
      return
    }
    resolveElement(ctx, op)
  },
  apply(op, ctx): OpRecord {
    const { index, slide } = resolveSlide(ctx, op)
    const format = landBulletImage(
      ctx.opened,
      slide,
      op.format as EditParagraphFormatPatch,
      new Map(),
      'setParagraphFormat',
    )
    let id = String(op.target?.el ?? '')
    let ok: boolean
    if (op.group) {
      const groupId = resolveGroup(op, index, slide.elements)
      id = resolveGroupChildId(slide, groupId, id)
      ok = setGroupChildParagraphFormat(slide, groupId, id, format)
    } else {
      id = resolveElement(ctx, op).el.id
      const cells = Array.isArray(op.cells)
        ? (op.cells as Array<{ row: number; col: number }>)
        : undefined
      ok = setElementParagraphFormat(slide, id, format, undefined, cells)
    }
    if (!ok) {
      throw new GuidedError(`op "setParagraphFormat": element "${id}" has no paragraphs to format.`)
    }
    return { op, after: format }
  },
})
