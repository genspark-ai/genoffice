/**
 * Pure mapping logic for slides:edit-text: paragraph/run structures sent by the editor -> model
 * paragraphs. Paragraphs/runs trace back to the original paragraph/run via the source indices the
 * editor returns (srcPara/srcRun) — splitting, inserting, or deleting paragraphs no longer shifts
 * by position (when the browser splits a div on Enter, the data attributes are copied along, so
 * both halves inherit from the same source); the ...oldRun
 * spread preserves fields the editor cannot express
 * (letterSpacing/field/outline, and hyperlinks whose rId didn't resolve).
 */
import {
  encodeRunLink,
  schemeClrNodeXml,
  setRunEaFont,
  setRunLang,
  type Paragraph,
  type ParagraphFormatPatch,
  type TextRun,
} from '@genoffice/pptx-engine'
import { equationRun, pastedEquation } from './equation-run'
import type { EditParagraph } from './types'

/** Normalize a color to 6-digit uppercase hex (strip #/alpha), for comparison. */
function hex6(c?: string): string | undefined {
  return c?.replace(/^#/, '').slice(0, 6).toUpperCase()
}

/**
 * Font-name normalization (for comparison): the editor returns the first entry of the display
 * font stack (the English name from konva-adapter FONT_STACK); treat it as the same font as the
 * Chinese name in the model, so runs whose font was not changed are not misjudged as changed and
 * lose their latin/ea preservation markers.
 */
const FONT_ALIAS: Record<string, string> = {
  微软雅黑: 'microsoft yahei',
  苹方: 'pingfang sc',
  宋体: 'simsun',
  黑体: 'simhei',
  楷体: 'kaiti',
  仿宋: 'fangsong',
  等线: 'dengxian',
}
function fontKey(name?: string): string | undefined {
  if (!name) return undefined
  return FONT_ALIAS[name] ?? name.toLowerCase()
}

/**
 * The old paragraph an edited paragraph is rebuilt from: its traced source, or
 * the paragraph at the same position. Untraced paragraphs past the end
 * (programmatic callers — the AI tools and scripts — send plain text with no
 * source indices) continue the last old paragraph, so a list that grows by two
 * items keeps its bullet, level and spacing instead of falling back to defaults.
 */
function templateParagraph(
  oldParas: Paragraph[],
  p: EditParagraph,
  pi: number,
): Paragraph | undefined {
  if (p.srcPara != null) return oldParas[p.srcPara]
  return oldParas[pi] ?? oldParas[oldParas.length - 1]
}

/**
 * The run carrying the most text — the paragraph's body, whose formatting a
 * plain rewrite continues. Dynamic fields and hyperlinks never qualify: those
 * properties are the identity of the old text (a slide number PowerPoint
 * recomputes on open, a link target), not formatting, and plain replacement
 * text must not become a live field or a link. A paragraph made only of such
 * runs yields nothing and the caller falls back to positional matching.
 */
function dominantRun(runs: TextRun[]): TextRun | undefined {
  let best: TextRun | undefined
  for (const run of runs) {
    if (run.field || run.hyperlink || run.hyperlinkRId || run.hyperlinkAction) continue
    if (!best || run.text.length > best.text.length) best = run
  }
  return best
}

const FIELD_ID_RE = /^\{[0-9A-Fa-f]{8}(?:-[0-9A-Fa-f]{4}){3}-[0-9A-Fa-f]{12}\}$/

/**
 * Whether the old paragraph still has the words the editor was opened with: the slide can change
 * while it is open. Fields and equations show what the file does not say.
 */
function sameWords(old: Paragraph, p: EditParagraph): boolean {
  const words = (texts: string[]) => texts.join('').replace(/\s+/g, '')
  return (
    words(old.runs.map((r) => (r.field || r.rawXml ? '' : r.text))) ===
    words(p.runs.map((r) => (r.field || r.equation || r.equationXml ? '' : r.text)))
  )
}

export function applyEditParagraphs(oldParas: Paragraph[], edited: EditParagraph[]): Paragraph[] {
  // a field copied in the editor arrives twice: the copy is a field of its own
  const fieldIds = new Set<string>()
  // the ids of the fields that stay where they were: a copy pasted beside one takes none of them
  const own = new Set(
    edited.flatMap((p, pi) => {
      const runs = templateParagraph(oldParas, p, pi)?.runs
      return p.runs.flatMap((r) => (r.field && r.srcRun != null && runs?.[r.srcRun]?.fieldId) || [])
    }),
  )
  return edited.map((p, pi) => {
    const oldPara = templateParagraph(oldParas, p, pi)
    // what the editor shows (a rounded size, a space with no glyph) is not what the file says
    if (p.untouched && oldPara && sameWords(oldPara, p)) {
      for (const r of oldPara.runs) if (r.fieldId) fieldIds.add(r.fieldId)
      return oldPara
    }
    // An untraced single run replacing a mixed paragraph ("Label: text" with a
    // bold label) takes the formatting of the run that carried the text, not
    // the first run's — a rewrite of the whole paragraph is not a rewrite of
    // its label. Traced runs and positional multi-run edits are unaffected.
    const collapsed =
      p.runs.length === 1 && p.runs[0]!.srcRun == null && (oldPara?.runs.length ?? 0) > 1
        ? dominantRun(oldPara!.runs)
        : undefined
    // the runs up to the first one that came, went or moved are still the file's own
    const intact = oldPara === oldParas[pi] ? (oldPara?.keptRuns ?? oldPara?.runs.length ?? 0) : 0
    const newLevel = p.level != null && p.level !== (oldPara?.level ?? 0)
    const moved = p.runs.findIndex((r, ri) => ri >= intact || (r.srcRun ?? ri) !== ri)
    // the fields this edit accounts for itself, by the run each came from
    const keptFields = new Set(
      p.runs.filter((r) => r.field && r.srcRun != null).map((r) => r.srcRun),
    )
    return {
      ...oldPara, // keep unedited paragraph attributes such as bullet/level/line spacing
      keptRuns: moved < 0 ? undefined : moved,
      runs: p.runs.map((r, ri) => {
        let oldRun =
          r.srcRun != null
            ? oldPara?.runs[r.srcRun]
            : (collapsed ?? oldPara?.runs[ri] ?? oldPara?.runs[0])
        // Text pasted beside a field has no run of its own and can fall on the field's
        // place: it takes the field's look, and is not a second copy of the field.
        if (
          r.srcRun == null &&
          r.field === undefined &&
          oldRun?.field &&
          keptFields.has(oldPara!.runs.indexOf(oldRun))
        ) {
          const { field: _field, fieldId: _fieldId, fieldCopied: _copied, ...look } = oldRun
          oldRun = look
        }
        // An equation the editor sends back as it was is the run it was: the editor shows
        // it as a picture and cannot restyle it, and what it reads off that picture's
        // span (a resolved colour, a rounded size) must not reach the math's a:rPr.
        if (
          r.srcRun != null &&
          oldRun?.rawXml &&
          !r.equation &&
          (r.equationXml ? r.equationXml === oldRun.rawXml : r.text === oldRun.text)
        ) {
          return { ...oldRun }
        }
        const merged = {
          ...oldRun,
          text: r.text,
          bold: r.bold ?? oldRun?.bold,
          italic: r.italic ?? oldRun?.italic,
          underline: r.underline ?? oldRun?.underline,
          strike: r.strike ?? oldRun?.strike,
          fontSize: r.fontSize ?? oldRun?.fontSize,
          fontFamily: r.fontFamily ?? oldRun?.fontFamily,
          color: r.color ?? oldRun?.color,
          // three states, like `link` above: absent keeps the original mark, an
          // empty string or null clears it, a string withholds under that name
          redact: r.redact === undefined ? oldRun?.redact : r.redact || undefined,
        }
        // Super/subscript: the editor can only express three states — super/sub/none
        // (±30/-25/0) — so detect changes by sign; a different magnitude with the same sign
        // counts as unchanged (preserving exact original values like 40%)
        if (r.baseline != null && Math.sign(r.baseline) !== Math.sign(oldRun?.baseline ?? 0)) {
          if (r.baseline === 0) delete merged.baseline
          else merged.baseline = r.baseline
        }
        if (merged.strike === false) delete merged.strikeStyle
        // The offset the reader typed, as typed: it wins over the sign-only reading above
        if (r.baselinePct !== undefined && r.baselinePct !== (oldRun?.baseline ?? 0)) {
          if (r.baselinePct) merged.baseline = r.baselinePct
          else if (oldRun?.baseline != null) merged.baseline = 0
          else delete merged.baseline
        }
        if (r.cap !== undefined && r.cap !== (oldRun?.cap ?? 'none')) {
          merged.capExplicit = r.cap
          if (r.cap === 'none') delete merged.cap
          else merged.cap = r.cap
        }
        if (
          r.letterSpacing !== undefined &&
          r.letterSpacing !== (oldRun?.letterSpacing ?? oldRun?.letterSpacingInherited ?? 0)
        ) {
          merged.letterSpacing = r.letterSpacing
        }
        if (r.kern !== undefined && r.kern !== oldRun?.kern) merged.kern = r.kern
        if (
          r.strikeStyle !== undefined &&
          merged.strike &&
          r.strikeStyle !== (oldRun?.strike ? (oldRun.strikeStyle ?? 'sngStrike') : undefined)
        )
          merged.strikeStyle = r.strikeStyle
        if (r.field === null) {
          delete merged.field
          delete merged.fieldId
          delete merged.fieldCopied
        } else if (r.field) {
          // the editor shows what the field reads now; the file keeps what it cached
          if (oldRun?.field === r.field) merged.text = oldRun.text
          // a field pasted from other text keeps the id it was copied with, as in PowerPoint
          else if (r.fieldId && FIELD_ID_RE.test(r.fieldId) && !own.has(r.fieldId)) {
            merged.fieldId = r.fieldId
            merged.fieldCopied = true
          } else {
            delete merged.fieldId
            delete merged.fieldCopied
          }
          merged.field = r.field
        }
        if (merged.fieldId) {
          if (fieldIds.has(merged.fieldId)) {
            delete merged.fieldId
            delete merged.fieldCopied
          } else fieldIds.add(merged.fieldId)
        }
        if (merged.rawXml && merged.text !== oldRun?.text) delete merged.rawXml
        if (!r.equation && r.equationXml) {
          // the equation the run already was stays byte for byte; any other is the one pasted
          const pasted = r.equationXml === oldRun?.rawXml ? oldRun : pastedEquation(r.equationXml)
          if (pasted) {
            merged.text = pasted.text
            merged.rawXml = pasted.rawXml!
          }
        }
        if (r.equation) {
          // inside a line unless it is the whole paragraph
          const eq = equationRun(r.equation, p.runs.length === 1)
          merged.text = eq.text
          merged.rawXml = eq.rawXml
        }
        // The editor always returns the resolved display color; treat it as an explicit color
        // only if the user actually changed it (clear colorFollowsTheme, persist as srgbClr),
        // otherwise keep the theme linkage
        if (r.color != null && hex6(r.color) !== hex6(oldRun?.color)) {
          delete merged.colorFollowsTheme
          delete merged.colorInherited
          delete merged.colorNodeXml
        }
        if (r.colorScheme) {
          delete merged.colorFollowsTheme
          delete merged.colorInherited
          merged.colorNodeXml = schemeClrNodeXml(r.colorScheme)
        }
        // Same for fonts: only clear the latin/ea preservation markers on a real change
        // (otherwise the original dual-font/theme references are written back as-is)
        if (r.fontFamily != null && fontKey(r.fontFamily) !== fontKey(oldRun?.fontFamily)) {
          delete merged.latinFont
          delete merged.eaFont
          delete merged.fontImplicit
        }
        // After removing underline, re-enabling starts fresh with sng;
        // do not revive the old style
        if (merged.underline === false) delete merged.underlineStyle
        // Explicit underline toggle beats hlink-derived styling
        if (r.underline != null && r.underline !== oldRun?.underline) {
          delete merged.underlineImplicit
        }
        // A real un-underline/un-strike must survive a rebuild as an explicit
        // "none" override (see buildRPrAttrs); the editor returns resolved
        // booleans, so compare like bold does — unchanged values keep bytes.
        // A link-derived underline (underlineImplicit) never had a u attr, so
        // dropping it via unlink keeps omitting u; but un-underlining a run
        // that KEEPS its link must bake u="none" in, or the reparse re-derives
        // the link underline and the removal never sticks (r202)
        const keepsLink =
          r.link !== undefined
            ? !!r.link
            : oldRun?.hyperlink !== undefined || oldRun?.hyperlinkRId !== undefined
        if (
          r.underline != null &&
          (!oldRun?.underlineImplicit || keepsLink) &&
          r.underline !== (oldRun?.underline ?? false)
        ) {
          if (r.underline) delete merged.underlineExplicitNone
          else merged.underlineExplicitNone = true
        }
        if (r.strike != null && r.strike !== (oldRun?.strike ?? false)) {
          if (r.strike) delete merged.strikeExplicitNone
          else merged.strikeExplicitNone = true
        }
        if (
          r.underlineStyle !== undefined &&
          merged.underline &&
          r.underlineStyle !== (oldRun?.underline ? (oldRun.underlineStyle ?? 'sng') : undefined)
        ) {
          merged.underlineStyle = r.underlineStyle
          delete merged.underlineImplicit
          delete merged.underlineExplicitNone
        }
        // Underline colour: as the editor states it ('' = the text's own), gone with the underline
        const underlineColor = merged.underline
          ? r.underlineColor === undefined
            ? oldRun?.underlineColor
            : r.underlineColor || undefined
          : undefined
        if (hex6(underlineColor) !== hex6(oldRun?.underlineColor)) {
          if (underlineColor) merged.underlineColor = `#${hex6(underlineColor)}`
          else delete merged.underlineColor
          merged.underlineColorDirty = true
        }
        if (r.lang && r.lang !== oldRun?.lang) setRunLang(merged as TextRun, r.lang)
        if (r.noProof !== undefined && r.noProof !== (oldRun?.noProof ?? false))
          merged.noProof = r.noProof
        if (r.eaFont && r.eaFont !== oldRun?.eaFont) {
          setRunEaFont(
            merged as TextRun,
            r.eaFont,
            r.fontFamily != null && fontKey(r.fontFamily) !== fontKey(oldRun?.fontFamily),
          )
        }
        // Hyperlink (r.link === undefined keeps the old link — see EditRun.link): the DOM
        // round-trips resolvable links, so compare against the resolved old value; a link the
        // DOM couldn't express (unresolvable/action-only rId, i.e. no oldRun.hyperlink) is
        // preserved verbatim by the ...oldRun spread instead
        const newLink = r.link ? encodeRunLink(r.link) : undefined
        if (
          r.link !== undefined &&
          newLink !== oldRun?.hyperlink &&
          (newLink || oldRun?.hyperlink)
        ) {
          if (newLink) {
            merged.hyperlink = newLink
            // Stale relationship: ensureRunLinkRels allocates a fresh rId before write-back
            delete merged.hyperlinkRId
            delete merged.hyperlinkAction
            delete merged.hyperlinkTooltip
          } else {
            delete merged.hyperlink
            delete merged.hyperlinkRId
            delete merged.hyperlinkAction
            delete merged.hyperlinkTooltip
            // Removing a link drops its derived underline (PowerPoint behavior)
            if (merged.underlineImplicit) {
              merged.underline = false
              delete merged.underlineImplicit
              delete merged.underlineStyle
            }
          }
        }
        // Font size, same as color/font: only clear the inheritance marker on a real change
        // (otherwise the rebuild writes no sz, keeping the master linkage)
        if (r.fontSize != null && r.fontSize !== oldRun?.fontSize) {
          delete merged.fontSizeImplicit
        }
        // Bold/italic: the editor always returns the resolved booleans; an unchanged
        // value keeps the implicit marker so the rebuild writes no b/i attribute
        if (r.bold != null && r.bold !== (oldRun?.bold ?? false)) delete merged.boldImplicit
        if (r.italic != null && r.italic !== (oldRun?.italic ?? false)) delete merged.italicImplicit
        return merged
      }),
      align: p.align ?? oldPara?.align,
      // Indent level: returned by the editor after Tab adjustment; 0 resets to the default
      // (lvl attribute removed). For a paragraph with its own bullet (explicit marL + hanging
      // indent), the left indent steps with the level; inherited indents are re-resolved by
      // materialize
      ...(newLevel
        ? {
            level: p.level || undefined,
            ...(oldPara?.pPrExplicit?.marL && oldPara.indent != null && oldPara.indent < 0
              ? { marL: -oldPara.indent * (p.level! + 1) }
              : {}),
          }
        : {}),
      // Only mark alignment explicit on a real change (the editor always returns the computed
      // display value; untouched paragraphs keep inheriting)
      ...(p.align != null && oldPara && p.align !== oldPara.align
        ? { pPrExplicit: { ...oldPara.pPrExplicit, align: true } }
        : {}),
    }
  })
}

/** Engine patch plus the picture-bullet source the op layer lands as a media part first */
export type EditParagraphFormatPatch = ParagraphFormatPatch & {
  bulletImage?: { base64: string; ext: string }
}

/**
 * Per-paragraph format marks set by the editor (bullets/line spacing/paragraph spacing on the
 * selection) → engine paragraph-format patches, keyed by the edited paragraph index.
 * The caller applies each through setElementParagraphFormat(…, [index]) so the pPr surgery only
 * touches the marked paragraphs.
 */
export function collectParagraphFormatPatches(
  edited: EditParagraph[],
): Array<{ index: number; patch: EditParagraphFormatPatch }> {
  const out: Array<{ index: number; patch: EditParagraphFormatPatch }> = []
  edited.forEach((p, i) => {
    const patch: EditParagraphFormatPatch = {
      ...(p.bullet
        ? {
            bullet: p.bullet,
            ...(p.bullet === 'char' && p.bulletChar ? { bulletChar: p.bulletChar } : {}),
            ...(p.bullet === 'char' && p.bulletChar && p.bulletFont
              ? { bulletFont: p.bulletFont }
              : {}),
            ...(p.bullet === 'blip' && p.bulletImage ? { bulletImage: p.bulletImage } : {}),
          }
        : {}),
      ...(p.numType != null && p.bullet !== 'char' && p.bullet !== 'blip'
        ? { numType: p.numType }
        : {}),
      ...(p.startAt != null && p.bullet !== 'char' && p.bullet !== 'blip'
        ? { startAt: p.startAt }
        : {}),
      ...(p.lineSpacingPct != null ? { lineSpacingPct: p.lineSpacingPct } : {}),
      ...(p.lineSpacingPt != null ? { lineSpacingPt: p.lineSpacingPt } : {}),
      ...(p.marLEmu != null ? { marLEmu: p.marLEmu } : {}),
      ...(p.indentEmu != null ? { indentEmu: p.indentEmu } : {}),
      ...(p.spaceBeforePt != null ? { spaceBeforePt: p.spaceBeforePt } : {}),
      ...(p.spaceAfterPt != null ? { spaceAfterPt: p.spaceAfterPt } : {}),
      ...(p.rtl != null ? { rtl: p.rtl } : {}),
    }
    if (Object.keys(patch).length) out.push({ index: i, patch })
  })
  return out
}

/** Whether the edited result differs from the original paragraphs in level (caller uses this to materialize). */
export function levelsChanged(oldParas: Paragraph[], edited: EditParagraph[]): boolean {
  return edited.some((p, pi) => {
    if (p.level == null) return false
    const oldPara = templateParagraph(oldParas, p, pi)
    return p.level !== (oldPara?.level ?? 0)
  })
}

/**
 * Note for the model when a rewrite of an existing body carried explicit font sizes that
 * changed the box's size set ("15 → 14"). Inherited sizes (no fontSize on the request)
 * never drift, so the note only fires on a size the caller actually asked for.
 */
export function fontSizeDriftNote(
  oldParas: Paragraph[],
  edited: EditParagraph[],
  newParas: Paragraph[],
): string | undefined {
  if (!edited.some((p) => p.runs.some((r) => r.fontSize != null))) return undefined
  const sizes = (paras: Paragraph[]) =>
    [...new Set(paras.flatMap((p) => p.runs.filter((r) => r.text).map((r) => r.fontSize)))]
      .filter((v): v is number => typeof v === 'number')
      .sort((a, b) => a - b)
  const before = sizes(oldParas)
  const after = sizes(newParas)
  if (before.length === 0 || before.join() === after.join()) return undefined
  const fmt = (v: number[]) => v.map((n) => `${n}pt`).join('/')
  return `font size changed ${fmt(before)} → ${fmt(after)}; if the user did not ask to resize the text, resend setText with runs that carry only "text" so the original size is kept`
}
