// Modified for ForaOffice: separate authored spacing from compatibility rendering.
import { Extension, Mark, combineTransactionSteps, getChangedRanges } from '@tiptap/core'
import { runFaceDecls } from '../text-layout/run-faces'
import type { Mark as PmMark } from '@tiptap/pm/model'
import { Plugin, PluginKey } from '@tiptap/pm/state'
import { Decoration, DecorationSet } from '@tiptap/pm/view'
import {} from '@tiptap/pm/tables'
import { cssRunFontFamily, wordSlotFaces } from '../line-metrics'
import { isEastAsianFontName } from '../font-list'
import { t } from '../i18n/locale'
import { dkBackground } from './dark-page'
import { runBorderDecls } from './run-border'
import { fillInk } from './shading-ink'
import { textColorDecls } from './text-color'
import { DEFAULT_BALLOON_MODE, type BalloonMode, type RevisionDisplayMode } from './revision-view'
import { parseTextOutlineAttr, textOutlineDecl } from './text-outline'
import {
  charScaleXDecls,
  doubleStrikeDecl,
  glowDecl,
  paperColorEffect,
  parseGlowAttr,
  parseTextEffectAttr,
  positionDecl,
  textEffectDecls,
} from './text-effects'
import { symbolGlyph, symbolPuaChar } from '@genoffice/docx-engine'
import { symbolFontCovers } from '../font-check'

/**
 * Custom schema mirroring the docx-engine Block model 1:1.
 * Every top-level node carries `docxIndex` (patch anchor, null = new) and
 * `aiChanged` (diff highlighting for AI edits).
 */

export const BoldMark = Mark.create({
  name: 'bold',
  parseHTML() {
    return [
      { tag: 'strong' },
      // Word-pasted <b style="font-weight:normal"> doesn't count as bold
      {
        tag: 'b',
        getAttrs: (el) => ((el as HTMLElement).style.fontWeight !== 'normal' ? null : false),
      },
      {
        style: 'font-weight',
        getAttrs: (value) =>
          value === 'bold' || value === 'bolder' || parseInt(String(value), 10) >= 600
            ? null
            : false,
      },
    ]
  },
  renderHTML() {
    return ['strong', 0]
  },
  addKeyboardShortcuts() {
    return { 'Mod-b': () => this.editor.commands.toggleMark('bold') }
  },
})

export const ItalicMark = Mark.create({
  name: 'italic',
  parseHTML() {
    return [{ tag: 'em' }, { tag: 'i' }, { style: 'font-style=italic' }]
  },
  renderHTML() {
    return ['em', 0]
  },
  addKeyboardShortcuts() {
    return { 'Mod-i': () => this.editor.commands.toggleMark('italic') }
  },
})

export const UnderlineMark = Mark.create({
  name: 'underline',
  parseHTML() {
    return [
      { tag: 'u' },
      {
        style: 'text-decoration',
        getAttrs: (value) => (String(value).includes('underline') ? null : false),
      },
    ]
  },
  renderHTML() {
    return ['u', 0]
  },
  addKeyboardShortcuts() {
    return { 'Mod-u': () => this.editor.commands.toggleMark('underline') }
  },
})

export const StrikeMark = Mark.create({
  name: 'strike',
  parseHTML() {
    return [
      { tag: 's' },
      { tag: 'del' },
      { tag: 'strike' },
      {
        style: 'text-decoration',
        getAttrs: (value) => (String(value).includes('line-through') ? null : false),
      },
    ]
  },
  renderHTML() {
    return ['s', 0]
  },
})

export const LinkMark = Mark.create({
  name: 'link',
  inclusive: false,
  addAttributes() {
    return {
      href: { default: '' },
      rId: { default: null as string | null },
      tooltip: { default: null as string | null },
      plain: { default: false },
    }
  },
  parseHTML() {
    return [
      {
        tag: 'a[href]',
        getAttrs: (el) => {
          const href = (el as HTMLElement).getAttribute('href') ?? ''
          const title = (el as HTMLElement).getAttribute('title')
          // the render-side hover fallback (title = href) is display-only —
          // parsing it back as a stored tooltip would write w:tooltip into
          // the saved docx
          return { href, tooltip: title === href ? null : title }
        },
      },
    ]
  },
  renderHTML({ mark }) {
    return [
      'a',
      {
        href: mark.attrs.href,
        class: mark.attrs.plain ? 'doc-link doc-link-plain' : 'doc-link',
        // Word parity: hovering a link shows its target even without a
        // stored tooltip (links were uninspectable)
        title: mark.attrs.tooltip ? String(mark.attrs.tooltip) : String(mark.attrs.href ?? ''),
      },
      0,
    ]
  },
})

/**
 * Word comment range: rendered as a highlighted span carrying its comment ids
 * (space-separated), so the comments panel can jump to it. `inclusive: false`
 * keeps typing at the range edges from silently extending the comment.
 */
export const CommentMark = Mark.create({
  name: 'comment',
  inclusive: false,
  addAttributes() {
    return {
      ids: { default: '' },
    }
  },
  parseHTML() {
    return [{ tag: 'span[data-comment-ids]' }]
  },
  renderHTML({ mark }) {
    return ['span', { 'data-comment-ids': mark.attrs.ids, class: 'doc-comment' }, 0]
  },
})

/**
 * Tracked insertion (w:ins). Rendered underlined in the revision color; hover
 * shows author/date. `inclusive: false` so typing at the edge of someone
 * else's insertion doesn't inherit their authorship — the track-changes
 * recorder marks new input itself.
 */
export const InsMark = Mark.create({
  name: 'ins',
  inclusive: false,
  addAttributes() {
    return {
      author: { default: '' },
      date: { default: null as string | null },
      dateUtc: { default: null as string | null },
      id: { default: null as string | null },
      move: { default: null as string | null },
    }
  },
  parseHTML() {
    return [{ tag: 'span[data-ins-author]' }]
  },
  renderHTML({ mark }) {
    const moved = !!mark.attrs.move
    return [
      'span',
      {
        'data-ins-author': mark.attrs.author,
        class: moved ? 'doc-ins doc-move-to' : 'doc-ins',
        title: `${t(moved ? 'editorMovedBy' : 'editorInsertedBy', { author: String(mark.attrs.author) })}${mark.attrs.date ? ` · ${String(mark.attrs.date).slice(0, 10)}` : ''}`,
      },
      0,
    ]
  },
})

/** Tracked deletion (w:del). Rendered struck-through in the revision color. */
export const DelMark = Mark.create({
  name: 'del',
  inclusive: false,
  addAttributes() {
    return {
      author: { default: '' },
      date: { default: null as string | null },
      dateUtc: { default: null as string | null },
      id: { default: null as string | null },
      move: { default: null as string | null },
    }
  },
  parseHTML() {
    return [{ tag: 'span[data-del-author]' }]
  },
  renderHTML({ mark }) {
    const moved = !!mark.attrs.move
    return [
      'span',
      {
        'data-del-author': mark.attrs.author,
        class: moved ? 'doc-del doc-move-from' : 'doc-del',
        title: `${t(moved ? 'editorMovedBy' : 'editorDeletedBy', { author: String(mark.attrs.author) })}${mark.attrs.date ? ` · ${String(mark.attrs.date).slice(0, 10)}` : ''}`,
      },
      0,
    ]
  },
})

/** OOXML named highlight color -> CSS color, for on-screen rendering */
export const HIGHLIGHT_CSS: Record<string, string> = {
  yellow: '#FFFF00',
  green: '#00FF00',
  cyan: '#00FFFF',
  magenta: '#FF00FF',
  blue: '#0000FF',
  red: '#FF0000',
  darkBlue: '#00008B',
  darkCyan: '#008B8B',
  darkGreen: '#006400',
  darkMagenta: '#8B008B',
  darkRed: '#8B0000',
  darkYellow: '#808000',
  darkGray: '#808080',
  lightGray: '#C0C0C0',
  black: '#000000',
  white: '#FFFFFF',
}

// Each paste gets fresh field identities. The same result may appear in
// multiple spans when it contains controls or mixed character formatting.
let nextPastedField = -1
const pastedFieldGroups = new WeakMap<Node, Map<number, number>>()
function fieldGroupFromHTML(el: HTMLElement) {
  if (!el.hasAttribute('data-field-result-id')) return null
  const id = Number(el.getAttribute('data-field-result-id'))
  const outerDepth = Number(el.getAttribute('data-field-result-depth'))
  if (!Number.isSafeInteger(id) || !Number.isSafeInteger(outerDepth) || outerDepth < 0) return null
  const root = el.getRootNode()
  let groups = pastedFieldGroups.get(root)
  if (!groups) pastedFieldGroups.set(root, (groups = new Map()))
  if (!groups.has(id)) groups.set(id, nextPastedField--)
  return { id: groups.get(id)!, outerDepth }
}

function fieldGroupHTML(group: { id: number; outerDepth: number } | null) {
  return group
    ? { 'data-field-result-id': group.id, 'data-field-result-depth': group.outerDepth }
    : {}
}

/** Cross-reference (REF field): gray background, title hints the target bookmark, text is the cached display result */
export const RefFieldMark = Mark.create({
  name: 'refField',
  addAttributes() {
    // instr: the original instruction with its switches (null = plain REF name \h); dirty: Word recomputes on open
    return {
      name: { default: '' },
      instr: { default: null },
      dirty: { default: false },
      resultGroup: { default: null, rendered: false },
    }
  },
  parseHTML() {
    return [
      {
        tag: 'span[data-ref-field]',
        getAttrs: (el) => ({
          name: el.getAttribute('data-ref-field') ?? '',
          instr: el.getAttribute('data-ref-instr'),
          resultGroup: fieldGroupFromHTML(el),
        }),
      },
    ]
  },
  renderHTML({ mark }) {
    return [
      'span',
      {
        'data-ref-field': String(mark.attrs.name),
        'data-ref-instr': mark.attrs.instr,
        ...fieldGroupHTML(mark.attrs.resultGroup),
        class: 'doc-ref-field',
        title: t('editorCrossReference', { name: String(mark.attrs.name) }),
      },
      0,
    ]
  },
})

/** w:sym glyph: the text is the display character, the attrs the font + hex
 *  char the run regenerates with; non-inclusive so typed text stays plain */
export const SymMark = Mark.create({
  name: 'docSym',
  inclusive: false,
  // innermost mark: an undecoded glyph exists only in its symbol font, which
  // must win over the run's own font-family (document data, hence inline)
  priority: 90,
  addAttributes() {
    return { font: { default: '' }, char: { default: '' } }
  },
  parseHTML() {
    return [{ tag: 'span[data-sym-char]' }]
  },
  renderHTML({ mark }) {
    const font = String(mark.attrs.font)
    const char = String(mark.attrs.char)
    const glyph = symbolGlyph(font, char)
    const pua = symbolPuaChar(char)
    // the font draws its own glyph when installed (runsToInline then feeds it the
    // private-use code); an undecoded glyph exists only in that font either way
    const ownFont = !!font && pua !== null && (glyph === pua || symbolFontCovers(font, pua))
    return [
      'span',
      {
        'data-sym-font': font,
        'data-sym-char': char,
        ...(ownFont ? { style: `font-family:"${font.replace(/"/g, '')}"` } : {}),
      },
      0,
    ]
  },
})

/** Revision display mode (synced by App; in original mode the extension below restores old formatting via decorations) */
export const revisionDisplayState = {
  mode: 'all' as RevisionDisplayMode,
  balloons: DEFAULT_BALLOON_MODE as BalloonMode,
  /** balloons exist on screen (All Markup, print layout) — the root carries data-balloons */
  balloonsActive: false,
}

const revisionOriginalKey = new PluginKey('revisionOriginal')

/**
 * Original view (shown as if rejected): for text with rPrChange, restore the pre-revision
 * modeled formatting via inner decorations (mirroring revisions.ts reject logic). The inner
 * span can override bold/italic, color, font size, and font; undoing underline/strikethrough
 * isn't possible in CSS, so it stays approximate.
 */
export const RevisionOriginalExtension = Extension.create({
  name: 'revisionOriginal',
  addProseMirrorPlugins() {
    return [
      new Plugin({
        key: revisionOriginalKey,
        props: {
          decorations(state) {
            if (revisionDisplayState.mode !== 'original') return DecorationSet.empty
            const decos: Decoration[] = []
            state.doc.descendants((node, pos) => {
              if (!node.isText) return
              const rpr = node.marks.find((m) => m.type.name === 'rprChange')
              if (!rpr) return
              const old = (rpr.attrs.old ?? {}) as Record<string, unknown>
              const styles = [
                `font-weight:${old.bold ? 600 : 400}`,
                `font-style:${old.italic ? 'italic' : 'normal'}`,
              ]
              if (old.color) styles.push(...textColorDecls(String(old.color)))
              if (old.sizeHalfPoints) styles.push(`font-size:${Number(old.sizeHalfPoints) / 2}pt`)
              if (old.font || old.fontAscii) {
                const ea = old.font ? String(old.font) : null
                const ascii = old.fontAscii ? String(old.fontAscii) : null
                styles.push(`font-family:${cssRunFontFamily(ascii, ea)}`)
              }
              decos.push(Decoration.inline(pos, pos + node.nodeSize, { style: styles.join(';') }))
            })
            return decos.length > 0 ? DecorationSet.create(state.doc, decos) : DecorationSet.empty
          },
        },
      }),
    ]
  },
})

/** Run-level format revision (w:rPrChange): shown with an amber squiggle; accept/reject on the Review tab */
export const RprChangeMark = Mark.create({
  name: 'rprChange',
  addAttributes() {
    return {
      author: { default: '' },
      date: { default: null as string | null },
      dateUtc: { default: null as string | null },
      id: { default: null as string | null },
      old: { default: null as Record<string, unknown> | null, rendered: false },
      /** the recorded previous w:rPr's inner XML; reject writes it back verbatim */
      oldRPr: { default: null as string | null, rendered: false },
    }
  },
  parseHTML() {
    return [{ tag: 'span[data-rpr-change]' }]
  },
  renderHTML({ mark }) {
    return [
      'span',
      {
        'data-rpr-change': '1',
        'data-rpr-author': mark.attrs.author,
        class: 'has-rpr-change',
        title: t('editorFormatChangeBy', {
          author: String(mark.attrs.author || t('editorUnknownAuthor')),
        }),
      },
      0,
    ]
  },
})

/** Generic inline field (DATE/TIME/NUMPAGES/FILENAME…): text is the cached result, recomputed on F9.
 * inclusive: false — typing at the field edge must produce plain text, not extend the field */
export const InstrFieldMark = Mark.create({
  name: 'instrField',
  inclusive: false,
  addAttributes() {
    // beginXml: preserved w:fldChar begin run (form-field ffData) for verbatim write-back
    // fieldId/fieldPart are runtime-only and keep cross-paragraph Zotero fields addressable.
    return {
      instr: { default: '' },
      beginXml: { default: null },
      resultGroup: { default: null, rendered: false },
      dirty: { default: false },
      fieldId: { default: null, rendered: false },
      fieldPart: { default: null, rendered: false },
    }
  },
  parseHTML() {
    return [
      {
        tag: 'span[data-instr-field]',
        // read the instruction back out of the clipboard payload. Without
        // getAttrs the mark falls back to its defaults, so a pasted citation
        // loses its instruction and saves as an empty w:instrText — which the
        // next parse turns into a protected passthrough, locking the whole
        // paragraph (genoffice#2099).
        getAttrs: (el) => ({
          instr: el.getAttribute('data-instr-field') ?? '',
          resultGroup: fieldGroupFromHTML(el),
        }),
      },
    ]
  },
  renderHTML({ mark }) {
    const instruction = String(mark.attrs.instr)
    const zoteroClass = /^\s*(?:ADDIN\s+)?(?:ZOTERO_|CSL_)/i.test(instruction)
      ? ' zotero-ref-field'
      : ''
    return [
      'span',
      {
        'data-instr-field': instruction,
        ...fieldGroupHTML(mark.attrs.resultGroup),
        class: `doc-ref-field${zoteroClass}`,
        title: t('editorFieldHint', { instr: instruction }),
      },
      0,
    ]
  },
})

/** Content-control checkbox (w14:checkbox): the text is the box glyph, `sdtPr` the control's
 * properties written back around it. Clicking the glyph toggles it (checkbox-toggle.ts). */
export const CtrlCheckboxMark = Mark.create({
  name: 'ctrlCheckbox',
  inclusive: false,
  addAttributes() {
    return { sdtPr: { default: '' } }
  },
  parseHTML() {
    return [{ tag: 'span[data-ctrl-checkbox]' }]
  },
  renderHTML() {
    return ['span', { 'data-ctrl-checkbox': '', class: 'doc-checkbox-control' }, 0]
  },
})

/**
 * CSS-only system keywords: names that resolve to a face inside a UA, never a
 * real font family. They reach a pasted chain as ordinary-looking entries — a
 * GitHub copy in Safari starts `-apple-system, BlinkMacSystemFont, "Segoe UI"…`
 * — but persisting one pins w:rFonts to a name that Word, LibreOffice, Pages
 * and Google Docs cannot resolve, so the run silently falls back to whatever
 * default the reader picks. Same list the sheets canvas path already treats as
 * non-concrete (PASSTHROUGH_FAMILY in cell-font-fallback.ts).
 */
const CSS_ONLY_FAMILY =
  /^(?:math|ui-serif|ui-sans-serif|ui-monospace|ui-rounded|-apple-system|BlinkMacSystemFont)$/i

/**
 * font-family chain → dual-slot font attrs, inverting renderHTML's encoding:
 * the Latin slot is the chain's first Latin family, the eastAsia slot its first
 * East Asian family. Generic families and the bundled CJK tofu-fallbacks that
 * cssFontFamily appends to Latin chains are not user picks and are skipped.
 * A Latin-only chain fills both slots, matching how parse.ts reads a
 * Latin-only w:rFonts. Exported for tests.
 */
export function fontAttrsFromFamilyChain(chain: string | undefined): Record<string, unknown> {
  const families = (chain ?? '')
    .split(',')
    .map((x) => x.trim().replace(/^["']|["']$/g, ''))
    .filter(
      (x) =>
        x &&
        // var(--doc-latin-chain, ...) fragments from eastAsia-only chains
        !/^var\(|\)$/.test(x) &&
        !/^(serif|sans-serif|monospace|cursive|fantasy|system-ui)$/i.test(x) &&
        !CSS_ONLY_FAMILY.test(x) &&
        // internal fonts.css aliases are not user picks: 'GenOffice *', the
        // '* GO' renamed/range-limited faces (Carlito GO, KR Theme Latin GO,
        // Noto Sans/Serif CJK GO...) and the size-adjusted Noto Arabic aliases
        !/^genoffice /i.test(x) &&
        !/ go$/i.test(x) &&
        !/^noto (naskh|sans) arabic (w|ta|tnr)$/i.test(x),
    )
  const ea = families.find(
    (f, i) => isEastAsianFontName(f) && (i === 0 || !/^noto (sans|serif) cjk sc$/i.test(f)),
  )
  const latin = families.find((f) => !isEastAsianFontName(f))
  if (!ea && !latin) return {}
  return { font: ea ?? latin, ...(latin ? { fontAscii: latin } : {}) }
}

/**
 * docTextStyle attrs that round-trip the clipboard exactly via the
 * data-doc-style JSON payload (the CSS in renderHTML is lossy — highlight,
 * shading, caps, emphasis and dual-font slots don't all survive the
 * style-heuristic parse below). rawRPr/cs stay out: they are rendered:false
 * save-side pass-throughs, deliberately kept off the DOM.
 */
const CLIPBOARD_TEXT_STYLE_TYPES: Record<string, 'string' | 'number' | 'boolean'> = {
  color: 'string',
  sizeHalfPoints: 'number',
  font: 'string',
  eaSlotEmpty: 'boolean',
  fontAscii: 'string',
  eastAsiaFont: 'string',
  csFont: 'string',
  charSpacingTwips: 'number',
  spacingDisplay: 'string',
  charSpacingDisplayTwips: 'number',
  charScaleEm: 'number',
  charScaleX: 'string',
  charScalePct: 'number',
  kern: 'boolean',
  kernHalfPoints: 'number',
  highlight: 'string',
  shading: 'string',
  textOutline: 'string',
  textEffect: 'string',
  dstrike: 'boolean',
  glow: 'string',
  positionHalfPoints: 'number',
  bdr: 'string',
  vertAlign: 'string',
  em: 'string',
  boldOff: 'boolean',
  italicOff: 'boolean',
  caps: 'string',
  vanish: 'boolean',
  vanishOwn: 'boolean',
  eaLang: 'string',
  styleId: 'string',
}

/** Exact attrs from our own data-doc-style JSON; null on legacy '1' or foreign/malformed values */
function clipboardTextStyleAttrs(el: HTMLElement): Record<string, unknown> | null {
  const raw = el.getAttribute?.('data-doc-style')
  if (!raw || raw === '1') return null
  let parsed: unknown
  try {
    parsed = JSON.parse(raw)
  } catch {
    return null
  }
  if (typeof parsed !== 'object' || parsed === null || Array.isArray(parsed)) return null
  const attrs: Record<string, unknown> = {}
  for (const [key, type] of Object.entries(CLIPBOARD_TEXT_STYLE_TYPES)) {
    const v = (parsed as Record<string, unknown>)[key]
    if (typeof v !== type) continue
    if (type === 'number' && !Number.isFinite(v)) continue
    attrs[key] = v
  }
  return Object.keys(attrs).length > 0 ? attrs : null
}

/** Inline styles of foreign HTML → docTextStyle attrs (returns false when no usable style, so no mark is applied) */
function textStyleAttrsFromDom(el: HTMLElement): Record<string, unknown> | false {
  const attrs: Record<string, unknown> = {}
  const st = el.style
  const hex = (css: string): string | null => {
    if (!css) return null
    const rgb = /rgba?\((\d+)[,\s]+(\d+)[,\s]+(\d+)/.exec(css)
    if (rgb) {
      return [rgb[1], rgb[2], rgb[3]]
        .map((n) => Number(n).toString(16).padStart(2, '0'))
        .join('')
        .toUpperCase()
    }
    const m = /^#([0-9a-fA-F]{6})$/.exec(css.trim())
    return m ? m[1].toUpperCase() : null
  }
  const color = hex(st.color)
  if (color && color !== '000000') attrs.color = color
  const size = st.fontSize
  if (size) {
    const v = parseFloat(size)
    if (Number.isFinite(v) && v > 0) {
      if (size.endsWith('pt')) attrs.sizeHalfPoints = Math.round(v * 2)
      else if (size.endsWith('px')) attrs.sizeHalfPoints = Math.round(v * 1.5)
    }
  }
  Object.assign(attrs, fontAttrsFromFamilyChain(st.fontFamily))
  const spacing = parseFloat(st.letterSpacing)
  if (Number.isFinite(spacing) && spacing !== 0) {
    attrs.charSpacingTwips = Math.round(
      st.letterSpacing.endsWith('px') ? spacing * 15 : spacing * 20,
    )
  }
  if (st.verticalAlign === 'super') attrs.vertAlign = 'superscript'
  else if (st.verticalAlign === 'sub') attrs.vertAlign = 'subscript'
  const styleId = el.getAttribute('data-style')
  if (styleId) attrs.styleId = styleId
  return Object.keys(attrs).length > 0 ? attrs : false
}

/** color: hex without '#'; sizeHalfPoints: OOXML half-points; highlight: OOXML named color */
export const TextStyleMark = Mark.create({
  name: 'docTextStyle',
  addAttributes() {
    return {
      color: { default: null as string | null },
      sizeHalfPoints: { default: null as number | null },
      font: { default: null as string | null },
      // the EA face backfills an empty theme slot (line metrics follow the Latin face like LO)
      eaSlotEmpty: { default: null as boolean | null },
      // Latin slot (w:ascii/w:hAnsi) when it differs from the primary/eastAsia font
      fontAscii: { default: null as string | null },
      eastAsiaFont: { default: null as string | null, rendered: false },
      // complex-script slot (w:cs); convert sets it only when the run text needs it
      csFont: { default: null as string | null },
      charSpacingTwips: { default: null as number | null },
      // Compatibility display data is separate from the authored spacing above.
      spacingDisplay: { default: null as string | null, rendered: false },
      charSpacingDisplayTwips: { default: null as number | null, rendered: false },
      // letter spacing (em, negative = condensed) converted from w:w scaling; precomputed by convert per run text
      charScaleEm: { default: null as number | null },
      // w:w on a whitespace-free run as JSON {s,gapEm}: real glyph compression (text-effects.ts)
      charScaleX: { default: null as string | null },
      // authored w:w percent (what saves; charScaleEm/charScaleX are its display twins)
      charScalePct: { default: null as number | null },
      // w:kern resolved against the run size (Word kerns only when asked); null = document default
      kern: { default: null as boolean | null },
      // authored w:kern threshold in half-points (what saves; 0 = explicitly off)
      kernHalfPoints: { default: null as number | null },
      highlight: { default: null as string | null },
      // run shading fill, hex without '#' (w:shd w:fill)
      shading: { default: null as string | null },
      // pattern/theme-resolved shading colour (display only; the raw fill is what saves)
      shadingDisplay: { default: null as string | null, rendered: false },
      // w14:textOutline as JSON {color,widthPt,alpha}; saving is kept faithful by rawRPr
      textOutline: { default: null as string | null },
      // w:outline/w:emboss/w:imprint/w:shadow; saving is kept faithful by rawRPr
      textEffect: { default: null as string | null },
      // w:dstrike (false = explicit off)
      dstrike: { default: null as boolean | null },
      // w14:glow as JSON {color,radiusPt,alpha}; saving is kept faithful by rawRPr
      glow: { default: null as string | null },
      // w:position baseline shift (half-points)
      positionHalfPoints: { default: null as number | null },
      // character border (w:bdr) as JSON {val,sz,color,space}; saving is kept faithful by rawRPr
      bdr: { default: null as string | null },
      vertAlign: { default: null as 'superscript' | 'subscript' | null },
      // East Asian emphasis mark (w:em val); saving is kept faithful by rawRPr
      em: { default: null as string | null },
      // run-level explicit off (w:b/w:i w:val="0"): counters style-inherited bold/italic CSS
      boldOff: { default: null as boolean | null },
      italicOff: { default: null as boolean | null },
      // w:caps ('all') / w:smallCaps ('small'), 'none' = explicit off
      caps: { default: null as 'all' | 'small' | 'none' | null },
      // w:vanish hidden text (style chain resolved at parse); Word print hides it
      vanish: { default: null as boolean | null },
      // the run's own w:vanish (what saves; `vanish` may be inherited)
      vanishOwn: { default: null as boolean | null },
      // w:lang w:eastAsia of the run / its character style: gates Word's East Asian line rules
      eaLang: { default: null as string | null },
      // rtl run (w:rtl, explicit or style-inherited): save-side decode selects the Cs twins.
      // Position must match runMarks' attr order (mark attrs are JSON-compared in signatures)
      cs: { default: null as boolean | null, rendered: false },
      // explicit w:rtl (tri-state); generate rebuilds the w:rtl group from the model
      rtl: { default: null as boolean | null, rendered: false },
      styleId: { default: null as string | null },
      // raw rPr slice pass-through (not rendered; on save mergeRPrModel preserves unmodeled attributes)
      rawRPr: { default: null as string | null, rendered: false },
      // JSON of Run.themeRFonts (theme-resolved font values); keeps raw theme refs from materializing on save
      themeRFonts: { default: null as string | null, rendered: false },
      // Run.themeColor (theme-resolved hex); keeps the raw w:themeColor ref and cached w:val on save
      themeColor: { default: null as string | null, rendered: false },
      // Cs size an rtl run inherits from its style chain: the paragraph strut reads it
      // (markSizeHalfPoints); the paint comes from the .doc-cs style CSS. Never saved
      csSize: { default: null as number | null, rendered: false },
      // Run.effective bold / italic of an rtl run, or of a run whose character style
      // toggle XORs against the paragraph style: painted as doc-cs-(n)b / doc-cs-(n)i
      // classes (styles.css) so a user strong/em wrapper still shows. Never saved
      csBold: { default: null as boolean | null, rendered: false },
      csItalic: { default: null as boolean | null, rendered: false },
      // JSON of the table-style run properties (convert.ts tableStyleRunAttr); display only
      tblRun: { default: null as string | null, rendered: false },
    }
  },
  parseHTML() {
    return [
      {
        tag: 'span[data-doc-style]',
        // own clipboard HTML: exact attrs from the JSON payload; legacy '1' or
        // stripped payloads fall back to the lossy style heuristics
        getAttrs: (el) =>
          clipboardTextStyleAttrs(el as HTMLElement) ??
          (textStyleAttrsFromDom(el as HTMLElement) || {}),
      },
      { tag: 'sup', attrs: { vertAlign: 'superscript' } },
      { tag: 'sub', attrs: { vertAlign: 'subscript' } },
      // inline-styled span from foreign paste (color/size/font); no mark applied when no usable style
      { tag: 'span', getAttrs: (el) => textStyleAttrsFromDom(el as HTMLElement) },
    ]
  },
  renderHTML({ mark }) {
    const styles: string[] = []
    let cutAdjusted = false
    const effect = parseTextEffectAttr(mark.attrs.textEffect)
    // authored colors stay the declaration; the --dk-* twins feed the dark page (dark-page.ts)
    if (mark.attrs.color && !paperColorEffect(effect))
      styles.push(...textColorDecls(String(mark.attrs.color)))
    const tbl = tblRunOf(mark.attrs)
    if (mark.attrs.sizeHalfPoints || tbl?.sizeHalfPoints) {
      const half = Number(mark.attrs.sizeHalfPoints || tbl?.sizeHalfPoints)
      styles.push(`font-size:${half / 2}pt`)
      // a spacer run of 1pt or less inherits the block's absolute line-height and, centred
      // on its own tiny glyph, would push the line box bottom down (Word: no effect)
      if (half <= 2) styles.push('line-height:0')
    }
    if (mark.attrs.font || mark.attrs.fontAscii || mark.attrs.csFont) {
      const face = runFaceDecls(mark.attrs, mark.attrs.csFont ? String(mark.attrs.csFont) : null)
      styles.push(...face.decls)
      cutAdjusted = face.cutAdjusted
    }
    if (!mark.attrs.font && !mark.attrs.fontAscii && !mark.attrs.csFont && tbl?.fontAscii) {
      const family = cssRunFontFamily(wordSlotFaces(tbl.fontAscii, null).ascii, null)
      styles.push(`font-family:${family}`, `--doc-run-ff:${family}`)
    }
    const charSpacingTwips =
      mark.attrs.charSpacingDisplayTwips ?? mark.attrs.charSpacingTwips ?? tbl?.charSpacingTwips
    const spacingPt = charSpacingTwips ? Number(charSpacingTwips) / 20 : 0
    const scaleEm = mark.attrs.charScaleEm ? Number(mark.attrs.charScaleEm) : 0
    if (spacingPt && scaleEm) styles.push(`letter-spacing:calc(${spacingPt}pt + ${scaleEm}em)`)
    else if (spacingPt) styles.push(`letter-spacing:${spacingPt}pt`)
    else if (scaleEm) styles.push(`letter-spacing:${scaleEm}em`)
    else if (charSpacingTwips === 0) styles.push('letter-spacing:0')
    if (mark.attrs.kern != null) styles.push(`font-kerning:${mark.attrs.kern ? 'normal' : 'none'}`)
    const shading = (mark.attrs.shadingDisplay ?? mark.attrs.shading) as string | null
    // shading first: when both are set the later highlight declaration wins (Word behavior)
    if (shading) styles.push(`background-color:#${shading}`)
    if (mark.attrs.highlight) {
      styles.push(
        `background-color:${HIGHLIGHT_CSS[mark.attrs.highlight as string] ?? mark.attrs.highlight}`,
      )
    }
    if (mark.attrs.highlight || shading) {
      // twin of whichever background wins (highlight over shading)
      styles.push(
        dkBackground(
          mark.attrs.highlight
            ? (HIGHLIGHT_CSS[mark.attrs.highlight as string] ?? String(mark.attrs.highlight))
            : `#${shading}`,
        ),
      )
    }
    if (mark.attrs.textOutline) {
      const outline = parseTextOutlineAttr(String(mark.attrs.textOutline))
      if (outline) styles.push(textOutlineDecl(outline))
    }
    if (effect) styles.push(...textEffectDecls(effect))
    if (mark.attrs.dstrike) styles.push(doubleStrikeDecl())
    if (mark.attrs.glow) {
      const glow = parseGlowAttr(String(mark.attrs.glow))
      if (glow) styles.push(glowDecl(glow))
    }
    if (mark.attrs.positionHalfPoints)
      styles.push(positionDecl(Number(mark.attrs.positionHalfPoints)))
    if (mark.attrs.charScaleX) styles.push(...charScaleXDecls(String(mark.attrs.charScaleX)))
    if (mark.attrs.bdr) styles.push(...runBorderDecls(String(mark.attrs.bdr)))
    if (mark.attrs.vertAlign === 'superscript') styles.push('vertical-align:super;font-size:0.75em')
    if (mark.attrs.vertAlign === 'subscript') styles.push('vertical-align:sub;font-size:0.75em')
    if (mark.attrs.em) {
      const em = String(mark.attrs.em)
      const shape =
        em === 'circle' ? 'open circle' : em === 'comma' ? 'filled sesame' : 'filled dot'
      // Word renders Chinese emphasis marks (dot/underDot) below the text; comma/circle kenten go above
      const pos = em === 'comma' || em === 'circle' ? 'over' : 'under'
      styles.push(`text-emphasis:${shape}`, `text-emphasis-position:${pos} right`)
    }
    if (mark.attrs.boldOff) styles.push('font-weight:normal')
    if (mark.attrs.italicOff) styles.push('font-style:normal')
    if (mark.attrs.vanish) styles.push('display:none')
    const caps = mark.attrs.caps ?? tbl?.caps
    if (caps === 'all') styles.push('text-transform:uppercase')
    else if (caps === 'small') styles.push('font-variant-caps:small-caps')
    else if (caps === 'none') styles.push('text-transform:none', 'font-variant-caps:normal')
    // the attr value carries the exact attrs for clipboard round-trip; '1'
    // (nothing set) keeps the attribute present for CSS/selector consumers
    const clip: Record<string, unknown> = {}
    for (const key of Object.keys(CLIPBOARD_TEXT_STYLE_TYPES)) {
      const v = mark.attrs[key]
      if (v != null) clip[key] = v
    }
    const attrs: Record<string, string> = {
      'data-doc-style': Object.keys(clip).length > 0 ? JSON.stringify(clip) : '1',
      style: styles.join(';'),
    }
    if (mark.attrs.styleId) attrs['data-style'] = String(mark.attrs.styleId)
    // rtl run: the .doc-cs gate in doc-style-css paints the Cs size of its style
    // chain; weight and style come resolved from the engine (includes the table
    // style layer the paragraph-style CSS cannot see)
    const cls: string[] = []
    if (mark.attrs.cs) cls.push('doc-cs')
    if (mark.attrs.csBold != null) cls.push(mark.attrs.csBold ? 'doc-cs-b' : 'doc-cs-nb')
    if (mark.attrs.csItalic != null) cls.push(mark.attrs.csItalic ? 'doc-cs-i' : 'doc-cs-ni')
    if (cls.length > 0) attrs['class'] = cls.join(' ')
    // cs-slot run: styles.css .doc-cs-mixed collapses its line box
    if (mark.attrs.csFont) attrs['data-cs'] = ''
    // bold/italic cut of a per-cut size-adjusted alias: styles.css .doc-cut-adjusted collapses its line box
    if (cutAdjusted) attrs['data-cut-adj'] = ''
    {
      const ink = fillInk(shading)
      if (ink) attrs['data-ink'] = ink
    }
    return ['span', attrs, 0]
  },
})

interface TblRunProps {
  sizeHalfPoints?: number
  fontAscii?: string
  caps?: 'none' | 'all' | 'small'
  charSpacingTwips?: number
}

function tblRunOf(attrs: Record<string, unknown>): TblRunProps | undefined {
  if (typeof attrs.tblRun !== 'string') return undefined
  try {
    return JSON.parse(attrs.tblRun) as TblRunProps
  } catch {
    return undefined
  }
}

/** Imported runs carry explicit Word off-switches (w:b/w:i val=0 → docTextStyle
 * boldOff/italicOff, painted as font-weight/style:normal). They coexist with a
 * later user toggle: the toggle only adds the bold/italic mark, and since the
 * docTextStyle span renders INSIDE the strong/em, the off-switch wins the paint
 * while isActive() and the saved file both say bold — the ribbon lights and the
 * reopened document is bold, but the live text never changes (task#426).
 * Word semantics: bolding a b=0 run replaces the off-switch. Enforce that at
 * the model level — whenever an edit leaves text (or storedMarks) carrying both
 * the format mark and its off-switch, retire the off-switch (true → false, not
 * null: the run still knows it was explicitly off). Un-bolding such text puts
 * the off-switch back (false → true), because the inherited weight — paragraph
 * style, table first row, docDefaults — would otherwise paint bold while
 * rawRPr keeps saving the original w:b=0. Save output is unaffected
 * (runFromMarks never reads the Off attrs). */
const FORMAT_OFF_PAIRS = [
  { mark: 'bold', off: 'boldOff' },
  { mark: 'italic', off: 'italicOff' },
] as const

export const FormatOffClearExtension = Extension.create({
  name: 'formatOffClear',
  addProseMirrorPlugins() {
    return [
      new Plugin({
        key: new PluginKey('formatOffClear'),
        appendTransaction: (trs, oldState, state) => {
          if (!trs.some((tr) => tr.docChanged || tr.storedMarksSet)) return null
          const styleType = state.schema.marks.docTextStyle
          if (!styleType) return null
          let tr: typeof state.tr | null = null

          const clearedAttrs = (marks: readonly PmMark[]): Record<string, unknown> | null => {
            const style = marks.find((m) => m.type === styleType)
            if (!style) return null
            let attrs = style.attrs
            for (const { mark, off } of FORMAT_OFF_PAIRS) {
              const on = marks.some((m) => m.type.name === mark)
              if (attrs[off] === true && on) attrs = { ...attrs, [off]: false }
              else if (attrs[off] === false && !on) attrs = { ...attrs, [off]: true }
            }
            return attrs === style.attrs ? null : attrs
          }

          const docTrs = trs.filter((t) => t.docChanged)
          if (docTrs.length) {
            const transform = combineTransactionSteps(oldState.doc, [...docTrs])
            for (const { newRange } of getChangedRanges(transform)) {
              state.doc.nodesBetween(newRange.from, newRange.to, (node, pos) => {
                if (!node.isText) return
                const attrs = clearedAttrs(node.marks)
                if (!attrs) return
                tr ??= state.tr
                tr.addMark(pos, pos + node.nodeSize, styleType.create(attrs))
              })
            }
          }

          const stored = state.storedMarks
          if (stored) {
            const attrs = clearedAttrs(stored)
            if (attrs) {
              tr ??= state.tr
              tr.setStoredMarks(
                stored.map((m) => (m.type === styleType ? styleType.create(attrs) : m)),
              )
            }
          }
          return tr
        },
      }),
    ]
  },
})

// ---- textbox sub-editor schema ----
