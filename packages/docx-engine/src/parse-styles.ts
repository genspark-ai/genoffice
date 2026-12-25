// styles.xml: paragraph / character / table style resolution into the
// ParsedDoc style tables.
import JSZip from 'jszip'

import {
  attrsOf,
  boolProp,
  childrenOf,
  findChild,
  findChildren,
  nameOf,
  xmlParser,
  type XNode,
} from './xml-utils'
import { autoColorOf, colorFrom, lineTwipsOf, onOffOf, stripHash } from './parse-xml-text'
import {
  EA_LANG_DEFAULT_FONT,
  autoSpaceFlagsOf,
  cellMarginsOf,
  charIndentsOf,
  indentTwipsOf,
  mergeCharIndents,
  mergedBorderLinesOf,
  tableShdFill,
  paraBorderSidesOf,
  rowBandSizeOf,
  shdDisplayFill,
  tabStopsOf,
  themeLangEaSlotFont,
  themedRFonts,
} from './parse-props'
import {
  textFillBeyondColor,
  w14ReflectionOf,
  w14TextFillOf,
  w14TextOutlineOf,
} from './parse-drawing-geometry'
import { xmlFlagOn } from './section'
import type {
  DocDefaults,
  Run,
  RunOpenType,
  StyleDisplay,
  ListStyleInfo,
  StyleInfo,
  TableCondFormat,
  TableStyleDisplay,
  ThemeColors,
  ThemeFonts,
} from './types'

/** Word probe 2026-09-04: a styles part with no w:pPrDefault element at all lays
 *  paragraphs out with Word's built-in Normal spacing (after 8pt, and 1.15 for
 *  paragraphs without their own w:line), for every font and compat mode; an
 *  empty <w:pPrDefault/> or any explicit spacing switches the built-in off. */
const BUILT_IN_PARA_DEFAULTS: Pick<
  DocDefaults,
  'spaceAfterTwips' | 'lineRawTwips' | 'lineRule' | 'lineSpacing'
> = { spaceAfterTwips: 160, lineRawTwips: 276, lineRule: 'auto', lineSpacing: 1.15 }

const WORD_RPR_DEFAULT_RFONTS: Record<string, string | undefined> = {
  'w:asciiTheme': 'minorHAnsi',
  'w:hAnsiTheme': 'minorHAnsi',
  'w:eastAsiaTheme': 'minorEastAsia',
  'w:cstheme': 'minorBidi',
}

/** Word probe 2026-09-12 (Word 365): a package with no styles part at all lays its
 *  text out in Word's built-in Normal — Aptos 12pt on top of the spacing above. */
const BUILT_IN_DOC_DEFAULTS: DocDefaults = {
  asciiFont: 'Aptos',
  sizeHalfPoints: 24,
  ...BUILT_IN_PARA_DEFAULTS,
}

/** Word probe 2026-10-20: settings.xml w:linkStyles ("automatically update document
 *  styles") with no w:attachedTemplate swaps the package's docDefaults and its
 *  default styles for Normal.dotm's on open (Normal's own pPr/rPr are dropped, the
 *  stock template's Normal is empty). Stock Normal.dotm: 12pt, kern 2, after 8pt,
 *  line 278 auto; font slots stay theme refs so the document theme still decides. */
const NORMAL_TEMPLATE_DEFAULTS: Pick<
  DocDefaults,
  | 'sizeHalfPoints'
  | 'sizeCsHalfPoints'
  | 'kernHalfPoints'
  | 'spaceAfterTwips'
  | 'lineRawTwips'
  | 'lineRule'
  | 'lineSpacing'
> = {
  sizeHalfPoints: 24,
  sizeCsHalfPoints: 24,
  kernHalfPoints: 2,
  spaceAfterTwips: 160,
  lineRawTwips: 278,
  lineRule: 'auto',
  lineSpacing: 278 / 240,
}

async function linksNormalTemplate(zip: JSZip): Promise<boolean> {
  const file = zip.file('word/settings.xml')
  if (!file) return false
  const xml = await file.async('string')
  return xmlFlagOn(xml, 'w:linkStyles') && !/<w:attachedTemplate\b/.test(xml)
}

/** Word probe 2026-10-20 (PR fix/docs-tablegrid-line-013): the swap keeps the
 *  template look for every pPrDefault spacing value the package declared
 *  differently by writing that value onto Normal itself, so it outranks a table
 *  style's w:pPr (TableGrid after=0/line=240 is ignored for exactly those
 *  attributes); values equal to the template stay off Normal and the table
 *  style keeps winning. */
function normalTemplateOverrides(dd: DocDefaults): StyleDisplay | undefined {
  const own: StyleDisplay = {}
  if (
    dd.spaceAfterTwips !== undefined &&
    dd.spaceAfterTwips !== NORMAL_TEMPLATE_DEFAULTS.spaceAfterTwips
  )
    own.spaceAfterTwips = NORMAL_TEMPLATE_DEFAULTS.spaceAfterTwips
  const sameLine =
    dd.lineRawTwips === NORMAL_TEMPLATE_DEFAULTS.lineRawTwips &&
    (dd.lineRule ?? 'auto') === NORMAL_TEMPLATE_DEFAULTS.lineRule
  if (dd.lineRawTwips !== undefined && !sameLine) {
    own.lineRawTwips = NORMAL_TEMPLATE_DEFAULTS.lineRawTwips
    own.lineRule = NORMAL_TEMPLATE_DEFAULTS.lineRule
    own.lineSpacing = NORMAL_TEMPLATE_DEFAULTS.lineSpacing
  }
  return Object.keys(own).length > 0 ? own : undefined
}

function applyNormalTemplate(dd: DocDefaults): DocDefaults {
  const {
    spaceBeforeTwips: _b,
    spaceBeforeAuto: _ba,
    spaceAfterAuto: _aa,
    bold: _bold,
    italic: _it,
    color: _c,
    borderSides: _bs,
    indentLeftTwips: _il,
    indentRightTwips: _ir,
    indentFirstLineTwips: _if,
    widowControl: _w,
    suppressAutoHyphens: _h,
    ...kept
  } = dd
  return { ...kept, ...NORMAL_TEMPLATE_DEFAULTS }
}

/** w:numPr as declared on one style (either child may be absent) */
type OwnNumPr = { numId?: string; ilvl?: number }

/** Word inherits numId and ilvl through basedOn as separate properties: a heading
 *  style may declare only w:ilvl and take the numId from its parent. */
function mergeNumPr(own: OwnNumPr, parent: StyleInfo['numPr']): StyleInfo['numPr'] {
  if (own.numId === undefined && parent === 'none') return 'none'
  const inherited = parent === 'none' ? undefined : parent
  const numId = own.numId ?? inherited?.numId
  if (numId === '0') return 'none'
  if (!numId) return undefined
  return { numId, ilvl: own.ilvl ?? inherited?.ilvl ?? 0 }
}

export async function parseStyles(
  zip: JSZip,
  theme?: ThemeColors | null,
  themeFonts?: ThemeFonts | null,
): Promise<{
  styles: Map<string, StyleInfo>
  docDefaults?: DocDefaults
  listStyles: Array<Omit<ListStyleInfo, 'levels'>>
}> {
  const styles = new Map<string, StyleInfo>()
  const listStyles: Array<Omit<ListStyleInfo, 'levels'>> = []
  const file = zip.file('word/styles.xml')
  if (!file) return { styles, docDefaults: { ...BUILT_IN_DOC_DEFAULTS }, listStyles }
  let parsed: XNode[]
  try {
    parsed = xmlParser.parse(await file.async('string')) as XNode[]
  } catch (err) {
    console.warn('styles.xml unparseable, styles degraded to empty:', err)
    return { styles, docDefaults: { ...BUILT_IN_DOC_DEFAULTS }, listStyles }
  }
  const root = parsed.find((n) => nameOf(n) === 'w:styles')
  if (!root) return { styles, docDefaults: { ...BUILT_IN_DOC_DEFAULTS }, listStyles }

  let docDefaults: DocDefaults | undefined
  let declaredPPrDefault = false
  const defaultsNode = findChild(root, 'w:docDefaults')
  if (!defaultsNode) docDefaults = { ...BUILT_IN_PARA_DEFAULTS }
  else {
    const dd: DocDefaults = {}
    const rPrDefault = findChild(defaultsNode, 'w:rPrDefault')
    const rPr = findChild(rPrDefault ?? {}, 'w:rPr')
    // no rPrDefault element: Word supplies its own, the theme body faces at 12 pt
    const sz = rPrDefault
      ? rPr
        ? attrsOf(findChild(rPr, 'w:sz') ?? {})['w:val']
        : undefined
      : '24'
    if (sz) dd.sizeHalfPoints = parseInt(sz, 10) || undefined
    const szCs = rPrDefault
      ? rPr
        ? attrsOf(findChild(rPr, 'w:szCs') ?? {})['w:val']
        : undefined
      : '24'
    if (szCs) dd.sizeCsHalfPoints = parseInt(szCs, 10) || undefined
    const rfAttrs = !rPrDefault
      ? WORD_RPR_DEFAULT_RFONTS
      : rPr
        ? attrsOf(findChild(rPr, 'w:rFonts') ?? {})
        : {}
    const ddRf = themedRFonts(rfAttrs, themeFonts)
    if (ddRf.ascii ?? ddRf.hAnsi) dd.asciiFont = ddRf.ascii ?? ddRf.hAnsi
    // an rPrDefault naming no Latin slot is Times New Roman in Word (10 pt without
    // w:sz): the theme body face applies only through a theme reference
    else if (!rfAttrs['w:asciiTheme'] && !rfAttrs['w:hAnsiTheme']) {
      dd.asciiFont = 'Times New Roman'
      if (!sz) dd.sizeHalfPoints = 20
    }
    // docDefaults keeps the lang-based backfill below for the empty-slot case
    if (ddRf.eastAsia && !ddRf.eaSlotEmpty) dd.eastAsiaFont = ddRf.eastAsia
    if (rfAttrs['w:eastAsiaTheme']) dd.eaThemeSlot = true
    if (ddRf.cs) dd.csFont = ddRf.cs
    // Empty EA slot + w:lang w:eastAsia backfill: when the backfill would fire,
    // a face settings.xml themeFontLang resolves (script table / probed locale
    // defaults) outranks the often-stale docDefaults w:lang. Without a firing
    // backfill the slot stays empty — themeFontLang alone must not invent a
    // doc-level EA face (it would reroute PUA/CJK fallback in Latin documents).
    const eaLang = rPr ? attrsOf(findChild(rPr, 'w:lang') ?? {})['w:eastAsia'] : undefined
    if (eaLang) dd.eastAsiaLang = eaLang
    if (!dd.eastAsiaFont && eaLang) {
      const eaDefault = EA_LANG_DEFAULT_FONT[eaLang.toLowerCase()]
      if (eaDefault) {
        const ddEaTheme =
          ddRf.eaSlotEmpty && themeFonts
            ? themeLangEaSlotFont(themeFonts, rfAttrs['w:eastAsiaTheme'])
            : undefined
        dd.eastAsiaFont = ddEaTheme ?? eaDefault
        dd.eaFromLang = true
        if (ddRf.eaSlotEmpty) dd.eaSlotEmpty = true
      }
    }
    if (rPr) {
      if (onOffOf(rPr, 'w:b')) dd.bold = true
      if (onOffOf(rPr, 'w:i')) dd.italic = true
      if (onOffOf(rPr, 'w:bCs')) dd.boldCs = true
      if (onOffOf(rPr, 'w:iCs')) dd.italicCs = true
      const color = colorFrom(rPr, theme)
      if (color) dd.color = color
      const kern = attrsOf(findChild(rPr, 'w:kern') ?? {})['w:val']
      if (kern !== undefined) dd.kernHalfPoints = parseInt(kern, 10) || 0
      const otf = w14OpenTypeOf(rPr)
      if (otf) dd.otf = otf
      const lang = attrsOf(findChild(rPr, 'w:lang') ?? {})['w:val']
      if (lang) dd.lang = lang
      if (onOffOf(rPr, 'w:rtl')) dd.rtl = true
    }
    const pPrDefault = findChild(defaultsNode, 'w:pPrDefault')
    if (!pPrDefault) Object.assign(dd, BUILT_IN_PARA_DEFAULTS)
    else declaredPPrDefault = true
    const pPr = findChild(pPrDefault ?? {}, 'w:pPr')
    const spacingAttrs = pPr ? attrsOf(findChild(pPr, 'w:spacing') ?? {}) : {}
    if (spacingAttrs['w:line']) {
      const line = lineTwipsOf(spacingAttrs['w:line'])
      const rule = (spacingAttrs['w:lineRule'] ?? 'auto') as 'auto' | 'atLeast' | 'exact'
      if (line > 0) {
        dd.lineRawTwips = line
        dd.lineRule = rule
        if (rule === 'auto') dd.lineSpacing = line / 240
      }
    }
    if (spacingAttrs['w:before'] !== undefined) {
      dd.spaceBeforeTwips = parseInt(spacingAttrs['w:before'], 10) || 0
    }
    if (spacingAttrs['w:after'] !== undefined) {
      dd.spaceAfterTwips = parseInt(spacingAttrs['w:after'], 10) || 0
    }
    if (spacingAttrs['w:beforeAutospacing'] !== undefined)
      dd.spaceBeforeAuto =
        spacingAttrs['w:beforeAutospacing'] === '1' ||
        spacingAttrs['w:beforeAutospacing'] === 'true'
    if (spacingAttrs['w:afterAutospacing'] !== undefined)
      dd.spaceAfterAuto =
        spacingAttrs['w:afterAutospacing'] === '1' || spacingAttrs['w:afterAutospacing'] === 'true'
    if (pPr && onOffOf(pPr, 'w:suppressAutoHyphens')) dd.suppressAutoHyphens = true
    if (pPr && onOffOf(pPr, 'w:adjustRightInd') === false) dd.adjustRightInd = false
    if (pPr && onOffOf(pPr, 'w:bidi')) dd.bidi = true
    if (pPr && onOffOf(pPr, 'w:widowControl') === false) dd.widowControl = false
    const ddBorders = pPr ? paraBorderSidesOf(pPr, theme) : undefined
    if (ddBorders) dd.borderSides = ddBorders
    const ddInd = pPr ? findChild(pPr, 'w:ind') : undefined
    if (ddInd) {
      const { left, right, firstLine } = indentTwipsOf(ddInd)
      if (left !== undefined) dd.indentLeftTwips = left
      if (right !== undefined) dd.indentRightTwips = right
      if (firstLine !== undefined) dd.indentFirstLineTwips = firstLine
      const chars = charIndentsOf(ddInd)
      if (chars) dd.indentChars = chars
    }
    if (Object.keys(dd).length > 0) docDefaults = dd
  }
  const linkedTemplate = await linksNormalTemplate(zip)
  // only values the package wrote itself count; the built-in fallback above is not a declaration
  const normalOverrides =
    linkedTemplate && declaredPPrDefault ? normalTemplateOverrides(docDefaults ?? {}) : undefined
  if (linkedTemplate) docDefaults = applyNormalTemplate(docDefaults ?? {})

  const basedOnIds = new Map<string, string>()
  const ownNumPrs = new Map<string, OwnNumPr>()
  const linkedIds = new Map<string, string>()
  // styles with an explicit w:outlineLvl 9 (body text, e.g. TOCHeading basedOn Heading1)
  const outlineOffIds = new Set<string>()
  for (const styleNode of findChildren(root, 'w:style')) {
    const attrs = attrsOf(styleNode)
    const type = attrs['w:type']
    const styleId = attrs['w:styleId']
    if (!styleId) continue
    if (type === 'numbering') {
      const numId = attrsOf(
        findChild(findChild(findChild(styleNode, 'w:pPr') ?? {}, 'w:numPr') ?? {}, 'w:numId') ?? {},
      )['w:val']
      listStyles.push({
        styleId,
        name: attrsOf(findChild(styleNode, 'w:name') ?? {})['w:val'] ?? styleId,
        ...(numId !== undefined && numId !== '0' ? { numId } : {}),
        ...(attrs['w:customStyle'] === '1' ? { custom: true } : {}),
        ...(attrs['w:default'] === '1' ? { isDefault: true } : {}),
      })
      continue
    }
    if (type !== 'paragraph' && type !== 'character' && type !== 'table') continue
    const name = attrsOf(findChild(styleNode, 'w:name') ?? {})['w:val'] ?? styleId
    let headingLevel: number | undefined
    if (type === 'paragraph') {
      const nameMatch = /^heading\s*([1-9])$/i.exec(name) ?? /^Heading([1-9])$/.exec(styleId)
      if (nameMatch) headingLevel = parseInt(nameMatch[1], 10)
      else {
        const pPr = findChild(styleNode, 'w:pPr')
        const outline = pPr ? attrsOf(findChild(pPr, 'w:outlineLvl') ?? {})['w:val'] : undefined
        if (outline !== undefined) {
          const lvl = parseInt(outline, 10)
          if (lvl >= 0 && lvl <= 8) headingLevel = lvl + 1
          else outlineOffIds.add(styleId)
        }
      }
    }
    const basedOn = attrsOf(findChild(styleNode, 'w:basedOn') ?? {})['w:val']
    if (basedOn) basedOnIds.set(styleId, basedOn)
    const link = attrsOf(findChild(styleNode, 'w:link') ?? {})['w:val']
    if (link) linkedIds.set(styleId, link)
    const uiPriorityRaw = attrsOf(findChild(styleNode, 'w:uiPriority') ?? {})['w:val']
    const uiPriority =
      uiPriorityRaw !== undefined && /^\d+$/.test(uiPriorityRaw)
        ? parseInt(uiPriorityRaw, 10)
        : undefined
    let numPr: StyleInfo['numPr']
    if (type === 'paragraph') {
      const styleNumPr = findChild(findChild(styleNode, 'w:pPr') ?? {}, 'w:numPr')
      if (styleNumPr) {
        const numId = attrsOf(findChild(styleNumPr, 'w:numId') ?? {})['w:val']
        const ilvlRaw = attrsOf(findChild(styleNumPr, 'w:ilvl') ?? {})['w:val']
        const own: OwnNumPr = {}
        if (numId !== undefined) own.numId = numId
        if (ilvlRaw !== undefined) own.ilvl = parseInt(ilvlRaw, 10) || 0
        ownNumPrs.set(styleId, own)
        numPr = mergeNumPr(own, undefined)
      }
    }
    styles.set(styleId, {
      styleId,
      name,
      type,
      headingLevel,
      headingOutlineOff: outlineOffIds.has(styleId) ? true : undefined,
      collapsed:
        type === 'paragraph'
          ? onOffOf(findChild(styleNode, 'w:pPr') ?? {}, 'w15:collapsed')
          : undefined,
      basedOn,
      semiHidden: onOffOf(styleNode, 'w:semiHidden'),
      qFormat: onOffOf(styleNode, 'w:qFormat'),
      uiPriority,
      unhideWhenUsed: onOffOf(styleNode, 'w:unhideWhenUsed'),
      custom:
        attrs['w:customStyle'] === '1' || attrs['w:customStyle'] === 'true' ? true : undefined,
      display: type === 'table' ? undefined : styleDisplayOf(styleNode, theme, themeFonts),
      tableDisplay:
        type === 'table' ? tableStyleDisplayOf(styleNode, theme, themeFonts) : undefined,
      numPr,
      isDefault: attrs['w:default'] === '1' || attrs['w:default'] === 'true' ? true : undefined,
    })
  }

  // Word's effective default per style type: the last w:default="1" wins. When a
  // type declares none, Word does NOT use ECMA-376's first-of-type rule — it falls
  // back to a style id/named "Normal", else to built-in defaults (docDefaults only).
  {
    const declared = new Map<string, StyleInfo>()
    const normalOfType = new Map<string, StyleInfo>()
    for (const info of styles.values()) {
      if (info.isDefault) declared.set(info.type, info)
      if (
        !normalOfType.has(info.type) &&
        (info.styleId.toLowerCase() === 'normal' || info.name.toLowerCase() === 'normal')
      ) {
        normalOfType.set(info.type, info)
      }
      info.isDefault = undefined
    }
    for (const type of new Set([...declared.keys(), ...normalOfType.keys()])) {
      const pick = declared.get(type) ?? normalOfType.get(type)
      if (pick) pick.isDefault = true
    }
    // Normal.dotm's Normal has no own props and no basedOn; drop the parent link
    // too, or basedOn resolution below copies the parent's props straight back
    const normal = linkedTemplate && (normalOfType.get('paragraph') ?? declared.get('paragraph'))
    if (normal) {
      normal.display = normalOverrides
      normal.basedOn = undefined
      basedOnIds.delete(normal.styleId)
      ownNumPrs.delete(normal.styleId)
      normal.numPr = undefined
    }
  }

  // resolve basedOn chains: a style inherits every display prop it doesn't set itself
  const resolved = new Set<string>()
  const resolve = (styleId: string, seen: Set<string>): StyleInfo | undefined => {
    const info = styles.get(styleId)
    if (!info) return undefined
    const parentId = basedOnIds.get(styleId)
    if (resolved.has(styleId) || !parentId || seen.has(styleId)) return info
    seen.add(styleId)
    const parent = resolve(parentId, seen)
    resolved.add(styleId)
    if (parent?.display) {
      const own = info.display
      info.display = { ...parent.display, ...(own ?? {}) }
      // w:ind character attributes layer per component: a child's twips-only
      // w:ind keeps the parent's *Chars, a child's explicit zero cancels it
      if (parent.display.indentChars && own?.indentChars) {
        info.display.indentChars = mergeCharIndents(parent.display.indentChars, own.indentChars)
      }
      // w14 typography merges per element: a child's ligatures keep the parent's stylistic sets
      if (parent.display.otf && own?.otf) {
        info.display.otf = { ...parent.display.otf, ...own.otf }
      }
      // pBdr merges per side too: a child's explicit none cancels one parent side only
      if (parent.display.borderSides && own?.borderSides) {
        info.display.borderSides = { ...parent.display.borderSides, ...own.borderSides }
      }
      // w:tabs merge per position: a child stop (or w:val="clear") replaces the
      // parent's stop at that position, the rest of the parent's stops stay
      if (parent.display.tabStops && own?.tabStops) {
        const merged = [
          ...parent.display.tabStops.filter((p) => !own.tabStops!.some((o) => o.pos === p.pos)),
          ...own.tabStops.filter((o) => o.val !== 'clear'),
        ].sort((a, b) => a.pos - b.pos)
        if (merged.length > 0) info.display.tabStops = merged
        else delete info.display.tabStops
      }
      if (Object.keys(info.display).length === 0) info.display = undefined
    }
    if (parent?.tableDisplay) {
      info.tableDisplay = mergeTableDisplay(parent.tableDisplay, info.tableDisplay)
    }
    if (
      info.type === 'paragraph' &&
      info.headingLevel === undefined &&
      !info.headingOutlineOff &&
      parent?.headingLevel
    ) {
      info.headingLevel = parent.headingLevel
      info.headingLevelInherited = true
    }
    if (info.collapsed === undefined && parent?.collapsed !== undefined)
      info.collapsed = parent.collapsed
    if (info.type === 'paragraph' && (ownNumPrs.has(styleId) || parent?.numPr)) {
      info.numPr = mergeNumPr(ownNumPrs.get(styleId) ?? {}, parent?.numPr)
    }
    return info
  }
  for (const styleId of styles.keys()) resolve(styleId, new Set())
  // pPrDefault w:ind is the root of every paragraph style's indent chain (Word
  // probe 2026-10-29: Normal, a Normal-based style and a style without
  // w:basedOn all take it; a style's own w:ind overrides per attribute)
  if (
    docDefaults &&
    (docDefaults.indentLeftTwips !== undefined ||
      docDefaults.indentRightTwips !== undefined ||
      docDefaults.indentFirstLineTwips !== undefined ||
      docDefaults.indentChars)
  ) {
    for (const info of styles.values()) {
      if (info.type !== 'paragraph') continue
      const d: StyleDisplay = { ...info.display }
      if (d.indentLeftTwips === undefined && docDefaults.indentLeftTwips !== undefined)
        d.indentLeftTwips = docDefaults.indentLeftTwips
      if (d.indentRightTwips === undefined && docDefaults.indentRightTwips !== undefined)
        d.indentRightTwips = docDefaults.indentRightTwips
      if (d.indentFirstLineTwips === undefined && docDefaults.indentFirstLineTwips !== undefined)
        d.indentFirstLineTwips = docDefaults.indentFirstLineTwips
      if (docDefaults.indentChars)
        d.indentChars = d.indentChars
          ? mergeCharIndents(docDefaults.indentChars, d.indentChars)
          : docDefaults.indentChars
      info.display = d
    }
  }
  if (docDefaults?.borderSides) {
    for (const info of styles.values()) {
      if (info.type !== 'paragraph') continue
      info.display = {
        ...info.display,
        borderSides: { ...docDefaults.borderSides, ...info.display?.borderSides },
      }
    }
  }

  // linkedStyle (w:link): a paragraph style and a character style form one unit (Word
  // "linked styles"). A character-style shell with no rPr of its own takes the run
  // properties of its linked paragraph style. The reverse never happens: Word lays a
  // paragraph out from the paragraph style chain alone, even when the Char twin
  // carries properties (theme fonts, size) the paragraph style lacks.
  const RUN_KEYS = [
    'sizeHalfPoints',
    'color',
    'bold',
    'italic',
    'boldCs',
    'italicCs',
    'sizeCsHalfPoints',
    'rtl',
    'underline',
    'underlineStyle',
    'underlineColor',
    'strike',
    'font',
    'fontAscii',
    'eastAsiaFont',
    'csFont',
    'caps',
    'bdr',
    'shading',
    'textOutline',
    'textFill',
    'textReflection',
  ] as const
  for (const [fromId, toId] of linkedIds) {
    const a = styles.get(fromId)
    const b = styles.get(toId)
    if (!a || !b) continue
    // Word pairs linked styles both ways; a stray one-way w:link (a caption style
    // pointing at another paragraph style's character twin) contributes nothing
    const back = linkedIds.get(toId)
    if (back !== undefined && back !== fromId) continue
    for (const [self, other] of [
      [a, b],
      [b, a],
    ] as const) {
      if (self.type !== 'character' || other.type !== 'paragraph') continue
      const fill: Partial<StyleDisplay> = {}
      for (const key of RUN_KEYS) {
        if (self.display?.[key] === undefined && other.display?.[key] !== undefined) {
          ;(fill as Record<string, unknown>)[key] = other.display[key]
        }
      }
      if (Object.keys(fill).length > 0) self.display = { ...fill, ...(self.display ?? {}) }
    }
    if (a.type === 'character' && b.type === 'paragraph') a.linkedCharShell = true
    if (b.type === 'character' && a.type === 'paragraph') b.linkedCharShell = true
  }

  return { styles, docDefaults, listStyles }
}

function mergeTableDisplay(
  parent: TableStyleDisplay,
  child: TableStyleDisplay | undefined,
): TableStyleDisplay | undefined {
  const merged: TableStyleDisplay = { ...parent, ...(child ?? {}) }
  const DEEP = [
    'wholeTable',
    'firstRow',
    'firstCol',
    'lastCol',
    'lastRow',
    'band1Horz',
    'band2Horz',
    'paraSpacing',
  ] as const
  for (const key of DEEP) {
    const a = parent[key] as Record<string, unknown> | undefined
    const b = child?.[key] as Record<string, unknown> | undefined
    if (!a && !b) continue
    const m: Record<string, unknown> = { ...(a ?? {}), ...(b ?? {}) }
    for (const side of ['borders', 'cellMarTwips']) {
      if (a?.[side] && b?.[side]) {
        m[side] = { ...(a[side] as object), ...(b[side] as object) }
      }
    }
    merged[key] = m as never
  }
  return Object.keys(merged).length > 0 ? merged : undefined
}

/** w:pPr spacing / w:jc a table style (or one of its conditions) hands its cell paragraphs */
function tableParaProps(pPr: XNode | undefined): Pick<TableCondFormat, 'paraSpacing' | 'paraJc'> {
  const out: Pick<TableCondFormat, 'paraSpacing' | 'paraJc'> = {}
  if (!pPr) return out
  const jc = attrsOf(findChild(pPr, 'w:jc') ?? {})['w:val']
  if (jc) out.paraJc = jc
  const spacing = findChild(pPr, 'w:spacing')
  if (spacing) {
    const a = attrsOf(spacing)
    const ps: NonNullable<TableCondFormat['paraSpacing']> = {}
    const before = parseInt(a['w:before'] ?? '', 10)
    if (before >= 0 && a['w:before'] !== undefined) ps.beforeTwips = before
    const after = parseInt(a['w:after'] ?? '', 10)
    if (after >= 0 && a['w:after'] !== undefined) ps.afterTwips = after
    const line = lineTwipsOf(a['w:line'])
    if (line > 0) {
      ps.lineRawTwips = line
      const rule = (a['w:lineRule'] ?? 'auto') as 'auto' | 'atLeast' | 'exact'
      ps.lineRule = rule
      if (rule === 'auto') ps.lineSpacing = Math.round((line / 240) * 100) / 100
    }
    if (Object.keys(ps).length > 0) out.paraSpacing = ps
  }
  return out
}

/** fills / first-row formatting a table style contributes on screen */
function tableStyleDisplayOf(
  styleNode: XNode,
  theme?: ThemeColors | null,
  themeFonts?: ThemeFonts | null,
): TableStyleDisplay | undefined {
  const display: TableStyleDisplay = {}
  const shdFill = (node: XNode | undefined): string | undefined => {
    const shd = node ? findChild(node, 'w:shd') : undefined
    const a = attrsOf(shd ?? {})
    const fill = a['w:fill'] && a['w:fill'] !== 'auto' ? stripHash(a['w:fill']) : undefined
    // a pattern keeps its literal fill here: its ink is not part of this model
    const plain = !a['w:val'] || a['w:val'] === 'clear' || a['w:val'] === 'nil'
    return plain && a['w:themeFill'] ? (tableShdFill(shd, theme) ?? fill) : fill
  }
  const baseFill = shdFill(findChild(styleNode, 'w:tcPr'))
  if (baseFill) display.fill = baseFill
  const szHalfOf = (rPr: XNode | undefined): number | undefined => {
    const val = parseInt(attrsOf(findChild(rPr ?? {}, 'w:sz') ?? {})['w:val'] ?? '', 10)
    return val > 0 ? val : undefined
  }
  const styleRPr = findChild(styleNode, 'w:rPr')
  if (styleRPr) {
    const wholeTable: NonNullable<TableStyleDisplay['wholeTable']> = {}
    const color = colorFrom(styleRPr, theme)
    if (color) wholeTable.color = color
    if (boolProp(styleRPr, 'w:b')) wholeTable.bold = true
    if (boolProp(styleRPr, 'w:i')) wholeTable.italic = true
    const sz = szHalfOf(styleRPr)
    if (sz) wholeTable.sizeHalfPoints = sz
    const kern = attrsOf(findChild(styleRPr, 'w:kern') ?? {})['w:val']
    if (kern !== undefined) wholeTable.kernHalfPoints = parseInt(kern, 10) || 0
    if (Object.keys(wholeTable).length > 0) display.wholeTable = wholeTable
  }
  for (const cond of findChildren(styleNode, 'w:tblStylePr')) {
    const type = attrsOf(cond)['w:type']
    const tcPr = findChild(cond, 'w:tcPr')
    const fill = shdFill(tcPr)
    if (type === 'firstRow' || type === 'firstCol' || type === 'lastCol' || type === 'lastRow') {
      const rPr = findChild(cond, 'w:rPr')
      const fmt: TableCondFormat = {}
      if (fill) fmt.fill = fill
      if (rPr && boolProp(rPr, 'w:b')) fmt.bold = true
      if (rPr && boolProp(rPr, 'w:i')) fmt.italic = true
      const color = colorFrom(rPr, theme)
      if (color) fmt.color = color
      const sz = szHalfOf(rPr)
      if (sz) fmt.sizeHalfPoints = sz
      if (rPr) {
        const capsOn = onOffOf(rPr, 'w:caps')
        const smallCapsOn = onOffOf(rPr, 'w:smallCaps')
        if (capsOn) fmt.caps = 'all'
        else if (smallCapsOn) fmt.caps = 'small'
        else if (capsOn === false || smallCapsOn === false) fmt.caps = 'none'
        const rf = themedRFonts(attrsOf(findChild(rPr, 'w:rFonts') ?? {}), themeFonts)
        if (rf.ascii) fmt.fontAscii = rf.ascii
        const spc = parseInt(attrsOf(findChild(rPr, 'w:spacing') ?? {})['w:val'] ?? '', 10)
        if (!Number.isNaN(spc)) fmt.charSpacingTwips = spc
      }
      const borders = mergedBorderLinesOf(tcPr, 'w:tcBorders', false, theme)
      if (borders) fmt.borders = borders
      const tcMar = cellMarginsOf(findChild(tcPr ?? {}, 'w:tcMar'))
      if (tcMar) fmt.cellMarTwips = tcMar
      Object.assign(fmt, tableParaProps(findChild(cond, 'w:pPr')))
      if (Object.keys(fmt).length > 0) display[type] = fmt
    } else if (type === 'band1Horz' || type === 'band2Horz') {
      if (fill) display[type === 'band1Horz' ? 'band1Fill' : 'band2Fill'] = fill
      const fmt: TableCondFormat = {}
      const borders = mergedBorderLinesOf(tcPr, 'w:tcBorders', false, theme)
      if (borders) fmt.borders = borders
      const tcMar = cellMarginsOf(findChild(tcPr ?? {}, 'w:tcMar'))
      if (tcMar) fmt.cellMarTwips = tcMar
      if (Object.keys(fmt).length > 0) display[type] = fmt
    }
  }
  const styleTblPr = findChild(styleNode, 'w:tblPr')
  const bandSize = rowBandSizeOf(styleTblPr)
  if (bandSize) display.rowBandSize = bandSize
  const borders = mergedBorderLinesOf(styleTblPr, 'w:tblBorders', true, theme)
  if (borders) display.borders = borders
  const cellMar = cellMarginsOf(findChild(styleTblPr ?? {}, 'w:tblCellMar'))
  if (cellMar) display.cellMarTwips = cellMar
  Object.assign(display, tableParaProps(findChild(styleNode, 'w:pPr')))
  return Object.keys(display).length > 0 ? display : undefined
}

/**
 * Style-chain run props under Word's rtl selection (probed, Word for Mac 2026-08):
 * rtl runs read only the Cs twins (w:bCs/w:iCs/w:szCs), non-rtl runs read only the
 * base props — no cross-fallback. Pass the run's cs flag; callers without run
 * context (style gallery previews, caret defaults) pass false (= non-rtl).
 */
export function styleRunFormat(
  display: StyleDisplay | undefined,
  cs: boolean,
): Pick<StyleDisplay, 'bold' | 'italic' | 'sizeHalfPoints'> {
  if (!display) return {}
  return cs
    ? { bold: display.boldCs, italic: display.italicCs, sizeHalfPoints: display.sizeCsHalfPoints }
    : { bold: display.bold, italic: display.italic, sizeHalfPoints: display.sizeHalfPoints }
}

export type CsFormat = { sizeHalfPoints: number; bold: boolean; italic: boolean }

/**
 * Cs set a paragraph hands its rtl runs for the twins they do not carry: paragraph
 * style, then docDefaults. A twin nobody sets is regular / 10pt — the base w:b /
 * w:sz of the chain never leak in (prod corpus 20261021 sample 007: a Heading1
 * `<w:b/><w:sz 32/>` run with only `<w:rtl/>` is 11pt regular in Word).
 */
export function paraCsFormat(
  paraStyle: StyleDisplay | undefined,
  docDefaults: DocDefaults | undefined,
): CsFormat {
  const p = styleRunFormat(paraStyle, true)
  return {
    sizeHalfPoints: p.sizeHalfPoints ?? docDefaults?.sizeCsHalfPoints ?? 20,
    bold: p.bold ?? docDefaults?.boldCs ?? false,
    italic: p.italic ?? docDefaults?.italicCs ?? false,
  }
}

/** w:bdr -> Run.bdr; undefined for none/nil */
export function runBorderOf(bdrNode: XNode): Run['bdr'] {
  const bdr = attrsOf(bdrNode)
  if (!bdr['w:val'] || bdr['w:val'] === 'none' || bdr['w:val'] === 'nil') return undefined
  return {
    val: bdr['w:val'],
    sz: parseInt(bdr['w:sz'] ?? '', 10) || 4,
    ...(bdr['w:color'] && bdr['w:color'] !== 'auto' ? { color: stripHash(bdr['w:color']) } : {}),
    ...(parseInt(bdr['w:space'] ?? '', 10) > 0 ? { space: parseInt(bdr['w:space'], 10) } : {}),
  }
}

/** display-only formatting the style contributes on screen (Word renders these from styles.xml) */
function styleDisplayOf(
  styleNode: XNode,
  theme?: ThemeColors | null,
  themeFonts?: ThemeFonts | null,
): StyleDisplay | undefined {
  const display: StyleDisplay = {}
  const rPr = findChild(styleNode, 'w:rPr')
  if (rPr) {
    const sz = attrsOf(findChild(rPr, 'w:sz') ?? {})['w:val']
    if (sz) display.sizeHalfPoints = parseInt(sz, 10) || undefined
    const color = colorFrom(rPr, theme) ?? autoColorOf(rPr)
    if (color) display.color = color
    const bold = onOffOf(rPr, 'w:b')
    if (bold !== undefined) display.bold = bold
    const italic = onOffOf(rPr, 'w:i')
    if (italic !== undefined) display.italic = italic
    // Cs twins carried separately: the consuming run picks the set by its rtl flag
    // (styleRunFormat); consumers without run context read the base props (= non-rtl)
    const boldCs = onOffOf(rPr, 'w:bCs')
    if (boldCs !== undefined) display.boldCs = boldCs
    const italicCs = onOffOf(rPr, 'w:iCs')
    if (italicCs !== undefined) display.italicCs = italicCs
    const szCs = attrsOf(findChild(rPr, 'w:szCs') ?? {})['w:val']
    if (szCs) display.sizeCsHalfPoints = parseInt(szCs, 10) || undefined
    const rtl = onOffOf(rPr, 'w:rtl')
    if (rtl !== undefined) display.rtl = rtl
    const u = attrsOf(findChild(rPr, 'w:u') ?? {})['w:val']
    if (u) display.underline = u !== 'none'
    if (u && u !== 'none') {
      // set even when plain, so a derived style's single line replaces an inherited double
      display.underlineStyle = u
      display.underlineColor = attrsOf(findChild(rPr, 'w:u') ?? {})['w:color'] ?? 'auto'
    }
    const strike = onOffOf(rPr, 'w:strike')
    if (strike !== undefined) display.strike = strike
    const bdrNode = findChild(rPr, 'w:bdr')
    const bdr = bdrNode ? runBorderOf(bdrNode) : undefined
    if (bdr) display.bdr = bdr
    const rf = themedRFonts(attrsOf(findChild(rPr, 'w:rFonts') ?? {}), themeFonts)
    const font = rf.eastAsia ?? rf.ascii
    if (rf.ascii) display.fontAscii = rf.ascii
    if (rf.eastAsia && !rf.eaSlotEmpty) display.eastAsiaFont = rf.eastAsia
    if (rf.cs) display.csFont = rf.cs
    if (font) display.font = font
    if (rf.eaSlotEmpty && font && font === rf.eastAsia) display.eaSlotEmpty = true
    const spc = parseInt(attrsOf(findChild(rPr, 'w:spacing') ?? {})['w:val'] ?? '', 10)
    if (!Number.isNaN(spc)) display.charSpacingTwips = spc
    const kern = attrsOf(findChild(rPr, 'w:kern') ?? {})['w:val']
    if (kern !== undefined) display.kernHalfPoints = parseInt(kern, 10) || 0
    const otf = w14OpenTypeOf(rPr)
    if (otf) display.otf = otf
    const langAttrs = attrsOf(findChild(rPr, 'w:lang') ?? {})
    if (langAttrs['w:eastAsia']) display.eastAsiaLang = langAttrs['w:eastAsia']
    if (langAttrs['w:val']) display.lang = langAttrs['w:val']
    const capsOn = onOffOf(rPr, 'w:caps')
    const smallCapsOn = onOffOf(rPr, 'w:smallCaps')
    if (capsOn) display.caps = 'all'
    else if (smallCapsOn) display.caps = 'small'
    else if (capsOn === false || smallCapsOn === false) display.caps = 'none'
    const shading = shdDisplayFill(findChild(rPr, 'w:shd'), theme)
    if (shading) display.shading = shading
    const outline = w14TextOutlineOf(rPr, theme)
    if (outline) display.textOutline = outline
    const textFill = textFillBeyondColor(w14TextFillOf(rPr, theme), display.color)
    if (textFill) display.textFill = textFill
    if (findChild(rPr, 'w14:reflection')) display.textReflection = w14ReflectionOf(rPr) ?? null
    // w:specVanish marks a style separator, not hidden text
    const vanish = onOffOf(rPr, 'w:vanish')
    if (vanish !== undefined && onOffOf(rPr, 'w:specVanish') !== true) display.vanish = vanish
    const snap = onOffOf(rPr, 'w:snapToGrid')
    if (snap !== undefined) display.snapToGrid = snap
  }
  const pPr = findChild(styleNode, 'w:pPr')
  if (pPr) {
    const spacing = attrsOf(findChild(pPr, 'w:spacing') ?? {})
    const line = lineTwipsOf(spacing['w:line'])
    if (line > 0) {
      const rule = (spacing['w:lineRule'] ?? 'auto') as 'auto' | 'atLeast' | 'exact'
      display.lineRule = rule
      display.lineRawTwips = line
      if (rule === 'auto') {
        display.lineSpacing = line / 240
      }
    }
    if (spacing['w:before'] !== undefined) {
      display.spaceBeforeTwips = parseInt(spacing['w:before'], 10) || 0
    }
    if (spacing['w:after'] !== undefined) {
      display.spaceAfterTwips = parseInt(spacing['w:after'], 10) || 0
    }
    // tri-state so a child style's explicit "0" overrides the basedOn chain's auto
    if (spacing['w:beforeAutospacing'] !== undefined)
      display.spaceBeforeAuto =
        spacing['w:beforeAutospacing'] === '1' || spacing['w:beforeAutospacing'] === 'true'
    if (spacing['w:afterAutospacing'] !== undefined)
      display.spaceAfterAuto =
        spacing['w:afterAutospacing'] === '1' || spacing['w:afterAutospacing'] === 'true'
    if (boolProp(pPr, 'w:keepNext')) display.keepNext = true
    if (boolProp(pPr, 'w:keepLines')) display.keepLines = true
    {
      const sln = onOffOf(pPr, 'w:suppressLineNumbers')
      if (sln !== undefined) display.suppressLineNumbers = sln
    }
    {
      const pbb = onOffOf(pPr, 'w:pageBreakBefore')
      if (pbb !== undefined) display.pageBreakBefore = pbb
    }
    {
      const wc = onOffOf(pPr, 'w:widowControl')
      if (wc !== undefined) display.widowControl = wc
    }
    {
      const sah = onOffOf(pPr, 'w:suppressAutoHyphens')
      if (sah !== undefined) display.suppressAutoHyphens = sah
    }
    {
      const ari = onOffOf(pPr, 'w:adjustRightInd')
      if (ari !== undefined) display.adjustRightInd = ari
    }
    {
      // tri-state so a child style's explicit off survives the basedOn merge
      const ctx = onOffOf(pPr, 'w:contextualSpacing')
      if (ctx !== undefined) display.contextualSpacing = ctx
    }
    const autoSpace = autoSpaceFlagsOf(pPr)
    if (autoSpace.de !== undefined) display.autoSpaceDE = autoSpace.de
    if (autoSpace.dn !== undefined) display.autoSpaceDN = autoSpace.dn
    const wordWrap = onOffOf(pPr, 'w:wordWrap')
    if (wordWrap !== undefined) display.wordWrap = wordWrap
    const overflowPunct = onOffOf(pPr, 'w:overflowPunct')
    if (overflowPunct !== undefined) display.overflowPunct = overflowPunct
    const jc = attrsOf(findChild(pPr, 'w:jc') ?? {})['w:val']
    if (jc === 'center' || jc === 'right' || jc === 'left' || jc === 'justify') display.align = jc
    else if (jc === 'both' || /kashida$|^thaiDistribute$/i.test(jc ?? '')) display.align = 'justify'
    else if (jc === 'distribute') display.align = 'distribute'
    const bidi = onOffOf(pPr, 'w:bidi')
    if (bidi !== undefined) display.bidi = bidi
    const shd = findChild(pPr, 'w:shd')
    const shdDisp = shdDisplayFill(shd, theme)
    if (shdDisp) display.shadingFill = shdDisp
    else if (shd) display.shadingFill = 'auto'
    const borderSides = paraBorderSidesOf(pPr, theme)
    if (borderSides) display.borderSides = borderSides
    const stops = tabStopsOf(pPr)
    if (stops) display.tabStops = stops
    const ind = findChild(pPr, 'w:ind')
    if (ind) {
      const { left, right, firstLine } = indentTwipsOf(ind)
      if (left !== undefined) display.indentLeftTwips = left
      if (right !== undefined) display.indentRightTwips = right
      if (firstLine !== undefined) display.indentFirstLineTwips = firstLine
      // character-unit indents depend on each paragraph's text; kept raw (explicit
      // zeros included, they cancel an inherited value) for the parser
      const chars = charIndentsOf(ind)
      if (chars) display.indentChars = chars
    }
  }
  return Object.keys(display).length > 0 ? display : undefined
}

/** the w14 OpenType elements of an rPr (run, style or rPrDefault); a key is present only when its element is */
export function w14OpenTypeOf(rPr: XNode): RunOpenType | undefined {
  const val = (tag: string) => {
    const node = findChild(rPr, tag)
    return node ? (attrsOf(node)['w14:val'] ?? '') : undefined
  }
  const off = (v: string) => v === '0' || v === 'false' || v === 'off'
  const out: RunOpenType = {}
  const ligatures = val('w14:ligatures')
  if (ligatures) out.ligatures = ligatures
  const numForm = val('w14:numForm')
  if (numForm === 'default' || numForm === 'lining' || numForm === 'oldStyle') out.numForm = numForm
  const numSpacing = val('w14:numSpacing')
  if (numSpacing === 'default' || numSpacing === 'proportional' || numSpacing === 'tabular')
    out.numSpacing = numSpacing
  const sets = findChild(rPr, 'w14:stylisticSets')
  if (sets) {
    out.stylisticSets = childrenOf(sets)
      .filter((n) => nameOf(n) === 'w14:styleSet' && !off(attrsOf(n)['w14:val'] ?? ''))
      .map((n) => parseInt(attrsOf(n)['w14:id'] ?? '', 10))
      .filter((id) => id >= 1 && id <= 20)
  }
  const alts = val('w14:cntxtAlts')
  if (alts !== undefined) out.cntxtAlts = !off(alts)
  return Object.keys(out).length > 0 ? out : undefined
}
