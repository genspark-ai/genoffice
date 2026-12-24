/**
 * RTF to .docx: the draft model the reader collects is mapped onto the model
 * the .doc reader produces, so one writer serves both. Character positions are
 * invented in reading order; the writer only uses them to order and key things.
 */
import { writeLegacyDocx } from '../docx-writer'
import { LegacyDocError, isLegacyDocError } from '../errors'
import type { FontEntry } from '../fonts'
import {
  COLOR_BY_INDEX,
  type CharacterFormatting,
  type FormattedParagraph,
  type FormattedRun,
  type ParagraphBorder,
  type ParagraphFormatting,
} from '../formatting'
import type { HeaderFooterStory, SectionHeaderFooter } from '../headers'
import type { ListDefinition, ListLevel, ListLevelOverride, ListTables } from '../lists'
import type { LegacyNote } from '../notes'
import { reconcileTemplateToggles, templateStyleIdForName, type LegacyStyleDef } from '../resolve'
import type { SectionInfo } from '../sections'
import { legacyStyleId } from '../styles'
import type {
  BodyBlock,
  BorderLine,
  BorderStyles,
  LegacyDocBody,
  ParagraphListInfo,
  ParagraphPictures,
  TableCell,
  TableCellPadding,
  TableModel,
  TablePosition,
  TableRow,
} from '../tables'
import { SYMBOL_CODEPAGE, codepageOfCharset, isDoubleByteCodepage } from './codepage'
import type {
  BlockDraft,
  BorderDraft,
  CellDef,
  CellDraft,
  Chp,
  ListLevelDraft,
  Pap,
  ParaDraft,
  RowDef,
  RowDraft,
  RtfDocument,
  RunDraft,
  Side,
  StorySlot,
  TabDraft,
  TableDraft,
} from './model'
import { appendAll, readRtf } from './reader'

const SIDES: Side[] = ['top', 'left', 'bottom', 'right']
const STORY_SLOTS: StorySlot[] = [
  'oddHeader',
  'evenHeader',
  'firstHeader',
  'oddFooter',
  'evenFooter',
  'firstFooter',
]
const MAX_GRID_COLUMNS = 63
const NO_SPRMS = new Uint8Array(0)
const BULLET_FORMAT = 23
const MAX_TWIPS = 31680
const MIN_PAGE_TWIPS = 1440
const MAX_FONT_HALF_POINTS = 3276
const MAX_BORDER_EIGHTHS = 96
const MAX_COLUMNS = 45
const MAX_COUNTER = 32767

const clamp = (value: number, low: number, high: number): number =>
  Math.min(high, Math.max(low, value))
const twips = (value: number): number => clamp(value, -MAX_TWIPS, MAX_TWIPS)
const length = (value: number): number => clamp(value, 0, MAX_TWIPS)

/**
 * Without the control characters XML cannot hold, the writer's own private-use
 * markers and unpaired surrogates. Run text keeps the tab and break characters
 * the writer turns into elements; a name or other attribute value keeps none.
 */
function writable(text: string, breaks = true): string {
  let out = ''
  for (let at = 0; at < text.length; at++) {
    const code = text.charCodeAt(at)
    if (code >= 0x20 && code < 0xd800) {
      out += text[at]
    } else if (code < 0x20) {
      if (breaks && (code === 0x09 || code === 0x0a || code === 0x0b || code === 0x0c))
        out += text[at]
    } else if (code < 0xdc00) {
      const next = text.charCodeAt(at + 1)
      if (next >= 0xdc00 && next < 0xe000) out += text[at]! + text[++at]!
    } else if (code >= 0xe00a && code < 0xfffe) {
      out += text[at]
    }
  }
  return out
}

const attributeText = (text: string): string => writable(text, false).trim()

/** over every byte: pictures that share their first bytes are common, and a sampled hash puts them in one bucket */
export function pictureHash(bytes: Uint8Array): number {
  let hash = bytes.length
  for (let at = 0; at < bytes.length; at++) hash = (Math.imul(hash, 31) + bytes[at]!) | 0
  return hash
}

function sameBytes(a: Uint8Array, b: Uint8Array): boolean {
  if (a.length !== b.length) return false
  for (let at = 0; at < a.length; at++) if (a[at] !== b[at]) return false
  return true
}

/** what a story can hold: the writer supports links, lists and notes in the body only */
interface StoryRules {
  links: boolean
  lists: boolean
  notes: boolean
  pictures: boolean
}

const BODY_RULES: StoryRules = { links: true, lists: true, notes: true, pictures: true }
const HEADER_RULES: StoryRules = { links: false, lists: false, notes: false, pictures: true }
const NOTE_RULES: StoryRules = { links: false, lists: false, notes: false, pictures: false }

interface BuiltParagraph {
  paragraph: FormattedParagraph
  list?: ParagraphListInfo
  pictures?: ParagraphPictures
}

interface StyleRef {
  id: string
  template: boolean
}

function nearestHighlight(rgb: string): number {
  const value = parseInt(rgb, 16)
  let best = 7
  let bestDistance = Infinity
  for (const [index, color] of Object.entries(COLOR_BY_INDEX)) {
    const other = parseInt(color, 16)
    const distance =
      ((value >> 16) - (other >> 16)) ** 2 +
      (((value >> 8) & 255) - ((other >> 8) & 255)) ** 2 +
      ((value & 255) - (other & 255)) ** 2
    if (distance < bestDistance) {
      best = Number(index)
      bestDistance = distance
    }
  }
  return best
}

class Builder {
  private cp = 0
  readonly styleDefs: LegacyStyleDef[] = []
  readonly warnings: string[]
  private readonly usedLists = new Set<number>()
  private readonly pictureBytes = new Map<number, Uint8Array[]>()
  private readonly styleRefs = new Map<string, StyleRef | undefined>()
  private readonly plainRuns = new Map<Chp, CharacterFormatting>()
  private readonly styledRuns = new Map<Chp, CharacterFormatting>()
  private readonly tabStops = new WeakMap<TabDraft[], ParagraphFormatting['tabStops']>()

  constructor(private readonly doc: RtfDocument) {
    this.warnings = [...doc.warnings]
  }

  private warn(message: string): void {
    if (!this.warnings.includes(message)) this.warnings.push(message)
  }

  private fontName(index: number | undefined): string | undefined {
    if (index === undefined) return undefined
    const name = attributeText(this.doc.fonts.get(index)?.name ?? '')
    return name ? name : undefined
  }

  private isDoubleByteFont(index: number | undefined): boolean {
    const font = index === undefined ? undefined : this.doc.fonts.get(index)
    const codepage = font?.codepage ?? codepageOfCharset(font?.charset)
    return codepage !== undefined && isDoubleByteCodepage(codepage)
  }

  private color(index: number | undefined): string | undefined {
    return index ? this.doc.colors[index] : undefined
  }

  private styleRef(
    index: number | undefined,
    kind: 'paragraph' | 'character',
  ): StyleRef | undefined {
    if (index === undefined) return undefined
    const key = kind + index
    if (this.styleRefs.has(key)) return this.styleRefs.get(key)
    const style = this.doc.styles.get(index)
    let ref: StyleRef | undefined
    const name = attributeText(style?.name ?? '')
    const lower = name.toLowerCase()
    const skipped =
      !style ||
      name === '' ||
      style.kind !== kind ||
      lower === 'normal' ||
      lower === 'default paragraph font' ||
      lower.includes('hyperlink') ||
      (kind === 'paragraph' && index === 0)
    if (!skipped) {
      const template = templateStyleIdForName(name, kind)
      if (template) {
        ref = { id: template, template: true }
      } else {
        const istd = this.styleDefs.length + 1
        this.styleDefs.push({
          istd,
          kind,
          name,
          ...(kind === 'paragraph'
            ? { paragraph: this.paragraphFormatting(style.pap, false) }
            : {}),
          // the writer cannot state a direction as off, so a style gives none and each run states its own
          character: { ...this.characterFormatting(style.chp, false), rtl: undefined },
        })
        ref = { id: legacyStyleId(istd), template: false }
      }
    }
    this.styleRefs.set(key, ref)
    return ref
  }

  /**
   * RTF states every property of a run outright, so under a referenced style
   * each toggle the run leaves off is written as off, or the style's value
   * would show through.
   */
  private characterFormatting(chp: Chp, styled: boolean): CharacterFormatting {
    const cache = styled ? this.styledRuns : this.plainRuns
    const cached = cache.get(chp)
    if (cached) return cached
    const out: CharacterFormatting = {
      fontSizeHalfPoints: clamp(chp.size, 2, MAX_FONT_HALF_POINTS),
    }
    const characterStyle = this.styleRef(chp.style, 'character')
    const explicit = styled || characterStyle !== undefined
    if (characterStyle) out.styleId = characterStyle.id
    const toggle = (value: boolean | undefined): boolean | undefined =>
      value ? true : explicit ? false : undefined
    const set = <K extends keyof CharacterFormatting>(
      key: K,
      value: CharacterFormatting[K] | undefined,
    ): void => {
      if (value !== undefined) out[key] = value
    }
    set('bold', toggle(chp.bold))
    set('italic', toggle(chp.italic))
    set('rtl', chp.rtl ? true : undefined)
    set('strike', toggle(chp.strike))
    set('hidden', toggle(chp.hidden))
    if (chp.caps) out.caps = true
    else if (chp.smallCaps) out.smallCaps = true
    else if (explicit) out.caps = false
    if (chp.underline && chp.underline !== 'none') out.underline = chp.underline
    const color = this.color(chp.color)
    set('colorRgb', color ?? (explicit ? 'auto' : undefined))
    const highlight = this.color(chp.highlight)
    if (highlight) out.highlight = nearestHighlight(highlight)
    if (chp.vertical) out.verticalAlign = chp.vertical
    else if (explicit) out.verticalAlign = 'baseline'
    if (chp.spacingTwips) out.spacingTwips = twips(chp.spacingTwips)
    if (chp.scale && chp.scale !== 100) out.scalePercent = clamp(chp.scale, 1, 600)
    if (chp.positionHalfPoints)
      out.positionHalfPoints = clamp(chp.positionHalfPoints, -MAX_TWIPS / 10, MAX_TWIPS / 10)
    if (chp.lang) out.languageId = chp.lang
    if (chp.langFarEast) out.eastAsianLanguageId = chp.langFarEast
    const font = chp.font ?? this.doc.defaultFont
    const ascii = this.fontName(chp.loch ?? font)
    const eastAsia = this.fontName(chp.dbch ?? (this.isDoubleByteFont(font) ? font : undefined))
    if (ascii !== undefined || eastAsia !== undefined)
      out.fontNames = {
        ...(ascii !== undefined ? { ascii } : {}),
        ...(eastAsia !== undefined ? { eastAsia } : {}),
      }
    cache.set(chp, out)
    return out
  }

  private paragraphBorder(border: BorderDraft | undefined): ParagraphBorder | undefined {
    if (!border || border.style === '' || border.style === 'none') return undefined
    const color = this.color(border.color)
    return {
      widthEighths: clamp(Math.round(border.width * 0.4), 2, MAX_BORDER_EIGHTHS),
      spacePoints: clamp(Math.round(border.space / 20), 0, 31),
      ...(color ? { color } : {}),
    }
  }

  private paragraphFormatting(pap: Pap, withStyle: boolean): ParagraphFormatting {
    const out: ParagraphFormatting = {}
    const style = withStyle ? this.styleRef(pap.style, 'paragraph') : undefined
    const explicit = style !== undefined
    if (style) out.styleId = style.id
    if (pap.bidi) out.bidi = true
    if (pap.alignment && (pap.alignment !== 'left' || explicit || pap.bidi))
      out.alignment = pap.alignment
    else if (explicit && !pap.bidi) out.alignment = 'left'
    if (pap.left !== 0 || explicit) out.indentLeftTwips = twips(pap.left)
    if (pap.right !== 0 || explicit) out.indentRightTwips = twips(pap.right)
    if (pap.firstLine !== 0 || explicit) out.indentFirstLineTwips = twips(pap.firstLine)
    if (pap.before !== 0 || explicit) out.spacingBeforeTwips = length(pap.before)
    if (pap.after !== 0 || explicit) out.spacingAfterTwips = length(pap.after)
    if (pap.line !== 0) out.lineSpacing = { dyaLine: twips(pap.line), multiple: pap.lineMultiple }
    else if (explicit) out.lineSpacing = { dyaLine: 240, multiple: true }
    if (pap.keep || explicit) out.keepLines = Boolean(pap.keep)
    if (pap.keepNext || explicit) out.keepNext = Boolean(pap.keepNext)
    if (pap.pageBreakBefore || explicit) out.pageBreakBefore = Boolean(pap.pageBreakBefore)
    if (pap.tabs.length > 0) {
      // paragraphs that go on with the same stops share one list
      let stops = this.tabStops.get(pap.tabs)
      if (!stops) {
        stops = [...pap.tabs]
          .sort((a, b) => a.position - b.position)
          .map((tab) => ({
            positionTwips: twips(tab.position),
            alignment: tab.alignment,
            ...(tab.leader ? { leader: tab.leader } : {}),
          }))
        this.tabStops.set(pap.tabs, stops)
      }
      out.tabStops = stops
    }
    const borders: NonNullable<ParagraphFormatting['borders']> = {}
    for (const side of SIDES) {
      const border = this.paragraphBorder(pap.borders[side])
      if (border) borders[side] = border
    }
    if (Object.keys(borders).length > 0) out.borders = borders
    const fill = this.color(pap.shading)
    if (fill) out.shading = { pattern: 'clear', fill }
    if (style?.template) reconcileTemplateToggles(out, undefined, style.id)
    return out
  }

  /** the writer stores one media part per byte array, so equal pictures share one array */
  private sharedBytes(bytes: Uint8Array): Uint8Array {
    const hash = pictureHash(bytes)
    const candidates = this.pictureBytes.get(hash)
    if (!candidates) {
      this.pictureBytes.set(hash, [bytes])
      return bytes
    }
    const same = candidates.find((other) => sameBytes(other, bytes))
    if (same) return same
    candidates.push(bytes)
    return bytes
  }

  private listOf(pap: Pap): ParagraphListInfo | undefined {
    if (pap.list === undefined || pap.list < 1) return undefined
    const override = this.doc.overrides.get(pap.list)
    const list = override ? this.doc.lists.get(override.listId) : undefined
    if (!list || list.levels.length === 0) return undefined
    const ilvl = Math.min(pap.listLevel, list.levels.length - 1)
    this.usedLists.add(pap.list)
    return {
      kind: list.levels[ilvl]!.numberFormat === BULLET_FORMAT ? 'bullet' : 'ordered',
      numId: String(100 + pap.list),
      ilvl,
    }
  }

  private paragraph(draft: ParaDraft, rules: StoryRules): BuiltParagraph {
    const formatting = this.paragraphFormatting(draft.pap, true)
    const styled = formatting.styleId !== undefined
    const list = rules.lists ? this.listOf(draft.pap) : undefined
    const drafts: RunDraft[] = list ? draft.runs : [...draft.listText, ...draft.runs]
    const startCp = this.cp
    const runs: FormattedRun[] = []
    const inline: NonNullable<ParagraphPictures['inline']> = []
    let text = ''
    for (const run of drafts) {
      const runFormatting = this.characterFormatting(run.chp, styled)
      if (run.picture) {
        if (!rules.pictures) continue
        const cp = this.cp++
        const bytes = this.sharedBytes(run.picture.bytes)
        runs.push({ text: '', formatting: runFormatting, pictureCp: cp })
        inline.push({
          image: {
            cp,
            widthTwips: run.picture.widthTwips,
            heightTwips: run.picture.heightTwips,
            mediaType: run.picture.mediaType,
            bytes,
            warnings: [],
          },
          position: 'end',
        })
        continue
      }
      if (run.note) {
        if (!rules.notes) continue
        const cp = this.cp++
        runs.push({
          text: '',
          formatting: runFormatting,
          note: { cp, kind: run.note.kind, id: run.note.id, role: 'reference', custom: false },
        })
        continue
      }
      const runText = writable(run.text)
      if (runText === '' && !run.field) continue
      text += runText
      this.cp += runText.length
      runs.push({
        text: runText,
        formatting: runFormatting,
        ...(run.link && rules.links ? { link: run.link } : {}),
        ...(run.field ? { field: run.field } : {}),
      })
    }
    const paragraph: FormattedParagraph = {
      startCp,
      endCp: this.cp,
      text,
      formatting,
      runs,
      markFormatting: this.characterFormatting(draft.mark, styled),
    }
    this.cp++
    return {
      paragraph,
      ...(list ? { list } : {}),
      ...(inline.length > 0 ? { pictures: { inline } } : {}),
    }
  }

  private emptyParagraph(): FormattedParagraph {
    const paragraph: FormattedParagraph = {
      startCp: this.cp,
      endCp: this.cp,
      text: '',
      formatting: {},
      runs: [],
    }
    this.cp++
    return paragraph
  }

  private borderLine(border: BorderDraft | undefined): BorderLine | undefined {
    if (!border || border.style === '' || border.style === 'none') return undefined
    const color = this.color(border.color)
    return {
      style: border.style,
      widthEighths:
        border.width > 0 ? clamp(Math.round(border.width * 0.4), 2, MAX_BORDER_EIGHTHS) : 4,
      ...(color ? { color } : {}),
    }
  }

  private cell(
    draft: CellDraft | undefined,
    def: CellDef,
    inherited: Partial<Record<Side, BorderDraft>>,
    gridSpan: number,
    widthTwips: number,
    rules: StoryRules,
  ): TableCell {
    const cell: TableCell = { gridSpan, widthTwips, paragraphs: [] }
    const borderStyles: BorderStyles = {}
    for (const side of SIDES) {
      const line = this.borderLine(def.borders[side] ?? inherited[side])
      if (line) borderStyles[side] = line
    }
    if (Object.keys(borderStyles).length > 0) {
      cell.borders = {
        top: borderStyles.top !== undefined,
        left: borderStyles.left !== undefined,
        bottom: borderStyles.bottom !== undefined,
        right: borderStyles.right !== undefined,
      }
      cell.borderStyles = borderStyles
    }
    const fill = this.color(def.shading)
    if (fill) cell.shading = { pattern: 'clear', fill }
    if (def.vertical) cell.vertAlign = def.vertical
    if (def.verticalMerge) cell.verticalMerge = def.verticalMerge
    for (const side of SIDES) {
      const padding = def.padding[side]
      if (padding !== undefined) (cell.padding ??= {})[side] = length(padding)
    }
    const nestedAt = (index: number): void => {
      const tables = (draft?.nested.get(index) ?? [])
        .map((table) => this.table(table, rules))
        .filter((table): table is TableModel => table !== undefined)
      if (tables.length === 0) return
      cell.nestedTables ??= new Map()
      cell.nestedTables.set(index, tables)
    }
    const drafts = draft?.paragraphs ?? []
    drafts.forEach((paragraphDraft, index) => {
      nestedAt(index)
      const built = this.paragraph(paragraphDraft, rules)
      cell.paragraphs.push(built.paragraph)
      if (built.list) (cell.paragraphLists ??= new Map()).set(index, built.list)
      if (built.pictures) (cell.paragraphPictures ??= new Map()).set(index, built.pictures)
    })
    nestedAt(drafts.length)
    if (drafts.length === 0 && !cell.nestedTables?.has(0)) {
      cell.paragraphs.push(this.emptyParagraph())
    }
    return cell
  }

  private table(draft: TableDraft, rules: StoryRules): TableModel | undefined {
    const rows = draft.rows.map(rowLayout).filter((row) => row.cells.length > 0)
    if (rows.length === 0) return undefined
    let left = rows[0]!.left
    for (const row of rows) left = Math.min(left, row.left)
    const edges = gridEdges(rows, left)
    const indexOf = (position: number): number => {
      let best = 0
      for (let index = 1; index < edges.length; index++)
        if (Math.abs(edges[index]! - position) < Math.abs(edges[best]! - position)) best = index
      return best
    }
    const widthBetween = (from: number, to: number): number => edges[to]! - edges[from]!
    const first = rows[0]!.def
    const table: TableModel = {
      gridWidths: edges.slice(1).map((edge, index) => edge - edges[index]!),
      rows: [],
      borders: {
        top: false,
        left: false,
        bottom: false,
        right: false,
        insideHorizontal: false,
        insideVertical: false,
      },
      cellPadding: tablePadding(first),
      warnings: [],
    }
    if (first.alignment) table.alignment = first.alignment
    if (first.position) table.position = boundedPosition(first.position)
    rows.forEach((row, rowIndex) => {
      const { def } = row
      const out: TableRow = { cells: [], header: def.header, cantSplit: def.cantSplit }
      if (def.height) {
        out.heightTwips = length(Math.abs(def.height))
        if (def.height < 0) out.heightExact = true
      }
      let at = indexOf(row.left)
      if (at > 0)
        out.cells.push({
          gridSpan: at,
          widthTwips: widthBetween(0, at),
          paragraphs: [this.emptyParagraph()],
        })
      row.cells.forEach((cell, cellIndex) => {
        const end = Math.max(at + 1, indexOf(cell.right))
        const inherited: Partial<Record<Side, BorderDraft>> = {
          top: rowIndex === 0 ? def.borders.top : def.borders.horizontal,
          bottom: rowIndex === rows.length - 1 ? def.borders.bottom : def.borders.horizontal,
          left: cellIndex === 0 ? def.borders.left : def.borders.vertical,
          right: cellIndex === row.cells.length - 1 ? def.borders.right : def.borders.vertical,
        }
        const last = Math.min(end, edges.length - 1)
        out.cells.push(
          this.cell(
            cell.draft,
            cell.def,
            inherited,
            Math.max(1, last - at),
            Math.max(1, widthBetween(Math.min(at, last), last)),
            rules,
          ),
        )
        at = last
      })
      table.rows.push(out)
    })
    return table
  }

  blocks(drafts: BlockDraft[], rules: StoryRules, marks?: number[]): BodyBlock[] {
    const out: BodyBlock[] = []
    for (const draft of drafts) {
      if (draft.kind === 'paragraph') {
        const built = this.paragraph(draft.paragraph, rules)
        out.push({ type: 'paragraph', ...built })
      } else {
        const table = this.table(draft.table, rules)
        if (table) out.push({ type: 'table', table })
      }
      marks?.push(this.cp)
    }
    return out
  }

  /** the writer drops an empty last paragraph, and a table may not end a story */
  closeStory(blocks: BodyBlock[]): void {
    const last = blocks[blocks.length - 1]
    const emptyLast =
      last?.type === 'paragraph' &&
      last.paragraph.text === '' &&
      last.paragraph.startCp === last.paragraph.endCp
    if (last && last.type === 'paragraph' && !emptyLast) return
    const paragraph = this.emptyParagraph()
    blocks.push({ type: 'paragraph', paragraph })
  }

  private story(drafts: BlockDraft[]): HeaderFooterStory {
    const blocks = this.blocks(drafts, HEADER_RULES)
    this.closeStory(blocks)
    const paragraphs = blocks.flatMap((block) =>
      block.type === 'paragraph' ? [block.paragraph.text] : [],
    )
    return { text: paragraphs.join('\n'), paragraphs, blocks }
  }

  headerFooter(stories: Partial<Record<StorySlot, BlockDraft[]>>): SectionHeaderFooter {
    const out: SectionHeaderFooter = {}
    for (const slot of STORY_SLOTS) {
      const drafts = stories[slot]
      if (drafts) out[slot] = this.story(drafts)
    }
    return out
  }

  notes(kind: 'footnote' | 'endnote'): LegacyNote[] {
    return this.doc.notes
      .filter((note) => note.kind === kind)
      .map((note) => {
        const paragraphs: FormattedParagraph[] = []
        const collect = (drafts: BlockDraft[]): void => {
          for (const draft of drafts) {
            if (draft.kind === 'paragraph') {
              paragraphs.push(this.paragraph(draft.paragraph, NOTE_RULES).paragraph)
              continue
            }
            this.warn('a table inside a note was converted to paragraphs')
            for (const row of draft.table.rows)
              for (const cell of row.cells) {
                for (const tables of cell.nested.values())
                  collect(tables.map((table) => ({ kind: 'table' as const, table })))
                collect(cell.paragraphs.map((paragraph) => ({ kind: 'paragraph', paragraph })))
              }
          }
        }
        collect(note.blocks)
        return { id: note.id, kind, custom: false, paragraphs }
      })
  }

  private level(draft: ListLevelDraft): ListLevel {
    const count = draft.text.charCodeAt(0) || 0
    const symbol =
      draft.fontSet &&
      codepageOfCharset(this.doc.fonts.get(draft.chp.font ?? -1)?.charset) === SYMBOL_CODEPAGE
    let levelText = ''
    for (const char of draft.text.slice(1, 1 + count)) {
      const code = char.charCodeAt(0)
      if (code < 9 && draft.numberFormat !== BULLET_FORMAT) levelText += '%' + (code + 1)
      else if (symbol && code > 0x20 && code < 0x100)
        levelText += String.fromCharCode(0xf000 + code)
      else levelText += char
    }
    const runFormatting: CharacterFormatting = {}
    const font = draft.fontSet ? this.fontName(draft.chp.font) : undefined
    if (font !== undefined) runFormatting.fontNames = { ascii: font }
    if (draft.chp.bold) runFormatting.bold = true
    if (draft.chp.italic) runFormatting.italic = true
    if (draft.chp.sizeSet)
      runFormatting.fontSizeHalfPoints = clamp(draft.chp.size, 2, MAX_FONT_HALF_POINTS)
    const color = this.color(draft.chp.color)
    if (color) runFormatting.colorRgb = color
    return {
      startAt: clamp(draft.startAt, 0, MAX_COUNTER),
      numberFormat: draft.numberFormat,
      alignment: draft.alignment,
      legal: draft.legal,
      noRestart: draft.noRestart,
      levelText: writable(levelText, false),
      follow: draft.follow,
      ...(draft.left !== undefined ? { indentLeftTwips: twips(draft.left) } : {}),
      ...(draft.firstLine !== undefined ? { indentFirstLineTwips: twips(draft.firstLine) } : {}),
      paragraphSprms: NO_SPRMS,
      characterSprms: NO_SPRMS,
      runFormatting,
    }
  }

  lists(): ListTables | undefined {
    if (this.usedLists.size === 0) return undefined
    const lists = new Map<number, ListDefinition>()
    const overrides = new Map<number, number>()
    const levelOverrides = new Map<number, ListLevelOverride[]>()
    for (const index of this.usedLists) {
      const override = this.doc.overrides.get(index)!
      const list = this.doc.lists.get(override.listId)!
      overrides.set(index, list.id)
      if (!lists.has(list.id))
        lists.set(list.id, {
          lsid: list.id,
          simple: list.simple,
          levels: list.levels.slice(0, 9).map((level) => this.level(level)),
        })
      if (override.startAt.size > 0)
        levelOverrides.set(
          index,
          [...override.startAt]
            .filter(([ilvl]) => ilvl < 9)
            .map(([ilvl, startAt]) => ({ ilvl, startAt: clamp(startAt, 0, MAX_COUNTER) })),
        )
    }
    return { lists, overrides, levelOverrides, warnings: [] }
  }

  fonts(): FontEntry[] {
    const seen = new Set<string>()
    const out: FontEntry[] = []
    for (const font of this.doc.fonts.values()) {
      const name = attributeText(font.name)
      if (name === '' || seen.has(name)) continue
      seen.add(name)
      out.push({
        name,
        family: font.family,
        pitch: font.pitch,
        charset:
          font.charset !== undefined && font.charset >= 0 && font.charset < 256 ? font.charset : 0,
        panose: new Uint8Array(10),
        signature: [0, 0, 0, 0, 0, 0],
      })
    }
    return out
  }

  get position(): number {
    return this.cp
  }
}

interface RowLayout {
  def: RowDef
  left: number
  cells: Array<{ draft: CellDraft | undefined; def: CellDef; right: number }>
}

/** one row's cells with their right edges; horizontally merged cells fold into the first of the run */
function rowLayout(row: RowDraft): RowLayout {
  const { def } = row
  let defs = def.cells
  if (defs.length === 0) {
    const width = Math.round(9000 / Math.max(1, row.cells.length))
    defs = row.cells.map((_, index) => ({
      right: def.left + width * (index + 1),
      borders: {},
      padding: {},
    }))
  }
  const cells: RowLayout['cells'] = []
  const left = twips(def.left)
  let previous = left
  defs.forEach((cellDef, index) => {
    const draft = row.cells[index]
    const right = Math.max(Math.min(twips(cellDef.right), left + MAX_TWIPS), previous + 1)
    previous = right
    const target = cells[cells.length - 1]
    if (cellDef.merged && target) {
      target.right = right
      if (draft && target.draft && draft.paragraphs.some((paragraph) => paragraph.runs.length > 0))
        appendAll(target.draft.paragraphs, draft.paragraphs)
      return
    }
    cells.push({ draft, def: cellDef, right })
  })
  const overflow = row.cells.slice(defs.length)
  const lastDraft = cells[cells.length - 1]?.draft
  if (lastDraft) for (const extra of overflow) appendAll(lastDraft.paragraphs, extra.paragraphs)
  return { def, left, cells }
}

/** the column edges of the whole table: every cell edge of every row, close ones merged */
function gridEdges(rows: RowLayout[], left: number): number[] {
  const positions = [left]
  for (const row of rows) {
    positions.push(row.left)
    for (const cell of row.cells) positions.push(cell.right)
  }
  positions.sort((a, b) => a - b)
  for (let tolerance = 10; ; tolerance *= 2) {
    const edges: number[] = []
    for (const position of positions)
      if (edges.length === 0 || position - edges[edges.length - 1]! > tolerance)
        edges.push(position)
    if (edges.length < 2) return [left, left + 1]
    if (edges.length - 1 <= MAX_GRID_COLUMNS) return edges
  }
}

function boundedPosition(position: TablePosition): TablePosition {
  const out = { ...position }
  if (out.xTwips !== undefined) out.xTwips = twips(out.xTwips)
  if (out.yTwips !== undefined) out.yTwips = twips(out.yTwips)
  for (const key of ['leftFromText', 'rightFromText', 'topFromText', 'bottomFromText'] as const)
    if (out[key] !== undefined) out[key] = length(out[key])
  return out
}

function tablePadding(row: RowDef): TableCellPadding {
  const padding: TableCellPadding = {
    left: length(row.padding.left ?? row.gap),
    right: length(row.padding.right ?? row.gap),
  }
  if (row.padding.top !== undefined) padding.top = length(row.padding.top)
  if (row.padding.bottom !== undefined) padding.bottom = length(row.padding.bottom)
  return padding
}

function paragraphsOf(blocks: BodyBlock[]): FormattedParagraph[] {
  const out: FormattedParagraph[] = []
  const fromTable = (table: TableModel): void => {
    for (const row of table.rows)
      for (const cell of row.cells) {
        for (const nested of cell.nestedTables?.values() ?? []) nested.forEach(fromTable)
        appendAll(out, cell.paragraphs)
      }
  }
  for (const block of blocks) {
    if (block.type === 'paragraph') out.push(block.paragraph)
    else if (block.type === 'table') fromTable(block.table)
  }
  return out
}

function sectionInfo(
  draft: RtfDocument['sections'][number],
  startCp: number,
  endCp: number,
): SectionInfo {
  const { props } = draft
  const section: SectionInfo = {
    startCp,
    endCp,
    pageWidthTwips: clamp(props.pageWidth, MIN_PAGE_TWIPS, MAX_TWIPS),
    pageHeightTwips: clamp(props.pageHeight, MIN_PAGE_TWIPS, MAX_TWIPS),
    margins: {
      left: length(Math.abs(props.left)),
      right: length(Math.abs(props.right)),
      top: length(Math.abs(props.top)),
      bottom: length(Math.abs(props.bottom)),
      header: length(Math.abs(props.header)),
      footer: length(Math.abs(props.footer)),
      gutter: length(Math.abs(props.gutter)),
    },
    orientation: props.landscape ? 'landscape' : 'portrait',
    titlePage: props.titlePage,
    warnings: [],
  }
  if (props.breakType) section.breakType = props.breakType
  if (props.columns > 1)
    section.columns = {
      count: Math.min(MAX_COLUMNS, props.columns),
      spaceTwips: length(props.columnSpace),
      separator: props.columnLine,
    }
  if (props.pageRestart && props.pageStart !== undefined)
    section.pageNumberStart = clamp(props.pageStart, 0, MAX_COUNTER)
  return section
}

/** Convert RTF bytes (a .rtf file, or RTF saved under a .doc name) to a .docx. */
export async function convertRtfToDocx(
  bytes: Uint8Array,
): Promise<{ docx: Uint8Array; warnings: string[] }> {
  try {
    const doc = readRtf(bytes)
    const builder = new Builder(doc)
    const marks: number[] = []
    const blocks = builder.blocks(doc.blocks, BODY_RULES, marks)
    builder.closeStory(blocks)
    const sections: SectionInfo[] = []
    const headerFooter: SectionHeaderFooter[] = []
    let startCp = 0
    let startBlock = 0
    doc.sections.forEach((draft, index) => {
      const last = index === doc.sections.length - 1
      if (draft.endBlock === startBlock && !(last && sections.length === 0)) return
      const endCp = draft.endBlock === 0 ? 0 : marks[draft.endBlock - 1]!
      sections.push(sectionInfo(draft, startCp, endCp))
      headerFooter.push(builder.headerFooter(draft.stories))
      startCp = endCp
      startBlock = draft.endBlock
    })
    sections[sections.length - 1]!.endCp = builder.position
    const footnotes = builder.notes('footnote')
    const endnotes = builder.notes('endnote')
    const lists = builder.lists()
    const body: LegacyDocBody = {
      blocks,
      warnings: [],
      ...(lists ? { lists } : {}),
      ...(footnotes.length + endnotes.length > 0
        ? { notes: { footnotes, endnotes, marks: [], warnings: [] } }
        : {}),
    }
    const fonts = builder.fonts()
    const docx = await writeLegacyDocx(
      { fib: { farEast: doc.farEast }, paragraphs: paragraphsOf(blocks) },
      {
        sections,
        headerFooter,
        ...(doc.defaultTab && doc.defaultTab > 0
          ? { defaultTabStopTwips: Math.min(MAX_TWIPS, doc.defaultTab) }
          : {}),
        ...(fonts.length > 0 ? { fonts } : {}),
        warnings: [],
      },
      body,
      builder.styleDefs,
    )
    return { docx, warnings: builder.warnings }
  } catch (error) {
    if (isLegacyDocError(error)) throw error
    throw new LegacyDocError(
      'corrupt',
      'the RTF content could not be read: ' +
        (error instanceof Error ? error.message : String(error)),
    )
  }
}
