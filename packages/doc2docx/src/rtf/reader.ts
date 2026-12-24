/**
 * RTF into the draft model: a group stack carries character, paragraph and
 * destination state, and stories (body, headers, notes, shape text) collect
 * paragraphs and table rows as the paragraph, cell and row marks arrive.
 */
import { LEGACY_DOC_LIMITS } from '../compound'
import { LegacyDocError } from '../errors'
import type { FormattedLink } from '../formatting'
import { SYMBOL_CODEPAGE, codepageOfCharset, decodeBytes, isDoubleByteCodepage } from './codepage'
import type {
  BlockDraft,
  BorderDraft,
  CellDef,
  CellDraft,
  Chp,
  FontDraft,
  ListDraft,
  ListLevelDraft,
  ListOverrideDraft,
  Pap,
  ParaDraft,
  RowDef,
  RowDraft,
  RtfDocument,
  RunDraft,
  SectionDraft,
  SectionProps,
  Side,
  StorySlot,
  TableDraft,
} from './model'
import { pictureOf, type PictData } from './picture'
import { RtfTokenizer } from './tokenizer'

const MAX_DEPTH = 512
const MAX_TABLE_DEPTH = 16
export const MAX_TAB_STOPS = 64
const MAX_KEPT_BUFFER = 1 << 20
const HAIRLINE_TWIPS = 20

type Dest =
  | 'body'
  | 'ignore'
  | 'skip'
  | 'fonttbl'
  | 'colortbl'
  | 'stylesheet'
  | 'style'
  | 'pict'
  | 'fldinst'
  | 'listtable'
  | 'list'
  | 'listlevel'
  | 'leveltext'
  | 'listoverridetable'
  | 'listoverride'
  | 'lfolevel'

interface Level {
  rows: RowDraft[]
  cells: CellDraft[]
  paragraphs: ParaDraft[]
  nested: Map<number, TableDraft[]>
}

class Story {
  blocks: BlockDraft[] = []
  runs: RunDraft[] = []
  listText: RunDraft[] = []
  levels: Array<Level | undefined> = []
  /** shape text waiting for the paragraph it is anchored in to end */
  pending: BlockDraft[] = []

  constructor(readonly kind: 'body' | 'header' | 'note' | 'shape') {}
}

interface FieldData {
  instruction: string
  result: string
  chp?: Chp
  live?: string
  emitted: boolean
}

interface Outer {
  dest: Dest
  listText: boolean
}

interface Group {
  dest: Dest
  chp: Chp
  pap: Pap
  uc: number
  story: Story
  starred: boolean
  listText: boolean
  nestProps: boolean
  link?: FormattedLink
  field?: FieldData
  capture?: FieldData
  outer?: Outer
  note?: { kind: 'footnote' | 'endnote' }
  font?: { index: number; draft: FontDraft }
  style?: { kind: 'paragraph' | 'character' | 'other'; index: number; name: string }
  pict?: PictData
  list?: ListDraft
  level?: ListLevelDraft
  override?: ListOverrideDraft
  onClose?: (group: Group) => void
}

/** a Map, so a control word named like an Object member finds nothing */
const table = <T>(entries: Record<string, T>): Map<string, T> => new Map(Object.entries(entries))

const DEFAULT_CHP: Chp = { size: 24, color: 0, highlight: 0 }

const defaultPap = (): Pap => ({
  left: 0,
  right: 0,
  firstLine: 0,
  before: 0,
  after: 0,
  line: 0,
  lineMultiple: false,
  tabs: [],
  borders: {},
  inTable: false,
  nesting: 0,
  listLevel: 0,
})

const defaultRow = (): RowDef => ({
  cells: [],
  gap: 0,
  left: 0,
  header: false,
  cantSplit: false,
  borders: {},
  padding: {},
})

const defaultCell = (): CellDef => ({ right: 0, borders: {}, padding: {} })

const DEFAULT_SECTION: SectionProps = {
  pageWidth: 12240,
  pageHeight: 15840,
  left: 1800,
  right: 1800,
  top: 1440,
  bottom: 1440,
  header: 720,
  footer: 720,
  gutter: 0,
  landscape: false,
  columns: 1,
  columnSpace: 720,
  columnLine: false,
  titlePage: false,
}

/** destinations whose content has no place in the converted document */
const SKIPPED = new Set(
  (
    'info ftnsep ftnsepc ftncn aftnsep aftnsepc aftncn xe tc rxe txe filetbl private comment template ' +
    'shprslt nonshppict buptim colorschememapping themedata datastore falt fname panose objdata objclass ' +
    'objname objalias objsect objtime bkmkstart bkmkend atnid atnauthor annotation atrfstart atrfend atnref ' +
    'atndate atnicn atnparent pn pntxta pntxtb do dptxbxtext mmath formfield datafield revtbl rsidtbl ' +
    'generator latentstyles pgdsctbl pgdsc background userprops docvar listname liststylename xmlnstbl ' +
    'wgrffmtfilter pgptbl fchars lchars nextfile passwordhash defchp defpap nonesttables levelnumbers ' +
    'leveltemplateid listpicture fontemb fontfile mhtmltag htmltag keycode stylerestrictions'
  ).split(' '),
)

const WARNED = table<string>({
  annotation: 'comments were not converted',
  mmath: 'equations were not converted',
  formfield: 'form fields were not converted',
  do: 'drawing objects were not converted',
  dptxbxtext: 'drawing objects were not converted',
})

const HEADER_SLOTS = table<StorySlot>({
  header: 'oddHeader',
  headerr: 'oddHeader',
  headerl: 'evenHeader',
  headerf: 'firstHeader',
  footer: 'oddFooter',
  footerr: 'oddFooter',
  footerl: 'evenFooter',
  footerf: 'firstFooter',
})

const SPECIAL_TEXT = table<string>({
  tab: '\t',
  line: '\n',
  lbr: '\n',
  page: '\f',
  column: '\v',
  emdash: '\u2014',
  endash: '\u2013',
  emspace: '\u2003',
  enspace: '\u2002',
  qmspace: '\u2005',
  lquote: '\u2018',
  rquote: '\u2019',
  ldblquote: '\u201c',
  rdblquote: '\u201d',
  bullet: '\u2022',
})

const SYMBOL_TEXT = table<string>({
  '~': '\u00a0',
  _: '\u2011',
  '{': '{',
  '}': '}',
  '\\': '\\',
})

const BORDER_STYLES = table<string>({
  brdrs: 'single',
  brdrth: 'thick',
  brdrdb: 'double',
  brdrdot: 'dotted',
  brdrdash: 'dashed',
  brdrhair: 'single',
  brdrdashsm: 'dashSmallGap',
  brdrdashd: 'dotDash',
  brdrdashdd: 'dotDotDash',
  brdrtriple: 'triple',
  brdrwavy: 'wave',
  brdrnone: 'none',
  brdrnil: 'none',
  brdrtbl: 'none',
})

const UNDERLINES = table<Chp['underline']>({
  ul: 'single',
  uld: 'dotted',
  uldb: 'double',
  ulw: 'words',
  ulwave: 'wave',
  ulth: 'thick',
  uldash: 'dash',
  uldashd: 'dotDash',
  uldashdd: 'dotDotDash',
})

const FONT_FAMILIES = table<FontDraft['family']>({
  froman: 'roman',
  fswiss: 'swiss',
  fmodern: 'modern',
  fscript: 'script',
  fdecor: 'decorative',
  fnil: 'auto',
  ftech: 'auto',
  fbidi: 'auto',
})

const SECTION_BREAKS = table<SectionProps['breakType']>({
  sbknone: 'continuous',
  sbkcol: 'column',
  sbkpage: 'nextPage',
  sbkeven: 'evenPage',
  sbkodd: 'oddPage',
})

const CELL_SIDES = table<Side>({ t: 'top', l: 'left', b: 'bottom', r: 'right' })

/** words that start a border this reader does not keep: the border words after them describe that one */
const UNKEPT_BORDERS = new Set(
  (
    'chbrdr pgbrdrt pgbrdrb pgbrdrl pgbrdrr brdrbtw brdrbar cldglu cldgll ' +
    'tsbrdrt tsbrdrl tsbrdrb tsbrdrr tsbrdrh tsbrdrv tsbrdrdgl tsbrdrdgr'
  ).split(' '),
)
const TABLE_BORDERS = new Set(
  'trbrdrt trbrdrl trbrdrb trbrdrr trbrdrh trbrdrv clbrdrt clbrdrl clbrdrb clbrdrr'.split(' '),
)

export function appendAll<T>(target: T[], items: readonly T[]): void {
  for (const item of items) target.push(item)
}

/** RTF is 7-bit text, so one saved as Unicode text is the same words behind a mark */
function withoutUnicodeMark(bytes: Uint8Array): Uint8Array {
  if (bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) return bytes.subarray(3)
  const low =
    bytes[0] === 0xff && bytes[1] === 0xfe ? 0 : bytes[0] === 0xfe && bytes[1] === 0xff ? 1 : -1
  if (low < 0) return bytes
  const out = new Uint8Array((bytes.length - 2) >> 1)
  for (let i = 0; i < out.length; i++) {
    if (bytes[2 + 2 * i + (1 - low)] !== 0)
      throw new LegacyDocError('corrupt', 'the file does not start as RTF')
    out[i] = bytes[2 + 2 * i + low]!
  }
  return out
}

export function readRtf(bytes: Uint8Array): RtfDocument {
  if (bytes.length > LEGACY_DOC_LIMITS.maxBytes)
    throw new LegacyDocError('limits_exceeded', 'the RTF file is larger than the import limit')
  bytes = withoutUnicodeMark(bytes)
  let start = 0
  while (start < bytes.length && bytes[start]! <= 0x20) start++
  const head = String.fromCharCode(...bytes.subarray(start, start + 5))
  if (head !== '{\\rtf') throw new LegacyDocError('corrupt', 'the file does not start as RTF')
  return new Reader(start > 0 ? bytes.subarray(start) : bytes).read()
}

class Reader {
  private readonly tokens: RtfTokenizer
  private readonly doc: RtfDocument = {
    blocks: [],
    sections: [],
    fonts: new Map(),
    colors: [],
    styles: new Map(),
    lists: new Map(),
    overrides: new Map(),
    notes: [],
    farEast: false,
    warnings: [],
  }
  private readonly body = new Story('body')
  private readonly stack: Group[] = []
  private group: Group
  private codepage = 1252
  private pending = new Uint8Array(256)
  private pendingLength = 0
  private ucSkip = 0
  private mainRow = defaultRow()
  private nestRow = defaultRow()
  private cell = defaultCell()
  /** row definitions a row mark has used: the next \cellx starts their cell list again */
  private readonly usedRows = new WeakSet<RowDef>()
  /** what the next border words describe: a table's own draft, or sides of this group's paragraph */
  private aimed: { draft: BorderDraft } | { sides: Side[] } | undefined
  private readonly aimedStack: Reader['aimed'][] = []
  private tabKind: 'left' | 'center' | 'right' | 'decimal' = 'left'
  private tabLeader: Pap['tabs'][number]['leader']
  private docSection: SectionProps = { ...DEFAULT_SECTION }
  private section: SectionProps = { ...DEFAULT_SECTION }
  private stories: SectionDraft['stories'] = {}
  private color: { red?: number; green?: number; blue?: number } = {}
  private noteCount = { footnote: 0, endnote: 0 }
  private readonly warned = new Set<string>()
  private lfoLevel = -1

  constructor(private readonly bytes: Uint8Array) {
    this.tokens = new RtfTokenizer(bytes)
    this.group = {
      dest: 'body',
      chp: DEFAULT_CHP,
      pap: defaultPap(),
      uc: 1,
      story: this.body,
      starred: false,
      listText: false,
      nestProps: false,
    }
  }

  read(): RtfDocument {
    let opened = false
    for (let token = this.tokens.next(); token; token = this.tokens.next()) {
      if (token.type === 'text') {
        this.textBytes(token.start, token.end)
        continue
      }
      if (token.type === 'hex') {
        this.hexByte(token.byte)
        continue
      }
      if (
        this.ucSkip > 0 &&
        (token.type === 'symbol' || (token.type === 'word' && token.name !== 'u'))
      ) {
        // a control word or symbol in the fallback text stands for one character
        this.ucSkip--
        continue
      }
      this.flush()
      this.ucSkip = 0
      if (token.type === 'open') {
        if (this.stack.length >= MAX_DEPTH)
          throw new LegacyDocError('limits_exceeded', 'the RTF groups are nested too deeply')
        opened = true
        this.open()
      } else if (token.type === 'close') {
        if (this.stack.length === 0) break
        this.close()
        if (opened && this.stack.length === 0) break
      } else if (token.type === 'bin') {
        if (this.group.dest === 'pict') this.group.pict!.binary.push([token.start, token.end])
      } else if (token.type === 'symbol') {
        this.symbol(token.char)
      } else {
        this.word(token.name, token.param)
      }
    }
    this.flush()
    while (this.stack.length > 0) this.close()
    this.finishStory(this.body)
    this.doc.blocks = this.body.blocks
    this.doc.sections.push({
      props: this.section,
      stories: this.stories,
      endBlock: this.doc.blocks.length,
    })
    return this.doc
  }

  private warn(message: string): void {
    if (this.warned.has(message)) return
    this.warned.add(message)
    this.doc.warnings.push(message)
  }

  private open(): void {
    const parent = this.group
    this.stack.push(parent)
    this.aimedStack.push(this.aimed)
    this.group = { ...parent, starred: false, onClose: undefined }
    if (parent.dest === 'stylesheet') {
      this.aimed = undefined
      this.group.dest = 'style'
      this.group.chp = DEFAULT_CHP
      this.group.pap = defaultPap()
      this.group.style = { kind: 'paragraph', index: 0, name: '' }
      this.group.onClose = (group) => {
        const style = group.style!
        const name = style.name.replace(/;\s*$/, '').trim()
        if (style.kind === 'other' || name === '' || this.doc.styles.has(style.index)) return
        this.doc.styles.set(style.index, {
          kind: style.kind,
          name,
          chp: group.chp,
          pap: group.pap,
        })
      }
    }
  }

  private close(): void {
    const closing = this.group
    closing.onClose?.(closing)
    this.group = this.stack.pop()!
    this.aimed = this.aimedStack.pop()
  }

  private currentCodepage(): number {
    const group = this.group
    if (group.dest === 'fonttbl' && group.font) {
      const { draft } = group.font
      const own = draft.codepage ?? codepageOfCharset(draft.charset)
      // the name of a symbol font is ordinary text, only its glyphs are symbols
      return own === undefined || own === SYMBOL_CODEPAGE ? this.codepage : own
    }
    const font = this.doc.fonts.get(group.chp.font ?? this.doc.defaultFont ?? -1)
    // a high-ANSI run in a Western font is Latin-1 even when the document's code page is double-byte
    if (group.chp.charClass === 'hich' && font?.charset === 0 && font.codepage === undefined)
      return 1252
    return font?.codepage ?? codepageOfCharset(font?.charset) ?? this.codepage
  }

  private textBytes(start: number, end: number): void {
    const group = this.group
    if (group.dest === 'skip') return
    if (group.dest === 'pict') {
      const { hex } = group.pict!
      const last = hex[hex.length - 1]
      // lines of one hex run stay one range, the line ends between them are not digits
      if (last && this.onlyLineEnds(last[1], start)) last[1] = end
      else hex.push([start, end])
      return
    }
    if (this.ucSkip > 0) {
      const dropped = Math.min(this.ucSkip, end - start)
      this.ucSkip -= dropped
      start += dropped
      if (start >= end) return
    }
    this.reserve(end - start)
    this.pending.set(this.bytes.subarray(start, end), this.pendingLength)
    this.pendingLength += end - start
  }

  private onlyLineEnds(start: number, end: number): boolean {
    for (let at = start; at < end; at++) {
      const byte = this.bytes[at]!
      if (byte !== 0x0d && byte !== 0x0a && byte !== 0) return false
    }
    return true
  }

  private reserve(extra: number): void {
    const needed = this.pendingLength + extra
    if (needed <= this.pending.length) return
    const grown = new Uint8Array(Math.max(needed, this.pending.length * 2))
    grown.set(this.pending.subarray(0, this.pendingLength))
    this.pending = grown
  }

  private hexByte(byte: number): void {
    const dest = this.group.dest
    if (dest === 'skip' || dest === 'pict') return
    if (this.ucSkip > 0) {
      this.ucSkip--
      return
    }
    this.reserve(1)
    this.pending[this.pendingLength++] = byte
  }

  private flush(): void {
    if (this.pendingLength === 0) return
    const bytes = this.pending.subarray(0, this.pendingLength)
    this.pendingLength = 0
    const codepage = this.currentCodepage()
    if (isDoubleByteCodepage(codepage)) this.doc.farEast = true
    const text = decodeBytes(bytes, codepage)
    if (this.pending.length > MAX_KEPT_BUFFER) this.pending = new Uint8Array(256)
    this.text(text)
  }

  private text(text: string): void {
    const group = this.group
    switch (group.dest) {
      case 'body':
        if (group.chp.deleted) return
        if (group.capture) {
          group.capture.result += text
          group.capture.chp = group.chp
          return
        }
        this.addRun({ text, chp: group.chp, ...(group.link ? { link: group.link } : {}) })
        return
      case 'fonttbl':
        this.fontName(text)
        return
      case 'colortbl':
        for (const char of text) if (char === ';') this.endColor()
        return
      case 'style':
        group.style!.name += text
        return
      case 'fldinst':
        if (group.field) group.field.instruction += text
        return
      case 'leveltext':
        if (group.level) group.level.text += text
        return
      default:
    }
  }

  private addRun(run: RunDraft): void {
    const group = this.group
    const runs = group.listText ? group.story.listText : group.story.runs
    const last = runs[runs.length - 1]
    if (
      last &&
      last.chp === run.chp &&
      last.link === run.link &&
      !last.field &&
      !last.note &&
      !last.picture &&
      !run.field &&
      !run.note &&
      !run.picture
    ) {
      last.text += run.text
      return
    }
    runs.push(run)
  }

  private fontName(text: string): void {
    const font = this.group.font
    if (!font) return
    const end = text.indexOf(';')
    font.draft.name += end < 0 ? text : text.slice(0, end)
  }

  private endColor(): void {
    const { red, green, blue } = this.color
    const hex = (value = 0): string =>
      Math.min(255, Math.max(0, value)).toString(16).padStart(2, '0')
    this.doc.colors.push(
      red === undefined && green === undefined && blue === undefined
        ? undefined
        : (hex(red) + hex(green) + hex(blue)).toUpperCase(),
    )
    this.color = {}
  }

  private symbol(char: string): void {
    const group = this.group
    if (char === '*') {
      group.starred = true
      return
    }
    if (group.dest === 'skip') return
    const text = SYMBOL_TEXT.get(char)
    if (text !== undefined) this.text(text)
  }

  private enter(dest: Dest): void {
    this.group.dest = dest
    this.group.starred = false
  }

  private word(name: string, param: number | undefined): void {
    const group = this.group
    if (group.dest === 'skip') return
    if (this.destination(name, param)) {
      group.starred = false
      return
    }
    if (group.starred) {
      // an ignorable destination this reader does not know
      group.dest = 'skip'
      group.starred = false
      return
    }
    if (name === 'u') {
      if (param === undefined) return
      this.text(String.fromCharCode(param < 0 ? param + 0x10000 : param))
      this.ucSkip = group.uc
      return
    }
    if (name === 'uc') {
      group.uc = Math.max(0, param ?? 1)
      return
    }
    switch (group.dest) {
      case 'fonttbl':
        this.fontWord(name, param)
        return
      case 'colortbl':
        if (name === 'red' || name === 'green' || name === 'blue') this.color[name] = param ?? 0
        return
      case 'pict':
        this.pictWord(name, param)
        return
      case 'list':
      case 'listtable':
        if (name === 'listid' && group.list) group.list.id = param ?? 0
        else if (name === 'listsimple' && group.list) group.list.simple = param !== 0
        return
      case 'listlevel':
        if (this.levelWord(name, param)) return
        break
      case 'listoverride':
      case 'listoverridetable':
      case 'lfolevel':
        this.overrideWord(name, param)
        return
      case 'style':
        if (this.styleWord(name, param)) return
        break
      case 'fldinst':
      case 'leveltext':
      case 'stylesheet':
        return
      default:
    }
    const special = SPECIAL_TEXT.get(name)
    if (special !== undefined) {
      if (group.dest === 'body') this.text(special)
      return
    }
    if (this.characterWord(name, param)) return
    if (this.paragraphWord(name, param)) return
    if (this.borderWord(name, param)) return
    if (group.dest !== 'body') return
    if (this.tableWord(name, param)) return
    if (this.documentWord(name, param)) return
    this.structureWord(name)
  }

  /** control words that start a destination; true when the word was one */
  private destination(name: string, param: number | undefined): boolean {
    const group = this.group
    if (SKIPPED.has(name)) {
      const warning = WARNED.get(name)
      if (warning) this.warn(warning)
      this.enter('skip')
      return true
    }
    const slot = HEADER_SLOTS.get(name)
    if (slot) {
      this.subStory('header', (blocks) => {
        this.stories[slot] = blocks
      })
      return true
    }
    switch (name) {
      case 'fonttbl':
        this.enter('fonttbl')
        return true
      case 'colortbl':
        this.enter('colortbl')
        this.color = {}
        return true
      case 'stylesheet':
        this.enter('stylesheet')
        return true
      case 'pict':
        group.pict = { kind: undefined, hex: [], binary: [], values: {} }
        group.onClose = (closed) => this.endPicture(closed)
        this.enter('pict')
        return true
      case 'field': {
        const outer = { dest: group.dest, listText: group.listText }
        group.outer = outer
        const field: FieldData = { instruction: '', result: '', emitted: false }
        group.field = field
        group.onClose = (closed) => {
          if (field.emitted || outer.dest !== 'body') return
          const live = liveField(field.instruction)
          if (!live) return
          this.group = { ...closed, dest: 'body' }
          this.addRun({ text: '', chp: closed.chp, field: live })
          this.group = closed
        }
        this.enter('ignore')
        return true
      }
      case 'fldinst':
        if (!group.field) return false
        this.enter('fldinst')
        return true
      case 'fldrslt': {
        const field = group.field
        if (!field || !group.outer) return false
        this.enter(group.outer.dest)
        const live = liveField(field.instruction)
        if (live) {
          group.capture = field
          group.onClose = (closed) => {
            if (field.emitted || closed.dest !== 'body') return
            field.emitted = true
            closed.capture = undefined
            this.addRun({ text: field.result, chp: field.chp ?? closed.chp, field: live })
          }
        } else if (group.story.kind === 'body') {
          const href = hyperlinkTarget(field.instruction)
          if (href) group.link = { href }
        }
        return true
      }
      case 'footnote': {
        if (group.dest !== 'body') {
          this.enter('skip')
          return true
        }
        const parent = group.story
        const note = { kind: 'footnote' as 'footnote' | 'endnote' }
        const chp = group.chp
        group.note = note
        this.subStory('note', (blocks) => {
          if (parent.kind !== 'body') {
            this.warn('a note outside the body text was not converted')
            return
          }
          const id = ++this.noteCount[note.kind]
          this.doc.notes.push({ kind: note.kind, id, blocks })
          parent.runs.push({ text: '', chp, note: { kind: note.kind, id } })
        })
        return true
      }
      case 'shptxt':
        if (group.dest === 'skip') return true
        this.warn('text boxes were converted to ordinary paragraphs')
        {
          const parent = group.story
          this.subStory('shape', (blocks) => appendAll(parent.pending, trimEmpty(blocks)))
        }
        return true
      case 'listtext':
      case 'pntext':
        this.enter('body')
        group.listText = true
        return true
      case 'shp':
      case 'shpinst':
      case 'shpgrp':
      case 'sp':
      case 'sn':
      case 'sv':
      case 'shppict':
        if (name === 'shppict') {
          group.starred = false
          return true
        }
        this.enter(group.dest === 'body' || group.dest === 'ignore' ? 'ignore' : group.dest)
        return true
      case 'object':
      case 'upr':
        group.outer = { dest: group.dest, listText: group.listText }
        this.enter('ignore')
        return true
      case 'result':
      case 'ud':
        if (!group.outer) return false
        this.enter(group.outer.dest)
        return true
      case 'nesttableprops':
        group.nestProps = true
        group.starred = false
        return true
      case 'listtable':
        this.enter('listtable')
        return true
      case 'list':
        if (group.dest !== 'listtable') return false
        group.list = { id: 0, simple: false, levels: [] }
        group.onClose = (closed) => {
          if (closed.list) this.doc.lists.set(closed.list.id, closed.list)
        }
        this.enter('list')
        return true
      case 'listlevel':
        if (group.dest !== 'list' || !group.list) return false
        group.level = {
          startAt: 1,
          numberFormat: 0,
          alignment: 'left',
          legal: false,
          noRestart: false,
          text: '',
          follow: 'tab',
          chp: DEFAULT_CHP,
          fontSet: false,
        }
        group.list.levels.push(group.level)
        group.chp = { ...DEFAULT_CHP }
        group.pap = defaultPap()
        group.onClose = (closed) => {
          const level = closed.level!
          level.chp = closed.chp
          level.fontSet = closed.chp.font !== undefined
          if (closed.pap.left !== 0 || closed.pap.firstLine !== 0) {
            level.left = closed.pap.left
            level.firstLine = closed.pap.firstLine
          }
        }
        this.enter('listlevel')
        return true
      case 'leveltext':
        if (group.dest !== 'listlevel') return false
        this.enter('leveltext')
        return true
      case 'listoverridetable':
        this.enter('listoverridetable')
        return true
      case 'listoverride':
        if (group.dest !== 'listoverridetable') return false
        group.override = { listId: 0, index: 0, startAt: new Map() }
        this.lfoLevel = -1
        group.onClose = (closed) => {
          const override = closed.override!
          if (override.index > 0) this.doc.overrides.set(override.index, override)
        }
        this.enter('listoverride')
        return true
      case 'lfolevel':
        if (group.dest !== 'listoverride') return false
        this.lfoLevel++
        this.enter('lfolevel')
        return true
      case 'rtf':
        return true
      case 's':
      case 'cs':
      case 'ts':
      case 'ds':
        // a starred style number inside the stylesheet is a definition, not a destination
        if (group.dest !== 'style') return false
        this.styleWord(name, param)
        return true
      default:
        return false
    }
  }

  /** the rest of this group is its own story; its blocks are handed over when the group closes */
  private subStory(kind: Story['kind'], done: (blocks: BlockDraft[]) => void): void {
    const group = this.group
    if (group.dest === 'skip') return
    const story = new Story(kind)
    group.story = story
    group.listText = false
    group.link = undefined
    group.capture = undefined
    group.field = undefined
    group.chp = DEFAULT_CHP
    group.pap = defaultPap()
    // the story's tables are its own: the row being defined around it goes on afterwards
    const outer = { mainRow: this.mainRow, nestRow: this.nestRow, cell: this.cell }
    this.mainRow = defaultRow()
    this.nestRow = defaultRow()
    this.cell = defaultCell()
    this.aimed = undefined
    group.onClose = () => {
      const active = this.group
      this.group = { ...active, story, dest: 'body' }
      this.finishStory(story)
      this.group = active
      this.mainRow = outer.mainRow
      this.nestRow = outer.nestRow
      this.cell = outer.cell
      this.aimed = undefined
      done(story.blocks)
    }
    this.enter('body')
  }

  private fontWord(name: string, param: number | undefined): void {
    const group = this.group
    if (name === 'f' && param !== undefined) {
      const draft: FontDraft = { name: '', family: 'auto', pitch: 'default' }
      group.font = { index: param, draft }
      // the entry is shared by the groups of the table, so a flat table keeps working
      for (const outer of this.stack) if (outer.dest === 'fonttbl') outer.font = group.font
      this.doc.fonts.set(param, draft)
      return
    }
    const font = group.font
    if (!font) return
    if (name === 'fcharset') font.draft.charset = param
    else if (name === 'cpg') font.draft.codepage = param
    else if (name === 'fprq')
      font.draft.pitch = param === 1 ? 'fixed' : param === 2 ? 'variable' : 'default'
    else if (FONT_FAMILIES.has(name)) font.draft.family = FONT_FAMILIES.get(name)!
  }

  private styleWord(name: string, param: number | undefined): boolean {
    const style = this.group.style!
    if (name === 's' || name === 'cs' || name === 'ts' || name === 'ds') {
      style.index = param ?? 0
      style.kind = name === 's' ? 'paragraph' : name === 'cs' ? 'character' : 'other'
      return true
    }
    return name === 'sbasedon' || name === 'snext' || name === 'slink' || name === 'additive'
  }

  private levelWord(name: string, param: number | undefined): boolean {
    const level = this.group.level!
    const value = param ?? 0
    switch (name) {
      case 'levelnfc':
      case 'levelnfcn':
        level.numberFormat = value
        return true
      case 'leveljc':
      case 'leveljcn':
        level.alignment = value === 1 ? 'center' : value === 2 ? 'right' : 'left'
        return true
      case 'levelstartat':
        level.startAt = value
        return true
      case 'levelfollow':
        level.follow = value === 1 ? 'space' : value === 2 ? 'nothing' : 'tab'
        return true
      case 'levellegal':
        level.legal = value !== 0
        return true
      case 'levelnorestart':
        level.noRestart = value !== 0
        return true
      default:
        return name.startsWith('level')
    }
  }

  private overrideWord(name: string, param: number | undefined): void {
    const override = this.group.override
    if (!override) return
    if (name === 'listid') override.listId = param ?? 0
    else if (name === 'ls') override.index = param ?? 0
    else if (name === 'levelstartat' && this.lfoLevel >= 0)
      override.startAt.set(this.lfoLevel, param ?? 1)
  }

  private pictWord(name: string, param: number | undefined): void {
    const pict = this.group.pict!
    if (
      name === 'pngblip' ||
      name === 'jpegblip' ||
      name === 'emfblip' ||
      name === 'wmetafile' ||
      name === 'dibitmap' ||
      name === 'wbitmap' ||
      name === 'macpict' ||
      name === 'pmmetafile'
    ) {
      pict.kind = name
      return
    }
    if (param !== undefined) pict.values[name] = param
  }

  private endPicture(group: Group): void {
    const result = pictureOf(group.pict!, this.bytes)
    if (typeof result === 'string') {
      this.warn(result)
      return
    }
    const target = this.stack[this.stack.length - 1]
    // the picture belongs to the text around its group, wherever the group sat
    if (!target || target.story.kind === 'note') {
      if (target) this.warn('pictures in notes were not converted')
      return
    }
    // a hairline strip in a text box is page decoration, and inline it would take a line of its own height
    if (
      target.story.kind === 'shape' &&
      Math.min(result.widthTwips, result.heightTwips) < HAIRLINE_TWIPS
    )
      return
    const active = this.group
    this.group = { ...active, dest: 'body' }
    this.addRun({ text: '', chp: active.chp, picture: result })
    this.group = active
  }

  private setChp(patch: Partial<Chp>): void {
    this.group.chp = { ...this.group.chp, ...patch }
  }

  private setPap(patch: Partial<Pap>): void {
    this.group.pap = { ...this.group.pap, ...patch }
  }

  private characterWord(name: string, param: number | undefined): boolean {
    const on = param !== 0
    const chp = this.group.chp
    if (UNDERLINES.has(name)) {
      this.setChp({ underline: on ? UNDERLINES.get(name) : 'none' })
      return true
    }
    switch (name) {
      case 'plain':
        this.setChp({ ...clearChp(), font: undefined })
        return true
      case 'b':
        this.setChp({ bold: on })
        return true
      case 'i':
        this.setChp({ italic: on })
        return true
      case 'ulnone':
        this.setChp({ underline: 'none' })
        return true
      case 'strike':
      case 'striked':
        this.setChp({ strike: on })
        return true
      case 'super':
        this.setChp({ vertical: on ? 'superscript' : undefined })
        return true
      case 'sub':
        this.setChp({ vertical: on ? 'subscript' : undefined })
        return true
      case 'nosupersub':
        this.setChp({ vertical: undefined })
        return true
      case 'fs':
        if (param !== undefined && param > 0) {
          this.setChp({ size: param, ...(this.group.level ? { sizeSet: true } : {}) })
        }
        return true
      case 'cf':
        this.setChp({ color: param ?? 0 })
        return true
      case 'highlight':
        this.setChp({ highlight: param ?? 0 })
        return true
      case 'caps':
        this.setChp({ caps: on })
        return true
      case 'scaps':
        this.setChp({ smallCaps: on })
        return true
      case 'v':
        this.setChp({ hidden: on })
        return true
      case 'expnd':
        this.setChp({ spacingTwips: (param ?? 0) * 5 })
        return true
      case 'expndtw':
        this.setChp({ spacingTwips: param ?? 0 })
        return true
      case 'charscalex':
        this.setChp({ scale: param })
        return true
      case 'up':
        this.setChp({ positionHalfPoints: param ?? 6 })
        return true
      case 'dn':
        this.setChp({ positionHalfPoints: -(param ?? 6) })
        return true
      case 'f':
        if (param === undefined) return true
        if (chp.charClass === 'loch') this.setChp({ font: param, loch: param })
        else if (chp.charClass === 'dbch') this.setChp({ font: param, dbch: param })
        else if (chp.charClass === 'hich') this.setChp({ font: param })
        else this.setChp({ font: param, loch: undefined, dbch: undefined })
        return true
      case 'af':
        if (param === undefined) return true
        if (chp.charClass === 'loch') this.setChp({ loch: param })
        else if (chp.charClass === 'dbch') this.setChp({ dbch: param })
        return true
      case 'loch':
      case 'hich':
      case 'dbch':
        this.setChp({ charClass: name })
        return true
      case 'rtlch':
      case 'ltrch': {
        const rtl = name === 'rtlch' ? true : undefined
        if (chp.charClass || chp.rtl !== rtl) this.setChp({ charClass: undefined, rtl })
        return true
      }
      case 'fcs':
        if (chp.charClass) this.setChp({ charClass: undefined })
        return true
      case 'cs':
        this.setChp({ style: param })
        return true
      case 'lang':
        this.setChp({ lang: param })
        return true
      case 'langfe':
        this.setChp({ langFarEast: param })
        return true
      case 'deleted':
        if (on) this.warn('deleted text of tracked changes was dropped')
        this.setChp({ deleted: on })
        return true
      default:
        return false
    }
  }

  private paragraphWord(name: string, param: number | undefined): boolean {
    const value = param ?? 0
    switch (name) {
      case 'pard':
        this.group.pap = defaultPap()
        this.aimed = undefined
        this.tabKind = 'left'
        this.tabLeader = undefined
        return true
      case 'rtlpar':
      case 'ltrpar':
        this.setPap({ bidi: name === 'rtlpar' ? true : undefined })
        return true
      case 'ql':
        this.setPap({ alignment: 'left' })
        return true
      case 'qr':
        this.setPap({ alignment: 'right' })
        return true
      case 'qc':
        this.setPap({ alignment: 'center' })
        return true
      case 'qj':
        this.setPap({ alignment: 'justify' })
        return true
      case 'qd':
        this.setPap({ alignment: 'distribute' })
        return true
      case 'li':
      case 'lin':
        this.setPap({ left: value })
        return true
      case 'ri':
      case 'rin':
        this.setPap({ right: value })
        return true
      case 'fi':
        this.setPap({ firstLine: value })
        return true
      case 'sb':
        this.setPap({ before: value })
        return true
      case 'sa':
        this.setPap({ after: value })
        return true
      case 'sl':
        this.setPap({ line: value })
        return true
      case 'slmult':
        this.setPap({ lineMultiple: value === 1 })
        return true
      case 'tqr':
        this.tabKind = 'right'
        return true
      case 'tqc':
        this.tabKind = 'center'
        return true
      case 'tqdec':
        this.tabKind = 'decimal'
        return true
      case 'tldot':
        this.tabLeader = 'dot'
        return true
      case 'tlhyph':
        this.tabLeader = 'hyphen'
        return true
      case 'tlul':
        this.tabLeader = 'underscore'
        return true
      case 'tlth':
        this.tabLeader = 'heavy'
        return true
      case 'tlmdot':
        this.tabLeader = 'middleDot'
        return true
      case 'tx':
      case 'tb': {
        const { tabs } = this.group.pap
        // a list at its limit or a repeated position adds nothing, so nothing is copied for it
        if (tabs.length < MAX_TAB_STOPS && !tabs.some((tab) => tab.position === value))
          this.setPap({
            tabs: [
              ...tabs,
              {
                position: value,
                alignment: name === 'tb' ? 'bar' : this.tabKind,
                ...(this.tabLeader ? { leader: this.tabLeader } : {}),
              },
            ],
          })
        this.tabKind = 'left'
        this.tabLeader = undefined
        return true
      }
      case 'keep':
        this.setPap({ keep: param !== 0 })
        return true
      case 'keepn':
        this.setPap({ keepNext: param !== 0 })
        return true
      case 'pagebb':
        this.setPap({ pageBreakBefore: param !== 0 })
        return true
      case 'cbpat':
        this.setPap({ shading: value })
        return true
      case 's':
        this.setPap({ style: param })
        return true
      case 'intbl':
        this.setPap({ inTable: param !== 0 })
        return true
      case 'itap':
        this.setPap({
          nesting: Math.min(MAX_TABLE_DEPTH, Math.max(0, value)),
          ...(value > 0 ? { inTable: true } : {}),
        })
        return true
      case 'ls':
        this.setPap({ list: param })
        return true
      case 'ilvl':
        this.setPap({ listLevel: Math.min(8, Math.max(0, value)) })
        return true
      case 'brdrt':
      case 'brdrb':
      case 'brdrl':
      case 'brdrr': {
        const side = CELL_SIDES.get(name[4]!)!
        this.aimed = { sides: [side] }
        this.setPap({ borders: { ...this.group.pap.borders, [side]: newBorder() } })
        return true
      }
      case 'box': {
        const border = newBorder()
        this.aimed = { sides: ['top', 'left', 'bottom', 'right'] }
        this.setPap({ borders: { top: border, left: border, bottom: border, right: border } })
        return true
      }
      default:
        return false
    }
  }

  private borderWord(name: string, param: number | undefined): boolean {
    if (UNKEPT_BORDERS.has(name) || (this.group.dest !== 'body' && TABLE_BORDERS.has(name))) {
      this.aimed = undefined
      return true
    }
    const style = BORDER_STYLES.get(name)
    if (style !== undefined) {
      this.editBorder((border) => (border.style = style))
      return true
    }
    if (name === 'brdrw') {
      this.editBorder((border) => {
        border.width = param ?? 0
        if (border.style === '' && border.width > 0) border.style = 'single'
      })
      return true
    }
    if (name === 'brsp') {
      this.editBorder((border) => (border.space = param ?? 0))
      return true
    }
    if (name === 'brdrcf') {
      this.editBorder((border) => (border.color = param ?? 0))
      return true
    }
    return false
  }

  private aimAt(draft: BorderDraft): BorderDraft {
    this.aimed = { draft }
    return draft
  }

  /** a paragraph's border is replaced, not changed: the group outside still holds the old one */
  private editBorder(edit: (border: BorderDraft) => void): void {
    const { aimed } = this
    if (!aimed) return
    if ('draft' in aimed) return edit(aimed.draft)
    const borders = { ...this.group.pap.borders }
    const next = { ...(borders[aimed.sides[0]!] ?? newBorder()) }
    edit(next)
    for (const side of aimed.sides) borders[side] = next
    this.setPap({ borders })
  }

  private row(): RowDef {
    return this.group.nestProps ? this.nestRow : this.mainRow
  }

  private floating(row: RowDef): NonNullable<RowDef['position']> {
    row.position ??= {}
    return row.position
  }

  private tableWord(name: string, param: number | undefined): boolean {
    const value = param ?? 0
    const row = this.row()
    switch (name) {
      case 'trowd': {
        const fresh = defaultRow()
        if (this.group.nestProps) this.nestRow = fresh
        else this.mainRow = fresh
        this.cell = defaultCell()
        this.aimed = undefined
        return true
      }
      case 'tphmrg':
      case 'tphpg':
      case 'tphcol':
        this.floating(row).hAnchor =
          name === 'tphmrg' ? 'margin' : name === 'tphpg' ? 'page' : 'text'
        return true
      case 'tpvmrg':
      case 'tpvpg':
      case 'tpvpara':
        this.floating(row).vAnchor =
          name === 'tpvmrg' ? 'margin' : name === 'tpvpg' ? 'page' : 'text'
        return true
      case 'tposx':
        this.floating(row).xTwips = value
        return true
      case 'tposnegx':
        this.floating(row).xTwips = -Math.abs(value)
        return true
      case 'tposxc':
      case 'tposxr':
      case 'tposxi':
      case 'tposxo':
        this.floating(row).xTwips = { c: -4, r: -8, i: -12, o: -16 }[
          name[5] as 'c' | 'r' | 'i' | 'o'
        ]
        return true
      case 'tposy':
        this.floating(row).yTwips = value
        return true
      case 'tposnegy':
        this.floating(row).yTwips = -Math.abs(value)
        return true
      case 'tposyt':
        this.floating(row).yTwips = -4
        return true
      case 'tposyc':
        this.floating(row).yTwips = -8
        return true
      case 'tposyb':
        this.floating(row).yTwips = -12
        return true
      case 'tdfrmtxtLeft':
        this.floating(row).leftFromText = value
        return true
      case 'tdfrmtxtRight':
        this.floating(row).rightFromText = value
        return true
      case 'tdfrmtxtTop':
        this.floating(row).topFromText = value
        return true
      case 'tdfrmtxtBottom':
        this.floating(row).bottomFromText = value
        return true
      case 'tabsnoovrlp':
        this.floating(row).noOverlap = true
        return true
      case 'trgaph':
        row.gap = value
        return true
      case 'trleft':
        row.left = value
        return true
      case 'trqc':
        row.alignment = 'center'
        return true
      case 'trqr':
        row.alignment = 'right'
        return true
      case 'trrh':
        row.height = value
        return true
      case 'trhdr':
        row.header = true
        return true
      case 'trkeep':
        row.cantSplit = true
        return true
      case 'trbrdrt':
      case 'trbrdrl':
      case 'trbrdrb':
      case 'trbrdrr':
        row.borders[CELL_SIDES.get(name[6]!)!] = this.aimAt(newBorder())
        return true
      case 'trbrdrh':
        row.borders.horizontal = this.aimAt(newBorder())
        return true
      case 'trbrdrv':
        row.borders.vertical = this.aimAt(newBorder())
        return true
      case 'trpaddl':
      case 'trpaddt':
      case 'trpaddr':
      case 'trpaddb':
        row.padding[CELL_SIDES.get(name[6]!)!] = value
        return true
      case 'clbrdrt':
      case 'clbrdrl':
      case 'clbrdrb':
      case 'clbrdrr':
        this.cell.borders[CELL_SIDES.get(name[6]!)!] = this.aimAt(newBorder())
        return true
      case 'clcbpat':
        this.cell.shading = value
        return true
      case 'clvertalt':
        this.cell.vertical = undefined
        return true
      case 'clvertalc':
        this.cell.vertical = 'center'
        return true
      case 'clvertalb':
        this.cell.vertical = 'bottom'
        return true
      case 'clmgf':
        this.cell.mergeFirst = true
        return true
      case 'clmrg':
        this.cell.merged = true
        return true
      case 'clvmgf':
        this.cell.verticalMerge = 'restart'
        return true
      case 'clvmrg':
        this.cell.verticalMerge = 'continue'
        return true
      // Word writes the top padding as \clpadl and the left one as \clpadt
      case 'clpadl':
        this.cell.padding.top = value
        return true
      case 'clpadt':
        this.cell.padding.left = value
        return true
      case 'clpadb':
        this.cell.padding.bottom = value
        return true
      case 'clpadr':
        this.cell.padding.right = value
        return true
      case 'cellx':
        if (this.usedRows.delete(row)) row.cells = []
        this.cell.right = value
        row.cells.push(this.cell)
        this.cell = defaultCell()
        this.aimed = undefined
        return true
      case 'cell':
        this.endParagraph(1)
        this.endCell(1)
        return true
      case 'nestcell': {
        const depth = this.nestedDepth()
        this.endParagraph(depth)
        this.endCell(depth)
        return true
      }
      case 'row':
        this.closeLevels(this.group.story, 1)
        this.endRow(1, this.mainRow)
        return true
      case 'nestrow': {
        const depth = this.nestedDepth()
        this.closeLevels(this.group.story, depth)
        this.endRow(depth, this.nestRow)
        return true
      }
      default:
        return false
    }
  }

  private nestedDepth(): number {
    return Math.min(MAX_TABLE_DEPTH, Math.max(2, this.group.pap.nesting))
  }

  private documentWord(name: string, param: number | undefined): boolean {
    const value = param ?? 0
    const both = (patch: Partial<SectionProps>): boolean => {
      Object.assign(this.docSection, patch)
      Object.assign(this.section, patch)
      return true
    }
    const one = (patch: Partial<SectionProps>): boolean => {
      Object.assign(this.section, patch)
      return true
    }
    const breakType = SECTION_BREAKS.get(name)
    if (breakType) return one({ breakType })
    switch (name) {
      case 'ansi':
        this.codepage = 1252
        return true
      case 'mac':
        this.codepage = 10000
        return true
      case 'pc':
        this.codepage = 437
        return true
      case 'pca':
        this.codepage = 850
        return true
      case 'ansicpg':
        if (value > 0) this.codepage = value
        return true
      case 'deff':
        this.doc.defaultFont = value
        return true
      case 'deftab':
        this.doc.defaultTab = value
        return true
      case 'paperw':
        return both({ pageWidth: value })
      case 'paperh':
        return both({ pageHeight: value })
      case 'margl':
        return both({ left: value })
      case 'margr':
        return both({ right: value })
      case 'margt':
        return both({ top: value })
      case 'margb':
        return both({ bottom: value })
      case 'gutter':
        return both({ gutter: value })
      case 'landscape':
        return both({ landscape: true })
      case 'sectd':
        this.section = { ...this.docSection }
        this.aimed = undefined
        return true
      case 'pgwsxn':
        return one({ pageWidth: value })
      case 'pghsxn':
        return one({ pageHeight: value })
      case 'marglsxn':
        return one({ left: value })
      case 'margrsxn':
        return one({ right: value })
      case 'margtsxn':
        return one({ top: value })
      case 'margbsxn':
        return one({ bottom: value })
      case 'guttersxn':
        return one({ gutter: value })
      case 'headery':
        return one({ header: value })
      case 'footery':
        return one({ footer: value })
      case 'lndscpsxn':
        return one({ landscape: true })
      case 'cols':
        return one({ columns: Math.max(1, value) })
      case 'colsx':
        return one({ columnSpace: value })
      case 'linebetcol':
        return one({ columnLine: true })
      case 'titlepg':
        return one({ titlePage: true })
      case 'pgnstarts':
        return one({ pageStart: value })
      case 'pgnrestart':
        return one({ pageRestart: true })
      default:
        return false
    }
  }

  private structureWord(name: string): void {
    const group = this.group
    if (name === 'par') {
      this.endParagraph()
    } else if (name === 'sect') {
      if (group.story !== this.body) return
      if (this.body.runs.length > 0) this.endParagraph()
      this.closeLevels(this.body, 0)
      this.doc.sections.push({
        props: this.section,
        stories: this.stories,
        endBlock: this.body.blocks.length,
      })
      this.section = { ...this.section }
      this.stories = {}
    } else if (name === 'ftnalt') {
      if (group.note) group.note.kind = 'endnote'
    } else if (name === 'chpgn') {
      this.addRun({ text: '', chp: group.chp, field: 'PAGE' })
    }
  }

  private level(story: Story, depth: number): Level {
    let level = story.levels[depth]
    if (!level) {
      level = { rows: [], cells: [], paragraphs: [], nested: new Map() }
      story.levels[depth] = level
    }
    return level
  }

  /**
   * Tables deeper than `depth` are complete: each goes to the nearest table
   * around it that has content, or to the story when there is none, so a
   * nesting depth nothing led up to does not make a table per skipped level.
   */
  private closeLevels(story: Story, depth: number): void {
    for (let at = story.levels.length - 1; at > depth; at--) {
      const level = story.levels[at]
      if (!level) continue
      if (level.paragraphs.length > 0 || level.nested.size > 0 || level.cells.length > 0) {
        if (level.paragraphs.length > 0 || level.nested.size > 0) this.closeCell(level)
        level.rows.push({
          cells: level.cells,
          def: rowSnapshot(at === 1 ? this.mainRow : this.nestRow),
        })
        level.cells = []
      }
      if (level.rows.length === 0) continue
      const table: TableDraft = { rows: level.rows }
      let holder = at - 1
      while (holder > depth && !story.levels[holder]) holder--
      if (holder === 0) {
        story.blocks.push({ kind: 'table', table })
      } else {
        const parent = this.level(story, holder)
        const key = parent.paragraphs.length
        const tables = parent.nested.get(key)
        if (tables) tables.push(table)
        else parent.nested.set(key, [table])
      }
    }
    story.levels.length = Math.min(story.levels.length, depth + 1)
  }

  private closeCell(level: Level): void {
    level.cells.push({ paragraphs: level.paragraphs, nested: level.nested })
    level.paragraphs = []
    level.nested = new Map()
  }

  private endCell(depth: number): void {
    this.closeCell(this.level(this.group.story, depth))
  }

  private endRow(depth: number, def: RowDef): void {
    const level = this.level(this.group.story, depth)
    if (level.paragraphs.length > 0 || level.nested.size > 0) this.closeCell(level)
    this.aimed = undefined
    this.usedRows.add(def)
    if (level.cells.length === 0) return
    level.rows.push({ cells: level.cells, def: rowSnapshot(def) })
    level.cells = []
  }

  /** the paragraph mark: `forced` is the table depth a cell mark puts the paragraph at */
  private endParagraph(forced?: number): void {
    const group = this.group
    if (group.dest !== 'body') return
    const story = group.story
    const paragraph: ParaDraft = {
      runs: story.runs,
      pap: group.pap,
      mark: group.chp,
      listText: story.listText,
    }
    story.runs = []
    story.listText = []
    this.aimed = undefined
    const depth = forced ?? (group.pap.inTable ? Math.max(1, group.pap.nesting) : 0)
    this.closeLevels(story, depth)
    if (depth === 0) {
      story.blocks.push({ kind: 'paragraph', paragraph })
      appendAll(story.blocks, story.pending)
    } else {
      const level = this.level(story, depth)
      level.paragraphs.push(paragraph)
      for (const block of story.pending)
        if (block.kind === 'paragraph') level.paragraphs.push(block.paragraph)
    }
    story.pending = []
  }

  private finishStory(story: Story): void {
    if (story.runs.length > 0 || story.listText.length > 0) {
      const active = this.group
      this.group = { ...active, story, dest: 'body' }
      this.endParagraph()
      this.group = active
    }
    this.closeLevels(story, 0)
    appendAll(story.blocks, story.pending)
    story.pending = []
  }
}

function clearChp(): Chp {
  return {
    ...DEFAULT_CHP,
    bold: undefined,
    italic: undefined,
    underline: undefined,
    strike: undefined,
    vertical: undefined,
    caps: undefined,
    smallCaps: undefined,
    hidden: undefined,
    spacingTwips: undefined,
    scale: undefined,
    positionHalfPoints: undefined,
    loch: undefined,
    dbch: undefined,
    charClass: undefined,
    rtl: undefined,
    sizeSet: undefined,
    style: undefined,
    deleted: undefined,
  }
}

function isEmptyBlock(block: BlockDraft): boolean {
  return (
    block.kind === 'paragraph' &&
    block.paragraph.runs.every((run) => !run.picture && !run.field && run.text.trim() === '')
  )
}

/** a text box's leading and trailing empty paragraphs only held the box open */
function trimEmpty(blocks: BlockDraft[]): BlockDraft[] {
  let start = 0
  let end = blocks.length
  while (start < end && isEmptyBlock(blocks[start]!)) start++
  while (end > start && isEmptyBlock(blocks[end - 1]!)) end--
  return blocks.slice(start, end)
}

const newBorder = (): BorderDraft => ({ style: '', width: 0, space: 0, color: 0 })

/** the row as it stands at its row mark; the words that follow define the next one */
function rowSnapshot(def: RowDef): RowDef {
  return {
    ...def,
    cells: [...def.cells],
    borders: { ...def.borders },
    padding: { ...def.padding },
    ...(def.position ? { position: { ...def.position } } : {}),
  }
}

function liveField(instruction: string): string | undefined {
  const name = /^\s*([A-Za-z]+)/.exec(instruction)?.[1]?.toUpperCase()
  return name === 'PAGE' || name === 'NUMPAGES' || name === 'SECTIONPAGES' ? name : undefined
}

/** the address of a HYPERLINK field; a link to a bookmark has no target in the converted file */
function hyperlinkTarget(instruction: string): string | undefined {
  const found = /^\s*HYPERLINK\s+(.*)$/is.exec(instruction)
  if (!found) return undefined
  const rest = found[1]!.trim()
  if (/^\\l\b/i.test(rest)) return undefined
  const quoted = /^"([^"]*)"/.exec(rest)
  const href = (quoted ? quoted[1]! : (rest.split(/\s+/)[0] ?? '')).replace(/\\\\/g, '\\').trim()
  return href === '' ? undefined : href
}
