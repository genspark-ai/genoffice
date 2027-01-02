/**
 * Hangul footnotes and endnotes (hp:footNote / hp:endNote) as Word's note parts.
 *
 * The note's paragraphs go to word/footnotes.xml or word/endnotes.xml and its
 * mark stays in the text. Word counts the marks by itself, so a section's
 * number format, start and restart (hp:footNotePr / hp:endNotePr) become its
 * w:footnotePr / w:endnotePr, and a number that still comes out different from
 * the one Hangul saved is reported as `note-numbers`.
 */

import type { NoteProps, SectionSettings } from '../../docx-engine/src/index'
import type JSZip from 'jszip'
import { withoutDrawings } from './headerfooter'
import { addDocumentPart } from './parts'
import { attr, descendants, firstChild, intAttr, type XNode } from './xml'

export type NoteKind = 'footnote' | 'endnote'

const KINDS: readonly NoteKind[] = ['footnote', 'endnote']

const NOTE_ELEMENT: Record<string, NoteKind> = {
  'hp:footNote': 'footnote',
  'hp:endNote': 'endnote',
}

/** the kind of note a control child is; undefined for any other control */
export const noteKindOf = (name: string): NoteKind | undefined => NOTE_ELEMENT[name]

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

/** Hangul number types (hp:autoNumFormat type) → w:numFmt */
const NUM_FMT: Record<string, string> = {
  DIGIT: 'decimal',
  CIRCLED_DIGIT: 'decimalEnclosedCircle',
  ROMAN_CAPITAL: 'upperRoman',
  ROMAN_SMALL: 'lowerRoman',
  LATIN_CAPITAL: 'upperLetter',
  LATIN_SMALL: 'lowerLetter',
  HANGUL_SYLLABLE: 'ganada',
  HANGUL_JAMO: 'chosung',
  IDEOGRAPH: 'japaneseCounting',
  HANJA_DIGIT: 'japaneseCounting',
}

/** the largest w:numStart Word takes */
const MAX_NUM_START = 16383

/** how a section numbers one kind of note */
interface NoteRule {
  format: string
  start: number
  restart: 'continuous' | 'eachSect' | 'eachPage'
  atSectionEnd: boolean
}

const DEFAULT_RULE: NoteRule = {
  format: 'DIGIT',
  start: 1,
  restart: 'continuous',
  atSectionEnd: false,
}

type NoteRules = Record<NoteKind, NoteRule>

function readRule(secPr: XNode, name: string): NoteRule {
  const node = firstChild(secPr, name)
  if (!node) return DEFAULT_RULE
  const numbering = firstChild(node, 'hp:numbering')
  const type = attr(numbering, 'type')
  const start = intAttr(numbering, 'newNum', 1)
  return {
    format: attr(firstChild(node, 'hp:autoNumFormat'), 'type') ?? 'DIGIT',
    // the start number only counts where the numbering starts over in the section
    start:
      type === 'ON_SECTION' && Number.isInteger(start) && start > 0 && start <= MAX_NUM_START
        ? start
        : 1,
    restart: type === 'ON_SECTION' ? 'eachSect' : type === 'ON_PAGE' ? 'eachPage' : 'continuous',
    atSectionEnd: attr(firstChild(node, 'hp:placement'), 'place') === 'END_OF_SECTION',
  }
}

/** only what differs from Word's defaults: 1, 2, 3 for footnotes but i, ii, iii for endnotes */
function noteProps(kind: NoteKind, rule: NoteRule): NoteProps | undefined {
  const numFmt = NUM_FMT[rule.format] ?? 'decimal'
  const props: NoteProps = {
    ...(kind === 'endnote' || numFmt !== 'decimal' ? { numFmt } : {}),
    ...(rule.start > 1 ? { numStart: rule.start } : {}),
    ...(rule.restart !== 'continuous' ? { numRestart: rule.restart } : {}),
  }
  return Object.keys(props).length > 0 ? props : undefined
}

/**
 * The characters set before and after a mark. A note stores them as UTF-16
 * codes (suffixChar="41" is the ")" of "1)"), 0 for none.
 */
export function markAffixes(note: XNode): { prefix: string; suffix: string } {
  const char = (name: string): string => {
    const code = intAttr(note, name, 0)
    const printable = Number.isInteger(code) && code > 0x20 && code < 0xfffe
    return printable && !(code >= 0xd800 && code < 0xe000) ? String.fromCharCode(code) : ''
  }
  return { prefix: char('prefixChar'), suffix: char('suffixChar') }
}

/** the notes of a document, collected while its body is written */
export class Notes {
  /** in the order they were read, with the number Hangul saved (0: none) */
  private readonly entries: Record<NoteKind, { xml: string; saved: number }[]> = {
    footnote: [],
    endnote: [],
  }
  /** the same notes in the order of their marks */
  private readonly ordered: Record<NoteKind, string[]> = { footnote: [], endnote: [] }
  private readonly counted: Record<NoteKind, number> = { footnote: 0, endnote: 0 }
  private rules: NoteRules = { footnote: DEFAULT_RULE, endnote: DEFAULT_RULE }
  /** the kinds of note the document holds; its sections need no properties for the others */
  private readonly used: Record<NoteKind, boolean>
  /** where the endnotes stand: END_OF_SECTION or not */
  private readonly endnotePlaces = new Set<boolean>()

  constructor(
    sections: XNode[][],
    private readonly report: (what: string, count?: number) => void,
  ) {
    const holds = (name: string): boolean =>
      sections.some((section) => descendants(section, name).length > 0)
    this.used = { footnote: holds('hp:footNote'), endnote: holds('hp:endNote') }
  }

  /** the note properties of the section that starts here */
  startSection(secPr: XNode): Pick<SectionSettings, 'footnotePr' | 'endnotePr'> {
    this.rules = {
      footnote: readRule(secPr, 'hp:footNotePr'),
      endnote: readRule(secPr, 'hp:endNotePr'),
    }
    const footnotePr = this.used.footnote ? noteProps('footnote', this.rules.footnote) : undefined
    const endnotePr = this.used.endnote ? noteProps('endnote', this.rules.endnote) : undefined
    return { ...(footnotePr ? { footnotePr } : {}), ...(endnotePr ? { endnotePr } : {}) }
  }

  /** store a note written as OOXML blocks; returns the id its mark refers to until endSection */
  add(kind: NoteKind, note: XNode, blocks: string[]): number {
    const pictures = blocks.join('').split('<w:drawing>').length - 1
    if (pictures > 0) this.report('images', pictures)
    if (!NUM_FMT[this.rules[kind].format]) this.report('note-number-formats')
    if (kind === 'endnote') this.placeEndnote(this.rules.endnote.atSectionEnd)
    const content = withoutDrawings(blocks)
    // a note, like a cell, has to end in a paragraph
    if (!/^<w:p[\s>/]/.test(content[content.length - 1] ?? '')) content.push('<w:p/>')
    this.entries[kind].push({ xml: content.join(''), saved: intAttr(note, 'number', 0) })
    return this.entries[kind].length
  }

  /** Word has one place for all endnotes of a document: where a file has both, the section end wins */
  private placeEndnote(atSectionEnd: boolean): void {
    if (this.endnotePlaces.has(atSectionEnd)) return
    this.endnotePlaces.add(atSectionEnd)
    if (this.endnotePlaces.size > 1) this.report('endnote-position')
  }

  /**
   * Number a finished section's marks the way Word will, in the order they were
   * written. Their ids follow that order, which the order of reading can differ
   * from (a text box moves behind its paragraph): LibreOffice pairs marks and
   * notes by it. A number that differs from Hangul's (hp:newNum in the middle
   * of a section) is reported, except where numbers start over on each page and
   * so depend on the layout.
   */
  endSection(blocks: string[]): string[] {
    for (const kind of KINDS) {
      if (this.rules[kind].restart === 'eachSect') this.counted[kind] = 0
    }
    return blocks.map((block) =>
      block.replace(/<w:(footnote|endnote)Reference w:id="(\d+)"\/>/g, (_, name, id) => {
        const kind = name as NoteKind
        const note = this.entries[kind][Number(id) - 1]
        const rule = this.rules[kind]
        const number = rule.start + this.counted[kind]++
        if (note.saved > 0 && note.saved !== number && rule.restart !== 'eachPage') {
          this.report('note-numbers')
        }
        this.ordered[kind].push(note.xml)
        return `<w:${kind}Reference w:id="${this.ordered[kind].length}"/>`
      }),
    )
  }

  /** the document-wide settings of the notes, in front of w:compat in word/settings.xml */
  settingsXml(): string {
    return this.endnotePlaces.has(true) ? '<w:endnotePr><w:pos w:val="sectEnd"/></w:endnotePr>' : ''
  }

  async addParts(zip: JSZip): Promise<void> {
    for (const kind of KINDS) {
      if (this.ordered[kind].length === 0) continue
      await addDocumentPart(
        zip,
        `${kind}s.xml`,
        partXml(kind, this.ordered[kind]),
        `${R_NS}/${kind}s`,
        `application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}s+xml`,
      )
    }
  }
}

/** word/footnotes.xml or word/endnotes.xml: Word's two separator entries, then the notes */
function partXml(kind: NoteKind, notes: string[]): string {
  const separator = (type: string, id: number): string =>
    `<w:${kind} w:type="${type}" w:id="${id}"><w:p><w:pPr>` +
    '<w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>' +
    `<w:r><w:${type}/></w:r></w:p></w:${kind}>`
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    `<w:${kind}s xmlns:w="${W_NS}" xmlns:r="${R_NS}">` +
    separator('separator', -1) +
    separator('continuationSeparator', 0) +
    notes.map((xml, index) => `<w:${kind} w:id="${index + 1}">${xml}</w:${kind}>`).join('') +
    `</w:${kind}s>`
  )
}
