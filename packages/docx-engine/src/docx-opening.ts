import { INK_NAME_PREFIX } from './ink'
import { advanceFieldStack, fieldCharacters, markInsideFieldCode } from './parse-fields'
import { stripTextboxes } from './parse-props'
import { splitSdtParts } from './parse-sdt'
import type { BodyElement } from './scan'
import { readSectionSettings, readSections } from './section'
import type { Block, SectionInfo, SectionSettings } from './types'

const OPENING_BLOCKS = 32

export interface OpeningBodyBudget {
  blocks: number
  minTailText: number
  maxTailText: number
}

interface DocxOpeningPlan {
  through: number
  budget: OpeningBodyBudget | undefined
  controls: ReadonlyMap<BodyElement, ReturnType<typeof splitSdtParts>>
  sections: SectionInfo[]
  defaultSection: SectionSettings
}

// Only literal, space-preserved runs contribute to the lower bound. Other
// paragraphs can project to empty text, for example when a field is folded.
const literalParagraph = /^<w:p><w:r><w:t xml:space="preserve">([^<&\r]+)<\/w:t><\/w:r><\/w:p>$/

// These document elements copy text or turn it into one-glyph controls. Plain
// table cells visit each source paragraph once and grid gaps contribute no text.
// Linked stories, unsupported body markup and synthesised field results require
// the full parse when they lie outside the computed opening.
const textProjectionBlock = /^(?:w:p|w:tbl|w:sectPr)$/
const deferredText =
  /<(?:w:(?:altChunk|sdt|fldChar|fldSimple|instrText|delInstrText|footnoteReference|endnoteReference|txbxContent|pict|object|ruby)|m:oMath)(?=[\s/>])|<!/
const unknownDrawing = /<w:drawing(?!\s*>\s*<wp:inline(?=[\s>]))/

function openingBudget(
  body: readonly BodyElement[],
  xml: string,
  through: number,
  blocks: number,
  countLiteralText: boolean,
): OpeningBodyBudget | undefined {
  // An internal entity may produce more characters than its source token.
  if (xml.includes('<!DOCTYPE')) return
  let minTailText = 0
  let maxTailText = 0
  for (let i = through + 1; i < body.length; i++) {
    const element = body[i]
    const fragment = xml.slice(element.start, element.end)
    if (
      !textProjectionBlock.test(element.name) ||
      deferredText.test(fragment) ||
      unknownDrawing.test(fragment)
    )
      return
    if (countLiteralText && element.name === 'w:p') {
      const literal = literalParagraph.exec(fragment)?.[1]
      if (literal?.trim()) minTailText += literal.length
    }
    maxTailText += fragment.length
  }
  return { blocks, minTailText, maxTailText }
}

/** A safe stopping point for the canonical body walk. The source coordinates
 * use the same split-control fragments as the final editable document. */
export function planDocxOpening(
  body: readonly BodyElement[],
  xml: string,
  gutterAtTop: boolean,
  expandAltChunks: boolean,
  countLiteralText: boolean,
): DocxOpeningPlan | undefined {
  // Expanded chunks can introduce any number of blocks and merge global
  // formatting definitions. No opening snapshot is available before that walk.
  if (
    (expandAltChunks && body.some((element) => element.name === 'w:altChunk')) ||
    xml.includes(INK_NAME_PREFIX)
  )
    return

  const sectionAnchors: Array<Pick<Block, 'originalXml' | 'docxIndex' | 'hidden'>> = []
  let blockCount = 0
  const record = (originalXml: string, hidden?: boolean) => {
    if (originalXml.includes('<w:sectPr')) {
      sectionAnchors.push({ originalXml, docxIndex: blockCount, hidden })
    }
    blockCount++
  }

  const controls = new Map<BodyElement, ReturnType<typeof splitSdtParts>>()
  const fieldRuns: Array<{ first: number; last: number }> = []
  const openFields: boolean[] = []
  let firstOpen = -1
  let lastField = -1
  const closeFieldRun = () => {
    if (firstOpen >= 0 && lastField > firstOpen)
      fieldRuns.push({ first: firstOpen, last: lastField })
    firstOpen = -1
  }

  let through = -1
  for (const [index, element] of body.entries()) {
    const fragment = xml.slice(element.start, element.end)
    if (element.name === 'w:p') {
      if (fragment.includes('<w:fldChar')) {
        const localFields: boolean[] = []
        for (const kind of fieldCharacters(stripTextboxes(fragment))) {
          advanceFieldStack(localFields, kind)
          advanceFieldStack(openFields, kind)
          lastField = index
        }
        if (firstOpen < 0 && markInsideFieldCode(localFields)) firstOpen = index
        if (!markInsideFieldCode(openFields)) closeFieldRun()
      }
    } else {
      closeFieldRun()
      openFields.length = 0
      lastField = -1
    }

    if (element.name === 'w:sdt') {
      const parts = splitSdtParts(fragment)
      controls.set(element, parts)
      if (parts) {
        for (const part of parts) record(fragment.slice(part.start, part.end))
      } else record(fragment)
    } else record(fragment, element.name === 'w:sectPr')
    if (through < 0 && blockCount >= OPENING_BLOCKS) through = index
  }
  closeFieldRun()

  // A paragraph's local field stack is a suffix of the stack carried across
  // this run. Once the carried stack exits code, every still-open local
  // instruction has also exited code. At a source boundary, the last event
  // is the latest possible dependency even for an unterminated outer field.
  for (const { first, last } of fieldRuns) {
    if (first <= through && through < last) through = last
  }
  if (through < 0 || through >= body.length - 1) return

  // Documents with no authored section still have an implicit final range.
  if (!sectionAnchors.length) sectionAnchors.push({ docxIndex: blockCount - 1, originalXml: null })
  const facts = { blocks: sectionAnchors, gutterAtTop }
  return {
    through,
    budget: openingBudget(body, xml, through, blockCount, countLiteralText),
    controls,
    sections: readSections(facts),
    defaultSection: readSectionSettings(facts),
  }
}

/** The order and wrapping of these drawings can depend on unbuilt blocks. */
export function hasUnresolvedOpeningDrawings(blocks: readonly Block[]): boolean {
  return blocks.some(
    (block) =>
      block.imageZOrder !== undefined ||
      block.textboxes?.some((box) => box.floating || box.z !== undefined),
  )
}
