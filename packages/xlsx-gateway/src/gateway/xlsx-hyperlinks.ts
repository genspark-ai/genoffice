/// Surgical hyperlink editing for a worksheet part and its .rels sibling.
/// External targets live as TargetMode="External" relationships referenced by
/// r:id; internal anchors use the `location` attribute and need no rel.

import { escapeRegExp, nextFreeRelationshipId, RELATIONSHIP_ID } from './xlsx-sheets'

export { ensureRelationshipNamespace } from './xlsx-namespace'

export class HyperlinkEditError extends Error {}

export interface HyperlinkEdit {
  readonly row: number
  readonly column: number
  /// '#Sheet!A1' = internal anchor (leading '#' stripped into `location`);
  /// anything else = external URL; null removes the link.
  readonly target: string | null
}

export interface HyperlinkPatch {
  readonly worksheetXml: string
  /// null when the sheet had no rels file and still needs none.
  readonly relsXml: string | null
  readonly relsChanged: boolean
}

const HYPERLINK_REL_TYPE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink'
const EMPTY_RELS =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
  '</Relationships>'

/// Below this, searching the XML per edit is cheaper than indexing it.
const MIN_INDEXED_EDITS = 4

export function applyHyperlinkEdits(
  worksheetXml: string,
  relsXml: string | null,
  edits: readonly HyperlinkEdit[],
): HyperlinkPatch {
  const indexed =
    edits.length < MIN_INDEXED_EDITS ? null : applyIndexedEdits(worksheetXml, relsXml, edits)
  return indexed ?? applyRescanningEdits(worksheetXml, relsXml, edits)
}

/// Reads both parts once and edits their hyperlink / Relationship tags in
/// place. Null when a part is too irregular for that to be exact.
function applyIndexedEdits(
  worksheetXml: string,
  relsXml: string | null,
  edits: readonly HyperlinkEdit[],
): HyperlinkPatch | null {
  const oldRels = relsXml ?? EMPTY_RELS
  const links = splitAtTags(worksheetXml, 'hyperlink', '</hyperlinks>')
  const rels = splitAtTags(oldRels, 'Relationship', '</Relationships>')
  if (links === null || rels === null || !oldRels.includes('</Relationships>')) return null
  // Such a location reads as the start of an r:id attribute.
  if (edits.some((edit) => edit.target?.startsWith('#') && edit.target.endsWith('r:id='))) {
    return null
  }

  // Tag positions by cell / relationship id, in document order. New tags are
  // pushed past the original pieces and spliced in at the end.
  const linksByRef = new Map<string, number[]>()
  const relsById = new Map<string, number[]>()
  const relUses = new Map<string, number>()
  const takenIds = new Map<string, number>()
  let lowestFree = 1
  let relsChanged = false

  const indexLink = (tag: string, position: number): void => {
    const relId = linkRelId(tag)
    if (relId !== undefined) addCount(relUses, relId, 1)
    if (!tag.endsWith('/>')) return
    for (const match of tag.matchAll(/\bref="(?=([A-Z]+\d+)")/g)) {
      addPosition(linksByRef, match[1]!, position)
    }
  }
  const indexRel = (tag: string, position: number): void => {
    if (!tag.endsWith('/>')) return
    for (const match of tag.matchAll(/\bId=["'](?=([\w-]+)["'])/g)) {
      addPosition(relsById, match[1]!, position)
    }
  }
  for (let position = 1; position < links.length; position += 2) {
    const tag = links[position]!
    // An r:id that runs past its tag, or one relsById cannot look up.
    if (/\br:id="[^"]*$/.test(tag) || /[^\w-]/.test(linkRelId(tag) ?? '')) return null
    indexLink(tag, position)
  }
  for (let position = 1; position < rels.length; position += 2) indexRel(rels[position]!, position)
  for (const match of oldRels.matchAll(RELATIONSHIP_ID)) addCount(takenIds, `rId${match[2]}`, 1)

  const dropRel = (relId: string): void => {
    const tag = takeFirst(rels, relsById.get(relId))
    if (tag === undefined) return
    relsChanged = true
    for (const match of tag.matchAll(RELATIONSHIP_ID)) {
      addCount(takenIds, `rId${match[2]}`, -1)
      lowestFree = Math.max(1, Math.min(lowestFree, Number(match[2])))
    }
  }
  const allocateRel = (target: string): string => {
    while (takenIds.get(`rId${lowestFree}`)) lowestFree += 1
    const relId = `rId${lowestFree}`
    const tag = relationshipElement(relId, target)
    for (const match of tag.matchAll(RELATIONSHIP_ID)) addCount(takenIds, `rId${match[2]}`, 1)
    indexRel(tag, rels.push(tag) - 1)
    relsChanged = true
    return relId
  }

  const linkPieces = links.length
  const relPieces = rels.length
  for (const edit of edits) {
    const ref = toA1(edit.row, edit.column)
    const removed = takeFirst(links, linksByRef.get(ref))
    const relId = removed === undefined ? undefined : linkRelId(removed)
    if (relId !== undefined && addCount(relUses, relId, -1) === 0) dropRel(relId)
    if (edit.target === null) continue
    const tag = hyperlinkElement(ref, edit.target, allocateRel)
    indexLink(tag, links.push(tag) - 1)
  }

  let xml = links.slice(0, linkPieces).join('')
  if (links.length > linkPieces) {
    xml = insertHyperlinkElement(xml, links.slice(linkPieces).join(''))
  }
  const newRels = rels.slice(relPieces).join('')
  return {
    worksheetXml: dropEmptySection(xml),
    relsXml: relsChanged
      ? rels
          .slice(0, relPieces)
          .join('')
          .replace('</Relationships>', () => `${newRels}</Relationships>`)
      : relsXml,
    relsChanged,
  }
}

/// Splits so that odd pieces are the `<name …>` tags. Null when a tag follows
/// the first `close` (new tags go there, so order would be lost) or when
/// removing a tag could join the text around it into another one.
function splitAtTags(xml: string, name: string, close: string): string[] | null {
  const tail = xml.slice(Math.max(0, xml.indexOf(close)))
  if (new RegExp(`<${name}\\b`).test(tail)) return null
  const pieces = xml.split(new RegExp(`(<${name}\\b[^>]*>)`))
  const separable = pieces.every((piece, position) => {
    if (position % 2 === 1) return !piece.includes('<', 1)
    const before = piece.trimEnd()
    return position === pieces.length - 1 || before === '' || before.endsWith('>')
  })
  return separable ? pieces : null
}

function linkRelId(tag: string): string | undefined {
  return /\br:id="([^"]+)"/.exec(tag)?.[1]
}

function addPosition(index: Map<string, number[]>, key: string, position: number): void {
  const positions = index.get(key)
  if (positions) positions.push(position)
  else index.set(key, [position])
}

function addCount(counts: Map<string, number>, key: string, change: number): number {
  const count = (counts.get(key) ?? 0) + change
  counts.set(key, count)
  return count
}

function takeFirst(pieces: string[], positions: readonly number[] = []): string | undefined {
  const position = positions.find((candidate) => pieces[candidate] !== '')
  if (position === undefined) return undefined
  const tag = pieces[position]
  pieces[position] = ''
  return tag
}

/// For a few edits or irregular parts: every edit searches the whole XML.
function applyRescanningEdits(
  worksheetXml: string,
  relsXml: string | null,
  edits: readonly HyperlinkEdit[],
): HyperlinkPatch {
  let xml = worksheetXml
  let rels = relsXml
  let relsChanged = false

  const relIdsInUse = (): Set<string> => {
    const used = new Set<string>()
    for (const element of xml.matchAll(/<hyperlink\b[^>]*?\br:id="([^"]+)"/g)) {
      if (element[1]) used.add(element[1])
    }
    return used
  }
  const dropUnusedRel = (relId: string): void => {
    if (rels === null || relIdsInUse().has(relId)) return
    // Quote-agnostic like the id scan in xlsx-sheets.ts: a single-quoted
    // r:id is document-controlled; unescaped it could match every relationship.
    const next = rels.replace(
      new RegExp(`<Relationship\\b[^>]*\\bId=["']${escapeRegExp(relId)}["'][^>]*/>`),
      '',
    )
    if (next !== rels) {
      rels = next
      relsChanged = true
    }
  }
  const allocateRel = (target: string): string => {
    if (rels === null) {
      rels = EMPTY_RELS
      relsChanged = true
    }
    const relId = nextFreeRelationshipId(rels)
    const element = relationshipElement(relId, target)
    const close = rels.replace('</Relationships>', () => `${element}</Relationships>`)
    if (close !== rels) {
      rels = close
    } else {
      const emptyRoot = /<Relationships\b([^>]*)\/>/.exec(rels)
      if (emptyRoot) {
        rels = rels.replace(
          emptyRoot[0],
          `<Relationships${emptyRoot[1]}>${element}</Relationships>`,
        )
      }
    }
    relsChanged = true
    return relId
  }

  for (const edit of edits) {
    const ref = toA1(edit.row, edit.column)
    const existingPattern = new RegExp(`<hyperlink\\b[^>]*?\\bref="${ref}"[^>]*/>`)
    const existing = existingPattern.exec(xml)?.[0]
    const existingRelId = existing === undefined ? undefined : linkRelId(existing)
    if (existing !== undefined) {
      xml = xml.replace(existingPattern, '')
    }
    if (existingRelId !== undefined) dropUnusedRel(existingRelId)
    if (edit.target === null) continue

    xml = insertHyperlinkElement(xml, hyperlinkElement(ref, edit.target, allocateRel))
  }
  return { worksheetXml: dropEmptySection(xml), relsXml: rels, relsChanged }
}

function hyperlinkElement(
  ref: string,
  target: string,
  allocateRel: (target: string) => string,
): string {
  return target.startsWith('#')
    ? `<hyperlink ref="${ref}" location="${escapeXmlAttribute(target.slice(1))}"/>`
    : `<hyperlink ref="${ref}" r:id="${allocateRel(target)}"/>`
}

function relationshipElement(relId: string, target: string): string {
  return (
    `<Relationship Id="${relId}" Type="${HYPERLINK_REL_TYPE}" ` +
    `Target="${escapeXmlAttribute(target)}" TargetMode="External"/>`
  )
}

/// An emptied section must go — Excel repairs `<hyperlinks/>` with no children.
function dropEmptySection(xml: string): string {
  return xml.replace(/<hyperlinks>\s*<\/hyperlinks>/, '')
}

function insertHyperlinkElement(xml: string, element: string): string {
  if (xml.includes('</hyperlinks>')) {
    return xml.replace('</hyperlinks>', () => `${element}</hyperlinks>`)
  }
  const section = `<hyperlinks>${element}</hyperlinks>`
  // Schema order: hyperlinks follows dataValidations / conditionalFormatting /
  // mergeCells / sheetData and precedes print-related elements and drawings.
  const anchor =
    /<printOptions\b|<pageMargins\b|<pageSetup\b|<headerFooter\b|<rowBreaks\b|<colBreaks\b|<drawing\b|<legacyDrawing\b|<picture\b|<oleObjects\b|<tableParts\b|<extLst\b/.exec(
      xml,
    )
  if (anchor) {
    return xml.slice(0, anchor.index) + section + xml.slice(anchor.index)
  }
  const end = xml.lastIndexOf('</worksheet>')
  if (end === -1) throw new HyperlinkEditError('Worksheet has no closing element.')
  return xml.slice(0, end) + section + xml.slice(end)
}

function toA1(row: number, column: number): string {
  let letters = ''
  let remaining = column + 1
  while (remaining > 0) {
    remaining -= 1
    letters = String.fromCharCode(65 + (remaining % 26)) + letters
    remaining = Math.floor(remaining / 26)
  }
  return `${letters}${row + 1}`
}

function escapeXmlAttribute(input: string): string {
  return input
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;')
}
