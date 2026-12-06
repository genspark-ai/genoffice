import { describe, expect, it } from 'vitest'
import { applyTrackedChangesXml, parseDocx, readTrackedChangeRecords } from '../src/index'
import { buildDocx } from './helpers/build-docx'

const AT = 'w:author="A" w:date="2026-01-01T00:00:00Z"'

// issue #2808: deleting a field with Track Changes on wraps the field's runs in
// w:del (fldChar + delInstrText + delText). A field that cannot fold into a run
// (a TOC here) keeps the paragraph a passthrough block, and its revisions must
// still be listable and resolvable
const DELETED_FIELD_P =
  '<w:p><w:r><w:t xml:space="preserve">A </w:t></w:r>' +
  `<w:del w:id="1" ${AT}>` +
  '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
  '<w:r><w:delInstrText xml:space="preserve"> TOC \\o &quot;1-3&quot; </w:delInstrText></w:r>' +
  '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
  '<w:r><w:delText>link text</w:delText></w:r>' +
  '<w:r><w:fldChar w:fldCharType="end"/></w:r>' +
  '</w:del>' +
  `<w:ins w:id="90" ${AT}><w:r><w:t> other</w:t></w:r></w:ins>` +
  '</w:p>'

// the same deletion around a hyperlink: that field folds into a run, so the paragraph is editable
const DELETED_LINK_P =
  '<w:p><w:r><w:t xml:space="preserve">A </w:t></w:r>' +
  `<w:del w:id="1" ${AT}>` +
  '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
  '<w:r><w:delInstrText xml:space="preserve"> HYPERLINK &quot;https://example.com&quot; </w:delInstrText></w:r>' +
  '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
  '<w:r><w:delText>link text</w:delText></w:r>' +
  '<w:r><w:fldChar w:fldCharType="end"/></w:r>' +
  '</w:del>' +
  `<w:ins w:id="90" ${AT}><w:r><w:t> other</w:t></w:r></w:ins>` +
  '</w:p>'

// a tracked edit inside a live field code: the w:del holds instruction text but no field of its own
const EDITED_CODE_P =
  '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
  '<w:r><w:instrText xml:space="preserve"> HYPERLINK &quot;https://a</w:instrText></w:r>' +
  `<w:del w:id="7" ${AT}><w:r><w:delInstrText>bc</w:delInstrText></w:r></w:del>` +
  '<w:r><w:instrText xml:space="preserve">.com&quot; </w:instrText></w:r>' +
  '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
  '<w:r><w:t>link text</w:t></w:r>' +
  '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'

// an *inserted* field parses editable (no passthrough) — the reporter confirms
// that path already works; the summary must not appear there
const INSERTED_FIELD_P =
  '<w:p><w:r><w:t xml:space="preserve">A </w:t></w:r>' +
  `<w:ins w:id="5" ${AT}>` +
  '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
  '<w:r><w:instrText xml:space="preserve"> HYPERLINK &quot;https://example.com&quot; </w:instrText></w:r>' +
  '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
  '<w:r><w:t>link text</w:t></w:r>' +
  '<w:r><w:fldChar w:fldCharType="end"/></w:r>' +
  '</w:ins></w:p>'

describe('passthrough block revision records', () => {
  it('the deleted-field paragraph surfaces its records as a block summary', async () => {
    const doc = await parseDocx(await buildDocx({ bodyXml: DELETED_FIELD_P }))
    expect(doc.blocks[0].type).toBe('passthrough')
    expect(doc.blocks[0].revisionRecords).toEqual([
      { kind: 'del', author: 'A', date: '2026-01-01T00:00:00Z', id: '1' },
      { kind: 'ins', author: 'A', date: '2026-01-01T00:00:00Z', id: '90' },
    ])
  })

  it('a deleted hyperlink folds: the paragraph is editable, not a passthrough', async () => {
    const doc = await parseDocx(await buildDocx({ bodyXml: DELETED_LINK_P }))
    expect(doc.blocks[0].type).toBe('paragraph')
  })

  it('a tracked edit inside a live field code keeps the passthrough', async () => {
    const doc = await parseDocx(await buildDocx({ bodyXml: EDITED_CODE_P }))
    expect(doc.blocks[0].type).toBe('passthrough')
    expect(doc.blocks[0].revisionRecords).toEqual([
      { kind: 'del', author: 'A', date: '2026-01-01T00:00:00Z', id: '7' },
    ])
  })

  it('an inserted field stays editable and carries no summary', async () => {
    const doc = await parseDocx(await buildDocx({ bodyXml: INSERTED_FIELD_P }))
    expect(doc.blocks[0].type).not.toBe('passthrough')
    expect(doc.blocks[0].revisionRecords).toBeUndefined()
  })

  it('keeps a deletion inside a simple field result on the XML revision path', async () => {
    const xml =
      '<w:p><w:fldSimple w:instr=" REF _Ref123 ">' +
      `<w:del w:id="8" ${AT}><w:r><w:delText>Old result</w:delText></w:r></w:del>` +
      '<w:r><w:t>Kept result</w:t></w:r></w:fldSimple></w:p>'
    const doc = await parseDocx(await buildDocx({ bodyXml: xml }))
    expect(doc.blocks[0].type).toBe('passthrough')
    expect(doc.blocks[0].revisionRecords).toEqual([
      { kind: 'del', author: 'A', date: '2026-01-01T00:00:00Z', id: '8' },
    ])
  })

  it('keeps a field editable when the deletion follows it', async () => {
    const xml =
      '<w:p><w:fldSimple w:instr=" REF _Ref123 ">' +
      '<w:r><w:t>Field result</w:t></w:r></w:fldSimple>' +
      `<w:del w:id="8" ${AT}><w:r><w:delText>Trailing text</w:delText></w:r></w:del></w:p>`
    const doc = await parseDocx(await buildDocx({ bodyXml: xml }))
    expect(doc.blocks[0].type).toBe('paragraph')
  })

  it('readTrackedChangeRecords maps kinds and skips revision-free fragments', () => {
    expect(
      readTrackedChangeRecords(
        `<w:p><w:pPr><w:rPr><w:del w:id="7" ${AT}/></w:rPr></w:pPr><w:r><w:t>x</w:t></w:r></w:p>`,
      ),
    ).toEqual([{ kind: 'del', author: 'A', date: '2026-01-01T00:00:00Z', id: '7' }])
    expect(readTrackedChangeRecords(`<w:p><w:r><w:t>clean</w:t></w:r></w:p>`)).toEqual([])
  })

  it('the XML-level accept removes the deleted field with its result runs', async () => {
    const { xml } = applyTrackedChangesXml(DELETED_FIELD_P, 'accept')
    expect(xml).not.toContain('<w:del ')
    expect(xml).not.toContain('delInstrText')
    expect(xml).not.toContain('link text')
    expect(xml).not.toContain('fldChar')
    expect(xml).toContain(' other')
  })

  it('the XML-level reject restores the deleted text as live runs', async () => {
    const { xml } = applyTrackedChangesXml(DELETED_FIELD_P, 'reject')
    expect(xml).not.toContain('<w:del ')
    expect(xml).not.toContain('delInstrText')
    expect(xml).toContain('link text')
    expect(xml).not.toContain('<w:ins ')
    expect(xml).not.toContain(' other')
  })
})
