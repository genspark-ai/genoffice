import { readFileSync, writeFileSync } from 'node:fs'
import { join, resolve } from 'node:path'
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { run, tempDir } from './helpers'

const REPO = resolve(__dirname, '../../..')
const DOCX = join(REPO, 'apps/docs/tests/pagination-corpus/docx/01-simple-english.docx')

async function documentXml(path: string): Promise<string> {
  const zip = await JSZip.loadAsync(readFileSync(path))
  return zip.file('word/document.xml')!.async('string')
}

/** every package part as bytes, for byte-for-byte round-trip assertions */
async function zipBuffers(path: string): Promise<Map<string, Buffer>> {
  const zip = await JSZip.loadAsync(readFileSync(path))
  const out = new Map<string, Buffer>()
  for (const [name, file] of Object.entries(zip.files)) {
    if (!file.dir) out.set(name, await file.async('nodebuffer'))
  }
  return out
}

describe('genoffice docx (docs editor under jsdom)', () => {
  it('creates a document from markdown and from a restricted-HTML fragment', async () => {
    const dir = tempDir()
    const md = join(dir, 'report.md')
    writeFileSync(
      md,
      '# Quarterly Report\n\nRevenue grew **12%**.\n\n## Items\n\n- alpha\n- beta\n\n| Name | Qty |\n| --- | --- |\n| Apple | 3 |\n',
    )
    const fromMd = join(dir, 'report.docx')
    const r = await run(['create', '--type', 'docx', '--from', md, '--out', fromMd, '--json'])
    expect(r.code).toBe(0)
    const xml = await documentXml(fromMd)
    expect(xml).toContain('Quarterly Report')
    expect(xml).toContain('<w:tbl>')
    expect(xml).toContain('<w:numPr>')

    const html = join(dir, 'brief.html')
    writeFileSync(
      html,
      '<h1>Brief</h1><p>Hello <strong>genoffice</strong>.</p><ul><li>one</li><li>two</li></ul>',
    )
    const fromHtml = join(dir, 'brief.docx')
    const h = await run(['create', '--type', 'docx', '--from', html, '--out', fromHtml, '--json'])
    expect(h.code).toBe(0)
    expect(h.json().detail).toMatchObject({ source: 'html', blocks: 4 })
    const hx = await documentXml(fromHtml)
    expect(hx).toContain('Brief')
    expect(hx).toContain('<w:pStyle w:val="Heading1"/>')
    expect(hx).toContain('<w:numPr>')
  })

  it('reads blocks and applies ops plus restricted-HTML tools to an existing document', async () => {
    const dir = tempDir()
    const copy = join(dir, 'doc.docx')
    writeFileSync(copy, readFileSync(DOCX))
    const read = await run(['docs', 'read', copy, '--json'])
    expect(read.code).toBe(0)
    const before = read.json().detail
    expect(before.blocks).toBeGreaterThan(5)
    expect(before.items[0]).toMatchObject({ index: 0, type: 'heading', level: 1 })
    const firstText = before.items[1].text as string
    expect(firstText.length).toBeGreaterThan(0)

    const ranged = await run(['docs', 'read', copy, '--range', '0-1', '--html', '--json'])
    expect(ranged.json().detail.items).toHaveLength(2)
    expect(ranged.json().detail.html).toContain('<h1')

    const ops = join(dir, 'ops.json')
    writeFileSync(
      ops,
      JSON.stringify([
        { op: 'findReplace', find: firstText.split(' ')[0], replace: 'GENOFFICE' },
        { op: 'setFont', target: { blockIndexes: [0] }, color: 'FF0000', bold: true },
        { op: 'insert_content', afterBlockIndex: 0, html: '<p>Inserted by genoffice.</p>' },
        {
          op: 'replace_blocks',
          startBlockIndex: 2,
          endBlockIndex: 2,
          html: '<h2>Replaced heading</h2>',
        },
      ]),
    )
    const dry = await run(['docs', 'apply', copy, '--ops', ops, '--dry-run', '--json'])
    expect(dry.code).toBe(0)
    expect(dry.json().detail.plan.length).toBeGreaterThan(0)
    expect(readFileSync(copy).equals(readFileSync(DOCX))).toBe(true)

    const applied = await run(['docs', 'apply', copy, '--ops', ops, '--json'])
    expect(applied.code).toBe(0)
    expect(applied.json().detail.blocks).toBe(before.blocks + 1)
    const xml = await documentXml(copy)
    expect(xml).toContain('Inserted by genoffice.')
    expect(xml).toContain('Replaced heading')
    expect(xml).toContain('GENOFFICE')
    expect(xml).toContain('<w:color w:val="FF0000"/>')

    const after = await run(['docs', 'read', copy, '--range', '1', '--json'])
    expect(after.json().detail.items[0].text).toBe('Inserted by genoffice.')
  })

  it('restructures a table: rows, columns, merges, cell format and style land in the docx', async () => {
    const dir = tempDir()
    const md = join(dir, 'grid.md')
    writeFileSync(
      md,
      '# Grid\n\n| Item | Qty | Price |\n| --- | --- | --- |\n| Apple | 3 | 1.5 |\n| Pear | 2 | 2.0 |\n',
    )
    const docx = join(dir, 'grid.docx')
    expect((await run(['create', '--type', 'docx', '--from', md, '--out', docx])).code).toBe(0)
    const read = await run(['docs', 'read', docx, '--json'])
    const tableBlock = read.json().detail.items.find((b: { type: string }) => b.type === 'table')
    expect(tableBlock).toMatchObject({ index: 1, table: { rows: 3, cols: 3 } })
    expect(tableBlock.table.merged).toBeUndefined()
    const styles = read.json().detail.tableStyles as Array<{ id: string; name: string }>
    expect(Array.isArray(styles)).toBe(true)

    const target = { nodeType: 'table' }
    const ops = join(dir, 'ops.json')
    writeFileSync(
      ops,
      JSON.stringify([
        { op: 'insertTableRow', target, row: 2 },
        { op: 'insertTableColumn', target, col: 2, position: 'before' },
        { op: 'mergeTableCells', target, range: { row: 3, col: 0, colEnd: 1 } },
        {
          op: 'setTableCellFormat',
          target,
          range: { row: 0, col: 0, colEnd: 3 },
          fill: '#1F4E79',
          vAlign: 'center',
          borders: { bottom: { style: 'double', width: 1.5, color: '#FF0000' } },
        },
        { op: 'setTableCellFormat', target, range: { row: 0, col: 3 }, width: '1in' },
        { op: 'deleteTableRow', target, row: 1 },
        ...(styles.length
          ? [{ op: 'setTableStyle', target, styleId: styles[0].id, look: { bandedRows: false } }]
          : []),
      ]),
    )
    const applied = await run(['docs', 'apply', docx, '--ops', ops, '--json'])
    expect(applied.code, applied.stdout).toBe(0)

    const after = await run(['docs', 'read', docx, '--json'])
    const t = after.json().detail.items.find((b: { type: string }) => b.type === 'table').table
    expect(t).toMatchObject({
      rows: 3,
      cols: 4,
      merged: [{ row: 2, col: 0, rowSpan: 1, colSpan: 2 }],
    })
    const xml = await documentXml(docx)
    const tbl = /<w:tbl>[\s\S]*<\/w:tbl>/.exec(xml)![0]
    expect(tbl.match(/<w:tr[ >]/g)).toHaveLength(3)
    expect(tbl.match(/<w:gridCol /g)).toHaveLength(4)
    expect(tbl).toContain('<w:gridSpan w:val="2"/>')
    expect(tbl).not.toContain('<w:vMerge')
    expect(tbl).toContain('<w:shd w:val="clear" w:color="auto" w:fill="1F4E79"/>')
    expect(tbl).toContain('<w:vAlign w:val="center"/>')
    expect(tbl).toContain('<w:bottom w:val="double" w:sz="12" w:space="0" w:color="FF0000"/>')
    expect(tbl).toContain('<w:gridCol w:w="1440"/>')
    if (styles.length) {
      expect(tbl).toContain(`<w:tblStyle w:val="${styles[0].id}"/>`)
      expect(tbl).toMatch(/<w:tblLook [^>]*w:noHBand="1"/)
    }

    const cut = join(dir, 'cut.json')
    writeFileSync(
      cut,
      JSON.stringify([
        { op: 'mergeTableCells', target, range: { row: 1, col: 1, rowEnd: 2, colEnd: 1 } },
      ]),
    )
    const refused = await run(['docs', 'apply', docx, '--ops', cut, '--json'])
    expect(refused.code).toBe(1)
    expect(refused.json().message).toContain('crosses the range')
    expect(await documentXml(docx)).toBe(xml)
  })

  it('read --full returns whole block text instead of the 200-character preview', async () => {
    const dir = tempDir()
    const long = 'lorem '.repeat(80).trim()
    writeFileSync(join(dir, 'long.md'), `# Title\n\n${long}\n`)
    const out = join(dir, 'long.docx')
    expect(
      (await run(['create', '--type', 'docx', '--from', join(dir, 'long.md'), '--out', out])).code,
    ).toBe(0)
    const preview = (await run(['docs', 'read', out, '--json'])).json().detail.items[1]
    expect(preview.text).toBe(`${long.slice(0, 200)}…(+${long.length - 200} chars)`)
    expect(preview.truncated).toBe(true)
    const short = (await run(['docs', 'read', out, '--max-chars', '50', '--json'])).json().detail
      .items[1]
    expect(short.text.startsWith(long.slice(0, 50))).toBe(true)
    expect(short.text.endsWith(`(+${long.length - 50} chars)`)).toBe(true)
    const full = (await run(['docs', 'read', out, '--full', '--json'])).json().detail.items[1]
    expect(full.text).toBe(long)
    expect(full.truncated).toBeUndefined()
    expect((await run(['docs', 'read', out, '--max-chars', '0', '--json'])).code).toBe(1)
  })

  it('read rejects an unbounded --max-chars instead of defeating the preview cap', async () => {
    const dir = tempDir()
    writeFileSync(join(dir, 'tiny.md'), '# Title\n\nbody\n')
    const out = join(dir, 'tiny.docx')
    expect(
      (await run(['create', '--type', 'docx', '--from', join(dir, 'tiny.md'), '--out', out])).code,
    ).toBe(0)
    const over = await run(['docs', 'read', out, '--max-chars', '1000001', '--json'])
    expect(over.code).toBe(1)
    expect(over.json().message).toContain('--full')
  })

  it('inserts fields, bookmarks and notes, lists them and deletes a note', async () => {
    const dir = tempDir()
    const copy = join(dir, 'doc.docx')
    writeFileSync(copy, readFileSync(DOCX))
    const items = (await run(['docs', 'read', copy, '--full', '--json'])).json().detail
      .items as Array<{
      index: number
      type: string
      text: string
    }>
    const paras = items.filter((b) => b.type === 'paragraph' && b.text.length > 20).slice(0, 3)
    expect(paras).toHaveLength(3)
    const [a, b, c] = paras as [(typeof paras)[0], (typeof paras)[0], (typeof paras)[0]]
    const ops = join(dir, 'ops.json')
    writeFileSync(
      ops,
      JSON.stringify([
        { op: 'insertBookmark', target: { blockIndexes: [a.index] }, name: 'Opening' },
        {
          op: 'insertField',
          target: { blockIndexes: [b.index] },
          type: 'SEQ',
          args: 'Figure \\* ARABIC',
          position: 'start',
        },
        {
          op: 'insertField',
          target: { blockIndexes: [c.index] },
          type: 'REF',
          args: 'Opening \\h',
        },
        {
          op: 'insertField',
          target: { blockIndexes: [c.index] },
          type: 'DATE',
          args: '\\@ "yyyy"',
        },
        { op: 'insert_footnote', blockIndex: a.index, text: 'Source: annual report.' },
        {
          op: 'insert_endnote',
          blockIndex: b.index,
          afterText: b.text.slice(0, 8),
          text: 'See appendix.',
        },
        { op: 'updateFields' },
      ]),
    )
    const applied = await run(['docs', 'apply', copy, '--ops', ops, '--json'])
    expect(applied.code, applied.stdout).toBe(0)
    if (process.env.W5_KEEP)
      writeFileSync(join(process.env.W5_KEEP, 'fields.docx'), readFileSync(copy))

    const read = (await run(['docs', 'read', copy, '--fields', '--notes', '--json'])).json().detail
    const fields = read.fields as Array<Record<string, unknown>>
    expect(fields).toEqual(
      expect.arrayContaining([
        expect.objectContaining({ blockIndex: c.index, type: 'REF', result: a.text }),
        expect.objectContaining({
          blockIndex: c.index,
          type: 'DATE',
          result: String(new Date().getFullYear()),
          dirty: false,
        }),
      ]),
    )
    // the SEQ paragraph re-opens protected: the field is read from its XML
    expect(fields).toEqual(
      expect.arrayContaining([
        expect.objectContaining({
          blockIndex: b.index,
          type: 'SEQ',
          result: '1',
          dirty: false,
          protected: true,
        }),
      ]),
    )
    // a field result split by character formatting is still one field
    const bold = join(dir, 'bold.json')
    writeFileSync(
      bold,
      JSON.stringify([
        { op: 'setMatchedFont', text: '202', target: { blockIndexes: [c.index] }, bold: true },
      ]),
    )
    expect((await run(['docs', 'apply', copy, '--ops', bold, '--json'])).code).toBe(0)
    const dates = (
      (await run(['docs', 'read', copy, '--fields', '--json'])).json().detail.fields as Array<
        Record<string, unknown>
      >
    ).filter((f) => f.type === 'DATE')
    expect(dates).toEqual([
      expect.objectContaining({ blockIndex: c.index, result: String(new Date().getFullYear()) }),
    ])

    const notes = read.notes as Array<Record<string, unknown>>
    expect(notes).toEqual([
      {
        kind: 'footnote',
        id: expect.any(String),
        num: 1,
        blockIndex: a.index,
        text: 'Source: annual report.',
      },
      {
        kind: 'endnote',
        id: expect.any(String),
        num: 1,
        blockIndex: b.index,
        text: 'See appendix.',
      },
    ])

    const zip = await JSZip.loadAsync(readFileSync(copy))
    const footnotes = await zip.file('word/footnotes.xml')!.async('string')
    expect(footnotes).toContain('w:type="separator"')
    expect(footnotes).toContain('Source: annual report.')
    expect(await zip.file('word/endnotes.xml')!.async('string')).toContain('See appendix.')
    expect(await zip.file('[Content_Types].xml')!.async('string')).toContain('footnotes+xml')
    const rels = await zip.file('word/_rels/document.xml.rels')!.async('string')
    expect(rels).toContain('relationships/footnotes')
    expect(rels).toContain('relationships/endnotes')
    const xml = await zip.file('word/document.xml')!.async('string')
    expect(xml).toContain(`<w:footnoteReference w:id="${notes[0]!.id}"/>`)
    expect(xml).toContain('w:name="Opening"')
    // the caption number is saved as the field's result: Word has nothing to update
    expect(xml).toMatch(/ SEQ Figure \\\* ARABIC <\/w:instrText>[\s\S]{0,120}<w:t[^>]*>1<\/w:t>/)
    expect(xml).not.toContain('w:dirty')

    // edit_note patches the note text in place: same id, same reference mark
    const edit = join(dir, 'edit.json')
    if (notes[0]!.id === notes[1]!.id) {
      writeFileSync(
        edit,
        JSON.stringify([
          { op: 'edit_note', id: notes[0]!.id, find: 'annual', replace: 'quarterly' },
        ]),
      )
      const ambiguous = await run(['docs', 'apply', copy, '--ops', edit, '--json'])
      expect(ambiguous.code).toBe(1)
      expect(ambiguous.json().message).toContain('pass kind')
    }
    writeFileSync(
      edit,
      JSON.stringify([
        {
          op: 'edit_note',
          kind: 'footnote',
          id: notes[0]!.id,
          find: 'annual',
          replace: 'quarterly',
        },
      ]),
    )
    const edited = await run(['docs', 'apply', copy, '--ops', edit, '--json'])
    expect(edited.code).toBe(0)
    expect(edited.json().detail.results[0].output).toContain('1 occurrence')
    const afterEdit = (await run(['docs', 'read', copy, '--notes', '--json'])).json().detail.notes
    expect(afterEdit[0]).toMatchObject({
      kind: 'footnote',
      id: notes[0]!.id,
      text: 'Source: quarterly report.',
    })
    const editedZip = await JSZip.loadAsync(readFileSync(copy))
    const editedFootnotes = await editedZip.file('word/footnotes.xml')!.async('string')
    expect(editedFootnotes).toContain('Source: quarterly report.')
    expect(editedFootnotes).not.toContain('annual report')
    expect(await documentXml(copy)).toContain(`<w:footnoteReference w:id="${notes[0]!.id}"/>`)
    writeFileSync(
      edit,
      JSON.stringify([
        { op: 'edit_note', kind: 'footnote', id: notes[0]!.id, find: 'annual', replace: 'x' },
      ]),
    )
    const noMatch = await run(['docs', 'apply', copy, '--ops', edit, '--json'])
    expect(noMatch.code).toBe(1)
    expect(noMatch.json().message).toContain('does not contain')

    // the endnote mark sits in the (now protected) SEQ paragraph: refused, nothing changes
    const locked = join(dir, 'locked.json')
    writeFileSync(
      locked,
      JSON.stringify([{ op: 'delete_note', kind: 'endnote', id: notes[1]!.id }]),
    )
    const refused = await run(['docs', 'apply', copy, '--ops', locked, '--json'])
    expect(refused.code).toBe(1)
    expect(refused.json().message).toContain(`protected block ${b.index}`)
    expect(
      (await run(['docs', 'read', copy, '--notes', '--json'])).json().detail.notes,
    ).toHaveLength(2)

    const del = join(dir, 'del.json')
    writeFileSync(del, JSON.stringify([{ op: 'delete_note', kind: 'footnote', id: notes[0]!.id }]))
    expect((await run(['docs', 'apply', copy, '--ops', del, '--json'])).code).toBe(0)
    const after = (await run(['docs', 'read', copy, '--notes', '--json'])).json().detail.notes
    expect(after).toHaveLength(1)
    expect(after[0].kind).toBe('endnote')
    expect(await documentXml(copy)).not.toContain('<w:footnoteReference')

    const check = await run(['docs', 'check', copy, '--json'])
    expect(check.code).toBe(0)
    const levels = (check.json().detail.issues as Array<{ level: string }>).map((i) => i.level)
    expect(levels).not.toContain('error')
  })

  it('rejects bad ops with a usage error and leaves the file untouched', async () => {
    const dir = tempDir()
    const copy = join(dir, 'doc.docx')
    writeFileSync(copy, readFileSync(DOCX))
    const bad = join(dir, 'bad.json')
    writeFileSync(bad, JSON.stringify([{ op: 'frobnicate', target: { blockIndexes: [0] } }]))
    const r = await run(['docs', 'apply', copy, '--ops', bad, '--json'])
    expect(r.code).toBe(1)
    expect(r.json().detail.failures[0]).toMatchObject({ index: 0, op: 'frobnicate' })
    expect(readFileSync(copy).equals(readFileSync(DOCX))).toBe(true)
    expect((await run(['docs', 'nope', copy])).code).toBe(1)
  })

  it('converts markdown to docx and html, and prints the docs guide', async () => {
    const dir = tempDir()
    const md = join(dir, 'notes.md')
    writeFileSync(md, '# Notes\n\nSome *text*.\n')
    const d = await run(['convert', md, '--to', 'docx', '--json'])
    expect(d.code).toBe(0)
    expect(await documentXml(join(dir, 'notes.docx'))).toContain('Notes')
    const h = await run(['convert', md, '--to', 'html', '--json'])
    expect(h.code).toBe(0)
    const html = readFileSync(join(dir, 'notes.html'), 'utf-8')
    expect(html).toContain('<h1')
    expect(html).toContain('<em>text</em>')

    const guide = await run(['guide', 'docs'])
    expect(guide.code).toBe(0)
    expect(guide.stdout).toContain('findReplace')
    expect(guide.stdout).toContain('Only these tags are allowed')
  })

  it('handles mixed batches, appends by default, and dry-runs with real index shifts', async () => {
    const dir = tempDir()
    const copy = join(dir, 'doc.docx')
    writeFileSync(copy, readFileSync(DOCX))
    const count = (await run(['docs', 'read', copy, '--json'])).json().detail.blocks as number
    const ops = join(dir, 'mixed.json')
    writeFileSync(
      ops,
      JSON.stringify([
        { op: 'insert_content', afterBlockIndex: 0, html: '<p>First insert.</p>' },
        { op: 'setFont', target: { blockIndexes: [1] }, bold: true },
        { op: 'insert_content', html: '<p>Appended.</p>' },
        {
          op: 'replace_blocks',
          startBlockIndex: count + 1,
          endBlockIndex: count + 1,
          html: '<p>Tail.</p>',
        },
      ]),
    )
    const dry = await run(['docs', 'apply', copy, '--ops', ops, '--dry-run', '--json'])
    expect(dry.code).toBe(0)
    expect(dry.json().detail.plan).toHaveLength(4)
    expect(readFileSync(copy).equals(readFileSync(DOCX))).toBe(true)

    const applied = await run(['docs', 'apply', copy, '--ops', ops, '--json'])
    expect(applied.code).toBe(0)
    const after = (await run(['docs', 'read', copy, '--json'])).json().detail
    expect(after.blocks).toBe(count + 2)
    expect(after.items[1].text).toBe('First insert.')
    expect(after.items[count + 1].text).toBe('Tail.')

    // the dry run must catch a range that only becomes invalid after an earlier insert shifts nothing
    const badLater = join(dir, 'bad-later.json')
    writeFileSync(
      badLater,
      JSON.stringify([
        { op: 'replace_blocks', startBlockIndex: 9999, endBlockIndex: 9999, html: '<p>x</p>' },
      ]),
    )
    const r = await run(['docs', 'apply', copy, '--ops', badLater, '--dry-run', '--json'])
    expect(r.code).toBe(1)
    expect(r.json().detail.failures[0].op).toBe('replace_blocks')
  })
})

describe('genoffice convert docx → md', () => {
  it('round-trips headings, marks, lists and tables through the two editors', async () => {
    const dir = tempDir()
    const md = join(dir, 'in.md')
    writeFileSync(
      md,
      '# Title\n\nSome **bold** and *italic* text with a [link](https://example.com).\n\n- alpha\n- beta\n\n1. one\n2. two\n\n| h1 | h2 |\n| --- | --- |\n| a | b |\n',
    )
    const docx = join(dir, 'in.docx')
    expect((await run(['create', '--type', 'docx', '--from', md, '--out', docx])).code).toBe(0)
    const r = await run(['convert', docx, '--to', 'md', '--out', join(dir, 'out.md'), '--json'])
    expect(r.code).toBe(0)
    const out = readFileSync(join(dir, 'out.md'), 'utf-8')
    expect(out).toContain('# Title')
    expect(out).toContain('**bold**')
    expect(out).toContain('*italic*')
    expect(out).toContain('[link](https://example.com)')
    expect(out).toMatch(/^- alpha$/m)
    expect(out).toMatch(/^1\. one$/m)
    expect(out).toMatch(/\| h1\s+\| h2\s+\|/)
    expect(out).toMatch(/\| a\s+\| b\s+\|/)
    expect(out.endsWith('|\n')).toBe(true)
  })

  it('turns Word equations into markdown math instead of protocol placeholders', async () => {
    const dir = tempDir()
    const html = join(dir, 'in.html')
    writeFileSync(
      html,
      '<h1>Physics</h1><p>From <formula>E = mc^2</formula> we get energy.</p><formula>\\frac{a}{b} = c</formula><p>Quote <formula>\\text{"q"}</formula> end.</p><p>Done.</p>',
    )
    const docx = join(dir, 'in.docx')
    expect((await run(['create', '--type', 'docx', '--from', html, '--out', docx])).code).toBe(0)
    const r = await run(['convert', docx, '--to', 'md', '--out', join(dir, 'out.md'), '--json'])
    expect(r.code).toBe(0)
    const out = readFileSync(join(dir, 'out.md'), 'utf-8')
    // Word's equation round trip normalizes the LaTeX (mc^2 → m{c}^{2})
    expect(out).toMatch(/\$E = m\{?c\}?\^\{?2\}?\$ we get energy/)
    expect(out).toMatch(/\$\$\s*\\frac\{a\}\{b\}\s*= c\s*\$\$/)
    expect(out).toMatch(/\$\\text\{("|&quot;|“)q("|&quot;|”)\}\$ end/)
    expect(out).not.toContain('Protected')
    expect(r.json().detail).toMatchObject({ skipped: { images: 0, fields: 0 } })
  })

  it('writes footnotes as footnotes and reports the pictures it cannot carry', async () => {
    const dir = tempDir()
    const png = Buffer.from(
      'iVBORw0KGgoAAAANSUhEUgAAAAIAAAADCAIAAADZSiLoAAAAEElEQVR4nGNgYGBgYPj//z8ABf4C/tP4tTUAAAAASUVORK5CYII=',
      'base64',
    )
    writeFileSync(join(dir, 'pic.png'), png)
    const html = join(dir, 'in.html')
    writeFileSync(html, '<p>Rent rose in May.</p><table><tr><td>Total</td><td>9</td></tr></table>')
    const docx = join(dir, 'in.docx')
    expect((await run(['create', '--type', 'docx', '--from', html, '--out', docx])).code).toBe(0)
    const ops = join(dir, 'ops.json')
    writeFileSync(
      ops,
      JSON.stringify([
        { op: 'insert_footnote', blockIndex: 0, afterText: 'rose', text: 'See [Smith], p. 3' },
        { op: 'insert_endnote', blockIndex: 0, text: 'Census' },
        { op: 'insert_picture', url: join(dir, 'pic.png'), afterBlockIndex: 0 },
      ]),
    )
    const applied = await run(['docs', 'apply', docx, '--ops', ops, '--json'])
    expect(applied.stderr + applied.stdout).toContain('Inserted footnote')
    const out = join(dir, 'out.md')
    const r = await run(['convert', docx, '--to', 'md', '--out', out, '--json'])
    expect(r.code).toBe(0)
    const md = readFileSync(out, 'utf-8')
    expect(md).toContain('Rent rose[^1] in May.[^2]')
    expect(md).toMatch(/^\[\^1\]: See \\?\[Smith\\?\], p\. 3$/m)
    expect(md).toMatch(/^\[\^2\]: Census$/m)
    expect(md).not.toContain('doc:')
    expect(r.json().detail.skipped.images).toBe(1)
  })
})

describe('docs guard rails', () => {
  it('rejects a block index that matches nothing instead of saving a no-op', async () => {
    const dir = tempDir()
    const md = join(dir, 'a.md')
    writeFileSync(md, '# Title\n\nBody.\n')
    const docx = join(dir, 'a.docx')
    expect((await run(['create', '--type', 'docx', '--from', md, '--out', docx])).code).toBe(0)
    const before = readFileSync(docx)
    const ops = join(dir, 'ops.json')
    writeFileSync(
      ops,
      JSON.stringify([
        { op: 'findReplace', find: 'Body', replace: 'Text' },
        { op: 'deleteBlocks', target: { blockIndexes: [999] } },
      ]),
    )
    const r = await run(['docs', 'apply', docx, '--ops', ops, '--json'])
    expect(r.code).toBe(1)
    expect(r.json().message).toMatch(/op 1 \(deleteBlocks\) rejected/)
    expect(readFileSync(docx).equals(before)).toBe(true)
  })

  it('embeds local images referenced from the markdown', async () => {
    const dir = tempDir()
    const png = Buffer.from(
      'iVBORw0KGgoAAAANSUhEUgAAAAIAAAADCAIAAADZSiLoAAAAEElEQVR4nGNgYGBgYPj//z8ABf4C/tP4tTUAAAAASUVORK5CYII=',
      'base64',
    )
    writeFileSync(join(dir, 'pic.png'), png)
    writeFileSync(join(dir, '100%.png'), png)
    const md = join(dir, 'a.md')
    writeFileSync(md, '# Title\n\n![logo](pic.png)\n\n![pct](100%.png)\n\nText.\n')
    const docx = join(dir, 'a.docx')
    expect((await run(['create', '--type', 'docx', '--from', md, '--out', docx])).code).toBe(0)
    const zip = await JSZip.loadAsync(readFileSync(docx))
    // the embedded image as a file entry (the save writes no folder entries,
    // so the old media/ dir entry that made this count 2 is gone)
    expect(
      Object.keys(zip.files).filter((n) => n.startsWith('word/media/') && !zip.files[n]!.dir),
    ).toHaveLength(1)
    expect(zip.files['word/media/aidocs1.png']).toBeTruthy()
  })
})

const HELPERS = join(REPO, 'packages/docx-engine/tests/helpers/build-docx')

const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
const W_NS =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"'
const COMMENTS_XML =
  XML_DECL +
  `<w:comments ${W_NS}>` +
  '<w:comment w:id="1" w:author="Alice" w:initials="A" w:date="2026-07-01T10:00:00Z">' +
  '<w:p w14:paraId="0A0A0A01"><w:r><w:t>Please shorten this</w:t></w:r></w:p></w:comment>' +
  '<w:comment w:id="2" w:author="Bob"><w:p w14:paraId="0A0A0A02"><w:r><w:t>Resolved already</w:t></w:r></w:p></w:comment>' +
  '</w:comments>'
const COMMENTED_P =
  '<w:p><w:r><w:t xml:space="preserve">before </w:t></w:r>' +
  '<w:commentRangeStart w:id="1"/><w:r><w:t>marked words</w:t></w:r><w:commentRangeEnd w:id="1"/>' +
  '<w:r><w:commentReference w:id="1"/></w:r><w:r><w:t xml:space="preserve"> after</w:t></w:r></w:p>'
const SECOND_P =
  '<w:p><w:commentRangeStart w:id="2"/><w:r><w:t>second thread</w:t></w:r><w:commentRangeEnd w:id="2"/>' +
  '<w:r><w:commentReference w:id="2"/></w:r></w:p>'
const TRACKED_P =
  '<w:p><w:r><w:t xml:space="preserve">kept </w:t></w:r>' +
  '<w:ins w:id="7" w:author="Carol" w:date="2026-07-02T09:00:00Z"><w:r><w:t>added words</w:t></w:r></w:ins>' +
  '<w:del w:id="8" w:author="Carol" w:date="2026-07-02T09:01:00Z"><w:r><w:delText>gone words</w:delText></w:r></w:del></w:p>'

async function reviewFixture(dir: string): Promise<string> {
  const { buildDocx } = await import(HELPERS)
  const path = join(dir, 'review.docx')
  writeFileSync(
    path,
    await buildDocx({
      bodyXml: COMMENTED_P + SECOND_P + TRACKED_P,
      extraParts: [
        {
          path: 'word/comments.xml',
          xml: COMMENTS_XML,
          contentType:
            'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml',
        },
      ],
    }),
  )
  return path
}

async function zipOf(path: string): Promise<JSZip> {
  return JSZip.loadAsync(readFileSync(path))
}

describe('genoffice docs: comments, revisions, header/footer, images, charts', () => {
  it('reads comment threads and tracked changes with block indexes', async () => {
    const dir = tempDir()
    const path = await reviewFixture(dir)
    const r = await run(['docs', 'read', path, '--comments', '--revisions', '--json'])
    expect(r.code).toBe(0)
    const d = r.json().detail
    expect(d.comments).toEqual([
      expect.objectContaining({
        id: '1',
        author: 'Alice',
        text: 'Please shorten this',
        blockIndex: 0,
        anchorText: 'marked words',
      }),
      expect.objectContaining({ id: '2', author: 'Bob', blockIndex: 1 }),
    ])
    expect(d.revisions).toEqual([
      {
        id: 'r1',
        type: 'insertion',
        blockIndex: 2,
        kind: 'ins',
        author: 'Carol',
        date: expect.any(String),
        text: 'added words',
      },
      {
        id: 'r2',
        type: 'deletion',
        blockIndex: 2,
        kind: 'del',
        author: 'Carol',
        date: expect.any(String),
        text: 'gone words',
      },
    ])
  })

  it('accepts and rejects tracked changes by selector, and records --track edits', async () => {
    const dir = tempDir()
    const path = await reviewFixture(dir)
    const opsFile = join(dir, 'ops.json')

    // --author alone is not a request to track: the edit lands as plain text
    writeFileSync(
      opsFile,
      JSON.stringify([{ op: 'insert_content', html: '<p>Plain addition.</p>' }]),
    )
    const untracked = await run([
      'docs',
      'apply',
      path,
      '--ops',
      opsFile,
      '--author',
      'Robot',
      '--json',
    ])
    expect(untracked.code).toBe(0)
    expect(await documentXml(path)).not.toMatch(/w:author="Robot"/)

    // --track: the CLI's own edit becomes a pending insertion by the given author
    writeFileSync(
      opsFile,
      JSON.stringify([{ op: 'insert_content', html: '<p>Tracked addition.</p>' }]),
    )
    const tracked = await run([
      'docs',
      'apply',
      path,
      '--ops',
      opsFile,
      '--track',
      '--author',
      'Robot',
      '--json',
    ])
    expect(tracked.code).toBe(0)
    const listed = await run(['docs', 'read', path, '--revisions', '--json'])
    const revisions = listed.json().detail.revisions as Array<Record<string, unknown>>
    expect(revisions.map((r) => [r.id, r.type, r.author])).toEqual([
      ['r1', 'insertion', 'Carol'],
      ['r2', 'deletion', 'Carol'],
      ['r3', 'insertion', 'Robot'],
    ])
    expect(await documentXml(path)).toMatch(/<w:ins [^>]*w:author="Robot"/)

    // a selector that matches nothing fails the batch and names what is pending
    writeFileSync(opsFile, JSON.stringify([{ op: 'accept_changes', author: 'Nobody' }]))
    const miss = await run(['docs', 'apply', path, '--ops', opsFile, '--json'])
    expect(miss.code).toBe(1)
    expect(miss.json().message).toContain('authors Carol (2), Robot (1)')
    writeFileSync(opsFile, JSON.stringify([{ op: 'reject_changes' }]))
    const bare = await run(['docs', 'apply', path, '--ops', opsFile, '--json'])
    expect(bare.code).toBe(1)
    expect(bare.json().message).toContain('give a selector')

    // reject Robot's insertion, accept Carol's changes by id
    writeFileSync(
      opsFile,
      JSON.stringify([
        { op: 'reject_changes', author: 'Robot' },
        { op: 'accept_changes', ids: ['r1', 'r2'] },
      ]),
    )
    const applied = await run(['docs', 'apply', path, '--ops', opsFile, '--json'])
    expect(applied.code).toBe(0)
    expect(applied.json().detail.results[0].output).toContain('Rejected 1 tracked change(s) (r3)')
    expect(applied.json().detail.results[1].output).toContain('No tracked changes remain')
    const xml = await documentXml(path)
    expect(xml).not.toMatch(/<w:ins\b|<w:del\b|<w:delText/)
    expect(xml).toContain('added words')
    expect(xml).not.toContain('gone words')
    expect(xml).not.toContain('Tracked addition')
    const after = await run(['docs', 'read', path, '--revisions', '--json'])
    expect(after.json().detail.revisions).toEqual([])
  })

  it('accept_changes all: moves keep untouched text, paragraph marks merge, headers and footers are included (genoffice#2086)', async () => {
    const { buildDocx } = await import(HELPERS)
    const dir = tempDir()
    const path = join(dir, 'tracked.docx')
    const AT = 'w:author="X" w:date="2026-01-01T00:00:00Z"'
    const R = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`
    const DR = (t: string) => `<w:r><w:delText xml:space="preserve">${t}</w:delText></w:r>`
    const hfPart = (tag: string, inner: string) =>
      `${XML_DECL}<w:${tag} ${W_NS}><w:p>${inner}</w:p></w:${tag}>`
    writeFileSync(
      path,
      await buildDocx({
        bodyXml:
          `<w:p>${R('P0 intro')}</w:p>` +
          `<w:p>${R('P1 alpha ')}<w:moveFromRangeStart w:id="1" ${AT} w:name="m"/><w:moveFrom w:id="2" ${AT}>${DR('MOVED ')}</w:moveFrom><w:moveFromRangeEnd w:id="1"/>${R('beta')}</w:p>` +
          `<w:p>${R('P2 gamma ')}<w:moveToRangeStart w:id="3" ${AT} w:name="m"/><w:moveTo w:id="4" ${AT}>${R('MOVED ')}</w:moveTo><w:moveToRangeEnd w:id="3"/>${R('delta')}</w:p>` +
          `<w:p><w:pPr><w:rPr><w:del w:id="5" ${AT}/></w:rPr></w:pPr>${R('P3 joins ')}</w:p>` +
          `<w:p><w:pPr><w:rPr><w:ins w:id="6" ${AT}/></w:rPr></w:pPr>${R('P4 tail')}</w:p>`,
        extraParts: [
          {
            path: 'word/header1.xml',
            xml: hfPart(
              'hdr',
              `${R('H ')}<w:ins w:id="7" ${AT}>${R('new')}</w:ins><w:del w:id="8" ${AT}>${DR(' old')}</w:del>`,
            ),
            contentType:
              'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml',
          },
          {
            path: 'word/footer1.xml',
            xml: hfPart(
              'ftr',
              `${R('F ')}<w:del w:id="9" ${AT}>${DR('dropped ')}</w:del>${R('end')}`,
            ),
            contentType:
              'application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml',
          },
        ],
        extraRels:
          '<Relationship Id="rId60" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>' +
          '<Relationship Id="rId61" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>',
        sectPrExtra:
          '<w:headerReference w:type="default" r:id="rId60"/><w:footerReference w:type="default" r:id="rId61"/>',
      }),
    )
    const listed = await run(['docs', 'read', path, '--revisions', '--json'])
    const detail = listed.json().detail
    expect(detail.revisions.map((r: Record<string, unknown>) => [r.id, r.type, r.text])).toEqual([
      ['r1', 'move', 'MOVED'],
      ['r2', 'move', 'MOVED'],
      ['r3', 'deletion', 'P3 joins'],
      ['r4', 'insertion', 'P4 tail'],
    ])
    expect(detail.revisionsElsewhere.count).toBe(3)

    // ids address the body only; the message says what is left elsewhere
    const opsFile = join(dir, 'ops.json')
    writeFileSync(opsFile, JSON.stringify([{ op: 'accept_changes', ids: ['r1'] }]))
    const partial = await run([
      'docs',
      'apply',
      path,
      '--ops',
      opsFile,
      '--out',
      join(dir, 'partial.docx'),
      '--json',
    ])
    expect(partial.code).toBe(0)
    expect(partial.json().detail.results[0].output).toMatch(
      /Accepted 1 tracked change\(s\) \(r1\)\. Still 2 pending.*and 3 in headers, footers and notes \(ids address the body/,
    )

    writeFileSync(opsFile, JSON.stringify([{ op: 'accept_changes', all: true }]))
    const applied = await run(['docs', 'apply', path, '--ops', opsFile, '--json'])
    expect(applied.code).toBe(0)
    expect(applied.json().detail.results[0].output).toBe(
      'Accepted 4 tracked change(s) (r1, r2, r3, r4) and 3 in headers, footers and notes. No tracked changes remain.',
    )
    const zip = await JSZip.loadAsync(readFileSync(path))
    const body = await zip.file('word/document.xml')!.async('string')
    const texts = [...body.matchAll(/<w:p>[\s\S]*?<\/w:p>/g)].map((m) =>
      [...m[0].matchAll(/<w:t[^>]*>([^<]*)</g)].map((t) => t[1]).join(''),
    )
    expect(texts).toEqual(['P0 intro', 'P1 alpha beta', 'P2 gamma MOVED delta', 'P3 joins P4 tail'])
    const header = await zip.file('word/header1.xml')!.async('string')
    const footer = await zip.file('word/footer1.xml')!.async('string')
    for (const xml of [body, header, footer])
      expect(xml).not.toMatch(/<w:(?:ins|del|moveFrom|moveTo|delText)\b/)
    expect(header).toContain('new')
    expect(header).not.toContain('old')
    expect(footer).not.toContain('dropped')
    const after = await run(['docs', 'read', path, '--revisions', '--json'])
    expect(after.json().detail.revisions).toEqual([])
    expect(after.json().detail.revisionsElsewhere).toBeUndefined()
  })

  it('replies to and resolves comment threads, saving comments.xml', async () => {
    const dir = tempDir()
    const path = await reviewFixture(dir)
    const ops = join(dir, 'ops.json')
    writeFileSync(
      ops,
      JSON.stringify([
        { op: 'reply_comment', parentId: '1', text: 'Shortened as requested.' },
        { op: 'resolve_comment', id: '1' },
        { op: 'read_comments' },
      ]),
    )
    const r = await run(['docs', 'apply', path, '--ops', ops, '--json'])
    expect(r.code).toBe(0)
    expect(r.json().detail.results[2].output).toContain('[resolved]')
    const zip = await zipOf(path)
    const comments = await zip.file('word/comments.xml')!.async('string')
    expect(comments).toContain('Shortened as requested.')
    expect(comments).toContain('w:author="AI Assistant"')
    const read = await run(['docs', 'read', path, '--comments', '--json'])
    const list = read.json().detail.comments
    expect(list.find((c: { id: string }) => c.id === '3')).toMatchObject({
      parentId: '1',
      text: 'Shortened as requested.',
      blockIndex: 0,
    })
    expect(list.find((c: { id: string }) => c.id === '1').done).toBe(true)

    const bad = join(dir, 'bad.json')
    writeFileSync(bad, JSON.stringify([{ op: 'reply_comment', parentId: '9', text: 'x' }]))
    const rejected = await run(['docs', 'apply', path, '--ops', bad, '--json'])
    expect(rejected.code).toBe(1)
    expect(rejected.json().message).toContain('no comment with id 9')
  })

  it('adds a comment on an exact text span and deletes threads, writing valid comment parts', async () => {
    const dir = tempDir()
    const path = await reviewFixture(dir)
    const ops = join(dir, 'ops.json')
    writeFileSync(
      ops,
      JSON.stringify([
        {
          op: 'add_comment',
          blockIndex: 2,
          text: 'added words',
          comment: 'Is this addition final?\nPlease confirm.',
        },
        {
          op: 'add_comment',
          blockIndex: 1,
          comment: 'Whole block note.',
          author: 'Reviewer',
          initials: 'RV',
        },
        { op: 'delete_comment', id: '2' },
      ]),
    )
    const r = await run(['docs', 'apply', path, '--ops', ops, '--json'])
    expect(r.code).toBe(0)
    expect(r.json().detail.results[0].output).toContain(
      'Added comment 3 on block 2, anchored to "added words"',
    )
    const zip = await zipOf(path)
    const commentsXml = await zip.file('word/comments.xml')!.async('string')
    expect(commentsXml).not.toContain('w:id="2"')
    expect(commentsXml).toMatch(
      /<w:comment w:id="3" w:author="AI Assistant" w:date="[^"]+"><w:p>.*Is this addition final\?.*<w:p w14:paraId="[0-9A-F]{8}">.*Please confirm\./,
    )
    expect(commentsXml).toContain('w:id="4" w:author="Reviewer" w:initials="RV"')
    const documentXml = await zip.file('word/document.xml')!.async('string')
    expect(documentXml).not.toMatch(/commentRangeStart w:id="2"|commentReference w:id="2"/)
    for (const id of ['1', '3', '4']) {
      expect(documentXml).toContain(`<w:commentRangeStart w:id="${id}"/>`)
      expect(documentXml).toContain(`<w:commentRangeEnd w:id="${id}"/>`)
      expect(documentXml).toContain(`<w:commentReference w:id="${id}"/>`)
    }
    expect(documentXml).toMatch(
      /commentRangeStart w:id="3"\/>.*added words.*commentRangeEnd w:id="3"\//,
    )

    const read = await run(['docs', 'read', path, '--comments', '--json'])
    const list = read.json().detail.comments as Record<string, unknown>[]
    expect(list.map((c) => c.id)).toEqual(['1', '3', '4'])
    expect(list[1]).toMatchObject({
      author: 'AI Assistant',
      blockIndex: 2,
      anchorText: 'added words',
      done: false,
    })
    expect(typeof list[1].date).toBe('string')

    const dup = join(dir, 'dup.json')
    writeFileSync(
      dup,
      JSON.stringify([{ op: 'add_comment', blockIndex: 0, text: 'e', comment: 'x' }]),
    )
    const rejected = await run(['docs', 'apply', path, '--ops', dup, '--json'])
    expect(rejected.code).toBe(1)
    expect(rejected.json().message).toContain('set occurrence')
    const withReplies = join(dir, 'root.json')
    writeFileSync(
      withReplies,
      JSON.stringify([
        { op: 'reply_comment', parentId: '1', text: 'r' },
        { op: 'delete_comment', id: '1' },
      ]),
    )
    const guarded = await run(['docs', 'apply', path, '--ops', withReplies, '--json'])
    expect(guarded.code).toBe(1)
    expect(guarded.json().message).toContain('withReplies: true')
  })

  it('a comment on an imported table anchors to its first cell paragraph and survives the save', async () => {
    const dir = tempDir()
    const path = join(dir, 'table.docx')
    writeFileSync(
      path,
      readFileSync(join(REPO, 'apps/docs/tests/pagination-corpus/docx/05-long-table.docx')),
    )
    const ops = join(dir, 'ops.json')
    writeFileSync(
      ops,
      JSON.stringify([{ op: 'add_comment', blockIndex: 2, comment: 'Table note.' }]),
    )
    const r = await run(['docs', 'apply', path, '--ops', ops, '--json'])
    expect(r.code).toBe(0)
    const documentXml = await (await zipOf(path)).file('word/document.xml')!.async('string')
    expect(documentXml.match(/<w:commentRangeStart w:id="1"\/>/g)).toHaveLength(1)
    expect(documentXml.match(/<w:commentRangeEnd w:id="1"\/>/g)).toHaveLength(1)
    expect(documentXml.match(/<w:commentReference w:id="1"\/>/g)).toHaveLength(1)
    expect(documentXml.indexOf('<w:tbl>')).toBeLessThan(
      documentXml.indexOf('<w:commentRangeStart w:id="1"/>'),
    )
    const read = await run(['docs', 'read', path, '--comments', '--json'])
    expect(read.json().detail.comments[0]).toMatchObject({ id: '1', blockIndex: 2 })
  })

  it('sets header and footer text, including the first-page variant', async () => {
    const dir = tempDir()
    const copy = join(dir, 'hf.docx')
    writeFileSync(copy, readFileSync(DOCX))
    const ops = join(dir, 'ops.json')
    writeFileSync(
      ops,
      JSON.stringify([
        { op: 'set_header_footer', kind: 'header', text: 'Quarterly Report' },
        { op: 'set_header_footer', kind: 'footer', text: 'Page {PAGE} of {NUMPAGES}' },
        { op: 'set_header_footer', kind: 'header', view: 'first', text: 'Cover' },
      ]),
    )
    const r = await run(['docs', 'apply', copy, '--ops', ops, '--json'])
    expect(r.code).toBe(0)
    const zip = await zipOf(copy)
    const documentXmlText = await zip.file('word/document.xml')!.async('string')
    expect(documentXmlText).toContain('<w:titlePg/>')
    expect(documentXmlText).toMatch(/<w:headerReference w:type="default"/)
    expect(documentXmlText).toMatch(/<w:headerReference w:type="first"/)
    expect(documentXmlText).toMatch(/<w:footerReference w:type="default"/)
    const parts = Object.keys(zip.files).filter((f) => /^word\/(header|footer)\d+\.xml$/.test(f))
    const texts = await Promise.all(parts.map((p) => zip.file(p)!.async('string')))
    expect(texts.some((t) => t.includes('Quarterly Report'))).toBe(true)
    expect(texts.some((t) => t.includes('Cover'))).toBe(true)
    expect(texts.some((t) => t.includes('PAGE') && t.includes('NUMPAGES'))).toBe(true)

    const read = await run(['docs', 'read', copy, '--header-footer', '--json'])
    expect(read.json().detail.headerFooter).toMatchObject({
      header: 'Quarterly Report',
      footer: 'Page {PAGE} of {NUMPAGES}',
      headerFirst: 'Cover',
      titlePg: true,
    })
  })

  it('accepts an explicit section 0 on a single-section document', async () => {
    const dir = tempDir()
    const copy = join(dir, 'hf-section0.docx')
    writeFileSync(copy, readFileSync(DOCX))
    const ops = join(dir, 'ops.json')
    writeFileSync(
      ops,
      JSON.stringify([
        { op: 'set_header_footer', kind: 'footer', section: 0, text: 'Page footer' },
      ]),
    )
    const r = await run(['docs', 'apply', copy, '--ops', ops, '--json'])
    expect(r.code).toBe(0)
    expect(r.json().detail.results[0].output).toBe('Updated the footer.')
    const read = await run(['docs', 'read', copy, '--header-footer', '--json'])
    expect(read.json().detail.headerFooter).toMatchObject({
      footer: 'Page footer',
      sections: [{ index: 0, footer: 'Page footer' }],
    })
  })

  it('returns text-box and bound-control text of a header read-only and leaves it when the text is set', async () => {
    const dir = tempDir()
    const { buildDocx } = await import(HELPERS)
    const path = join(dir, 'hf-read-only.docx')
    const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape'
    const box =
      '<w:p><w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
      '<mc:Choice Requires="wps"><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' +
      '<wp:extent cx="1524000" cy="400000"/><wp:docPr id="5" name="Text Box 5"/>' +
      `<a:graphic><a:graphicData uri="${WPS}"><wps:wsp xmlns:wps="${WPS}"><wps:cNvSpPr txBox="1"/>` +
      '<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1524000" cy="400000"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent>' +
      '<w:p><w:r><w:t>In the box</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/>' +
      '</wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></mc:Choice>' +
      '</mc:AlternateContent></w:r></w:p>'
    const bound =
      '<w:sdt><w:sdtPr><w:id w:val="9"/><w:dataBinding w:xpath="/ns0:coreProperties[1]/ns1:title[1]"' +
      ' w:storeItemID="{6C3C8BC8-F283-45AE-878A-BAB7291924A1}"/><w:text/></w:sdtPr>' +
      '<w:sdtContent><w:p><w:r><w:t>Bound title</w:t></w:r></w:p></w:sdtContent></w:sdt>'
    writeFileSync(
      path,
      await buildDocx({
        bodyXml: '<w:p><w:r><w:t>body</w:t></w:r></w:p>',
        headerXml: `<w:p><w:r><w:t>Above</w:t></w:r></w:p>${box}${bound}`,
      }),
    )
    const state = async () =>
      (await run(['docs', 'read', path, '--header-footer', '--json'])).json().detail.headerFooter
    const before = await state()
    expect(before.header).toBe('Above')
    expect(before.readOnly).toEqual({ header: 'In the box\nBound title' })
    expect(before.sections[0].readOnly).toEqual({ header: 'In the box\nBound title' })

    const ops = join(dir, 'ops.json')
    writeFileSync(
      ops,
      JSON.stringify([{ op: 'set_header_footer', kind: 'header', text: 'Changed' }]),
    )
    expect((await run(['docs', 'apply', path, '--ops', ops, '--json'])).code).toBe(0)
    const after = await state()
    expect(after.header).toBe('Changed')
    expect(after.readOnly).toEqual(before.readOnly)
    const xml = await (await zipOf(path)).file('word/header1.xml')!.async('string')
    expect(xml).toContain(box + bound)
    expect(xml.match(/Bound title/g)).toHaveLength(1)
  })

  it('keeps the cells of a table apart and marks a table inside a cell', async () => {
    const dir = tempDir()
    const { buildDocx } = await import(HELPERS)
    const p = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`
    const tc = (content: string, pr = '') => `<w:tc><w:tcPr>${pr}</w:tcPr>${content}</w:tc>`
    const table = (columns: number, ...rows: string[][]) =>
      `<w:tbl><w:tblPr/><w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(columns)}</w:tblGrid>` +
      `${rows.map((cells) => `<w:tr>${cells.join('')}</w:tr>`).join('')}</w:tbl>`
    const inner = table(1, [tc(p('Room'))])
    const path = join(dir, 'tables.docx')
    const bodyXml = [
      table(2, [tc(p('2025')), tc(p('2026'))], [tc(p('Ward')), tc(p('North') + inner + p('open'))]),
      // a merged cell leaves the columns beside it where they are
      table(
        3,
        [tc(p('East'), '<w:vMerge w:val="restart"/>'), tc(p('27')), tc(p('19'))],
        [tc(p(''), '<w:vMerge/>'), tc(p('25')), tc(p('17'))],
        [tc(p('Total'), '<w:gridSpan w:val="2"/>'), tc(p('88'))],
      ),
      table(2, [tc(p('|')), tc(p(''))]),
      table(2, [tc(p('')), tc(p(''))]),
    ].join(p('between'))
    writeFileSync(path, await buildDocx({ bodyXml }))
    const { items } = (await run(['docs', 'read', path, '--json'])).json().detail
    const tables = items.filter((item: { type: string }) => item.type === 'table')
    expect(tables.map((item: { text: string }) => item.text)).toEqual([
      '2025 | 2026\nWard | North [table] open',
      'East | 27 | 19\n | 25 | 17\nTotal |  | 88',
      '| | ',
      '',
    ])
  })

  it('reads what a text box and an equation say', async () => {
    const dir = tempDir()
    const { buildDocx } = await import(HELPERS)
    const path = join(dir, 'protected.docx')
    const box =
      '<w:p><w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml"><v:shape style="width:120pt;height:40pt">' +
      '<v:textbox><w:txbxContent><w:p><w:r><w:t>Pay by</w:t></w:r></w:p><w:p><w:r><w:t>31 May</w:t></w:r></w:p>' +
      '</w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>'
    const equation =
      '<w:p><m:oMathPara xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:oMath>' +
      '<m:f><m:num><m:r><m:t>a</m:t></m:r></m:num><m:den><m:r><m:t>b</m:t></m:r></m:den></m:f>' +
      '</m:oMath></m:oMathPara></w:p>'
    writeFileSync(path, await buildDocx({ bodyXml: box + equation }))
    const { items } = (await run(['docs', 'read', path, '--json'])).json().detail
    expect(items[0]).toMatchObject({ type: 'protected', label: 'Text box', text: 'Pay by\n31 May' })
    expect(items[1]).toMatchObject({ type: 'protected', text: '\\frac{a}{b}' })
  })

  it("does not inherit a later section's header into earlier sections", async () => {
    const dir = tempDir()
    const path = join(dir, 'trailing-only.docx')
    writeFileSync(path, readFileSync(DOCX))
    const ops = join(dir, 'ops.json')
    writeFileSync(ops, JSON.stringify([{ op: 'insert_section_break', afterBlockIndex: 1 }]))
    expect((await run(['docs', 'apply', path, '--ops', ops, '--json'])).code).toBe(0)
    writeFileSync(
      ops,
      JSON.stringify([{ op: 'set_header_footer', kind: 'header', text: 'Trailing only' }]),
    )
    expect((await run(['docs', 'apply', path, '--ops', ops, '--json'])).code).toBe(0)
    const read = (await run(['docs', 'read', path, '--header-footer', '--json'])).json().detail
      .headerFooter
    expect(read.sections.map((s: { header: string }) => s.header)).toEqual(['', 'Trailing only'])
  })

  it('writes one selected section per set_header_footer{section} call', async () => {
    const dir = tempDir()
    const path = join(dir, 'section-hf.docx')
    writeFileSync(path, readFileSync(DOCX))
    const ops = join(dir, 'ops.json')
    // one break per apply: the next run parses it as a real section
    writeFileSync(ops, JSON.stringify([{ op: 'insert_section_break', afterBlockIndex: 1 }]))
    expect((await run(['docs', 'apply', path, '--ops', ops, '--json'])).code).toBe(0)
    writeFileSync(ops, JSON.stringify([{ op: 'insert_section_break', afterBlockIndex: 3 }]))
    expect((await run(['docs', 'apply', path, '--ops', ops, '--json'])).code).toBe(0)
    const sections = (await run(['docs', 'read', path, '--sections', '--json'])).json().detail
      .sections
    expect(sections).toHaveLength(3)

    // package parts before the header edits (round-trip gate: untouched parts stay byte-identical)
    const before = await zipBuffers(path)

    writeFileSync(
      ops,
      JSON.stringify([
        { op: 'set_header_footer', kind: 'header', section: 0, text: 'Header of section 0' },
        { op: 'set_header_footer', kind: 'header', section: 1, text: 'Header of section 1' },
        { op: 'set_header_footer', kind: 'header', section: 2, text: 'Header of section 2' },
      ]),
    )
    const r = await run(['docs', 'apply', path, '--ops', ops, '--json'])
    expect(r.code).toBe(0)
    expect(r.json().detail.results).toHaveLength(3)

    const read = (await run(['docs', 'read', path, '--header-footer', '--json'])).json().detail
      .headerFooter
    expect(read.multiSection).toBe(true)
    expect(read.sections.map((s: { header: string }) => s.header)).toEqual([
      'Header of section 0',
      'Header of section 1',
      'Header of section 2',
    ])
    // each section carries its own header reference, and each text lives in one part
    const xml = await documentXml(path)
    expect(xml.match(/<w:headerReference w:type="default"/g)).toHaveLength(3)
    const after = await zipBuffers(path)
    const headerParts = [...after.keys()].filter((f) => /^word\/header\d+\.xml$/.test(f))
    expect(headerParts).toHaveLength(3)
    const headerTexts = headerParts.map((p) => after.get(p)!.toString('utf8'))
    expect(headerTexts.filter((t) => t.includes('Header of section 0'))).toHaveLength(1)
    expect(headerTexts.filter((t) => t.includes('Header of section 1'))).toHaveLength(1)
    // untouched package parts survive byte-for-byte: only the three parts the edit
    // created, document.xml, the rels/content-types that register them and the core
    // properties (modified stamp) may differ
    const allowed = new Set([
      'word/document.xml',
      'docProps/core.xml',
      '[Content_Types].xml',
      'word/_rels/document.xml.rels',
      ...headerParts,
    ])
    for (const [name, bytes] of before) {
      if (allowed.has(name)) continue
      expect(after.get(name)?.equals(bytes), `${name} changed`).toBe(true)
    }
    expect([...after.keys()].filter((n) => !before.has(n)).sort()).toEqual([...headerParts].sort())

    // a later edit of one section leaves the other sections' own parts byte-identical
    writeFileSync(
      ops,
      JSON.stringify([
        { op: 'set_header_footer', kind: 'header', section: 1, text: 'Second pass' },
      ]),
    )
    expect((await run(['docs', 'apply', path, '--ops', ops, '--json'])).code).toBe(0)
    const second = await zipBuffers(path)
    const sectionZeroPart = headerParts.find((p) =>
      after.get(p)!.toString('utf8').includes('Header of section 0'),
    )!
    const sectionOnePart = headerParts.find((p) =>
      after.get(p)!.toString('utf8').includes('Header of section 1'),
    )!
    expect(second.get(sectionOnePart)!.equals(after.get(sectionOnePart)!)).toBe(false)
    expect(second.get(sectionZeroPart)!.equals(after.get(sectionZeroPart)!)).toBe(true)

    // the optionless op keeps writing the trailing section (documented headless behaviour)
    writeFileSync(
      ops,
      JSON.stringify([{ op: 'set_header_footer', kind: 'header', text: 'Trailing header' }]),
    )
    expect((await run(['docs', 'apply', path, '--ops', ops, '--json'])).code).toBe(0)
    const trailing = (await run(['docs', 'read', path, '--header-footer', '--json'])).json().detail
      .headerFooter
    expect(trailing.sections.map((s: { header: string }) => s.header)).toEqual([
      'Header of section 0',
      'Second pass',
      'Trailing header',
    ])

    // a first-page variant on a non-last section turns on that section's titlePg
    writeFileSync(
      ops,
      JSON.stringify([
        {
          op: 'set_header_footer',
          kind: 'footer',
          view: 'first',
          section: 0,
          text: 'Cover footer',
        },
      ]),
    )
    expect((await run(['docs', 'apply', path, '--ops', ops, '--json'])).code).toBe(0)
    const withFirst = (await run(['docs', 'read', path, '--header-footer', '--json'])).json().detail
      .headerFooter
    expect(withFirst.sections[0].footerFirst).toBe('Cover footer')
    expect((await documentXml(path)).match(/<w:titlePg\/>/g)).toHaveLength(1)

    // the trailing section gets its own titlePg even though another section already has one
    writeFileSync(
      ops,
      JSON.stringify([
        { op: 'set_header_footer', kind: 'footer', view: 'first', section: 2, text: 'Last first' },
      ]),
    )
    expect((await run(['docs', 'apply', path, '--ops', ops, '--json'])).code).toBe(0)
    const lastFirst = (await run(['docs', 'read', path, '--header-footer', '--json'])).json().detail
      .headerFooter
    expect(lastFirst.sections[2].footerFirst).toBe('Last first')
    expect((await documentXml(path)).match(/<w:titlePg\/>/g)).toHaveLength(2)

    // an out-of-range section is rejected with the valid range
    writeFileSync(
      ops,
      JSON.stringify([{ op: 'set_header_footer', kind: 'header', section: 3, text: 'nope' }]),
    )
    const rejected = await run(['docs', 'apply', path, '--ops', ops, '--json'])
    expect(rejected.code).toBe(1)
    expect(rejected.json().message).toContain('section must be an integer 0-2')
  })

  it('changes the page setup, lists sections and inserts a section break', async () => {
    const dir = tempDir()
    const copy = join(dir, 'pages.docx')
    writeFileSync(copy, readFileSync(DOCX))
    const ops = join(dir, 'ops.json')
    writeFileSync(
      ops,
      JSON.stringify([
        {
          op: 'set_page_setup',
          paper: 'A4',
          orientation: 'landscape',
          margins: { top: '2cm', bottom: '2cm', left: '1in', right: 1440 },
          columns: { count: 2, spacing: '1cm' },
          titlePg: true,
          pageNumberStart: 5,
        },
      ]),
    )
    const r = await run(['docs', 'apply', copy, '--ops', ops, '--json'])
    expect(r.code).toBe(0)
    expect(r.json().detail.results[0].output).toContain('A4 landscape')
    let xml = await documentXml(copy)
    expect(xml).toContain('<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>')
    expect(xml).toMatch(/<w:pgMar w:top="1134" w:right="1440" w:bottom="1134" w:left="1440"/)
    expect(xml).toMatch(/<w:cols w:num="2" w:space="567"/)
    expect(xml).toContain('<w:titlePg/>')
    expect(xml).toContain('<w:pgNumType w:start="5"/>')

    const read = await run(['docs', 'read', copy, '--sections', '--json'])
    const sections = read.json().detail.sections
    expect(sections).toHaveLength(1)
    expect(sections[0]).toMatchObject({
      index: 0,
      firstBlock: 0,
      paper: 'A4',
      orientation: 'landscape',
      margins: { top: 1134, left: 1440 },
      columns: { count: 2, spacing: 567 },
      titlePg: true,
      pageNumberStart: 5,
    })

    const breakOps = join(dir, 'break.json')
    writeFileSync(
      breakOps,
      JSON.stringify([
        { op: 'insert_section_break', afterBlockIndex: 1, type: 'continuous' },
        { op: 'set_page_setup', section: 1, columns: { count: 1 }, orientation: 'portrait' },
        { op: 'set_page_setup', blockIndex: 0, margins: { top: '3cm' } },
      ]),
    )
    const b = await run(['docs', 'apply', copy, '--ops', breakOps, '--json'])
    expect(b.code).toBe(0)
    expect(b.json().detail.results[0].output).toContain('the break is block 2')
    xml = await documentXml(copy)
    const sectPrs = xml.match(/<w:sectPr[\s\S]*?<\/w:sectPr>/g)!
    expect(sectPrs).toHaveLength(2)
    // the break paragraph carries the copy (still 2 columns, now a 3cm top margin) ...
    expect(sectPrs[0]).toMatch(/<w:cols w:num="2"/)
    expect(sectPrs[0]).toMatch(/<w:pgMar w:top="1701"/)
    expect(xml.indexOf('<w:p><w:pPr><w:sectPr')).toBeGreaterThan(0)
    // ... and the trailing sectPr starts continuous with the new settings
    expect(sectPrs[1]).toContain('<w:type w:val="continuous"/>')
    expect(sectPrs[1]).toContain('<w:pgSz w:w="11906" w:h="16838"/>')
    expect(sectPrs[1]).not.toMatch(/<w:cols w:num/)

    const after = await run(['docs', 'read', copy, '--sections', '--json'])
    const list = after.json().detail.sections
    expect(list).toHaveLength(2)
    expect(list[0]).toMatchObject({ firstBlock: 0, lastBlock: 2, columns: { count: 2 } })
    // the trailing sectPr keeps what the first batch wrote and this one did not touch
    expect(list[1]).toMatchObject({
      firstBlock: 3,
      startType: 'continuous',
      orientation: 'portrait',
      titlePg: true,
      pageNumberStart: 5,
    })

    const bad = join(dir, 'bad.json')
    writeFileSync(bad, JSON.stringify([{ op: 'set_page_setup', section: 4, paper: 'A4' }]))
    const rejected = await run(['docs', 'apply', copy, '--ops', bad, '--json'])
    expect(rejected.code).toBe(1)
    expect(rejected.json().message).toContain('section must be 0-1')
  })

  it('keeps a page setup change when the section-break paragraph itself was edited', async () => {
    const dir = tempDir()
    const { buildDocx } = await import(HELPERS)
    const path = join(dir, 'edited-break.docx')
    const sectPr =
      '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>'
    writeFileSync(
      path,
      await buildDocx({
        bodyXml:
          '<w:p><w:r><w:t>Part one</w:t></w:r></w:p>' +
          `<w:p><w:pPr>${sectPr}</w:pPr><w:r><w:t>Last line of part one</w:t></w:r></w:p>` +
          '<w:p><w:r><w:t>Part two</w:t></w:r></w:p>',
      }),
    )
    const ops = join(dir, 'ops.json')
    writeFileSync(
      ops,
      JSON.stringify([
        {
          op: 'replace_blocks',
          startBlockIndex: 1,
          endBlockIndex: 1,
          html: '<p>Part one ends here</p>',
        },
        { op: 'set_page_setup', section: 0, orientation: 'landscape' },
      ]),
    )
    const r = await run(['docs', 'apply', path, '--ops', ops, '--json'])
    expect(r.code).toBe(0)
    const xml = await documentXml(path)
    const sectPrs = xml.match(/<w:sectPr[\s\S]*?<\/w:sectPr>/g)!
    expect(sectPrs).toHaveLength(2)
    expect(sectPrs[0]).toContain('<w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/>')
    expect(sectPrs[1]).not.toContain('landscape')
    const breakPara = /<w:p>(?:(?!<\/w:p>)[\s\S])*?landscape[\s\S]*?<\/w:p>/.exec(xml)![0]
    expect(breakPara).toContain('Part one ends here')
  })

  it('keeps a middle section landscape when its break paragraph is retyped in the same batch', async () => {
    const dir = tempDir()
    const { buildDocx } = await import(HELPERS)
    const path = join(dir, 'middle-break.docx')
    const sectPr =
      '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>'
    writeFileSync(
      path,
      await buildDocx({
        bodyXml:
          `<w:p><w:pPr>${sectPr}</w:pPr><w:r><w:t>Part one</w:t></w:r></w:p>` +
          '<w:p><w:r><w:t>Part two</w:t></w:r></w:p>' +
          `<w:p><w:pPr>${sectPr}</w:pPr><w:r><w:t>Last line of part two</w:t></w:r></w:p>` +
          '<w:p><w:r><w:t>Part three</w:t></w:r></w:p>',
      }),
    )
    const ops = join(dir, 'ops.json')
    writeFileSync(
      ops,
      JSON.stringify([
        { op: 'set_page_setup', section: 1, orientation: 'landscape' },
        {
          op: 'findReplace',
          find: 'Last line of part two',
          replace: 'Last line of part two, retyped',
          matchCase: true,
        },
      ]),
    )
    const r = await run(['docs', 'apply', path, '--ops', ops, '--json'])
    expect(r.code).toBe(0)
    const xml = await documentXml(path)
    const sectPrs = xml.match(/<w:sectPr[\s\S]*?<\/w:sectPr>/g)!
    expect(sectPrs).toHaveLength(3)
    expect(sectPrs[0]).not.toContain('landscape')
    expect(sectPrs[1]).toContain('<w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/>')
    expect(sectPrs[2]).not.toContain('landscape')
    const breakPara = /<w:p>(?:(?!<\/w:p>)[\s\S])*?landscape[\s\S]*?<\/w:p>/.exec(xml)![0]
    expect(breakPara).toContain('Last line of part two, retyped')
    const read = await run(['docs', 'read', path, '--sections', '--json'])
    expect(read.json().detail.sections.map((s: { orientation: string }) => s.orientation)).toEqual([
      'portrait',
      'landscape',
      'portrait',
    ])
  })

  it('inserts a local image and a chart, then edits the chart data', async () => {
    const dir = tempDir()
    const { buildChartDocx, TINY_PNG_BASE64 } = await import(HELPERS)
    const path = join(dir, 'media.docx')
    writeFileSync(path, await buildChartDocx('<w:p><w:r><w:t>Intro paragraph.</w:t></w:r></w:p>'))
    const png = join(dir, 'dot.png')
    writeFileSync(png, Buffer.from(TINY_PNG_BASE64, 'base64'))
    const ops = join(dir, 'ops.json')
    writeFileSync(
      ops,
      JSON.stringify([
        { op: 'insert_image', url: 'dot.png', afterBlockIndex: 0, maxWidthPx: 200 },
        {
          op: 'insert_chart',
          kind: 'pie',
          title: 'Share',
          categories: ['A', 'B'],
          series: [{ name: 'S', values: [60, 40] }],
        },
        {
          op: 'edit_chart',
          blockIndex: 2,
          title: 'Renamed',
          series: [{ index: 0, values: [1, 2, 3] }],
        },
      ]),
    )
    const r = await run(['docs', 'apply', path, '--ops', ops, '--json'])
    expect(r.code).toBe(0)
    expect(r.json().detail.results[0].output).toContain('Inserted the image (1x1px)')
    const zip = await zipOf(path)
    expect(Object.keys(zip.files).some((f) => /^word\/media\/.*\.png$/.test(f))).toBe(true)
    const charts = Object.keys(zip.files).filter((f) => /^word\/charts\/chart\d+\.xml$/.test(f))
    expect(charts).toHaveLength(2)
    const chartXml = await Promise.all(charts.map((c) => zip.file(c)!.async('string')))
    expect(chartXml.some((x) => x.includes('Renamed') && x.includes('<c:v>3</c:v>'))).toBe(true)
    expect(chartXml.some((x) => x.includes('pieChart') && x.includes('Share'))).toBe(true)

    const read = await run(['docs', 'read', path, '--json'])
    const items = read.json().detail.items
    // the picture is a character of a paragraph of its own
    expect(items[1]).toMatchObject({ type: 'paragraph', kind: 'image' })
    expect(items[2]).toMatchObject({
      type: 'protected',
      kind: 'chart',
      // the empty point of the second series reads as null, the value edit_chart keeps
      chart: {
        kind: 'bar',
        title: 'Renamed',
        series: [{ values: [1, 2, 3] }, { values: [70, null, 110] }],
      },
    })
    expect(items[2].chart.categories).toHaveLength(3)
    expect(items[3]).toMatchObject({
      type: 'protected',
      kind: 'chart',
      chart: { kind: 'pie', title: 'Share', categories: ['A', 'B'] },
    })

    // Markdown has no form for the picture: it is dropped and said so, not left as a reference
    const md = join(dir, 'out.md')
    const converted = await run(['convert', path, '--to', 'md', '--out', md, '--json'])
    expect(converted.json().detail.skipped.images).toBe(1)
    expect(converted.json().warnings[0].code).toBe('images_dropped')
    expect(readFileSync(md, 'utf-8')).not.toContain('doc:')

    const missing = join(dir, 'missing.json')
    writeFileSync(missing, JSON.stringify([{ op: 'insert_image', url: 'nope.png' }]))
    const bad = await run(['docs', 'apply', path, '--ops', missing, '--json'])
    expect(bad.code).toBe(1)
    expect(bad.json().message).toContain('image not found')
  })

  it('saves an edit of a chart it inserted itself, in the chart and in its workbook', async () => {
    const dir = tempDir()
    const path = join(dir, 'own-chart.docx')
    const { buildDocx } = await import(HELPERS)
    writeFileSync(path, await buildDocx({ bodyXml: '<w:p><w:r><w:t>Intro.</w:t></w:r></w:p>' }))
    const apply = async (op: Record<string, unknown>) => {
      const ops = join(dir, 'ops.json')
      writeFileSync(ops, JSON.stringify([op]))
      const r = await run(['docs', 'apply', path, '--ops', ops, '--json'])
      expect(r.code, r.stderr || r.stdout).toBe(0)
    }
    await apply({
      op: 'insert_chart',
      kind: 'bar',
      title: 'Share',
      categories: ['A', 'B'],
      series: [{ name: 'S', values: [60, 40] }],
    })
    await apply({
      op: 'edit_chart',
      blockIndex: 1,
      categories: ['North', null],
      series: [{ index: 0, name: 'Sales', values: [null, 7] }],
    })
    const read = await run(['docs', 'read', path, '--json'])
    expect(read.json().detail.items[1].chart).toMatchObject({
      title: 'Share',
      categories: ['North', 'B'],
      series: [{ name: 'Sales', values: [60, 7] }],
    })
    const zip = await zipOf(path)
    const workbook = Object.keys(zip.files).find((f) => f.endsWith('.xlsx'))!
    const book = await JSZip.loadAsync(await zip.file(workbook)!.async('uint8array'))
    const strings = await book.file('xl/sharedStrings.xml')!.async('string')
    expect(strings).toMatch(/Sales.*North/)
    expect(await book.file('xl/worksheets/sheet1.xml')!.async('string')).toContain('<v>7</v>')
  })

  it('sets a picture watermark from a local file, reports it on read, and swaps it back to text', async () => {
    const dir = tempDir()
    const { TINY_PNG_BASE64 } = await import(HELPERS)
    const path = join(dir, 'picwm.docx')
    writeFileSync(path, readFileSync(DOCX))
    writeFileSync(join(dir, 'logo.png'), Buffer.from(TINY_PNG_BASE64, 'base64'))

    const ops = join(dir, 'ops.json')
    writeFileSync(ops, JSON.stringify([{ op: 'set_watermark', image: 'logo.png', scale: 200 }]))
    const r = await run(['docs', 'apply', path, '--ops', ops, '--json'])
    expect(r.code).toBe(0)
    const results = r.json().detail.results as Array<{ output: string }>
    expect(results[0].output).toContain('Picture watermark set (1x1px source)')

    const zip = await zipOf(path)
    const hdrName = Object.keys(zip.files).find((n) => /^word\/header\d+\.xml$/.test(n))!
    const hdr = await zip.file(hdrName)!.async('string')
    expect(hdr).toContain('<w:docPartGallery w:val="Watermarks"/>')
    expect(hdr).toContain('<v:shape id="WordPictureWatermark1"')
    // 1x1px at 200% = 1.5pt
    expect(hdr).toContain('width:1.5pt;height:1.5pt;')
    expect(hdr).toContain('gain="19661f"')
    const rId = /<v:imagedata r:id="([^"]+)"/.exec(hdr)![1]
    const rels = await zip
      .file(hdrName.replace(/^word\/(.*)$/, 'word/_rels/$1.rels'))!
      .async('string')
    const target = new RegExp(
      `<Relationship Id="${rId}" Type="[^"]*/image" Target="([^"]+)"/>`,
    ).exec(rels)![1]
    expect(zip.file(`word/${target}`)).not.toBeNull()

    const read = await run(['docs', 'read', path, '--header-footer', '--json'])
    expect(read.code).toBe(0)
    expect(read.json().detail.headerFooter.watermark).toEqual({
      kind: 'picture',
      text: null,
      widthPt: 1.5,
      heightPt: 1.5,
      washout: true,
    })

    writeFileSync(ops, JSON.stringify([{ op: 'set_watermark', text: 'DRAFT' }]))
    expect((await run(['docs', 'apply', path, '--ops', ops, '--json'])).code).toBe(0)
    const zip2 = await zipOf(path)
    const hdr2 = await zip2.file(hdrName)!.async('string')
    expect(hdr2).not.toContain('<v:imagedata')
    expect(hdr2).toContain('string="DRAFT"')
    const read2 = await run(['docs', 'read', path, '--header-footer', '--json'])
    expect(read2.json().detail.headerFooter.watermark).toEqual({ kind: 'text', text: 'DRAFT' })

    writeFileSync(ops, JSON.stringify([{ op: 'set_watermark', image: 'nope.png' }]))
    const bad = await run(['docs', 'apply', path, '--ops', ops, '--json'])
    expect(bad.code).toBe(1)
    expect(bad.json().message).toContain('image not found')
  })
  it('defines and applies styles, sets a watermark, floats a text box and a picture', async () => {
    const dir = tempDir()
    const { TINY_PNG_BASE64 } = await import(HELPERS)
    const path = join(dir, 'styled.docx')
    writeFileSync(path, readFileSync(DOCX))
    const png = join(dir, 'logo.png')
    writeFileSync(png, Buffer.from(TINY_PNG_BASE64, 'base64'))

    const styles = await run(['docs', 'read', path, '--styles', '--json'])
    expect(styles.code).toBe(0)
    const list = styles.json().detail.styles as Array<Record<string, unknown>>
    const h1 = list.find((s) => s.styleId === 'Heading1')
    expect(h1).toMatchObject({ type: 'paragraph', headingLevel: 1 })
    expect(Number(h1!.inUse)).toBeGreaterThan(0)

    const ops = join(dir, 'ops.json')
    writeFileSync(
      ops,
      JSON.stringify([
        {
          op: 'define_style',
          styleId: 'Callout',
          name: 'Callout',
          basedOn: 'Normal',
          paragraph: { indentLeft: '1cm', spaceAfter: 6, align: 'justify' },
          run: { italic: true, color: '#1A73E8' },
        },
        {
          op: 'define_style',
          styleId: 'Heading1',
          run: { color: '#C00000' },
          paragraph: { spaceBefore: 24 },
        },
        { op: 'applyStyle', target: { blockIndexes: [1] }, styleId: 'Callout' },
        { op: 'applyStyle', target: { blockIndexes: [2] }, styleId: 'Heading2' },
        { op: 'define_style', styleId: 'SubTitle', basedOn: 'Heading1', run: { italic: true } },
        { op: 'applyStyle', target: { blockIndexes: [3] }, styleId: 'SubTitle' },
        { op: 'setFont', target: { blockIndexes: [3], headingLevel: 1 }, bold: true },
        { op: 'set_watermark', text: 'DRAFT', color: '#FF0000', diagonal: false },
        {
          op: 'insert_text_box',
          afterBlockIndex: 0,
          text: 'Side note',
          width: '5cm',
          height: '2cm',
          x: 0,
          y: '1cm',
          fill: '#FFF2CC',
        },
        {
          op: 'insert_picture',
          url: 'logo.png',
          afterBlockIndex: 0,
          width: '1in',
          float: { anchor: 'page', x: '1cm', y: '1cm', wrap: 'behind' },
          altText: 'Company logo',
        },
      ]),
    )
    const r = await run(['docs', 'apply', path, '--ops', ops, '--json'])
    expect(r.code).toBe(0)
    const results = r.json().detail.results as Array<{ op: string; output: string }>
    expect(results[0].output).toContain('Created style Callout')
    expect(results[1].output).toContain('Updated style Heading1')
    expect(results[9].output).toContain('floating picture (96x96px)')

    const zip = await zipOf(path)
    const stylesXml = await zip.file('word/styles.xml')!.async('string')
    expect(stylesXml).toMatch(
      /<w:style w:type="paragraph" w:styleId="Callout" w:customStyle="1"><w:name w:val="Callout"\/><w:basedOn w:val="Normal"\/><w:qFormat\/><w:pPr><w:spacing w:after="120"\/><w:ind w:left="567"\/><w:jc w:val="both"\/><\/w:pPr><w:rPr><w:i\/><w:iCs\/><w:color w:val="1A73E8"\/><\/w:rPr><\/w:style>/,
    )
    const heading1 = /<w:style [^>]*w:styleId="Heading1"[\s\S]*?<\/w:style>/.exec(stylesXml)![0]
    expect(heading1).toContain('<w:color w:val="C00000"/>')
    expect(heading1).toContain('w:before="480"')
    expect(heading1).toContain('<w:name w:val="heading 1"/>')
    expect(stylesXml.match(/w:styleId="Heading1"/g)).toHaveLength(1)

    const body = await zip.file('word/document.xml')!.async('string')
    expect(body).toContain('<w:pStyle w:val="Callout"/>')
    expect(body).toContain('<w:pStyle w:val="Heading2"/>')
    expect(body).toMatch(/<w:pStyle w:val="SubTitle"\/>.*?<w:b\/>/s)
    expect(body).toContain('descr="Company logo"')
    expect(body).toMatch(
      /<wp:anchor[^>]*behindDoc="1"[^>]*>.*?<wp:positionH relativeFrom="page"><wp:posOffset>360000<\/wp:posOffset>/s,
    )
    expect(body).toContain('<wps:txbx><w:txbxContent>')
    expect(body).toContain('<a:srgbClr val="FFF2CC"/>')

    const header = Object.keys(zip.files).find((f) => /^word\/header\d*\.xml$/.test(f))!
    const headerXml = await zip.file(header)!.async('string')
    expect(headerXml).toContain('<w:docPartGallery w:val="Watermarks"/>')
    expect(headerXml).toContain('string="DRAFT"')
    expect(headerXml).toContain('fillcolor="#FF0000"')

    const read = await run(['docs', 'read', path, '--styles', '--json'])
    const after = read.json().detail
    expect(after.items[1]).toMatchObject({ type: 'protected', kind: 'image' })
    expect(after.items[2]).toMatchObject({ type: 'protected', kind: 'passthrough' })
    expect(
      (after.styles as Array<Record<string, unknown>>).find((s) => s.styleId === 'Callout'),
    ).toMatchObject({
      basedOn: 'Normal',
      inUse: 1,
    })

    const bad = join(dir, 'bad.json')
    writeFileSync(
      bad,
      JSON.stringify([{ op: 'applyStyle', target: { blockIndexes: [0] }, styleId: 'Nope' }]),
    )
    const rejected = await run(['docs', 'apply', path, '--ops', bad, '--json'])
    expect(rejected.code).toBe(1)
    expect(rejected.json().message).toContain('no style "Nope"')
  })
})
