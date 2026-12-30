import { describe, expect, it } from 'vitest'
import { dropPictureParagraphRevision, parseDocx, pictureParagraphRevision } from '../src/index'
import { buildDocx, IMAGE_PARAGRAPH_XML } from './helpers/build-docx'
import { lonePictureOf } from './helpers/lone-picture'

const DRAWING_RUN = IMAGE_PARAGRAPH_XML.replace(/^<w:p>/, '').replace(/<\/w:p>$/, '')
const A = 'w:id="7" w:author="Authors" w:date="2026-11-26T00:00:00Z"'
/** Word's form: the mark and the runs carry the same change */
const pictureParagraph = (kind: 'ins' | 'del') =>
  `<w:p><w:pPr><w:jc w:val="center"/><w:rPr><w:${kind} w:id="8" w:author="Authors" w:date="2026-11-26T00:00:00Z"/></w:rPr></w:pPr>` +
  `<w:${kind} ${A}>${DRAWING_RUN}</w:${kind}></w:p>`

describe('pictureParagraphRevision', () => {
  it('reads a whole-paragraph insertion or deletion of a picture', () => {
    expect(pictureParagraphRevision(pictureParagraph('del'))).toEqual({
      kind: 'del',
      author: 'Authors',
      date: '2026-11-26T00:00:00Z',
      id: '7',
    })
    expect(pictureParagraphRevision(pictureParagraph('ins'))?.kind).toBe('ins')
  })

  it('has none when the mark is not marked or something stays outside the change', () => {
    expect(pictureParagraphRevision(IMAGE_PARAGRAPH_XML)).toBeNull()
    // the runs deleted, the mark kept: not the whole paragraph
    expect(
      pictureParagraphRevision(
        `<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:del ${A}>${DRAWING_RUN}</w:del></w:p>`,
      ),
    ).toBeNull()
    // text outside the deletion
    expect(
      pictureParagraphRevision(
        pictureParagraph('del').replace('</w:p>', '<w:r><w:t>x</w:t></w:r></w:p>'),
      ),
    ).toBeNull()
  })

  it('drops the markers and keeps the content', () => {
    const kept = dropPictureParagraphRevision(pictureParagraph('del'), 'del')
    expect(kept).not.toMatch(/<w:del\b/)
    expect(kept).toContain('<w:drawing>')
    expect(kept).toContain('<w:jc w:val="center"/>')
    expect(kept).not.toContain('<w:rPr></w:rPr>')
  })

  it('makes the parsed picture block a block revision', async () => {
    const floating = (kind: 'ins' | 'del') =>
      pictureParagraph(kind).replace(/wp:inline/g, 'wp:anchor')
    const parsed = await parseDocx(
      await buildDocx({ bodyXml: floating('del') + floating('ins'), withImage: true }),
    )
    const pictures = parsed.blocks.filter((b) => b.type === 'image')
    expect(pictures.map((b) => b.blockRevision?.kind)).toEqual(['del', 'ins'])
  })

  it('reads a picture alone in its line as a changed run under a changed mark, like text', async () => {
    const parsed = await parseDocx(
      await buildDocx({
        bodyXml: pictureParagraph('del') + pictureParagraph('ins'),
        withImage: true,
      }),
    )
    const [deleted, inserted] = parsed.blocks
    expect(lonePictureOf(deleted)).toBeDefined()
    expect(deleted.runs![0].del).toMatchObject({ author: 'Authors', id: '7' })
    expect(deleted.paraMarkDel).toMatchObject({ author: 'Authors', id: '8' })
    expect(deleted.blockRevision).toBeUndefined()
    expect(lonePictureOf(inserted)).toBeDefined()
    expect(inserted.runs![0].ins).toMatchObject({ author: 'Authors', id: '7' })
    expect(inserted.paraMarkIns).toMatchObject({ author: 'Authors', id: '8' })
    expect(inserted.blockRevision).toBeUndefined()
  })
})
