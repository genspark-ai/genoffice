import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import {
  builtInQuickStyleInfos,
  builtInQuickStyleUpsert,
  listStylesXml,
  parseDocx,
  saveDocx,
  type SaveBlock,
} from '../src'
import { buildDocx } from './helpers/build-docx'

const BODY = '<w:p><w:r><w:t>One</w:t></w:r></w:p><w:p><w:r><w:t>Two</w:t></w:r></w:p>'

async function withoutStyles() {
  const zip = await JSZip.loadAsync(await buildDocx({ bodyXml: BODY }))
  zip.remove('word/styles.xml')
  return parseDocx(await zip.generateAsync({ type: 'uint8array' }))
}
const originals = (parsed: Awaited<ReturnType<typeof withoutStyles>>): SaveBlock[] =>
  parsed.blocks
    .filter((block) => !block.hidden)
    .map(({ docxIndex }) => ({ kind: 'original', docxIndex: docxIndex! }))
const stylesOf = async (bytes: Uint8Array) =>
  (await JSZip.loadAsync(bytes)).file('word/styles.xml')?.async('string')

describe('a built-in style in a package without styles', () => {
  it('unused, leaves the file as it was', async () => {
    const parsed = await withoutStyles()
    expect(await saveDocx(parsed, originals(parsed))).toBe(parsed.internal.originalBytes)
  })

  it('used, is the one style written, and the other text keeps its look', async () => {
    const parsed = await withoutStyles()
    const blocks = originals(parsed)
    blocks[0] = {
      kind: 'generated',
      block: { type: 'heading', level: 1, styleId: 'Heading1', runs: [{ text: 'One' }] },
    }
    const saved = await saveDocx(parsed, blocks, {
      styleUpserts: [builtInQuickStyleUpsert('Heading1', undefined, true)!],
    })
    const written = listStylesXml((await stylesOf(saved))!)
    expect(written.map((s) => [s.styleId, s.name])).toEqual([['Heading1', 'heading 1']])
    expect(written[0]!.basedOn).toBeUndefined()
    const reopened = await parseDocx(saved)
    expect(reopened.docDefaults).toMatchObject(parsed.docDefaults!)
    expect(reopened.docDefaults?.eaThemeSlot).toBeUndefined()
    expect(reopened.blocks[0]).toMatchObject({ type: 'heading', level: 1 })
  })

  it('changed in the session, is not overwritten by a heading that names its level only', async () => {
    const parsed = await withoutStyles()
    const blocks = originals(parsed)
    blocks[0] = { kind: 'generated', block: { type: 'heading', level: 2, runs: [{ text: 'One' }] } }
    const saved = await saveDocx(parsed, blocks, {
      styleUpserts: [
        { ...builtInQuickStyleUpsert('Heading2', undefined, true)!, rPr: { sizeHalfPoints: 60 } },
      ],
    })
    expect((await parseDocx(saved)).styles.get('Heading2')?.display?.sizeHalfPoints).toBe(60)
  })
})

describe('the definition of a built-in style', () => {
  it('stands on the default style the document has', () => {
    const up = builtInQuickStyleUpsert('Heading3', 'a', true)!
    expect(up).toMatchObject({ styleId: 'Heading3', basedOn: 'a', next: 'a' })
    expect(up.sourceXml).toContain('w:val="0F4761" w:themeColor="accent1" w:themeShade="BF"')
    expect(builtInQuickStyleUpsert('Mine', 'a', true)).toBeNull()
  })

  it('without a theme says the colour Word gives it', async () => {
    const up = builtInQuickStyleUpsert('Heading1', undefined, false)!
    expect(up.sourceXml).toContain('<w:color w:val="0F4761"/>')
    expect((await builtInQuickStyleInfos()).get('Heading1')?.display?.color).toBe('0F4761')
  })
})
