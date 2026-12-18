import { describe, expect, it } from 'vitest'
import { readFile } from 'node:fs/promises'
import { join } from 'node:path'
import JSZip from 'jszip'
import { parseDocx, type Block, type ParsedDocFull } from '@genoffice/docx-engine'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import {
  CHARS_PER_BLOCK,
  HUGE_DOC_REFUSE_WEIGHT,
  LARGE_DOC_READ_ONLY_WEIGHT,
  LITE_DOC_WEIGHT,
  docTextLength,
  docWeight,
  openingTier,
  openTierFor,
} from '../src/renderer/large-document'

describe('openTierFor', () => {
  it('tiers by weight with inclusive lower bounds', () => {
    expect(openTierFor(0)).toBe('normal')
    expect(openTierFor(LITE_DOC_WEIGHT)).toBe('normal')
    expect(openTierFor(LITE_DOC_WEIGHT + 1)).toBe('lite')
    expect(openTierFor(LARGE_DOC_READ_ONLY_WEIGHT)).toBe('lite')
    expect(openTierFor(LARGE_DOC_READ_ONLY_WEIGHT + 1)).toBe('readOnly')
    expect(openTierFor(HUGE_DOC_REFUSE_WEIGHT)).toBe('readOnly')
    expect(openTierFor(HUGE_DOC_REFUSE_WEIGHT + 1)).toBe('refuse')
  })
})

const para = (text: string): Block =>
  ({ id: 'p', type: 'paragraph', docxIndex: null, originalXml: null, runs: [{ text }] }) as Block

const table = (cells: string[][], nested?: Block): Block =>
  ({
    id: 't',
    type: 'table',
    docxIndex: null,
    originalXml: null,
    table: {
      rows: cells.map((row) =>
        row.map((text) => ({
          paras: [text],
          ...(nested ? { nestedTables: [nested.table] } : {}),
        })),
      ),
    },
  }) as unknown as Block

describe('docWeight', () => {
  it('counts blocks plus characters of paragraph runs and table cells, nested tables included', () => {
    const blocks = [para('a'.repeat(220)), table([['bb', 'cc']], table([['dddd']]))]
    expect(docTextLength(blocks)).toBe(220 + 4 + 4 + 4)
    expect(docWeight(blocks)).toBe(2 + Math.round(232 / CHARS_PER_BLOCK))
  })

  it('a long-paragraph document outweighs a short one with more blocks', () => {
    const short = Array.from({ length: 300 }, () => para('x'.repeat(100)))
    const long = Array.from({ length: 100 }, () => para('x'.repeat(700)))
    expect(docWeight(long)).toBeGreaterThan(docWeight(short))
  })
})

describe('opening admission', () => {
  async function compare(bytes: Uint8Array) {
    let preview: ParsedDocFull | undefined
    const parsed = await parseDocx(bytes, {
      async deliverOpening(opening) {
        preview = opening
      },
    })
    expect(preview).toBeDefined()
    return { preview: preview!, parsed }
  }

  it('proves that the frozen document is in the same editable tier before and after building', async () => {
    const fixture = join(__dirname, '../../../benchmarks/docs/fixture-v1.docx')
    const { preview, parsed } = await compare(new Uint8Array(await readFile(fixture)))
    expect(openingTier(preview)).toBe('lite')
    expect(openingTier(preview)).toBe(openTierFor(docWeight(parsed.blocks)))
  })

  it.each([
    [LARGE_DOC_READ_ONLY_WEIGHT + 50, 'readOnly'],
    [HUGE_DOC_REFUSE_WEIGHT + 50, 'refuse'],
  ] as const)(
    'accounts for large content beyond the visible prefix at weight %s',
    async (weight, tier) => {
      const paragraph = (text: string) =>
        '<w:p><w:r><w:t xml:space="preserve">' + text + '</w:t></w:r></w:p>'
      const bytes = await buildDocx({
        bodyXml:
          paragraph('Fictional opening marker.').repeat(40) + paragraph('q'.repeat(weight * 110)),
      })
      const { preview, parsed } = await compare(bytes)
      expect(openTierFor(docWeight(preview.blocks))).toBe('normal')
      expect(openingTier(preview)).toBe(tier)
      expect(openingTier(preview)).toBe(openTierFor(docWeight(parsed.blocks)))
    },
    45_000,
  )

  it('does not use hidden default-style text to prove an editable tier', async () => {
    const paragraph = (text: string) =>
      '<w:p><w:r><w:t xml:space="preserve">' + text + '</w:t></w:r></w:p>'
    const bytes = await buildDocx({
      bodyXml: paragraph('Fictional paragraph.').repeat(40) + paragraph('t'.repeat(500_000)),
    })
    const zip = await JSZip.loadAsync(bytes)
    const path = 'word/styles.xml'
    const styles = await zip.file(path)!.async('string')
    const normal = '<w:name w:val="Normal"/>'
    zip.file(path, styles.replace(normal, normal + '<w:rPr><w:vanish/></w:rPr>'))
    const { preview, parsed } = await compare(await zip.generateAsync({ type: 'uint8array' }))
    expect(openTierFor(docWeight(parsed.blocks))).toBe('normal')
    expect(openingTier(preview)).toBeUndefined()
  })

  it('requires the complete parse when an imported tail has no proved bounds', async () => {
    const paragraph = '<w:p><w:r><w:t xml:space="preserve">Imaginary paragraph.</w:t></w:r></w:p>'
    const bytes = await buildDocx({
      bodyXml:
        paragraph.repeat(48) +
        '<w:p><w:fldSimple w:instr="SEQ inventory"><w:r><w:t>3</w:t></w:r></w:fldSimple></w:p>',
    })
    const { preview } = await compare(bytes)
    expect(openingTier(preview)).toBeUndefined()
  })
})
