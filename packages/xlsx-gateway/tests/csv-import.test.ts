import { describe, expect, it } from 'vitest'
import {
  csvGridShape,
  csvRows,
  decodeCsvBuffer,
  isNumericCell,
  MAX_CSV_COLS,
  MAX_CSV_ROWS,
  parseCsv,
  resolveImportDelimiter,
  sniffDelimiter,
  splitSepDeclaration,
} from '../src/gateway/csv-import'

function utf16leBytes(text: string): Uint8Array {
  const bytes = new Uint8Array(text.length * 2)
  for (let i = 0; i < text.length; i += 1) {
    const code = text.charCodeAt(i)
    bytes[i * 2] = code & 0xff
    bytes[i * 2 + 1] = (code >> 8) & 0xff
  }
  return bytes
}

describe('parseCsv with explicit delimiters', () => {
  it('parses a simple comma grid', () => {
    expect(parseCsv('a,b,c\n1,2,3', ',')).toEqual([
      ['a', 'b', 'c'],
      ['1', '2', '3'],
    ])
  })

  it('parses semicolon and tab grids', () => {
    expect(parseCsv('a;b\n1;2', ';')).toEqual([
      ['a', 'b'],
      ['1', '2'],
    ])
    expect(parseCsv('a\tb\n1\t2', '\t')).toEqual([
      ['a', 'b'],
      ['1', '2'],
    ])
  })

  it('keeps delimiters inside quoted fields', () => {
    expect(parseCsv('"a,b",c\n1,2,3', ',')).toEqual([
      ['a,b', 'c'],
      ['1', '2', '3'],
    ])
  })

  it('unescapes doubled quotes', () => {
    expect(parseCsv('"a""b",c', ',')).toEqual([['a"b', 'c']])
  })

  it('keeps an explicitly quoted empty field as one empty cell', () => {
    // `""` is a real A1 in Excel; a bare blank line is still a dropped row
    expect(parseCsv('""', ',')).toEqual([['']])
    expect(parseCsv('""\n', ',')).toEqual([['']])
    expect(parseCsv('\n', ',')).toEqual([])
    expect(csvGridShape('"",x', ',')).toEqual({ rows: 1, columns: 2 })
  })

  it('keeps line breaks inside quoted fields', () => {
    expect(parseCsv('"a\nb",c\n1,2', ',')).toEqual([
      ['a\nb', 'c'],
      ['1', '2'],
    ])
  })

  it('normalizes a CRLF or lone CR inside a quoted field to one newline', () => {
    expect(parseCsv('"line1\r\nline2",c\n1,2', ',')).toEqual([
      ['line1\nline2', 'c'],
      ['1', '2'],
    ])
    expect(parseCsv('"line1\rline2",c', ',')).toEqual([['line1\nline2', 'c']])
  })

  it('handles CRLF and drops the trailing empty row', () => {
    expect(parseCsv('a,b\r\n1,2\r\n', ',')).toEqual([
      ['a', 'b'],
      ['1', '2'],
    ])
  })

  it('returns an empty grid for empty input', () => {
    expect(parseCsv('', ',')).toEqual([])
  })

  it('strips a sep declaration line before parsing', () => {
    expect(parseCsv('sep=;\na;b\nc;d')).toEqual([
      ['a', 'b'],
      ['c', 'd'],
    ])
  })
})

describe('sniffDelimiter', () => {
  it('picks the most frequent delimiter and favors comma on ties', () => {
    expect(sniffDelimiter('a,b,c\n1,2,3')).toBe(',')
    expect(sniffDelimiter('a;b;c\n1;2;3')).toBe(';')
    expect(sniffDelimiter('a\tb\tc\n1\t2\t3')).toBe('\t')
    expect(sniffDelimiter('plain text without delimiters')).toBe(',')
  })

  it('counts complete records across quoted line breaks and ignores empty lines', () => {
    const text = 'key,notes\r\n\r\n1,"one;two\r\nthree"\r\n2,a;b;c;d;e'
    expect(sniffDelimiter(text)).toBe(',')
    expect(parseCsv(text)[3]).toEqual(['2', 'a;b;c;d;e'])
  })

  it('keeps the frequency fallback for an ambiguous or uneven sample', () => {
    expect(sniffDelimiter('a,b;c\n1,2;3')).toBe(',')
    expect(sniffDelimiter('Title\na;b;c\n1;2;3')).toBe(';')
  })

  it('disregards the partial record at the sample limit', () => {
    const csv = 'id,notes\n1,red;blue;green;yellow\n' + 'x'.repeat(65_536) + ',tail'
    expect(sniffDelimiter(csv)).toBe(',')
  })

  it('ignores delimiters inside quoted fields', () => {
    expect(sniffDelimiter('"a;b",c\n"d;e",f')).toBe(',')
  })

  it('reads an unpaired quote inside a field as text', () => {
    expect(sniffDelimiter('Diagonal (");Price\n24;199\n27;249')).toBe(';')
    expect(sniffDelimiter('Size (")\tStock\n24\t5\n27\t9')).toBe('\t')
    expect(sniffDelimiter('24" monitor;199\nkeyboard, mouse;20\nhub, 4 ports;30')).toBe(';')
    expect(
      sniffDelimiter('24" monitor,"black; matte; new"\n27" monitor,"white; glossy; old"'),
    ).toBe(',')
  })

  it('still ignores delimiters in a quoted field after padding or a BOM', () => {
    expect(sniffDelimiter('1, "a;b;c"\n2, "d;e;f"')).toBe(',')
    expect(sniffDelimiter('\uFEFF"a;b;c",1\n"d;e;f",2')).toBe(',')
  })

  it('still ignores delimiters in a quotation inside a field', () => {
    expect(sniffDelimiter('1,see "a;b;c"\n2,see "d;e;f"')).toBe(',')
    expect(sniffDelimiter('1\tsaid "yes, sure, ok"\n2\tsaid "no, never, bye"')).toBe('\t')
    expect(sniffDelimiter('24", 27";199\n32", 40";299')).toBe(';')
    expect(sniffDelimiter('1\tHe said "yes," and left\n2\tShe said "no," and stayed')).toBe('\t')
    expect(sniffDelimiter('1,<p style="color:red;top:0;">\n2,<p style="color:blue;top:1;">')).toBe(
      ',',
    )
  })

  it('still ignores delimiters after an escaped quote or a line break in a quoted field', () => {
    expect(sniffDelimiter('"24"" a;b;c",1\n"27"" d;e;f",2')).toBe(',')
    expect(sniffDelimiter('"a\nb;c;d",1\n"e\nf;g;h",2')).toBe(',')
  })

  it('honors a sep declaration line', () => {
    expect(sniffDelimiter('sep=;\na,b;c')).toBe(';')
    expect(sniffDelimiter('SEP=,\na;b,c')).toBe(',')
  })
})

describe('splitSepDeclaration', () => {
  it('splits the declaration from the body', () => {
    expect(splitSepDeclaration('sep=;\na;b')).toEqual({ text: 'a;b', delimiter: ';' })
  })

  it('returns the input unchanged without a declaration', () => {
    expect(splitSepDeclaration('a,b\n1,2')).toEqual({ text: 'a,b\n1,2' })
  })
})

describe('resolveImportDelimiter', () => {
  it('uses an explicit sep declaration', () => {
    expect(resolveImportDelimiter('sep=;\na;b\nc;d')).toBe(';')
  })

  it('keeps comma for comma tables', () => {
    expect(resolveImportDelimiter('a,b\n1,2')).toBe(',')
  })

  it('keeps semicolon for a multi-field table', () => {
    expect(resolveImportDelimiter('a;b\n1;2\n3;4')).toBe(';')
  })

  it('splits a semicolon table whose header holds an inch mark', () => {
    const text = 'Diagonal (");Price\n24;199\n27;249'
    expect(parseCsv(text, resolveImportDelimiter(text))).toEqual([
      ['Diagonal (")', 'Price'],
      ['24', '199'],
      ['27', '249'],
    ])
  })

  it('treats prose with stray separators as a single comma column', () => {
    expect(resolveImportDelimiter('Title\nhello; world\njust note')).toBe(',')
  })
})

describe('decodeCsvBuffer', () => {
  it('passes ASCII bytes through', () => {
    const bytes = new TextEncoder().encode('a,b\n1,2')
    expect(decodeCsvBuffer(bytes)).toBe('a,b\n1,2')
  })

  it('strips a UTF-8 BOM', () => {
    const body = new TextEncoder().encode('a,b')
    const bytes = new Uint8Array([0xef, 0xbb, 0xbf, ...body])
    expect(decodeCsvBuffer(bytes)).toBe('a,b')
  })

  it('decodes UTF-16LE with a BOM', () => {
    const bytes = new Uint8Array([0xff, 0xfe, ...utf16leBytes('a,b\n1,2')])
    expect(decodeCsvBuffer(bytes)).toBe('a,b\n1,2')
  })

  it('decodes UTF-16LE without a BOM from the NUL pattern', () => {
    expect(decodeCsvBuffer(utf16leBytes('a,b'))).toBe('a,b')
  })

  it('decodes BOM-less UTF-16 CJK-only text in either byte order', () => {
    const text = Array(6)
      .fill(
        '\u59d3\u540d\u90e8\u95e8\u804c\u4f4d\u5de5\u53f7\u5907\u6ce8\u90ae\u7bb1\u7535\u8bdd\u5730',
      )
      .join('\n')
    const le = utf16leBytes(text)
    const be = new Uint8Array(le.length)
    for (let i = 0; i < le.length; i += 2) {
      be[i] = le[i + 1]!
      be[i + 1] = le[i]!
    }
    expect(decodeCsvBuffer(le)).toBe(text)
    expect(decodeCsvBuffer(be)).toBe(text)
    expect(decodeCsvBuffer(le, 'gb18030')).toBe(text)
  })
})

describe('parseCsv row/col caps', () => {
  it('rejects too many columns, counting the last field of an unterminated row', () => {
    const wide = Array(MAX_CSV_COLS + 1)
      .fill('a')
      .join(',')
    expect(() => parseCsv(wide, ',')).toThrow(/too many columns/)
    expect(parseCsv(Array(MAX_CSV_COLS).fill('a').join(','), ',')[0]).toHaveLength(MAX_CSV_COLS)
  })

  it('accepts normal grids', () => {
    expect(parseCsv('a,b\n1,2', ',')).toHaveLength(2)
  })

  it('exposes row/col caps', () => {
    expect(MAX_CSV_ROWS).toBe(1_048_576)
    expect(MAX_CSV_COLS).toBe(16_384)
  })
})

describe('isNumericCell', () => {
  it('accepts plain decimal numbers', () => {
    expect(isNumericCell('123')).toBe(true)
    expect(isNumericCell('-12.5')).toBe(true)
    expect(isNumericCell('1e10')).toBe(true)
    expect(isNumericCell('0')).toBe(true)
  })

  it('accepts Excel-style bare-dot decimals but keeps a leading plus as text', () => {
    for (const value of ['.5', '1.', '-.5', '-1.', '.5e2']) {
      expect(isNumericCell(value), value).toBe(true)
    }
    for (const value of ['+1', '+86', '.', '-.', '-', '1..5', '.5.']) {
      expect(isNumericCell(value), value).toBe(false)
    }
  })

  it('rejects leading-zero codes so they stay text', () => {
    expect(isNumericCell('007')).toBe(false)
    expect(isNumericCell('0123')).toBe(false)
  })

  it('rejects integers past Excel precision so long ids stay text', () => {
    expect(isNumericCell('123456789012345')).toBe(true)
    expect(isNumericCell('1234567890123456')).toBe(false)
  })

  it('rejects blanks and formatted text', () => {
    expect(isNumericCell('')).toBe(false)
    expect(isNumericCell('12a')).toBe(false)
    expect(isNumericCell('1,000')).toBe(false)
    expect(isNumericCell(' 123')).toBe(false)
  })
})

describe('csvRows', () => {
  it('yields the same rows as the whole-grid parse', () => {
    const csv = 'name,note\n"Doe, John","says ""hi"""\nAlice,"line one\nline two"\n'
    expect([...csvRows(csv, ',')]).toEqual(parseCsv(csv, ','))
  })

  it('drops the empty rows a trailing newline leaves behind', () => {
    expect([...csvRows('a,b\n\n', ',')]).toEqual([['a', 'b']])
    expect([...csvRows('a,b\n\n\nc\n', ',')]).toEqual([['a', 'b'], [''], [''], ['c']])
    expect([...csvRows('a,b\n\nc', ',')]).toEqual([['a', 'b'], [''], ['c']])
  })

  it('enforces the row and column caps while it streams', () => {
    expect(() => [...csvRows('a\n'.repeat(MAX_CSV_ROWS + 1), ',')]).toThrow(/too many rows/)
    expect(() => [...csvRows('a,'.repeat(MAX_CSV_COLS) + 'b', ',')]).toThrow(/too many columns/)
  })
})

describe('csvGridShape', () => {
  it('reports the rows and the columns that carry a value', () => {
    expect(csvGridShape('a,b,c\n1,2,3\n', ',')).toEqual({ rows: 2, columns: 3 })
    // a trailing empty cell does not make the sheet wider
    expect(csvGridShape('a,b,\n1,2,\n', ',')).toEqual({ rows: 2, columns: 2 })
    expect(csvGridShape('', ',')).toEqual({ rows: 0, columns: 1 })
  })
})
