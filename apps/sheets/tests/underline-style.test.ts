/**
 * The underline variant survives the file→Univer load (genoffice#2912): a saved
 * `<u val="double">` used to come back as a single underline because every
 * mapping on the read side carried the on/off boolean only. The style load,
 * the rich-document base font, the run mapping and the journal's own run
 * extraction all keep the variant now. The preload's own readers are in on
 * it too: the renderer only ever sees what they let through.
 */
import { readFileSync } from 'node:fs'
import { runInNewContext } from 'node:vm'
import ts from 'typescript'
import { BooleanNumber } from '@univerjs/core'
import { describe, expect, it } from 'vitest'

import type { WorkbookRichRun } from '../src/shared/desktop-api'
import {
  cellFontTextStyle,
  fontTextStyleOf,
  toRichTextDocument,
  toUniverStyle,
} from '../src/renderer/univer-sync'
import { createEditJournal, recordSetRangeValues, toSaveEdits } from '../src/renderer/edit-journal'

// Execute the preload's whitelist readers without starting Electron: the
// rich-run and shape-run parsing must carry (or gracefully degrade) the
// variant before the renderer mappings below ever see a run.
const preloadSource = ts.createSourceFile(
  'preload.ts',
  readFileSync(new URL('../src/preload/index.ts', import.meta.url), 'utf8'),
  ts.ScriptTarget.Latest,
  true,
)
const preloadReader = (helpers: string[], entry: string) => {
  const source = preloadSource.statements
    .filter((node) => ts.isFunctionDeclaration(node) && helpers.includes(node.name?.text ?? ''))
    .map((node) => node.getText(preloadSource))
    .join('\n')
  return runInNewContext(ts.transpile(`${source}\n${entry}`, { target: ts.ScriptTarget.ES2022 }))
}
const parseRichRuns = preloadReader(
  ['parseRichRuns', 'isRecord', 'isOptionalString'],
  'parseRichRuns',
) as (input: unknown) => WorkbookRichRun[]
const parseShapeParagraphs = preloadReader(
  ['parseShapeParagraphs', 'isRecord', 'isOptionalString', 'isOptionalFiniteNumber'],
  'parseShapeParagraphs',
) as (input: unknown) => { runs: { underline?: boolean; underlineStyle?: string }[] }[]

const DOUBLE = { s: BooleanNumber.TRUE, t: 10 }

/** the sidecar wire's required booleans; the tests vary only the font bits */
const base = {
  bold: false,
  italic: false,
  underline: false,
  strikethrough: false,
  wrapText: false,
  diagonalUp: false,
  diagonalDown: false,
} as const

describe('cell style load keeps the underline variant', () => {
  it('maps double and the accounting forms to Univer’s decoration variant', () => {
    expect(toUniverStyle({ ...base, underline: true, underlineStyle: 'double' }).ul).toEqual(DOUBLE)
    expect(
      toUniverStyle({ ...base, underline: true, underlineStyle: 'doubleAccounting' }).ul,
    ).toEqual(DOUBLE)
  })

  it('leaves single without a variant and off without an underline', () => {
    expect(toUniverStyle({ ...base, underline: true }).ul).toEqual({ s: BooleanNumber.TRUE })
    expect(
      toUniverStyle({ ...base, underline: false, underlineStyle: 'double' }).ul,
    ).toBeUndefined()
    expect(toUniverStyle({ ...base, bold: true }).ul).toBeUndefined()
  })

  it('the rich-document base font carries the variant too', () => {
    expect(cellFontTextStyle({ ...base, underline: true, underlineStyle: 'double' }).ul).toEqual(
      DOUBLE,
    )
    expect(cellFontTextStyle({ ...base, underline: true }).ul).toEqual({ s: BooleanNumber.TRUE })
  })

  it('fontTextStyleOf keeps whatever variant the style already carries', () => {
    expect(fontTextStyleOf({ ul: DOUBLE }).ul).toEqual(DOUBLE)
    expect(fontTextStyleOf({ ul: { s: BooleanNumber.TRUE } }).ul).toEqual({
      s: BooleanNumber.TRUE,
    })
    expect(fontTextStyleOf(null).ul).toBeUndefined()
  })
})

describe('rich runs keep the underline variant', () => {
  it('maps a double-underlined run onto Univer’s decoration variant', () => {
    const p = toRichTextDocument('ab', [
      {
        text: 'a',
        bold: false,
        italic: false,
        underline: true,
        underlineStyle: 'double',
        strikethrough: false,
      },
      { text: 'b', bold: false, italic: false, underline: true, strikethrough: false },
    ])
    const ts = p?.body?.textRuns?.map((t) => t.ts)
    expect(ts?.[0]?.ul).toEqual(DOUBLE)
    expect(ts?.[1]?.ul).toEqual({ s: BooleanNumber.TRUE })
  })

  it('the journal extracts the variant from a Univer document and saves it back', () => {
    const journal = createEditJournal()
    recordSetRangeValues(journal, 'sheet-1', {
      0: {
        0: {
          p: {
            body: {
              dataStream: 'ab\r\n',
              textRuns: [
                { st: 0, ed: 1, ts: { ul: DOUBLE } },
                { st: 1, ed: 2, ts: { ul: { s: BooleanNumber.TRUE } } },
              ],
            },
          },
        },
      },
    })
    const edits = toSaveEdits(journal)
    expect(edits[0]?.rich).toEqual([
      {
        text: 'a',
        bold: false,
        italic: false,
        underline: true,
        underlineStyle: 'double',
        strikethrough: false,
      },
      { text: 'b', bold: false, italic: false, underline: true, strikethrough: false },
    ])
  })
})

describe('the preload run readers carry the variant through', () => {
  const run = (underlineStyle?: string) => ({
    text: 'a',
    bold: false,
    italic: false,
    underline: true,
    ...(underlineStyle === undefined ? {} : { underlineStyle }),
    strikethrough: false,
  })

  it('parseRichRuns keeps the OOXML variants beyond single on the run', () => {
    expect(
      parseRichRuns([run('double'), run('singleAccounting'), run('doubleAccounting')]).map(
        (parsed) => parsed.underlineStyle,
      ),
    ).toEqual(['double', 'singleAccounting', 'doubleAccounting'])
    expect(parseRichRuns([run()]).map((parsed) => parsed.underlineStyle)).toEqual([undefined])
  })

  it('a foreign rich-run token degrades to plain single instead of failing the read', () => {
    const [parsed] = parseRichRuns([run('wavy')])
    expect(parsed?.underline).toBe(true)
    expect(parsed?.underlineStyle).toBeUndefined()
  })

  it('the shape run parsing keeps the raw DrawingML token ("dbl") for the renderer', () => {
    const [paragraph] = parseShapeParagraphs([
      { runs: [{ text: 'a', underline: true, underlineStyle: 'dbl' }] },
    ])
    expect(paragraph?.runs[0]?.underline).toBe(true)
    expect(paragraph?.runs[0]?.underlineStyle).toBe('dbl')
  })

  it('a malformed shape token degrades to plain single instead of failing the read', () => {
    const [paragraph] = parseShapeParagraphs([
      { runs: [{ text: 'a', underline: true, underlineStyle: 'x'.repeat(33) }] },
    ])
    expect(paragraph?.runs[0]?.underlineStyle).toBeUndefined()
    expect(paragraph?.runs[0]?.underline).toBe(true)
  })
})
