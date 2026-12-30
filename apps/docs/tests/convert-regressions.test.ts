import { describe, expect, it } from 'vitest'
import type { Block, GeneratedBlock, SectionInfo, TableModel } from '@genoffice/docx-engine'
import {
  blocksToPmDoc,
  capTableRowHeights,
  inlineToRuns,
  pmDocToSavePlan,
  pmNodeToGeneratedBlock,
  runsToInline,
  signatureOfBlock,
  signatureOfGenerated,
  tableModelToPmNode,
  textboxParaSignature,
  type PmNode,
} from '../src/renderer/editor/convert'

describe('inlineToRuns hard break after atomic runs', () => {
  it('does not append the break char to a footnote reference run', () => {
    const inline: PmNode[] = [
      { type: 'text', text: 'before' },
      { type: 'docNoteRef', attrs: { kind: 'footnote', id: '3', num: 3 } },
      { type: 'hardBreak' },
      { type: 'text', text: 'after' },
    ]
    const runs = inlineToRuns(inline)
    const refRun = runs.find((r) => r.noteRef)
    expect(refRun?.text).toBe('3')
    expect(runs.map((r) => r.text).join('')).toBe('before3\nafter')
  })

  it('does not append the break char to an inline math run', () => {
    const inline: PmNode[] = [
      { type: 'docInlineMath', attrs: { omml: '<m:oMath/>', text: 'x' } },
      { type: 'hardBreak', attrs: { pageBreak: true } },
    ]
    const runs = inlineToRuns(inline)
    expect(runs[0]).toEqual({ text: 'x', math: { omml: '<m:oMath/>' } })
    expect(runs[1]).toEqual({ text: '\f' })
  })
})

describe('Zotero field conversion', () => {
  it('preserves one field id and its cross-paragraph boundaries', () => {
    const instruction = 'ADDIN ZOTERO_BIBL {} CSL_BIBLIOGRAPHY'
    const parts = ['begin', 'inside', 'end'] as const
    const inline = parts.map(
      (part, index) =>
        runsToInline([
          {
            text: `Reference ${index + 1}`,
            instrField: instruction,
            zoteroFieldId: 17,
            zoteroFieldPart: part,
          },
        ])[0],
    )

    const marks = inline.map((node) => node.marks?.find((mark) => mark.type === 'instrField'))
    expect(marks.map((mark) => mark?.attrs?.fieldId)).toEqual([17, 17, 17])
    expect(marks.map((mark) => mark?.attrs?.fieldPart)).toEqual(parts)

    const runs = inline.map((node) => inlineToRuns([node])[0])
    expect(runs.map((run) => run.zoteroFieldId)).toEqual([17, 17, 17])
    expect(runs.map((run) => run.zoteroFieldPart)).toEqual(parts)
  })
})

describe('runsToInline image runs', () => {
  it('keeps sibling w:t text on a run that also carries a drawing', () => {
    const runs = [
      {
        text: 'caption',
        bold: true,
        image: { dataUrl: 'data:image/png;base64,QUJD', xml: '<w:drawing/>', widthPx: 96 },
      },
    ]
    const inline = runsToInline(runs)
    // generate.ts writes the text before the drawing, so the editor mirrors it
    expect(inline).toEqual([
      { type: 'text', text: 'caption', marks: [{ type: 'bold' }] },
      {
        type: 'docInlineImage',
        marks: [{ type: 'bold' }],
        attrs: {
          dataUrl: 'data:image/png;base64,QUJD',
          vector: null,
          widthPx: 96,
          heightPx: null,
          xml: '<w:drawing/>',
          wrap: null,
          offsetXEmu: null,
          offsetYEmu: null,
          relV: null,
          relH: null,
          posH: null,
          posV: null,
          wrapDistTopEmu: null,
          wrapDistBottomEmu: null,
          wrapDistLeftEmu: null,
          wrapDistRightEmu: null,
          border: null,
          lineCenterV: false,
          link: null,
          hlink: null,
          hlinkWas: null,
          rotDeg: null,
          flipH: false,
          flipV: false,
          zOrder: null,
          zOrderWas: null,
          zNormalized: false,
          layers: null,
          effects: null,
          fillRect: null,
          effectTopPx: null,
          effectBottomPx: null,
          lineFont: null,
          lineFontEastAsia: null,
          lineSizeHalfPoints: null,
          metafile: false,
          rule: null,
          rawRPr: null,
        },
      },
    ])
  })

  it('round-trips a textbox image run without changing its signature', () => {
    const para = {
      runs: [
        { text: 'tick ' },
        { text: '', image: { dataUrl: 'data:image/png;base64,QUJD', xml: '<w:drawing/>' } },
      ],
    }
    const roundtripped = { runs: inlineToRuns(runsToInline(para.runs)) }
    expect(textboxParaSignature(roundtripped)).toBe(textboxParaSignature(para))
    // deleting the image must surface as a change even when the text is intact
    const dropped = { runs: [{ text: 'tick ' }] }
    expect(textboxParaSignature(dropped)).not.toBe(textboxParaSignature(para))
  })

  it('emits only the image atom for a text-less drawing run', () => {
    const inline = runsToInline([
      { text: '', image: { dataUrl: 'data:image/png;base64,QUJD', xml: '<w:drawing/>' } },
    ])
    expect(inline).toEqual([
      {
        type: 'docInlineImage',
        attrs: {
          dataUrl: 'data:image/png;base64,QUJD',
          vector: null,
          widthPx: null,
          heightPx: null,
          xml: '<w:drawing/>',
          wrap: null,
          offsetXEmu: null,
          offsetYEmu: null,
          relV: null,
          relH: null,
          posH: null,
          posV: null,
          wrapDistTopEmu: null,
          wrapDistBottomEmu: null,
          wrapDistLeftEmu: null,
          wrapDistRightEmu: null,
          border: null,
          lineCenterV: false,
          link: null,
          hlink: null,
          hlinkWas: null,
          rotDeg: null,
          flipH: false,
          flipV: false,
          zOrder: null,
          zOrderWas: null,
          zNormalized: false,
          layers: null,
          effects: null,
          fillRect: null,
          effectTopPx: null,
          effectBottomPx: null,
          lineFont: null,
          lineFontEastAsia: null,
          lineSizeHalfPoints: null,
          metafile: false,
          rule: null,
          rawRPr: null,
        },
      },
    ])
  })
})

describe('paragraph format signatures', () => {
  const base: Block = {
    id: 'b0',
    type: 'paragraph',
    docxIndex: 0,
    originalXml: '<w:p/>',
    runs: [{ text: 'a' }],
  }

  it('detects lineRule/lineRawTwips differences', () => {
    const generated: GeneratedBlock = { type: 'paragraph', runs: [{ text: 'a' }] }
    const withRule = signatureOfBlock({
      ...base,
      format: { lineRule: 'exact', lineRawTwips: 480 },
    })
    const without = signatureOfGenerated(generated)
    expect(withRule).not.toBe(without)
    const matching = signatureOfGenerated({
      ...generated,
      format: { lineRule: 'exact', lineRawTwips: 480 },
    })
    expect(withRule).toBe(matching)
  })

  it('detects bidi differences', () => {
    const ltr = signatureOfBlock(base)
    const rtl = signatureOfBlock({ ...base, format: { bidi: true } })
    expect(ltr).not.toBe(rtl)
  })

  it('keeps a bare <w:br/> run between formatted runs its own run (genoffice#524)', () => {
    const runs = [
      { text: 'First line', bold: true },
      { text: '\n' },
      { text: 'Second line', bold: true },
    ]
    const roundtripped = inlineToRuns(runsToInline(runs))
    expect(roundtripped).toEqual(runs)
    expect(signatureOfGenerated({ type: 'paragraph', runs: roundtripped })).toBe(
      signatureOfBlock({ ...base, runs }),
    )
  })

  it('still folds a bare break into a plain neighbour', () => {
    expect(inlineToRuns(runsToInline([{ text: 'a' }, { text: '\n' }, { text: 'b' }]))).toEqual([
      { text: 'a\nb' },
    ])
  })
})

describe('pasted copy of an anchored protected block', () => {
  it('materializes a duplicated image from its preview bytes instead of dropping it', () => {
    const block: Block = {
      id: 'b0',
      type: 'image',
      docxIndex: 0,
      originalXml: '<w:p><w:r><w:drawing/></w:r></w:p>',
      imageDataUrl: 'data:image/png;base64,QUJD',
      imageWidthPx: 120,
      imageHeightPx: 80,
    }
    const doc = blocksToPmDoc([block])
    doc.content!.push(doc.content![0])
    const plan = pmDocToSavePlan(doc, [block])
    expect(plan.saveBlocks).toHaveLength(2)
    expect(plan.saveBlocks[0]).toEqual({ kind: 'original', docxIndex: 0 })
    expect(plan.saveBlocks[1]).toEqual({
      kind: 'image',
      image: { base64: 'QUJD', mime: 'image/png', widthPx: 120, heightPx: 80 },
    })
  })

  it('clones originalXml for a duplicated passthrough, stripping bookmark/comment anchors', () => {
    const block: Block = {
      id: 'b0',
      type: 'passthrough',
      docxIndex: 0,
      originalXml:
        '<w:p><w:bookmarkStart w:id="1" w:name="bm"/><w:r><w:t>x</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>',
    }
    const doc = blocksToPmDoc([block])
    doc.content!.push(doc.content![0])
    const plan = pmDocToSavePlan(doc, [block])
    expect(plan.saveBlocks[0]).toEqual({ kind: 'original', docxIndex: 0 })
    const copy = plan.saveBlocks[1]
    if (copy.kind !== 'xml') throw new Error(`expected xml, got ${copy.kind}`)
    expect(copy.xml).toBe('<w:p><w:r><w:t>x</w:t></w:r></w:p>')
  })
})

describe('split twin bookmark/comment anchors', () => {
  it('emits bookmarks and comment endpoints only on the anchor, not the twin', () => {
    const block: Block = {
      id: 'b0',
      type: 'paragraph',
      docxIndex: 0,
      originalXml: '<w:p/>',
      runs: [{ text: 'hello world' }],
      bookmarks: ['bm'],
      hiddenBookmarks: ['_Toc1'],
      commentStarts: ['7'],
      commentEnds: ['7'],
    }
    const node = blocksToPmDoc([block]).content![0]
    const doc: PmNode = {
      type: 'doc',
      content: [
        { ...node, content: [{ type: 'text', text: 'hello ' }] },
        { ...node, content: [{ type: 'text', text: 'world' }] },
      ],
    }
    const plan = pmDocToSavePlan(doc, [block])
    const [anchor, twin] = plan.saveBlocks
    if (anchor.kind !== 'generated' || twin.kind !== 'generated') {
      throw new Error('expected two generated blocks')
    }
    expect(anchor.block.bookmarks).toEqual(['bm'])
    expect(anchor.block.commentEnds).toEqual(['7'])
    expect(twin.block.bookmarks).toBeUndefined()
    expect(twin.block.hiddenBookmarks).toBeUndefined()
    expect(twin.block.commentStarts).toBeUndefined()
    expect(twin.block.commentEnds).toBeUndefined()
  })
})

describe('section row-height cap (declared trHeight taller than a page)', () => {
  const section = (firstBlockIndex: number, lastBlockIndex: number): SectionInfo => ({
    settings: {
      pageWidth: 12240,
      pageHeight: 15840,
      orientation: 'portrait',
      marginTop: 1440,
      marginRight: 1800,
      marginBottom: 1440,
      marginLeft: 1800,
      pageBorder: false,
      columns: 1,
    },
    startType: 'nextPage',
    firstBlockIndex,
    lastBlockIndex,
    sectPrXml: '',
    titlePg: false,
    headerRefs: {},
    footerRefs: {},
  })
  const tableBlock: Block = {
    id: 'b0',
    type: 'table',
    docxIndex: 0,
    originalXml: '<w:tbl/>',
    table: {
      rows: [[{ paras: ['x'] }], [{ paras: ['y'] }]],
      rowHeightsTwips: [31680, 500],
      rowHeightRules: ['atLeast', 'atLeast'],
    },
  }

  it('caps declared row heights at one page of section content', () => {
    const doc = blocksToPmDoc([tableBlock], [section(0, 0)])
    const rows = doc.content![0].content!
    // 15840 - 1440 - 1440
    expect(rows[0].attrs!.heightTwips).toBe(12960)
    expect(rows[1].attrs!.heightTwips).toBe(500)
  })

  it('leaves heights unchanged without section info', () => {
    const doc = blocksToPmDoc([tableBlock])
    expect(doc.content![0].content![0].attrs!.heightTwips).toBe(31680)
  })

  it('capTableRowHeights recurses into nested tables and is identity below the cap', () => {
    const nested: TableModel = { rows: [[{ paras: ['n'] }]], rowHeightsTwips: [20000] }
    const model: TableModel = {
      rows: [[{ paras: ['x'], nestedTables: [nested] }]],
      rowHeightsTwips: [31680],
    }
    const capped = capTableRowHeights(model, 12960)
    expect(capped.rowHeightsTwips).toEqual([12960])
    expect(capped.rows[0][0].nestedTables![0].rowHeightsTwips).toEqual([12960])
    expect(capTableRowHeights(model, 40000)).toBe(model)
  })
})

describe('oversize floating tables (w:tblpPr) lose the float', () => {
  const row = [{ paras: ['x'] }]

  it('a table taller than a page flows instead of floating', () => {
    const model: TableModel = { rows: Array.from({ length: 60 }, () => row), floatSide: 'left' }
    expect(tableModelToPmNode(model).attrs!.tblFloat).toBeNull()
  })

  it('a small floating table keeps its side', () => {
    const model: TableModel = { rows: [row, row], floatSide: 'right' }
    expect(tableModelToPmNode(model).attrs!.tblFloat).toBe('right')
  })

  it('declared row heights count toward the overflow estimate', () => {
    const model: TableModel = { rows: [row], rowHeightsTwips: [20000], floatSide: 'left' }
    expect(tableModelToPmNode(model).attrs!.tblFloat).toBeNull()
  })

  it('a text-anchored float at least as wide as the text column flows inline', () => {
    const model: TableModel = {
      rows: [row, row],
      colWidthsTwips: [6000, 6000],
      floatSide: 'left',
      floatPos: { xTwips: 300, yTwips: 0, horzAnchor: 'page', vertAnchor: 'text' },
    }
    const node = tableModelToPmNode(model, null, null, null, 10210, 10069, 11910)
    expect(node.attrs!.tblFloat).toBeNull()
    expect(node.attrs!.tblFloatSuppressed).toBe(true)
  })

  it('a single-row text-anchored float leaving under 1in beside it flows inline', () => {
    const model: TableModel = {
      rows: [row],
      colWidthsTwips: [9074],
      floatSide: 'left',
      floatPos: {
        xTwips: 0,
        yTwips: -27,
        horzAnchor: 'margin',
        vertAnchor: 'text',
        distanceTwips: { left: 180, right: 180 },
      },
    }
    const node = tableModelToPmNode(model, null, null, null, 10390, 10390, 11910)
    expect(node.attrs!.tblFloat).toBeNull()
    expect(node.attrs!.tblFloatSuppressed).toBe(true)
  })

  it('a narrow-room text-anchored float stays wrapped when nothing beside it has words', () => {
    const model: TableModel = {
      rows: [row],
      colWidthsTwips: [9074],
      floatSide: 'left',
      floatPos: { xTwips: 0, yTwips: -27, horzAnchor: 'margin', vertAnchor: 'text' },
    }
    const para = (text: string): Block => ({
      id: 'p',
      type: 'paragraph',
      docxIndex: 1,
      originalXml: '<w:p/>',
      runs: [{ text }],
    })
    const picture = (imageWidthPx: number): Block => ({
      id: 'i',
      type: 'image',
      docxIndex: 2,
      originalXml: '<w:p/>',
      imageWidthPx,
    })
    const nextTable: Block = { id: 't', type: 'table', docxIndex: 3, originalXml: '<w:tbl/>' }
    const floating: Block = {
      ...nextTable,
      table: {
        rows: [row],
        floatSide: 'left',
        floatPos: { xTwips: 0, yTwips: 7840, vertAnchor: 'page' },
      },
    }
    const convert = (followers: Block[]) =>
      tableModelToPmNode(model, null, null, null, 10390, 10390, 11910, false, undefined, followers)
    // blank lines and a 15px icon fit the 1316-twip room up to the next table
    expect(convert([para(''), para(' '), picture(15), nextTable]).attrs!.tblFloat).toBe('left')
    // a floating table in between is no flow stop (the icon still wraps)
    expect(convert([para(''), floating, para(''), picture(15), nextTable]).attrs!.tblFloat).toBe(
      'left',
    )
    // a word or a wide picture beside it flows the table inline as before,
    // and so do blank lines alone (nothing visible sits beside the float)
    expect(convert([para(''), para('text'), picture(15), nextTable]).attrs!.tblFloat).toBeNull()
    expect(convert([picture(200), nextTable]).attrs!.tblFloat).toBeNull()
    expect(convert([para(''), para(' '), nextTable]).attrs!.tblFloat).toBeNull()
    expect(convert([]).attrs!.tblFloat).toBeNull()
  })

  it('a column-wide text-anchored float with a 1-twip w:tblpY flows inline at its w:tblpX (probe 2026-11-26)', () => {
    const convert = (yTwips: number, followers: Block[]) =>
      tableModelToPmNode(
        {
          rows: [row, row],
          colWidthsTwips: [2386, 6640],
          floatSide: 'left',
          floatPos: {
            xTwips: 180,
            yTwips,
            vertAnchor: 'text',
            distanceTwips: { left: 180, right: 180 },
          },
        },
        null,
        null,
        null,
        9026,
        9026,
        11906,
        false,
        undefined,
        followers,
      )
    const blank = { type: 'paragraph', runs: [{ text: '' }] } as Block
    const text = { type: 'paragraph', runs: [{ text: 'after' }] } as Block
    // no band above the table: the empty anchor line and the text follow it like an in-flow table
    const node = convert(1, [blank, text])
    expect(node.attrs!.tblFloatSuppressed).toBe(true)
    expect(node.attrs!.tblFloatXTwips).toBe(180)
    // a band of a line or more still hosts the anchor's lines above the float
    expect(convert(300, [blank, text]).attrs!.tblFloat).toBe('left')
  })

  it('a 1-twip w:tblpY float with word room beside it, or placed by a keyword, keeps floating (truths L853)', () => {
    const convert = (grid: number, xSpec?: 'center') =>
      tableModelToPmNode(
        {
          rows: [row, row],
          colWidthsTwips: [grid],
          floatSide: 'left',
          floatPos: {
            xTwips: 0,
            yTwips: 1,
            vertAnchor: 'text',
            horzAnchor: 'margin',
            xSpec,
            distanceTwips: { right: 180 },
          },
        },
        null,
        null,
        null,
        10080,
        10080,
        12240,
        false,
        undefined,
        [{ type: 'paragraph', runs: [{ text: 'a longer word' }] } as Block],
      )
    // 39pt of room: Word sets a fitting first word beside the table
    expect(convert(9120).attrs!.tblFloat).toBe('left')
    expect(convert(9600).attrs!.tblFloatSuppressed).toBe(true)
    expect(convert(11000, 'center').attrs!.tblFloat).toBe('left')
  })

  it('a text-anchored float with at least 1in beside it keeps floating', () => {
    const model: TableModel = {
      rows: [row, row],
      colWidthsTwips: [8700],
      floatSide: 'left',
      floatPos: { xTwips: 0, yTwips: 0, horzAnchor: 'margin', vertAnchor: 'text' },
    }
    const node = tableModelToPmNode(model, null, null, null, 10390, 10390, 11910)
    expect(node.attrs!.tblFloat).toBe('left')
    expect(node.attrs!.tblFloatSuppressed).toBe(false)
  })

  it('a page-anchored full-width float keeps floating', () => {
    const model: TableModel = {
      rows: [row, row],
      colWidthsTwips: [6000, 6000],
      floatSide: 'left',
      floatPos: { xTwips: 300, yTwips: 400, horzAnchor: 'page', vertAnchor: 'page' },
    }
    const node = tableModelToPmNode(model, null, null, null, 10210, 10069, 11910)
    expect(node.attrs!.tblFloat).toBe('left')
  })

  it('a full-width float positioned mid-page keeps its clamped-float rendering', () => {
    const model: TableModel = {
      rows: [row, row],
      colWidthsTwips: [6000, 6000],
      floatSide: 'left',
      floatPos: { xTwips: 4000, yTwips: 200, horzAnchor: 'page', vertAnchor: 'text' },
    }
    const node = tableModelToPmNode(model, null, null, null, 10210, 10069, 11910)
    expect(node.attrs!.tblFloat).toBe('left')
  })

  it('a narrow text-anchored float keeps floating', () => {
    const model: TableModel = {
      rows: [row, row],
      colWidthsTwips: [3000],
      floatSide: 'right',
      floatPos: { xTwips: 300, yTwips: 0, horzAnchor: 'margin', vertAnchor: 'text' },
    }
    const node = tableModelToPmNode(model, null, null, null, 10210, 10069, 11910)
    expect(node.attrs!.tblFloat).toBe('right')
  })
})

describe('run character shading (w:shd) mark mapping', () => {
  it('round-trips run.shading through the docTextStyle mark alongside highlight', () => {
    const inline = runsToInline([{ text: 'badge', shading: 'FFC000', highlight: 'yellow' }])
    const mark = inline[0].marks?.find((m) => m.type === 'docTextStyle')
    expect(mark?.attrs?.shading).toBe('FFC000')
    expect(mark?.attrs?.highlight).toBe('yellow')
    const runs = inlineToRuns(inline)
    expect(runs[0].shading).toBe('FFC000')
    expect(runs[0].highlight).toBe('yellow')
  })
})

describe('paragraph border color/width round trip', () => {
  const raw =
    '<w:p><w:pPr><w:pBdr>' +
    '<w:bottom w:val="single" w:sz="18" w:space="1" w:color="4472C4"/>' +
    '</w:pBdr></w:pPr><w:r><w:t>x</w:t></w:r></w:p>'
  const block: Block = {
    id: 'b0',
    type: 'paragraph',
    docxIndex: 0,
    originalXml: raw,
    rawPPr:
      '<w:pPr><w:pBdr><w:bottom w:val="single" w:sz="18" w:space="1" w:color="4472C4"/></w:pBdr></w:pPr>',
    runs: [{ text: 'x' }],
    // the parser keeps a declared positive w:space as spacePt (an omitted/0 one stays undeclared)
    format: { borders: 'b', borderLines: { b: { color: '4472C4', szPt: 2.25, spacePt: 1 } } },
  }

  it('borderLines survive PM attrs and do not dirty the block', () => {
    const doc = blocksToPmDoc([block])
    expect(doc.content?.[0].attrs?.borderLines).toBe(
      JSON.stringify({ b: { color: '4472C4', szPt: 2.25, spacePt: 1 } }),
    )
    const plan = pmDocToSavePlan(doc, [block])
    expect(plan.changedCount).toBe(0)
    expect(plan.saveBlocks[0]).toEqual({ kind: 'original', docxIndex: 0 })
  })

  it('keeps borderLines in the regenerated format after an unrelated edit', () => {
    const node = blocksToPmDoc([block]).content![0]
    const doc: PmNode = {
      type: 'doc',
      content: [{ ...node, attrs: { ...node.attrs, align: 'center' } }],
    }
    const plan = pmDocToSavePlan(doc, [block])
    const saved = plan.saveBlocks[0]
    if (saved.kind !== 'generated') throw new Error(`expected generated, got ${saved.kind}`)
    expect(saved.block.format?.borderLines).toEqual({
      b: { color: '4472C4', szPt: 2.25, spacePt: 1 },
    })
    expect(saved.block.rawPPr).toContain(
      '<w:bottom w:val="single" w:sz="18" w:space="1" w:color="4472C4"/>',
    )
  })
})

describe('empty paragraph line size attr', () => {
  const block: Block = {
    id: 'b0',
    type: 'paragraph',
    docxIndex: 0,
    originalXml: '<w:p><w:pPr><w:rPr><w:sz w:val="2"/></w:rPr></w:pPr></w:p>',
    runs: [],
    format: { emptyRunSizeHalfPoints: 2 },
  }

  it('carries emptyRunSizeHalfPoints into PM attrs and does not dirty the block', () => {
    const doc = blocksToPmDoc([block])
    expect(doc.content?.[0].attrs?.emptyRunSize).toBe(2)
    const plan = pmDocToSavePlan(doc, [block])
    expect(plan.changedCount).toBe(0)
    expect(plan.saveBlocks[0]).toEqual({ kind: 'original', docxIndex: 0 })
  })

  it('keeps the size in the regenerated format after an unrelated edit', () => {
    const node = blocksToPmDoc([block]).content![0]
    const doc: PmNode = {
      type: 'doc',
      content: [{ ...node, attrs: { ...node.attrs, align: 'center' } }],
    }
    const plan = pmDocToSavePlan(doc, [block])
    const saved = plan.saveBlocks[0]
    if (saved.kind !== 'generated') throw new Error(`expected generated, got ${saved.kind}`)
    expect(saved.block.format?.emptyRunSizeHalfPoints).toBe(2)
  })
})

describe('paragraph direction inference (run w:rtl / RTL script, no w:bidi)', () => {
  const paraBlock = (over: Partial<Block>): Block => ({
    id: 'b0',
    type: 'paragraph',
    docxIndex: 0,
    originalXml: '<w:p/>',
    ...over,
  })
  const rtlBlock = paraBlock({
    runs: [{ text: 'مرحبا بالعالم', rtl: true }],
    format: { align: 'right' },
  })

  it('sets the render-only bidiInferred attr and keeps the visual alignment', () => {
    const doc = blocksToPmDoc([rtlBlock])
    expect(doc.content?.[0].attrs).toMatchObject({
      bidi: false,
      bidiInferred: true,
      align: 'right',
    })
  })

  it('infers from a first strong RTL character without run flags', () => {
    const doc = blocksToPmDoc([paraBlock({ runs: [{ text: '123 שלום' }] })])
    expect(doc.content?.[0].attrs?.bidiInferred).toBe(true)
  })

  it('lets run w:rtl decide only weak-only text', () => {
    const weak = blocksToPmDoc([paraBlock({ runs: [{ text: '42 —', rtl: true }] })])
    expect(weak.content?.[0].attrs?.bidiInferred).toBe(true)
    // first strong char is Latin: an embedded rtl run must not flip the base direction
    const mixed = blocksToPmDoc([
      paraBlock({ runs: [{ text: 'He said ' }, { text: 'مرحبا', rtl: true }] }),
    ])
    expect(mixed.content?.[0].attrs?.bidiInferred).toBe(false)
  })

  it('does not infer for LTR text or explicitly bidi paragraphs', () => {
    const ltr = blocksToPmDoc([paraBlock({ runs: [{ text: 'Hello' }] })])
    expect(ltr.content?.[0].attrs?.bidiInferred).toBe(false)
    const explicit = blocksToPmDoc([{ ...rtlBlock, format: { bidi: true, align: 'right' } }])
    expect(explicit.content?.[0].attrs).toMatchObject({ bidi: true, bidiInferred: false })
  })

  it('never writes the inference back: block stays original, regenerated format has no bidi', () => {
    const doc = blocksToPmDoc([rtlBlock])
    const plan = pmDocToSavePlan(doc, [rtlBlock])
    expect(plan.changedCount).toBe(0)
    expect(plan.saveBlocks[0]).toEqual({ kind: 'original', docxIndex: 0 })
    expect(pmNodeToGeneratedBlock(doc.content![0]).format?.bidi).toBeUndefined()
  })
})

describe('protected block pageBreakBefore', () => {
  it('carries the anchor paragraph flag onto the docProtected node', () => {
    const block = {
      id: 'b1',
      docxIndex: 1,
      type: 'image',
      label: 'Image',
      imageDataUrl: 'data:image/png;base64,AA==',
      format: { pageBreakBefore: true },
    } as unknown as Block
    const doc = blocksToPmDoc([block])
    expect(doc.content?.[0]?.type).toBe('docProtected')
    expect(doc.content?.[0]?.attrs?.pageBreakBefore).toBe(true)
  })
})

describe('centred floating table wider than the column (w:tblpXSpec="center")', () => {
  const section: SectionInfo = {
    settings: {
      pageWidth: 12240,
      pageHeight: 15840,
      orientation: 'portrait',
      marginTop: 1440,
      marginRight: 1440,
      marginBottom: 1440,
      marginLeft: 1440,
      pageBorder: false,
      columns: 1,
    },
    startType: 'nextPage',
    firstBlockIndex: 0,
    lastBlockIndex: 0,
    sectPrXml: '',
    titlePg: false,
    headerRefs: {},
    footerRefs: {},
  }
  const block: Block = {
    id: 'b0',
    type: 'table',
    docxIndex: 0,
    originalXml: '<w:tbl/>',
    table: {
      rows: [
        [{ paras: ['a'] }, { paras: ['b'] }],
        [{ paras: ['c'] }, { paras: ['d'] }],
      ],
      colWidthsTwips: [4000, 6850],
      floatSide: 'left',
      floatPos: {
        xTwips: 0,
        yTwips: 635,
        horzAnchor: 'margin',
        vertAnchor: 'text',
        xSpec: 'center',
      },
    },
  }

  it('keeps the declared width (Word centres it on the margin box, overhanging both sides)', () => {
    const node = blocksToPmDoc([block], [section]).content![0]
    expect(node.attrs!.widthPx).toBe(724)
  })

  it('a short table hung below its anchor stays a float so the anchor lines fill the band', () => {
    const node = blocksToPmDoc([block], [section]).content![0]
    expect(node.attrs!.tblFloat).toBe('left')
    expect(node.attrs!.tblFloatSuppressed).toBe(false)
    // without the offset the same over-wide text-anchored float still flows inline
    const flush: Block = {
      ...block,
      table: { ...block.table!, floatPos: { ...block.table!.floatPos!, yTwips: 0 } },
    }
    expect(blocksToPmDoc([flush], [section]).content![0].attrs!.tblFloatSuppressed).toBe(true)
  })
})
