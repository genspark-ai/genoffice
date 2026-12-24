import { describe, expect, it } from 'vitest'

import {
  applyPageSetupState,
  applyPrintAreas,
  buildHeaderFooterXml,
  PageSetupError,
} from '@genoffice/xlsx-gateway/gateway/xlsx-page-setup'
import {
  createEditJournal,
  recordPageSetup,
  recordStructuralOp,
  toSavePageSetupStates,
} from '../src/renderer/edit-journal'

const BARE = '<worksheet><sheetData/></worksheet>'
const WITH_VIEW =
  '<worksheet><sheetViews><sheetView workbookViewId="0"/></sheetViews>' + '<sheetData/></worksheet>'

describe('applyPageSetupState', () => {
  it('creates pageSetup with orientation and paper size before </worksheet>', () => {
    const xml = applyPageSetupState(BARE, {
      sheetName: 'Sheet1',
      orientation: 'landscape',
      paperSize: 9,
    })
    expect(xml).toBe(
      '<worksheet><sheetData/>' + '<pageSetup orientation="landscape" paperSize="9"/></worksheet>',
    )
  })

  it('merges attributes into an existing pageSetup, keeping the rest', () => {
    const xml =
      '<worksheet><sheetData/>' +
      '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>' +
      '<pageSetup paperSize="1" orientation="portrait" r:id="rId1"/></worksheet>'
    const patched = applyPageSetupState(xml, { sheetName: 'S', orientation: 'landscape' })
    expect(patched).toContain('<pageSetup paperSize="1" orientation="landscape" r:id="rId1"/>')
    expect(patched).toContain('<pageMargins left="0.7"')
  })

  it('inserts pageSetup before headerFooter to keep schema order', () => {
    const xml =
      '<worksheet><sheetData/><headerFooter><oddHeader>x</oddHeader></headerFooter>' +
      '</worksheet>'
    const patched = applyPageSetupState(xml, { sheetName: 'S', orientation: 'portrait' })
    expect(patched.indexOf('<pageSetup')).toBeLessThan(patched.indexOf('<headerFooter'))
  })

  it('writes margin presets as a complete pageMargins element', () => {
    const xml = applyPageSetupState(BARE, { sheetName: 'S', margins: 'narrow' })
    expect(xml).toContain(
      '<pageMargins left="0.25" right="0.25" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>',
    )
  })

  it('writes custom margins and header/footer distances', () => {
    const margins = { left: 0.5, right: 0.6, top: 1.25, bottom: 1.5, header: 0.2, footer: 0.4 }
    expect(applyPageSetupState(BARE, { sheetName: 'S', margins })).toContain(
      '<pageMargins left="0.5" right="0.6" top="1.25" bottom="1.5" header="0.2" footer="0.4"/>',
    )
  })

  it('replaces the six values of an existing pageMargins in place', () => {
    const xml =
      '<worksheet><sheetData/>' +
      '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>' +
      '<pageSetup orientation="landscape"/></worksheet>'
    const patched = applyPageSetupState(xml, {
      sheetName: 'S',
      margins: { left: 0, right: 3, top: 0.7875, bottom: 1, header: 0.5, footer: 0.25 },
    })
    expect(patched).toContain(
      '<pageMargins left="0" right="3" top="0.7875" bottom="1" header="0.5" footer="0.25"/>',
    )
    expect(patched.match(/<pageMargins\b/g)).toHaveLength(1)
    expect(patched).toContain('<pageSetup orientation="landscape"/>')
  })

  it('refuses a margin outside 0-3in instead of writing it', () => {
    const base = { left: 1, right: 1, top: 1, bottom: 1, header: 0.5, footer: 0.5 }
    for (const bad of [-0.1, 3.5, Number.NaN]) {
      expect(() =>
        applyPageSetupState(BARE, { sheetName: 'S', margins: { ...base, footer: bad } }),
      ).toThrow(PageSetupError)
    }
  })

  it('orders printOptions before an existing pageMargins', () => {
    const xml = applyPageSetupState(
      applyPageSetupState(BARE, { sheetName: 'S', margins: 'wide' }),
      { sheetName: 'S', printGridlines: true, printHeadings: true },
    )
    expect(xml).toContain('<printOptions gridLines="1" headings="1"/>')
    expect(xml.indexOf('<printOptions')).toBeLessThan(xml.indexOf('<pageMargins'))
  })

  it('removes print options by dropping the attribute (schema default)', () => {
    const xml = '<worksheet><sheetData/><printOptions gridLines="1" headings="1"/></worksheet>'
    const patched = applyPageSetupState(xml, { sheetName: 'S', printGridlines: false })
    expect(patched).toContain('<printOptions headings="1"/>')
  })

  it('applies the change to every printOptions match, not just the first', () => {
    const xml = '<worksheet><sheetData/><printOptions headings="1"/><printOptions/></worksheet>'
    const patched = applyPageSetupState(xml, { sheetName: 'S', printGridlines: true })
    expect(patched.match(/<printOptions gridLines="1"/g)).toHaveLength(2)
  })

  it('writes fit-to-page: pageSetUpPr plus fitToWidth/fitToHeight', () => {
    const xml = applyPageSetupState(BARE, {
      sheetName: 'S',
      fitToWidth: 1,
      fitToHeight: 0,
      fitToPage: true,
    })
    expect(xml).toContain('<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>')
    // fitToWidth="1" is the schema default and is dropped; 0 = automatic.
    expect(xml).toContain('<pageSetup fitToHeight="0"/>')
  })

  it('clears fitToPage when the user switches to a fixed scale', () => {
    const fitted = applyPageSetupState(BARE, {
      sheetName: 'S',
      fitToWidth: 2,
      fitToPage: true,
    })
    const scaled = applyPageSetupState(fitted, { sheetName: 'S', scale: 80, fitToPage: false })
    expect(scaled).not.toContain('fitToPage="1"')
    expect(scaled).toContain('scale="80"')
  })

  it('toggles sheetView@showFormulas, creating sheetViews when missing', () => {
    const shown = applyPageSetupState(WITH_VIEW, { sheetName: 'S', showFormulas: true })
    expect(shown).toContain('showFormulas="1"')
    const restored = applyPageSetupState(shown, { sheetName: 'S', showFormulas: false })
    expect(restored).toBe(WITH_VIEW)
    const created = applyPageSetupState(BARE, { sheetName: 'S', showFormulas: true })
    expect(created).toContain(
      '<sheetViews><sheetView workbookViewId="0" showFormulas="1"/></sheetViews>',
    )
  })

  it('writes zoomScale and zoomScaleNormal, dropping both at 100% (r165)', () => {
    const zoomed = applyPageSetupState(WITH_VIEW, { sheetName: 'S', zoomScale: 85 })
    expect(zoomed).toContain('zoomScale="85"')
    expect(zoomed).toContain('zoomScaleNormal="85"')
    const reset = applyPageSetupState(zoomed, { sheetName: 'S', zoomScale: 100 })
    expect(reset).not.toContain('zoomScale')
    expect(reset).not.toContain('zoomScaleNormal')
  })

  it('creates sheetViews for a non-default zoom when missing', () => {
    const xml = applyPageSetupState(BARE, { sheetName: 'S', zoomScale: 130 })
    expect(xml).toContain('<sheetViews><sheetView ')
    expect(xml).toContain('zoomScale="130"')
    expect(xml).toContain('zoomScaleNormal="130"')
  })

  it('toggles sheetView@showGridLines, creating sheetViews when missing', () => {
    const hidden = applyPageSetupState(WITH_VIEW, { sheetName: 'S', showGridlines: false })
    expect(hidden).toContain('<sheetView showGridLines="0" workbookViewId="0"/>')
    const restored = applyPageSetupState(hidden, { sheetName: 'S', showGridlines: true })
    expect(restored).toBe(WITH_VIEW)
    const created = applyPageSetupState(BARE, { sheetName: 'S', showGridlines: false })
    expect(created).toContain(
      '<sheetViews><sheetView workbookViewId="0" showGridLines="0"/></sheetViews>',
    )
    expect(created.indexOf('<sheetViews>')).toBeLessThan(created.indexOf('<sheetData'))
  })
})

describe('buildHeaderFooterXml', () => {
  it('joins left/center/right with their section markers', () => {
    expect(
      buildHeaderFooterXml(
        { left: 'L1', center: 'C1', right: 'R1' },
        { left: 'L2', center: 'C2', right: 'R2' },
      ),
    ).toBe(
      '<headerFooter><oddHeader>&amp;LL1&amp;CC1&amp;RR1</oddHeader>' +
        '<oddFooter>&amp;LL2&amp;CC2&amp;RR2</oddFooter></headerFooter>',
    )
  })

  it('omits empty sections and an empty half', () => {
    expect(buildHeaderFooterXml({ center: 'Report' }, null)).toBe(
      '<headerFooter><oddHeader>&amp;CReport</oddHeader></headerFooter>',
    )
    expect(buildHeaderFooterXml(null, { left: 'Q1', right: 'Page &P of &N' })).toBe(
      '<headerFooter><oddFooter>&amp;LQ1&amp;RPage &amp;P of &amp;N</oddFooter></headerFooter>',
    )
  })

  it('returns an empty string when everything is empty', () => {
    expect(buildHeaderFooterXml(null, null)).toBe('')
    expect(buildHeaderFooterXml(undefined, undefined)).toBe('')
    expect(buildHeaderFooterXml({}, { left: '', center: '', right: '' })).toBe('')
  })

  it('XML-escapes the content, literal ampersands included', () => {
    expect(buildHeaderFooterXml({ left: 'P&&L <2026> "Q1"' }, null)).toBe(
      '<headerFooter><oddHeader>&amp;LP&amp;&amp;L &lt;2026&gt; &quot;Q1&quot;</oddHeader>' +
        '</headerFooter>',
    )
  })

  it('writes a stray ampersand as the && literal code and keeps real codes', () => {
    expect(buildHeaderFooterXml({ center: 'R & D' }, null)).toBe(
      '<headerFooter><oddHeader>&amp;CR &amp;&amp; D</oddHeader></headerFooter>',
    )
    expect(
      buildHeaderFooterXml(
        { left: 'A && B &', right: 'Tom&Jerry &P/&N &[Page] &"Arial,Bold"&12x' },
        null,
      ),
    ).toBe(
      '<headerFooter><oddHeader>&amp;LA &amp;&amp; B &amp;&amp;' +
        '&amp;RTom&amp;&amp;Jerry &amp;P/&amp;N &amp;[Page] &amp;&quot;Arial,Bold&quot;&amp;12x</oddHeader>' +
        '</headerFooter>',
    )
  })
})

describe('applyPageSetupState headerFooter', () => {
  it('creates headerFooter after pageMargins and before rowBreaks', () => {
    const xml = applyPageSetupState(
      '<worksheet><sheetData/>' +
        '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>' +
        '<rowBreaks count="1"/></worksheet>',
      { sheetName: 'S', header: { center: 'Title' }, footer: null },
    )
    expect(xml).toContain('<headerFooter><oddHeader>&amp;CTitle</oddHeader></headerFooter>')
    expect(xml.indexOf('<pageMargins')).toBeLessThan(xml.indexOf('<headerFooter'))
    expect(xml.indexOf('<headerFooter')).toBeLessThan(xml.indexOf('<rowBreaks'))
  })

  it('replaces only the touched half of an existing headerFooter', () => {
    const xml =
      '<worksheet><sheetData/><headerFooter alignWithMargins="0">' +
      '<oddHeader>&amp;LOld</oddHeader><oddFooter>&amp;RKeep</oddFooter>' +
      '</headerFooter></worksheet>'
    const patched = applyPageSetupState(xml, { sheetName: 'S', header: { center: 'New' } })
    expect(patched).toContain('<oddHeader>&amp;CNew</oddHeader>')
    expect(patched).toContain('<oddFooter>&amp;RKeep</oddFooter>')
    expect(patched).not.toContain('Old')
  })

  it('keeps "$" sequences in header text literal when overwriting an existing element', () => {
    const xml =
      '<worksheet><sheetData/><headerFooter>' +
      '<oddHeader>&amp;LOld</oddHeader></headerFooter></worksheet>'
    const patched = applyPageSetupState(xml, {
      sheetName: 'S',
      header: { left: "Revenue $'000", right: 'Ref $& $1 $$' },
    })
    expect(patched).toContain(
      "<oddHeader>&amp;LRevenue $'000&amp;RRef $&amp;&amp; $1 $$</oddHeader>",
    )
    expect(patched).not.toContain('Old')
  })

  it('removes the element when header and footer both clear', () => {
    const xml =
      '<worksheet><sheetData/>' +
      '<headerFooter><oddHeader>&amp;CGone</oddHeader></headerFooter></worksheet>'
    const cleared = applyPageSetupState(xml, { sheetName: 'S', header: null, footer: null })
    expect(cleared).toBe('<worksheet><sheetData/></worksheet>')
    // No element to remove is a no-op, not an insertion of an empty one.
    expect(applyPageSetupState(BARE, { sheetName: 'S', header: null, footer: null })).toBe(BARE)
  })

  const VARIANTS =
    '<headerFooter differentOddEven="1" differentFirst="1" scaleWithDoc="0" alignWithMargins="0">' +
    '<oddHeader>&amp;L&amp;G&amp;COdd</oddHeader><oddFooter>&amp;P</oddFooter>' +
    '<evenHeader>&amp;CEven</evenHeader><evenFooter>&amp;R&amp;G</evenFooter>' +
    '<firstHeader>&amp;CFirst</firstHeader><firstFooter>&amp;L&amp;D</firstFooter>' +
    '</headerFooter>'

  it('leaves an untouched headerFooter with variants byte-identical', () => {
    const xml = `<worksheet><sheetData/><pageSetup paperSize="1"/>${VARIANTS}</worksheet>`
    const patched = applyPageSetupState(xml, {
      sheetName: 'S',
      orientation: 'landscape',
      fitToWidth: 1,
      fitToHeight: 0,
      fitToPage: true,
    })
    expect(patched).toContain(VARIANTS)
    expect(patched).toContain('<pageSetup fitToHeight="0" orientation="landscape" paperSize="1"/>')
  })

  it('rewrites only the odd sections, keeping flags and even/first variants', () => {
    const xml = `<worksheet><sheetData/>${VARIANTS}</worksheet>`
    const patched = applyPageSetupState(xml, {
      sheetName: 'S',
      header: { center: 'New odd' },
      footer: null,
    })
    expect(patched).toBe(
      '<worksheet><sheetData/>' +
        '<headerFooter differentOddEven="1" differentFirst="1" scaleWithDoc="0" alignWithMargins="0">' +
        '<oddHeader>&amp;CNew odd</oddHeader>' +
        '<evenHeader>&amp;CEven</evenHeader><evenFooter>&amp;R&amp;G</evenFooter>' +
        '<firstHeader>&amp;CFirst</firstHeader><firstFooter>&amp;L&amp;D</firstFooter>' +
        '</headerFooter></worksheet>',
    )
  })

  it('inserts missing odd sections ahead of the variants in schema order', () => {
    const xml =
      '<worksheet><sheetData/><headerFooter differentFirst="1">' +
      '<firstHeader>&amp;CFirst</firstHeader></headerFooter></worksheet>'
    const patched = applyPageSetupState(xml, {
      sheetName: 'S',
      header: { left: 'H' },
      footer: { right: 'F' },
    })
    expect(patched).toBe(
      '<worksheet><sheetData/><headerFooter differentFirst="1">' +
        '<oddHeader>&amp;LH</oddHeader><oddFooter>&amp;RF</oddFooter>' +
        '<firstHeader>&amp;CFirst</firstHeader></headerFooter></worksheet>',
    )
  })

  it('keeps the flags on an element whose odd sections were cleared', () => {
    const xml =
      '<worksheet><sheetData/><headerFooter differentOddEven="1">' +
      '<oddHeader>&amp;COdd</oddHeader></headerFooter></worksheet>'
    const patched = applyPageSetupState(xml, { sheetName: 'S', header: null })
    expect(patched).toBe('<worksheet><sheetData/><headerFooter differentOddEven="1"/></worksheet>')
  })
})

const WORKBOOK =
  '<workbook><sheets>' +
  '<sheet name="Sheet1" sheetId="1" r:id="rId1"/>' +
  '<sheet name="P&amp;L" sheetId="2" r:id="rId2"/>' +
  '</sheets></workbook>'

describe('applyPrintAreas', () => {
  it('writes the shifted session range and preserves the print area on another sheet', () => {
    const workbook = applyPrintAreas(WORKBOOK, [{ sheetName: 'P&L', printArea: 'A1:F4' }])
    const journal = createEditJournal()
    recordPageSetup(journal, 'Sheet1', { printArea: 'A1:F4', printTitles: '1:1' })
    recordStructuralOp(journal, 'Sheet1', { kind: 'insert-cols', index: 0, count: 1 })
    const saved = applyPrintAreas(
      workbook,
      toSavePageSetupStates(journal).map(({ sheetId, ...state }) => ({
        sheetName: sheetId,
        ...state,
      })),
    )
    expect(saved).toContain("'Sheet1'!$B$1:$G$4")
    expect(saved).toContain("'Sheet1'!$1:$1")
    expect(saved).toContain("'P&amp;L'!$A$1:$F$4")
  })

  it('creates the sheet-scoped _xlnm.Print_Area with absolute references', () => {
    const xml = applyPrintAreas(WORKBOOK, [{ sheetName: 'Sheet1', printArea: 'A1:C10' }])
    expect(xml).toContain(
      '<definedNames><definedName name="_xlnm.Print_Area" localSheetId="0">' +
        "'Sheet1'!$A$1:$C$10</definedName></definedNames>",
    )
  })

  it('fills a self-closing <definedNames/> (Google Sheets export) instead of appending after it', () => {
    const exported =
      '<workbook><workbookPr/><sheets>' +
      '<sheet state="visible" name="Form Responses 1" sheetId="1" r:id="rId5"/>' +
      '</sheets><definedNames/><calcPr fullCalcOnLoad="1"/></workbook>'
    const xml = applyPrintAreas(exported, [{ sheetName: 'Form Responses 1', printArea: 'A1:B2' }])
    expect(xml.match(/<definedNames\b/g)).toHaveLength(1)
    expect(xml).not.toContain('<definedNames/>')
    expect(xml).toContain(
      '</sheets><definedNames><definedName name="_xlnm.Print_Area" localSheetId="0">' +
        "'Form Responses 1'!$A$1:$B$2</definedName></definedNames><calcPr",
    )
    const cleared = applyPrintAreas(xml, [{ sheetName: 'Form Responses 1', printArea: null }])
    expect(cleared).toBe(exported.replace('<definedNames/>', ''))
  })

  it('creates the container after externalReferences and before calcPr when absent', () => {
    const workbook =
      '<workbook><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>' +
      '<externalReferences><externalReference r:id="rId2"/></externalReferences>' +
      '<calcPr/></workbook>'
    const xml = applyPrintAreas(workbook, [{ sheetName: 'Sheet1', printArea: 'A1:B2' }])
    expect(xml.match(/<definedNames\b/g)).toHaveLength(1)
    expect(xml).toContain(
      '</externalReferences><definedNames><definedName name="_xlnm.Print_Area" localSheetId="0">' +
        "'Sheet1'!$A$1:$B$2</definedName></definedNames><calcPr/>",
    )
  })

  it('uses the workbook.xml sheet position for localSheetId and escapes names', () => {
    const xml = applyPrintAreas(WORKBOOK, [{ sheetName: 'P&L', printArea: 'B2:D4' }])
    expect(xml).toContain('localSheetId="1">\'P&amp;L\'!$B$2:$D$4')
  })

  it('replaces an existing print area and clears on null', () => {
    const withArea = applyPrintAreas(WORKBOOK, [{ sheetName: 'Sheet1', printArea: 'A1:C10' }])
    const updated = applyPrintAreas(withArea, [{ sheetName: 'Sheet1', printArea: 'A1:B2' }])
    expect(updated).toContain('$A$1:$B$2')
    expect(updated).not.toContain('$C$10')
    const cleared = applyPrintAreas(updated, [{ sheetName: 'Sheet1', printArea: null }])
    expect(cleared).toBe(WORKBOOK)
  })

  it("keeps other sheets' print areas when clearing one", () => {
    const both = applyPrintAreas(WORKBOOK, [
      { sheetName: 'Sheet1', printArea: 'A1:C10' },
      { sheetName: 'P&L', printArea: 'B2:D4' },
    ])
    const cleared = applyPrintAreas(both, [{ sheetName: 'Sheet1', printArea: null }])
    expect(cleared).not.toContain('localSheetId="0"')
    expect(cleared).toContain('localSheetId="1"')
  })

  it('rejects unknown sheets and malformed ranges', () => {
    expect(() => applyPrintAreas(WORKBOOK, [{ sheetName: 'Nope', printArea: 'A1:B2' }])).toThrow(
      PageSetupError,
    )
    expect(() => applyPrintAreas(WORKBOOK, [{ sheetName: 'Sheet1', printArea: 'A1;B2' }])).toThrow(
      PageSetupError,
    )
  })

  it('rejects a print area without a row-bounded range (our reader and schema only accept A1:B2 forms)', () => {
    expect(() => applyPrintAreas(WORKBOOK, [{ sheetName: 'Sheet1', printArea: 'A:A' }])).toThrow(
      PageSetupError,
    )
    expect(() => applyPrintAreas(WORKBOOK, [{ sheetName: 'Sheet1', printArea: 'A1:B' }])).toThrow(
      'Invalid print area "A1:B".',
    )
  })

  it('writes and clears _xlnm.Print_Titles as absolute row spans', () => {
    const xml = applyPrintAreas(WORKBOOK, [{ sheetName: 'Sheet1', printTitles: '1:2' }])
    expect(xml).toContain(
      '<definedName name="_xlnm.Print_Titles" localSheetId="0">' + "'Sheet1'!$1:$2</definedName>",
    )
    const cleared = applyPrintAreas(xml, [{ sheetName: 'Sheet1', printTitles: null }])
    expect(cleared).toBe(WORKBOOK)
  })

  it('keeps print area and titles independent on one sheet', () => {
    const both = applyPrintAreas(WORKBOOK, [
      { sheetName: 'Sheet1', printArea: 'A1:C10', printTitles: '1:1' },
    ])
    expect(both).toContain('_xlnm.Print_Area')
    expect(both).toContain('_xlnm.Print_Titles')
    const titlesOnly = applyPrintAreas(both, [{ sheetName: 'Sheet1', printArea: null }])
    expect(titlesOnly).not.toContain('_xlnm.Print_Area')
    expect(titlesOnly).toContain("'Sheet1'!$1:$1")
    expect(() => applyPrintAreas(WORKBOOK, [{ sheetName: 'Sheet1', printTitles: '3:1' }])).toThrow(
      PageSetupError,
    )
  })
})

describe('applyPageSetupState page breaks', () => {
  it('writes sorted deduped manual breaks after headerFooter, rowBreaks first', () => {
    const xml = applyPageSetupState(
      '<worksheet><sheetData/><headerFooter><oddHeader>x</oddHeader></headerFooter>' +
        '<tableParts count="1"/></worksheet>',
      { sheetName: 'S', rowBreaks: [20, 10, 20], colBreaks: [3] },
    )
    expect(xml).toContain(
      '<rowBreaks count="2" manualBreakCount="2">' +
        '<brk id="10" max="16383" man="1"/><brk id="20" max="16383" man="1"/></rowBreaks>' +
        '<colBreaks count="1" manualBreakCount="1">' +
        '<brk id="3" max="1048575" man="1"/></colBreaks>',
    )
    expect(xml.indexOf('</headerFooter>')).toBeLessThan(xml.indexOf('<rowBreaks'))
    expect(xml.indexOf('</colBreaks>')).toBeLessThan(xml.indexOf('<tableParts'))
  })

  it('replaces existing break elements and removes them on empty sets', () => {
    const xml =
      '<worksheet><sheetData/>' +
      '<rowBreaks count="1" manualBreakCount="1"><brk id="5" max="16383" man="1"/></rowBreaks>' +
      '<colBreaks count="1" manualBreakCount="1"><brk id="2" max="1048575" man="1"/></colBreaks>' +
      '</worksheet>'
    const replaced = applyPageSetupState(xml, { sheetName: 'S', rowBreaks: [7] })
    expect(replaced).toContain('<brk id="7" max="16383" man="1"/>')
    expect(replaced).not.toContain('id="5"')
    expect(replaced).toContain('<colBreaks count="1"')
    const cleared = applyPageSetupState(xml, { sheetName: 'S', rowBreaks: [], colBreaks: [] })
    expect(cleared).toBe('<worksheet><sheetData/></worksheet>')
  })

  it('drops a zero break id instead of writing an invalid brk', () => {
    const xml = applyPageSetupState(BARE, { sheetName: 'S', rowBreaks: [0] })
    expect(xml).toBe(BARE)
  })
})

describe('applyPageSetupState rightToLeft', () => {
  it('writes rightToLeft="1" onto the sheetView and keeps the other attributes', () => {
    const xml = applyPageSetupState(WITH_VIEW, { sheetName: 'S', rightToLeft: true })
    expect(xml).toContain('<sheetView rightToLeft="1" workbookViewId="0"/>')
    const headed = applyPageSetupState(
      '<worksheet><sheetViews><sheetView showGridLines="0" workbookViewId="0"/></sheetViews><sheetData/></worksheet>',
      { sheetName: 'S', rightToLeft: true },
    )
    expect(headed).toContain('showGridLines="0"')
    expect(headed).toContain('rightToLeft="1"')
  })

  it('drops the attribute on false and leaves a sheet without one unchanged', () => {
    const rtl =
      '<worksheet><sheetViews><sheetView rightToLeft="1" workbookViewId="0"/></sheetViews><sheetData/></worksheet>'
    expect(applyPageSetupState(rtl, { sheetName: 'S', rightToLeft: false })).toBe(
      '<worksheet><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetData/></worksheet>',
    )
    expect(applyPageSetupState(WITH_VIEW, { sheetName: 'S', rightToLeft: false })).toBe(WITH_VIEW)
  })

  it('creates a sheetViews section on a bare worksheet when mirrored', () => {
    const xml = applyPageSetupState(BARE, { sheetName: 'S', rightToLeft: true })
    expect(xml).toBe(
      '<worksheet><sheetViews><sheetView workbookViewId="0" rightToLeft="1"/></sheetViews>' +
        '<sheetData/></worksheet>',
    )
  })
})
