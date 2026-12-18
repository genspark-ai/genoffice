import { expect, test } from '@playwright/test'
import { buildDocx } from '../packages/docx-engine/tests/helpers/build-docx'
import { withCommentEditor as withSdkDocument } from './docs-comment-fixture'

test('a centered auto-fit header keeps its text and both paragraph borders aligned across a table break', async () => {
  const paragraph = (text: string) => '<w:p><w:r><w:t>' + text + '</w:t></w:r></w:p>'
  const ruled =
    '<w:pPr><w:pBdr><w:bottom w:val="single" w:sz="6"/></w:pBdr><w:ind w:left="-720" w:right="-720"/><w:jc w:val="center"/></w:pPr>'
  const headerXml =
    '<w:p>' +
    ruled +
    '<w:r><w:drawing>' +
    '<wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
    '<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="margin"><wp:align>center</wp:align></wp:positionH>' +
    '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>' +
    '<wp:extent cx="914400" cy="228600"/><wp:wrapNone/><wp:docPr id="1" name="Header"/>' +
    '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
    '<wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr txBox="1"/><wps:spPr/>' +
    '<wps:txbx><w:txbxContent><w:p>' +
    ruled +
    // The report uses 10.5 pt. Its half-em is seven whole CSS pixels on both Windows and Linux.
    '<w:r><w:rPr><w:sz w:val="21"/></w:rPr><w:t xml:space="preserve">Inspection report                  Page 28 of 51</w:t></w:r>' +
    '</w:p></w:txbxContent></wps:txbx><wps:bodyPr wrap="none" lIns="0" rIns="0" tIns="0" bIns="0"><a:spAutoFit/></wps:bodyPr>' +
    '</wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>'
  const row =
    '<w:tr><w:trPr><w:trHeight w:val="480"/></w:trPr><w:tc>' + paragraph('Row') + '</w:tc></w:tr>'
  const doc = await buildDocx({
    bodyXml:
      paragraph('Start') +
      '<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>Table follows</w:t></w:r></w:p>' +
      '<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>' +
      row.repeat(14) +
      '</w:tbl>',
    sectPrXml:
      '<w:sectPr><w:pgSz w:w="9600" w:h="4800"/><w:pgMar w:left="1440" w:right="1440" w:top="900" w:bottom="900" w:header="300" w:footer="300"/></w:sectPr>',
    headerXml,
    footerXml: paragraph('Footer'),
    extraRels:
      '<Relationship Id="rIdSettings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>',
    extraParts: [
      {
        path: 'word/settings.xml',
        contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml',
        xml: '<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:compat><w:balanceSingleByteDoubleByteWidth/><w:useFELayout/></w:compat></w:settings>',
      },
    ],
  })
  await withSdkDocument(doc, async (page) => {
    // The first gap precedes the table. Later gaps repeat the header inside the table.
    const model = page.locator('[data-model-viewport]')
    if (await model.count()) await expect(model).toHaveAttribute('aria-busy', 'false')
    const strips = (await model.count())
      ? [1, 2].map((index) => `.page-hf-header[data-hf-page-idx="${index}"]`)
      : ['.page-gap:not(.page-gap-table)', 'table.doc-table .page-gap-table'].map(
          (page) => `${page} .page-gap-hf[data-hf-kind="header"]`,
        )
    for (const selector of strips) {
      const header = page.locator(selector).first()
      await expect(header).toBeAttached()
      await page.evaluate(() => document.fonts.ready)
      const result = await header.evaluate((el) => {
        const strip = el.getBoundingClientRect()
        // The DOCX has 6720 twips between the margins and each indent is -720 twips.
        const scale = strip.width / (6720 / 15)
        const host = el.querySelector<HTMLElement>('.page-hf-anchor')!
        const inner = el.querySelector<HTMLElement>('.page-hf-box-anchored')!
        const text = document.createRange()
        text.selectNodeContents(inner)
        const ink = text.getBoundingClientRect()
        const line = inner.getBoundingClientRect(),
          outer = host.getBoundingClientRect()
        const footer = (el.closest('.page-gap') ?? el.parentElement)!
          .querySelector('.page-hf-footer')!
          .getBoundingClientRect()
        // CSS font substitution must preserve the author's spaces and give each
        // one its half-em advance, regardless of how many text nodes are used.
        const content = inner.textContent!
        const gap = / {2,}/.exec(content)!
        const walker = document.createTreeWalker(inner, NodeFilter.SHOW_TEXT)
        const space = document.createRange()
        let offset = 0
        for (let node = walker.nextNode(); node; node = walker.nextNode()) {
          const end = offset + node.textContent!.length
          if (offset <= gap.index && gap.index < end) space.setStart(node, gap.index - offset)
          const last = gap.index + gap[0].length
          if (offset < last && last <= end) {
            space.setEnd(node, last - offset)
            break
          }
          offset = end
        }
        return {
          outerRule: getComputedStyle(host).borderBottomStyle,
          innerRule: getComputedStyle(inner).borderBottomStyle,
          centerError: Math.abs((ink.left + ink.right - strip.left - strip.right) / (2 * scale)),
          overflow: Math.max(ink.right - line.right, line.left - ink.left) / scale,
          leftOutdent: (strip.left - outer.left) / scale,
          rightOutdent: (outer.right - strip.right) / scale,
          footerOffset: Math.abs(footer.left - strip.left) / scale,
          spaceEm:
            space.getBoundingClientRect().width /
            (gap[0].length *
              parseFloat(getComputedStyle(inner.querySelector('span')!).fontSize) *
              scale),
        }
      })
      expect(result.outerRule).toBe('solid')
      expect(result.innerRule).toBe('solid')
      expect(result.centerError).toBeLessThan(1)
      expect(result.overflow).toBeLessThan(1)
      expect(result.leftOutdent).toBeCloseTo(48, 0)
      expect(result.rightOutdent).toBeCloseTo(48, 0)
      expect(result.footerOffset).toBeLessThan(1)
      expect(result.spaceEm).toBeCloseTo(0.5, 2)
    }
  })
})
