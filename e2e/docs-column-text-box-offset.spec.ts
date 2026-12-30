/**
 * A section of two columns whose second paragraph anchors a text box a little
 * below the paragraph's top: the paragraph stands in the right column beside
 * the first one, and the text after the section starts below both columns.
 */
import { test, expect } from '@playwright/test'
import { mkdtempSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'
import { docxWith } from './docs-objects-fixture'

const VIDEO_DIR = 'docs-column-text-box-offset'
const PAGE =
  '<w:pgSz w:w="11906" w:h="16838"/>' +
  '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>'
const SENTENCE = 'The quick brown fox jumps over the lazy dog while the five boxing wizards jump. '
const text = (name: string, sentences: number) =>
  `<w:r><w:t xml:space="preserve">${name} ${SENTENCE.repeat(sentences)}</w:t></w:r>`
/** a text box with text wrapped square around it, centred in its column, 0.2 cm below its paragraph's top */
const BOX =
  '<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" ' +
  'relativeHeight="251657216" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
  '<wp:simplePos x="0" y="0"/>' +
  '<wp:positionH relativeFrom="column"><wp:align>center</wp:align></wp:positionH>' +
  '<wp:positionV relativeFrom="paragraph"><wp:posOffset>72000</wp:posOffset></wp:positionV>' +
  '<wp:extent cx="1656000" cy="468000"/><wp:effectExtent l="0" t="0" r="0" b="0"/>' +
  '<wp:wrapSquare wrapText="bothSides"/><wp:docPr id="12" name="Text Box 12"/><wp:cNvGraphicFramePr/>' +
  '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
  '<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1656000" cy="468000"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FFF2CC"/></a:solidFill></wps:spPr>' +
  '<wps:txbx><w:txbxContent><w:p><w:r><w:t>box</w:t></w:r></w:p></w:txbxContent></wps:txbx>' +
  '<wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>'
const BODY =
  `<w:p><w:pPr><w:sectPr>${PAGE}<w:cols w:space="425"/></w:sectPr></w:pPr>${text('BEFORE', 2)}</w:p>` +
  `<w:p>${text('LEFT', 12)}</w:p>` +
  `<w:p><w:pPr><w:sectPr><w:type w:val="continuous"/>${PAGE}<w:cols w:num="2" w:space="425"/></w:sectPr></w:pPr>` +
  `${BOX}${text('RIGHT', 12)}</w:p>` +
  `<w:p>${text('AFTER', 4)}</w:p>` +
  `<w:sectPr><w:type w:val="continuous"/>${PAGE}<w:cols w:space="425"/></w:sectPr>`

test('a paragraph with an offset text box stands in its column', async () => {
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-column-box-')))
  const docPath = join(dir, 'column-box.docx')
  writeFileSync(docPath, await docxWith(BODY))
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: VIDEO_DIR,
    openFile: docPath,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://docs/')
    await expect(page.locator('.doc-page p').first()).toBeVisible({ timeout: 30_000 })
    const blocks = () =>
      page.evaluate(() => {
        const pm = document.querySelector('.editor-scroll .ProseMirror') as HTMLElement
        const box = (name: string) => {
          const el = Array.from(pm.children).find((child) => child.textContent?.includes(name))
          const r = el?.getBoundingClientRect()
          return r ? { left: r.left, right: r.right, top: r.top, bottom: r.bottom } : null
        }
        return { left: box('LEFT'), right: box('RIGHT'), after: box('AFTER') }
      })
    await expect
      .poll(async () => {
        const { left, right } = await blocks()
        return left && right ? right.left - left.right : -1
      })
      .toBeGreaterThan(0)
    const { left, right, after } = await blocks()
    // 0.2 cm of the box's own offset, and no more, separates the two column tops
    expect(Math.abs(right!.top - left!.top)).toBeLessThan(12)
    expect(after!.top).toBeGreaterThanOrEqual(left!.bottom - 1)
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    rmSync(dir, { recursive: true, force: true })
  }
})
