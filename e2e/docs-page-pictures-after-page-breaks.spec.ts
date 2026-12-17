/**
 * A document made of full-page pictures: every page holds one page-anchored
 * picture on a 1pt line and nothing else, and a "page break before" paragraph
 * opens the next. Each picture shows on its own page of the canvas.
 */
import { test, expect } from '@playwright/test'
import { mkdtempSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'
import { docxWith, rects } from './docs-objects-fixture'

const emu = (px: number) => px * 9525
const PAGES = 5
const THIN = '<w:pPr><w:spacing w:after="0" w:line="20" w:lineRule="exact"/></w:pPr>'

const picturePage = (id: number) =>
  `<w:p>${THIN}<w:r><w:drawing>` +
  `<wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="${id}" behindDoc="1" locked="0" layoutInCell="1" allowOverlap="1">` +
  `<wp:simplePos x="0" y="0"/>` +
  `<wp:positionH relativeFrom="page"><wp:posOffset>${emu(60)}</wp:posOffset></wp:positionH>` +
  `<wp:positionV relativeFrom="page"><wp:posOffset>${emu(60)}</wp:posOffset></wp:positionV>` +
  `<wp:extent cx="${emu(400)}" cy="${emu(300)}"/><wp:wrapNone/><wp:docPr id="${id}" name="Picture ${id}"/>` +
  `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
  `<pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="Picture ${id}"/><pic:cNvPicPr/></pic:nvPicPr>` +
  `<pic:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
  `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${emu(400)}" cy="${emu(300)}"/></a:xfrm>` +
  `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>` +
  `</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>`

const pageTurn = `<w:p><w:pPr><w:pageBreakBefore/><w:spacing w:after="0" w:line="20" w:lineRule="exact"/></w:pPr></w:p>`

const body = Array.from({ length: PAGES }, (_, i) => (i ? pageTurn : '') + picturePage(i + 1)).join(
  '',
)

test('full-page pictures split by page breaks each show on their own page', async () => {
  test.setTimeout(120_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-page-pictures-')))
  const docPath = join(dir, 'pictures.docx')
  writeFileSync(docPath, await docxWith(body))
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'docs-page-pictures-after-page-breaks',
    openFile: docPath,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://docs/')
    const pictures = '.doc-page[contenteditable="true"] .doc-img-float > .doc-img-wrap'
    const gaps = '.doc-page[contenteditable="true"] > .page-gap'
    await expect(page.locator(pictures)).toHaveCount(PAGES, { timeout: 30_000 })
    await expect(page.locator(gaps)).toHaveCount(PAGES - 1, { timeout: 30_000 })

    // picture N sits below the gap that opens page N and above the next one
    await expect
      .poll(
        async () => {
          const pics = await rects(page, pictures)
          const turns = await rects(page, gaps)
          return pics.map((pic) => turns.filter((gap) => gap.top < pic.top).length)
        },
        { timeout: 20_000 },
      )
      .toEqual(Array.from({ length: PAGES }, (_, i) => i))

    // and at the same place on each page: one page apart, to the whole pixel a page gap is cut to
    const tops = (await rects(page, pictures)).map((r) => r.top)
    const pitch = tops[1] - tops[0]
    for (let i = 2; i < PAGES; i++)
      expect(Math.abs(tops[i] - tops[i - 1] - pitch)).toBeLessThanOrEqual(1)
  } finally {
    await closeAndSaveVideo(launched, 'docs-page-pictures-after-page-breaks')
    rmSync(dir, { recursive: true, force: true })
  }
})
