/**
 * An "exactly" line keeps its pitch whatever sits on it (genoffice#2798).
 *
 * A 20pt run or a 30pt inline picture on an exact 14pt line used to grow the
 * line: Chromium unions every run box with the paragraph strut, and a capped
 * run box still sits on the run's own baseline-relative centre, while a
 * picture adds its whole height. The stylesheet text is unit-tested in
 * exact-line-pitch.test.ts; this opens real documents and measures what a
 * reader sees: the paragraph height, and the line the page turns at.
 */
import { test, expect, type Page } from '@playwright/test'
import { mkdtempSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import JSZip from 'jszip'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

const NS =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
  'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
  'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"'

const PNG_1X1 =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='

/** exact 14pt, no paragraph spacing */
const EXACT = '<w:spacing w:before="0" w:after="0" w:line="280" w:lineRule="exact"/>'
/** 14pt in CSS px */
const PITCH = (14 * 96) / 72

const run = (text: string, halfPoints = 22) =>
  `<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="${halfPoints}"/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`

let picId = 0
/** a 30pt square inline picture */
function picture(): string {
  const id = ++picId
  const emu = 381000
  return (
    `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${emu}" cy="${emu}"/>` +
    `<wp:docPr id="${id}" name="p${id}"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
    `<pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="p"/><pic:cNvPicPr/></pic:nvPicPr>` +
    `<pic:blipFill><a:blip r:embed="rImg"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
    `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${emu}" cy="${emu}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
    `</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
  )
}

type Kind = 'PLAIN' | 'BIG' | 'PIC'

/** one line of a test paragraph, labelled so the page it lands on can be read back */
function line(kind: Kind, label: string): string {
  if (kind === 'BIG') return run(`${label} with a `) + run('BIG', 40) + run(' word')
  if (kind === 'PIC') return run(`${label} with a picture `) + picture() + run(' here')
  return run(`${label} plain eleven point text`)
}

const paragraph = (kind: Kind, n: string, pPr: string) =>
  `<w:p><w:pPr>${pPr}</w:pPr>${[1, 2, 3].map((i) => line(kind, `${n} line ${i}`)).join('<w:r><w:br/></w:r>')}</w:p>`

async function docx(body: string, normalPPr = ''): Promise<Buffer> {
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>',
  )
  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
  )
  zip.file(
    'word/_rels/document.xml.rels',
    '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rSt" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rImg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/pic.png"/></Relationships>',
  )
  zip.file(
    'word/styles.xml',
    `<?xml version="1.0" encoding="UTF-8"?><w:styles ${NS}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults>` +
      `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr>${normalPPr || '<w:spacing w:after="0"/>'}</w:pPr></w:style></w:styles>`,
  )
  zip.file('word/media/pic.png', Buffer.from(PNG_1X1, 'base64'))
  zip.file(
    'word/document.xml',
    `<?xml version="1.0" encoding="UTF-8"?><w:document ${NS}><w:body>${body}` +
      '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>',
  )
  return zip.generateAsync({ type: 'nodebuffer' })
}

/** wait until pagination stops mutating: page count + last-page bottom stable */
async function settle(page: Page): Promise<void> {
  await page.waitForSelector('.doc-page', { timeout: 30_000 })
  await page.evaluate(() => document.fonts.ready.then(() => undefined))
  const deadline = Date.now() + 30_000
  let prev = ''
  let stableSince = Date.now()
  while (Date.now() < deadline) {
    const cur = await page.evaluate(() => {
      const gaps = document.querySelectorAll(
        '.page-gap:not(.page-gap-carry):not(.page-cut-overlay), .page-gap-cut:not(.page-cut-overlay)',
      )
      const root = document.querySelector('.doc-page')
      const imgs = Array.from(
        document.querySelectorAll('.doc-page img:not(.ProseMirror-separator)'),
      ).every((i) => (i as HTMLImageElement).complete)
      return `${gaps.length}:${root ? Math.round(root.getBoundingClientRect().height) : 0}:${imgs}`
    })
    if (cur !== prev) {
      prev = cur
      stableSince = Date.now()
    } else if (Date.now() - stableSince > 800 && cur.endsWith('true')) {
      return
    }
    await page.waitForTimeout(120)
  }
}

/** open a document and run `check` on its settled editor page */
async function withDocument(
  name: string,
  bytes: Buffer,
  check: (page: Page) => Promise<void>,
): Promise<void> {
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-exact-')))
  const docPath = join(dir, `${name}.docx`)
  writeFileSync(docPath, bytes)
  const app = await launchShell({
    onboardingSeen: true,
    videoDir: 'docs-exact-line-pitch',
    openFile: docPath,
  })
  const page = await waitForPageWithUrl(app.app, '://docs/')
  try {
    await page.locator('.doc-page p', { hasText: 'line 1' }).first().waitFor()
    await settle(page)
    await check(page)
  } finally {
    await closeAndSaveVideo(app, 'docs-exact-line-pitch')
    rmSync(dir, { recursive: true, force: true })
  }
}

/** layout height (zoom-free) of each paragraph whose first line carries `label` */
const heightOf = (page: Page, label: string) =>
  page.evaluate(
    (l) =>
      (
        Array.from(document.querySelectorAll('.doc-page p')).find((p) =>
          (p.textContent ?? '').startsWith(l),
        ) as HTMLElement | undefined
      )?.offsetHeight ?? -1,
    label,
  )

test.describe('exact line spacing', () => {
  test('compresses a Han heading without losing its line breaks or growing its pitch', async () => {
    const title = '\u516c\u53f8\u529e\u516c\u5ba4\u6587\u4ef6\u901a\u77e5\u4e66'.repeat(2)
    const heading = (text: string) =>
      '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:lineRule="exact" w:line="900"/><w:jc w:val="center"/></w:pPr>' +
      '<w:r><w:rPr><w:rFonts w:eastAsia="SimSun"/><w:w w:val="50"/><w:sz w:val="88"/><w:color w:val="FF0000"/></w:rPr>' +
      `<w:t>${text}</w:t></w:r></w:p>`
    const bytes = await docx(
      heading(title) + heading(title.repeat(2)) + `<w:p>${run('line 1')}</w:p>`,
    )
    await withDocument('condensed', bytes, async (page) => {
      const paragraphs = page.locator('.ProseMirror.doc-page p.doc-lh-exact')
      await expect(paragraphs).toHaveCount(2)
      const heights = await paragraphs.evaluateAll((ps) =>
        ps.map((p) => (p as HTMLElement).offsetHeight),
      )
      expect(heights).toEqual([60, 120])
      const glyphs = paragraphs.first().locator('.doc-scaled-han')
      await expect(glyphs).toHaveCount(title.length)
      const bounds = await glyphs.evaluateAll((els) =>
        els.map((el) => {
          const range = document.createRange()
          range.selectNodeContents(el)
          const rect = range.getBoundingClientRect()
          return { left: rect.left, right: rect.right, top: rect.top }
        }),
      )
      for (let i = 1; i < bounds.length; i++) {
        expect(bounds[i].top).toBeCloseTo(bounds[0].top, 0)
        expect(bounds[i].left).toBeGreaterThanOrEqual(bounds[i - 1].right - 1)
      }
    })
  })

  test('keeps the pitch with a larger run and an inline picture, set directly or on Normal', async () => {
    test.setTimeout(300_000)
    const direct = (['PLAIN', 'BIG', 'PIC'] as const).map((k) => paragraph(k, `D${k}`, EXACT))
    const inherited = (['PLAIN', 'BIG', 'PIC'] as const).map((k) => paragraph(k, `N${k}`, ''))
    const cell = (k: Kind) =>
      `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${paragraph(k, `C${k}`, EXACT)}</w:tc>`
    const table =
      '<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>' +
      `<w:tr>${cell('BIG')}${cell('PIC')}</w:tr></w:tbl><w:p/>`
    // the direct paragraphs carry their rule on a document whose Normal is
    // single; the inherited ones take it from Normal in a second document
    await withDocument('direct', await docx(direct.join('') + table), async (page) => {
      for (const label of ['DPLAIN', 'DBIG', 'DPIC', 'CBIG', 'CPIC']) {
        expect(await heightOf(page, label), `${label}: three exact 14pt lines`).toBeCloseTo(
          3 * PITCH,
          0,
        )
      }
    })
    await withDocument('normal', await docx(inherited.join(''), EXACT), async (page) => {
      for (const label of ['NPLAIN', 'NBIG', 'NPIC']) {
        expect(await heightOf(page, label), `${label}: three exact 14pt lines`).toBeCloseTo(
          3 * PITCH,
          0,
        )
      }
    })
  })

  test('turns the page at the same line with larger runs and inline pictures', async () => {
    test.setTimeout(400_000)
    /** label of the first line on page 2 */
    const firstOnPage2 = (page: Page) =>
      page.evaluate(() => {
        const gap = Array.from(document.querySelectorAll('.page-gap, .page-gap-cut'))
          .map((g) => g.getBoundingClientRect().top)
          .sort((a, b) => a - b)[0]
        const walker = document.createTreeWalker(
          document.querySelector('.doc-page')!,
          NodeFilter.SHOW_TEXT,
        )
        const range = document.createRange()
        for (let n = walker.nextNode(); n; n = walker.nextNode()) {
          const m = /^P\d+ line \d/.exec(n.nodeValue ?? '')
          if (!m) continue
          range.selectNodeContents(n)
          const r = range.getClientRects()[0]
          if (r && r.top > gap) return m[0]
        }
        return null
      })
    const turns: Record<string, string | null> = {}
    for (const kind of ['PLAIN', 'BIG', 'PIC'] as const) {
      const body = Array.from({ length: 30 }, (_, i) => paragraph(kind, `P${i + 1}`, EXACT)).join(
        '',
      )
      await withDocument(`pages-${kind}`, await docx(body), async (page) => {
        turns[kind] = await firstOnPage2(page)
      })
    }
    expect(turns.PLAIN, 'the plain document turns its page').not.toBeNull()
    expect(turns.BIG, 'a 20pt run per line does not move the page turn').toBe(turns.PLAIN)
    expect(turns.PIC, 'a 30pt picture per line does not move the page turn').toBe(turns.PLAIN)
  })
})
