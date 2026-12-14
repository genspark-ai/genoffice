// Modified for ForaOffice: verify portable selection setup across SDK test hosts.
import { test, expect } from '@playwright/test'
import { launchSdkTestHost, sdkHostIsElectron, type SdkTestHost } from './sdk-host'
import { createServer } from 'node:http'
import { execFile } from 'node:child_process'
import { promisify } from 'node:util'
import { mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { dirname, extname, join, resolve, sep } from 'node:path'
import JSZip from 'jszip'
import { createRequire } from 'node:module'
import { buildDocx } from '../packages/docx-engine/tests/helpers/build-docx'
import { generateTocFieldXml } from '../packages/docx-engine/src/generate'
import type { PageCut } from '../apps/docs/src/renderer/pagination-cuts'
import type { PdfiumModule } from '../packages/pdf2docx/src'
import type { DocsEditorHandle } from '../apps/docs/src/renderer/embedded'
import type { DocsFileMenuAction } from '../apps/docs/src/renderer/sdk/file-menu'
import type { DocsEditorAction } from '../apps/docs/src/shared/editor-action'
import type {
  DocsRibbonAction,
  DocsRibbonConfiguration,
} from '../apps/docs/src/renderer/sdk/ribbon'
import { withPdfDocument } from '../packages/pdf2docx/src/extract/pdfium'
import { renderPageByIndexPng } from '../packages/pdf2docx/src/extract'

const image =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGP4z8DwHwAFAAH/iZk9HQAAAABJRU5ErkJggg=='
type FixtureWindow = Window & {
  editor: DocsEditorHandle
  sdkReady: boolean
  setExtensionPanelOpen(open: boolean): void
  fixture: {
    saved: number[]
    fallback: string[]
    readonly: boolean
    cancel: boolean
    menuActions: DocsFileMenuAction[]
    ribbonActions: DocsRibbonAction[]
    agentActions: DocsEditorAction[]
    documentStates: boolean[]
    saveKinds: boolean[]
    closeState?: { autoSave: boolean }
  }
}

async function createPrintRenderer() {
  const require = createRequire(__filename)
  const { init } = await import('@embedpdf/pdfium')
  const wasm = await readFile(require.resolve('@embedpdf/pdfium/pdfium.wasm'))
  const wrapped = await init({
    wasmBinary: wasm.buffer.slice(wasm.byteOffset, wasm.byteOffset + wasm.byteLength),
  })
  const module = (wrapped.pdfium ?? wrapped) as unknown as PdfiumModule & {
    _PDFiumExt_Init(): void
  }
  module._PDFiumExt_Init()
  return (bytes: Uint8Array) =>
    withPdfDocument(module, bytes, (document) =>
      Array.from({ length: module._FPDF_GetPageCount(document) }, (_, index) => {
        const page = renderPageByIndexPng(module, document, index, 1)
        if (!page) throw new Error('Could not render native print output')
        expect(page.data.byteLength).toBeGreaterThan(0)
        const pdfPage = module._FPDF_LoadPage(document, index)
        if (!pdfPage) throw new Error('Could not load native print page')
        let textPage = 0
        try {
          textPage = module._FPDFText_LoadPage(pdfPage)
          if (!textPage) throw new Error('Could not read native print text')
          const text = Array.from({ length: module._FPDFText_CountChars(textPage) }, (_, i) =>
            String.fromCodePoint(module._FPDFText_GetUnicode(textPage, i)),
          ).join('')
          return { png: page.data, text }
        } finally {
          if (textPage) module._FPDFText_ClosePage(textPage)
          module._FPDF_ClosePage(pdfPage)
        }
      }),
    )
}

test('the real Qt public SDK preserves DOCX resources and identical printed content with view annotations', async () => {
  test.skip(sdkHostIsElectron, 'Qt native adapter has a separate integration target')
  test.skip(process.platform !== 'win32', 'Native Qt fixture uses the configured Windows build')
  test.setTimeout(180_000)
  const executable =
    process.env.FORAOFFICE_QT_SDK_TEST ?? 'D:/temp/foraoffice-qt-build/docs-qt-sdk-test.exe'
  const output = await mkdtemp(join(tmpdir(), 'foraoffice-sdk-output-'))
  const cache = await readFile(join(dirname(executable), 'CMakeCache.txt'), 'utf8')
  const qtConfig = /^Qt6_DIR:PATH=(.+)$/m.exec(cache)?.[1].trim()
  if (!qtConfig) throw new Error('The Qt SDK test build has no Qt6_DIR')
  const qtBin = resolve(qtConfig, '../../../bin')
  await promisify(execFile)(executable, ['-o', join(output, 'native-results.txt') + ',txt'], {
    timeout: 170_000,
    windowsHide: true,
    env: {
      ...process.env,
      PATH: qtBin + ';' + process.env.PATH,
      FORAOFFICE_QT_TEST_NODE: process.execPath,
      FORAOFFICE_QT_TEST_PACKAGE: resolve(__dirname, '../apps/docs/out/sdk'),
      FORAOFFICE_QT_TEST_RESULTS: output,
    },
  })
  const archive = await JSZip.loadAsync(await readFile(join(output, 'hosted.docx')))
  const xml = await archive.file('word/document.xml')!.async('string')
  expect(xml).toContain('word')
  expect(xml).not.toContain('sdk-range-decoration')
  expect(xml).not.toContain('sdk-annotation')
  const pictures = Object.values(archive.files).filter(
    (file) => file.name.startsWith('word/media/') && !file.dir,
  )
  expect(pictures.length).toBeGreaterThan(0)
  expect(await pictures[0].async('base64')).toBe(image)
  const render = await createPrintRenderer()
  const decorated = render(await readFile(join(output, 'annotated.pdf')))
  const clean = render(await readFile(join(output, 'clean.pdf')))
  expect(decorated.length).toBeGreaterThan(0)
  expect(
    decorated
      .map((page) => page.text)
      .join('')
      .replace(/\s+/g, ''),
  ).toContain('samesamesame[invalid')
  expect(decorated).toEqual(clean)
})

async function startSdkFixture() {
  const root = resolve(__dirname, '../apps/docs/out/embedded')
  const server = createServer(async (request, response) => {
    const path = new URL(request.url ?? '/', 'http://localhost').pathname
    if (path === '/') {
      response.setHeader('content-type', 'text/html')
      response.end(`<!doctype html><html><head><link rel="stylesheet" href="/sdk/editor.css"></head><body>
        <div id="root"></div><script type="module">
        import {mountDocsEditor,createExternalDocsHost} from '/sdk/editor.js';
        const defaults={getLanguage:'en',getSystemLocale:'en-US',getTheme:'light',getDocumentTheme:'follow',
          getAuthorName:'SDK fixture',getAutoSaveDefault:{on:false,updatedAt:0},
          getAiPanelPrefs:{side:'left',fontSize:'default',spellcheck:false,openInNewDocs:false,showAiSidebar:false},
          spellLanguages:{active:[],available:[]},docPasswordIntentRevision:0};
        window.fixture={saved:[],fallback:[],readonly:false,cancel:false,menuActions:[],ribbonActions:[],agentActions:[],documentStates:[],saveKinds:[]};
        const events=new Map();
        window.checkClose=()=>{for(const listener of events.get('onCloseCheck')??[])listener();return window.fixture.closeState;};
        const services=new Proxy({}, {get(_,name){
          if(name==='then')return undefined;
          if(name.startsWith('on'))return listener=>{const entries=events.get(name)??new Set();entries.add(listener);events.set(name,entries);return ()=>entries.delete(listener);};
          if(name==='reportCloseCheck')return state=>{window.fixture.closeState=state;};
          if(name==='confirmDocumentReplace')return async()=>true;
          if(name==='readImageSource')return async()=>({base64:'${image}',mime:'image/png',name:'fixture.png'});
          return async(...args)=>{if(name.startsWith('saveDocx'))window.fixture.fallback.push(name);return defaults[name];};
        }});
        const host=createExternalDocsHost('${sdkHostIsElectron ? 'electron' : 'browser'}',services,{submit:async action=>{window.fixture.agentActions.push(action);}});
        const doc=()=>({id:'browser:object',name:'Browser.docx',readOnly:window.fixture.readonly,
          ...(window.fixture.saved.length?{data:Uint8Array.from(window.fixture.saved).buffer}:{})});
        host.documents={autoSave:{enabled:true,intervalMs:600000,onBlur:true},initialDocument:async()=>location.search.includes('empty')?null:doc(),
          newDocument:async()=>window.fixture.cancel?null:doc(),openDocument:async()=>doc(),
          saveDocument:async r=>{window.fixture.saved=Array.from(new Uint8Array(r.data));window.fixture.saveKinds.push(r.auto);
            return {ok:true,committed:true,pending:false,document:{id:'browser:object',name:'Browser.docx'}};}};
        host.checkers={fixture:s=>{const at=s.text.indexOf('[');return at<0?[]:[{from:s.positions[at],to:s.positions[at]+1,message:'Fixture diagnostic'}];}};
        window.editor=await mountDocsEditor(document.getElementById('root'),{host});
        await window.editor.ready;window.sdkReady=true;
        window.remountSdk=async()=>{
          const old=window.editor.documents;
          let finishOpen;
          host.documents.openDocument=()=>new Promise(resolve=>{finishOpen=resolve;});
          const pendingOpen=old.open();
          window.editor.dispose();
          const replacement=createExternalDocsHost('${sdkHostIsElectron ? 'electron' : 'browser'}',services);
          window.fixture.newHostCalls=0;
          replacement.documents={...host.documents,newDocument:async()=>{window.fixture.newHostCalls++;return doc();}};
          window.editor=await mountDocsEditor(document.getElementById('root'),{host:replacement});
          await window.editor.ready;
          finishOpen(doc());
          const oldOpenResult=await pendingOpen;
          let refused=false;try{await old.new();}catch{refused=true;}
          return {refused,calls:window.fixture.newHostCalls,oldOpenResult};
        };
        </script></body></html>`)
      return
    }
    try {
      if (!path.startsWith('/sdk/')) {
        response.writeHead(404).end()
        return
      }
      const file = resolve(root, decodeURIComponent(path.slice(5)))
      if (!file.startsWith(root + sep)) {
        response.writeHead(403).end()
        return
      }
      response.setHeader(
        'content-type',
        (
          { '.js': 'text/javascript', '.css': 'text/css', '.woff2': 'font/woff2' } as Record<
            string,
            string
          >
        )[extname(file)] ?? 'application/octet-stream',
      )
      response.end(await readFile(file))
    } catch {
      response.writeHead(404).end()
    }
  })
  await new Promise<void>((done) => server.listen(0, '127.0.0.1', done))
  const address = server.address()
  if (!address || typeof address === 'string') throw new Error('No browser fixture port')
  return { server, address }
}

test('resizing a centered cell preserves the paper and both running margins', async () => {
  const paragraph = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`
  // The narrower section has its own paper origin and running margins.
  const cover =
    '<w:p><w:pPr><w:sectPr><w:pgSz w:w="15840" w:h="8640"/><w:pgMar w:top="1008" w:bottom="1008" w:left="1008" w:right="1008"/></w:sectPr></w:pPr><w:r><w:t>Cover</w:t></w:r></w:p>'
  const bytes = await buildDocx({
    headerXml: paragraph('Running header'),
    footerXml: paragraph('Running footer'),
    sectPrXml:
      '<w:sectPr><w:pgSz w:w="11520" w:h="8640"/><w:pgMar w:top="1008" w:bottom="1008" w:left="1008" w:right="1008" w:header="480" w:footer="480"/></w:sectPr>',
    bodyXml: `${cover}<w:tbl><w:tblPr><w:tblW w:type="dxa" w:w="4896"/><w:jc w:val="center"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="4896"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:type="dxa" w:w="4896"/></w:tcPr>${Array.from({ length: 38 }, (_, i) => paragraph('Measured line ' + i)).join('')}</w:tc></w:tr></w:tbl>`,
  })
  const { server, address } = await startSdkFixture()
  let host: SdkTestHost | undefined
  try {
    host = await launchSdkTestHost()
    const page = await host.newPage({ viewport: { width: 1280, height: 900 } })
    await page.goto(`http://127.0.0.1:${address.port}/?empty`)
    await page.waitForFunction(() => (window as unknown as FixtureWindow).sdkReady)
    expect(
      await page.evaluate((data) => {
        const { editor, fixture } = window as unknown as FixtureWindow
        fixture.saved = data
        return editor.documents.open()
      }, Array.from(bytes)),
    ).toBe(true)
    const cell = page.locator('.ProseMirror[contenteditable=true] table.doc-table td').first()
    const band = cell.locator('.page-gap-paper').first()
    await expect(band.locator('.page-gap-hf')).toHaveCount(2)
    await page.evaluate(() => document.fonts.ready)
    await cell.locator('p').first().scrollIntoViewIfNeeded()
    const rect = await cell.boundingBox()
    if (!rect) throw new Error('No cell border')
    const geometry = () =>
      band.evaluate((el) => {
        const paper = el.closest('.doc-page')!.getBoundingClientRect()
        const r = el.getBoundingClientRect()
        return [
          r.left - paper.left,
          r.right - paper.right,
          ...Array.from(
            el.querySelectorAll('.page-gap-hf'),
            (strip) => strip.getBoundingClientRect().left - paper.left,
          ),
        ]
      })
    await expect(page.locator('.page-wrap.paper-mixed')).toBeVisible()
    const before = await geometry()
    expect(before[2] - before[0]).toBeGreaterThan(30)
    const assertAligned = async () => {
      const now = await geometry()
      for (const [i, x] of now.entries()) expect(Math.abs(x - before[i])).toBeLessThan(1)
    }
    const x = rect.x + rect.width - 1
    const y = rect.y + 8
    await page.mouse.move(x, y)
    await assertAligned()
    await page.mouse.down()
    await page.mouse.move(x - 48, y, { steps: 4 })
    await assertAligned()
    // Also check frames after the table node is recreated on mouseup. A
    // later pagination pass can otherwise hide an initially misplaced strip.
    const release = await cell.evaluateHandle((td, expected) => {
      const pm = td.closest('.ProseMirror')!
      const error = new Promise<number>((done) => {
        window.addEventListener(
          'mouseup',
          () => {
            let worst = 0
            let frames = 0
            const sample = () => {
              const strips = pm
                .querySelector('table.doc-table .page-gap-paper')
                ?.querySelectorAll('.page-gap-hf')
              if (strips?.length !== expected.length) return done(Infinity)
              const pageLeft = pm.getBoundingClientRect().left
              for (const [i, strip] of Array.from(strips).entries()) {
                worst = Math.max(
                  worst,
                  Math.abs(strip.getBoundingClientRect().left - pageLeft - expected[i]),
                )
              }
              if (++frames === 12) done(worst)
              else requestAnimationFrame(sample)
            }
            requestAnimationFrame(sample)
          },
          { once: true, capture: true },
        )
      })
      return { error }
    }, before.slice(2))
    await page.mouse.up()
    expect(await release.evaluate((result) => result.error)).toBeLessThan(1)
    await release.dispose()
    await assertAligned()
    expect((await cell.boundingBox())!.width).toBeLessThan(rect.width - 32)
  } finally {
    await host?.close()
    await new Promise<void>((done, reject) =>
      server.close((error) => (error ? reject(error) : done())),
    )
  }
})

test('column resizing reflows merged text while the cross-page gutter and running margins stay on paper', async () => {
  const p = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`
  const cell = (body: string, merge = '') =>
    `<w:tc><w:tcPr><w:tcW w:w="3200" w:type="dxa"/>${merge}</w:tcPr>${body}</w:tc>`
  const lines = Array.from({ length: 20 }, (_, i) => p('Continued line ' + i)).join('')
  // The wide cover gives the narrower table section an independent physical sheet per page.
  const cover =
    '<w:p><w:pPr><w:sectPr><w:pgSz w:w="14400" w:h="7200"/></w:sectPr></w:pPr><w:r><w:t>Cover</w:t></w:r></w:p>'
  const bytes = await buildDocx({
    headerXml: p('Running header'),
    footerXml: p('Running footer'),
    sectPrXml:
      '<w:sectPr><w:pgSz w:w="9000" w:h="7200"/><w:pgMar w:top="900" w:bottom="900" w:left="900" w:right="900" w:header="400" w:footer="400"/></w:sectPr>',
    bodyXml:
      cover +
      '<w:tbl><w:tblPr><w:tblW w:w="6400" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="3200"/><w:gridCol w:w="3200"/></w:tblGrid>' +
      `<w:tr>${cell(p('Wrapped words '.repeat(12)), '<w:vMerge w:val="restart"/>')}${cell(p('First'))}</w:tr>` +
      `<w:tr>${cell('<w:p/>', '<w:vMerge/>')}${cell(p('Second'))}</w:tr>` +
      `<w:tr>${cell(lines)}${cell(lines)}</w:tr></w:tbl>`,
  })
  const { server, address } = await startSdkFixture()
  let host: SdkTestHost | undefined
  try {
    host = await launchSdkTestHost()
    const page = await host.newPage({ viewport: { width: 1280, height: 900 } })
    await page.goto(`http://127.0.0.1:${address.port}/?empty`)
    await page.waitForFunction(() => (window as unknown as FixtureWindow).sdkReady)
    expect(
      await page.evaluate((data) => {
        const { editor, fixture } = window as unknown as FixtureWindow
        fixture.saved = data
        return editor.documents.open()
      }, Array.from(bytes)),
    ).toBe(true)
    const table = page.locator('.ProseMirror[contenteditable=true] table.doc-table')
    const merged = table.locator('td[rowspan="2"]')
    const header = table.locator('.page-gap-split-row [data-hf-kind="header"]').first()
    await header.waitFor()
    const sheetIndex = Number(await header.getAttribute('data-hf-page-idx'))
    const runningHeader = page.locator(
      `.ProseMirror .page-gap-hf[data-hf-kind="header"][data-hf-page-idx="${sheetIndex}"]`,
    )
    await page.evaluate(() => document.fonts.ready)
    await merged.evaluate((cell) => cell.scrollIntoView({ block: 'center' }))
    const geometry = () =>
      runningHeader.evaluate((h, index) => {
        const sheets = h.closest('.page-wrap')!.querySelectorAll('.page-sheet')
        const next = sheets[index].getBoundingClientRect()
        const prev = sheets[index - 1].getBoundingClientRect()
        const band = h.closest('.page-gap-paper')!
        const footer = band.querySelector('[data-hf-kind="footer"]')!
        const scroll = h.closest('.editor-scroll')!.scrollTop
        const paper = band.getBoundingClientRect()
        // A stationary painted band can still cover the old line break. Read
        // actual text ranges in both cells of the row that spans the seam.
        const fragments = Array.from(band.closest('tr')!.cells, (td) => {
          const lines = Array.from(td.querySelectorAll(':scope > p'), (p) => {
            const range = document.createRange()
            range.selectNodeContents(p)
            return range.getBoundingClientRect()
          })
          return {
            above: lines.filter((line) => line.bottom <= paper.top + 1).length,
            below: lines.filter((line) => line.top >= paper.bottom - 1).length,
          }
        })
        return {
          fragments,
          sheet: next.top + scroll,
          gap: paper.top - prev.bottom,
          footer: footer.getBoundingClientRect().bottom - prev.bottom,
          header: h.getBoundingClientRect().top - next.top,
        }
      }, sheetIndex)
    const measureCell = () =>
      merged.evaluate((td) => {
        const rect = td.getBoundingClientRect()
        return {
          x: rect.right - 1,
          y: rect.top + 9,
          width: rect.width,
          textHeight: td.querySelector('p')!.getBoundingClientRect().height,
        }
      })
    const cell = await measureCell()
    // The fixture specifies a 900-twip body margin and 400-twip running
    // margins at 100% zoom. Check the physical placement before pinning it.
    await expect.poll(geometry).toMatchObject({
      gap: expect.closeTo(-900 / 15, 0),
      header: expect.closeTo(400 / 15, 0),
      footer: expect.closeTo(-400 / 15, 0),
    })
    const before = await geometry()
    const aligned = async () => {
      const now = await geometry()
      for (const key of ['sheet', 'gap', 'footer', 'header'] as const)
        expect(Math.abs(now[key] - before[key]), key).toBeLessThan(2)
      expect(now.fragments).toHaveLength(2)
      for (const { above, below } of now.fragments) {
        expect(above).toBeGreaterThan(0)
        expect(below).toBeGreaterThan(0)
        expect(above + below, 'all lines clear the paper band').toBe(20)
      }
      return now.fragments[0].above
    }
    const guide = page.locator('.doc-drag-guide[data-kind="column"]')
    for (const cancel of [true, false]) {
      const { x, y } = await measureCell()
      await page.mouse.move(x - 9, y)
      await page.mouse.move(x, y)
      await page.mouse.down()
      await page.mouse.move(x - 60, y, { steps: 4 })
      await expect(guide).toBeVisible()
      await expect(guide).toHaveCSS('border-left-style', 'dashed')
      expect(Math.abs((await guide.boundingBox())!.x - (x - 60))).toBeLessThan(1.5)
      expect(await measureCell()).toMatchObject({ width: cell.width, textHeight: cell.textHeight })
      expect(await aligned()).toBe(before.fragments[0].above)
      if (cancel) await page.keyboard.press('Escape')
      await page.mouse.up()
      await expect(guide).toHaveCount(0)
      if (cancel) {
        expect(await measureCell()).toMatchObject({
          width: cell.width,
          textHeight: cell.textHeight,
        })
        expect(await aligned()).toBe(before.fragments[0].above)
        continue
      }

      await expect.poll(async () => (await measureCell()).width).toBeLessThan(cell.width - 50)
      const resized = await measureCell()
      expect(resized.textHeight).toBeGreaterThan(cell.textHeight + 10)
      expect(await aligned()).toBeLessThan(before.fragments[0].above)
      await merged.locator('p').click()
      await page.keyboard.press('ControlOrMeta+z')
      await expect
        .poll(async () => Math.abs((await measureCell()).width - cell.width))
        .toBeLessThan(1)
      await expect(aligned).toPass({ timeout: 5_000 })
      await page.keyboard.press('ControlOrMeta+Shift+z')
      await expect.poll(async () => (await measureCell()).width).toBeCloseTo(resized.width, 0)
      await expect(aligned).toPass({ timeout: 5_000 })
    }
  } finally {
    await host?.close()
    await new Promise<void>((done, reject) =>
      server.close((error) => (error ? reject(error) : done())),
    )
  }
})

test('refreshing a page-leading TOC field keeps every paper band in the same layout pass', async () => {
  const title = 'Chapter'
  const entries = Array.from({ length: 30 }, () => ({ level: 1, text: title, pageNo: 99 }))
  const bytes = await buildDocx({
    sectPrXml:
      '<w:sectPr><w:pgSz w:w="10800" w:h="6000"/><w:pgMar w:top="720" w:bottom="720" w:left="720" w:right="720"/></w:sectPr>',
    bodyXml:
      '<w:p><w:r><w:t>Edit here</w:t></w:r></w:p>' +
      generateTocFieldXml(entries).join('') +
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:pageBreakBefore/></w:pPr><w:r><w:t>${title}</w:t></w:r></w:p>`,
  })
  const { server, address } = await startSdkFixture()
  let host: SdkTestHost | undefined
  try {
    host = await launchSdkTestHost()
    const page = await host.newPage()
    await page.goto(`http://127.0.0.1:${address.port}/?empty`)
    await page.waitForFunction(() => (window as unknown as FixtureWindow).sdkReady)
    expect(
      await page.evaluate((data) => {
        const w = window as unknown as FixtureWindow
        w.fixture.saved = data
        return w.editor.documents.open()
      }, Array.from(bytes)),
    ).toBe(true)
    const pm = page.locator('.editor-scroll .ProseMirror[contenteditable=true]')
    await expect(
      pm.locator('.page-gap + .doc-toc-line, .page-gap + * .doc-toc-line').first(),
    ).toBeAttached()
    await pm.getByText('Edit here', { exact: true }).click()
    await page.keyboard.press(process.platform === 'darwin' ? 'Alt+Meta+g' : 'Control+g')
    const goTo = page.locator('.find-panel')
    await goTo.locator('.find-goto-input').fill('2')
    const monitor = await pm.evaluateHandle((root) => {
      const w = window as Window & { __pageDebug: { pageCuts: PageCut[] } }
      const samples: { planned: number; mounted: number; endsOnPaper: boolean }[] = []
      let previous = w.__pageDebug
      const observer = new MutationObserver(() => {
        if (previous === w.__pageDebug || root.querySelector('.doc-toc-page')?.textContent === '99')
          return
        previous = w.__pageDebug
        const cuts = previous.pageCuts
        const gaps = Array.from(root.querySelectorAll('.page-gap:not(.page-gap-carry)'))
        const last = gaps.at(-1)
        const heading = root.lastElementChild
        samples.push({
          planned: cuts.length - 1,
          mounted: gaps.length,
          endsOnPaper:
            cuts.slice(1).every((c) => c.gap?.flowTopPx !== undefined) &&
            !!last &&
            !!heading &&
            heading.getBoundingClientRect().top >= last.getBoundingClientRect().bottom - 1,
        })
      })
      observer.observe(root, { subtree: true, attributes: true, childList: true })
      return {
        finish: () => {
          observer.disconnect()
          return samples
        },
      }
    })
    await pm.getByText('Edit here', { exact: true }).click()
    await page.keyboard.press('End')
    await page.keyboard.press('Enter')
    const firstPage = pm.locator('.doc-toc-page').first()
    await expect(firstPage).not.toHaveText('99')
    const samples = await monitor.evaluate((m) => m.finish())
    expect(samples.length).toBeGreaterThan(0)
    for (const pass of samples) {
      expect(pass.mounted).toBe(pass.planned)
      expect(pass.endsOnPaper).toBe(true)
    }
    await goTo.locator('.find-action-primary').click()
    await expect(goTo.locator('.find-hint-miss')).toHaveCount(0)
    await expect(pm.locator('.page-gap + .ProseMirror-selectednode')).toHaveCount(1)
    const saved = await page.evaluate(async () => {
      const w = window as unknown as FixtureWindow
      if (!(await w.editor.documents.save())) throw Error('Save failed')
      return w.fixture.saved
    })
    const archive = await JSZip.loadAsync(Uint8Array.from(saved))
    const xml = await archive.file('word/document.xml')!.async('string')
    expect(xml).not.toMatch(/<w:t[^>]*>99<\/w:t>/)
    expect(xml).toContain(`>${await firstPage.textContent()}</w:t>`)
  } finally {
    await host?.close()
    await new Promise<void>((done, reject) =>
      server.close((error) => (error ? reject(error) : done())),
    )
  }
})

test('a small drag on a continued row changes its document height by the mouse delta', async () => {
  const paragraph = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`
  const cell = (text: string) =>
    `<w:tc><w:tcPr><w:tcW w:type="dxa" w:w="3200"/></w:tcPr>${text}</w:tc>`
  const lines = Array.from({ length: 26 }, (_, i) => paragraph('Line ' + i)).join('')
  const bytes = await buildDocx({
    headerXml: paragraph('Header'),
    footerXml: paragraph('Footer'),
    sectPrXml:
      '<w:sectPr><w:pgSz w:w="9000" w:h="7200"/><w:pgMar w:top="900" w:bottom="900" w:left="900" w:right="900" w:header="400" w:footer="400"/></w:sectPr>',
    bodyXml: `<w:tbl><w:tblPr><w:tblW w:type="dxa" w:w="6400"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="3200"/><w:gridCol w:w="3200"/></w:tblGrid><w:tr>${cell(lines)}${cell(lines)}</w:tr><w:tr>${cell(paragraph('After'))}${cell(paragraph('End'))}</w:tr></w:tbl>`,
  })
  const { server, address } = await startSdkFixture()
  let host: SdkTestHost | undefined
  try {
    host = await launchSdkTestHost()
    const page = await host.newPage({ viewport: { width: 1280, height: 900 } })
    await page.goto(`http://127.0.0.1:${address.port}/?empty`)
    await page.waitForFunction(() => (window as unknown as FixtureWindow).sdkReady)
    expect(
      await page.evaluate((data) => {
        const { editor, fixture } = window as unknown as FixtureWindow
        fixture.saved = data
        return editor.documents.open()
      }, Array.from(bytes)),
    ).toBe(true)
    const table = page.locator('.ProseMirror[contenteditable=true] table.doc-table').first()
    const row = table.locator('tr:not(.page-gap,.page-repeat-header)').first()
    const pm = table.locator('xpath=ancestor::*[contains(@class,"ProseMirror")][1]')
    const band = row.locator('.page-gap-split-row').first()
    await band.scrollIntoViewIfNeeded()
    const paper = await band.evaluate((el) => {
      const rect = el.getBoundingClientRect()
      const cell = el.closest('tr')!.cells[0].getBoundingClientRect()
      return { x: cell.right - 1, above: rect.top - 6, middle: rect.top + rect.height / 2 }
    })
    await page.mouse.move(paper.x, paper.above)
    await expect(pm).toHaveClass(/\bresize-cursor\b/)
    await expect(row.locator('.table-border-column-cell')).toHaveCount(1)
    await page.mouse.move(paper.x, paper.middle)
    await expect(pm).not.toHaveClass(/\bresize-cursor\b/)
    await expect(row.locator('.table-border-column-cell')).toHaveCount(0)
    await table.getByText('After', { exact: true }).scrollIntoViewIfNeeded()
    const before = await row.evaluate((el) => {
      const tr = el as HTMLTableRowElement
      const box = tr.getBoundingClientRect()
      const first = tr.cells[0].getBoundingClientRect()
      const bands = Array.from(
        tr.querySelectorAll('.page-gap-split-row'),
        (band) => band.getBoundingClientRect().height,
      )
      const scale = first.width / tr.cells[0].offsetWidth
      return {
        x: first.left + first.width / 2,
        y: box.bottom - 1,
        bottom: box.bottom,
        scale,
        body:
          (box.height - bands.reduce((a, b) => a + b, 0)) / scale -
          Number(tr.dataset.splitExtra || 0),
      }
    })
    await page.mouse.move(before.x, before.y)
    await expect(row).toHaveClass(/table-border-row/)
    await page.mouse.down()
    await page.mouse.move(before.x, before.y + 8, { steps: 4 })
    const rowGuide = page.locator('.doc-drag-guide[data-kind="row"]')
    await expect(rowGuide).toBeVisible()
    await expect(rowGuide).toHaveCSS('border-top-style', 'dashed')
    expect(Math.abs((await rowGuide.boundingBox())!.y - before.bottom - 8)).toBeLessThan(1.5)
    expect(await row.evaluate((tr) => tr.getBoundingClientRect().bottom)).toBe(before.bottom)
    await page.mouse.up()
    await expect(rowGuide).toHaveCount(0)
    // A new minimum can move a fragment to the next page. Compare its settled
    // layout with a fresh import instead of requiring the old screen position.
    const heightOnPage = () => row.evaluate((el) => el.getBoundingClientRect().height)
    const settled = await heightOnPage()
    const saved = await page.evaluate(async () => {
      const { editor, fixture } = window as unknown as FixtureWindow
      if (!(await editor.documents.save())) throw new Error('Save failed')
      return fixture.saved
    })
    const archive = await JSZip.loadAsync(Uint8Array.from(saved))
    const xml = await archive.file('word/document.xml')!.async('string')
    const height = await page.evaluate((doc) => {
      const attrs = new DOMParser()
        .parseFromString(doc, 'application/xml')
        .getElementsByTagNameNS('*', 'trHeight')[0]
      return Number(attrs?.getAttributeNS(attrs.namespaceURI, 'val'))
    }, xml)
    // w:trHeight uses twentieths of a point and must exclude physical page margins.
    expect(height).toBeGreaterThan(0)
    expect(Math.abs(height / 15 - before.body - 8 / before.scale)).toBeLessThan(5)
    expect(
      await page.evaluate(() => (window as unknown as FixtureWindow).editor.documents.open()),
    ).toBe(true)
    await expect.poll(async () => Math.abs((await heightOnPage()) - settled)).toBeLessThan(1.5)

    const first = table.getByText('After', { exact: true }).locator('xpath=ancestor::td[1]')
    await first.scrollIntoViewIfNeeded()
    const edges = () =>
      first.evaluate((cell) => {
        const rect = cell.getBoundingClientRect()
        return {
          left: rect.left,
          right: rect.right,
          y: rect.top + rect.height / 2,
          tableRight: cell.closest('table')!.getBoundingClientRect().right,
        }
      })
    const hoverColumn = async () => {
      const e = await edges()
      await page.mouse.move(e.right - 12, e.y)
      await page.mouse.move(e.right - 1, e.y)
      await expect(pm).toHaveClass(/\bresize-cursor\b/)
    }
    await hoverColumn()
    await page.mouse.wheel(0, -110)
    await expect(pm).not.toHaveClass(/\bresize-cursor\b/)
    await first.scrollIntoViewIfNeeded()
    await hoverColumn()
    await page.evaluate(() => window.dispatchEvent(new Event('blur')))
    await expect(pm).not.toHaveClass(/\bresize-cursor\b/)
    await expect(pm.locator('.table-border-column-cell')).toHaveCount(0)

    const edge = await edges()
    await page.mouse.move(edge.left + 1, edge.y)
    await expect(table).toHaveClass(/table-border-start/)
    // The margin-comment layer synchronizes its page scrollers after save.
    await first.evaluate((cell) => {
      const viewport = cell.ownerDocument.body.appendChild(document.createElement('div'))
      viewport.className = 'comment-page'
      viewport.dispatchEvent(new Event('scroll'))
      viewport.remove()
    })
    await expect(table).toHaveClass(/table-border-start/)
    // Restoring the scroll offset still queues a native scroll event.
    await first.evaluate(async (cell) => {
      const scroll = cell.closest('.editor-scroll')!
      const top = scroll.scrollTop
      scroll.scrollTop = top > 0 ? top - 10 : 10
      scroll.scrollTop = top
      await new Promise<void>((done) =>
        requestAnimationFrame(() => requestAnimationFrame(() => done())),
      )
    })
    await expect(table).toHaveClass(/table-border-start/)
    await page.mouse.down()
    await page.mouse.move(edge.left + 7, edge.y, { steps: 3 })
    const columnGuide = page.locator('.doc-drag-guide[data-kind="column"]')
    await expect(columnGuide).toBeVisible()
    expect(Math.abs((await columnGuide.boundingBox())!.x - (edge.left + 7))).toBeLessThan(1.5)
    expect(await edges()).toEqual(edge)
    await page.mouse.up()
    await expect(columnGuide).toHaveCount(0)
    await expect.poll(async () => Math.abs((await edges()).left - edge.left - 6)).toBeLessThan(1.5)
    expect(Math.abs((await edges()).tableRight - edge.tableRight)).toBeLessThan(1.5)
  } finally {
    await host?.close()
    await new Promise<void>((done, reject) =>
      server.close((error) => (error ? reject(error) : done())),
    )
  }
})

test('a pathless SDK document paginates large content by default and preserves edits on reopen', async () => {
  const pageCount = 12
  // Hidden authored text crosses the lite threshold without adding visible pages.
  const hidden = `<w:r><w:rPr><w:vanish/></w:rPr><w:t>${'x'.repeat(445_000)}</w:t></w:r>`
  const bytes = await buildDocx({
    bodyXml: Array.from(
      { length: pageCount },
      (_, i) =>
        `<w:p>${i ? '<w:pPr><w:pageBreakBefore/></w:pPr>' : ''}<w:r><w:t>Sheet ${i + 1}</w:t></w:r>${i === 0 ? hidden : ''}</w:p>`,
    ).join(''),
  })
  const { server, address } = await startSdkFixture()
  let browser: SdkTestHost | undefined
  try {
    browser = await launchSdkTestHost()
    const page = await browser.newPage({ viewport: { width: 1280, height: 720 } })
    await page.goto(`http://127.0.0.1:${address.port}/?empty`)
    await page.waitForFunction(() => (window as unknown as FixtureWindow).sdkReady)
    expect(
      await page.evaluate(async (bytes) => {
        const { fixture, editor } = window as unknown as FixtureWindow
        fixture.saved = bytes
        return editor.documents.open()
      }, Array.from(bytes)),
    ).toBe(true)
    const surface = page.locator('[data-model-viewport][aria-busy="false"]')
    const bodies = surface.locator('.ProseMirror[contenteditable=true]')
    await expect(page.locator('.status-page')).toHaveText(`Page 1 of ${pageCount}`)
    await expect(bodies.first()).toContainText('Sheet 1')
    expect(await bodies.count()).toBeLessThanOrEqual(3)

    const scrollToEnd = () =>
      page.locator('.editor-scroll').evaluate((el) => {
        el.scrollTop = el.scrollHeight
      })
    const first = bodies.locator('p').filter({ hasText: /^Sheet 1(?:x|$)/ })
    await first.click()
    await page.keyboard.press('Control+End')
    const last = bodies.getByText(`Sheet ${pageCount}`, { exact: true })
    await expect(last).toBeInViewport()
    await expect(
      bodies.filter({ has: page.getByText(`Sheet ${pageCount}`, { exact: true }) }),
    ).toBeFocused()
    await page.keyboard.insertText(' edited')
    const edited = `Sheet ${pageCount} edited`
    await expect(bodies.getByText(edited, { exact: true })).toBeVisible()
    await page.keyboard.press('Control+Home')
    await expect(first).toBeInViewport()
    await expect(bodies.filter({ hasText: 'Sheet 1' }).first()).toBeFocused()
    await page.keyboard.insertText('start ')
    await expect(bodies.locator('p').filter({ hasText: /^start Sheet 1(?:x|$)/ })).toBeVisible()
    expect(
      await page.evaluate(async () => {
        const { editor, fixture } = window as unknown as FixtureWindow
        await editor.documents.save()
        return {
          path: editor.documents.state()?.path,
          saves: fixture.saveKinds,
          opened: await editor.documents.open(),
        }
      }),
    ).toEqual({ path: null, saves: [false], opened: true })
    await expect(surface).toBeVisible()
    await scrollToEnd()
    await expect(bodies.getByText(edited, { exact: true })).toBeVisible()
    expect(await bodies.count()).toBeLessThanOrEqual(3)

    // A real page break at the beginning changes the measured extent. The
    // one-shot scroll is issued before the new pagination is committed.
    await page.locator('.editor-scroll').evaluate((el) => {
      el.scrollTop = 0
    })
    const editedFirst = bodies.locator('p').filter({ hasText: /^start Sheet 1(?:x|$)/ })
    await expect(editedFirst).toBeInViewport()
    await editedFirst.click()
    await page.keyboard.press('Home')
    await page.keyboard.press('ControlOrMeta+Enter')
    expect(
      await page.locator('.editor-scroll').evaluate((el) => {
        const busy = el.querySelector('[data-model-viewport]')?.getAttribute('aria-busy')
        el.scrollTop = el.scrollHeight
        return busy
      }),
    ).toBe('true')
    await expect(page.locator('.status-page')).toHaveText(
      `Page ${pageCount + 1} of ${pageCount + 1}`,
    )
    await expect(bodies.getByText(edited, { exact: true })).toBeVisible()
    await expect
      .poll(() =>
        page
          .locator('.editor-scroll')
          .evaluate((el) => Math.abs(el.scrollHeight - el.clientHeight - el.scrollTop)),
      )
      .toBeLessThanOrEqual(2)
  } finally {
    await browser?.close()
    await new Promise<void>((done, reject) =>
      server.close((error) => (error ? reject(error) : done())),
    )
  }
})

test('a browser host owns pathless storage while native inspection and advisory annotations keep their semantics', async () => {
  test.setTimeout(120_000)
  const { server, address } = await startSdkFixture()
  let browser: SdkTestHost | undefined
  const errors: string[] = []
  try {
    browser = await launchSdkTestHost()
    const platforms = sdkHostIsElectron ? [process.platform] : ['MacIntel', 'Win32', 'Linux x86_64']
    for (const platform of platforms) {
      const layoutPage = await browser.newPage({ viewport: { width: 1360, height: 900 } })
      try {
        if (!sdkHostIsElectron) {
          await layoutPage.addInitScript((platform) => {
            Object.defineProperty(navigator, 'platform', { get: () => platform })
          }, platform)
        }
        await layoutPage.goto(`http://127.0.0.1:${address.port}/`)
        await layoutPage.waitForFunction(() => (window as unknown as FixtureWindow).sdkReady)
        for (const theme of ['light', 'dark']) {
          await layoutPage.evaluate(
            (theme) => document.documentElement.setAttribute('data-theme', theme),
            theme,
          )
          const tabs = layoutPage.locator('.ribbon-tabs')
          await expect(tabs).toHaveCSS('padding-left', '10px')
          await expect(tabs).toHaveCSS('padding-right', '10px')
          await expect(tabs).toHaveCSS('-webkit-app-region', 'no-drag')
          const file = await layoutPage
            .getByRole('button', { name: 'File', exact: true })
            .boundingBox()
          const save = await layoutPage.locator('.qa-btn').first().boundingBox()
          const row = await tabs.boundingBox()
          expect(file!.x - row!.x, `${platform} ${theme} File inset`).toBe(10)
          // Native File styling has a 6px margin plus the row's 2px gap.
          expect(save!.x - file!.x - file!.width, `${platform} ${theme} File/Save gap`).toBe(8)
          await layoutPage.screenshot({
            path: test.info().outputPath(`embedded-${platform.split(' ')[0]}-${theme}.png`),
          })
          await layoutPage.locator('.ProseMirror').first().click()
          await layoutPage.keyboard.insertText('Focus fixture')
          const fileButton = layoutPage.getByRole('button', { name: 'File', exact: true })
          await fileButton.click()
          const entries = layoutPage.getByRole('menuitem')
          await expect(entries.first()).toBeFocused()
          await expect(entries.first()).toHaveCSS('outline-style', 'none')
          await expect(entries.first()).toHaveCSS('background-color', 'rgba(0, 0, 0, 0)')
          await layoutPage.keyboard.press('ArrowDown')
          await expect(entries.nth(1)).toBeFocused()
          await expect(entries.nth(1)).toHaveCSS('outline-style', 'solid')
          const focusColor = await entries
            .nth(1)
            .evaluate((item) => getComputedStyle(item).outlineColor)
          await layoutPage.keyboard.press('Escape')
          await expect(fileButton).toBeFocused()
          await expect(fileButton).toHaveCSS('outline-style', 'solid')
          await expect(fileButton).toHaveCSS('outline-color', focusColor)
          await expect(fileButton).toHaveCSS('outline-offset', '2px')
          await layoutPage.keyboard.press('ArrowUp')
          await expect(entries.last()).toBeFocused()
          await layoutPage.keyboard.press('Home')
          await expect(entries.first()).toBeFocused()
          await layoutPage.keyboard.press('Tab')
          await expect(layoutPage.getByRole('menu')).toHaveCount(0)
          await expect(layoutPage.locator('.qa-btn').first()).toBeFocused()
          await layoutPage.keyboard.press('Shift+Tab')
          await expect(fileButton).toBeFocused()
          await expect(fileButton).toHaveCSS('outline-style', 'solid')
          await layoutPage.keyboard.press('Enter')
          await expect(entries.first()).toBeFocused()
          await expect(entries.first()).toHaveCSS('outline-style', 'solid')
          await layoutPage.keyboard.press('Escape')
        }
      } finally {
        await layoutPage.close()
      }
    }
    const page = await browser.newPage()
    const compactShortcut = process.platform === 'darwin' ? 'Meta+Alt+k' : 'Control+Alt+k'
    page.on('pageerror', (error) => errors.push(error.message))
    await page.goto(`http://127.0.0.1:${address.port}/?empty`)
    await page.waitForFunction(() => (window as unknown as FixtureWindow).sdkReady)
    expect(
      await page.evaluate(() => (window as unknown as FixtureWindow).editor.documents.state()),
    ).toBeNull()
    expect(
      await page.evaluate(() => (window as unknown as FixtureWindow).editor.documents.new()),
    ).toBe(true)
    const body = page.locator('.ProseMirror').first()
    const autoSaveInput = page.locator('.autosave-toggle input')
    await expect(autoSaveInput).toBeEnabled()
    await expect(autoSaveInput).toBeChecked()
    await page.locator('.autosave-toggle').click()
    await expect(autoSaveInput).not.toBeChecked()
    await body.click()
    await page.keyboard.insertText('same same same [invalid')
    await page.evaluate(() => window.dispatchEvent(new Event('blur')))
    await page.waitForTimeout(350)
    expect(
      await page.evaluate(() => (window as unknown as FixtureWindow).fixture.saveKinds),
    ).toEqual([])
    expect(
      await page.evaluate(
        () => (window as unknown as { checkClose(): { autoSave: boolean } }).checkClose().autoSave,
      ),
    ).toBe(false)
    await page.locator('.autosave-toggle').click()
    await expect(autoSaveInput).toBeChecked()
    expect(
      await page.evaluate(
        () => (window as unknown as { checkClose(): { autoSave: boolean } }).checkClose().autoSave,
      ),
    ).toBe(true)
    const instructionInput = page.locator('.ai-ask-pop-input')
    const selectFixtureText = async (text: string) => {
      await body.focus()
      // Exercise the real DOM selection without relying on platform word-navigation shortcuts.
      await body.evaluate((element, value) => {
        const walker = document.createTreeWalker(element, NodeFilter.SHOW_TEXT)
        for (let node = walker.nextNode(); node; node = walker.nextNode()) {
          const start = node.textContent!.indexOf(value)
          if (start < 0) continue
          window.getSelection()!.setBaseAndExtent(node, start, node, start + value.length)
          document.dispatchEvent(new Event('selectionchange'))
          return
        }
        throw new Error(`Missing selection fixture: ${value}`)
      }, text)
      await expect.poll(() => page.evaluate(() => window.getSelection()?.toString())).toBe(text)
    }
    const openSelectionPrompt = async () => {
      await selectFixtureText('same')
      await expect(page.locator('.ai-ask-trigger')).toBeVisible()
      await page.locator('.ai-ask-trigger').click()
      await expect(instructionInput).toBeFocused()
      await expect(page.locator('.ai-ask-pop-sub')).toHaveText('same')
      await expect(page.locator('.doc-inactive-selection')).toBeVisible()
    }
    for (const cancel of ['close', 'escape', 'outside']) {
      await openSelectionPrompt()
      await instructionInput.fill('Do not submit this')
      if (cancel === 'close') await page.locator('.ai-ask-pop-close').click()
      else if (cancel === 'escape') await page.keyboard.press('Escape')
      else await page.getByRole('button', { name: 'View', exact: true }).click()
      await expect(instructionInput).toHaveCount(0)
      if (cancel !== 'outside') await expect(body).toBeFocused()
      await expect(page.locator('.doc-inactive-selection')).toHaveCount(0)
      expect(
        await page.evaluate(() => (window as unknown as FixtureWindow).fixture.agentActions),
      ).toEqual([])
    }
    await page.getByRole('button', { name: 'Home', exact: true }).click()
    for (const confirm of ['button', 'enter']) {
      await openSelectionPrompt()
      await expect(page.locator('.ai-ask-confirm')).toBeDisabled()
      await instructionInput.fill('Polish this passage without changing its meaning')
      if (confirm === 'button') await page.locator('.ai-ask-confirm').click()
      else await page.keyboard.press('Enter')
      await expect(instructionInput).toHaveCount(0)
      await expect
        .poll(() =>
          page.evaluate(() => (window as unknown as FixtureWindow).fixture.agentActions.length),
        )
        .toBe(confirm === 'button' ? 1 : 2)
      const action = await page.evaluate(() =>
        (window as unknown as FixtureWindow).fixture.agentActions.at(-1)!,
      )
      expect(action).toMatchObject({
        kind: 'edit',
        instruction: 'Polish this passage without changing its meaning',
      })
      expect(action.context).toContain('Selected text (4 characters): "same"')
      await selectFixtureText('invalid')
      await expect
        .poll(() =>
          page.evaluate(() => {
            const live = (window as unknown as FixtureWindow).editor.runtime.connect({
              id: 'await-live-selection',
            })
            try {
              return live.context().text
            } finally {
              live.close()
            }
          }),
        )
        .not.toBe(action.context)
      const binding = await page.evaluate(async (action) => {
        const { editor } = window as unknown as FixtureWindow
        const bound = await editor.commands.handle({
          requestId: crypto.randomUUID(),
          callerId: 'external-agent',
          bindingId: action.bindingId,
          command: 'read_document',
          payload: {},
        })
        const live = editor.runtime.connect({ id: 'live-selection' })
        try {
          return { bound, live: live.context() }
        } finally {
          live.close()
        }
      }, action)
      expect(binding.bound).toMatchObject({ documentId: action.documentId, text: action.context })
      expect((binding.bound as { text: string }).text).not.toBe(binding.live.text)
    }
    const assistant = page.getByRole('button', { name: 'Workspace assistant', exact: true })
    await expect(page.getByRole('button', { name: 'Genspark AI', exact: true })).toBeVisible()
    await page.evaluate((icon) => {
      const { editor } = window as unknown as FixtureWindow
      editor.ui.ribbon.set({
        documentToken: editor.documents.state()!.documentToken,
        assistantButton: { label: 'Workspace assistant', icon: `data:image/png;base64,${icon}` },
      })
    }, image)
    await expect(assistant).toBeVisible()
    await expect(assistant.locator('img')).toHaveAttribute('src', `data:image/png;base64,${image}`)
    await expect(assistant.locator('img')).toHaveCSS('width', '26px')
    await expect(assistant.locator('xpath=../..').locator('.ribbon-group-label')).toHaveText(
      'Workspace assistant',
    )
    await expect(page.getByRole('button', { name: 'Genspark AI', exact: true })).toHaveCount(0)
    await assistant.click()
    expect(
      await page.evaluate(() => (window as unknown as FixtureWindow).fixture.agentActions.at(-1)),
    ).toMatchObject({ kind: 'ask', instruction: '' })
    await page.evaluate(() => {
      const { editor } = window as unknown as FixtureWindow
      editor.ui.ribbon.set({
        documentToken: editor.documents.state()!.documentToken,
        assistantButton: { label: 'Workspace assistant', visible: false },
      })
    })
    await expect(assistant).toHaveCount(0)
    await expect(page.getByRole('button', { name: 'AI Summarize', exact: true })).toBeVisible()
    await page.evaluate(() => (window as unknown as FixtureWindow).editor.ui.ribbon.reset())
    await expect(page.getByRole('button', { name: 'Genspark AI', exact: true })).toBeVisible()
    const bodyInstance = await body.elementHandle()
    const beforeMenu = await page.evaluate(() => {
      const target = window as unknown as FixtureWindow
      const { editor } = target
      const state = editor.documents.state()!
      editor.ui.fileMenu.onAction((event) => target.fixture.menuActions.push(event))
      editor.ui.fileMenu.set({
        documentToken: state.documentToken,
        items: [
          { type: 'command', id: 'save', command: 'save' },
          {
            type: 'submenu',
            id: 'workflow',
            label: 'Workflow',
            items: [{ type: 'action', id: 'publish', actionId: 'host.publish', label: 'Publish' }],
          },
        ],
      })
      return { snapshot: editor.inspection.snapshot(), state }
    })
    await page.getByRole('button', { name: 'File', exact: true }).click()
    await expect(page.getByRole('menu', { name: 'File', exact: true })).toBeVisible()
    await page.evaluate((icon) => {
      const { editor, fixture } = window as unknown as FixtureWindow
      const configuration: DocsRibbonConfiguration = {
        documentToken: editor.documents.state()!.documentToken,
        tabs: [
          {
            id: 'extension.tools',
            label: 'Extension tools',
            groups: [
              {
                id: 'extension-group',
                label: 'Extension',
                items: [
                  {
                    type: 'button',
                    id: 'inspect',
                    label: 'Inspect',
                    actionId: 'extension.inspect',
                    pressed: false,
                  },
                ],
              },
            ],
          },
        ],
        groups: [
          {
            tabId: 'home',
            id: 'extension-home',
            label: 'Home tools',
            items: [
              {
                type: 'button',
                id: 'home-action',
                label: 'Home action',
                actionId: 'extension.home',
              },
              {
                type: 'button',
                id: 'home-parity-image',
                label: 'Convert',
                actionId: 'extension.parity',
                icon: `data:image/png;base64,${icon}`,
              },
              {
                type: 'button',
                id: 'home-parity-fallback',
                label: 'Convert',
                actionId: 'extension.parity',
              },
              {
                type: 'menu',
                id: 'home-parity-menu',
                label: 'Convert',
                items: [
                  {
                    type: 'action',
                    id: 'home-parity-action',
                    label: 'Run',
                    actionId: 'extension.parity',
                  },
                ],
              },
            ],
          },
          {
            tabId: 'view',
            id: 'extension-view',
            label: 'View tools',
            items: [
              {
                type: 'menu',
                id: 'view-menu',
                label: 'View actions',
                items: [
                  {
                    type: 'action',
                    id: 'view-action',
                    label: 'View action',
                    actionId: 'extension.view',
                  },
                  {
                    type: 'submenu',
                    id: 'view-nested',
                    label: 'Nested actions',
                    items: [
                      {
                        type: 'action',
                        id: 'nested-action',
                        label: 'Nested action',
                        actionId: 'extension.nested',
                      },
                    ],
                  },
                ],
              },
              {
                type: 'button',
                id: 'native-parity',
                label: 'Read Mode',
                actionId: 'extension.parity',
                icon: `data:image/png;base64,${icon}`,
              },
            ],
          },
        ],
        quickAccess: [
          {
            type: 'button',
            id: 'quick-action',
            label: 'Quick action',
            actionId: 'extension.quick',
            pressed: true,
            icon: `data:image/png;base64,${icon}`,
          },
        ],
      }
      const setPanelOpen = (open: boolean) => {
        const button = configuration.tabs![0].groups[0].items[0]
        if (button.type === 'button') button.pressed = open
        editor.ui.ribbon.set(configuration)
      }
      ;(window as unknown as FixtureWindow).setExtensionPanelOpen = setPanelOpen
      editor.ui.ribbon.onAction((event) => {
        fixture.ribbonActions.push(event)
        if (event.actionId === 'extension.inspect') setPanelOpen(true)
      })
      editor.ui.ribbon.set(configuration)
    }, image)
    // Updating external controls must leave an unrelated native menu open.
    await expect(page.getByRole('menu', { name: 'File', exact: true })).toBeVisible()
    await page.keyboard.press('Escape')
    await expect(page.getByRole('button', { name: 'Home', exact: true })).toBeVisible()
    const measureHomeParity = () =>
      page.evaluate(() => {
        const measure = (button: Element) => {
          const style = getComputedStyle(button)
          const box = button.getBoundingClientRect()
          const glyph = button.querySelector('svg,img')!.getBoundingClientRect()
          return {
            height: box.height,
            top: box.top,
            glyphWidth: glyph.width,
            glyphHeight: glyph.height,
            font: style.font,
            padding: style.padding,
            gap: style.gap,
            plateHeight: button.querySelector('.rb-big-icon')!.getBoundingClientRect().height,
          }
        }
        const native = Array.from(
          document.querySelectorAll('.ribbon-group:not([data-ribbon-extension]) .rb-big'),
        ).find((button) => button.textContent?.trim() === 'Convert')!
        return {
          native: measure(native),
          styles: measure(document.querySelector('.rb-styles-gallery')!),
          extensions: Array.from(
            document.querySelectorAll(
              '[data-ribbon-extension="extension-home"] button[aria-label="Convert"]',
            ),
          ).map(measure),
        }
      })
    for (const theme of ['light', 'dark']) {
      await page.evaluate(
        (theme) => document.documentElement.setAttribute('data-theme', theme),
        theme,
      )
      for (const compact of [false, true]) {
        if (compact) await page.keyboard.press(compactShortcut)
        const parity = await measureHomeParity()
        expect(parity.native.glyphWidth).toBe(22)
        expect(parity.styles).toEqual(parity.native)
        expect(parity.extensions).toHaveLength(3)
        for (const extension of parity.extensions) expect(extension).toEqual(parity.native)
      }
      await page.keyboard.press(compactShortcut)
    }
    await page.evaluate(() => document.documentElement.setAttribute('data-theme', 'light'))
    await page.getByRole('button', { name: 'Home action', exact: true }).click()
    await page.getByRole('button', { name: 'Extension tools', exact: true }).click()
    const panelButton = page.getByRole('button', { name: 'Inspect', exact: true })
    await expect(panelButton).toHaveAttribute('aria-pressed', 'false')
    const releasedColor = await panelButton
      .locator('.rb-big-icon')
      .evaluate((plate) => getComputedStyle(plate).backgroundColor)
    await panelButton.click()
    await expect(panelButton).toHaveAttribute('aria-pressed', 'true')
    await expect(panelButton).toHaveClass(/active/)
    expect(
      await panelButton
        .locator('.rb-big-icon')
        .evaluate((plate) => getComputedStyle(plate).backgroundColor),
    ).not.toBe(releasedColor)
    await page.evaluate(() => (window as unknown as FixtureWindow).setExtensionPanelOpen(false))
    await expect(panelButton).toHaveAttribute('aria-pressed', 'false')
    await expect(panelButton).not.toHaveClass(/active/)
    const quickButton = page.getByRole('button', { name: 'Quick action', exact: true })
    const pressedQuickColor = await quickButton.evaluate(
      (button) => getComputedStyle(button).backgroundColor,
    )
    await quickButton.click()
    expect(await quickButton.evaluate((button) => getComputedStyle(button).backgroundColor)).toBe(
      pressedQuickColor,
    )
    await expect(page.getByRole('button', { name: 'Quick action', exact: true })).toHaveAttribute(
      'aria-pressed',
      'true',
    )
    await page.getByRole('button', { name: 'View', exact: true }).click()
    const measureNativeParity = () =>
      page.evaluate(() => {
        const measure = (button: HTMLButtonElement) => {
          const style = getComputedStyle(button)
          const box = button.getBoundingClientRect()
          const plate = button.querySelector('.rb-big-icon')!.getBoundingClientRect()
          const glyph = button.querySelector('svg,img')!.getBoundingClientRect()
          return {
            width: box.width,
            height: box.height,
            top: box.top,
            font: style.font,
            lineHeight: style.lineHeight,
            padding: style.padding,
            gap: style.gap,
            plateHeight: plate.height,
            glyphWidth: glyph.width,
            glyphHeight: glyph.height,
          }
        }
        return {
          native: measure(
            Array.from(
              document.querySelectorAll<HTMLButtonElement>(
                '.ribbon-body > .ribbon-group:not([data-ribbon-extension]) .rb-big',
              ),
            ).find((button) => button.textContent?.trim() === 'Read Mode')!,
          ),
          extension: measure(
            document.querySelector<HTMLButtonElement>(
              '[data-ribbon-extension="extension-view"] button[aria-label="Read Mode"]',
            )!,
          ),
        }
      })
    const fullParity = await measureNativeParity()
    expect(fullParity.extension).toEqual(fullParity.native)
    const extensionTrigger = page.getByRole('button', { name: 'View actions', exact: true })
    await extensionTrigger.click()
    const extensionPopup = page.getByRole('menu', { name: 'View actions', exact: true })
    await expect(extensionPopup).toBeVisible()
    const menuColors: string[] = []
    for (const theme of ['light', 'dark']) {
      await page.evaluate(
        (theme) => document.documentElement.setAttribute('data-theme', theme),
        theme,
      )
      menuColors.push(
        await extensionPopup.evaluate((menu) => getComputedStyle(menu).backgroundColor),
      )
      await page.screenshot({ path: test.info().outputPath(`ribbon-${theme}.png`) })
    }
    expect(menuColors[0]).not.toBe(menuColors[1])
    await page.evaluate(() => document.documentElement.setAttribute('data-theme', 'light'))
    await page.keyboard.press(compactShortcut)
    await expect(page.locator('.ribbon')).toHaveClass(/ribbon-compact/)
    const compactParity = await measureNativeParity()
    expect(compactParity.extension).toEqual(compactParity.native)
    await expect(extensionTrigger).toBeVisible()
    await expect(extensionPopup).toBeVisible()
    await page.keyboard.press(compactShortcut)
    const band = await page.locator('.ribbon-body').boundingBox()
    const popup = await extensionPopup.boundingBox()
    expect(popup!.y).toBeGreaterThanOrEqual(band!.y)
    await page.getByRole('menuitem', { name: 'View action', exact: true }).click()
    await expect(extensionPopup).toBeHidden()
    await page.mouse.move(0, 0)
    await extensionTrigger.focus()
    await page.keyboard.press('ArrowDown')
    await expect(page.getByRole('menuitem', { name: 'View action', exact: true })).toBeFocused()
    await page.keyboard.press('ArrowDown')
    await expect(page.getByRole('menuitem', { name: 'Nested actions', exact: true })).toBeFocused()
    await page.keyboard.press('ArrowRight')
    await expect(page.getByRole('menuitem', { name: 'Nested action', exact: true })).toBeFocused()
    await page.keyboard.press('Enter')
    await expect(extensionTrigger).toBeFocused()
    expect(
      await page.evaluate(() =>
        (window as unknown as FixtureWindow).fixture.ribbonActions.map((event) => [
          event.actionId,
          event.tabId,
          event.location,
        ]),
      ),
    ).toEqual([
      ['extension.home', 'home', 'tab'],
      ['extension.inspect', 'extension.tools', 'tab'],
      ['extension.quick', null, 'quickAccess'],
      ['extension.view', 'view', 'tab'],
      ['extension.nested', 'view', 'tab'],
    ])
    expect(
      await page.evaluate(() => {
        const { editor } = window as unknown as FixtureWindow
        return { snapshot: editor.inspection.snapshot(), state: editor.documents.state() }
      }),
    ).toEqual(beforeMenu)
    // Removing the selected custom tab returns to Home without remounting the document.
    await page.getByRole('button', { name: 'Extension tools', exact: true }).click()
    await page.evaluate(() => (window as unknown as FixtureWindow).editor.ui.ribbon.reset())
    await expect(page.getByRole('button', { name: 'Extension tools', exact: true })).toHaveCount(0)
    await expect(page.getByRole('button', { name: 'Home', exact: true })).toHaveClass(/active/)
    await expect(page.getByRole('button', { name: 'Quick action', exact: true })).toHaveCount(0)

    const fileButton = page.getByRole('button', { name: 'File', exact: true })
    const fileBox = await fileButton.boundingBox()
    const saveBox = await page.locator('.qa-btn').first().boundingBox()
    expect(fileBox!.x + fileBox!.width).toBeLessThanOrEqual(saveBox!.x + 1)
    await fileButton.focus()
    await page.keyboard.press('Enter')
    await expect(page.getByRole('menuitem', { name: /^Save/ })).toBeFocused()
    await page.keyboard.press('ArrowDown')
    await page.keyboard.press('ArrowRight')
    await expect(page.getByRole('menuitem', { name: 'Publish', exact: true })).toBeFocused()
    await expect(page.getByRole('menuitem', { name: 'Publish', exact: true })).toHaveCSS(
      'outline-style',
      'solid',
    )
    await page.keyboard.press('Escape')
    await expect(page.getByRole('menuitem', { name: 'Workflow' })).toBeFocused()
    await page.keyboard.press('Escape')
    await expect(fileButton).toBeFocused()
    await fileButton.click()
    await page.getByRole('menuitem', { name: 'Workflow' }).click()
    await page.getByRole('menuitem', { name: 'Publish', exact: true }).click()
    expect(
      await page.evaluate(() => (window as unknown as FixtureWindow).fixture.menuActions),
    ).toEqual([
      expect.objectContaining({
        actionId: 'host.publish',
        documentToken: beforeMenu.state.documentToken,
      }),
    ])
    await page.evaluate(() => {
      const { editor } = window as unknown as FixtureWindow
      editor.ui.fileMenu.set({
        documentToken: editor.documents.state()!.documentToken,
        items: [
          { type: 'command', id: 'save', command: 'save', visible: false },
          {
            type: 'action',
            id: 'publish',
            actionId: 'host.publish',
            label: 'Published',
            enabled: false,
          },
        ],
      })
    })
    await fileButton.click()
    await expect(page.getByRole('menuitem', { name: 'Published' })).toBeDisabled()
    await expect(page.getByRole('menuitem', { name: /^Save/ })).toHaveCount(0)
    expect(
      await page.evaluate(() => {
        const { editor } = window as unknown as FixtureWindow
        return { snapshot: editor.inspection.snapshot(), state: editor.documents.state() }
      }),
    ).toEqual(beforeMenu)
    expect(await body.evaluate((element, original) => element === original, bodyInstance)).toBe(
      true,
    )
    await page.evaluate(() => window.dispatchEvent(new Event('blur')))
    await expect
      .poll(() =>
        page.evaluate(() => (window as unknown as FixtureWindow).editor.documents.state()?.dirty),
      )
      .toBe(false)
    expect(
      await page.evaluate(() => (window as unknown as FixtureWindow).fixture.saveKinds),
    ).toContain(true)
    await body.click()
    await page.keyboard.insertText(' ')
    await page.keyboard.press('Control+s')
    await expect
      .poll(() =>
        page.evaluate(() => (window as unknown as FixtureWindow).editor.documents.state()?.dirty),
      )
      .toBe(false)
    await page.evaluate(() => (window as unknown as FixtureWindow).editor.ui.fileMenu.reset())
    const results = await page.evaluate(async () => {
      const editor = (window as unknown as FixtureWindow).editor
      const found = editor.inspection.find('(same)', { mode: 'regex' })
      editor.inspection.locate(found.matches[1])
      editor.annotations.setRules('display', [
        { id: 'all', pattern: 'same', style: { background: 'yellow' } },
      ])
      await editor.annotations.refresh()
      const diagnostics = editor.annotations.diagnostics()
      const count = editor.inspection.replace(found, '$1!')
      await editor.documents.save()
      return {
        count,
        diagnostics,
        text: editor.inspection.snapshot().text,
        state: editor.documents.state(),
        bytes: (window as unknown as FixtureWindow).fixture.saved,
        fallback: (window as unknown as FixtureWindow).fixture.fallback,
      }
    })
    expect(results.count).toBe(3)
    expect(results.diagnostics).toHaveLength(1)
    expect(results.text).toContain('same! same! same!')
    expect(results.state!.path).toBeNull()
    expect(results.fallback).toEqual([])
    const archive = await JSZip.loadAsync(Uint8Array.from(results.bytes))
    expect(await archive.file('word/document.xml')!.async('string')).not.toContain(
      'sdk-range-decoration',
    )
    if (sdkHostIsElectron) {
      await page.evaluate(async () => {
        await document.fonts.ready
        await (window as unknown as FixtureWindow).editor.annotations.refresh()
      })
      await expect(page.locator('.sdk-range-decoration').first()).toBeVisible()
      await expect(page.locator('.app-toast')).toHaveCount(0)
      await body.evaluate((element) => (element as HTMLElement).blur())
      const annotated = await browser.printToPDF!(page)
      await expect(page.locator('.sdk-range-decoration').first()).toBeVisible()
      await page.evaluate(() => (window as unknown as FixtureWindow).editor.annotations.reset())
      await expect(page.locator('.sdk-range-decoration')).toHaveCount(0)
      await body.evaluate((element) => (element as HTMLElement).blur())
      const clean = await browser.printToPDF!(page)
      await writeFile(test.info().outputPath('annotated.pdf'), annotated)
      await writeFile(test.info().outputPath('clean.pdf'), clean)
      const render = await createPrintRenderer()
      const decorated = render(annotated)
      expect(decorated.length).toBeGreaterThan(0)
      await writeFile(test.info().outputPath('annotated-print-page-1.png'), decorated[0].png)
      expect(
        decorated
          .map((page) => page.text)
          .join('')
          .replace(/\s+/g, ''),
      ).toContain('same!same!same!')
      const plain = render(clean)
      await writeFile(test.info().outputPath('clean-print-page-1.png'), plain[0].png)
      expect(decorated.map((page) => page.text)).toEqual(plain.map((page) => page.text))
      expect(decorated.length).toBe(plain.length)
      for (const [index, page] of decorated.entries())
        expect(
          Buffer.from(page.png).equals(Buffer.from(plain[index].png)),
          `print page ${index}`,
        ).toBe(true)
    }
    await selectFixtureText('same')
    await page.locator('.ai-ask-trigger').click()
    await instructionInput.fill('An unfinished request belongs to this document')
    await page.evaluate(async () => {
      const target = window as unknown as FixtureWindow
      target.fixture.readonly = true
      await target.editor.documents.open()
    })
    await expect(instructionInput).toHaveCount(0)
    expect(
      await page.evaluate(() => (window as unknown as FixtureWindow).fixture.agentActions.length),
    ).toBe(3)
    expect(
      await page.evaluate(async () => {
        const { editor, fixture } = window as unknown as FixtureWindow
        try {
          await editor.commands.handle({
            requestId: crypto.randomUUID(),
            callerId: 'external-agent',
            bindingId: fixture.agentActions[0].bindingId,
            command: 'read_document',
            payload: {},
          })
          return false
        } catch {
          return true
        }
      }),
    ).toBe(true)
    expect(
      await page.evaluate((token) => {
        const { editor } = window as unknown as FixtureWindow
        try {
          editor.ui.fileMenu.set({ documentToken: token, items: [] })
          return false
        } catch {
          return true
        }
      }, beforeMenu.state.documentToken),
    ).toBe(true)
    await expect(body).toHaveAttribute('contenteditable', 'false')
    await expect(autoSaveInput).toBeDisabled()
    await expect(autoSaveInput).not.toBeChecked()
    expect(
      await page.evaluate(
        () => (window as unknown as { checkClose(): { autoSave: boolean } }).checkClose().autoSave,
      ),
    ).toBe(false)
    expect(
      await page.evaluate(
        () => (window as unknown as FixtureWindow).editor.documents.state()?.dirty,
      ),
    ).toBe(false)
    expect(
      await page.evaluate(() => (window as unknown as FixtureWindow).fixture.saveKinds.at(-1)),
    ).toBe(false)
    await page.evaluate(() =>
      (window as unknown as FixtureWindow).editor.annotations.setRules('readonly', [
        { id: 'read', pattern: 'same', style: { underline: true } },
      ]),
    )
    await expect(page.locator('.sdk-range-decoration').first()).toBeVisible()
    await page.evaluate(async () => {
      const target = window as unknown as FixtureWindow
      target.editor.documents.subscribe((state) =>
        target.fixture.documentStates.push(!!state?.readOnly),
      )
      target.fixture.readonly = false
      await target.editor.documents.open()
    })
    await expect(body).toHaveAttribute('contenteditable', 'true')
    expect(
      await page.evaluate(() => (window as unknown as FixtureWindow).fixture.documentStates.at(-1)),
    ).toBe(false)
    expect(
      await page.evaluate(() =>
        (window as unknown as FixtureWindow).fixture.documentStates.slice(1),
      ),
    ).not.toContain(true)
    expect(errors).toEqual([])
    expect(
      await page.evaluate(() =>
        (
          window as unknown as { remountSdk(): Promise<{ refused: boolean; calls: number }> }
        ).remountSdk(),
      ),
    ).toEqual({ refused: true, calls: 0, oldOpenResult: false })
  } finally {
    await browser?.close()
    await new Promise<void>((done, reject) =>
      server.close((error) => (error ? reject(error) : done())),
    )
  }
})
