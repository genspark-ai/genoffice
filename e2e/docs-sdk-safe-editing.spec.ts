// Modified for ForaOffice: verify safe edits through real mounted SDK hosts and hosted bytes.
import { test, expect, type Page } from '@playwright/test'
import { createServer } from 'node:http'
import { createHash } from 'node:crypto'
import { createRequire } from 'node:module'
import { readFile, rename, writeFile } from 'node:fs/promises'
import { extname, posix, resolve, sep } from 'node:path'
import { Client } from '@modelcontextprotocol/sdk/client/index.js'
import { StreamableHTTPClientTransport } from '@modelcontextprotocol/sdk/client/streamableHttp.js'
import JSZip from 'jszip'
import { XMLParser } from 'fast-xml-parser'
import { buildShapeParagraphXml } from '../packages/docx-engine/src/generate'
import { GROUPED_DRAWING } from '../packages/docx-engine/tests/helpers/grouped-drawing'
import type { DocsEditorHandle } from '../apps/docs/src/renderer/embedded'
import type { DocsImagePageRect, DocsQueryResult } from '../apps/docs/src/shared/document-query'
import type { DocsOperationResult } from '../apps/docs/src/shared/operation-result'
import { renderedDocsPageSelector } from './helpers'
import { launchSdkTestHost, sdkHostIsElectron, type SdkTestHost } from './sdk-host'
import {
  buildDocx,
  buildLaterPagePicturesDocx,
  CHART_PARAGRAPH_XML,
  CHART_PART_XML,
  CHART_RELS,
  IMAGE_PARAGRAPH_XML,
  MATH_PARAGRAPH_XML,
} from '../packages/docx-engine/tests/helpers/build-docx'
import type { createDocsHttpMcpServer } from '../apps/docs/src/services'

type FixtureWindow = Window & {
  editor: DocsEditorHandle
  ready: boolean
  fixture: { saved: number[]; saves: number; savePath: string; savedAutomatically?: boolean }
}

async function withHostedDocument(
  original: Buffer,
  run: (page: Page) => Promise<void>,
  autoSave = false,
  {
    intervalMs = 60_000,
    onBlur = true,
    bounded = false,
    beforeNavigate,
  }: {
    intervalMs?: number
    onBlur?: boolean
    bounded?: boolean
    beforeNavigate?: (page: Page) => Promise<void>
  } = {},
) {
  const root = resolve(
    process.env.FORAOFFICE_DRAG_SDK_DIR ?? resolve(__dirname, '../apps/docs/out/embedded'),
  )
  const savePath = test.info().outputPath('hosted-saved.docx')
  const server = createServer(async (request, response) => {
    const path = new URL(request.url ?? '/', 'http://localhost').pathname
    if (path === '/') {
      response.setHeader('content-type', 'text/html')
      response.end(`<!doctype html><html><head><link rel="stylesheet" href="/sdk/editor.css"></head><body>
        <div id="root"></div><script type="module">
        import {mountDocsEditor,createExternalDocsHost} from '/sdk/editor.js';
        const defaults={getLanguage:'en',getSystemLocale:'en-US',getTheme:'light',getDocumentTheme:'follow',
          getAuthorName:'Safe editing fixture',getAutoSaveDefault:{on:false,updatedAt:0},
          getAiPanelPrefs:{side:'left',fontSize:'default',spellcheck:false,openInNewDocs:false,showAiSidebar:false},
          spellLanguages:{active:[],available:[]},docPasswordIntentRevision:0};
        const services=new Proxy({}, {get(_,name){
          if(name==='then')return undefined;
          if(name.startsWith('on'))return ()=>()=>{};
          if(name==='confirmDocumentReplace')return async()=>true;
          return async()=>defaults[name];
        }});
        if (${bounded}) sessionStorage.setItem('foraoffice.docs.modelViewport','1');
        window.fixture={saved:[],saves:0,savePath:${JSON.stringify(savePath)}};
        const host=createExternalDocsHost('${sdkHostIsElectron ? 'electron' : 'browser'}',services);
        const initial=Uint8Array.from(atob('${original.toString('base64')}'),c=>c.charCodeAt(0));
        const doc=()=>({id:'safe-editing:fixture',name:'Safe editing.docx',
          data:Uint8Array.from(window.fixture.saved.length?window.fixture.saved:initial).buffer});
        host.documents={autoSave:{enabled:${autoSave},allowToggle:false,intervalMs:${intervalMs},onBlur:${onBlur}},
          initialDocument:async()=>doc(),openDocument:async()=>doc(),
          saveDocument:async request=>{window.fixture.saved=Array.from(new Uint8Array(request.data));
            const target=await window.persistFixtureSave(window.fixture.saved,
              request.requestedPath??(request.auto?window.fixture.savePath:undefined));
            window.fixture.savedAutomatically=request.auto;window.fixture.saves++;
            return {ok:true,committed:true,pending:false,...target,document:{id:'safe-editing:fixture',name:'Safe editing.docx'}};}};
        window.editor=await mountDocsEditor(document.getElementById('root'),{host});
        await window.editor.ready;window.ready=true;
        </script></body></html>`)
      return
    }
    const file = resolve(root, decodeURIComponent(path.slice(5)))
    if (!path.startsWith('/sdk/') || !file.startsWith(root + sep)) {
      response.writeHead(404).end()
      return
    }
    try {
      response.setHeader(
        'content-type',
        (
          {
            '.js': 'text/javascript',
            '.css': 'text/css',
            '.woff2': 'font/woff2',
            '.wasm': 'application/wasm',
          } as Record<string, string>
        )[extname(file)] ?? 'application/octet-stream',
      )
      response.end(await readFile(file))
    } catch {
      response.writeHead(404).end()
    }
  })
  await new Promise<void>((done) => server.listen(0, '127.0.0.1', done))
  const address = server.address()
  if (!address || typeof address === 'string') throw new Error('No SDK fixture port')
  let browser: SdkTestHost | undefined
  try {
    browser = await launchSdkTestHost()
    const page = await browser.newPage()
    await page.exposeFunction(
      'persistFixtureSave',
      async (data: number[], requestedPath?: string) => {
        if (requestedPath === undefined) return {}
        expect(requestedPath).toBe(savePath)
        const bytes = Buffer.from(data)
        await writeFile(savePath + '.tmp', bytes)
        await rename(savePath + '.tmp', savePath)
        expect(await readFile(savePath)).toEqual(bytes)
        return { path: savePath }
      },
    )
    const errors: string[] = []
    page.on('pageerror', (error) => errors.push(error.message))
    await beforeNavigate?.(page)
    await page.goto(`http://127.0.0.1:${address.port}/`)
    await page.waitForFunction(() => (window as unknown as FixtureWindow).ready)
    await run(page)
    expect(errors).toEqual([])
  } finally {
    await browser?.close()
    await new Promise<void>((done) => server.close(() => done()))
  }
}

test('the bounded first page accepts editing before a paper-only header font loads', async () => {
  const font = await readFile(
    resolve(__dirname, '../apps/docs/src/renderer/fonts/GenOfficeCheLatinKR.woff2'),
  )
  const original = Buffer.from(
    await buildDocx({
      bodyXml: [
        '<w:p><w:r><w:t>Editable opening sentence</w:t></w:r></w:p>',
        ...Array.from(
          { length: 80 },
          (_, index) => `<w:p><w:r><w:t>New page seed ${index}</w:t></w:r></w:p>`,
        ),
      ].join(''),
      headerXml: '<w:p><w:r><w:t>Retained paper header</w:t></w:r></w:p>',
    }),
  )
  let release!: () => void
  let requested!: () => void
  const requestedFont = new Promise<void>((resolve) => (requested = resolve))
  const releaseFont = new Promise<void>((resolve) => (release = resolve))
  const fontFace = 'Test Pending Paper Header'
  try {
    await withHostedDocument(
      original,
      async (page) => {
        try {
          await requestedFont
          const body = page.locator('[data-model-viewport] .ProseMirror p', {
            hasText: 'Editable opening sentence',
          })
          await body.click({ timeout: 4_000 })
          await page.keyboard.press('End')
          await page.keyboard.type('!')
          await expect(body).toHaveText('Editable opening sentence!')
          const pending = await page.evaluate(
            (family) =>
              [...document.fonts].some(
                (face) => face.family === family && face.status === 'loading',
              ),
            fontFace,
          )
          expect(pending).toBe(true)
        } finally {
          release()
        }
        await expect(
          page.locator('[data-model-viewport] [data-hf-kind="header"]').first(),
        ).toHaveText('Retained paper header')
      },
      false,
      {
        bounded: true,
        beforeNavigate: async (page) => {
          await page.route('**/pending-paper-header.woff2', async (route) => {
            requested()
            await releaseFont
            await route.fulfill({ body: font, contentType: 'font/woff2' })
          })
          await page.addInitScript((family) => {
            const style = document.createElement('style')
            style.textContent = `
              @font-face {
                font-family: "${family}";
                src: url("/pending-paper-header.woff2") format("woff2");
              }
              [data-model-viewport] [data-hf-kind="header"][data-hf-page-idx],
              [data-model-viewport] [data-hf-kind="header"][data-hf-page-idx] * {
                font-family: "${family}" !important;
              }
            `
            document.addEventListener('DOMContentLoaded', () => document.head.append(style), {
              once: true,
            })
          }, fontFace)
        },
      },
    )
  } finally {
    release()
  }
})

async function connectHostedMcp(page: Page) {
  const bindingId = crypto.randomUUID()
  const documentId = await page.evaluate((bindingId) => {
    const { editor } = window as unknown as FixtureWindow
    const scope = editor.runtime.capture({ selection: 'live' })
    editor.commands.bindScope(bindingId, scope)
    return scope.documentId
  }, bindingId)
  const require = createRequire(__filename)
  const { createDocsHttpMcpServer: start } = require('../apps/docs/out/services/services.cjs') as {
    createDocsHttpMcpServer: typeof createDocsHttpMcpServer
  }
  const server = await start({
    version: 'sdk-e2e',
    bindingId,
    documentId,
    releaseScope: (id) => {
      void page
        .evaluate((id) => {
          ;(window as unknown as FixtureWindow).editor.commands.releaseScope(id)
        }, id)
        .catch(() => {})
    },
    endpoint: {
      request: (message) =>
        page.evaluate(async (message) => {
          try {
            return await (window as unknown as FixtureWindow).editor.commands.handle(message)
          } catch (error) {
            if (error instanceof Error && 'result' in error) return error.result
            throw error
          }
        }, message),
      closeCaller: (id) => {
        void page
          .evaluate((id) => {
            ;(window as unknown as FixtureWindow).editor.commands.disconnect(id)
          }, id)
          .catch(() => {})
      },
    },
  })
  const client = new Client({ name: 'text-only-picture-layout', version: '1' })
  const transport = new StreamableHTTPClientTransport(new URL(server.connection.url), {
    requestInit: { headers: server.connection.headers },
  })
  try {
    await client.connect(transport)
  } catch (error) {
    await server.close()
    throw error
  }
  const call = (name: string, args: Record<string, unknown> = {}) =>
    client.callTool({ name, arguments: args })
  const query = async (domain: string) => {
    const result = await call('query_document', { domain })
    expect(result.isError, JSON.stringify(result.content)).not.toBe(true)
    expect(result.content.map(({ type }) => type)).toEqual(['text'])
    return JSON.parse(
      (result.structuredContent as unknown as DocsOperationResult).output,
    ) as DocsQueryResult
  }
  return {
    client,
    call,
    query,
    async close() {
      try {
        await client.close()
      } finally {
        await server.close()
      }
    },
  }
}

for (const resize of [true, false]) {
  test(`standard MCP centers three existing pictures on one row (${resize ? 'smallest size' : 'keep sizes'})`, async () => {
    const sizes = [
      [120, 70],
      [80, 50],
      [150, 100],
    ]
    const bodyMarker = 'Report body starts here'
    const drawingNamespaces =
      ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"' +
      ' xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"'
    const picture = (width: number, height: number, index: number) => {
      const xml = IMAGE_PARAGRAPH_XML.replace('<wp:inline>', `<wp:inline${drawingNamespaces}>`)
        .replace('cx="914400" cy="914400"', `cx="${width * 9525}" cy="${height * 9525}"`)
        .replace(
          /<a:graphic xmlns:a="[^"]*">/,
          `<wp:docPr id="${index + 1}" name="Report picture ${index + 1}"/><a:graphic>`,
        )
      // First picture starts with a named position, not an existing posOffset to patch.
      return index || !resize
        ? xml
        : xml
            .replace(
              `<wp:inline${drawingNamespaces}>`,
              `<wp:anchor${drawingNamespaces} behindDoc="0" relativeHeight="251658240"><wp:simplePos x="0" y="0"/>` +
                '<wp:positionH relativeFrom="margin"><wp:align>center</wp:align></wp:positionH>' +
                '<wp:positionV relativeFrom="margin"><wp:align>top</wp:align></wp:positionV>',
            )
            .replace('<wp:docPr', '<wp:wrapNone/><wp:docPr')
            .replace('</wp:inline>', '</wp:anchor>')
    }
    const inputZip = await JSZip.loadAsync(
      await buildDocx({
        withImage: true,
        bodyXml:
          `<w:p><w:r><w:t>${bodyMarker}</w:t></w:r></w:p>` +
          sizes.map(([w, h], index) => picture(w, h, index)).join('') +
          '<w:p/>',
      }),
    )
    const mainPart = 'word/document.xml'
    const inputXml = await inputZip.file(mainPart)!.async('string')
    inputZip.file(
      mainPart,
      inputXml.replace(/ xmlns:a="[^"]*"/, '').replace(/ xmlns:pic="[^"]*"/, ''),
    )
    const original = await inputZip.generateAsync({ type: 'nodebuffer' })
    await withHostedDocument(original, async (page) => {
      const mcp = await connectHostedMcp(page)
      const dimensions = (query: DocsQueryResult) =>
        query.items.map(({ imageLayout }) => [imageLayout?.widthPx, imageLayout?.heightPx])
      // A rendered box can be unavailable while the canvas paginates. Keep
      // the no-write assertion on document state, and check geometry after commit.
      const withoutRenderedBoxes = (query: DocsQueryResult) => ({
        ...query,
        items: query.items.map((item) =>
          item.imageLayout
            ? { ...item, imageLayout: { ...item.imageLayout, pageRect: undefined } }
            : item,
        ),
      })
      const targetSizes = resize
        ? [
            [80, 50],
            [80, 50],
            [80, 50],
          ]
        : sizes
      const y = 110
      const gap = 16
      let offsets: number[] = []
      try {
        await expect
          .poll(async () => {
            const { items } = await mcp.query('images')
            return (
              items.length === sizes.length && items.every((item) => item.imageLayout?.pageRect)
            )
          })
          .toBe(true)
        const initial = await mcp.query('images')
        const imageIds = initial.items.map(({ imageId }) => imageId)
        expect(imageIds).toEqual(Array.from({ length: 3 }, () => expect.any(String)))
        expect(new Set(imageIds).size).toBe(3)
        expect(dimensions(initial)).toEqual(sizes)
        expect(initial.items.map(({ imageLayout }) => imageLayout?.mode)).toEqual([
          resize ? 'floating' : 'inline',
          'inline',
          'inline',
        ])
        expect(initial.items[1]).toMatchObject({
          imageLayout: { unit: 'px', positionBases: ['paragraph', 'page', 'margin'] },
          supportedOperations: ['read_document_media', 'setImageProperties', 'setImageWrap'],
        })
        const inlineTarget = initial.items[1].target
        const invalid = await mcp.call('apply_ops', {
          ops: [
            {
              op: 'setImageProperties',
              target: { engine: inlineTarget },
              widthPx: 90,
              heightPx: 60,
            },
            { op: 'setImagePosition', target: { engine: inlineTarget }, xPx: 0, yPx: 0 },
          ],
        })
        expect(invalid).toMatchObject({
          isError: true,
          structuredContent: { committed: false, errorCode: 'invalid_input' },
        })
        expect(withoutRenderedBoxes(await mcp.query('images'))).toEqual(
          withoutRenderedBoxes(initial),
        )
        const { tools } = await mcp.client.listTools()
        const schema = JSON.stringify(tools.find(({ name }) => name === 'apply_ops')?.inputSchema)
        expect(schema).toContain('"const":"setImageWrap"')
        expect(schema).toContain('"const":"setImagePosition"')
        const section = JSON.parse(
          (await mcp.query('sections')).items[0].html.replace(/^<p>|<\/p>$/g, ''),
        ) as { width: number; margins: { left: number; right: number } }
        const bodyWidth = (section.width - section.margins.left - section.margins.right) / 15
        let x = (bodyWidth - targetSizes.reduce((sum, [w]) => sum + w, 2 * gap)) / 2
        offsets = targetSizes.map(([w]) => {
          const offset = x
          x += w + gap
          return offset
        })
        const ops = initial.items.flatMap(({ target }, i) => [
          ...(resize
            ? [{ op: 'setImageProperties', target: { engine: target }, widthPx: 80, heightPx: 50 }]
            : []),
          { op: 'setImageWrap', target: { engine: target }, wrap: 'front' },
          {
            op: 'setImagePosition',
            target: { engine: target },
            relativeTo: 'margin',
            xPx: offsets[i],
            yPx: y,
          },
        ])
        const preview = await mcp.call('apply_ops', { ops, dryRun: true })
        expect(preview.structuredContent, JSON.stringify(preview.structuredContent)).toMatchObject({
          committed: false,
          revision: initial.revision,
          receipt: {
            outcome: 'preview',
            resolvedTargets: expect.arrayContaining(initial.items.map(({ target }) => target)),
            operations: expect.arrayContaining([
              expect.objectContaining({ op: 'setImagePosition', changed: 1 }),
            ]),
          },
        })
        expect(withoutRenderedBoxes(await mcp.query('images'))).toEqual(
          withoutRenderedBoxes(initial),
        )
        expect((await mcp.call('apply_ops', { ops })).structuredContent).toMatchObject({
          committed: true,
          receipt: { outcome: 'applied' },
        })
        const stale = await mcp.call('apply_ops', { ops })
        expect(stale).toMatchObject({
          isError: true,
          structuredContent: { committed: false, errorCode: 'stale_target' },
        })
        await expect
          .poll(async () => {
            const result = await mcp.query('images')
            const [first, second, third] = result.items.map(
              ({ imageLayout }) => imageLayout?.pageRect,
            )
            return {
              ids: result.items.map(({ imageId }) => imageId),
              sizes: dimensions(result),
              pages: [first?.pageNumber, second?.pageNumber, third?.pageNumber],
              tops: [first?.topPx, second?.topPx, third?.topPx].map((top) =>
                top == null || first?.topPx == null
                  ? null
                  : Math.round(Math.abs(top - first.topPx)),
              ),
              gaps:
                first && second && third
                  ? [
                      Math.round(second.leftPx - first.leftPx - first.widthPx),
                      Math.round(third.leftPx - second.leftPx - second.widthPx),
                    ]
                  : [],
            }
          })
          .toEqual({
            ids: imageIds,
            sizes: targetSizes,
            pages: [1, 1, 1],
            tops: [0, 0, 0],
            gaps: [gap, gap],
          })
        const path = test.info().outputPath('hosted-saved.docx')
        expect((await mcp.call('save_document', { path })).structuredContent).toMatchObject({
          ok: true,
          committed: true,
        })
        const saved = await JSZip.loadAsync(await readFile(path))
        const xml = await saved.file(mainPart)!.async('string')
        expect(
          await page.evaluate(
            (source) =>
              new DOMParser()
                .parseFromString(source, 'application/xml')
                .querySelector('parsererror')?.textContent ?? null,
            xml,
          ),
        ).toBeNull()
        expect(
          [...xml.matchAll(/<wp:docPr id="(\d+)" name="Report picture \d+"/g)].map(
            (match) => match[1],
          ),
        ).toEqual(['1', '2', '3'])
        expect(await saved.file('word/media/image1.png')!.async('nodebuffer')).toEqual(
          await (
            await JSZip.loadAsync(original)
          )
            .file('word/media/image1.png')!
            .async('nodebuffer'),
        )
      } finally {
        await mcp.close()
      }
      await page.evaluate(() => (window as unknown as FixtureWindow).editor.documents.open())
      const reopened = await connectHostedMcp(page)
      try {
        const result = await reopened.query('images')
        expect(dimensions(result)).toEqual(targetSizes)
        result.items.forEach(({ imageLayout }, i) => {
          expect(imageLayout).toMatchObject({
            mode: 'floating',
            wrap: 'front',
            position: {
              horizontal: { relativeTo: 'margin', offsetPx: expect.any(Number) },
              vertical: { relativeTo: 'margin', offsetPx: y },
            },
          })
          expect(imageLayout?.position?.horizontal.offsetPx).toBeCloseTo(offsets[i], 3)
        })
        await expect
          .poll(() =>
            page.evaluate((bodyMarker) => {
              const paper = document.querySelector('.doc-page')
              const body = [...(paper?.querySelectorAll('p') ?? [])]
                .find((p) => p.textContent === bodyMarker)
                ?.getBoundingClientRect()
              const images = [...(paper?.querySelectorAll('img.doc-protected-img') ?? [])].map(
                (img) => img.getBoundingClientRect(),
              )
              if (!body || images.length !== 3) return null
              const [a, b, c] = images
              return {
                sameRow: Math.max(a.top, b.top, c.top) - Math.min(a.top, b.top, c.top) < 1,
                centered: Math.abs((a.left + c.right - body.left - body.right) / 2) < 1,
                gaps: [Math.round(b.left - a.right), Math.round(c.left - b.right)],
              }
            }, bodyMarker),
          )
          .toEqual({ sameRow: true, centered: true, gaps: [gap, gap] })
        await page
          .locator('.doc-page')
          .first()
          .screenshot({
            path: test.info().outputPath('reopened-picture-row.png'),
          })
      } finally {
        await reopened.close()
      }
    })
  })
}

test('inline tables align within their section on a mixed-width canvas and in preview', async () => {
  const table = (percent: number, align: string) =>
    `<w:tbl><w:tblPr><w:tblW w:w="${percent * 50}" w:type="pct"/><w:jc w:val="${align}"/></w:tblPr>` +
    `<w:tblGrid><w:gridCol w:w="${Math.floor((8306 * percent) / 200)}"/><w:gridCol w:w="${Math.ceil((8306 * percent) / 200)}"/></w:tblGrid>` +
    '<w:tr><w:tc><w:tcPr><w:tcW w:w="2500" w:type="pct"/></w:tcPr><w:p><w:r><w:t>A</w:t></w:r></w:p></w:tc>' +
    '<w:tc><w:tcPr><w:tcW w:w="2500" w:type="pct"/></w:tcPr><w:p><w:r><w:t>B</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
  const portrait =
    '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800"/></w:sectPr>'
  const original = await buildDocx({
    bodyXml:
      '<w:p><w:r><w:t>Portrait reference</w:t></w:r></w:p>' +
      table(100, 'center') +
      table(50, 'center') +
      table(50, 'right') +
      `<w:p><w:pPr>${portrait}</w:pPr></w:p>` +
      '<w:p><w:r><w:t>Landscape reference</w:t></w:r></w:p>',
    sectPrXml:
      '<w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>',
  })
  await withHostedDocument(Buffer.from(original), async (page) => {
    await expect(
      page.locator('.editor-scroll .doc-page > p').filter({ hasText: /^Portrait reference$/ }),
    ).toBeVisible()
    const geometry = () =>
      page.evaluate(() => {
        const reference = [...document.querySelectorAll<HTMLElement>('.doc-page > p')].find(
          (p) => p.textContent === 'Portrait reference',
        )!
        const body = reference.getBoundingClientRect()
        return [...document.querySelectorAll<HTMLElement>('.doc-page > table.doc-table')].map(
          (table, index) => {
            const box = table.getBoundingClientRect()
            const width = body.width * (index === 0 ? 1 : 0.5)
            const x = body.left + (index === 0 ? 0 : index === 1 ? width / 2 : width)
            return { widthError: box.width - width, positionError: box.left - x }
          },
        )
      })
    await expect.poll(async () => (await geometry()).length).toBe(3)
    await expect(page.locator('.doc-page > table.doc-table').first()).toHaveClass(
      /doc-table-autofit-window/,
    )
    await expect
      .poll(async () => Math.max(...(await geometry()).map((g) => Math.abs(g.positionError))))
      .toBeLessThan(1)
    for (const item of await geometry()) expect(Math.abs(item.widthError)).toBeLessThan(1)
    await page.getByRole('button', { name: 'View', exact: true }).click()
    await page.getByRole('button', { name: 'Page Preview', exact: true }).click()
    const previewPage = page.locator('.pagination-preview .pv-page').first()
    await expect(previewPage.locator('.doc-table')).toHaveCount(3)
    const preview = await previewPage.evaluate((root) => {
      const reference = [...root.querySelectorAll<HTMLElement>('p')]
        .find((p) => p.textContent === 'Portrait reference')!
        .getBoundingClientRect()
      return [...root.querySelectorAll<HTMLElement>('table.doc-table')].map((table, index) => {
        const box = table.getBoundingClientRect()
        const x = reference.left + reference.width * (index === 0 ? 0 : index === 1 ? 0.25 : 0.5)
        return box.left - x
      })
    })
    for (const error of preview) expect(Math.abs(error)).toBeLessThan(1)
  })
})

for (const balanced of [true, false]) {
  for (const route of ['document', 'command', 'auto', 'runtime', 'bounded'] as const) {
    const bounded = route === 'bounded'
    if (bounded && !balanced) continue
    test(`a caller can query and edit after an acknowledged equivalent save without rereading side stores (${route}, balance=${balanced})`, async () => {
      const original = await buildDocx({
        bodyXml:
          '<w:p><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:eastAsia="SimSun"/>' +
          '<w:spacing w:val="10"/><w:sz w:val="28"/></w:rPr><w:t>测试字符间距文本</w:t></w:r></w:p>',
        headerXml: '<w:p><w:r><w:t>Keep header</w:t></w:r></w:p>',
        extraParts: [
          {
            path: 'word/settings.xml',
            contentType:
              'application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml',
            xml:
              '<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
              `<w:compat>${balanced ? '<w:balanceSingleByteDoubleByteWidth/>' : ''}</w:compat></w:settings>`,
          },
        ],
      })
      await withHostedDocument(
        Buffer.from(original),
        async (page) => {
          // The open acknowledgement makes the document available to the SDK
          // before the first sheet is painted. Measure spacing on the live sheet.
          const paragraph = page.locator(
            '.editor-scroll .doc-page.ProseMirror[contenteditable="true"] p',
          )
          await expect(paragraph.getByText('测试字符间距文本', { exact: true })).toBeVisible()
          const result = await page.evaluate(async (route) => {
            const mode = route === 'bounded' ? 'runtime' : route
            const { editor, fixture } = window as unknown as FixtureWindow
            const caller = editor.runtime.connect({ id: 'save-and-continue' })
            let sequence = 0
            const command = (name: string, payload: Record<string, unknown>) =>
              editor.commands.handle({
                requestId: `save-sequence-${++sequence}`,
                callerId: 'command-save-and-continue',
                command: name,
                payload,
              })
            const execute = (
              name: string,
              input: Record<string, unknown>,
            ): Promise<DocsOperationResult> =>
              mode === 'command'
                ? (command(name, input) as Promise<DocsOperationResult>)
                : caller.execute({ id: name, name, input })
            if (mode === 'command') await command('read_document', {})
            else caller.context()
            const query = async () => {
              const result = await execute('query_document', { domain: 'body' })
              if (result.isError) throw new Error(result.output)
              return (JSON.parse(result.output) as DocsQueryResult).items[0].target
            }
            const replace = async (find: string, replace: string) =>
              execute('apply_ops', {
                ops: [{ op: 'findReplace', target: { engine: await query() }, find, replace }],
              })
            try {
              const first = await replace('测试', '验证')
              if (first.isError) throw new Error(first.output)
              const formatted = await execute('apply_ops', {
                ops: [{ op: 'setFont', target: { blockIndexes: [0] }, bold: true }],
              })
              if (formatted.isError) throw new Error(formatted.output)
              const save = async (): Promise<boolean> => {
                if (mode === 'command') {
                  const result = (await command('save_document', {
                    path: fixture.savePath,
                    overwrite: true,
                  })) as { ok: boolean }
                  return result.ok
                } else if (mode === 'auto') {
                  const previousSaves = fixture.saves
                  return await new Promise<boolean>((resolve, reject) => {
                    const timeout = window.setTimeout(() => {
                      off()
                      reject(new Error('Autosave did not finish'))
                    }, 10000)
                    const off = editor.documents.subscribe((state) => {
                      if (fixture.saves > previousSaves && state && !state.dirty) {
                        window.clearTimeout(timeout)
                        off()
                        resolve(true)
                      }
                    })
                    window.dispatchEvent(new Event('blur'))
                  })
                } else if (mode === 'runtime') {
                  return (await caller.save({ path: fixture.savePath, overwrite: true })).ok
                }
                return await editor.documents.save()
              }
              const savedBytes: number[][] = []
              const displaySpacing: string[] = []
              const edits: DocsOperationResult[] = []
              for (const [find, replacement] of [
                ['验证', '复测'],
                ['复测', '再测'],
                ['再测', '完成'],
              ]) {
                if (!(await save())) throw new Error('Save did not finish')
                savedBytes.push([...fixture.saved])
                const span = [
                  ...document.querySelectorAll<HTMLElement>(
                    '.editor-scroll .doc-page.ProseMirror[contenteditable="true"] p span',
                  ),
                ].find((el) => el.textContent?.includes(find))
                if (!span) throw new Error('The saved text is missing from the active page')
                displaySpacing.push(getComputedStyle(span).letterSpacing)
                const afterSave = await replace(find, replacement)
                edits.push(afterSave)
                if (afterSave.isError) break
              }
              return {
                edits,
                savedBytes,
                displaySpacing,
                saves: fixture.saves,
                text: editor.inspection.snapshot().text,
              }
            } finally {
              caller.close()
              editor.commands.disconnect('command-save-and-continue')
            }
          }, route)
          expect(result.edits).toHaveLength(3)
          for (const edit of result.edits) expect(edit.isError, edit.output).not.toBe(true)
          expect(result.text).toContain('完成字符间距文本')
          expect(result.saves).toBe(3)
          if (bounded) {
            await expect(
              page.locator('[data-model-viewport] .ProseMirror p').first(),
            ).toContainText('完成字符间距文本')
          }
          expect(new Set(result.displaySpacing).size).toBe(1)
          for (const bytes of result.savedBytes) {
            const zip = await JSZip.loadAsync(Uint8Array.from(bytes))
            expect(await zip.file('word/document.xml')!.async('string')).toContain(
              '<w:spacing w:val="10"/>',
            )
            expect(await zip.file('word/header1.xml')!.async('uint8array')).toEqual(
              await (await JSZip.loadAsync(original)).file('word/header1.xml')!.async('uint8array'),
            )
          }
        },
        route === 'auto',
        { bounded },
      )
    })
  }
}

for (const position of ['middle', 'end'] as const) {
  test(`pending UI section breaks receive whole-document paper settings before the first save (${position})`, async () => {
    const original = await JSZip.loadAsync(
      await readFile(
        resolve(__dirname, '../apps/docs/tests/fixtures/foraoffice-header-textbox.docx'),
      ),
    )
    const xml = await original.file('word/document.xml')!.async('string')
    original.file(
      'word/document.xml',
      xml.replace(
        '<w:body>',
        '<w:body><w:p><w:r><w:t>Pending section owner</w:t></w:r></w:p>' +
          '<w:p><w:r><w:t>Pending section remainder</w:t></w:r></w:p>',
      ),
    )
    await withHostedDocument(await original.generateAsync({ type: 'nodebuffer' }), async (page) => {
      const documentPage = page.locator('.doc-page[contenteditable="true"]').first()
      await expect(documentPage).toBeVisible()
      const initialPaperWidth = (await documentPage.boundingBox())!.width
      await page.locator('.ribbon-tab', { hasText: /^Layout$/ }).click()
      await page.locator('.doc-page p', { hasText: /^Pending section owner$/ }).click()
      await page.keyboard.press(position === 'end' ? 'Control+End' : 'End')
      await page.getByRole('button', { name: 'Breaks', exact: true }).click()
      await page
        .locator('[data-rb-panel] button')
        .filter({
          has: page.locator('b', { hasText: /^Continuous$/ }),
        })
        .click()
      const sections = await page.evaluate(async () => {
        const caller = (window as unknown as FixtureWindow).editor.runtime.connect({
          id: 'pending-sections',
        })
        try {
          caller.context()
          const result = await caller.execute({
            id: 'pending-section-list',
            name: 'query_document',
            input: { domain: 'sections' },
          })
          if (result.isError) throw new Error(result.output)
          return JSON.parse(result.output) as DocsQueryResult
        } finally {
          caller.close()
        }
      })
      expect(sections.items).toHaveLength(2)
      await page.getByRole('button', { name: 'Size', exact: true }).click()
      await page
        .locator('[data-rb-panel] button')
        .filter({ has: page.locator('b', { hasText: /^A5$/ }) })
        .click()
      // Mixed paper sizes paint individual sheets inside the shared flow container.
      const firstSheet = page.locator(renderedDocsPageSelector).first()
      await expect(firstSheet).toBeVisible()
      await expect
        .poll(async () => (await firstSheet.boundingBox())?.width ?? 0)
        .toBeCloseTo((initialPaperWidth * 8391) / 11906, 0)
      await page.getByRole('button', { name: 'Size', exact: true }).click()
      await page
        .locator('[data-rb-panel] button')
        .filter({
          has: page.locator('b', { hasText: /^More Paper Sizes/ }),
        })
        .click()
      const dialog = page.locator('.modal', { hasText: 'Paper Size' })
      await dialog.getByLabel(/^Width/).fill('28 cm')
      await dialog.getByLabel(/^Height/).fill('20 cm')
      await dialog.getByLabel('Apply to').selectOption('document')
      await dialog.getByRole('button', { name: 'OK' }).click()
      const saved = await page.evaluate(async () => {
        const { editor, fixture } = window as unknown as FixtureWindow
        return { ok: await editor.documents.save(), bytes: fixture.saved }
      })
      expect(saved.ok).toBe(true)
      const bytes = await JSZip.loadAsync(Uint8Array.from(saved.bytes))
      const result = await bytes.file('word/document.xml')!.async('string')
      expect(result.match(/<w:sectPr\b/g)).toHaveLength(2)
      expect(result.match(/<w:pgSz w:w="15874" w:h="11339" w:orient="landscape"\/>/g)).toHaveLength(
        2,
      )
    })
  })
}

test('mounted SDK validates queried edits and saves body and header effects in their original containers', async () => {
  test.setTimeout(120_000)
  const original = await readFile(
    resolve(__dirname, '../apps/docs/tests/fixtures/foraoffice-header-textbox.docx'),
  )
  await withHostedDocument(original, async (page) => {
    const result = await page.evaluate(async () => {
      const { editor, fixture } = window as unknown as FixtureWindow
      const caller = editor.runtime.connect({ id: 'safe-editing-acceptance' })
      try {
        const before = caller.context()
        const dirtyBefore = editor.documents.state()!.dirty
        const invalidImage = await caller.execute({
          id: 'invalid-image',
          name: 'replace_blocks',
          input: {
            startBlockIndex: 0,
            endBlockIndex: 0,
            html: `<p>INVALID_IMAGE_MUST_NOT_APPEAR <img src="media:${before.documentId}:${before.revision}:99999.0"></p>`,
          },
        })
        const afterRefusal = caller.context()
        const dirtyAfterRefusal = editor.documents.state()!.dirty
        const query = await caller.execute({
          id: 'query-body',
          name: 'query_document',
          input: { containsText: 'HEADER FIXTURE', limit: 1 },
        })
        if (query.isError) throw new Error(query.output)
        const queried: DocsQueryResult = JSON.parse(query.output)
        if (queried.items.length !== 1) throw new Error('Expected one body target')
        const target = queried.items[0].target
        const applied = await caller.execute({
          id: 'edit-queried-body',
          name: 'apply_ops',
          input: {
            ops: [
              {
                op: 'findReplace',
                target: { engine: target },
                find: 'HEADER FIXTURE',
                replace: 'QUERY EDIT',
              },
            ],
          },
        })
        const refreshed = await caller.execute({
          id: 'query-edited-body',
          name: 'query_document',
          input: { containsText: 'QUERY EDIT', limit: 1 },
        })
        if (refreshed.isError) throw new Error(refreshed.output)
        const current: DocsQueryResult = JSON.parse(refreshed.output)
        if (current.items.length !== 1) throw new Error('Expected the edited body target')
        const noOp = await caller.execute({
          id: 'unchanged-queried-body',
          name: 'apply_ops',
          input: {
            ops: [
              {
                op: 'findReplace',
                target: { engine: current.items[0].target },
                find: 'QUERY EDIT',
                replace: 'QUERY EDIT',
              },
            ],
          },
        })
        const beforeStale = caller.context()
        const stale = await caller.execute({
          id: 'expired-body-target',
          name: 'apply_ops',
          input: {
            ops: [
              {
                op: 'findReplace',
                target: { engine: target },
                find: 'HEADER FIXTURE',
                replace: 'STALE_EDIT_MUST_NOT_APPEAR',
              },
            ],
          },
        })
        const afterStale = caller.context()
        const header = await caller.execute({
          id: 'header',
          name: 'set_header_footer',
          input: {
            kind: 'header',
            section: 0,
            textboxIndex: 0,
            text: 'SAFE_HEADER {PAGE} / {NUMPAGES}',
          },
        })
        const saved = await editor.documents.save()
        return {
          before,
          invalidImage,
          afterRefusal,
          dirtyBefore,
          dirtyAfterRefusal,
          queried,
          applied,
          current,
          noOp,
          beforeStale,
          stale,
          afterStale,
          header,
          saved,
          state: editor.documents.state(),
          bytes: fixture.saved,
          saves: fixture.saves,
        }
      } finally {
        caller.close()
      }
    })
    expect(result.before.text).toContain('OLD_HEADER')
    expect(result.invalidImage).toMatchObject({
      isError: true,
      committed: false,
      mutated: false,
      errorCode: 'invalid_input',
      revision: result.before.revision,
    })
    expect(result.invalidImage.imageReferenceErrors).toHaveLength(1)
    expect(result.afterRefusal).toEqual(result.before)
    expect(result.dirtyBefore).toBe(false)
    expect(result.dirtyAfterRefusal).toBe(false)
    expect(result.queried.page.complete).toBe(true)
    expect(result.queried.items[0].supportedOperations).toContain('findReplace')
    expect(result.applied).toMatchObject({
      committed: true,
      mutated: true,
      matchCount: 1,
      changeCount: 1,
      receipt: {
        outcome: 'applied',
        revisionBefore: result.queried.revision,
        persistence: 'pending',
      },
    })
    expect(result.applied.isError).not.toBe(true)
    expect(result.applied.revision).toBeGreaterThan(result.queried.revision)
    expect(result.noOp).toMatchObject({
      committed: false,
      mutated: false,
      matchCount: 1,
      changeCount: 0,
      revision: result.current.revision,
      receipt: {
        outcome: 'no-op',
        revisionBefore: result.current.revision,
        revisionAfter: result.current.revision,
        persistence: 'unchanged',
      },
    })
    expect(result.noOp.isError).not.toBe(true)
    expect(result.stale).toMatchObject({
      isError: true,
      errorCode: 'stale_target',
      committed: false,
      mutated: false,
      revision: result.current.revision,
      receipt: { outcome: 'rejected' },
    })
    expect(result.afterStale).toEqual(result.beforeStale)
    expect(result.header).toMatchObject({ committed: true })
    expect(result.header.isError).not.toBe(true)
    expect(result.saved).toBe(true)
    expect(result.saves).toBe(1)
    expect(result.state).toMatchObject({ path: null, dirty: false })

    const saved = Uint8Array.from(result.bytes)
    await writeFile(test.info().outputPath('hosted-safe.docx'), saved)
    const zip = await JSZip.loadAsync(saved)
    const body = await zip.file('word/document.xml')!.async('string')
    expect(body).toContain('QUERY EDIT')
    expect(body).not.toContain('HEADER FIXTURE')
    expect(body).not.toContain('STALE_EDIT_MUST_NOT_APPEAR')
    expect(body).not.toContain('INVALID_IMAGE_MUST_NOT_APPEAR')
    const parser = new XMLParser({ ignoreAttributes: false, attributeNamePrefix: '' })
    const section = parser.parse(body)['w:document']['w:body']['w:sectPr']
    const references = [section['w:headerReference']].flat()
    const rId = references.find((reference) => reference['w:type'] === 'default')['r:id']
    const rels = parser.parse(await zip.file('word/_rels/document.xml.rels')!.async('string'))
    const target = rels.Relationships.Relationship.find(
      (rel: { Id: string }) => rel.Id === rId,
    ).Target
    const part = posix.normalize(target.startsWith('/') ? target.slice(1) : `word/${target}`)
    const xml = await zip.file(part)!.async('string')
    expect(xml).not.toContain('OLD_HEADER')
    const boxes = [...xml.matchAll(/<w:txbxContent\b[^>]*>([\s\S]*?)<\/w:txbxContent>/g)]
    expect(boxes).toHaveLength(2)
    for (const [, contents] of boxes) {
      expect(contents).toContain('SAFE_HEADER')
      expect(contents).toMatch(/<w:instrText\b[^>]*>\s*PAGE\b/)
      expect(contents).toMatch(/<w:instrText\b[^>]*>\s*NUMPAGES\b/)
    }
    expect(xml.match(/<mc:Choice\b/g)).toHaveLength(1)
    expect(xml.match(/<mc:Fallback\b/g)).toHaveLength(1)
    expect(xml).toContain('<wp:extent cx="1828800" cy="1828800"/>')
    expect(xml).toContain('width:2in;height:2in')
    const paragraphs = [parser.parse(xml)['w:hdr']['w:p']].flat()
    expect(paragraphs).toHaveLength(1)

    const reopened = await page.evaluate(async () => {
      const { editor } = window as unknown as FixtureWindow
      const opened = await editor.documents.open()
      const caller = editor.runtime.connect({ id: 'safe-editing-reopened' })
      try {
        return { opened, context: caller.context(), body: editor.inspection.snapshot().text }
      } finally {
        caller.close()
      }
    })
    expect(reopened.opened).toBe(true)
    expect(reopened.context.documentId).not.toBe(result.before.documentId)
    expect(reopened.context.text).toContain('SAFE_HEADER {PAGE} / {NUMPAGES}')
    expect(reopened.context.text).not.toContain('OLD_HEADER')
    expect(reopened.body).toContain('QUERY EDIT')
    expect(reopened.body).not.toContain('HEADER FIXTURE')
    expect(reopened.body).not.toContain('STALE_EDIT_MUST_NOT_APPEAR')
    expect(reopened.body).not.toContain('INVALID_IMAGE_MUST_NOT_APPEAR')
  })
})

test('mounted SDK preserves mixed-run table layout and exposes range checks and host diagnostics', async () => {
  test.setTimeout(120_000)
  const fixture = await JSZip.loadAsync(
    await readFile(
      resolve(__dirname, '../apps/docs/tests/fixtures/foraoffice-header-textbox.docx'),
    ),
  )
  const source = await fixture.file('word/document.xml')!.async('string')
  const section = source.match(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/)?.[0]
  if (!section) throw new Error('Expected the fixture section properties')
  const paragraph = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`
  const table =
    '<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/><w:tblLayout w:type="fixed"/></w:tblPr>' +
    '<w:tblGrid><w:gridCol w:w="1255"/><w:gridCol w:w="974"/></w:tblGrid>' +
    '<w:tr><w:tc><w:tcPr><w:tcW w:w="1255" w:type="dxa"/><w:vMerge w:val="restart"/></w:tcPr><w:p>' +
    '<w:r><w:rPr><w:b/></w:rPr><w:t>AB</w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>CD</w:t></w:r>' +
    '</w:p></w:tc><w:tc><w:tcPr><w:tcW w:w="37" w:type="pct"/>' +
    '<w:shd w:fill="ABCDEF" w:themeFill="accent1"/></w:tcPr>' +
    paragraph('NEIGHBOR') +
    '</w:tc></w:tr><w:tr><w:tc><w:tcPr><w:vMerge/><w:tcW w:w="1255" w:type="dxa"/></w:tcPr>' +
    '<w:p/></w:tc><w:tc>' +
    paragraph('KEEP') +
    '</w:tc></w:tr></w:tbl>'
  const original = source.replace(
    /<w:body>[\s\S]*?<\/w:body>/,
    '<w:body><w:p><w:pPr><w:outlineLvl w:val="1"/></w:pPr><w:r><w:t>KEEP_HEADING</w:t></w:r></w:p>' +
      paragraph('BODY_TO_REWRITE') +
      table +
      paragraph('AFTER_TABLE') +
      section +
      '</w:body>',
  )
  fixture.file('word/document.xml', original)
  await withHostedDocument(await fixture.generateAsync({ type: 'nodebuffer' }), async (page) => {
    const result = await page.evaluate(async () => {
      const { editor, fixture } = window as unknown as FixtureWindow
      const caller = editor.runtime.connect({ id: 'neutral-contracts-acceptance' })
      const query = async (id: string, input: Record<string, string | number>) => {
        const result = await caller.execute({ id, name: 'query_document', input })
        if (result.isError) throw new Error(result.output)
        return JSON.parse(result.output) as DocsQueryResult
      }
      try {
        const before = caller.context()
        const heading = (await query('heading', { containsText: 'KEEP_HEADING' })).items[0]
        const body = (await query('body', { containsText: 'BODY_TO_REWRITE' })).items[0]
        if (heading?.type !== 'docHeading' || body?.type !== 'docParagraph')
          throw new Error('Expected the heading and body paragraph')
        const refused = await caller.execute({
          id: 'range-with-heading',
          name: 'replace_blocks',
          input: {
            startBlockIndex: heading.blockIndex,
            endBlockIndex: body.blockIndex,
            html: '<p>WRONG_RANGE</p>',
            preconditions: { allowedTypes: ['docParagraph'], preserve: [heading.target] },
          },
        })
        const afterRefusal = caller.context()
        const replaced = await caller.execute({
          id: 'exact-body-range',
          name: 'replace_blocks',
          input: {
            startBlockIndex: body.blockIndex,
            endBlockIndex: body.blockIndex,
            html: '<p>REWRITTEN_BODY</p>',
            preconditions: {
              targets: [body.target],
              allowedTypes: ['docParagraph'],
              preserve: [heading.target],
            },
          },
        })
        if (replaced.isError) throw new Error(replaced.output)
        const cells = await query('mixed-cell', { domain: 'cells' })
        const target = cells.items.find(
          (item) => item.target.cell?.row === 0 && item.target.cell.col === 0,
        )
        if (!target?.supportedOperations.includes('setTableCellText'))
          throw new Error('Expected an editable merged owner')
        const filled = await caller.execute({
          id: 'fill-mixed-cell',
          name: 'apply_ops',
          input: {
            ops: [
              { op: 'setTableCellText', target: { engine: target.target }, text: 'FILLED_MIXED' },
            ],
          },
        })
        if (filled.isError) throw new Error(filled.output)
        const table = (
          await query('formatted-table', { type: 'docTable', containsText: 'FILLED_MIXED' })
        ).items[0]
        if (!table) throw new Error('Expected the edited table')
        const formatted = await caller.execute({
          id: 'format-table-text',
          name: 'apply_ops',
          input: {
            ops: [
              { op: 'setFont', target: { engine: table.target }, fontSize: 17 },
              { op: 'setParagraphFormat', target: { engine: table.target }, align: 'right' },
            ],
          },
        })
        if (formatted.isError) throw new Error(formatted.output)
        editor.annotations.setRules('host-review', [
          {
            id: 'review-text',
            pattern: 'FILLED_MIXED',
            message: 'Review this authored value',
            severity: 'warning',
          },
        ])
        await editor.annotations.refresh()
        const beforeDiagnostics = caller.context()
        const diagnostics = await caller.execute({
          id: 'read-host-diagnostics',
          name: 'read_document_diagnostics',
          input: { source: 'host-review' },
        })
        const afterDiagnostics = caller.context()
        const saved = await editor.documents.save()
        return {
          before,
          refused,
          afterRefusal,
          replaced,
          filled,
          formatted,
          beforeDiagnostics,
          diagnostics,
          afterDiagnostics,
          saved,
          bytes: fixture.saved,
          saves: fixture.saves,
          state: editor.documents.state(),
        }
      } finally {
        caller.close()
      }
    })
    expect(result.refused).toMatchObject({
      isError: true,
      committed: false,
      mutated: false,
      revision: result.before.revision,
    })
    expect(result.afterRefusal).toEqual(result.before)
    for (const operation of [result.replaced, result.filled, result.formatted]) {
      expect(operation.isError, operation.output).not.toBe(true)
      expect(operation.committed).toBe(true)
    }
    expect(result.diagnostics.isError, result.diagnostics.output).not.toBe(true)
    expect(result.afterDiagnostics).toEqual(result.beforeDiagnostics)
    const diagnostics = JSON.parse(result.diagnostics.output)
    expect(diagnostics).toMatchObject({
      documentId: result.beforeDiagnostics.documentId,
      revision: result.beforeDiagnostics.revision,
      checksComplete: true,
      page: { complete: true },
    })
    expect(diagnostics.items).toContainEqual(
      expect.objectContaining({ kind: 'source', source: 'host-review', status: 'complete' }),
    )
    expect(diagnostics.items).toContainEqual(
      expect.objectContaining({
        kind: 'diagnostic',
        source: 'host-review',
        code: 'review-text',
        message: 'Review this authored value',
        severity: 'warning',
        stale: false,
        targets: [
          expect.objectContaining({
            documentId: result.beforeDiagnostics.documentId,
            revision: result.beforeDiagnostics.revision,
            expectedType: 'docTable',
          }),
        ],
      }),
    )
    expect(result.saved).toBe(true)
    expect(result.saves).toBe(1)
    expect(result.state).toMatchObject({ dirty: false })
    const bytes = Uint8Array.from(result.bytes)
    await writeFile(test.info().outputPath('hosted-neutral-contracts.docx'), bytes)
    const saved = await JSZip.loadAsync(bytes)
    const xml = await saved.file('word/document.xml')!.async('string')
    for (const name of ['tblGrid', 'tblPr', 'tcPr']) {
      const properties = (body: string) =>
        body.match(new RegExp(`<w:${name}\\b[\\s\\S]*?</w:${name}>`, 'g')) ?? []
      expect(properties(xml)).toEqual(properties(original))
    }
    expect(xml.match(/<w:vMerge\b/g)).toHaveLength(2)
    expect(xml).toContain('KEEP_HEADING')
    expect(xml).toContain('REWRITTEN_BODY')
    expect(xml).toContain('FILLED_MIXED')
    expect(xml).toContain('NEIGHBOR')
    expect(xml).toContain('AFTER_TABLE')
    expect(xml).not.toContain('BODY_TO_REWRITE')
    expect(xml).not.toContain('WRONG_RANGE')
    expect(xml).toContain('<w:sz w:val="34"/>')
    expect(xml).toContain('<w:jc w:val="right"/>')
    const followup = await page.evaluate(async () => {
      const { editor, fixture } = window as unknown as FixtureWindow
      const caller = editor.runtime.connect({ id: 'neutral-save-baselines' })
      const table = async () => {
        caller.context()
        const result = await caller.execute({
          id: 'current-table',
          name: 'query_document',
          input: { type: 'docTable' },
        })
        if (result.isError) throw new Error(result.output)
        return (JSON.parse(result.output) as DocsQueryResult).items[0].target
      }
      try {
        const inserted = await caller.execute({
          id: 'insert-before-source',
          name: 'apply_ops',
          input: {
            ops: [
              {
                op: 'insertTableRow',
                target: { engine: await table() },
                row: 0,
                position: 'before',
              },
            ],
          },
        })
        if (inserted.isError) throw new Error(inserted.output)
        const firstSave = await editor.documents.save()
        const recolored = await caller.execute({
          id: 'edit-refreshed-source',
          name: 'apply_ops',
          input: {
            ops: [
              {
                op: 'setTableCellFormat',
                target: { engine: await table() },
                range: { row: 1, col: 1 },
                fill: '#112233',
              },
            ],
          },
        })
        if (recolored.isError) throw new Error(recolored.output)
        const secondSave = await editor.documents.save()
        return { firstSave, secondSave, bytes: fixture.saved, saves: fixture.saves }
      } finally {
        caller.close()
      }
    })
    expect(followup.firstSave).toBe(true)
    expect(followup.secondSave).toBe(true)
    expect(followup.saves).toBe(3)
    await writeFile(
      test.info().outputPath('hosted-neutral-followup.docx'),
      Uint8Array.from(followup.bytes),
    )
    const followupZip = await JSZip.loadAsync(Uint8Array.from(followup.bytes))
    const followupXml = await followupZip.file('word/document.xml')!.async('string')
    expect(followupXml.match(/<w:tblGrid\b[\s\S]*?<\/w:tblGrid>/)?.[0]).toBe(
      original.match(/<w:tblGrid\b[\s\S]*?<\/w:tblGrid>/)?.[0],
    )
    expect(followupXml).toContain('w:fill="112233"')
    expect(followupXml.match(/<w:tr\b/g)).toHaveLength(3)
    const reopened = await page.evaluate(async () => {
      const { editor } = window as unknown as FixtureWindow
      const opened = await editor.documents.open()
      const caller = editor.runtime.connect({ id: 'neutral-contracts-reopened' })
      try {
        const context = caller.context()
        const queried = await caller.execute({
          id: 'reopened-cells',
          name: 'query_document',
          input: { domain: 'cells' },
        })
        if (queried.isError) throw new Error(queried.output)
        const diagnostics = await caller.execute({
          id: 'reopened-diagnostics',
          name: 'read_document_diagnostics',
          input: { source: 'host-review' },
        })
        if (diagnostics.isError) throw new Error(diagnostics.output)
        return {
          opened,
          context,
          cells: JSON.parse(queried.output) as DocsQueryResult,
          text: editor.inspection.snapshot().text,
          diagnostics: JSON.parse(diagnostics.output),
        }
      } finally {
        caller.close()
      }
    })
    expect(reopened.opened).toBe(true)
    expect(reopened.context.documentId).not.toBe(result.before.documentId)
    expect(reopened.text).toContain('KEEP_HEADING')
    expect(reopened.text).toContain('REWRITTEN_BODY')
    expect(reopened.text).not.toContain('WRONG_RANGE')
    expect(reopened.cells.items).toHaveLength(5)
    expect(
      reopened.cells.items.find((item) => item.target.cell?.row === 1 && item.target.cell.col === 0)
        ?.html,
    ).toContain('FILLED_MIXED')
    expect(
      reopened.cells.items.find((item) => item.target.cell?.row === 1 && item.target.cell.col === 1)
        ?.html,
    ).toContain('NEIGHBOR')
    expect(reopened.diagnostics.items).toEqual([])
  })
})

test('explicit section deletion updates live routing, undo and saved section ownership', async () => {
  test.setTimeout(120_000)
  const fixture = await JSZip.loadAsync(
    await readFile(
      resolve(__dirname, '../apps/docs/tests/fixtures/foraoffice-header-textbox.docx'),
    ),
  )
  const source = await fixture.file('word/document.xml')!.async('string')
  fixture.file(
    'word/document.xml',
    source.replace(
      '<w:body>',
      '<w:body><w:p><w:pPr><w:mirrorIndents/><w:sectPr><w:type w:val="nextPage"/><w:pgSz w:w="10000" w:h="15000"/></w:sectPr></w:pPr><w:r><w:t>SECTION END</w:t></w:r></w:p>',
    ),
  )
  await withHostedDocument(await fixture.generateAsync({ type: 'nodebuffer' }), async (page) => {
    const result = await page.evaluate(async () => {
      const { editor, fixture } = window as unknown as FixtureWindow
      const caller = editor.runtime.connect({ id: 'section-deletion-acceptance' })
      const query = async (id: string, input: Record<string, string | number>) => {
        const result = await caller.execute({ id, name: 'query_document', input })
        if (result.isError) throw new Error(result.output)
        return JSON.parse(result.output) as DocsQueryResult
      }
      try {
        const before = caller.context()
        const sectionsBefore = await query('sections-before', { domain: 'sections' })
        const headersBefore = await query('headers-before', {
          domain: 'headers',
          type: 'textbox',
          containsText: 'OLD_HEADER',
        })
        const body = await query('section-target', {
          domain: 'body',
          containsText: 'SECTION END',
        })
        if (body.items.length !== 1) throw new Error('Expected one section-ending paragraph')
        const item = body.items[0]
        if (!item.structuresComplete) throw new Error('Expected the complete structure inventory')
        const boundaries = item.structures?.filter((structure) => structure.kind === 'section')
        if (boundaries?.length !== 1) throw new Error('Expected one section boundary')
        const input = {
          startBlockIndex: item.blockIndex,
          endBlockIndex: item.blockIndex,
          html: '<p>SECTION REMOVED</p>',
        }
        const refused = await caller.execute({
          id: 'ordinary-section-edit',
          name: 'replace_blocks',
          input,
        })
        const afterRefusal = caller.context()
        const removed = await caller.execute({
          id: 'explicit-section-edit',
          name: 'replace_blocks',
          input: { ...input, deleteStructures: [boundaries[0].id] },
        })
        const sectionsAfter = await query('sections-after', { domain: 'sections' })
        const headersAfter = await query('headers-after', {
          domain: 'headers',
          type: 'textbox',
          containsText: 'OLD_HEADER',
        })
        caller.context()
        const undo = await caller.execute({
          id: 'undo-section-delete',
          name: 'document_history',
          input: { action: 'undo' },
        })
        const sectionsUndone = await query('sections-undone', { domain: 'sections' })
        const headersUndone = await query('headers-undone', {
          domain: 'headers',
          type: 'textbox',
          containsText: 'OLD_HEADER',
        })
        caller.context()
        const redo = await caller.execute({
          id: 'redo-section-delete',
          name: 'document_history',
          input: { action: 'redo' },
        })
        const sectionsRedone = await query('sections-redone', { domain: 'sections' })
        caller.context()
        const routed = await caller.execute({
          id: 'edit-routed-header',
          name: 'set_header_footer',
          input: {
            kind: 'header',
            section: 0,
            textboxIndex: 0,
            text: 'ROUTED_HEADER {PAGE}/{NUMPAGES}',
          },
        })
        const headersRouted = await query('headers-routed', {
          domain: 'headers',
          type: 'textbox',
          containsText: 'ROUTED_HEADER',
        })
        const saved = await editor.documents.save()
        return {
          before,
          sectionsBefore,
          headersBefore,
          refused,
          afterRefusal,
          removed,
          sectionsAfter,
          headersAfter,
          undo,
          sectionsUndone,
          headersUndone,
          redo,
          sectionsRedone,
          routed,
          headersRouted,
          saved,
          bytes: fixture.saved,
        }
      } finally {
        caller.close()
      }
    })
    expect(result.sectionsBefore.items).toHaveLength(2)
    expect(result.headersBefore.items).toHaveLength(1)
    expect(result.headersBefore.items[0].target.address?.section).toBe(1)
    expect(result.refused).toMatchObject({ isError: true, committed: false, mutated: false })
    expect(result.afterRefusal).toEqual(result.before)
    expect(result.removed.isError).not.toBe(true)
    expect(result.removed).toMatchObject({ committed: true, mutated: true })
    expect(result.sectionsAfter.items).toHaveLength(1)
    expect(result.sectionsAfter.page.complete).toBe(true)
    expect(result.headersAfter.items).toHaveLength(1)
    expect(result.headersAfter.items[0].target.address?.section).toBe(0)
    expect(result.undo.isError).not.toBe(true)
    expect(result.sectionsUndone.items).toHaveLength(2)
    expect(result.headersUndone.items).toHaveLength(1)
    expect(result.headersUndone.items[0].target.address?.section).toBe(1)
    expect(result.redo.isError).not.toBe(true)
    expect(result.sectionsRedone.items).toHaveLength(1)
    expect(result.routed.isError).not.toBe(true)
    expect(result.routed).toMatchObject({ committed: true, mutated: true })
    expect(result.headersRouted.items).toHaveLength(1)
    expect(result.headersRouted.items[0].target.address?.section).toBe(0)
    expect(result.headersRouted.items[0].html).toContain('ROUTED_HEADER')
    expect(result.headersRouted.items[0].html).not.toContain('OLD_HEADER')
    expect(result.saved).toBe(true)

    const saved = Uint8Array.from(result.bytes)
    await writeFile(test.info().outputPath('hosted-section-delete.docx'), saved)
    const zip = await JSZip.loadAsync(saved)
    const xml = await zip.file('word/document.xml')!.async('string')
    expect(xml.match(/<w:sectPr\b/g)).toHaveLength(1)
    expect(xml).not.toContain('w:w="10000"')
    const parser = new XMLParser({ ignoreAttributes: false, attributeNamePrefix: '' })
    const body = parser.parse(xml)['w:document']['w:body']
    const first = [body['w:p']].flat()[0]
    expect(first['w:pPr']).toHaveProperty('w:mirrorIndents')
    expect(first['w:pPr']).not.toHaveProperty('w:sectPr')
    const firstText = first['w:r']['w:t']
    expect(
      typeof firstText === 'object' && firstText !== null ? firstText['#text'] : firstText,
    ).toBe('SECTION REMOVED')
    const section = body['w:sectPr']
    expect(section['w:pgSz']['w:w']).toBe('11906')
    const reference = [section['w:headerReference']]
      .flat()
      .find((ref) => ref['w:type'] === 'default')
    const rels = parser.parse(await zip.file('word/_rels/document.xml.rels')!.async('string'))
    const relationship = [rels.Relationships.Relationship]
      .flat()
      .find((rel) => rel.Id === reference['r:id'])
    const target = relationship.Target
    const part = posix.normalize(target.startsWith('/') ? target.slice(1) : `word/${target}`)
    expect(zip.file(part)).not.toBeNull()
    const header = await zip.file(part)!.async('string')
    expect(header).toContain('ROUTED_HEADER')
    expect(header).not.toContain('OLD_HEADER')
    const originalSection = parser.parse(source)['w:document']['w:body']['w:sectPr']
    const originalReference = [originalSection['w:headerReference']]
      .flat()
      .find((ref) => ref['w:type'] === 'default')
    const originalRels = parser.parse(
      await fixture.file('word/_rels/document.xml.rels')!.async('string'),
    )
    const originalRelationship = [originalRels.Relationships.Relationship]
      .flat()
      .find((rel) => rel.Id === originalReference['r:id'])
    const originalTarget = originalRelationship.Target
    const originalPart = posix.normalize(
      originalTarget.startsWith('/') ? originalTarget.slice(1) : `word/${originalTarget}`,
    )
    const originalHeader = await fixture.file(originalPart)!.async('string')
    expect(relationship.Type).toBe(originalRelationship.Type)
    expect(part).not.toBe(originalPart)
    expect(await zip.file(originalPart)!.async('string')).toBe(originalHeader)
    const geometry = (xml: string) =>
      [...xml.matchAll(/<(wp:anchor|wp:inline|v:shape)\b[\s\S]*?<\/\1>/g)].map(([container]) =>
        createHash('sha256')
          .update(
            container.replace(
              /<w:txbxContent\b[^>]*>[\s\S]*?<\/w:txbxContent>/g,
              '<w:txbxContent/>',
            ),
          )
          .digest('hex'),
      )
    const originalGeometry = geometry(originalHeader)
    expect(originalGeometry).toHaveLength(2)
    expect(geometry(header)).toEqual(originalGeometry)
    const boxes = [...header.matchAll(/<w:txbxContent\b[^>]*>([\s\S]*?)<\/w:txbxContent>/g)]
    expect(boxes).toHaveLength(2)
    for (const [, contents] of boxes) {
      expect(contents).toContain('ROUTED_HEADER')
      expect(contents).toMatch(/<w:instrText\b[^>]*>\s*PAGE\b/)
      expect(contents).toMatch(/<w:instrText\b[^>]*>\s*NUMPAGES\b/)
      for (const kind of ['begin', 'separate', 'end'])
        expect(
          contents.match(new RegExp(`<w:fldChar\\b[^>]*w:fldCharType="${kind}"`, 'g')),
        ).toHaveLength(2)
    }
    expect(header.match(/<mc:Choice\b/g)).toHaveLength(1)
    expect(header.match(/<mc:Fallback\b/g)).toHaveLength(1)

    const reopened = await page.evaluate(async () => {
      const { editor } = window as unknown as FixtureWindow
      const opened = await editor.documents.open()
      const caller = editor.runtime.connect({ id: 'section-deletion-reopened' })
      try {
        const sections = await caller.execute({
          id: 'reopened-sections',
          name: 'query_document',
          input: { domain: 'sections' },
        })
        const headers = await caller.execute({
          id: 'reopened-headers',
          name: 'query_document',
          input: { domain: 'headers', type: 'textbox', containsText: 'ROUTED_HEADER' },
        })
        if (sections.isError || headers.isError) throw new Error(sections.output + headers.output)
        return {
          opened,
          sections: JSON.parse(sections.output) as DocsQueryResult,
          headers: JSON.parse(headers.output) as DocsQueryResult,
        }
      } finally {
        caller.close()
      }
    })
    expect(reopened.opened).toBe(true)
    expect(reopened.sections.items).toHaveLength(1)
    expect(reopened.headers.items).toHaveLength(1)
    expect(reopened.headers.items[0].target.address?.section).toBe(0)
  })
})

function squareRightPicture(i: number, x: number, y: number, size: number, allowOverlap = true) {
  const dimension = size * 9525
  return IMAGE_PARAGRAPH_XML.replace(
    '<wp:inline>',
    `<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="251658240" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="${Number(allowOverlap)}"><wp:simplePos x="0" y="0"/>` +
      `<wp:positionH relativeFrom="margin"><wp:posOffset>${x * 9525}</wp:posOffset></wp:positionH>` +
      `<wp:positionV relativeFrom="margin"><wp:posOffset>${y * 9525}</wp:posOffset></wp:positionV>`,
  )
    .replace(
      'cx="914400" cy="914400"/>',
      `cx="${dimension}" cy="${dimension}"/><wp:wrapSquare wrapText="left"/><wp:docPr id="${i + 1}" name="Picture ${i + 1}"/>`,
    )
    .replace('</wp:inline>', '</wp:anchor>')
}

test('standard MCP aligns side-wrapped pictures without changing their anchor paragraphs or wrap', async () => {
  const left = [13, 163, 313]
  const pictures = left.map((x, i) => squareRightPicture(i, x, 20 + i * 20, [100, 120, 135][i]))
  const body = '<w:p><w:r><w:t>Keep body text beside the pictures.</w:t></w:r></w:p>'
  const original = Buffer.from(
    await buildDocx({ withImage: true, bodyXml: pictures.join('') + body }),
  )
  await withHostedDocument(original, async (page) => {
    const mcp = await connectHostedMcp(page)
    try {
      for (const base of ['margin', 'page'] as const) {
        const initial = await mcp.query('images')
        expect(initial.items).toHaveLength(3)
        const position = base === 'margin' ? 0 : 96
        const ops = initial.items.flatMap(({ target }, i) => [
          { op: 'setImageProperties', target: { engine: target }, widthPx: 125, heightPx: 125 },
          {
            op: 'setImagePosition',
            target: { engine: target },
            relativeTo: base,
            xPx: left[i] + position,
            yPx: position,
          },
        ])
        expect((await mcp.call('apply_ops', { ops })).structuredContent).toMatchObject({
          committed: true,
        })
        const checkRow = async () => {
          const { items } = await mcp.query('images')
          expect(items).toHaveLength(3)
          const layouts = items.map((item) => item.imageLayout!)
          expect(layouts.map(({ widthPx, heightPx, wrap }) => [widthPx, heightPx, wrap])).toEqual(
            left.map(() => [125, 125, 'square-right']),
          )
          const boxes = layouts.map(({ pageRect }) => pageRect!)
          expect(boxes.map((box) => box?.pageNumber)).toEqual([1, 1, 1])
          for (let i = 0; i < boxes.length; i++) {
            expect(Math.abs(boxes[i].topPx - 96)).toBeLessThanOrEqual(2)
            expect(Math.abs(boxes[i].leftPx - (left[i] + 96))).toBeLessThanOrEqual(2)
            if (i > 0)
              expect(boxes[i - 1].leftPx + boxes[i - 1].widthPx).toBeLessThan(boxes[i].leftPx)
          }
        }
        await expect(checkRow).toPass({ timeout: 5000 })
      }
      const savePath = test.info().outputPath('hosted-saved.docx')
      expect((await mcp.call('save_document', { path: savePath })).structuredContent).toMatchObject(
        { committed: true },
      )
      const saved = await JSZip.loadAsync(await readFile(savePath))
      expect(await saved.file('word/document.xml')!.async('string')).toContain(body)
    } finally {
      await mcp.close()
    }
  })
  await withHostedDocument(
    await readFile(test.info().outputPath('hosted-saved.docx')),
    async (page) => {
      const reopened = await connectHostedMcp(page)
      try {
        await expect(async () => {
          const { items } = await reopened.query('images')
          expect(items.map((item) => item.imageLayout?.wrap)).toEqual(
            left.map(() => 'square-right'),
          )
          expect(items.map((item) => item.imageLayout?.pageRect?.pageNumber)).toEqual([1, 1, 1])
          expect(
            items.map((item) => Math.abs((item.imageLayout?.pageRect?.topPx ?? 0) - 96) <= 2),
          ).toEqual([true, true, true])
        }).toPass({ timeout: 3000 })
      } finally {
        await reopened.close()
      }
    },
  )
})

test('standard MCP reports and persists visible picture geometry in the bounded editor', async () => {
  const original = Buffer.from(
    await buildDocx({
      withImage: true,
      bodyXml: '<w:p><w:r><w:t>Visible picture</w:t></w:r></w:p>' + IMAGE_PARAGRAPH_XML,
    }),
  )
  const options = { bounded: true }
  const savePath = test.info().outputPath('hosted-saved.docx')
  await withHostedDocument(
    original,
    async (page) => {
      await expect(page.locator('[data-model-viewport]')).toBeVisible()
      const mcp = await connectHostedMcp(page)
      try {
        const image = async () => (await mcp.query('images')).items[0]
        await expect.poll(async () => (await image())?.imageLayout?.pageRect?.pageNumber).toBe(1)
        const before = await image()
        expect(before.imageLayout?.pageRect?.widthPx).toBeCloseTo(96, 0)
        const resize = await mcp.call('apply_ops', {
          ops: [
            {
              op: 'setImageProperties',
              target: { engine: before.target },
              widthPx: 74,
              heightPx: 48,
            },
          ],
        })
        expect(resize.structuredContent).toMatchObject({ committed: true })
        await expect(async () => {
          const next = await image()
          expect(next.imageId).toBe(before.imageId)
          expect(next.imageLayout?.pageRect?.widthPx).toBeCloseTo(74, 0)
          expect(next.imageLayout?.pageRect?.heightPx).toBeCloseTo(48, 0)
        }).toPass({ timeout: 5000 })
        await expect(page.locator('[data-model-viewport]')).toBeVisible()
        expect(
          (await mcp.call('save_document', { path: savePath })).structuredContent,
        ).toMatchObject({
          committed: true,
        })
      } finally {
        await mcp.close()
      }
    },
    false,
    options,
  )
  await withHostedDocument(
    await readFile(savePath),
    async (page) => {
      const mcp = await connectHostedMcp(page)
      try {
        await expect
          .poll(async () => (await mcp.query('images')).items[0]?.imageLayout?.pageRect?.pageNumber)
          .toBe(1)
        const picture = (await mcp.query('images')).items[0].imageLayout
        expect(picture).toMatchObject({ widthPx: 74, heightPx: 48 })
        expect(picture?.pageRect?.widthPx).toBeCloseTo(74, 0)
        expect(picture?.pageRect?.heightPx).toBeCloseTo(48, 0)
      } finally {
        await mcp.close()
      }
    },
    false,
    options,
  )
})

test('timed autosave preserves an equivalent engine target after disk commit', async () => {
  const original = Buffer.from(
    await buildDocx({
      bodyXml: '<w:p><w:r><w:t>alpha</w:t></w:r></w:p><w:p><w:r><w:t>delta</w:t></w:r></w:p>',
    }),
  )
  await withHostedDocument(
    original,
    async (page) => {
      const mcp = await connectHostedMcp(page)
      try {
        expect((await mcp.call('get_document_context')).isError).not.toBe(true)
        const edit = await mcp.call('replace_blocks', {
          startBlockIndex: 0,
          endBlockIndex: 0,
          html: '<p>added</p><p>alpha</p>',
        })
        expect(edit.structuredContent).toMatchObject({ committed: true })
        const read = await mcp.call('query_document', { containsText: 'alpha' })
        expect(read.isError).not.toBe(true)
        const reference = (
          JSON.parse(
            (read.structuredContent as unknown as DocsOperationResult).output,
          ) as DocsQueryResult
        ).items[0].target
        expect(await page.evaluate(() => (window as unknown as FixtureWindow).fixture.saves)).toBe(
          0,
        )
        await expect
          .poll(() =>
            page.evaluate(() => {
              const { editor, fixture } = window as unknown as FixtureWindow
              return {
                saves: fixture.saves,
                automatic: fixture.savedAutomatically,
                dirty: editor.documents.state()?.dirty,
              }
            }),
          )
          .toEqual({ saves: 1, automatic: true, dirty: false })
        const saved = await JSZip.loadAsync(
          await readFile(test.info().outputPath('hosted-saved.docx')),
        )
        const xml = await saved.file('word/document.xml')!.async('string')
        expect(xml).toContain('added')
        expect(xml).toContain('alpha')
        const ops = [
          { op: 'findReplace', find: 'alpha', replace: 'bravo', target: { engine: reference } },
        ]
        const result = await mcp.call('apply_ops', { ops })
        expect(result.structuredContent, JSON.stringify(result.structuredContent)).toMatchObject({
          committed: true,
        })
        const body = await mcp.call('read_blocks', { startBlockIndex: 0, endBlockIndex: 2 })
        expect(JSON.stringify(body.content)).toContain('bravo')
        expect((await mcp.call('apply_ops', { ops })).structuredContent).toMatchObject({
          committed: false,
          errorCode: 'stale_target',
        })
      } finally {
        await mcp.close()
      }
    },
    true,
    { intervalMs: 3_000, onBlur: false },
  )
})

for (const allowOverlap of [false, true]) {
  test(`page-positioned square pictures respect allowOverlap=${allowOverlap}`, async () => {
    const bodyXml =
      squareRightPicture(0, 100, 0, 125) + squareRightPicture(1, 200, 0, 125, allowOverlap)
    const bytes = Buffer.from(await buildDocx({ withImage: true, bodyXml }))
    await withHostedDocument(bytes, async (page) => {
      const mcp = await connectHostedMcp(page)
      try {
        await expect(async () => {
          const { items } = await mcp.query('images')
          const [a, b] = items.map((item) => item.imageLayout!.pageRect!)
          expect(a.pageNumber).toBe(1)
          expect(b.pageNumber).toBe(1)
          expect(a.leftPx + a.widthPx - b.leftPx).toBeGreaterThan(20)
          const expectedTop = allowOverlap ? a.topPx : a.topPx + a.heightPx
          expect(Math.abs(b.topPx - expectedTop)).toBeLessThanOrEqual(2)
        }).toPass({ timeout: 3000 })
      } finally {
        await mcp.close()
      }
    })
  })
}

const dragTable = (floating = false, rows = floating ? 2 : 36) => {
  const row = (i: number) =>
    `<w:tr>${['North', 'South', 'West'].map((text) => `<w:tc><w:p><w:r><w:t>${text} ${i}</w:t></w:r></w:p></w:tc>`).join('')}</w:tr>`
  const position = floating
    ? '<w:tblpPr w:horzAnchor="margin" w:vertAnchor="text" w:tblpXSpec="center" w:tblpY="0"/>'
    : ''
  return `<w:tbl><w:tblPr>${position}<w:tblW w:w="4500" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="1500"/>'.repeat(3)}</w:tblGrid>${Array.from({ length: rows }, (_, i) => row(i)).join('')}</w:tbl>`
}

async function trackDragFrames(page: Page, selector: string, index = 0) {
  await page.evaluate(
    ({ selector, index }) => {
      const frames: number[][] = []
      let running = true
      const read = () => {
        const box = document.querySelectorAll(selector)[index]?.getBoundingClientRect()
        if (box?.width && box.height) frames.push([box.x, box.y, box.width, box.height])
      }
      let sampled = 0
      const frame = () => {
        if (!running) return
        read()
        sampled++
        requestAnimationFrame(frame)
      }
      window.addEventListener('mouseup', () => requestAnimationFrame(frame), { once: true })
      Object.assign(window, {
        readDragFrames: async () => {
          while (sampled < 24) await new Promise(requestAnimationFrame)
          running = false
          return frames
        },
      })
    },
    { selector, index },
  )
  return () =>
    page.evaluate(() =>
      (window as Window & { readDragFrames: () => Promise<number[][]> }).readDragFrames(),
    )
}

async function measureDragMotion(page: Page, x: number, y: number, dx: number, dy: number) {
  const cdp =
    process.env.FORAOFFICE_DRAG_MEASURE && !sdkHostIsElectron
      ? await page.context().newCDPSession(page)
      : null
  await cdp?.send('Performance.enable')
  const stats = async () =>
    Object.fromEntries(
      (await cdp?.send('Performance.getMetrics'))?.metrics.map(({ name, value }) => [
        name,
        value,
      ]) ?? [],
    )
  try {
    const before = await stats()
    for (let step = 1; step <= 24; step++) {
      await page.mouse.move(x + (dx * step) / 24, y + (dy * step) / 24)
      await page.evaluate(() => new Promise(requestAnimationFrame))
    }
    if (!cdp) return
    const during = await stats()
    const measures = Object.fromEntries(
      ['LayoutCount', 'RecalcStyleCount', 'LayoutDuration', 'TaskDuration'].map((key) => [
        key,
        during[key] - before[key],
      ]),
    )
    await test.info().attach('pointer preview metrics', {
      body: JSON.stringify(measures),
      contentType: 'application/json',
    })
  } finally {
    await cdp?.detach()
  }
}

const tableResizeCases = [
  { grip: 'column', bounded: false },
  { grip: 'row', bounded: false },
  { grip: 'corner', bounded: false },
  { grip: 'row', bounded: true },
  { grip: 'corner', bounded: true },
] as const

for (const { grip, bounded } of tableResizeCases) {
  const surface = bounded ? ' in the bounded editor' : ''
  test(`table ${grip} resize previews a dashed guide and applies geometry on release${surface}`, async () => {
    const bytes = Buffer.from(
      await buildDocx({ bodyXml: dragTable(false, grip === 'corner' && bounded ? 12 : undefined) }),
    )
    const checkResize = async (page: Page) => {
      if (grip === 'corner') await page.setViewportSize({ width: 1280, height: 1400 })
      const editor = page.locator(
        bounded ? '[data-model-viewport] .ProseMirror[contenteditable=true]' : '.editor-scroll',
      )
      const table = editor.locator('table.doc-table').first()
      const first = table.locator('tr').first().locator('td').first()
      const sizes = () =>
        table.evaluate((el) => {
          const r = (el as HTMLTableElement).rows[0]
          return [
            r.cells[0].getBoundingClientRect().width,
            r.getBoundingClientRect().height,
            el.getBoundingClientRect().width,
          ]
        })
      const hover = async () => {
        if (grip !== 'corner') return first.hover()
        const target = () =>
          editor.evaluate((root) => {
            const tables = [...root.querySelectorAll<HTMLTableElement>('table.doc-table')].reverse()
            for (const el of tables) {
              const cell = el.rows[el.rows.length - 1]?.cells
              const last = cell?.[cell.length - 1]
              if (!last) continue
              const rect = last.getBoundingClientRect()
              const x = rect.left + rect.width / 2
              const y = rect.bottom - Math.min(8, rect.height / 2)
              if (last.contains(document.elementFromPoint(x, y))) return { x, y }
            }
            return null
          })
        let point = await target()
        if (!point) {
          await page.locator('.editor-scroll').evaluate((el) => {
            el.scrollTop = el.scrollHeight
          })
          await expect.poll(target).not.toBeNull()
          point = await target()
        }
        await page.mouse.move(point!.x, point!.y)
      }
      await hover()
      const cell = (await first.boundingBox())!
      let at =
        grip === 'row'
          ? { x: cell.x + cell.width / 2, y: cell.y + cell.height - 1 }
          : { x: cell.x + cell.width - 1, y: cell.y + cell.height / 2 }
      if (grip === 'corner') {
        const handle = page.locator('.doc-table-resize').filter({ visible: true })
        await page.locator('.editor-scroll').evaluate((el) => {
          if (el.scrollTop < 1) return
          return new Promise<void>((resolve) => {
            el.addEventListener('scroll', () => resolve(), { once: true })
            el.scrollTop -= 1
          })
        })
        await expect(handle).toBeVisible()
        const box = (await handle.boundingBox())!
        at = { x: box.x + box.width / 2, y: box.y + box.height / 2 }
      }
      const dx = grip === 'row' ? 0 : 35
      const dy = grip === 'column' ? 0 : grip === 'corner' ? -40 : 35
      await page.mouse.move(at.x, at.y)
      await page.mouse.down()
      const before = await sizes()
      const guide = page.locator('.doc-drag-guide')
      await measureDragMotion(page, at.x, at.y, dx, dy)
      expect(await sizes()).toEqual(before)
      await expect(guide).toBeVisible()
      await expect(guide).toHaveCSS(
        grip === 'column' ? 'border-left-style' : 'border-top-style',
        'dashed',
      )
      await page.keyboard.press('Escape')
      await page.mouse.up()
      await expect(guide).toHaveCount(0)
      expect(await sizes()).toEqual(before)
      await hover()
      await page.mouse.move(at.x, at.y)
      await page.mouse.down()
      await page.mouse.move(at.x + dx, at.y + dy, { steps: 8 })
      await expect(guide).toBeVisible()
      await page.mouse.up()
      await expect(guide).toHaveCount(0)
      const metric = grip === 'column' ? 0 : grip === 'row' ? 1 : 2
      await expect.poll(async () => (await sizes())[metric] - before[metric]).toBeGreaterThan(25)
      if (grip === 'column') expect((await sizes())[2]).toBeCloseTo(before[2], 0)
      if (bounded) {
        const saved = await page.evaluate(async () => {
          const { editor, fixture } = window as unknown as FixtureWindow
          if (!(await editor.documents.save())) throw new Error('Unable to save resized row')
          return fixture.saved
        })
        const document = await JSZip.loadAsync(Buffer.from(saved))
        const xml = await document.file('word/document.xml')!.async('string')
        expect(xml).toMatch(/<w:trHeight\b[^>]*w:val="\d+"/)
      }
    }
    await withHostedDocument(bytes, checkResize, false, { bounded })
  })
}

for (const bounded of [false, true]) {
  const surface = bounded ? ' in the bounded editor' : ''
  test(`floating table uses an outline while moving and lands horizontally without a jump${surface}`, async () => {
    const before = '<w:p><w:r><w:t>Table placement check</w:t></w:r></w:p>'
    const bytes = Buffer.from(await buildDocx({ bodyXml: before + dragTable(true) + before }))
    const move = async (page: Page) => {
      const selector = '.editor-scroll table.doc-table'
      const table = page.locator(selector).first()
      await table.locator('td').first().hover()
      const handle = page.locator('.doc-table-handle').filter({ visible: true })
      await expect(handle).toBeVisible()
      const box = (await handle.boundingBox())!
      const start = (await table.boundingBox())!
      const x = box.x + box.width / 2
      const y = box.y + box.height / 2
      await page.mouse.move(x, y)
      await page.mouse.down()
      await measureDragMotion(page, x, y, 36, 30)
      expect(await table.boundingBox()).toEqual(start)
      await expect(page.locator('.doc-drag-guide')).toHaveCSS('border-top-style', 'dashed')
      const frames = await trackDragFrames(page, selector)
      await page.mouse.up()
      await expect.poll(async () => (await table.boundingBox())!.x).toBeCloseTo(start.x + 36, 0)
      const painted = await frames()
      expect(painted.length).toBeGreaterThanOrEqual(24)
      const final = (await table.boundingBox())!
      for (const [left, top] of painted) {
        expect(Math.abs(left - final.x)).toBeLessThan(1)
        expect(Math.abs(top - final.y)).toBeLessThan(1)
      }
      expect(Math.abs(final.y - (start.y + 30))).toBeLessThanOrEqual(2)
      await expect(page.locator('.doc-drag-guide')).toHaveCount(0)
    }
    await withHostedDocument(bytes, move, false, { bounded })
  })
}

test('drag matrix: floating table lands at the guide after scrolling', async () => {
  const note = (i: number) => `<w:p><w:r><w:t>Morrow station log ${i}</w:t></w:r></w:p>`
  const bytes = Buffer.from(
    await buildDocx({
      bodyXml:
        note(0) + dragTable(true) + Array.from({ length: 64 }, (_, i) => note(i + 1)).join(''),
    }),
  )
  await withHostedDocument(bytes, async (page) => {
    const scroller = page.locator('.editor-scroll')
    const table = scroller.locator('table.doc-table').first()
    await table.locator('td').first().hover()
    const handle = page.locator('.doc-table-handle')
    await expect(handle).toBeVisible()
    const box = (await handle.boundingBox())!
    const x = box.x + box.width / 2
    const y = box.y + box.height / 2
    const initialScroll = await scroller.evaluate((el) => el.scrollTop)
    await page.mouse.move(x, y)
    await page.mouse.down()
    await page.mouse.move(x + 36, y + 24, { steps: 6 })
    const guide = page.locator('.doc-drag-guide')
    await expect(guide).toBeVisible()
    const target = (await guide.boundingBox())!
    await page.mouse.wheel(0, 96)
    await expect
      .poll(() => scroller.evaluate((el) => el.scrollTop))
      .toBeGreaterThan(initialScroll + 70)
    expect(await guide.boundingBox()).toEqual(target)
    const frames = await trackDragFrames(page, '.editor-scroll table.doc-table')
    await page.mouse.up()
    await expect(guide).toHaveCount(0)
    const painted = await frames()
    expect(painted).toHaveLength(24)
    for (const [left, top] of painted) {
      expect(Math.abs(left - target.x)).toBeLessThanOrEqual(2)
      expect(Math.abs(top - target.y)).toBeLessThanOrEqual(2)
    }
  })
})

for (const bounded of [false, true]) {
  const surface = bounded ? ' in the bounded editor' : ''
  test(`an in-flow table moves using the same outline${surface}`, async () => {
    const paragraph = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`
    const bytes = Buffer.from(
      await buildDocx({
        bodyXml:
          paragraph('First paragraph') +
          dragTable(false, 2) +
          paragraph('Between') +
          paragraph('Destination'),
      }),
    )
    const move = async (page: Page) => {
      const editor = page
        .locator(bounded ? '[data-model-viewport] .ProseMirror' : '.editor-scroll .ProseMirror')
        .first()
      const table = editor.locator('table.doc-table').first()
      await table.locator('td').first().hover()
      const handle = await page.locator('.doc-table-handle').filter({ visible: true }).boundingBox()
      const destination = await page.getByText('Destination', { exact: true }).boundingBox()
      expect(handle && destination).toBeTruthy()
      const start = (await table.boundingBox())!
      const x = handle!.x + handle!.width / 2
      const y = handle!.y + handle!.height / 2
      const endX = destination!.x + 5
      const endY = destination!.y + destination!.height / 2
      await page.mouse.move(x, y)
      await page.mouse.down()
      await measureDragMotion(page, x, y, endX - x, endY - y)
      await page.mouse.move(endX + 2, endY)
      expect(await table.boundingBox()).toEqual(start)
      await expect(page.locator('.doc-drag-guide')).toBeVisible()
      await page.mouse.up()
      await expect(page.locator('.doc-drag-guide')).toHaveCount(0)
      await expect
        .poll(() =>
          editor.evaluate((el) =>
            [...el.children]
              .filter((child) => child.matches('p,table'))
              .map((child) => (child.tagName === 'TABLE' ? 'table' : child.textContent)),
          ),
        )
        .toEqual(['First paragraph', 'Between', 'table', 'Destination'])
    }
    await withHostedDocument(bytes, move, false, { bounded })
  })
}

for (const bounded of [false, true]) {
  const surface = bounded ? ' in the bounded editor' : ''
  test(`drag matrix: inline table moves across a section break and reopens in the new section${surface}`, async () => {
    const portrait = '<w:pgSz w:w="9000" w:h="4500"/>'
    const wide = '<w:pgSz w:w="10500" w:h="4500" w:orient="landscape"/>'
    const margins = '<w:pgMar w:top="480" w:right="720" w:bottom="480" w:left="720"/>'
    const original = Buffer.from(
      await buildDocx({
        bodyXml:
          '<w:p><w:r><w:t>Juniper dispatch</w:t></w:r></w:p>' +
          dragTable(false, 2) +
          `<w:p><w:pPr><w:sectPr>${portrait}${margins}</w:sectPr></w:pPr></w:p>` +
          '<w:p><w:r><w:t>Alder dispatch</w:t></w:r></w:p>' +
          '<w:p><w:r><w:t>Alder destination</w:t></w:r></w:p>',
        sectPrXml: `<w:sectPr>${wide}${margins}</w:sectPr>`,
      }),
    )
    let saved: Buffer | undefined
    const relatedBlocks = (page: Page) =>
      page.evaluate(() => {
        const state = (
          window as unknown as {
            __aidocs: {
              editor: {
                state: {
                  doc: {
                    content: { content: readonly { type: { name: string }; textContent: string }[] }
                  }
                }
              }
            }
          }
        ).__aidocs.editor.state
        return state.doc.content.content.flatMap((child) => {
          if (child.type.name === 'docTable') return ['table']
          return ['Juniper dispatch', 'Alder dispatch', 'Alder destination'].includes(
            child.textContent,
          )
            ? [child.textContent]
            : []
        })
      })
    const move = async (page: Page) => {
      const table = page.locator('.editor-scroll table.doc-table').first()
      await table.locator('td').first().hover()
      const grip = page.locator('.doc-table-handle').filter({ visible: true })
      const destination = page.getByText('Alder destination', { exact: true })
      await expect(grip).toBeVisible()
      await expect(destination).toBeInViewport()
      const handle = (await grip.boundingBox())!
      const finish = (await destination.boundingBox())!
      const x = handle.x + handle.width / 2
      const y = handle.y + handle.height / 2
      await page.mouse.move(x, y)
      await page.mouse.down()
      await measureDragMotion(page, x, y, finish.x + 5 - x, finish.y + finish.height / 2 - y)
      await page.mouse.move(finish.x + 7, finish.y + finish.height / 2)
      await expect(page.locator('.doc-drag-guide')).toBeVisible()
      await page.mouse.up()
      await expect
        .poll(() => relatedBlocks(page))
        .toEqual(['Juniper dispatch', 'Alder dispatch', 'table', 'Alder destination'])
      saved = Buffer.from(
        await page.evaluate(async () => {
          const { editor, fixture } = window as unknown as FixtureWindow
          if (!(await editor.documents.save())) throw new Error('Unable to save moved table')
          return fixture.saved
        }),
      )
    }
    await withHostedDocument(original, move, false, { bounded })
    const checkReopened = async (page: Page) => {
      await expect
        .poll(() => relatedBlocks(page))
        .toEqual(['Juniper dispatch', 'Alder dispatch', 'table', 'Alder destination'])
    }
    await withHostedDocument(saved!, checkReopened, false, { bounded })
  })
}

const pictureMoves = [
  { basis: 'margin', locked: false, x: 313, y: 80, pageX: 409, pageY: 176 },
  { basis: 'page', locked: true, x: 276, y: 236, pageX: 276, pageY: 236 },
] as const

for (const { basis, locked, x, y, pageX, pageY } of pictureMoves) {
  test(`mouse and MCP position the same floating picture at the same ${basis} coordinates`, async () => {
    const positions = [13, 163, 313]
    const body = '<w:p><w:r><w:t>Keep this paragraph unchanged.</w:t></w:r></w:p>'
    const pictures = positions.map((left, i) => {
      const pic = squareRightPicture(i, left, i === 2 ? 235 : 0, 125)
      if (i !== 2) return pic
      const withLock = pic.replace('locked="0"', `locked="${Number(locked)}"`)
      if (basis === 'margin') return withLock
      return withLock
        .replaceAll('relativeFrom="margin"', 'relativeFrom="page"')
        .replace(String(left * 9525), String((left + 96) * 9525))
        .replace(String(235 * 9525), String((235 + 96) * 9525))
    })
    const original = Buffer.from(
      await buildDocx({ withImage: true, bodyXml: pictures.join('') + body }),
    )
    const savedPosition = async (bytes: Buffer) => {
      const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string')
      expect(xml).toContain(body)
      const anchors = [...xml.matchAll(/<wp:anchor\b[^>]*>[\s\S]*?<\/wp:anchor>/g)].map(
        ([anchor]) => anchor,
      )
      expect(anchors.map((anchor) => anchor.match(/<wp:docPr id="(\d+)"/)?.[1])).toEqual([
        '1',
        '2',
        '3',
      ])
      expect(anchors[2]).toContain('<wp:wrapSquare wrapText="left"/>')
      expect(anchors[2]).toContain(`locked="${Number(locked)}"`)
      const coord = (axis: 'H' | 'V') => {
        const hit = new RegExp(
          `<wp:position${axis} relativeFrom="(${basis})"><wp:posOffset>(-?\\d+)</wp:posOffset>`,
        ).exec(anchors[2])
        expect(hit?.[1]).toBe(basis)
        return Number(hit?.[2]) / 9525
      }
      return { x: coord('H'), y: coord('V') }
    }
    const expectPosition = async (mcp: Awaited<ReturnType<typeof connectHostedMcp>>) => {
      await expect(async () => {
        const layout = (await mcp.query('images')).items[2].imageLayout!
        expect(layout.wrap).toBe('square-right')
        expect(layout.pageRect?.pageNumber).toBe(1)
        expect(Math.abs(layout.pageRect!.leftPx - pageX)).toBeLessThanOrEqual(2)
        expect(Math.abs(layout.pageRect!.topPx - pageY)).toBeLessThanOrEqual(2)
      }).toPass({ timeout: 4000 })
    }
    const operate = async (method: 'mouse' | 'mcp') => {
      let saved: Buffer | undefined
      await withHostedDocument(original, async (page) => {
        const mcp = await connectHostedMcp(page)
        try {
          const read = () => mcp.query('images')
          await expect
            .poll(
              async () =>
                (await read()).items.filter(({ imageLayout }) => imageLayout?.pageRect).length,
            )
            .toBe(3)
          const item = (await read()).items[2]
          if (method === 'mcp') {
            const moved = await mcp.call('apply_ops', {
              ops: [
                {
                  op: 'setImagePosition',
                  target: { engine: item.target },
                  relativeTo: basis,
                  xPx: x,
                  yPx: y,
                },
              ],
            })
            expect(moved.structuredContent).toMatchObject({ committed: true })
          } else {
            const box = await page
              .locator('.ProseMirror .doc-protected[data-doc-protected=image] .doc-img-wrap')
              .nth(2)
              .boundingBox()
            const rect = item.imageLayout!.pageRect!
            expect(box).not.toBeNull()
            const centerX = box!.x + box!.width / 2
            const centerY = box!.y + box!.height / 2
            await page.mouse.move(centerX, centerY)
            await page.mouse.down()
            await page.mouse.move(centerX + pageX - rect.leftPx, centerY + pageY - rect.topPx, {
              steps: 14,
            })
            const visual = '.editor-scroll .doc-protected[data-doc-protected=image] .doc-img-wrap'
            const readFrames = await trackDragFrames(page, visual, 2)
            await page.mouse.up()
            await expectPosition(mcp)
            const frames = await readFrames()
            expect(frames.length).toBeGreaterThanOrEqual(24)
            const left = box!.x + pageX - rect.leftPx
            const last = frames.at(-1)!
            expect(Math.abs(last[0] - left)).toBeLessThanOrEqual(2)
            for (const [x, y] of frames) {
              expect(Math.abs(x - last[0])).toBeLessThan(1)
              expect(Math.abs(y - last[1])).toBeLessThan(1)
            }
          }
          await expectPosition(mcp)
          const path = test.info().outputPath('hosted-saved.docx')
          expect(
            (await mcp.call('save_document', { path, overwrite: true })).structuredContent,
          ).toMatchObject({ committed: true })
          saved = await readFile(path)
        } finally {
          await mcp.close()
        }
      })
      return saved!
    }
    const mcpSaved = await operate('mcp')
    const mouseSaved = await operate('mouse')
    const mcpPosition = await savedPosition(mcpSaved)
    const mousePosition = await savedPosition(mouseSaved)
    expect(Math.abs(mousePosition.x - mcpPosition.x)).toBeLessThanOrEqual(1)
    expect(Math.abs(mousePosition.y - mcpPosition.y)).toBeLessThanOrEqual(1)
    for (const saved of [mouseSaved, mcpSaved]) {
      await withHostedDocument(saved, async (page) => {
        const reopened = await connectHostedMcp(page)
        try {
          await expectPosition(reopened)
        } finally {
          await reopened.close()
        }
      })
    }
  })
}

for (const { basis, direction, dropY } of [
  { basis: 'page', direction: 'down', dropY: 100 },
  { basis: 'page', direction: 'down', dropY: 50 },
  { basis: 'margin', direction: 'up', dropY: 100 },
  { basis: 'paragraph', direction: 'down', dropY: 100 },
] as const) {
  test(`cross-page picture drag ${direction} preserves ${basis} placement at ${dropY}px from release through reopen`, async () => {
    const paragraph = (text: string, pageBreak = false) =>
      `<w:p>${pageBreak ? '<w:pPr><w:pageBreakBefore/></w:pPr>' : ''}<w:r><w:t>${text}</w:t></w:r></w:p>`
    const first = ['Juniper opening', 'Juniper note', 'Juniper end']
    const second = ['Alder opening', 'Alder note', 'Alder end']
    const picture = squareRightPicture(0, 240, 35, 48)
      .replace('relativeFrom="margin"', `relativeFrom="${basis === 'page' ? 'page' : 'margin'}"`)
      .replace('<wp:positionV relativeFrom="margin">', `<wp:positionV relativeFrom="${basis}">`)
    const body =
      first.map((text) => paragraph(text)).join('') +
      (direction === 'down' ? picture : '') +
      second.map((text, i) => paragraph(text, i === 0)).join('') +
      (direction === 'up' ? picture : '')
    const original = Buffer.from(
      await buildDocx({
        bodyXml: body,
        withImage: true,
        sectPrXml:
          '<w:sectPr><w:pgSz w:w="10320" w:h="4500"/>' +
          '<w:pgMar w:top="480" w:right="720" w:bottom="480" w:left="720" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr>',
      }),
    )
    const source = direction === 'down' ? 1 : 2
    const destination = direction === 'down' ? 2 : 1
    const selector = '.editor-scroll .doc-protected[data-doc-protected=image] .doc-img-wrap'
    let saved: Buffer | undefined
    let savedRect: DocsImagePageRect | undefined
    await withHostedDocument(original, async (page) => {
      const mcp = await connectHostedMcp(page)
      try {
        const layout = async () => (await mcp.query('images')).items[0]?.imageLayout
        await expect.poll(async () => (await layout())?.pageRect?.pageNumber).toBe(source)
        const image = page.locator(selector)
        const box = (await image.boundingBox())!
        const readPaper = () =>
          page
            .locator('.editor-scroll .doc-page')
            .first()
            .evaluate((el) => {
              const r = el.getBoundingClientRect()
              const gap = el.querySelector<HTMLElement>('.page-gap')!
              return {
                x: r.left,
                tops: [
                  r.top,
                  gap.getBoundingClientRect().bottom -
                    parseFloat(gap.style.getPropertyValue('--gap-mt')),
                ],
              }
            })
        const paper = await readPaper()
        const x = paper.x + 350
        const y = paper.tops[destination - 1] + dropY
        const pointer = [box.x + box.width / 2, box.y + box.height / 2] as const
        const target = [x + box.width / 2, y + box.height / 2] as const
        const viewport = page.viewportSize() ?? { width: 1280, height: 800 }
        for (const [cx, cy] of [pointer, target]) {
          expect(cx).toBeGreaterThan(0)
          expect(cx).toBeLessThan(viewport.width)
          expect(cy).toBeGreaterThan(0)
          expect(cy).toBeLessThan(viewport.height)
        }
        await page.mouse.move(...pointer)
        await page.mouse.down()
        await measureDragMotion(page, ...pointer, target[0] - pointer[0], target[1] - pointer[1])
        const readFrames = await trackDragFrames(page, selector)
        await page.mouse.up()
        const frames = await readFrames()
        await expect.poll(async () => Boolean((await layout())?.pageRect)).toBe(true)
        const settled = await layout()
        const finalPaper = await readPaper()
        const capture = await page.evaluate(async () => {
          const { editor, fixture } = window as unknown as FixtureWindow
          return { ok: await editor.documents.save(), data: fixture.saved }
        })
        expect(capture.ok).toBe(true)
        saved = Buffer.from(capture.data)
        const xml = await (await JSZip.loadAsync(saved)).file('word/document.xml')!.async('string')
        await test.info().attach('cross-page positions', {
          body: JSON.stringify(
            {
              paper,
              finalPaper,
              box,
              target: [x, y],
              frames,
              settled,
              drawing: xml.match(/<wp:positionH[\s\S]*?<\/wp:positionV>/)?.[0],
            },
            null,
            2,
          ),
          contentType: 'application/json',
        })
        let after = -1
        for (const line of [...first, ...second]) {
          expect(xml.indexOf(line)).toBeGreaterThan(after)
          after = xml.indexOf(line)
        }
        expect(xml.match(/<wp:anchor\b/g)).toHaveLength(1)
        expect(xml.match(/<w:pageBreakBefore\b/g)).toHaveLength(1)
        expect(xml).toContain(`<wp:positionV relativeFrom="${basis}">`)
        expect(xml).toContain(
          `<wp:positionH relativeFrom="${basis === 'page' ? 'page' : 'margin'}">`,
        )
        expect(xml).toContain('<wp:wrapSquare wrapText="left"/>')
        expect(settled?.pageRect?.pageNumber).toBe(destination)
        savedRect = settled!.pageRect!
        expect(Math.abs(savedRect.leftPx - 350)).toBeLessThanOrEqual(3)
        expect(Math.abs(savedRect.topPx - dropY)).toBeLessThanOrEqual(3)
        expect(frames).toHaveLength(24)
        const [finalX, finalY] = frames.at(-1)!
        for (const [fx, fy] of frames) {
          expect(Math.abs(fx - finalX)).toBeLessThan(1)
          expect(Math.abs(fy - finalY)).toBeLessThan(1)
        }
      } finally {
        await mcp.close()
      }
    })
    await withHostedDocument(saved!, async (page) => {
      const mcp = await connectHostedMcp(page)
      try {
        await expect(async () => {
          const rect = (await mcp.query('images')).items[0]?.imageLayout?.pageRect
          expect(rect?.pageNumber).toBe(destination)
          expect(Math.abs(rect!.leftPx - savedRect!.leftPx)).toBeLessThanOrEqual(2)
          expect(Math.abs(rect!.topPx - savedRect!.topPx)).toBeLessThanOrEqual(2)
        }).toPass({ timeout: 4000 })
      } finally {
        await mcp.close()
      }
    })
  })
}

for (const { basis, direction, zoomPct } of [
  { basis: 'page', direction: 'down', zoomPct: 100 },
  { basis: 'page', direction: 'down', zoomPct: 120 },
  { basis: 'margin', direction: 'up', zoomPct: 100 },
  { basis: 'paragraph', direction: 'down', zoomPct: 100 },
] as const) {
  test(`picture drag with wheel scrolling ${direction} with ${basis} placement at ${zoomPct}% tracks the pointer and keeps the destination in view`, async () => {
    const paragraph = (text: string, startsPage = false) =>
      `<w:p>${startsPage ? '<w:pPr><w:pageBreakBefore/></w:pPr>' : ''}<w:r><w:t>${text}</w:t></w:r></w:p>`
    const paragraphBased = basis === 'paragraph'
    const image = squareRightPicture(0, 325, paragraphBased ? 35 : 225, 64)
      .replace('relativeFrom="margin"', `relativeFrom="${basis === 'page' ? 'page' : 'margin'}"`)
      .replace('<wp:positionV relativeFrom="margin">', `<wp:positionV relativeFrom="${basis}">`)
    const source = direction === 'down' ? 1 : 2
    const destination = direction === 'down' ? 2 : 1
    const note = (name: string, index: number) =>
      paragraph(`${name} notes for the sample document ${index}`)
    const fixture = Buffer.from(
      await buildDocx({
        withImage: true,
        bodyXml: ['Juniper', 'Alder', 'Birch']
          .map(
            (name, index) =>
              paragraph(`${name} opening`, index > 0) +
              (index + 1 === source && !paragraphBased ? image : '') +
              Array.from({ length: paragraphBased ? 3 : 8 }, (_, row) => note(name, row)).join('') +
              (index + 1 === source && paragraphBased ? image : ''),
          )
          .join(''),
        sectPrXml:
          `<w:sectPr><w:pgSz w:w="10320" w:h="${paragraphBased ? 9000 : 11700}"/>` +
          '<w:pgMar w:top="480" w:right="720" w:bottom="480" w:left="720" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr>',
      }),
    )
    const selector = '.editor-scroll .doc-protected[data-doc-protected=image] img.doc-protected-img'
    let saved: Buffer | undefined
    let settled: DocsImagePageRect | undefined
    await withHostedDocument(fixture, async (page) => {
      const mcp = await connectHostedMcp(page)
      try {
        const layout = async () => (await mcp.query('images')).items[0]?.imageLayout?.pageRect
        if (zoomPct !== 100) {
          await page.locator('.zoom-slider').evaluate((input: HTMLInputElement, value) => {
            const set = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')!.set!
            set.call(input, String(value))
            input.dispatchEvent(new Event('input', { bubbles: true }))
            input.dispatchEvent(new Event('change', { bubbles: true }))
          }, zoomPct)
        }
        const scale = zoomPct / 100
        await expect.poll(async () => (await layout())?.pageNumber).toBe(source)
        const visibleImage = page.locator(selector)
        await visibleImage.scrollIntoViewIfNeeded()
        const rails = page.locator('.editor-scroll').first()
        const state = () =>
          rails.evaluate((el, scale) => {
            const root =
              el.querySelector('.page-wrap > .doc-page') ?? el.querySelector('.doc-page')!
            const paper = root.getBoundingClientRect()
            const gaps = Array.from(
              root.querySelectorAll<HTMLElement>('.page-gap:not(.page-gap-carry)'),
            )
            return {
              left: paper.left,
              tops: [
                paper.top,
                ...gaps.map(
                  (gap) =>
                    gap.getBoundingClientRect().bottom -
                    (parseFloat(gap.style.getPropertyValue('--gap-mt')) || 0) * scale,
                ),
              ],
              scroll: el.scrollTop,
            }
          }, scale)
        await expect
          .poll(async () => ((await visibleImage.boundingBox())?.width ?? 0) / 64)
          .toBeCloseTo(scale, 2)
        const oldBox = (await visibleImage.boundingBox())!
        const viewport = (await rails.boundingBox())!
        const start = [oldBox.x + oldBox.width / 2, oldBox.y + oldBox.height / 2] as const
        const pointer = [
          start[0] + 20,
          Math.max(viewport.y + 100, Math.min(viewport.y + 210, start[1])),
        ] as const
        await page.mouse.move(...start)
        await page.mouse.down()
        await page.mouse.move(...pointer, { steps: 5 })
        const before = await state()
        const wheel = Math.round(
          before.tops[destination - 1] + 100 * scale + oldBox.height / 2 - pointer[1],
        )
        const expectedX = pointer[0] - oldBox.width / 2
        const expectedY = pointer[1] - oldBox.height / 2
        const wheelSamples = []
        let scrolled = before
        let sent = 0
        for (let step = 1; step <= 3; step++) {
          const next = Math.round((wheel * step) / 3)
          await page.mouse.wheel(0, next - sent)
          sent = next
          const previous = scrolled.scroll
          await expect.poll(async () => (await state()).scroll).not.toBe(previous)
          // The pointer stays still while the scrolling canvas moves.
          await page.evaluate(
            () =>
              new Promise((resolve) => requestAnimationFrame(() => requestAnimationFrame(resolve))),
          )
          scrolled = await state()
          wheelSamples.push({ scroll: scrolled.scroll, image: (await visibleImage.boundingBox())! })
        }
        expect(Math.abs(scrolled.scroll - before.scroll)).toBeGreaterThan(250)
        const readFrames = await trackDragFrames(page, selector)
        await page.mouse.up()
        const frames = await readFrames()
        await expect.poll(async () => Boolean(await layout())).toBe(true)
        settled = await layout()
        const final = await state()
        await test.info().attach('scrolling picture positions', {
          body: JSON.stringify(
            { before, scrolled, final, wheelSamples, expectedX, expectedY, frames, settled },
            null,
            2,
          ),
          contentType: 'application/json',
        })
        for (const { image } of wheelSamples) {
          expect(Math.abs(image.x - expectedX)).toBeLessThanOrEqual(2)
          expect(Math.abs(image.y - expectedY)).toBeLessThanOrEqual(2)
        }
        expect(
          Math.abs(final.tops[destination - 1] - scrolled.tops[destination - 1]),
        ).toBeLessThanOrEqual(1)
        expect(settled?.pageNumber).toBe(destination)
        expect(Math.abs(settled!.leftPx - (expectedX - scrolled.left) / scale)).toBeLessThanOrEqual(
          3,
        )
        expect(
          Math.abs(settled!.topPx - (expectedY - scrolled.tops[destination - 1]) / scale),
        ).toBeLessThanOrEqual(3)
        expect(frames).toHaveLength(24)
        for (const [x, y] of frames) {
          expect(Math.abs(x - expectedX)).toBeLessThanOrEqual(3)
          expect(Math.abs(y - expectedY)).toBeLessThanOrEqual(3)
        }
        const savedResult = await page.evaluate(async () => {
          const { editor, fixture } = window as unknown as FixtureWindow
          return { ok: await editor.documents.save(), bytes: fixture.saved }
        })
        expect(savedResult.ok).toBe(true)
        saved = Buffer.from(savedResult.bytes)
      } finally {
        await mcp.close()
      }
    })
    await withHostedDocument(saved!, async (page) => {
      const mcp = await connectHostedMcp(page)
      try {
        await expect(async () => {
          const rect = (await mcp.query('images')).items[0]?.imageLayout?.pageRect
          expect(rect?.pageNumber).toBe(destination)
          expect(Math.abs(rect!.leftPx - settled!.leftPx)).toBeLessThanOrEqual(2)
          expect(Math.abs(rect!.topPx - settled!.topPx)).toBeLessThanOrEqual(2)
        }).toPass({ timeout: 4000 })
      } finally {
        await mcp.close()
      }
    })
  })
}

test('dragging either picture on a later page keeps the picture selected and the page in place', async () => {
  const bytes = Buffer.from(await buildLaterPagePicturesDocx())
  for (const ordinal of [1, 0]) {
    let saved: Buffer | undefined
    let landing: { x: number; y: number; scrollTop: number } | undefined
    await withHostedDocument(
      bytes,
      async (page) => {
        const scroller = page.locator('.editor-scroll')
        await expect(page.locator('[data-model-viewport]')).toHaveAttribute('aria-busy', 'false')
        await scroller.evaluate((element) => {
          element.scrollTop = 1140
        })
        const pictures = scroller.locator('img.doc-inline-img, img.doc-protected-img')
        await expect(pictures).toHaveCount(2)
        const image = pictures.nth(ordinal)
        const other = pictures.nth(1 - ordinal)
        await image.scrollIntoViewIfNeeded()
        const start = (await image.boundingBox())!
        const scrollTop = await scroller.evaluate((element) => element.scrollTop)
        const x = start.x + start.width / 2
        const y = start.y + start.height / 2
        await page.mouse.move(x, y)
        await page.mouse.down()
        await page.mouse.move(x + 40, y + 18, { steps: 6 })
        await page.mouse.up()
        await expect(
          image.locator('xpath=ancestor::*[contains(@class, "ProseMirror-selectednode")]'),
        ).toHaveCount(1)
        await expect(
          other.locator('xpath=ancestor::*[contains(@class, "ProseMirror-selectednode")]'),
        ).toHaveCount(0)
        await expect
          .poll(async () =>
            Math.abs((await scroller.evaluate((element) => element.scrollTop)) - scrollTop),
          )
          .toBeLessThanOrEqual(2)
        await expect
          .poll(async () => {
            const landed = await image.boundingBox()
            return landed
              ? Math.max(Math.abs(landed.x - start.x - 40), Math.abs(landed.y - start.y - 18))
              : Infinity
          })
          .toBeLessThanOrEqual(4)
        const landed = (await image.boundingBox())!
        landing = { x: landed.x, y: landed.y, scrollTop }
        const data = await page.evaluate(async () => {
          const { editor, fixture } = window as unknown as FixtureWindow
          return (await editor.documents.save()) ? fixture.saved : []
        })
        expect(data.length).toBeGreaterThan(0)
        saved = Buffer.from(data)
      },
      false,
      { bounded: true },
    )
    await withHostedDocument(
      saved!,
      async (page) => {
        const scroller = page.locator('.editor-scroll')
        await expect(page.locator('[data-model-viewport]')).toHaveAttribute('aria-busy', 'false')
        await scroller.evaluate((element, top) => {
          element.scrollTop = top
        }, landing!.scrollTop)
        const image = scroller.locator('img.doc-inline-img, img.doc-protected-img').nth(ordinal)
        await expect(image).toBeInViewport()
        const reopened = (await image.boundingBox())!
        expect(
          Math.max(Math.abs(reopened.x - landing!.x), Math.abs(reopened.y - landing!.y)),
        ).toBeLessThanOrEqual(4)
      },
      false,
      { bounded: true },
    )
  }
})

test('a picture dragged while scrolling is anchored to the destination page', async () => {
  const opening = (text: string, pageBreak = false) =>
    '<w:p>' +
    (pageBreak ? '<w:pPr><w:pageBreakBefore/></w:pPr>' : '') +
    '<w:r><w:t>' +
    text +
    '</w:t></w:r></w:p>'
  const bytes = Buffer.from(
    await buildDocx({
      withImage: true,
      bodyXml:
        opening('Fictional Juniper opening') +
        IMAGE_PARAGRAPH_XML.replaceAll('914400', '609600') +
        opening('Fictional Alder opening', true) +
        opening('Fictional Alder notes') +
        opening('Fictional Birch opening', true),
      sectPrXml:
        '<w:sectPr><w:pgSz w:w="10320" w:h="11700"/>' +
        '<w:pgMar w:top="480" w:right="720" w:bottom="480" w:left="720" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr>',
    }),
  )
  await withHostedDocument(
    bytes,
    async (page) => {
      const mcp = await connectHostedMcp(page)
      try {
        const scroller = page.locator('.editor-scroll')
        const image = scroller.locator('img.doc-inline-img, img.doc-protected-img')
        const viewport = page.locator('[data-model-viewport]')
        await expect(viewport).toHaveAttribute('aria-busy', 'false')
        await expect
          .poll(async () => (await mcp.query('images')).items[0]?.imageLayout?.pageRect?.pageNumber)
          .toBe(1)
        await image.scrollIntoViewIfNeeded()
        const box = (await image.boundingBox())!
        const x = box.x + box.width / 2
        const y = box.y + box.height / 2
        await page.mouse.move(x, y)
        await page.mouse.down()
        await page.mouse.move(x + 20, y, { steps: 4 })
        const opening = scroller.getByText('Fictional Alder opening', { exact: true })
        const heading = (await opening.boundingBox())!
        const wheel = Math.round(heading.y - box.y + 100)
        const before = await scroller.evaluate((el) => el.scrollTop)
        await page.mouse.wheel(0, wheel)
        await expect
          .poll(() => scroller.evaluate((el) => el.scrollTop))
          .toBeGreaterThan(before + wheel - 5)
        await expect(opening).toBeInViewport()
        await expect(viewport).toHaveCount(1)
        await page.mouse.up()
        await expect
          .poll(async () => (await mcp.query('images')).items[0]?.imageLayout?.pageRect?.pageNumber)
          .toBe(2)
        await expect(image).toHaveCount(1)
        await expect
          .poll(async () => Math.abs((await image.boundingBox())!.y - box.y))
          .toBeLessThanOrEqual(4)
        await expect(viewport).toHaveCount(1)
      } finally {
        await mcp.close()
      }
    },
    false,
    { bounded: true },
  )
})

for (const object of [
  { name: 'chart', xml: CHART_PARAGRAPH_XML, selector: '.doc-protected-chart' },
  {
    name: 'text box',
    xml:
      '<w:p><w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" id="SurveyNote" style="width:170pt;height:50pt">' +
      '<v:textbox inset="0,0,0,0"><w:txbxContent><w:p><w:r><w:t>Imaginary survey note</w:t></w:r></w:p></w:txbxContent></v:textbox>' +
      '</v:shape></w:pict></w:r></w:p>',
    selector: '.doc-protected-textboxes',
  },
  { name: 'equation', xml: MATH_PARAGRAPH_XML, selector: '.doc-protected-formula' },
]) {
  test(
    'pressing the ' + object.name + ' on another page selects that object immediately',
    async () => {
      const opening = '<w:p><w:r><w:t>The fictional survey begins on this page.</w:t></w:r></w:p>'
      const nextPage = '<w:p><w:pPr><w:pageBreakBefore/></w:pPr>'
      const bytes = Buffer.from(
        await buildDocx({
          bodyXml:
            opening +
            object.xml.replace('<w:p>', nextPage) +
            object.xml +
            nextPage +
            '<w:r><w:t>End of the fictional survey.</w:t></w:r></w:p>',
          ...(object.name === 'chart'
            ? {
                extraRels: CHART_RELS,
                extraParts: [
                  {
                    path: 'word/charts/chart1.xml',
                    xml: CHART_PART_XML,
                    contentType:
                      'application/vnd.openxmlformats-officedocument.drawingml.chart+xml',
                  },
                ],
              }
            : {}),
        }),
      )
      await withHostedDocument(
        bytes,
        async (page) => {
          const scroller = page.locator('.editor-scroll')
          await expect(page.locator('[data-model-viewport]')).toHaveAttribute('aria-busy', 'false')
          await scroller.evaluate((element) => {
            element.scrollTop = 1140
          })
          const objects = scroller.locator(object.selector)
          await expect(objects).toHaveCount(2)
          const target = objects.nth(1)
          await target.scrollIntoViewIfNeeded()
          const box = (await target.boundingBox())!
          const top = await scroller.evaluate((element) => element.scrollTop)
          await page.mouse.move(
            box.x + Math.min(25, box.width / 2),
            box.y + Math.min(15, box.height / 2),
          )
          await page.mouse.down()
          await expect(target).toHaveClass(/ProseMirror-selectednode/)
          await expect(objects.first()).not.toHaveClass(/ProseMirror-selectednode/)
          await page.mouse.up()
          expect(await scroller.evaluate((element) => element.scrollTop)).toBe(top)
        },
        false,
        { bounded: true },
      )
    },
  )
}

test('a nested table edit on a later page saves to that cell', async () => {
  const paragraph = (text: string) => '<w:p><w:r><w:t>' + text + '</w:t></w:r></w:p>'
  const table = (body: string) =>
    '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid><w:tr>' +
    '<w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr>' +
    body +
    '</w:tc></w:tr></w:tbl>'
  const bytes = Buffer.from(
    await buildDocx({
      bodyXml:
        paragraph('Fictional first sheet') +
        '<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>Fictional later sheet</w:t></w:r></w:p>' +
        table(table(paragraph('Original sample cell')) + '<w:p/>') +
        paragraph('Unrelated outside text'),
    }),
  )
  let saved: Buffer | undefined
  await withHostedDocument(
    bytes,
    async (page) => {
      const scroller = page.locator('.editor-scroll')
      await expect(page.locator('[data-model-viewport]')).toHaveAttribute('aria-busy', 'false')
      await scroller.evaluate((element) => {
        element.scrollTop = 1140
      })
      const cell = scroller.locator('.doc-nested-table td[contenteditable=true]')
      await expect(cell).toHaveText('Original sample cell')
      await cell.scrollIntoViewIfNeeded()
      await cell.click()
      await expect(cell).toBeFocused()
      await cell.evaluate((el) => {
        const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT)
        const text = walker.nextNode()
        if (!text) throw new Error('Sample cell has no text')
        document.getSelection()!.collapse(text, text.textContent!.length)
      })
      await page.keyboard.insertText(' updated')
      await expect(cell).toHaveText('Original sample cell updated')
      await scroller.getByText('Unrelated outside text').click()
      const data = await page.evaluate(async () => {
        const { editor, fixture } = window as unknown as FixtureWindow
        return (await editor.documents.save()) ? fixture.saved : []
      })
      expect(data.length).toBeGreaterThan(0)
      saved = Buffer.from(data)
      const xml = await (await JSZip.loadAsync(saved)).file('word/document.xml')!.async('string')
      expect(xml).toContain('Original sample cell updated')
      expect(xml).toContain('Fictional first sheet')
      expect(xml).toContain('Unrelated outside text')
    },
    false,
    { bounded: true },
  )
  await withHostedDocument(
    saved!,
    async (page) => {
      const scroller = page.locator('.editor-scroll')
      await expect(page.locator('[data-model-viewport]')).toHaveAttribute('aria-busy', 'false')
      await scroller.evaluate((element) => {
        element.scrollTop = 1140
      })
      await expect(scroller.locator('.doc-nested-table')).toContainText(
        'Original sample cell updated',
      )
    },
    false,
    { bounded: true },
  )
})

test('re-editing a later-page equation updates the original equation', async () => {
  const bytes = Buffer.from(
    await buildDocx({
      bodyXml:
        '<w:p><w:r><w:t>Fictional first sheet</w:t></w:r></w:p>' +
        '<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>Fictional equation sheet</w:t></w:r></w:p>',
    }),
  )
  await withHostedDocument(
    bytes,
    async (page) => {
      const scroller = page.locator('.editor-scroll')
      await expect(page.locator('[data-model-viewport]')).toHaveAttribute('aria-busy', 'false')
      await scroller.evaluate((element) => {
        element.scrollTop = 1140
      })
      await scroller.getByText('Fictional equation sheet', { exact: true }).click()
      await page.getByRole('button', { name: 'Insert', exact: true }).click()
      await page.getByRole('button', { name: 'Equation', exact: true }).click()
      await page.getByRole('button', { name: 'Insert New Equation', exact: false }).click()
      const modal = page.locator('.equation-modal')
      await modal.getByRole('textbox', { name: 'LaTeX' }).fill('x + 1')
      await modal.getByRole('checkbox').check()
      await modal.getByRole('button', { name: 'Insert', exact: true }).click()
      const equation = scroller.locator('.doc-inline-math')
      await expect(equation).toContainText('x')
      await equation.dblclick()
      await modal.getByRole('textbox', { name: 'LaTeX' }).fill('z + 7')
      await modal.getByRole('button', { name: 'Update', exact: true }).click()
      await expect(equation).toContainText('z')
      await expect(equation).toContainText('7')
    },
    false,
    { bounded: true },
  )
})

const gestureFixtures = [
  { kind: 'block move', run: false, resize: false },
  { kind: 'block resize', run: false, resize: true },
  { kind: 'inline block resize', run: false, resize: true, inline: true, bounded: true },
  { kind: 'floating run move', run: true, resize: false },
  { kind: 'floating run resize', run: true, resize: true },
  { kind: 'inline run resize', run: true, resize: true, inline: true },
  { kind: 'inline run resize', run: true, resize: true, inline: true, bounded: true },
] as const

test('resizing a picture keeps its section margin from the first frame after release', async () => {
  const section = (left: number) =>
    '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>' +
    `<w:pgMar w:top="1080" w:right="1080" w:bottom="1080" w:left="${left}"/></w:sectPr>`
  const bytes = await buildDocx({
    withImage: true,
    bodyXml:
      `<w:p><w:pPr>${section(0)}</w:pPr><w:r><w:t>Aster Observatory</w:t></w:r></w:p>` +
      IMAGE_PARAGRAPH_XML,
    sectPrXml: section(2700),
  })
  await withHostedDocument(Buffer.from(bytes), async (page) => {
    const picture = page.locator('.editor-scroll .doc-inline-pic')
    await picture.click()
    const grip = page.locator('.editor-scroll .img-resize-handle-se')
    await expect(grip).toBeVisible()
    await grip.scrollIntoViewIfNeeded()
    const handle = (await grip.boundingBox())!
    const before = (await picture.boundingBox())!
    await page.mouse.move(handle.x + handle.width / 2, handle.y + handle.height / 2)
    await page.mouse.down()
    await page.mouse.move(handle.x + handle.width / 2 + 32, handle.y + handle.height / 2 + 32)
    await expect(page.locator('.doc-drag-guide[data-kind="outline"]')).toBeVisible()
    await picture.evaluate((el) => {
      el.ownerDocument.defaultView!.addEventListener(
        'mouseup',
        () => {
          requestAnimationFrame(() => {
            const bounds = document
              .querySelector('.editor-scroll .doc-inline-pic')!
              .getBoundingClientRect()
            document.documentElement.dataset.resizeFirstFrame = JSON.stringify([
              bounds.left,
              bounds.width,
            ])
          })
        },
        { once: true, capture: true },
      )
    })
    await page.mouse.up()
    const capture = page.locator('html')
    await expect(capture).toHaveAttribute('data-resize-first-frame', /\[/)
    const [left, width] = JSON.parse((await capture.getAttribute('data-resize-first-frame'))!)
    expect(Math.abs(left - before.x)).toBeLessThanOrEqual(1)
    expect(width - before.width).toBeGreaterThan(20)
  })
})

for (const gesture of gestureFixtures) {
  const { kind, run, resize } = gesture
  const inline = 'inline' in gesture
  const bounded = 'bounded' in gesture
  const surface = bounded ? ' in the bounded editor' : ''
  test(`drag matrix: picture ${kind} previews, cancels, commits and reopens${surface}`, async () => {
    const note = '<w:r><w:t>Fictional layout notes for the Morrow observatory</w:t></w:r>'
    const anchored = squareRightPicture(0, 300, 30, 96)
    const picture = inline ? IMAGE_PARAGRAPH_XML : anchored
    const bodyXml =
      (run ? picture.replace('<w:p>', '<w:p>' + note) : picture + '<w:p>' + note + '</w:p>') +
      Array.from(
        { length: 24 },
        (_, i) => '<w:p><w:r><w:t>Observatory log ' + i + '</w:t></w:r></w:p>',
      ).join('')
    const bytes = Buffer.from(await buildDocx({ withImage: true, bodyXml }))
    const selector =
      inline && !run
        ? '.doc-inline-pic'
        : run
          ? 'img.doc-inline-img'
          : resize
            ? '.doc-img-wrap'
            : 'img.doc-protected-img'
    let savedBytes: number[] = []
    let committed: number[] = []
    const drag = async (page: Page) => {
      if (bounded)
        await expect(page.locator('[data-model-viewport]').locator(selector)).toBeVisible()
      const visual = page.locator('.editor-scroll').locator(selector).first()
      await expect(visual).toBeVisible()
      const box = (await visual.boundingBox())!
      const bounds = async () => {
        const { x, y, width, height } = (await visual.boundingBox())!
        return [x, y, width, height].map(Math.round)
      }
      if (resize) await visual.click()
      const grip =
        run && !inline
          ? page.locator('.doc-run-pic-frame .img-resize-handle-se')
          : inline
            ? page.locator('.doc-inline-pic .img-resize-handle-se')
            : page.locator('.doc-img-wrap .img-resize-handle-se')
      if (resize) await expect(grip.first()).toBeVisible()
      const handle = resize ? (await grip.first().boundingBox())! : box
      const x = handle.x + handle.width / 2
      const y = handle.y + handle.height / 2
      const start = await bounds()
      const begin = async () => {
        await page.mouse.move(x, y)
        await page.mouse.down()
        await page.evaluate(() => new Promise(requestAnimationFrame))
      }
      const ask = page.locator('.ai-ask-trigger')
      const expectAskOutsidePicture = async () => {
        await expect
          .poll(async () => {
            const action = await ask.boundingBox()
            const image = await visual.boundingBox()
            return !!(
              action &&
              image &&
              (action.y >= image.y + image.height || action.y + action.height <= image.y)
            )
          })
          .toBe(true)
      }
      await begin()
      await measureDragMotion(page, x, y, 48, 48)
      const guide = page.locator('.doc-drag-guide')
      if (resize) {
        await expect(guide).toBeVisible({ timeout: 2000 })
        expect(await bounds()).toEqual(start)
      } else {
        const enlargedOrMoved = (await bounds())[resize ? 2 : 0] - start[resize ? 2 : 0]
        expect(enlargedOrMoved).toBeGreaterThan(25)
      }
      await page.keyboard.press('Escape')
      await page.mouse.up()
      await expect(guide).toHaveCount(0)
      await expect.poll(bounds, { timeout: 1000 }).toEqual(start)

      if (run && !resize) await expectAskOutsidePicture()
      await begin()
      await page.mouse.move(x + 48, y + 48, { steps: 8 })
      await page.mouse.up()
      const index = resize ? 2 : 0
      await expect.poll(async () => (await bounds())[index] - start[index]).toBeGreaterThan(25)
      committed = await bounds()
      savedBytes = await page.evaluate(async () => {
        const { editor, fixture } = window as unknown as FixtureWindow
        if (!(await editor.documents.save())) throw new Error('Unable to save dragged picture')
        return fixture.saved
      })
      if (run && !resize) {
        await expectAskOutsidePicture()
        await ask.click()
        await expect(page.locator('.ai-ask-pop')).toBeVisible()
      }
    }
    await withHostedDocument(bytes, drag, false, { bounded })
    const checkReopened = async (page: Page) => {
      const visual = page.locator('.editor-scroll').locator(selector).first()
      await expect(visual).toBeVisible()
      await expect
        .poll(async () => {
          const { x, y, width, height } = (await visual.boundingBox())!
          const actual = resize ? [width, height] : [x, y]
          const expected = resize ? committed.slice(2) : committed.slice(0, 2)
          return Math.max(...actual.map((value, i) => Math.abs(value - expected[i])))
        })
        .toBeLessThanOrEqual(2)
    }
    await withHostedDocument(Buffer.from(savedBytes), checkReopened, false, { bounded })
  })
}

test('a page retains grouped drawings with authored text in the bounded editor', async () => {
  const data = Buffer.from(
    await buildDocx({
      bodyXml:
        '<w:p><w:r><w:t>North wind survey</w:t></w:r></w:p>' +
        GROUPED_DRAWING +
        '<w:p><w:r><w:t>South wind survey</w:t></w:r></w:p>',
    }),
  )
  await withHostedDocument(
    data,
    async (page) => {
      const surface = page.locator('[data-model-viewport]')
      await expect(surface).toHaveAttribute('aria-busy', 'false')
      await expect(surface.getByText('North wind survey')).toBeVisible()
      await expect(surface.getByText('South wind survey')).toBeVisible()
      const drawings = surface.locator('.doc-textbox')
      await expect(drawings.first()).toBeVisible()
    },
    false,
    { bounded: true },
  )
})

for (const restart of ['continuous', 'newPage'] as const) {
  test(`the bounded editor numbers authored lines across paper (${restart})`, async () => {
    const paragraph = (text: string, properties = '') =>
      `<w:p>${properties}<w:r><w:t>${text}</w:t></w:r></w:p>`
    const bytes = await buildDocx({
      bodyXml:
        paragraph('First counted line') +
        paragraph('Unnumbered line', '<w:pPr><w:suppressLineNumbers/></w:pPr>') +
        paragraph('Second counted line') +
        paragraph('Third counted line', '<w:pPr><w:pageBreakBefore/></w:pPr>') +
        paragraph('Fourth counted line'),
      sectPrXml:
        '<w:sectPr><w:pgSz w:w="9000" w:h="5700"/>' +
        '<w:pgMar w:top="720" w:bottom="720" w:left="960" w:right="960"/>' +
        `<w:lnNumType w:countBy="1" w:start="0" w:distance="300" w:restart="${restart}"/></w:sectPr>`,
    })
    await withHostedDocument(
      Buffer.from(bytes),
      async (page) => {
        const surface = page.locator('[data-model-viewport]')
        await expect(surface.locator('.pv-line-number')).toHaveText(
          restart === 'continuous' ? ['1', '2', '3', '4'] : ['1', '2', '1', '2'],
        )
      },
      false,
      { bounded: true },
    )
  })
}

for (const { kind, grouped, bounded } of [false, true].flatMap((grouped) =>
  (['move', 'resize', 'rotate'] as const).flatMap((kind) =>
    (grouped ? [false, true] : [false]).map((bounded) => ({ kind, grouped, bounded })),
  ),
)) {
  const surface = bounded ? ' from the bounded editor' : ''
  test(`drag matrix: ${grouped ? 'grouped ' : ''}shape ${kind} cancels, commits and reopens${surface}`, async () => {
    const shape = grouped
      ? GROUPED_DRAWING
      : buildShapeParagraphXml({ prst: 'roundRect', withTextbox: true, id: 42 }).replace(
          '<wp:positionH relativeFrom="column"><wp:align>center</wp:align></wp:positionH>',
          '<wp:positionH relativeFrom="column"><wp:posOffset>500000</wp:posOffset></wp:positionH>',
        )
    const bodyXml = shape + '<w:p><w:r><w:t>Model of a fictional weather shelter.</w:t></w:r></w:p>'
    const bytes = Buffer.from(await buildDocx({ bodyXml }))
    let saved: Buffer | undefined
    let after: number[] = []
    let afterAngle = ''
    const drag = async (page: Page) => {
      const visual = page.locator('.editor-scroll .doc-textbox').first()
      await visual.click({ position: { x: 20, y: 20 } })
      await expect(
        visual.locator('xpath=ancestor::*[contains(@class, "doc-protected-textboxes")]'),
      ).toHaveClass(/ProseMirror-selectednode/)
      const turns = page.locator('.editor-scroll .box-rotator').first()
      const locator = kind === 'move' ? visual : page.locator(`.box-${kind}-handle`).first()
      await expect(locator).toBeVisible()
      if (kind !== 'move')
        await expect(locator).toHaveCSS('pointer-events', 'auto', { timeout: 2000 })
      const bounds = async () => {
        const box = (await visual.boundingBox())!
        return [box.x, box.y, box.width, box.height].map(Math.round)
      }
      const start = await bounds()
      const angle = () => turns.evaluate((el) => (el as HTMLElement).style.transform)
      const originalAngle = await angle()
      const grip = (await locator.boundingBox())!
      const x = grip.x + (kind === 'move' ? 20 : grip.width / 2)
      const y = grip.y + (kind === 'move' ? 20 : grip.height / 2)
      const dx = kind === 'rotate' ? 120 : 48
      const begin = async () => {
        if (grouped && kind !== 'move') await visual.hover()
        await page.mouse.move(x, y)
        await page.mouse.down()
        await page.evaluate(() => new Promise(requestAnimationFrame))
      }
      await begin()
      await measureDragMotion(page, x, y, dx, 48)
      if (kind === 'rotate') expect(await angle()).not.toEqual(originalAngle)
      else if (kind === 'resize') {
        await expect(page.locator('.doc-drag-guide')).toBeVisible({ timeout: 2000 })
        expect(await bounds()).toEqual(start)
      } else expect(await bounds()).not.toEqual(start)
      await page.keyboard.press('Escape')
      await page.mouse.up()
      await expect.poll(bounds, { timeout: 1000 }).toEqual(start)
      expect(await angle()).toEqual(originalAngle)
      await expect(page.locator('.doc-drag-guide')).toHaveCount(0)
      await begin()
      await page.mouse.move(x + dx, y + 48, { steps: 8 })
      await page.mouse.up()
      if (kind === 'rotate') await expect.poll(angle).not.toEqual(originalAngle)
      else await expect.poll(bounds).not.toEqual(start)
      after = await bounds()
      afterAngle = await angle()
      if (kind === 'move') {
        expect(Math.abs(after[0] - start[0] - dx)).toBeLessThanOrEqual(2)
        expect(Math.abs(after[1] - start[1] - 48)).toBeLessThanOrEqual(2)
      }
      saved = Buffer.from(
        await page.evaluate(async () => {
          const { editor, fixture } = window as unknown as FixtureWindow
          if (!(await editor.documents.save())) throw new Error('Unable to save dragged shape')
          return fixture.saved
        }),
      )
    }
    await withHostedDocument(bytes, drag, false, { bounded })
    const checkReopened = async (page: Page) => {
      const visual = page.locator('.editor-scroll .doc-textbox').first()
      const turn = page.locator('.editor-scroll .box-rotator').first()
      await expect(visual).toBeVisible()
      await expect.poll(() => turn.evaluate((el) => el.style.transform)).toEqual(afterAngle)
      await expect
        .poll(async () => {
          const box = (await visual.boundingBox())!
          return Math.max(
            ...[box.x, box.y, box.width, box.height].map((value, i) => Math.abs(value - after[i])),
          )
        })
        .toBeLessThanOrEqual(2)
    }
    await withHostedDocument(saved!, checkReopened, false, { bounded })
  })
}

const headerPictureDragCases = [
  { kind: 'move', bounded: false },
  { kind: 'resize', bounded: false },
  { kind: 'move', bounded: true },
  { kind: 'resize', bounded: true },
] as const

for (const { kind, bounded } of headerPictureDragCases) {
  const surface = bounded ? ' from the bounded editor' : ''
  test(`drag matrix: floating header picture ${kind} cancels and commits${surface}`, async () => {
    const headerXml = squareRightPicture(0, 180, 22, 48)
      .replaceAll('relativeFrom="margin"', 'relativeFrom="page"')
      .replace('<wp:wrapSquare wrapText="left"/>', '<wp:wrapNone/>')
    const zip = await JSZip.loadAsync(await buildDocx({ withImage: true, headerXml }))
    zip.file(
      'word/_rels/header1.xml.rels',
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId10" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/></Relationships>',
    )
    const bytes = await zip.generateAsync({ type: 'nodebuffer' })
    let saved: Buffer | undefined
    let after: number[] = []
    const drag = async (page: Page) => {
      if (bounded)
        await expect(page.locator('[data-model-viewport] .page-hf-float-img')).toBeVisible()
      const visual = page.locator('.page-hf-float-img').first()
      await expect(visual).toBeVisible()
      const box = (await visual.boundingBox())!
      await page.mouse.dblclick(box.x + box.width / 2, box.y + box.height / 2)
      const frame = page.locator('.hf-float-frame')
      await expect(frame).toBeVisible()
      const editingStory = page.locator('[data-model-viewport] .page-hf-editing')
      if (bounded) await expect(editingStory).toBeVisible()
      const locator = kind === 'resize' ? frame.locator('.img-resize-handle-se') : visual
      const bounds = async () => {
        const rect = (await visual.boundingBox())!
        return [rect.x, rect.y, rect.width, rect.height].map(Math.round)
      }
      const start = await bounds()
      const begin = async () => {
        const handle = (await locator.boundingBox())!
        const x = handle.x + handle.width / 2
        const y = handle.y + handle.height / 2
        await page.mouse.move(x, y)
        await page.mouse.down()
        await page.evaluate(() => new Promise(requestAnimationFrame))
        return { x, y }
      }
      const { x, y } = await begin()
      await measureDragMotion(page, x, y, 48, 48)
      if (kind === 'resize') {
        await expect(page.locator('.doc-drag-guide')).toBeVisible({ timeout: 2000 })
        expect(await bounds()).toEqual(start)
      }
      await page.keyboard.press('Escape')
      await page.mouse.up()
      await expect.poll(bounds, { timeout: 1000 }).toEqual(start)
      const commit = await begin()
      if (bounded) {
        // A paper repaint replaces the image while the active story stays mounted.
        await visual.evaluate((node) => node.replaceWith(node.cloneNode(true)))
      }
      await page.mouse.move(commit.x + 48, commit.y + 48, { steps: 8 })
      if (kind === 'resize') await expect(page.locator('.doc-drag-guide')).toBeVisible()
      await page.mouse.up()
      const i = kind === 'resize' ? 2 : 0
      await expect.poll(async () => (await bounds())[i] - start[i]).toBeGreaterThan(25)
      if (bounded) await expect(editingStory).toBeVisible()
      after = await bounds()
      saved = Buffer.from(
        await page.evaluate(async () => {
          const { editor, fixture } = window as unknown as FixtureWindow
          if (!(await editor.documents.save())) throw new Error('Unable to save edited header')
          return fixture.saved
        }),
      )
    }
    await withHostedDocument(bytes, drag, false, { bounded })
    const checkReopened = async (page: Page) => {
      const visual = page.locator('.page-hf-float-img').first()
      await expect(visual).toBeVisible()
      const box = (await visual.boundingBox())!
      for (const [i, value] of [box.x, box.y, box.width, box.height].entries()) {
        expect(Math.abs(value - after[i])).toBeLessThanOrEqual(2)
      }
    }
    await withHostedDocument(saved!, checkReopened, false, { bounded })
  })
}

test('drag matrix: floating run picture follows the pointer during scrolling and lands there', async () => {
  const picture = squareRightPicture(0, 300, 32, 96).replace(
    '<w:p>',
    '<w:p><w:r><w:t>Fictional observatory records</w:t></w:r>',
  )
  const bodyXml =
    picture +
    Array.from(
      { length: 65 },
      (_, i) => `<w:p><w:r><w:t>Morrow station observation ${i}</w:t></w:r></w:p>`,
    ).join('')
  const bytes = Buffer.from(await buildDocx({ bodyXml, withImage: true }))
  await withHostedDocument(bytes, async (page) => {
    const scroller = page.locator('.editor-scroll')
    const selector = '.editor-scroll img.doc-inline-img'
    const visual = page.locator(selector).first()
    await expect(visual).toBeVisible()
    const old = (await visual.boundingBox())!
    const x = old.x + old.width / 2
    const y = old.y + old.height / 2
    const initialScroll = await scroller.evaluate((el) => el.scrollTop)
    await page.mouse.move(x, y)
    await page.mouse.down()
    await page.mouse.move(x + 38, y + 22, { steps: 6 })
    const target = (await visual.boundingBox())!
    await page.mouse.wheel(0, 96)
    await expect
      .poll(() => scroller.evaluate((el) => el.scrollTop))
      .toBeGreaterThan(initialScroll + 70)
    const distance = async () => {
      const box = (await visual.boundingBox())!
      return Math.max(Math.abs(box.x - target.x), Math.abs(box.y - target.y))
    }
    await expect.poll(distance, { timeout: 1000 }).toBeLessThanOrEqual(2)
    const after = await trackDragFrames(page, selector)
    await page.mouse.up()
    for (const [left, top] of await after()) {
      expect(Math.abs(left - target.x)).toBeLessThanOrEqual(2)
      expect(Math.abs(top - target.y)).toBeLessThanOrEqual(2)
    }
  })
})
