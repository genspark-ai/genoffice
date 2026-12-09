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
import type { DocsEditorHandle } from '../apps/docs/src/renderer/embedded'
import type { DocsQueryResult } from '../apps/docs/src/shared/document-query'
import type { DocsOperationResult } from '../apps/docs/src/shared/operation-result'
import { launchSdkTestHost, sdkHostIsElectron, type SdkTestHost } from './sdk-host'
import { buildDocx, IMAGE_PARAGRAPH_XML } from '../packages/docx-engine/tests/helpers/build-docx'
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
  autoSaveIntervalMs = 60_000,
) {
  const root = resolve(__dirname, '../apps/docs/out/embedded')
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
        window.fixture={saved:[],saves:0,savePath:${JSON.stringify(savePath)}};
        const host=createExternalDocsHost('${sdkHostIsElectron ? 'electron' : 'browser'}',services);
        const initial=Uint8Array.from(atob('${original.toString('base64')}'),c=>c.charCodeAt(0));
        const doc=()=>({id:'safe-editing:fixture',name:'Safe editing.docx',
          data:Uint8Array.from(window.fixture.saved.length?window.fixture.saved:initial).buffer});
        host.documents={autoSave:{enabled:${autoSave},allowToggle:false,intervalMs:${autoSaveIntervalMs},onBlur:false},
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
    await page.goto(`http://127.0.0.1:${address.port}/`)
    await page.waitForFunction(() => (window as unknown as FixtureWindow).ready)
    await run(page)
    expect(errors).toEqual([])
  } finally {
    await browser?.close()
    await new Promise<void>((done) => server.close(() => done()))
  }
}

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
        expect(await mcp.query('images')).toEqual(initial)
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
        expect(preview.structuredContent).toMatchObject({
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
        expect(await mcp.query('images')).toEqual(initial)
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
  for (const mode of ['document', 'command', 'auto', 'runtime'] as const) {
    test(`a caller can query and edit after an acknowledged equivalent save without rereading side stores (${mode}, balance=${balanced})`, async () => {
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
          const result = await page.evaluate(async (mode) => {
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
                const span = [...document.querySelectorAll<HTMLElement>('.doc-page p span')].find(
                  (el) => el.textContent?.includes(find),
                )!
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
          }, mode)
          expect(result.edits).toHaveLength(3)
          for (const edit of result.edits) expect(edit.isError, edit.output).not.toBe(true)
          expect(result.text).toContain('完成字符间距文本')
          expect(result.saves).toBe(3)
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
        mode === 'auto',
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
      const documentPage = page.locator('.doc-page[contenteditable="true"]')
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
      const firstSheet = page.locator('.page-sheet').first()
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
    3_000,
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
