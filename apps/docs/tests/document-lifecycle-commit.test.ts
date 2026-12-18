import { createElement, useEffect, useMemo, useState } from 'react'
import { flushSync } from 'react-dom'
import { createRoot } from 'react-dom/client'
import { afterEach, expect, it, vi } from 'vitest'
import { Editor } from '@tiptap/core'
import { inlinePictureDrawingXml, parseDocx } from '@genoffice/docx-engine'
import { buildDocx, TINY_PNG_BASE64 } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { editorExtensions } from '../src/renderer/editor/extensions'
import * as media from '../src/renderer/editor/extensions'
import * as fonts from '../src/renderer/embedded-fonts'
import * as metrics from '../src/renderer/line-metrics'
import { AuthoredDocument, AuthoredEditor } from '../src/renderer/editor/authored-document'
import { captureModelOutputBody } from '../src/renderer/editor/model-viewport-session'
import { createModelMeasureWindow } from '../src/renderer/editor/model-measure-window'
import { collectRevisions } from '../src/renderer/editor/revisions'
import * as phasedContent from '../src/renderer/phased-content'
import {
  canOutputDocument,
  exportHtml,
  exportImages,
  exportPdf,
  loadFile,
  newFile,
  openPagePreview,
  printDoc,
  saveExplicit,
  type FileActionContext,
} from '../src/renderer/file-actions'
import type { DocState } from '../src/renderer/doc-state'
import { installDocsHost, type DocsEditorServices } from '../src/renderer/host/docs-host'
import * as printCapture from '../src/renderer/print-capture'
import { createDocsRuntime, type RuntimeDocument } from '../src/renderer/runtime/docs-runtime'

const cleanups: Array<() => void> = []
afterEach(() => {
  cleanups
    .splice(0)
    .reverse()
    .forEach((cleanup) => cleanup())
  vi.restoreAllMocks()
  vi.unstubAllGlobals()
})

async function fixture() {
  vi.stubGlobal('CSS', { escape: (text: string) => text })
  vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue(null)
  const bytes = await buildDocx({ bodyXml: '<w:p><w:r><w:t>Old body</w:t></w:r></w:p>' })
  const parsed = await parseDocx(bytes)
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: '<p>Old body</p>',
    editorProps: { handleScrollToSelection: () => true },
  })
  cleanups.push(() => editor.destroy())
  const pickExportImagesTarget = vi.fn<DocsEditorServices['pickExportImagesTarget']>(
    async () => null,
  )
  const takeExportPdf = vi.fn(async (_path: string) => ({ ok: false }))
  const writePdf = vi.fn(async () => ({ ok: true }))
  const printPdfBuffer = vi.fn(async () => ({ ok: true, base64: '' }))
  const saveMergedPdf = vi.fn(async () => ({ ok: true }))
  const writeHtml = vi.fn(async (_name: string, _html: string, path?: string) => ({
    ok: true,
    path,
  }))
  cleanups.push(
    installDocsHost({
      kind: 'browser',
      services: {
        pickExportImagesTarget,
        takeExportPdf,
        exportPdf: writePdf,
        printPdfBuffer,
        saveMergedPdf,
        exportHtml: writeHtml,
        getRecentFiles: async () => [],
        saveDocxTo: async (path: string) => ({ ok: true, path }),
        getSystemLocale: async () => 'en-US',
        docPasswordIntentRevision: async () => 0,
        discardDocPasswordIntents: async () => {},
      } as unknown as DocsEditorServices,
    }),
  )
  // No layout or focus scheduling is needed for this state-commit test.
  const button = document.createElement('button')
  document.body.append(button)
  button.focus()
  cleanups.push(() => button.remove())

  type Metadata = Record<string, unknown> & { doc: DocState; aiPanelKey: number }
  const initial: Metadata = {
    doc: { parsed, fileName: 'Old.docx', filePath: '/old.docx', hash: 'old' },
    aiPanelKey: 0,
    trackChanges: true,
    titlePg: true,
    titlePgDirty: true,
    evenOddHf: true,
    evenOddHfDirty: true,
    mirrorMargins: true,
    mirrorMarginsDirty: true,
    watermarkStyle: { color: 'FF0000', size: 42 },
    docLoading: true,
    comments: [{ id: 'old-comment', text: 'Old comment' }],
    pageColor: 'FF0000',
    removePersonalInfo: true,
  }
  let committed = initial
  const expected = { ...initial }
  let setMetadata!: React.Dispatch<React.SetStateAction<Metadata>>
  let current: RuntimeDocument | null = null
  function Harness() {
    const [metadata, setState] = useState(initial)
    setMetadata = setState
    committed = metadata
    const identity = useMemo(() => ({}), [metadata.aiPanelKey])
    current = {
      editor,
      identity,
      stateVersion: metadata,
      numIds: { bullet: null, ordered: null },
      track: metadata.trackChanges ? { author: 'Lifecycle test' } : undefined,
      autoAcceptUntracked: true,
    }
    useEffect(() => {
      editor.storage.trackChanges.enabled = metadata.trackChanges === true
    }, [metadata.trackChanges])
    return null
  }
  const root = createRoot(document.createElement('div'))
  flushSync(() => root.render(createElement(Harness)))
  cleanups.push(() => flushSync(() => root.unmount()))
  const base = {
    editor,
    pendingMixedExportRef: { current: false },
    dirtyRef: { current: true },
    saveInFlightRef: { current: false },
    saveIncompleteRef: { current: false },
    setLocalizedStatus: undefined,
    commitDocumentState: (operation: () => void) => flushSync(operation),
  }
  const ctx = new Proxy(base, {
    get(target, prop) {
      if (prop in target) return Reflect.get(target, prop)
      if (prop === 'setRecent') return () => {}
      if (typeof prop === 'string' && /^set[A-Z]/.test(prop)) {
        const key = prop[3].toLowerCase() + prop.slice(4)
        return (value: unknown) => {
          const next = typeof value === 'function' ? value(expected[key]) : value
          expected[key] = next
          setMetadata((previous) => ({ ...previous, [key]: next }))
        }
      }
      if (prop === 'onWriteProtectionLoaded') return () => {}
      return committed[prop as string]
    },
  }) as unknown as FileActionContext
  const runtime = createDocsRuntime({ current: () => current })
  cleanups.push(() => runtime.dispose())
  const old = runtime.connect({ id: 'old-document' })
  const oldId = old.context().documentId
  const assertCommitted = () => {
    // Check every setter at the await continuation, before React gets another turn.
    for (const [key, value] of Object.entries(expected))
      expect(committed[key] === value, `${key} must be committed before completion`).toBe(true)
    expect(committed.doc).not.toBe(initial.doc)
    expect(current!.track).toBeUndefined()
    expect(editor.storage.trackChanges.enabled).toBe(false)
    expect(() => old.context()).toThrow(/replaced/)
    expect(runtime.connect({ id: 'new-document' }).context().documentId).not.toBe(oldId)
  }
  return {
    editor,
    ctx,
    runtime,
    assertCommitted,
    metadata: () => committed,
    status: () => expected.status,
    pickExportImagesTarget,
    takeExportPdf,
    writeHtml,
    writePdf,
    printPdfBuffer,
    saveMergedPdf,
  }
}

it('exports native HTML with the current heading page without editing cached field results', async () => {
  const { ctx, editor, writeHtml } = await fixture()
  editor.commands.setContent({
    type: 'doc',
    content: [
      {
        type: 'docProtected',
        attrs: { fieldDisplay: { kind: 'tocLine', left: 'Chapter', right: '19' } },
      },
      { type: 'docHeading', attrs: { level: 1 }, content: [{ type: 'text', text: 'Chapter' }] },
    ],
  })
  const destroyed = vi.fn()
  ctx.captureOutputBody = vi.fn(async (_signal, revision = editor.state) => {
    const paper = createModelMeasureWindow(document.createElement('div'), revision, {
      nodeViews: editor.extensionManager.nodeViews,
    })
    const { view } = paper.render(0, revision.doc.childCount)
    view.dom.querySelector('.doc-toc-page')!.textContent = 'ii'
    return {
      view,
      destroy: () => {
        destroyed()
        paper.destroy()
      },
    }
  })
  const before = editor.state.doc
  for (const [dirty, expected] of [
    [false, '19'],
    [true, 'ii'],
  ] as const) {
    ctx.dirtyRef.current = dirty
    expect(await exportHtml(ctx, '/chapter.html')).toBe(true)
    const html = writeHtml.mock.lastCall![1]
    const body = new DOMParser().parseFromString(html, 'text/html').body
    expect(Array.from(body.querySelectorAll('span'), (el) => el.textContent)).toContain(expected)
    expect(editor.view.dom.querySelector('.doc-toc-page')?.textContent).toBe('19')
    expect(editor.state.doc).toBe(before)
  }
  expect(destroyed).toHaveBeenCalledTimes(1)
  const css = window.getComputedStyle
  const read = vi.spyOn(window, 'getComputedStyle').mockImplementation((element, pseudo) => {
    if (element.classList.contains('exporting-html')) throw new Error('Failed to read output style')
    return css.call(window, element, pseudo)
  })
  try {
    expect(await exportHtml(ctx, '/chapter.html')).toBe(false)
    expect(destroyed).toHaveBeenCalledTimes(2)
    expect(writeHtml).toHaveBeenCalledTimes(2)
    expect(editor.state.doc).toBe(before)
  } finally {
    read.mockRestore()
  }
})

it('commits opened body, identity and authored stores before its promise resolves', async () => {
  const { editor, ctx, runtime, assertCommitted, metadata, status } = await fixture()
  const bytes = await buildDocx({
    bodyXml: ['A', 'B', 'C', 'D']
      .map((text) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`)
      .join(''),
  })
  expect(
    await loadFile(ctx, {
      path: '/new.docx',
      name: 'New.docx',
      hash: 'new',
      dataUrl: '',
      data: bytes.slice().buffer as ArrayBuffer,
    }),
    String(status()),
  ).toBe('ok')
  expect(editor.getText()).toBe('A\n\nB\n\nC\n\nD')
  assertCommitted()
  expect(metadata().doc).toMatchObject({ fileName: 'New.docx', filePath: '/new.docx', hash: 'new' })
  expect(metadata()).toMatchObject({ comments: [], pageColor: null, trackChanges: false })
  const client = runtime.connect({ id: 'immediate-replacement' })
  client.context()
  expect(
    await client.execute({
      id: 'replace',
      name: 'replace_blocks',
      input: { startBlockIndex: 1, endBlockIndex: 2, html: '<p>Replacement</p>' },
    }),
  ).toMatchObject({ committed: true })
  expect(editor.getText()).toBe('A\n\nReplacement\n\nD')
  expect(editor.state.doc.childCount).toBe(3)
  expect(collectRevisions(editor.state.doc)).toHaveLength(0)
})

it('restores the reading position when a mixed-paper print job fails', async () => {
  const { ctx, printPdfBuffer } = await fixture()
  const app = document.createElement('div')
  app.className = 'app'
  app.innerHTML =
    '<div class="editor-scroll"></div><div class="pagination-preview">' +
    '<div class="pv-page" style="width:800px;height:1000px"></div>' +
    '<div class="pv-page" style="width:1000px;height:800px"></div></div>'
  document.body.append(app)
  cleanups.push(() => app.remove())
  const scroller = app.querySelector<HTMLElement>('.editor-scroll')!
  scroller.scrollTop = 1162
  scroller.scrollLeft = 8
  scroller.scrollTo = vi.fn((options: ScrollToOptions) => {
    expect(app.hasAttribute('data-pv-exporting')).toBe(false)
    scroller.scrollTop = options.top!
    scroller.scrollLeft = options.left!
  }) as HTMLElement['scrollTo']
  const resumed = vi.fn()
  app.addEventListener(printCapture.PRINT_CANVAS_RESUMED, resumed)
  printPdfBuffer.mockImplementationOnce(async () => {
    expect(app.hasAttribute('data-pv-exporting')).toBe(true)
    // Hiding the toolbar makes the viewport taller and clamps the reading position.
    scroller.scrollTop = 1045
    scroller.scrollLeft = 0
    return { ok: false, base64: '' }
  })
  expect(await exportPdf(ctx, undefined, 'preview')).toBe(false)
  expect(scroller.scrollTo).toHaveBeenCalledOnce()
  expect(resumed).toHaveBeenCalledOnce()
  expect([scroller.scrollTop, scroller.scrollLeft]).toEqual([1162, 8])
})

it('cancels a group waiting for resources when the document is replaced', async () => {
  const { ctx, printPdfBuffer } = await fixture()
  const preview = document.createElement('div')
  preview.className = 'pagination-preview'
  preview.innerHTML = '<div class="pv-page" style="width:800px;height:1000px"></div>'.repeat(12)
  document.body.append(preview)
  cleanups.push(() => preview.remove())
  let started!: () => void
  const preparing = new Promise<void>((resolve) => {
    started = resolve
  })
  ctx.getPreviewPageRenderer = () => (_indices, signal) =>
    new Promise<void>((_, reject) => {
      signal.addEventListener('abort', () => reject(signal.reason), { once: true })
      started()
    })
  const writing = exportPdf(ctx, undefined, 'preview')
  await preparing
  expect(printCapture.activePrintCapture()).toBeDefined()
  const replacement = newFile(ctx)
  expect(await writing).toBe(false)
  expect(await replacement).toBe(true)
  expect(printPdfBuffer).not.toHaveBeenCalled()
  expect(printCapture.activePrintCapture()).toBeUndefined()
})

it('ends group cancellation before handing the completed PDF to the host', async () => {
  const { ctx, printPdfBuffer, saveMergedPdf } = await fixture()
  const preview = document.createElement('div')
  preview.className = 'pagination-preview'
  preview.innerHTML = '<div class="pv-page" style="width:800px;height:1000px"></div>'.repeat(12)
  document.body.append(preview)
  cleanups.push(() => preview.remove())
  let signal!: AbortSignal
  ctx.getPreviewPageRenderer = () => async (_indices, groupSignal) => {
    signal = groupSignal
  }
  ctx.setPreviewExportState = vi.fn()
  printPdfBuffer.mockResolvedValue({ ok: true, base64: 'cGRm' })
  saveMergedPdf.mockImplementationOnce(async () => {
    expect(ctx.setPreviewExportState).toHaveBeenLastCalledWith('locked')
    printCapture.cancelGroupedPrint()
    expect(signal.aborted).toBe(false)
    expect(printCapture.activePrintCapture()).toBeDefined()
    return { ok: true }
  })
  expect(await exportPdf(ctx, undefined, 'preview')).toBe(true)
  expect(saveMergedPdf).toHaveBeenCalledOnce()
  expect(ctx.setPreviewExportState).toHaveBeenLastCalledWith('idle')
})

it('commits a new blank document and clears prior document metadata before completion', async () => {
  const { editor, ctx, assertCommitted, metadata, status } = await fixture()
  expect(await newFile(ctx), String(status())).toBe(true)
  expect(editor.getText()).toBe('')
  assertCommitted()
  expect(metadata().doc).toMatchObject({ filePath: null, hash: '', isBlank: true })
  expect(metadata()).toMatchObject({
    titlePg: false,
    titlePgDirty: false,
    evenOddHf: false,
    evenOddHfDirty: false,
    mirrorMargins: false,
    mirrorMarginsDirty: false,
    watermarkStyle: null,
    docLoading: false,
    comments: [],
    pageColor: null,
    trackChanges: false,
    removePersonalInfo: false,
  })
})

it('keeps the original document mounted until Chromium has finished capturing its sheets', async () => {
  const { ctx, writePdf } = await fixture()
  const preview = document.createElement('div')
  preview.className = 'pagination-preview'
  preview.innerHTML = '<div class="pv-page" style="width:600px;height:800px"></div>'
  document.body.append(preview)
  cleanups.push(() => preview.remove())
  let finish!: () => void
  writePdf.mockImplementationOnce(
    () =>
      new Promise((resolve) => {
        finish = () => resolve({ ok: true })
      }),
  )
  const writing = exportPdf(ctx)
  await vi.waitFor(() => expect(finish).toBeTypeOf('function'))
  const active = printCapture.activePrintCapture()
  expect(active).toBeDefined()
  expect(printCapture.beginPrintCapture()).toBeUndefined()
  let captured = false
  ctx.beforeDocumentReplace = () => {
    expect(captured).toBe(true)
  }
  const waiting = vi.spyOn(printCapture, 'activePrintCapture')
  const replacing = newFile(ctx)
  await vi.waitFor(() => expect(waiting).toHaveReturnedWith(active))
  expect(ctx.editor?.getText()).toBe('Old body')
  captured = true
  finish()
  expect(await writing).toBe(true)
  expect(await replacing).toBe(true)
  expect(printCapture.activePrintCapture()).toBeUndefined()
  expect(ctx.editor?.getText()).toBe('')
})

it('commits the saved baseline before the save promise resolves', async () => {
  const { ctx, metadata, status } = await fixture()
  expect(await newFile(ctx), String(status())).toBe(true)
  const before = metadata().doc
  const result = await saveExplicit(ctx, { path: '/saved.docx', overwrite: true })
  expect(result, String(status())).toMatchObject({ ok: true, committed: true, pending: false })
  expect(metadata().doc.filePath).toBe('/saved.docx')
  expect(metadata().doc.parsed).not.toBe(before.parsed)
  expect(metadata().hfVariantsDirty).toEqual([])
  expect(metadata().sectionHfEdits).toEqual({})
})

it('waits for complete default content and drops Preview and Print if the document changes', async () => {
  const { ctx } = await fixture()
  let finish!: () => void
  const held = new Promise<void>((resolve) => {
    finish = resolve
  })
  vi.spyOn(phasedContent, 'isPhasedContentPending').mockReturnValue(true)
  vi.spyOn(phasedContent, 'waitForFullContent').mockReturnValue(held)
  ctx.setShowPagePreview = vi.fn()
  ctx.setShowPrintDialog = vi.fn()
  const preview = openPagePreview(ctx)
  printDoc(ctx)
  expect(ctx.setShowPagePreview).not.toHaveBeenCalled()
  await newFile(ctx)
  finish()
  await preview
  expect(ctx.setShowPagePreview).not.toHaveBeenCalled()
  expect(ctx.setShowPrintDialog).not.toHaveBeenCalled()
})

it('edits, undoes and saves the complete prepared body while the native editor stays empty of its content', async () => {
  const { ctx, editor, metadata, status, pickExportImagesTarget, takeExportPdf, writeHtml } =
    await fixture()
  const owner = new AuthoredEditor(editorExtensions)
  cleanups.push(() => owner.destroy())
  let documentOwner!: AuthoredDocument
  const activate = vi.fn()
  const discard = vi.fn()
  ctx.prepareBody = ({ source, configure }) => {
    configure(owner)
    documentOwner = new AuthoredDocument(owner, owner.schema.nodeFromJSON(source), () => {})
    return { editor: owner, activate, discard }
  }
  const bytes = await buildDocx({
    bodyXml: ['First', 'Middle', 'Last']
      .map((text) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`)
      .join(''),
  })
  const result = await loadFile(ctx, {
    path: '/source.docx',
    name: 'Source.docx',
    hash: '',
    dataUrl: '',
    data: bytes.slice().buffer as ArrayBuffer,
    recovered: true,
  })
  expect(result, String(status())).toBe('ok')
  expect(activate).toHaveBeenCalledOnce()
  expect(discard).not.toHaveBeenCalled()
  expect(ctx.editor).toBe(owner)
  expect(ctx.dirtyRef.current).toBe(true)
  expect(canOutputDocument(ctx)).toBe(true)
  const openPreview = vi.fn()
  ctx.setShowPagePreview = openPreview
  ctx.printAutoOpenedPreviewRef = { current: false }
  printDoc(ctx)
  expect(openPreview).toHaveBeenCalledWith(true, owner.state, true)
  expect(ctx.printAutoOpenedPreviewRef.current).toBe(true)
  const preview = document.createElement('div')
  preview.className = 'pagination-preview'
  preview.innerHTML = '<div class="pv-page" style="width:800px;height:1000px">Older revision</div>'
  document.body.append(preview)
  cleanups.push(() => preview.remove())
  openPreview.mockClear()
  expect(await exportPdf(ctx, undefined, 'preview')).toBe(true)
  expect(openPreview).not.toHaveBeenCalled()
  printDoc(ctx)
  expect(openPreview).toHaveBeenCalledWith(true, owner.state, false)
  openPreview.mockClear()
  ctx.bumpPendingExportTick = vi.fn()
  const writing = exportPdf(ctx)
  await vi.waitFor(() => expect(ctx.pendingMixedExportRef.current).toBeTruthy())
  expect(openPreview).toHaveBeenCalledWith(true, owner.state, false)
  const deferred = ctx.pendingMixedExportRef.current
  if (!deferred) throw new Error('Export did not request pagination')
  expect(deferred.closePreview).toBe(false)
  ctx.pendingMixedExportRef.current = false
  deferred.resolve(await deferred.resume())
  expect(openPreview).toHaveBeenCalledTimes(1)
  expect(await writing).toBe(true)
  expect(await exportImages(ctx)).toBe(false)
  expect(pickExportImagesTarget).toHaveBeenCalledOnce()
  let layout = {}
  ctx.getOutputLayoutVersion = () => layout
  pickExportImagesTarget.mockResolvedValueOnce({ dir: '/out', pdfPath: '/tmp/pages.pdf' })
  const images = exportImages(ctx)
  layout = {}
  openPreview.mockClear()
  expect(await images).toBe(false)
  expect(takeExportPdf).toHaveBeenCalledWith('/tmp/pages.pdf')
  expect(openPreview).not.toHaveBeenCalled()
  expect(editor.getText()).toBe('Old body')
  expect(owner.getText()).toBe('First\n\nMiddle\n\nLast')
  documentOwner.dispatch(owner.state.tr.insertText(' edit', owner.state.doc.content.size - 1))
  expect(documentOwner.read().revision).toBe(1)
  expect(owner.commands.undo()).toBe(true)
  expect(owner.state.doc.lastChild?.textContent).toBe('Last')
  expect(owner.commands.redo()).toBe(true)
  expect(documentOwner.read().revision).toBe(3)
  const scroller = document.createElement('div')
  const host = document.createElement('div')
  host.className = 'page-wrap'
  host.textContent = 'Only one page is visible'
  scroller.append(host)
  document.body.append(scroller)
  cleanups.push(() => scroller.remove())
  ctx.captureOutputBody = (signal, state = owner.state) =>
    captureModelOutputBody(
      {
        editor: owner,
        host,
        scroller,
        firstPageFloats: () => {
          const image = document.createElement('img')
          image.alt = 'Header watermark'
          image.src = 'data:image/png;base64,' + TINY_PNG_BASE64
          return [image]
        },
        source: (state, target) => ({
          doc: state.doc,
          signal,
          marginTopPx: 0,
          prepare: async () => {},
          window: createModelMeasureWindow(target, state, {
            attributes: { class: 'doc-page' },
            nodeViews: owner.extensionManager.nodeViews,
            markViews: owner.extensionManager.markViews,
          }),
        }),
      },
      state,
      signal,
    )
  const writingHtml = exportHtml(ctx, '/complete.html')
  documentOwner.dispatch(owner.state.tr.insertText('Newer ', 1))
  expect(await writingHtml, String(status())).toBe(true)
  const [[name, html, path]] = writeHtml.mock.calls
  expect([name, path]).toEqual(['Source.docx', '/complete.html'])
  const rendered = new DOMParser().parseFromString(html, 'text/html')
  expect(rendered.querySelector('img')?.alt).toBe('Header watermark')
  expect(Array.from(rendered.querySelectorAll('.doc > p'), (p) => p.textContent)).toEqual([
    'First',
    'Middle',
    'Last edit',
  ])
  expect(scroller.children).toHaveLength(1)
  expect(documentOwner.read().revision).toBe(4)
  const saved = await saveExplicit(ctx, { path: '/complete.docx', overwrite: true })
  expect(saved, String(status())).toMatchObject({ ok: true, committed: true })
  expect(
    metadata()
      .doc.parsed.blocks.filter((block) => !block.hidden)
      .map((block) => block.runs?.map((run) => run.text).join('')),
  ).toEqual(['Newer First', 'Middle', 'Last edit'])
  ctx.beforeDocumentReplace = () => editor
  expect(await newFile(ctx)).toBe(true)
  expect(ctx.editor).toBe(editor)
  expect(editor.getText()).toBe('')
})

it('discards a late prepared owner when a new document supersedes the open', async () => {
  const { ctx, editor } = await fixture()
  const adopted = vi.spyOn(fonts, 'adoptEmbeddedFonts')
  const bytes = await buildDocx({ bodyXml: '<w:p><w:r><w:t>Stale</w:t></w:r></w:p>' })
  let prepared!: () => void
  let release!: () => void
  const started = new Promise<void>((resolve) => {
    prepared = resolve
  })
  const held = new Promise<void>((resolve) => {
    release = resolve
  })
  let signal!: AbortSignal
  const activate = vi.fn()
  const discard = vi.fn()
  ctx.prepareBody = async (input) => {
    signal = input.signal
    prepared()
    await held
    return { editor, activate, discard }
  }
  const previousResources = printCapture.outputResourcesSignal()
  const opening = loadFile(ctx, {
    path: '/stale.docx',
    name: 'Stale.docx',
    hash: '',
    dataUrl: '',
    data: bytes.slice().buffer as ArrayBuffer,
  })
  await started
  try {
    expect(previousResources.aborted).toBe(true)
    expect(printCapture.beginPrintCapture()).toBeUndefined()
    expect(await exportPdf(ctx)).toBe(false)
    expect(await newFile(ctx)).toBe(true)
    adopted.mockClear()
    expect(signal.aborted).toBe(true)
  } finally {
    release()
  }
  expect(await opening).toBe('superseded')
  expect(adopted).not.toHaveBeenCalled()
  expect(printCapture.outputResourcesSignal().aborted).toBe(false)
  expect(activate).not.toHaveBeenCalled()
  expect(discard).toHaveBeenCalledOnce()
  expect(editor.getText()).toBe('')
})

it.each(['password', 'failed'] as const)(
  'restores the committed media and fonts after a %s replacement',
  async (outcome) => {
    const { ctx, editor } = await fixture()
    const committed = ctx.doc!
    committed.parsed.extras.lazyMediaHashes = ['committed-media']
    committed.parsed.fontTable = [{ name: 'Committed family' }]
    committed.parsed.embeddedFonts = []
    const hashes = vi.spyOn(media, 'setLazyMediaHashes')
    const table = vi.spyOn(metrics, 'setDocFontTable')
    const faces = vi.spyOn(fonts, 'adoptEmbeddedFonts')
    ctx.promptDocxPassword = vi.fn()
    ctx.prepareBody = async () => {
      expect(hashes.mock.lastCall?.[0]).not.toEqual(['committed-media'])
      expect(table.mock.lastCall?.[0]).not.toBe(committed.parsed.fontTable)
      if (outcome === 'failed') throw new Error('Cannot prepare candidate')
      const locked = { needsPassword: true as const, path: '/locked.docx', name: 'Locked.docx' }
      expect(await loadFile(ctx, locked)).toBe('password')
      return null
    }
    const bytes = await buildDocx({ bodyXml: '<w:p/>' })
    expect(
      await loadFile(ctx, {
        path: '/candidate.docx',
        name: 'Candidate.docx',
        hash: '',
        dataUrl: '',
        data: bytes.slice().buffer as ArrayBuffer,
      }),
    ).toBe(outcome === 'failed' ? 'failed' : 'superseded')
    expect(hashes).toHaveBeenLastCalledWith(['committed-media'])
    expect(table).toHaveBeenLastCalledWith(committed.parsed.fontTable)
    expect(faces).toHaveBeenLastCalledWith(committed.parsed.embeddedFonts)
    expect(ctx.doc).toBe(committed)
    expect(editor.getText()).toBe('Old body')
    expect(printCapture.outputResourcesSignal().aborted).toBe(false)
  },
)

it('keeps the previous document available when the new owner cannot activate', async () => {
  const { ctx, editor, metadata } = await fixture()
  const previous = metadata().doc
  const candidate = new AuthoredEditor(editorExtensions)
  const discard = vi.fn(() => candidate.destroy())
  ctx.prepareBody = () => ({
    editor: candidate,
    discard,
    activate() {
      throw new Error('layout initialization failed')
    },
  })
  const bytes = await buildDocx({ bodyXml: '<w:p/>' })
  expect(
    await loadFile(ctx, {
      path: '/rejected.docx',
      name: 'Rejected.docx',
      hash: '',
      dataUrl: '',
      data: bytes.slice().buffer as ArrayBuffer,
    }),
  ).toBe('failed')
  expect(discard).toHaveBeenCalledOnce()
  expect(ctx.editor).toBe(editor)
  expect(metadata().doc).toBe(previous)
  expect(editor.getText()).toBe('Old body')
})

it('keeps immediate media references current across completed saves', async () => {
  const { ctx, runtime, metadata, status } = await fixture()
  const bytes = await buildDocx({
    withImage: true,
    bodyXml: `<w:p><w:r>${inlinePictureDrawingXml({ rId: 'rId10', docPrId: 1, widthPx: 20, heightPx: 20 })}</w:r></w:p>`,
  })
  expect(
    await loadFile(ctx, {
      path: '/image.docx',
      name: 'Image.docx',
      hash: 'image',
      dataUrl: '',
      data: bytes.slice().buffer as ArrayBuffer,
    }),
    String(status()),
  ).toBe('ok')
  const caller = runtime.connect({ id: 'immediate-saved-media' })
  caller.context()
  for (let attempt = 0; attempt < 3; attempt++) {
    const path = `/saved-image-${attempt}.docx`
    expect(await saveExplicit(ctx, { path, overwrite: true }), String(status())).toMatchObject({
      ok: true,
      committed: true,
      pending: false,
    })
    expect(metadata().doc.filePath).toBe(path)
    const context = caller.context()
    const mediaRef = /media:[a-z0-9-]+:\d+:0\.0/.exec(context.text)?.[0]
    expect(mediaRef).toBeDefined()
    expect(
      await caller.execute({
        id: `media-${attempt}`,
        name: 'read_document_media',
        input: { mediaRef },
      }),
    ).toMatchObject({
      revision: context.revision,
      committed: false,
      media: { mimeType: 'image/png', data: TINY_PNG_BASE64 },
    })
    expect(caller.context().revision).toBe(context.revision)
  }
})
