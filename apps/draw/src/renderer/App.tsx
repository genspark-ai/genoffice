import { useEffect, useRef, useState } from 'react'
import {
  GensparkMark,
  aiPanelInitiallyOpen,
  rememberAiPanelOpen,
  useAiSidebarEnabled,
} from '@genoffice/ui'
import { DRAW_NAME } from '../shared/name'
import type { DrawApi, Snapshot } from '../shared/api'
import type { DrawDoc, DrawEditor } from '../shared/doc'
import { hasExcalidrawContent } from '../shared/doc'
import {
  excalidrawToDrawio,
  drawioToExcalidraw,
  parseExcalidrawFile,
  serializeExcalidrawFile,
  type ExcalidrawElement,
  type ExcalidrawScene,
} from '../shared/convert'
import { drawioPageModel, hasUserCells, normalizeDrawioDocument } from '../shared/drawio-pages'
import { drawioContentRight, mergeGeneratedModel } from '../shared/drawio-edit'
import { diagramPageCount } from '../shared/mxfile'
import { drawioLanguage } from '../shared/language'
import { DrawioFrame, type DrawioHandle } from './editors/DrawioFrame'
import type { DrawioMenuChecks } from './editors/drawio-bridge'
import { ExcalidrawCanvas, type ExcalidrawHandle } from './editors/ExcalidrawCanvas'
import { AiPanel } from './ai/AiPanel'
import type { DrawAiReply } from './ai/draw-assistant'
import {
  createDrawioStream,
  createExcalidrawStream,
  flushDrawioStream,
  flushExcalidrawStream,
  newStreamRunId,
  pushDrawioStream,
  pushExcalidrawStream,
  type DrawioStreamState,
  type ExcalidrawStreamState,
  type StreamCounts,
} from './ai/stream-insert'
import { Icon } from './icons'
import { excalidrawLanguage } from './language'
import { mermaidToExcalidraw } from './mermaid'

function isDarkTheme(): boolean {
  const theme = document.documentElement.dataset.theme
  if (theme === 'dark') return true
  if (theme === 'light') return false
  return window.matchMedia('(prefers-color-scheme: dark)').matches
}

function useDarkTheme(): boolean {
  const [dark, setDark] = useState(isDarkTheme)
  useEffect(() => {
    const update = () => setDark(isDarkTheme())
    const observer = new MutationObserver(update)
    observer.observe(document.documentElement, {
      attributes: true,
      attributeFilter: ['data-theme'],
    })
    const media = window.matchMedia('(prefers-color-scheme: dark)')
    media.addEventListener('change', update)
    return () => {
      observer.disconnect()
      media.removeEventListener('change', update)
    }
  }, [])
  return dark
}

function drawioHasContent(xml: string): boolean {
  return hasUserCells(drawioPageModel(xml, 0))
}

function otherEditor(editor: DrawEditor): DrawEditor {
  return editor === 'drawio' ? 'excalidraw' : 'drawio'
}

interface CommandItem {
  label: string
  action?: string
  onSelect?: () => void
  separator?: boolean
}

interface CommandMenu {
  id: string
  label: string
  items: CommandItem[]
}

interface ActiveStream {
  imports: Promise<void>[]
  drawio?: DrawioStreamState
  excalidraw?: ExcalidrawStreamState
  counts: StreamCounts
}

const ZERO_COUNTS: StreamCounts = { shapes: 0, edges: 0, skipped: 0 }

export function App({ initial, api }: { initial: Snapshot; api: DrawApi }) {
  const zh = initial.language.startsWith('zh')
  const t = (en: string, cn: string) => (zh ? cn : en)
  const dark = useDarkTheme()
  const [doc, setDoc] = useState(initial.doc)
  const docRef = useRef(initial.doc)
  const savedRef = useRef(initial.doc)
  const [dirty, setDirty] = useState(false)
  const [warnings, setWarnings] = useState<string[]>([])
  const [error, setError] = useState('')
  const [exportOpen, setExportOpen] = useState(false)
  const [mermaidOpen, setMermaidOpen] = useState(false)
  const [menuChecks, setMenuChecks] = useState<DrawioMenuChecks>({})
  const [mermaidText, setMermaidText] = useState('')
  const [mermaidError, setMermaidError] = useState('')
  const [mermaidBusy, setMermaidBusy] = useState(false)
  const [excalidrawKey, setExcalidrawKey] = useState(0)
  const [cmdMenu, setCmdMenu] = useState<string | null>(null)
  const [aiStreaming, setAiStreaming] = useState(false)
  const [aiOpen, setAiOpen] = useState(() => aiPanelInitiallyOpen('draw.showAi'))
  const aiSidebarEnabled = useAiSidebarEnabled(setAiOpen)
  useEffect(() => rememberAiPanelOpen('draw.showAi', aiOpen), [aiOpen])
  const drawioRef = useRef<DrawioHandle>(null)
  const excalidrawRef = useRef<ExcalidrawHandle | null>(null)
  const streamRef = useRef<ActiveStream | null>(null)
  const scenePrimed = useRef(false)
  const pushTimer = useRef<number | undefined>(undefined)
  const mode = doc.activeEditor

  const flushPush = () => {
    window.clearTimeout(pushTimer.current)
    const current = docRef.current
    if (current.activeEditor === 'excalidraw') {
      const scene = excalidrawRef.current?.scene()
      if (scene && scene.elements !== current.excalidraw.elements) {
        const next: DrawDoc = {
          ...current,
          excalidraw: {
            ...scene,
            revision: current.excalidraw.revision,
            derivedFrom: current.excalidraw.derivedFrom,
          },
        }
        docRef.current = next
        setDoc(next)
        setDirty(next !== savedRef.current)
        api.update(next)
        return
      }
    }
    api.update(current)
  }

  const schedulePush = () => {
    window.clearTimeout(pushTimer.current)
    // Read at fire time: a mode switch commits a newer document before this
    // timer runs, and the stale snapshot must never reach the main process.
    pushTimer.current = window.setTimeout(() => api.update(docRef.current), 350)
  }

  const commit = (next: DrawDoc) => {
    if (next.activeEditor === 'excalidraw' && docRef.current.activeEditor !== 'excalidraw') {
      scenePrimed.current = false
    }
    docRef.current = next
    setDoc(next)
    setDirty(next !== savedRef.current)
    flushPush()
  }

  async function save(asCopy = false) {
    flushPush()
    const latest = docRef.current
    const ok = await api.save(asCopy)
    if (ok) {
      savedRef.current = latest
      setDirty(docRef.current !== latest)
    }
  }
  const saveRef = useRef(save)
  saveRef.current = save

  useEffect(() => {
    const offRequest = api.onSaveRequested((asCopy) => void saveRef.current(asCopy))
    return () => {
      offRequest()
    }
  }, [api])

  useEffect(() => {
    const onKey = (event: KeyboardEvent) => {
      if ((event.metaKey || event.ctrlKey) && event.key.toLowerCase() === 's') {
        event.preventDefault()
        void saveRef.current(event.shiftKey)
      }
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [])

  useEffect(() => {
    if (!exportOpen) return
    const close = () => setExportOpen(false)
    window.addEventListener('pointerdown', close)
    return () => window.removeEventListener('pointerdown', close)
  }, [exportOpen])

  useEffect(() => {
    if (!cmdMenu) return
    const close = () => setCmdMenu(null)
    const onKey = (event: KeyboardEvent) => {
      if (event.key === 'Escape') setCmdMenu(null)
    }
    window.addEventListener('pointerdown', close)
    window.addEventListener('keydown', onKey)
    return () => {
      window.removeEventListener('pointerdown', close)
      window.removeEventListener('keydown', onKey)
    }
  }, [cmdMenu])

  function onDrawioChange(xml: string) {
    const current = docRef.current
    if (xml === current.drawio.xml) return
    const next: DrawDoc = {
      ...current,
      drawio: { ...current.drawio, xml, revision: current.drawio.revision + 1 },
    }
    docRef.current = next
    setDoc(next)
    setDirty(true)
    schedulePush()
  }

  function onSceneChange(scene: ExcalidrawScene) {
    const current = docRef.current
    if (!scenePrimed.current) {
      // Excalidraw's mount callback carries a restored copy of the initial scene.
      scenePrimed.current = true
      docRef.current = {
        ...current,
        excalidraw: {
          ...scene,
          revision: current.excalidraw.revision,
          derivedFrom: current.excalidraw.derivedFrom,
        },
      }
      return
    }
    const changed =
      scene.elements !== current.excalidraw.elements || scene.files !== current.excalidraw.files
    const next: DrawDoc = {
      ...current,
      excalidraw: {
        ...scene,
        revision: current.excalidraw.revision + (changed ? 1 : 0),
        derivedFrom: current.excalidraw.derivedFrom,
      },
    }
    docRef.current = next
    if (changed) setDirty(true)
    schedulePush()
  }

  function stale(target: DrawEditor): boolean {
    const current = docRef.current
    if (target === 'drawio') {
      return (
        drawioHasContent(current.drawio.xml) &&
        current.drawio.derivedFrom !== null &&
        current.excalidraw.revision > current.drawio.derivedFrom
      )
    }
    return (
      hasExcalidrawContent(current.excalidraw) &&
      current.excalidraw.derivedFrom !== null &&
      current.drawio.revision > current.excalidraw.derivedFrom
    )
  }

  function switchMode(target: DrawEditor) {
    const current = docRef.current
    if (aiStreaming || current.activeEditor === target) return
    if (target === 'drawio') {
      if (!drawioHasContent(current.drawio.xml)) {
        if (!hasExcalidrawContent(current.excalidraw)) {
          commit({ ...current, activeEditor: target })
          return
        }
        convertInto(target)
        return
      }
      if (
        current.drawio.derivedFrom !== null &&
        current.excalidraw.revision > current.drawio.derivedFrom
      ) {
        convertInto(target)
        return
      }
    } else {
      if (!hasExcalidrawContent(current.excalidraw)) {
        if (!drawioHasContent(current.drawio.xml)) {
          commit({ ...current, activeEditor: target })
          return
        }
        convertInto(target)
        return
      }
      if (
        current.excalidraw.derivedFrom !== null &&
        current.drawio.revision > current.excalidraw.derivedFrom
      ) {
        convertInto(target)
        return
      }
    }
    commit({ ...current, activeEditor: target })
  }

  function convertInto(target: DrawEditor) {
    const current = docRef.current
    const next: DrawDoc = { ...current, activeEditor: target }
    const notes: string[] = []
    try {
      if (target === 'excalidraw') {
        const result = drawioToExcalidraw(current.drawio.xml, 0)
        next.excalidraw = {
          elements: result.data.elements,
          appState: current.excalidraw.appState,
          files: {},
          revision: current.excalidraw.revision + 1,
          derivedFrom: current.drawio.revision,
        }
        notes.push(...result.warnings)
        scenePrimed.current = false
        setExcalidrawKey((key) => key + 1)
      } else {
        const scene: ExcalidrawScene =
          current.activeEditor === 'excalidraw' && excalidrawRef.current
            ? excalidrawRef.current.scene()
            : {
                elements: current.excalidraw.elements as unknown as ExcalidrawElement[],
                appState: current.excalidraw.appState,
                files: current.excalidraw.files,
              }
        const result = excalidrawToDrawio(scene.elements)
        next.excalidraw = { ...current.excalidraw, ...scene }
        next.drawio = {
          xml: result.data.xml,
          revision: current.drawio.revision + 1,
          derivedFrom: current.excalidraw.revision,
        }
        notes.push(...result.warnings)
      }
      setWarnings(notes)
      commit(next)
      if (target === 'drawio') drawioRef.current?.load(next.drawio.xml)
      setError('')
    } catch (reason) {
      setError(String(reason))
    }
  }

  function beginAiStream() {
    const current = docRef.current
    const editor = current.activeEditor
    const runId = newStreamRunId()
    if (editor === 'drawio') {
      streamRef.current = {
        imports: [],
        drawio: createDrawioStream({ runId }),
        counts: { ...ZERO_COUNTS },
      }
    } else {
      streamRef.current = {
        imports: [],
        excalidraw: createExcalidrawStream({
          runId,
          existingIds: current.excalidraw.elements
            .map((element) => element.id)
            .filter((id): id is string => typeof id === 'string'),
        }),
        counts: { ...ZERO_COUNTS },
      }
    }
    setAiStreaming(true)
  }

  function pushAiStream(text: string): StreamCounts {
    const active = streamRef.current
    if (!active) return ZERO_COUNTS
    if (active.drawio) {
      const result = pushDrawioStream(active.drawio, text)
      if (result.xml) {
        const pending = drawioRef.current?.importCells(result.xml, 0, active.drawio.runId)
        if (pending)
          active.imports.push(pending.catch((reason: unknown) => setError(String(reason))))
      }
      active.counts = { ...active.drawio.counts }
    } else if (active.excalidraw) {
      const result = pushExcalidrawStream(active.excalidraw, text)
      if (result.elements.length) {
        excalidrawRef.current?.insertElements(result.elements as never)
      }
      active.counts = { ...active.excalidraw.counts }
    }
    return active.counts
  }

  async function endAiStream(): Promise<StreamCounts> {
    const active = streamRef.current
    streamRef.current = null
    if (!active) return ZERO_COUNTS
    try {
      if (active.drawio) {
        const result = flushDrawioStream(active.drawio)
        if (result.xml) await drawioRef.current?.importCells(result.xml, 0, active.drawio.runId)
        await Promise.all(active.imports)
        active.counts = { ...active.drawio.counts }
      } else if (active.excalidraw) {
        const result = flushExcalidrawStream(active.excalidraw)
        if (result.elements.length) {
          excalidrawRef.current?.insertElements(result.elements as never)
        }
        active.counts = { ...active.excalidraw.counts }
      }
    } catch (reason) {
      setError(String(reason))
    } finally {
      setAiStreaming(false)
    }
    flushPush()
    if (active.counts.skipped > 0) {
      setWarnings([
        t(
          `${active.counts.skipped} arrow(s) could not be connected and were skipped.`,
          `${active.counts.skipped} 条箭头缺少端点，已跳过。`,
        ),
      ])
    }
    return active.counts
  }

  function runDrawioAction(action: string) {
    setCmdMenu(null)
    drawioRef.current?.invokeAction(action)
  }

  function insertSwimlane(horizontal: boolean) {
    setCmdMenu(null)
    const runId = newStreamRunId()
    const lanes = [0, 1].map((index) => {
      const x = horizontal ? 40 : 40 + index * 220
      const y = horizontal ? 40 + index * 130 : 40
      const width = horizontal ? 520 : 210
      const height = horizontal ? 125 : 480
      const label = t(`Lane ${index + 1}`, `泳道 ${index + 1}`)
      return (
        `<mxCell id="ai-${runId}-lane${index + 1}" value="${label}" ` +
        `style="swimlane;horizontal=${horizontal ? 0 : 1};startSize=30;html=1;whiteSpace=wrap;" ` +
        `vertex="1" parent="1"><mxGeometry x="${x}" y="${y}" width="${width}" height="${height}" as="geometry"/></mxCell>`
      )
    })
    const xml =
      '<mxGraphModel><root><mxCell id="0"/><mxCell id="1" parent="0"/>' +
      lanes.join('') +
      '</root></mxGraphModel>'
    const offset = drawioHasContent(docRef.current.drawio.xml)
      ? drawioContentRight(docRef.current.drawio.xml, 0) + 80
      : 0
    void drawioRef.current
      ?.importCells(xml, offset)
      .catch((reason: unknown) => setError(String(reason)))
  }

  async function insertMermaid() {
    const definition = mermaidText.trim()
    if (!definition || mermaidBusy) return
    setMermaidBusy(true)
    setMermaidError('')
    try {
      const current = docRef.current
      let base: ExcalidrawScene = {
        elements: current.excalidraw.elements as unknown as ExcalidrawElement[],
        appState: current.excalidraw.appState,
        files: current.excalidraw.files,
      }
      let derivedFrom = current.excalidraw.derivedFrom
      // The active draw.io canvas is the source of truth while in draw.io mode.
      if (current.activeEditor === 'drawio' && drawioHasContent(current.drawio.xml)) {
        const converted = drawioToExcalidraw(current.drawio.xml, 0)
        base = {
          elements: converted.data.elements,
          appState: current.excalidraw.appState,
          files: {},
        }
        derivedFrom = current.drawio.revision
      }
      const right = base.elements.reduce(
        (max, element) => Math.max(max, Number(element.x) + Number(element.width)),
        0,
      )
      const originX = base.elements.length ? right + 120 : 40
      const mermaid = await mermaidToExcalidraw(definition, originX)
      const api = excalidrawRef.current?.api()
      const existing = api
        ? (api.getSceneElements() as unknown as ExcalidrawElement[])
        : base.elements
      const elements = [...existing, ...mermaid.elements]
      const files = {
        ...(api ? (api.getFiles() as Record<string, unknown>) : base.files),
        ...mermaid.files,
      }
      const next: DrawDoc = {
        ...current,
        activeEditor: 'excalidraw',
        excalidraw: {
          elements,
          appState: current.excalidraw.appState,
          files,
          revision: current.excalidraw.revision + 1,
          derivedFrom,
        },
      }
      scenePrimed.current = false
      if (api) {
        api.updateScene({ elements: elements as never })
        if (Object.keys(mermaid.files).length) api.addFiles(Object.values(mermaid.files) as never)
        api.scrollToContent(mermaid.elements as never)
      }
      commit(next)
      setMermaidOpen(false)
      setMermaidText('')
    } catch (reason) {
      setMermaidError(String(reason).slice(0, 600))
    } finally {
      setMermaidBusy(false)
    }
  }

  function insertReply(reply: DrawAiReply): boolean {
    const current = docRef.current
    try {
      if (reply.kind === 'drawio') {
        const merged = mergeGeneratedModel(current.drawio.xml, 0, reply.xml)
        const next: DrawDoc = {
          ...current,
          activeEditor: 'drawio',
          drawio: {
            ...current.drawio,
            xml: merged.xml,
            revision: current.drawio.revision + 1,
          },
        }
        setWarnings(merged.warnings)
        commit(next)
        drawioRef.current?.load(next.drawio.xml)
        return true
      }
      const elements = reply.elements
      if (!elements.length) return false
      const editor = excalidrawRef.current?.api()
      const previous =
        (editor?.getSceneElements() as unknown as ExcalidrawElement[] | undefined) ??
        (current.excalidraw.elements as unknown as ExcalidrawElement[])
      const merged = [...previous, ...elements]
      const scene: ExcalidrawScene = {
        elements: merged,
        appState: current.excalidraw.appState,
        files: current.excalidraw.files,
      }
      const next: DrawDoc = {
        ...current,
        activeEditor: 'excalidraw',
        excalidraw: {
          ...scene,
          revision: current.excalidraw.revision + 1,
          derivedFrom: current.excalidraw.derivedFrom,
        },
      }
      scenePrimed.current = false
      editor?.updateScene({
        elements: merged as never,
        appState: {
          ...editor.getAppState(),
          selectedElementIds: Object.fromEntries(elements.map((element) => [element.id, true])),
        },
      })
      editor?.scrollToContent(elements as never)
      commit(next)
      return true
    } catch (reason) {
      setError(String(reason))
      return false
    }
  }

  async function importFile() {
    setError('')
    try {
      const file = await api.importFile()
      if (!file) return
      const current = docRef.current
      if (file.format === 'drawio') {
        const normalized = normalizeDrawioDocument(file.content)
        const next: DrawDoc = {
          ...current,
          activeEditor: 'drawio',
          drawio: { xml: normalized.xml, revision: current.drawio.revision + 1, derivedFrom: null },
        }
        setWarnings([t('Imported', '已导入') + ` ${file.name}`, ...normalized.warnings])
        commit(next)
        drawioRef.current?.load(next.drawio.xml)
      } else {
        const scene = parseExcalidrawFile(file.content)
        if (!scene) throw new Error(t('Invalid Excalidraw file.', '无效的 Excalidraw 文件。'))
        const next: DrawDoc = {
          ...current,
          activeEditor: 'excalidraw',
          excalidraw: {
            elements: scene.elements,
            appState: scene.appState,
            files: scene.files,
            revision: current.excalidraw.revision + 1,
            derivedFrom: null,
          },
        }
        setWarnings([t('Imported', '已导入') + ` ${file.name}`])
        scenePrimed.current = false
        setExcalidrawKey((key) => key + 1)
        commit(next)
      }
    } catch (reason) {
      setError(String(reason))
    }
  }

  async function exportAs(format: 'drawio' | 'excalidraw') {
    setExportOpen(false)
    setError('')
    try {
      const current = docRef.current
      if (format === 'drawio') {
        const { xml } = normalizeDrawioDocument(current.drawio.xml)
        await api.exportFile('drawio', xml, current.title || DRAW_NAME)
      } else {
        const scene: ExcalidrawScene =
          current.activeEditor === 'excalidraw' && excalidrawRef.current
            ? excalidrawRef.current.scene()
            : {
                elements: current.excalidraw.elements as unknown as ExcalidrawElement[],
                appState: current.excalidraw.appState,
                files: current.excalidraw.files,
              }
        await api.exportFile(
          'excalidraw',
          serializeExcalidrawFile(scene),
          current.title || DRAW_NAME,
        )
      }
    } catch (reason) {
      setError(String(reason))
    }
  }

  const pageCount = diagramPageCount(doc.drawio.xml)
  const elementCount = doc.excalidraw.elements.filter((element) => !element.isDeleted).length
  const subtitle =
    mode === 'drawio'
      ? `${pageCount} ${t('page', '页')} · ${t('draw.io', 'draw.io')}`
      : `${elementCount} ${t('elements', '个元素')} · Excalidraw`

  const drawMenus: CommandMenu[] =
    mode === 'drawio'
      ? [
          {
            id: 'file',
            label: t('File', '文件'),
            items: [
              { label: t('Save', '保存'), onSelect: () => void save() },
              { label: t('Save as…', '另存为…'), onSelect: () => void save(true) },
              { label: t('Import…', '导入…'), onSelect: () => void importFile() },
              { separator: true, label: '' },
              {
                label: t('Export draw.io', '导出 Draw.io'),
                onSelect: () => void exportAs('drawio'),
              },
              { label: t('Export PNG', '导出 PNG'), action: 'exportPng' },
              { label: t('Export SVG', '导出 SVG'), action: 'exportSvg' },
              { label: t('Export PDF', '导出 PDF'), action: 'exportPdf' },
              { label: t('Print', '打印'), action: 'print' },
            ],
          },
          {
            id: 'edit',
            label: t('Edit', '编辑'),
            items: [
              { label: t('Undo', '撤销'), action: 'undo' },
              { label: t('Redo', '重做'), action: 'redo' },
              { separator: true, label: '' },
              { label: t('Find and replace', '查找替换'), action: 'findReplace' },
              {
                label: t('Copy style (format painter)', '复制样式（格式刷）'),
                action: 'copyStyle',
              },
              {
                label: t('Paste style (format painter)', '粘贴样式（格式刷）'),
                action: 'pasteStyle',
              },
              { separator: true, label: '' },
            ],
          },
          {
            id: 'select',
            label: t('Select', '选择'),
            items: [
              { label: t('Select all', '全选'), action: 'selectAll' },
              { label: t('Select shapes', '所有图形'), action: 'selectVertices' },
              { label: t('Select connections', '所有连线'), action: 'selectEdges' },
              { label: t('Select none', '取消选择'), action: 'selectNone' },
            ],
          },
          {
            id: 'view',
            label: t('View', '视图'),
            items: [
              { label: t('Zoom in', '放大'), action: 'zoomIn' },
              { label: t('Zoom out', '缩小'), action: 'zoomOut' },
              { label: t('Fit window', '适应窗口'), action: 'fitWindow' },
              { label: t('Fit page', '适应页面'), action: 'fitPage' },
              { label: t('Reset view', '重置视图'), action: 'resetView' },
              { separator: true, label: '' },
              { label: t('Page view', '页面视图'), action: 'pageView' },
              { label: t('Grid', '网格'), action: 'grid' },
              { label: t('Guides', '参考线'), action: 'guides' },
              { label: t('Ruler', '标尺'), action: 'ruler' },
              {
                label: t('Mathematical typesetting', '数学排版'),
                action: 'mathematicalTypesetting',
              },
              { separator: true, label: '' },
              { label: t('Layers panel', '图层面板'), action: 'layers' },
              { label: t('Format panel', '格式面板'), action: 'format' },
            ],
          },
          {
            id: 'insert',
            label: t('Insert', '插入'),
            items: [
              { label: t('Text', '文本'), action: 'insertText' },
              { label: t('Connector', '连线'), action: 'insertEdge' },
              { label: t('Image…', '图片…'), action: 'insertImage' },
              { label: t('Link…', '链接…'), action: 'genofficeLink' },
              {
                label: t('Equation…', '方程式…'),
                action: 'genofficeEquation',
              },
              { separator: true, label: '' },
              { label: t('Sticky note', '便签'), action: 'insertNote' },
              { label: t('Data properties', '数据属性'), action: 'editData' },
              { label: t('Shape annotation…', '图形批注…'), action: 'genofficeAnnotation' },
              { separator: true, label: '' },
              {
                label: t('Swimlane (horizontal)', '泳道（横向）'),
                onSelect: () => insertSwimlane(true),
              },
              {
                label: t('Swimlane (vertical)', '泳道（纵向）'),
                onSelect: () => insertSwimlane(false),
              },
              {
                label: t('Mermaid diagram…', 'Mermaid 图…'),
                action: 'mermaid',
              },
              { label: t('Shape libraries', '图形库管理'), action: 'shapes' },
            ],
          },
          {
            id: 'canvas',
            label: t('Canvas', '画布'),
            items: [
              { label: t('Canvas size and background', '画布大小与背景'), action: 'pageSetup' },
              { label: t('Page view', '页面视图'), action: 'pageView' },
              { label: t('Grid', '网格'), action: 'grid' },
              { label: t('Choose a layout', '选择自动布局'), action: 'chooseLayout' },
              { label: t('Format panel', '属性面板'), action: 'format' },
            ],
          },
          {
            id: 'arrange',
            label: t('Arrange', '排列'),
            items: [
              { label: t('Bring to front', '置于顶层'), action: 'toFront' },
              { label: t('Bring forward', '上移一层'), action: 'bringForward' },
              { label: t('Send backward', '下移一层'), action: 'sendBackward' },
              { label: t('Send to back', '置于底层'), action: 'toBack' },
              { separator: true, label: '' },
              { label: t('Group', '组合'), action: 'group' },
              { label: t('Ungroup', '取消组合'), action: 'ungroup' },
              { label: t('Lock / unlock', '锁定 / 解锁'), action: 'lockUnlock' },
              { separator: true, label: '' },
              { label: t('Align left', '左对齐'), action: 'alignCellsLeft' },
              { label: t('Align center', '水平居中'), action: 'alignCellsCenter' },
              { label: t('Align right', '右对齐'), action: 'alignCellsRight' },
              { label: t('Align top', '顶端对齐'), action: 'alignCellsTop' },
              { label: t('Align middle', '垂直居中'), action: 'alignCellsMiddle' },
              { label: t('Align bottom', '底端对齐'), action: 'alignCellsBottom' },
              { label: t('Distribute horizontally', '水平分布'), action: 'distributeHorizontal' },
              { label: t('Distribute vertically', '垂直分布'), action: 'distributeVertical' },
              { separator: true, label: '' },
              { label: t('Copy size', '复制大小'), action: 'copySize' },
              { label: t('Paste size', '粘贴大小'), action: 'pasteSize' },
            ],
          },
          {
            id: 'page',
            label: t('Page', '页面'),
            items: [
              { label: t('Insert page', '新建页面'), action: 'insertPage' },
              { label: t('Page setup', '页面设置'), action: 'pageSetup' },
              { label: t('Previous page', '上一页'), action: 'previousPage' },
              { label: t('Next page', '下一页'), action: 'nextPage' },
              { label: t('Page tabs', '页面标签'), action: 'pageTabs' },
            ],
          },
        ]
      : []

  return (
    <main className="draw-app" data-editor={mode}>
      <header className="draw-header">
        <div className="draw-brand" aria-hidden="true">
          <Icon name="draw" size={22} />
        </div>
        <div className="draw-heading">
          <input
            className="draw-title"
            value={doc.title}
            aria-label={t('Document title', '文档标题')}
            onChange={(event) => commit({ ...docRef.current, title: event.target.value })}
          />
          <div className="draw-subtitle">
            <span>{subtitle}</span>
            <span className="draw-state" data-dirty={dirty}>
              {dirty ? t('Unsaved changes', '未保存') : t('Saved', '已保存')}
            </span>
          </div>
        </div>

        <div className="draw-toolbar">
          <div className="draw-mode" role="group" aria-label={t('Editor', '编辑器')}>
            <button
              type="button"
              aria-pressed={mode === 'drawio'}
              disabled={aiStreaming}
              onClick={() => switchMode('drawio')}
            >
              <Icon name="shapes" size={15} />
              <span>draw.io</span>
              {stale('drawio') && (
                <i className="stale-dot" title={t('Out of date', '内容已过期')} />
              )}
            </button>
            <button
              type="button"
              aria-pressed={mode === 'excalidraw'}
              disabled={aiStreaming}
              onClick={() => switchMode('excalidraw')}
            >
              <Icon name="pen" size={15} />
              <span>Excalidraw</span>
              {stale('excalidraw') && (
                <i className="stale-dot" title={t('Out of date', '内容已过期')} />
              )}
            </button>
          </div>

          <button
            className="icon-btn"
            type="button"
            title={t(
              `Convert to ${otherEditor(mode) === 'drawio' ? 'draw.io' : 'Excalidraw'}`,
              `转换为 ${otherEditor(mode) === 'drawio' ? 'draw.io' : 'Excalidraw'}`,
            )}
            aria-label={t('Convert canvas', '转换画布')}
            disabled={aiStreaming}
            onClick={() => convertInto(otherEditor(mode))}
          >
            <Icon name="sync" />
          </button>

          <button
            className="icon-btn"
            type="button"
            title={t('Insert Mermaid diagram', '插入 Mermaid 图')}
            aria-label={t('Insert Mermaid diagram', '插入 Mermaid 图')}
            onClick={() => {
              if (mode === 'drawio') {
                runDrawioAction('mermaid')
                return
              }
              setMermaidError('')
              setMermaidOpen(true)
            }}
          >
            <Icon name="code" />
          </button>

          <button
            className="icon-btn"
            type="button"
            title={t('Import diagram', '导入图形')}
            aria-label={t('Import diagram', '导入图形')}
            onClick={() => void importFile()}
          >
            <Icon name="upload" />
          </button>

          <div className="draw-menu-wrap" onPointerDown={(event) => event.stopPropagation()}>
            <button
              className="icon-btn"
              type="button"
              title={t('Export', '导出')}
              aria-label={t('Export', '导出')}
              aria-haspopup="menu"
              aria-expanded={exportOpen}
              onClick={() => setExportOpen((open) => !open)}
            >
              <Icon name="download" />
            </button>
            {exportOpen && (
              <div className="draw-menu" role="menu">
                <div className="hint">{t('Export as', '导出为')}</div>
                <button type="button" role="menuitem" onClick={() => void exportAs('drawio')}>
                  <Icon name="shapes" size={16} />
                  draw.io (.drawio)
                </button>
                <button type="button" role="menuitem" onClick={() => void exportAs('excalidraw')}>
                  <Icon name="pen" size={16} />
                  Excalidraw (.excalidraw)
                </button>
                <div className="hint">{t('Document', '文档')}</div>
                <button
                  type="button"
                  role="menuitem"
                  onClick={() => {
                    setExportOpen(false)
                    void save(true)
                  }}
                >
                  <Icon name="save" size={16} />
                  {t('Save As…', '另存为…')}
                </button>
              </div>
            )}
          </div>

          <span className="toolbar-sep" />

          {aiSidebarEnabled && (
            <button
              className="icon-btn"
              type="button"
              title="Genspark AI"
              aria-label="Genspark AI"
              aria-pressed={aiOpen}
              onClick={() => setAiOpen((open) => !open)}
            >
              <GensparkMark size={20} />
            </button>
          )}

          <button
            className="icon-btn primary"
            type="button"
            title={t('Save', '保存')}
            aria-label={t('Save', '保存')}
            onClick={() => void save()}
          >
            <Icon name="save" />
          </button>
        </div>
      </header>

      {mode === 'drawio' && (
        <nav
          className="draw-commandbar"
          aria-label={t('Diagram commands', '图形命令')}
          onPointerDown={(event) => event.stopPropagation()}
        >
          {drawMenus.map((menu) => (
            <div className="draw-cmd" key={menu.id}>
              <button
                type="button"
                className="draw-cmd-btn"
                aria-haspopup="menu"
                aria-expanded={cmdMenu === menu.id}
                onClick={() => {
                  drawioRef.current?.readMenuChecks()
                  setCmdMenu((open) => (open === menu.id ? null : menu.id))
                }}
              >
                {menu.label}
                <Icon name="chevron" size={12} />
              </button>
              {cmdMenu === menu.id && (
                <div className="draw-menu draw-cmd-menu" role="menu">
                  {menu.items.map((item, index) => {
                    if (item.separator) {
                      return <div className="draw-cmd-sep" role="separator" key={`sep-${index}`} />
                    }
                    const checked = item.action ? menuChecks[item.action] : undefined
                    return (
                      <button
                        type="button"
                        role={checked === undefined ? 'menuitem' : 'menuitemcheckbox'}
                        aria-checked={checked}
                        key={item.label}
                        onClick={() => {
                          if (item.action) {
                            runDrawioAction(item.action)
                          } else {
                            setCmdMenu(null)
                            item.onSelect?.()
                          }
                        }}
                      >
                        <span className="draw-cmd-check" aria-hidden="true">
                          {checked && <Icon name="check" size={14} />}
                        </span>
                        <span>{item.label}</span>
                      </button>
                    )
                  })}
                </div>
              )}
            </div>
          ))}
        </nav>
      )}

      <div className="draw-stage">
        <div className="draw-editor">
          {mode === 'drawio' ? (
            <DrawioFrame
              key={`drawio-${dark ? 'dark' : 'light'}`}
              ref={drawioRef}
              initialXml={() => docRef.current.drawio.xml}
              dark={dark}
              language={drawioLanguage(initial.language)}
              onChange={onDrawioChange}
              onSave={() => void saveRef.current()}
              onMenuChecksChange={setMenuChecks}
              onCanvasPointerDown={() => {
                setCmdMenu(null)
                setExportOpen(false)
              }}
            />
          ) : (
            <ExcalidrawCanvas
              key={excalidrawKey}
              initial={{
                elements: docRef.current.excalidraw.elements as unknown as ExcalidrawElement[],
                appState: docRef.current.excalidraw.appState,
                files: docRef.current.excalidraw.files,
              }}
              dark={dark}
              language={excalidrawLanguage(initial.language)}
              onChange={onSceneChange}
              handleRef={excalidrawRef}
            />
          )}
        </div>

        {api.ai && (
          <AiPanel
            api={api.ai}
            language={initial.language}
            open={aiSidebarEnabled && aiOpen}
            hasModelSettings={Boolean(initial.aiModelSettings)}
            editor={mode}
            getDoc={() => docRef.current}
            onClose={() => setAiOpen(false)}
            onInsert={insertReply}
            onStreamStart={beginAiStream}
            onStreamText={pushAiStream}
            onStreamEnd={endAiStream}
          />
        )}

        {error && (
          <div className="draw-banner" data-kind="error" role="alert">
            <Icon name="warning" />
            <span>{error}</span>
            <button type="button" onClick={() => setError('')} aria-label={t('Dismiss', '关闭')}>
              <Icon name="close" size={15} />
            </button>
          </div>
        )}
        {!error && warnings.length > 0 && (
          <div className="draw-banner" role="status">
            <Icon name="warning" />
            <div>
              {warnings.length === 1 ? (
                <span>{warnings[0]}</span>
              ) : (
                <ul>
                  {warnings.map((warning) => (
                    <li key={warning}>{warning}</li>
                  ))}
                </ul>
              )}
            </div>
            <button type="button" onClick={() => setWarnings([])} aria-label={t('Dismiss', '关闭')}>
              <Icon name="close" size={15} />
            </button>
          </div>
        )}
      </div>

      {mermaidOpen && (
        <div className="modal-backdrop" role="presentation">
          <div className="modal-card mermaid-card" role="dialog" aria-modal="true">
            <h2>{t('Insert Mermaid diagram', '插入 Mermaid 图')}</h2>
            <p>
              {t(
                'Flowcharts, sequence, class, ER, state, Gantt, quadrant, and timeline diagrams become editable Excalidraw elements. Other types are inserted as an image.',
                '流程图、时序图、类图、ER 图、状态图、甘特图、象限图和时间线会转换为可编辑的 Excalidraw 元素；其他类型会作为图片插入。',
              )}
            </p>
            <textarea
              className="mermaid-input"
              value={mermaidText}
              autoFocus
              spellCheck={false}
              aria-label={t('Mermaid definition', 'Mermaid 定义')}
              placeholder={
                'flowchart LR\n  A[Start] --> B{Ready?}\n  B -->|yes| C[Done]\n  B -->|no| A'
              }
              onChange={(event) => {
                setMermaidText(event.target.value)
                setMermaidError('')
              }}
            />
            {mermaidError && (
              <div className="mermaid-error" role="alert">
                {mermaidError}
              </div>
            )}
            <div className="modal-actions">
              <button
                type="button"
                disabled={mermaidBusy}
                onClick={() => {
                  setMermaidOpen(false)
                  setMermaidError('')
                }}
              >
                {t('Cancel', '取消')}
              </button>
              <button
                className="primary"
                type="button"
                disabled={mermaidBusy || !mermaidText.trim()}
                onClick={() => void insertMermaid()}
              >
                {mermaidBusy ? t('Converting…', '转换中…') : t('Convert', '转换')}
              </button>
            </div>
          </div>
        </div>
      )}
    </main>
  )
}
