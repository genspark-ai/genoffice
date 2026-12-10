import { forwardRef, useEffect, useImperativeHandle, useRef, useState } from 'react'
import { createPortal } from 'react-dom'
import { DrawioToolbar, type DrawioToolbarState } from './DrawioToolbar'
import { DRAWIO_BRIDGE_SOURCE, type DrawioMenuChecks } from './drawio-bridge'

export interface DrawioHandle {
  load(xml: string): void
  exportXml(): Promise<string>
  invokeAction(action: string): void
  readMenuChecks(): void
  importCells(xml: string, dx?: number, streamId?: string): Promise<void>
}

const LOCAL_BASE = './drawio/'
const IMPORT_TIMEOUT_MS = 15_000

interface PendingImport {
  resolve(): void
  reject(error: Error): void
  timer: number
}

export const DrawioFrame = forwardRef<
  DrawioHandle,
  {
    initialXml(): string
    dark: boolean
    language: string
    onChange(xml: string): void
    onSave(): void
    onReady?(): void
    onCanvasPointerDown?(): void
    onMenuChecksChange?(checks: DrawioMenuChecks): void
  }
>(function DrawioFrame(
  {
    initialXml,
    dark,
    language,
    onChange,
    onSave,
    onReady,
    onCanvasPointerDown,
    onMenuChecksChange,
  },
  ref,
) {
  const frame = useRef<HTMLIFrameElement>(null)
  const [toolbarMount, setToolbarMount] = useState<HTMLElement | null>(null)
  const [toolbarState, setToolbarState] = useState<DrawioToolbarState>()
  const xmlRef = useRef<string | undefined>(undefined)
  const lastLoaded = useRef<string | undefined>(undefined)
  const ready = useRef(false)
  const bridgeReady = useRef(false)
  const queuedImports = useRef<Array<() => void>>([])
  const pendingImports = useRef(new Map<string, PendingImport>())
  const importSeq = useRef(0)
  // draw.io echoes a normalized autosave right after our own "load"; ignore
  // those so opening a document is not marked dirty.
  const priming = useRef(false)
  const primeTimer = useRef<number | undefined>(undefined)
  const prime = () => {
    priming.current = true
    window.clearTimeout(primeTimer.current)
    primeTimer.current = window.setTimeout(() => {
      priming.current = false
    }, 2000)
  }
  const pendingExport = useRef<
    | {
        resolve(value: string): void
        reject(error: Error): void
        timer: number
      }
    | undefined
  >(undefined)
  const post = (message: Record<string, unknown>) => {
    frame.current?.contentWindow?.postMessage(JSON.stringify(message), '*')
  }

  const injectBridge = () => {
    const doc = frame.current?.contentDocument
    if (!doc || doc.getElementById('genoffice-bridge')) return
    const script = doc.createElement('script')
    script.id = 'genoffice-bridge'
    script.textContent = DRAWIO_BRIDGE_SOURCE
    ;(doc.head || doc.documentElement).appendChild(script)
  }

  useImperativeHandle(ref, () => ({
    load(next: string) {
      xmlRef.current = next
      if (!ready.current) return
      lastLoaded.current = next
      prime()
      post({ action: 'load', xml: next, autosave: 1 })
    },
    exportXml() {
      return new Promise<string>((resolve, reject) => {
        pendingExport.current?.reject(new Error('Export was replaced.'))
        const timer = window.setTimeout(() => {
          pendingExport.current = undefined
          reject(new Error('draw.io did not return the diagram in time.'))
        }, 15000)
        pendingExport.current = { resolve, reject, timer }
        post({ action: 'export', format: 'xml' })
      })
    },
    invokeAction(action: string) {
      post({ action: 'invokeAction', actionName: action })
    },
    readMenuChecks() {
      post({ action: 'genoffice:readMenuChecks' })
    },
    importCells(xml: string, dx = 0, streamId?: string) {
      return new Promise<void>((resolve, reject) => {
        if (!xml) {
          resolve()
          return
        }
        const requestId = `genoffice-${Date.now().toString(36)}-${importSeq.current++}`
        let queued = true
        const timeout = window.setTimeout(() => {
          if (!queued) return
          queued = false
          const index = queuedImports.current.indexOf(send)
          if (index >= 0) queuedImports.current.splice(index, 1)
          reject(new Error('draw.io did not become ready to import the generated cells.'))
        }, IMPORT_TIMEOUT_MS)
        const send = () => {
          if (!queued) return
          queued = false
          window.clearTimeout(timeout)
          const timer = window.setTimeout(() => {
            pendingImports.current.delete(requestId)
            reject(new Error('draw.io did not import the generated cells in time.'))
          }, IMPORT_TIMEOUT_MS)
          pendingImports.current.set(requestId, { resolve, reject, timer })
          post({ action: 'genoffice:import', requestId, xml, dx, streamId })
        }
        if (bridgeReady.current) send()
        else queuedImports.current.push(send)
      })
    },
  }))

  useEffect(() => {
    const onMessage = (event: MessageEvent) => {
      if (event.source !== frame.current?.contentWindow) return
      let data: Record<string, unknown> | undefined
      try {
        data = typeof event.data === 'string' ? JSON.parse(event.data) : event.data
      } catch {
        return
      }
      if (!data || typeof data.event !== 'string') return
      switch (data.event) {
        case 'configure':
          // draw.io waits for this reply before it sends "init". The theme is
          // build-injected, so only behaviour flags travel here.
          post({
            action: 'configure',
            config: { defaultFonts: ['Helvetica'], disableLinks: true },
          })
          break
        case 'init': {
          ready.current = true
          const initial = initialXml()
          xmlRef.current = initial
          lastLoaded.current = initial
          prime()
          post({ action: 'load', xml: initial, autosave: 1 })
          injectBridge()
          onReady?.()
          break
        }
        case 'autosave':
          if (typeof data.xml === 'string' && data.xml) {
            lastLoaded.current = data.xml
            if (!priming.current) onChange(data.xml)
          }
          break
        case 'load':
          window.clearTimeout(primeTimer.current)
          priming.current = false
          break
        case 'genoffice:canvasPointerDown':
          onCanvasPointerDown?.()
          break
        case 'genoffice:menuChecks':
          onMenuChecksChange?.(data.checks as DrawioMenuChecks)
          break
        case 'save':
          onSave()
          break
        case 'export': {
          const pending = pendingExport.current
          if (!pending) break
          window.clearTimeout(pending.timer)
          pendingExport.current = undefined
          const value =
            typeof data.data === 'string' ? data.data : typeof data.xml === 'string' ? data.xml : ''
          pending.resolve(value)
          break
        }
        case 'genoffice:bridgeReady':
          bridgeReady.current = true
          for (const send of queuedImports.current.splice(0)) send()
          break
        case 'genoffice:toolbarReady':
          setToolbarMount(
            frame.current?.contentDocument?.getElementById('genoffice-drawio-toolbar') ?? null,
          )
          break
        case 'genoffice:toolbarState':
          setToolbarState(data.state as DrawioToolbarState)
          break
        case 'genoffice:import': {
          const requestId = typeof data.requestId === 'string' ? data.requestId : ''
          const pending = pendingImports.current.get(requestId)
          if (!pending) break
          pendingImports.current.delete(requestId)
          window.clearTimeout(pending.timer)
          const result = data.result as { ok?: boolean; error?: string } | undefined
          if (result?.ok) {
            window.clearTimeout(primeTimer.current)
            priming.current = false
            pending.resolve()
          } else pending.reject(new Error(result?.error ?? 'draw.io rejected the generated cells.'))
          break
        }
      }
    }
    window.addEventListener('message', onMessage)
    return () => window.removeEventListener('message', onMessage)
  }, [initialXml, onCanvasPointerDown, onChange, onMenuChecksChange, onReady, onSave])

  useEffect(
    () => () => {
      window.clearTimeout(primeTimer.current)
      const pending = pendingExport.current
      if (pending) {
        window.clearTimeout(pending.timer)
        pending.reject(new Error('The editor was closed.'))
      }
      for (const queued of pendingImports.current.values()) {
        window.clearTimeout(queued.timer)
        queued.reject(new Error('The editor was closed.'))
      }
      pendingImports.current.clear()
      queuedImports.current = []
    },
    [],
  )

  const query = new URLSearchParams({
    embed: '1',
    proto: 'json',
    configure: '1',
    ui: 'simple',
    noSaveBtn: '1',
    noExitBtn: '1',
    noAutosave: '0',
    // Drafts live in draw.io's IndexedDB and would restore an unrelated
    // untitled diagram into a new GenOffice document.
    drafts: '0',
    offline: '1',
    libraries: '1',
    lang: language,
    ...(dark ? { dark: '1' } : {}),
  })
  return (
    <>
      <iframe
        ref={frame}
        className="drawio-frame"
        title="draw.io canvas"
        src={`${LOCAL_BASE}index.html?${query.toString()}`}
        allow="clipboard-read; clipboard-write"
        onLoad={injectBridge}
      />
      {toolbarMount &&
        createPortal(
          <DrawioToolbar
            language={language}
            state={toolbarState}
            action={(name) => post({ action: 'genoffice:toolbarAction', name })}
            changeStyle={(field, value) => post({ action: 'genoffice:toolbarStyle', field, value })}
            changeZoom={(value) => post({ action: 'genoffice:toolbarZoom', value })}
          />,
          toolbarMount,
        )}
    </>
  )
})
