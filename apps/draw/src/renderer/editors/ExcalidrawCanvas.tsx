import { CaptureUpdateAction, Excalidraw } from '@excalidraw/excalidraw'
import type { ExcalidrawImperativeAPI } from '@excalidraw/excalidraw/types'
import '@excalidraw/excalidraw/index.css'
import { useEffect, useRef, type MutableRefObject } from 'react'
import type { ExcalidrawElement, ExcalidrawScene } from '../../shared/convert'
import { compactAppState } from '../../shared/convert'

export interface ExcalidrawHandle {
  api(): ExcalidrawImperativeAPI | null
  scene(): ExcalidrawScene
  insertElements(elements: ExcalidrawElement[]): void
}

export function ExcalidrawCanvas({
  initial,
  dark,
  language,
  onChange,
  handleRef,
}: {
  initial: ExcalidrawScene
  dark: boolean
  language: string
  onChange(scene: ExcalidrawScene): void
  handleRef: MutableRefObject<ExcalidrawHandle | null>
}) {
  const scene = useRef<ExcalidrawScene>(initial)
  const api = useRef<ExcalidrawImperativeAPI | null>(null)

  useEffect(() => {
    handleRef.current = {
      api: () => api.current,
      scene: () => scene.current,
      insertElements: (elements) => {
        const editor = api.current
        if (!editor || !elements.length) return
        const current = editor.getSceneElements() as unknown as ExcalidrawElement[]
        const merged = [...current, ...elements]
        // Keep the synchronous snapshot current so a save right after Stop
        // already contains the last streamed batch even before Excalidraw's
        // own onChange listener runs.
        scene.current = {
          elements: merged,
          appState: compactAppState(editor.getAppState() as unknown as Record<string, unknown>),
          files: editor.getFiles() as unknown as Record<string, unknown>,
        }
        editor.updateScene({
          elements: merged as never,
          appState: editor.getAppState() as never,
          // One undo step per streamed batch, so stopping keeps the generated
          // part and Ctrl+Z removes only the latest batch.
          captureUpdate: CaptureUpdateAction.IMMEDIATELY,
        })
      },
    }
    return () => {
      handleRef.current = null
    }
  }, [handleRef])

  return (
    <div className="excalidraw-host">
      <Excalidraw
        theme={dark ? 'dark' : 'light'}
        langCode={language}
        initialData={{
          elements: initial.elements as never,
          appState: {
            scrollX: 0,
            scrollY: 0,
            zoom: { value: 1 },
            viewBackgroundColor: '#ffffff',
            ...initial.appState,
          } as never,
          files: initial.files as never,
          scrollToContent: true,
        }}
        excalidrawAPI={(next) => {
          api.current = next
        }}
        onChange={(elements, appState, files) => {
          scene.current = {
            elements: elements as unknown as ExcalidrawElement[],
            appState: compactAppState(appState as unknown as Record<string, unknown>),
            files: files as unknown as Record<string, unknown>,
          }
          onChange(scene.current)
        }}
        UIOptions={{
          canvasActions: {
            loadScene: false,
            saveToActiveFile: false,
            export: { saveFileToDisk: false },
            clearCanvas: true,
            toggleTheme: false,
          },
        }}
      />
    </div>
  )
}
