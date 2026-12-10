// Dark mode inverts the formula bar editor's white canvas to black (genoffice#2838); a clear canvas shows the bar's themed surface.
import { DOCS_FORMULA_BAR_EDITOR_UNIT_ID_KEY } from '@univerjs/core'
import { IEditorService } from '@univerjs/docs-ui'
import { IRenderManagerService } from '@univerjs/engine-render'

import type { UniverRuntime } from './univer-state'

// Univer's colour parser reads the keyword `transparent` as opaque white.
export const FORMULA_BAR_CANVAS_BACKGROUND = 'rgba(0,0,0,0)'

const DOC_BACKGROUND_KEY = '__Document_Render_Background__'

interface EditorConfigLike {
  readonly editorUnitId?: string
  readonly initialSnapshot?: { readonly id?: string }
  readonly canvasStyle?: Record<string, unknown>
}

interface EditorServiceLike {
  register?: (config: never, container: never) => unknown
  getEditor?: (id: string) => { readonly params?: EditorConfigLike } | null | undefined
}

interface RenderLike {
  readonly engine?: { getCanvas?: () => { getCanvasEle?: () => HTMLElement | null } | null }
  readonly components?: {
    get?: (key: string) => { setFillColors?: (...colors: string[]) => void } | undefined
  }
  readonly mainComponent?: { makeDirty?: (dirty: boolean) => void } | null
}

const isFormulaBarConfig = (config: EditorConfigLike | null | undefined): boolean =>
  (config?.initialSnapshot?.id ?? config?.editorUnitId) === DOCS_FORMULA_BAR_EDITOR_UNIT_ID_KEY

export function withFormulaBarSurface<T extends EditorConfigLike>(config: T): T {
  if (!isFormulaBarConfig(config)) return config
  return {
    ...config,
    canvasStyle: { ...config.canvasStyle, backgroundColor: FORMULA_BAR_CANVAS_BACKGROUND },
  }
}

/** Covers an editor that registered before the hook was installed. */
export function repaintRegisteredFormulaBar(
  editorService: EditorServiceLike,
  getRender: (unitId: string) => RenderLike | null | undefined,
): boolean {
  const canvasStyle = editorService.getEditor?.(DOCS_FORMULA_BAR_EDITOR_UNIT_ID_KEY)?.params
    ?.canvasStyle
  if (!canvasStyle) return false
  canvasStyle.backgroundColor = FORMULA_BAR_CANVAS_BACKGROUND
  const render = getRender(DOCS_FORMULA_BAR_EDITOR_UNIT_ID_KEY)
  const canvas = render?.engine?.getCanvas?.()?.getCanvasEle?.()
  if (canvas) canvas.style.backgroundColor = FORMULA_BAR_CANVAS_BACKGROUND
  const fill = FORMULA_BAR_CANVAS_BACKGROUND
  render?.components?.get?.(DOC_BACKGROUND_KEY)?.setFillColors?.(fill, fill, fill, fill)
  render?.mainComponent?.makeDirty?.(true)
  return true
}

export function hookFormulaBarSurface(
  editorService: EditorServiceLike,
  getRender: (unitId: string) => RenderLike | null | undefined,
): { dispose(): void } {
  const original = editorService.register
  if (typeof original !== 'function') return { dispose() {} }
  const hooked = function (this: unknown, config: EditorConfigLike, container: unknown) {
    return original.call(this, withFormulaBarSurface(config) as never, container as never)
  }
  editorService.register = hooked as NonNullable<EditorServiceLike['register']>
  repaintRegisteredFormulaBar(editorService, getRender)
  return {
    dispose() {
      if (editorService.register === hooked) editorService.register = original
    },
  }
}

export function installFormulaBarSurface(runtime: UniverRuntime): { dispose(): void } {
  const injector = runtime.univer.__getInjector()
  const renderManagerService = injector.get(IRenderManagerService)
  return hookFormulaBarSurface(
    injector.get(IEditorService) as unknown as EditorServiceLike,
    (unitId) => renderManagerService.getRenderById(unitId) as unknown as RenderLike,
  )
}
