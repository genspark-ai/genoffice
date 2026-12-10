import { DOCS_FORMULA_BAR_EDITOR_UNIT_ID_KEY, DOCS_NORMAL_EDITOR_UNIT_ID_KEY } from '@univerjs/core'
import { describe, expect, it } from 'vitest'
import {
  FORMULA_BAR_CANVAS_BACKGROUND,
  hookFormulaBarSurface,
  repaintRegisteredFormulaBar,
  withFormulaBarSurface,
} from '../src/renderer/formula-bar-surface'

const noRender = () => undefined

describe('withFormulaBarSurface', () => {
  it('replaces the formula bar canvas background and keeps the other canvas styles', () => {
    const config = {
      editorUnitId: DOCS_FORMULA_BAR_EDITOR_UNIT_ID_KEY,
      initialSnapshot: { id: DOCS_FORMULA_BAR_EDITOR_UNIT_ID_KEY },
      canvasStyle: { backgroundColor: '#fff', fontSize: 11 },
    }
    expect(withFormulaBarSurface(config).canvasStyle).toEqual({
      backgroundColor: FORMULA_BAR_CANVAS_BACKGROUND,
      fontSize: 11,
    })
    expect(config.canvasStyle.backgroundColor).toBe('#fff')
  })

  it('recognises the formula bar by its snapshot id alone', () => {
    const config: { initialSnapshot: { id: string }; canvasStyle?: Record<string, unknown> } = {
      initialSnapshot: { id: DOCS_FORMULA_BAR_EDITOR_UNIT_ID_KEY },
    }
    expect(withFormulaBarSurface(config).canvasStyle).toEqual({
      backgroundColor: FORMULA_BAR_CANVAS_BACKGROUND,
    })
  })

  it('returns every other editor config untouched', () => {
    const cell = {
      initialSnapshot: { id: DOCS_NORMAL_EDITOR_UNIT_ID_KEY },
      canvasStyle: { backgroundColor: '#fff' },
    }
    const panel = { initialSnapshot: { id: 'panel-formula-input' } }
    expect(withFormulaBarSurface(cell)).toBe(cell)
    expect(withFormulaBarSurface(panel)).toBe(panel)
  })
})

describe('hookFormulaBarSurface', () => {
  it('passes the transparent background to the original register and restores it on dispose', () => {
    const seen: Array<{ self: unknown; config: unknown; container: unknown }> = []
    const original = function (this: unknown, config: never, container: never) {
      seen.push({ self: this, config, container })
      return 'disposable'
    }
    const service = { register: original, getEditor: () => null }
    const hook = hookFormulaBarSurface(service, noRender)

    const register = service.register as unknown as (config: unknown, container: unknown) => unknown
    const result = register.call(
      service,
      {
        initialSnapshot: { id: DOCS_FORMULA_BAR_EDITOR_UNIT_ID_KEY },
        canvasStyle: { backgroundColor: '#fff' },
      },
      'container',
    )
    const other = { initialSnapshot: { id: 'other' }, canvasStyle: { backgroundColor: '#fff' } }
    register.call(service, other, 'container')

    expect(result).toBe('disposable')
    expect(seen[0]?.self).toBe(service)
    expect(seen[0]?.container).toBe('container')
    expect((seen[0]?.config as { canvasStyle: unknown }).canvasStyle).toEqual({
      backgroundColor: FORMULA_BAR_CANVAS_BACKGROUND,
    })
    expect(seen[1]?.config).toBe(other)

    hook.dispose()
    expect(service.register).toBe(original)
  })

  it('leaves a later hook in place on dispose', () => {
    const service = { register: () => undefined, getEditor: () => null }
    const hook = hookFormulaBarSurface(service, noRender)
    const later = () => undefined
    service.register = later
    hook.dispose()
    expect(service.register).toBe(later)
  })

  it('does nothing when the editor service has no register or getEditor', () => {
    const service = {}
    expect(() => hookFormulaBarSurface(service, noRender).dispose()).not.toThrow()
    expect(service).toEqual({})
  })
})

describe('repaintRegisteredFormulaBar', () => {
  it('repaints an editor that was registered before the hook', () => {
    const canvasStyle: Record<string, unknown> = { backgroundColor: '#fff' }
    const canvas = { style: { backgroundColor: 'rgb(255, 255, 255)' } }
    const fills: string[][] = []
    let dirty = false
    const asked: string[] = []
    const service = {
      register: () => undefined,
      getEditor: (id: string) => {
        asked.push(id)
        return { params: { canvasStyle } }
      },
    }
    const render = {
      engine: { getCanvas: () => ({ getCanvasEle: () => canvas as unknown as HTMLElement }) },
      components: {
        get: (key: string) =>
          key === '__Document_Render_Background__'
            ? { setFillColors: (...colors: string[]) => void fills.push(colors) }
            : undefined,
      },
      mainComponent: { makeDirty: (value: boolean) => void (dirty = value) },
    }

    hookFormulaBarSurface(service, (unitId) =>
      unitId === DOCS_FORMULA_BAR_EDITOR_UNIT_ID_KEY ? render : undefined,
    )

    expect(asked).toEqual([DOCS_FORMULA_BAR_EDITOR_UNIT_ID_KEY])
    expect(canvasStyle.backgroundColor).toBe(FORMULA_BAR_CANVAS_BACKGROUND)
    expect(canvas.style.backgroundColor).toBe(FORMULA_BAR_CANVAS_BACKGROUND)
    expect(fills).toEqual([Array(4).fill(FORMULA_BAR_CANVAS_BACKGROUND)])
    expect(dirty).toBe(true)
  })

  it('reports false and does not throw when the editor or its render parts are missing', () => {
    expect(repaintRegisteredFormulaBar({ getEditor: () => null }, noRender)).toBe(false)
    expect(repaintRegisteredFormulaBar({ getEditor: () => ({}) }, noRender)).toBe(false)
    const canvasStyle: Record<string, unknown> = {}
    expect(
      repaintRegisteredFormulaBar({ getEditor: () => ({ params: { canvasStyle } }) }, () => ({})),
    ).toBe(true)
    expect(canvasStyle.backgroundColor).toBe(FORMULA_BAR_CANVAS_BACKGROUND)
  })
})
