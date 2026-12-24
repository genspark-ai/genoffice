import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest'
import { act, createElement, type ComponentProps } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import type { ShapeRenderNode } from '@genoffice/pptx-render'

// react-konva's node entry requires the native 'canvas' package. Its core does not, so the
// real Konva draws the slide here, into a 2D context that only writes down what is stroked.
vi.mock('react-konva', async () => {
  await import('konva/lib/_FullInternals.js')
  return import('react-konva/lib/ReactKonvaCore.js')
})

import { stages } from 'konva/lib/Stage.js'
import { SlideCanvas } from '../src/renderer/SlideCanvas'
import { TextEditOverlay } from '../src/renderer/TextEditOverlay'
import { ZOOM_PREVIEW_EVENT } from '../src/renderer/zoom-preview'

const WHITE = '#ffffff'
const DARK = '#232425'
const NAVY = '#1f3864' // gets a white frame, also on a white slide
const PALE = '#fff2cc' // gets a dark one

let strokes: { color: string; width: number; at: number[]; path: number[][] }[] = []
let root: Root

function mount(element: React.ReactElement): HTMLElement {
  const container = document.body.appendChild(document.createElement('div'))
  root = createRoot(container)
  act(() => root.render(element))
  return container
}

beforeAll(() => {
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true)
  vi.stubGlobal('matchMedia', () => ({ addEventListener() {}, removeEventListener() {} }))
  vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockImplementation(() => {
    let at: number[] = []
    let path: number[][] = []
    const point = (...args: number[]) => path.push(args)
    const ctx: Record<string, unknown> = {
      measureText: () => ({ width: 10 }),
      transform: (...matrix: number[]) => (at = matrix),
      beginPath: () => (path = []),
      rect: point,
      moveTo: point,
      lineTo: point,
      stroke: () => {
        // on the canvas that tells what is under the pointer, every shape has a random color
        const color = [WHITE, DARK].find((c) => c === ctx.strokeStyle) ?? 'click area'
        strokes.push({ color, width: Number(ctx.lineWidth), at, path })
      },
    }
    return new Proxy(ctx, { get: (t, key: string) => t[key] ?? (() => {}) }) as never
  })
})

afterEach(() => act(() => root.unmount()))

const node = (color: string, x = 100) =>
  ({
    type: 'shape',
    id: `${x}`,
    sourceId: `${x}`,
    geometry: 'rect',
    box: { x, y: 100, w: 200, h: 100, rotationDeg: 0 },
    fill: { kind: 'solid', color },
  }) as unknown as ShapeRenderNode

/** What one repaint of a white slide strokes, with all these nodes selected */
function selected(...nodes: ShapeRenderNode[]) {
  const slide = { widthPx: 960, heightPx: 540, scale: 1, background: node(WHITE).fill, nodes }
  const props = { slide, selectedIds: nodes.map((n) => n.sourceId), images: new Map(), zoom: 1 }
  mount(createElement(SlideCanvas, props as unknown as ComponentProps<typeof SlideCanvas>))
  strokes = []
  stages.at(-1)!.draw()
  return [...strokes]
}

describe('a white selection frame has a dark edge', () => {
  it('and nothing else differs from a dark frame, nor do the handles', () => {
    const dark = selected(node(PALE))
    act(() => root.unmount())
    const i = dark.findIndex((s) => s.color === DARK)
    const frame = dark[i]!
    expect(dark.filter((s) => s.color === DARK)).toHaveLength(1 + 8)
    const l = frame.width
    // around the outside, and on one side of the line to the rotate handle
    const path = [
      [-l, -l, 200 + 2 * l, 100 + 2 * l],
      [100 + l, -l],
      [100 + l, -50],
    ]
    const white = [
      { ...frame, path },
      { ...frame, color: WHITE },
    ]
    expect(selected(node(NAVY))).toEqual([...dark.slice(0, i), ...white, ...dark.slice(i + 1)])
  })

  it('around each of several objects too', () => {
    const lines = selected(node(NAVY), node(NAVY, 310)).filter((s) => s.color !== 'click area')
    const colors = [DARK, WHITE, DARK, WHITE, DARK, WHITE, ...Array(8).fill(DARK)]
    expect(lines.map((s) => s.color)).toEqual(colors)
    const l = lines[1]!.width
    expect(lines[0]).toMatchObject({ width: l, path: [[-l, -l, 200 + 2 * l, 100 + 2 * l]] })
  })

  it('while typing too, also during a zoom gesture', () => {
    const props = { node: node(NAVY), scale: 1, onCommit: vi.fn(), onCancel: vi.fn() }
    const overlay = mount(createElement(TextEditOverlay, { ...props, frameColor: WHITE }))
    const { style } = overlay.firstElementChild as HTMLElement
    expect(style.boxShadow).toBe('0 0 0 3px #232425')
    act(() => void window.dispatchEvent(new CustomEvent(ZOOM_PREVIEW_EVENT, { detail: 2 })))
    expect(style.boxShadow).toBe('0 0 0 1.5px #232425')
    act(() => root.render(createElement(TextEditOverlay, { ...props, frameColor: DARK })))
    expect(style.boxShadow).toBe('')
  })
})
