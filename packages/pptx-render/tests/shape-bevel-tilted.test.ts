/** A shape's top bevel reaches the drawn faces when the shape is tilted or extruded, and stays the flat bands when it is neither. */
import { describe, expect, it } from 'vitest'
import type { Slide } from '@genoffice/pptx-engine'
import { buildRenderSlide } from '../src/build-slide'
import type { ShapeRenderNode } from '../src/render-tree'

const SIZE = { cx: 12192000, cy: 6858000 }
const shapeOf = (scene3d: object, extra: object = {}) => {
  const el = {
    type: 'text',
    id: 's1',
    name: 'Shape',
    presetGeometry: 'rect',
    transform: {
      offset: { x: 4267200, y: 2057400, cx: 3657600, cy: 2743200 },
      rot: 0,
      flipH: false,
      flipV: false,
    },
    fill: { type: 'solid', color: '#4472C4' },
    text: { paragraphs: [] },
    scene3d,
    ...extra,
  }
  const slide = { elements: [el], decorations: [] } as unknown as Slide
  return buildRenderSlide(slide, SIZE, { fitWidthPx: 1920 }).nodes[0] as ShapeRenderNode
}
const BEVEL = { wEmu: 76200, hEmu: 76200, preset: 'angle' }
const TILTED = { cameraPreset: 'isometricTopUp', lightRig: 'threePt', lightDir: 't' }

describe('top bevel of a shape', () => {
  it('tilted: strips between the outline and an inset front face', () => {
    const plain = shapeOf(TILTED).extrusion!
    const bevelled = shapeOf({ ...TILTED, bevelTop: BEVEL }).extrusion!
    expect(plain.faces).toHaveLength(1)
    expect(bevelled.faces.length).toBeGreaterThan(1)
    expect(bevelled.flat).toBeUndefined()
    // 6 pt of bevel at 1920 px is 12 px, seen from above 9.8 px down the screen
    const bottom = (paths: string[]) =>
      Math.max(
        ...paths.flatMap((p) => (p.match(/-?[\d.]+/g) ?? []).map(Number).filter((_, i) => i % 2)),
      )
    expect(bottom(bevelled.faces.map((f) => f.path)) - bottom([plain.faces[0]!.path])).toBeCloseTo(
      9.8,
      0,
    )
  })

  it('extruded and straight-on: the bevel stands on the walls', () => {
    const scene = { cameraPreset: 'orthographicFront', extrusionEmu: 457200 }
    const plain = shapeOf(scene).extrusion!
    const bevelled = shapeOf({ ...scene, bevelTop: BEVEL }).extrusion!
    // four strips and the face's colour under them
    expect(bevelled.faces.length).toBe(plain.faces.length + 5)
  })

  it('straight-on without depth: the flat bands, as before', () => {
    const node = shapeOf({ cameraPreset: 'orthographicFront', bevelTop: BEVEL })
    expect(node.extrusion?.flat).toBe(true)
  })

  it('a shape without a fill has no surface to bevel', () => {
    const node = shapeOf({ ...TILTED, bevelTop: BEVEL }, { fill: { type: 'none' } })
    expect(node.extrusion?.faces ?? []).toHaveLength(
      shapeOf(TILTED, { fill: { type: 'none' } }).extrusion?.faces.length ?? 0,
    )
  })
})
