import { describe, expect, it } from 'vitest'
import {
  createDrawioStream,
  createExcalidrawStream,
  flushDrawioStream,
  flushExcalidrawStream,
  pushDrawioStream,
  pushExcalidrawStream,
} from '../src/renderer/ai/stream-insert'

const VERTEX = (id: string, label: string) =>
  `<mxCell id="${id}" value="${label}" vertex="1" parent="1"><mxGeometry x="40" y="40" width="120" height="60" as="geometry"/></mxCell>`

const EDGE = (id: string, source: string, target: string) =>
  `<mxCell id="${id}" edge="1" parent="1" source="${source}" target="${target}"><mxGeometry relative="1" as="geometry"/></mxCell>`

describe('streamed draw.io cells', () => {
  it('imports a vertex as soon as its element is complete', () => {
    const state = createDrawioStream({ runId: 'r1' })
    const result = pushDrawioStream(state, `<mxGraphModel><root>${VERTEX('a', 'Start')}`)
    expect(result.counts.shapes).toBe(1)
    expect(result.xml).toContain('ai-r1-a')
    expect(result.xml).toContain('value="Start"')
  })

  it('waits for both endpoints before drawing an edge', () => {
    const state = createDrawioStream({ runId: 'r2' })
    let buffer = EDGE('e', 'a', 'b')
    const edgeFirst = pushDrawioStream(state, buffer)
    expect(edgeFirst.xml).toBe('')
    expect(edgeFirst.counts.skipped).toBe(1)

    buffer += VERTEX('a', 'A')
    const withSource = pushDrawioStream(state, buffer)
    expect(withSource.counts.shapes).toBe(1)
    expect(withSource.counts.skipped).toBe(1)
    expect(withSource.xml).not.toContain('ai-r2-e')

    buffer += VERTEX('b', 'B')
    const withTarget = pushDrawioStream(state, buffer)
    expect(withTarget.counts.edges).toBe(1)
    expect(withTarget.xml).toContain('source="ai-r2-a"')
    expect(withTarget.xml).toContain('target="ai-r2-b"')
  })

  it('rescans a cell split across deltas without duplicating it', () => {
    const state = createDrawioStream({ runId: 'r3' })
    const full = `<mxGraphModel><root>${VERTEX('a', 'A')}${EDGE('e', 'a', 'a')}</root></mxGraphModel>`
    let inserted = 0
    for (const prefix of [full.slice(0, 25), full.slice(0, 70), full]) {
      const result = pushDrawioStream(state, prefix)
      inserted += result.counts.shapes
      if (result.xml) expect(result.xml.match(/id="ai-r3-a"/g)?.length ?? 0).toBeLessThanOrEqual(1)
    }
    expect(inserted).toBe(1)
    expect(state.counts.skipped).toBe(0)
  })

  it('flushes pending edges once their endpoints arrive at the end', () => {
    const state = createDrawioStream({ runId: 'r4' })
    pushDrawioStream(state, EDGE('e', 'a', 'b') + VERTEX('a', 'A'))
    const flushed = flushDrawioStream(state)
    expect(flushed.xml).toBe('')
    expect(flushed.counts.skipped).toBe(1)
  })
})

describe('streamed Excalidraw elements', () => {
  it('draws shapes and their labels before connections', () => {
    const state = createExcalidrawStream({ runId: 'x1' })
    let buffer =
      '{"id":"a","type":"rectangle","x":10,"y":20,"width":100,"height":50,"text":"Start"}'
    const first = pushExcalidrawStream(state, buffer)
    expect(first.counts).toEqual({ shapes: 1, edges: 0, skipped: 0 })
    expect(first.elements).toHaveLength(2)

    buffer +=
      '\n{"id":"b","type":"arrow","x":110,"y":45,"width":80,"height":0,"points":[[0,0],[80,0]],"startBinding":{"elementId":"a"},"endBinding":{"elementId":"a"}}'
    const second = pushExcalidrawStream(state, buffer)
    expect(second.counts.edges).toBe(1)
    const arrow = second.elements.find((element) => element.type === 'arrow')
    expect(arrow?.startBinding).toMatchObject({ elementId: 'ai-x1-a' })
    expect(arrow?.endBinding).toMatchObject({ elementId: 'ai-x1-a' })
  })

  it('holds an arrow until its target shape arrives', () => {
    const state = createExcalidrawStream({ runId: 'x2' })
    let buffer =
      '{"id":"b","type":"arrow","x":0,"y":0,"width":80,"height":0,"points":[[0,0],[80,0]],"startBinding":{"elementId":"a"},"endBinding":{"elementId":"c"}}'
    const arrow = pushExcalidrawStream(state, buffer)
    expect(arrow.elements).toHaveLength(0)
    expect(arrow.counts.skipped).toBe(1)

    buffer += '\n{"id":"a","type":"rectangle","x":0,"y":0,"width":80,"height":40}'
    pushExcalidrawStream(state, buffer)
    buffer += '\n{"id":"c","type":"rectangle","x":200,"y":0,"width":80,"height":40}'
    const withTarget = pushExcalidrawStream(state, buffer)
    expect(withTarget.counts.edges).toBe(1)
    expect(withTarget.elements.some((element) => element.type === 'arrow')).toBe(true)
  })

  it('waits for a JSON object split across deltas', () => {
    const state = createExcalidrawStream({ runId: 'x3' })
    const body = '{"id":"a","type":"rectangle","x":0,"y":0,"width":80,"height":40}'
    expect(pushExcalidrawStream(state, body.slice(0, 20)).elements).toHaveLength(0)
    expect(pushExcalidrawStream(state, body.slice(0, 40)).elements).toHaveLength(0)
    expect(pushExcalidrawStream(state, body).elements).toHaveLength(1)
  })

  it('uses prose before the first object as the streamed answer', async () => {
    const { streamNarrative } = await import('../src/renderer/ai/draw-assistant')
    expect(streamNarrative('Here is a login flow.\n{"id":"a"}', 'excalidraw')).toBe(
      'Here is a login flow.',
    )
    expect(streamNarrative('Here is a login flow. <mxGraphModel>', 'drawio')).toBe(
      'Here is a login flow.',
    )
  })

  it('flushes nothing when an endpoint never arrives', () => {
    const state = createExcalidrawStream({ runId: 'x4' })
    pushExcalidrawStream(
      state,
      '{"id":"b","type":"arrow","points":[[0,0],[10,0]],"startBinding":{"elementId":"missing"}}',
    )
    const flushed = flushExcalidrawStream(state)
    expect(flushed.elements).toHaveLength(0)
    expect(flushed.counts.skipped).toBe(1)
  })
})
