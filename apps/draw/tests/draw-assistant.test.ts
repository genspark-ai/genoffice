import { describe, expect, it } from 'vitest'
import { blankDrawDoc } from '../src/shared/doc'
import {
  buildDrawPrompt,
  normalizeAiElements,
  parseDrawioReply,
  parseExcalidrawReply,
} from '../src/renderer/ai/draw-assistant'

const MODEL = `<mxGraphModel><root><mxCell id="0"/><mxCell id="1" parent="0"/><mxCell id="a" value="A" vertex="1" parent="1"><mxGeometry x="0" y="0" width="80" height="40" as="geometry"/></mxCell></root></mxGraphModel>`

describe('AI replies', () => {
  it('extracts a draw.io model from fences and prose', () => {
    const reply = parseDrawioReply('Here you go:\n```xml\n' + MODEL + '\n```')
    expect(reply.kind).toBe('drawio')
    if (reply.kind === 'drawio') expect(reply.xml).toContain('<mxGraphModel>')
  })

  it('parses line-delimited Excalidraw elements', () => {
    const raw = [
      '{"id":"a","type":"rectangle","x":10,"y":20,"width":100,"height":50,"text":"Start"}',
      '{"id":"b","type":"arrow","x":110,"y":45,"width":80,"height":0,"points":[{"x":0,"y":0},{"x":80,"y":0}],"startBinding":{"elementId":"a"}}',
    ].join('\n')
    const reply = parseExcalidrawReply(raw)
    expect(reply.kind).toBe('excalidraw')
    if (reply.kind === 'excalidraw') {
      expect(reply.elements).toHaveLength(3)
      expect(reply.elements.some((element) => element.text === 'Start')).toBe(true)
      expect(reply.elements.some((element) => element.type === 'arrow')).toBe(true)
    }
  })

  it('drops duplicate ids but keeps the element count', () => {
    const elements = normalizeAiElements([
      { id: 'same', type: 'rectangle' },
      { id: 'same', type: 'ellipse' },
    ])
    expect(elements.map((element) => element.id)).toEqual(['same', 'same-2'])
  })

  it('builds a bounded prompt with canvas context', () => {
    const doc = blankDrawDoc('Diagram')
    const prompt = buildDrawPrompt(doc, 'excalidraw', 'draw a flow', [], true)
    const payload = JSON.parse(prompt)
    expect(payload.request).toBe('draw a flow')
    expect(payload.canvas.editor).toBe('excalidraw')
    expect(prompt.length).toBeLessThanOrEqual(32000)
  })
})
