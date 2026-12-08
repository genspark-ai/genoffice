/**
 * Word moves an In Line with Text picture like a character of its text: a drag
 * puts it at another place in the text and it stays in line (Microsoft
 * support, "Wrap text around a picture in Word"). inlineMoveTarget picks that
 * place among the top-level blocks: before or after the block under the
 * pointer, or the nearest one.
 */
import { describe, expect, it } from 'vitest'
import { inlineMoveTarget, type InlineMoveBlock } from '../src/renderer/editor/extensions'

const block = (pos: number, end: number, top: number, bottom: number, left = 100, right = 500) =>
  ({ pos, end, left, right, top, bottom }) satisfies InlineMoveBlock

describe('inlineMoveTarget', () => {
  const blocks = [block(0, 10, 100, 140), block(10, 30, 150, 230), block(30, 40, 240, 260)]

  it('goes before a block from its upper half and after it from its lower half', () => {
    expect(inlineMoveTarget(blocks, 300, 160)?.pos).toBe(10)
    expect(inlineMoveTarget(blocks, 300, 220)?.pos).toBe(30)
    expect(inlineMoveTarget(blocks, 300, 220)?.after).toBe(true)
  })

  it('takes the nearest block between blocks, past the last one and beside a column', () => {
    expect(inlineMoveTarget(blocks, 300, 146)?.block.pos).toBe(10)
    expect(inlineMoveTarget(blocks, 300, 900)?.pos).toBe(40)
    const columns = [block(0, 10, 100, 300, 100, 290), block(10, 20, 100, 300, 310, 500)]
    expect(inlineMoveTarget(columns, 480, 120)?.pos).toBe(10)
    expect(inlineMoveTarget(columns, 120, 280)?.pos).toBe(10)
  })

  it('has no target without blocks', () => {
    expect(inlineMoveTarget([], 0, 0)).toBeNull()
  })
})
