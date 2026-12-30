import { describe, expect, it } from 'vitest'
import { mirrorPoint, mirrorRange } from '../src/renderer/editor/multipage-selection'

function page(): { root: HTMLElement; blocks: HTMLElement[]; clones: HTMLElement[] } {
  const root = document.createElement('div')
  root.innerHTML = '<p>alpha <b>bravo</b> charlie</p><p>delta</p><p>echo</p>'
  document.body.appendChild(root)
  const blocks = Array.from(root.children) as HTMLElement[]
  const clones = blocks.map((b) => b.cloneNode(true) as HTMLElement)
  const painted = document.createElement('div')
  painted.append(...clones)
  document.body.appendChild(painted)
  return { root, blocks, clones }
}

describe('mirrorPoint', () => {
  it('finds the same place in the copy', () => {
    const { blocks, clones } = page()
    const bold = blocks[0].querySelector('b')!.firstChild!
    const at = mirrorPoint(blocks[0], clones[0], bold, 3)
    expect(at?.node).toBe(clones[0].querySelector('b')!.firstChild)
    expect(at?.offset).toBe(3)
    expect(mirrorPoint(blocks[0], clones[0], blocks[0], 2)).toEqual({ node: clones[0], offset: 2 })
  })

  it('holds the offset inside a copy that is shorter, and gives up where the trees differ', () => {
    const { blocks, clones } = page()
    const text = blocks[1].firstChild!
    clones[1].firstChild!.textContent = 'de'
    expect(mirrorPoint(blocks[1], clones[1], text, 4)?.offset).toBe(2)
    clones[1].replaceChildren()
    expect(mirrorPoint(blocks[1], clones[1], text, 4)).toBeNull()
    expect(mirrorPoint(blocks[0], clones[0], text, 1)).toBeNull()
  })
})

describe('mirrorRange', () => {
  it('cuts a range over several blocks to each block', () => {
    const { root, blocks, clones } = page()
    const range = document.createRange()
    range.setStart(blocks[0].querySelector('b')!.firstChild!, 2)
    range.setEnd(blocks[2].firstChild!, 2)
    expect(mirrorRange(range, blocks[0], clones[0])?.toString()).toBe('avo charlie')
    expect(mirrorRange(range, blocks[1], clones[1])?.toString()).toBe('delta')
    expect(mirrorRange(range, blocks[2], clones[2])?.toString()).toBe('ec')

    range.setStart(root, 1)
    range.setEnd(root, 2)
    expect(mirrorRange(range, blocks[0], clones[0])).toBeNull()
    expect(mirrorRange(range, blocks[1], clones[1])?.toString()).toBe('delta')
    expect(mirrorRange(range, blocks[2], clones[2])).toBeNull()
  })

  it('skips a block the range does not reach and one that left the document', () => {
    const { blocks, clones } = page()
    const range = document.createRange()
    range.setStart(blocks[0].firstChild!, 0)
    range.setEnd(blocks[0].firstChild!, 5)
    expect(mirrorRange(range, blocks[1], clones[1])).toBeNull()
    expect(mirrorRange(range, blocks[0], clones[0])?.toString()).toBe('alpha')
    const gone = blocks[0].cloneNode(true)
    expect(mirrorRange(range, gone, clones[0])).toBeNull()
  })
})
