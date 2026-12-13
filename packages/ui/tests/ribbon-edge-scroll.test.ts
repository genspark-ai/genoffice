import { describe, expect, it } from 'vitest'
import { ribbonEdges } from '../src/ribbon-edge-scroll'

describe('ribbonEdges', () => {
  it('shows no arrow while the band fits', () => {
    expect(ribbonEdges(0, 1200, 1200)).toEqual({ start: false, end: false })
  })

  it('points at the end while commands are hidden there', () => {
    expect(ribbonEdges(0, 1000, 1320)).toEqual({ start: false, end: true })
  })

  it('points both ways from the middle', () => {
    expect(ribbonEdges(120, 1000, 1320)).toEqual({ start: true, end: true })
  })

  it('points back once the end is reached', () => {
    expect(ribbonEdges(320, 1000, 1320)).toEqual({ start: true, end: false })
  })

  it('ignores the sub-pixel rounding of a zoomed interface', () => {
    expect(ribbonEdges(0.6, 1000, 1000.8)).toEqual({ start: false, end: false })
    expect(ribbonEdges(319.4, 1000, 1320)).toEqual({ start: true, end: false })
  })

  it('reads a right-to-left band, whose scroll offset runs negative', () => {
    expect(ribbonEdges(-120, 1000, 1320)).toEqual({ start: true, end: true })
    expect(ribbonEdges(-320, 1000, 1320)).toEqual({ start: true, end: false })
  })
})
