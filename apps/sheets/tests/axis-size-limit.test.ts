import { describe, expect, it } from 'vitest'

import {
  axisFileSize,
  capAxisSizeMutation,
  MAX_ROW_HEIGHT_PX,
} from '../src/renderer/axis-size-limit'

const MAX_COL_PX = 1785
const cap = <T>(id: string, params: T): T => {
  capAxisSizeMutation(`sheet.mutation.${id}`, params, () => MAX_COL_PX)
  return params
}

describe('capAxisSizeMutation', () => {
  it('caps a dragged row height and leaves a smaller one alone', () => {
    expect(cap('set-worksheet-row-height', { rowHeight: 815.33 }).rowHeight).toBe(546)
    expect(cap('set-worksheet-row-height', { rowHeight: 120 }).rowHeight).toBe(120)
    expect(MAX_ROW_HEIGHT_PX).toBe(546)
  })

  it('caps per-row heights, as an undo or redo sends them', () => {
    const params = cap('set-worksheet-row-height', { rowHeight: { 3: 900, 4: 20 } })
    expect(params.rowHeight).toEqual({ 3: 546, 4: 20 })
  })

  it('caps a fitted height', () => {
    const params = cap('set-worksheet-row-auto-height', {
      rowsAutoHeightInfo: [
        { row: 7, autoHeight: 2000 },
        { row: 8, autoHeight: 40 },
      ],
    })
    expect(params.rowsAutoHeightInfo).toEqual([
      { row: 7, autoHeight: 546 },
      { row: 8, autoHeight: 40 },
    ])
  })

  it('caps column widths, uniform and per column', () => {
    expect(cap('set-worksheet-col-width', { colWidth: 2771 }).colWidth).toBe(MAX_COL_PX)
    expect(cap('set-worksheet-col-width', { colWidth: { 0: 3000, 1: 64 } }).colWidth).toEqual({
      0: MAX_COL_PX,
      1: 64,
    })
  })

  it('caps sizes carried by row and column data', () => {
    expect(
      cap('set-row-data', { rowData: { 2: { h: 700, ah: 800, hd: 0 }, 3: null } }).rowData,
    ).toEqual({ 2: { h: 546, ah: 546, hd: 0 }, 3: null })
    expect(cap('insert-row', { rowInfo: { 0: { h: 600 } } }).rowInfo).toEqual({ 0: { h: 546 } })
    expect(cap('set-col-data', { columnData: { 1: { w: 5000 } } }).columnData).toEqual({
      1: { w: MAX_COL_PX },
    })
    expect(cap('insert-col', { colInfo: { 0: { w: 5000 } } }).colInfo).toEqual({
      0: { w: MAX_COL_PX },
    })
  })

  it('leaves other commands and empty params alone', () => {
    expect(cap('set-range-values', { rowHeight: 9000 }).rowHeight).toBe(9000)
    expect(() => cap('set-worksheet-row-height', undefined)).not.toThrow()
    expect(cap('set-worksheet-row-height', {})).toEqual({})
  })
})

describe('axisFileSize', () => {
  it('converts row pixels to points within what Excel stores', () => {
    expect(axisFileSize('row', 40)).toBe(30)
    expect(axisFileSize('row', 0)).toBe(0.75)
    expect(axisFileSize('row', 546)).toBe(409.5)
    expect(axisFileSize('row', 815.33)).toBe(409.5)
  })

  it('converts column pixels to characters within what Excel stores', () => {
    expect(axisFileSize('column', 70)).toBe(10)
    expect(axisFileSize('column', 0)).toBe(1 / 256)
    expect(axisFileSize('column', 1785.34)).toBe(255)
    expect(axisFileSize('column', 2771)).toBe(255)
  })
})
