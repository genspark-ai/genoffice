/**
 * The main process parses every save through workbookSaveRequestSchema, so its
 * "at least one edit" refine must exempt explicit Save As — a clean workbook
 * saved to a new path is a valid request with nothing to apply.
 */
import { describe, expect, it } from 'vitest'
import { workbookSaveRequestSchema } from '../src/shared/desktop-api'

function emptyRequest(mode: 'save' | 'save-as') {
  return {
    sessionId: '5d4f6f7a-1c2b-4e3d-9a8f-0b1c2d3e4f5a',
    mode,
    edits: [],
    structuralOps: [],
    chartEdits: [],
    visualEdits: [],
    visualAdditions: [],
    tableAdditions: [],
    pivotAdditions: [],
    sheetOps: [],
    sheetOrder: [],
    filterStates: [],
    hyperlinkEdits: [],
    cfStates: [],
    dvStates: [],
    pageSetupStates: [],
    noteStates: [],
    formulaValues: [],
    pivotCacheRefreshPaths: [],
    pivotRefreshUpdates: [],
    sheetProtections: [],
    sparklineAdditions: [],
    definedNamesState: null,
  }
}

describe('workbookSaveRequestSchema', () => {
  it('accepts an empty save-as request', () => {
    expect(() => workbookSaveRequestSchema.parse(emptyRequest('save-as'))).not.toThrow()
  })

  it('still rejects an empty ordinary save', () => {
    expect(() => workbookSaveRequestSchema.parse(emptyRequest('save'))).toThrow(/at least one edit/)
  })

  it('accepts changed names in a workbook with thousands of them', () => {
    const names = Array.from({ length: 5_000 }, (_, i) => ({
      name: `Item_${i}_x`,
      formula: `Data!$A$${i + 1}`,
    }))
    const preserveNames = names.map(({ name }) => ({ name, sheetIndex: 1 }))
    expect(() =>
      workbookSaveRequestSchema.parse({
        ...emptyRequest('save'),
        definedNamesState: { names, preserveNames },
      }),
    ).not.toThrow()
  })

  it('accepts a save with new pictures in cells, however many', () => {
    const cellImageAdditions = Array.from({ length: 2_000 }, (_, row) => ({
      sheetId: 'sheet-1',
      row,
      column: 0,
      mediaType: 'image/png',
      base64: 'iVBORw0KGgo=',
    }))
    expect(() =>
      workbookSaveRequestSchema.parse({ ...emptyRequest('save'), cellImageAdditions }),
    ).not.toThrow()
  })

  it('accepts a save that deletes the rows of a filter, however many blocks they are', () => {
    const structuralOps = Array.from({ length: 3_000 }, (_, block) => ({
      sheetId: 'sheet-1',
      kind: 'remove-rows',
      index: 5_999 - 2 * block,
      count: 1,
    }))
    expect(() =>
      workbookSaveRequestSchema.parse({ ...emptyRequest('save'), structuralOps }),
    ).not.toThrow()
  })

  it('accepts a save whose edits arrive via a chunked transfer', () => {
    const request = {
      ...emptyRequest('save'),
      editsTransferId: '0f9e8d7c-6b5a-4c3d-8e2f-1a0b9c8d7e6f',
    }
    expect(() => workbookSaveRequestSchema.parse(request)).not.toThrow()
  })
})
