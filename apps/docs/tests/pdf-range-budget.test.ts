import { describe, expect, it } from 'vitest'
import { rangeCopiesBudget, rangeInstanceCount } from '../src/renderer/browser/pdf-range-budget'

const MB = 1024 * 1024

describe('rangeCopiesBudget', () => {
  it('scales with the device memory up to 400 MB', () => {
    expect(rangeCopiesBudget(8)).toBe(400 * MB)
    expect(rangeCopiesBudget(2)).toBe(192 * MB)
    expect(rangeCopiesBudget(0.5)).toBe(48 * MB)
  })

  it('assumes 4 GiB where the browser does not tell', () => {
    expect(rangeCopiesBudget(undefined)).toBe(384 * MB)
    expect(rangeCopiesBudget(0)).toBe(384 * MB)
  })
})

describe('rangeInstanceCount', () => {
  it('uses up to four instances on a long, small file', () => {
    expect(rangeInstanceCount(400, 5 * MB, 8, 8)).toBe(4)
  })

  it('needs 40 pages per instance', () => {
    expect(rangeInstanceCount(79, 5 * MB, 8, 8)).toBe(1)
    expect(rangeInstanceCount(80, 5 * MB, 8, 8)).toBe(2)
  })

  it('leaves a core for the page', () => {
    expect(rangeInstanceCount(400, 5 * MB, 3, 8)).toBe(2)
    expect(rangeInstanceCount(400, 5 * MB, 1, 8)).toBe(1)
  })

  it('keeps the extra copies inside the memory budget', () => {
    // 150 MB file: 400 MB holds two extra copies, 192 MB (2 GiB) one
    expect(rangeInstanceCount(1000, 150 * MB, 8, 8)).toBe(3)
    expect(rangeInstanceCount(1000, 150 * MB, 8, 2)).toBe(2)
    // a 1 GiB device (96 MB) converts a 100 MB file alone
    expect(rangeInstanceCount(1000, 100 * MB, 8, 1)).toBe(1)
  })
})
