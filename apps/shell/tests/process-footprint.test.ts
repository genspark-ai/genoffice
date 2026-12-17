import { describe, expect, it } from 'vitest'
import { parseTopMemoryMB } from '../src/main/process-footprint'

describe('parseTopMemoryMB', () => {
  it('reads the MEM column in megabytes', () => {
    expect(parseTopMemoryMB('MEM  \n2048K\n')).toBe(2)
    expect(parseTopMemoryMB('MEM\n1021M+\n')).toBe(1021)
    expect(parseTopMemoryMB('MEM\n798M-\n')).toBe(798)
    expect(parseTopMemoryMB('MEM\n12G\n')).toBe(12 * 1024)
  })

  it('gives nothing when the process is gone', () => {
    expect(parseTopMemoryMB('MEM\n')).toBeUndefined()
    expect(parseTopMemoryMB('')).toBeUndefined()
  })
})
