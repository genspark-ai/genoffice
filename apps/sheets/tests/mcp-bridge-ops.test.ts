/**
 * The MCP apply_ops boundary validates raw ops against the workbook DSL schema
 * (the same gate the built-in AI path applies). Without it, an op missing its
 * sheetId surfaces as a cryptic "Unknown sheet: undefined" from the planner
 * instead of naming the op and pointing at read_sheet.
 */
import { describe, expect, it, vi, beforeEach } from 'vitest'
import { installSheetsMcpBridge, type McpSheetHandlers } from '../src/renderer/mcp-bridge'

type CommandListener = (message: {
  requestId: number
  command: string
  payload: Record<string, unknown>
}) => void

let commandListener: CommandListener | undefined
const reportMcpResult = vi.fn()

beforeEach(() => {
  commandListener = undefined
  reportMcpResult.mockReset()
  ;(globalThis as unknown as { window: unknown }).window = {
    desktopApi: {
      onMcpCommand: (listener: CommandListener) => {
        commandListener = listener
        return () => {}
      },
      reportMcpResult,
      signalMcpReady: () => {},
    },
  }
})

function bridgeWith(overrides: Partial<McpSheetHandlers> = {}): McpSheetHandlers {
  return {
    hasWorkbook: () => true,
    context: () => ({}),
    readCells: () => ({}),
    sheets: () => [{ id: 'sheet-1', name: 'Sheet1' }],
    focusSheet: () => {},
    applyOps: vi.fn().mockResolvedValue({ ok: true }),
    saveTo: vi.fn().mockResolvedValue({ ok: true }),
    ...overrides,
  }
}

async function applyOps(payload: Record<string, unknown>): Promise<void> {
  const uninstall = installSheetsMcpBridge(bridgeWith())
  commandListener!({ requestId: 1, command: 'apply_ops', payload })
  uninstall()
  await vi.waitFor(() => expect(reportMcpResult).toHaveBeenCalledTimes(1))
}

describe('mcp bridge apply_ops validation', () => {
  it('rejects an op missing sheetId with the op named and a read_sheet hint', async () => {
    await applyOps({ ops: [{ op: 'set_cell', address: 'A1', value: 'x' }] })
    const reply = reportMcpResult.mock.calls[0]![0] as { ok: boolean; error?: string }
    expect(reply.ok).toBe(false)
    expect(reply.error).toContain('operations[0] (set_cell)')
    expect(reply.error).toContain('none of the 1 operation(s) were applied')
    expect(reply.error).toContain('sheetId')
    expect(reply.error).toContain('read_sheet')
  })

  it('passes schema-valid ops through to the apply handler', async () => {
    const applyOpsFn = vi.fn().mockResolvedValue({ ok: true, applied: true })
    const uninstall = installSheetsMcpBridge(bridgeWith({ applyOps: applyOpsFn }))
    commandListener!({
      requestId: 2,
      command: 'apply_ops',
      payload: { ops: [{ op: 'set_cell', sheetId: 'sheet-1', address: 'A1', value: 'x' }] },
    })
    uninstall()
    await vi.waitFor(() => expect(reportMcpResult).toHaveBeenCalledTimes(1))
    expect(applyOpsFn).toHaveBeenCalledTimes(1)
    const reply = reportMcpResult.mock.calls[0]![0] as { ok: boolean }
    expect(reply.ok).toBe(true)
  })
})

describe('mcp bridge apply_ops in batch order', () => {
  const batch = [
    { op: 'add_sheet', name: 'Refunds' },
    { op: 'set_range', sheet: 'Refunds', range: 'A1:B1', values: [['Order', 'Amount']] },
  ]

  async function run(
    ops: unknown[],
    applyOpsFn: McpSheetHandlers['applyOps'],
    sheets: McpSheetHandlers['sheets'],
  ): Promise<{ ok: boolean; result?: unknown; error?: string }> {
    const uninstall = installSheetsMcpBridge(bridgeWith({ applyOps: applyOpsFn, sheets }))
    commandListener!({ requestId: 3, command: 'apply_ops', payload: { ops } })
    uninstall()
    await vi.waitFor(() => expect(reportMcpResult).toHaveBeenCalledTimes(1))
    return reportMcpResult.mock.calls[0]![0] as { ok: boolean; result?: unknown; error?: string }
  }

  it('writes to a sheet the batch added, by its name', async () => {
    const sheets = [{ id: 'sheet-1', name: 'Sheet1' }]
    const received: unknown[][] = []
    const reply = await run(
      batch,
      async (steps) => {
        received.push(steps[0]!())
        sheets.push({ id: 'new-id', name: 'Refunds' })
        received.push(steps[1]!())
        return { ok: true }
      },
      () => sheets,
    )
    expect(reply.ok, reply.error).toBe(true)
    expect(received).toEqual([
      [{ op: 'add_sheet', name: 'Refunds' }],
      [{ op: 'set_range', sheetId: 'new-id', range: 'A1:B1', values: [['Order', 'Amount']] }],
    ])
  })

  it('names the op by its place in the batch when the sheet is still missing', async () => {
    let thrown = ''
    await run(
      batch,
      async (steps) => {
        steps[0]!()
        try {
          steps[1]!()
        } catch (error) {
          thrown = (error as Error).message
        }
        return { ok: false, reason: thrown, partiallyApplied: true }
      },
      () => [{ id: 'sheet-1', name: 'Sheet1' }],
    )
    expect(thrown).toContain('op #1 addresses worksheet "Refunds"')
  })

  it('rejects a malformed op after the structural ones before anything applies', async () => {
    const applyOpsFn = vi.fn()
    const reply = await run(
      [batch[0], { op: 'set_cell', sheet: 'Refunds', value: 'x' }],
      applyOpsFn,
      () => [{ id: 'sheet-1', name: 'Sheet1' }],
    )
    expect(reply.ok).toBe(false)
    expect(reply.error).toContain('operations[1] (set_cell)')
    expect(applyOpsFn).not.toHaveBeenCalled()
  })
})
