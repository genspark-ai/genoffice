import { expect, it } from 'vitest'
import { parseArgs } from '../src/args'
import { buildArgv, type ResolvedTool } from '../src/mcp/tools'

it.each(['--2026', '--', 'FY 2026'])(
  'passes MCP worksheet name %s as the sheet option value',
  (sheet) => {
    const tool: ResolvedTool = {
      name: 'sheet_read',
      command: 'sheet',
      verb: 'read',
      description: 'Read one worksheet',
      positionals: [{ key: 'file', description: 'Workbook path' }],
      params: [
        {
          key: 'sheet',
          option: 'sheet',
          kind: 'string',
          description: 'Worksheet name',
          required: false,
        },
      ],
    }

    const { argv } = buildArgv(tool, { file: 'report.xlsx', sheet })

    expect(parseArgs([...argv, '--json'], new Set(['json']))).toEqual({
      positionals: ['sheet', 'read', 'report.xlsx'],
      flags: { sheet, json: true },
    })
  },
)
