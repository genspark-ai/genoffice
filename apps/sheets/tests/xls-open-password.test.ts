import { mkdtemp, readdir, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'

import { expect, it } from 'vitest'

import { WorkbookPasswordError, XlsxSidecarClient } from '../src/main/xlsx-sidecar-client'
import { workbookRangeResultSchema } from '../src/shared/desktop-api'

it('converts an .xls with a password to open, given that password', async () => {
  // LibreOffice Calc saved this file with the password "sesame".
  const path = fileURLToPath(new URL('./fixtures/password-to-open.xls', import.meta.url))
  const directory = await mkdtemp(join(tmpdir(), 'xls-password-test-'))
  const targetPath = join(directory, 'converted.xlsx')
  const client = new XlsxSidecarClient(sidecarBinaryPath())
  try {
    await expect(client.convertWorkbook({ path, targetPath })).rejects.toThrow(
      WorkbookPasswordError,
    )
    await expect(client.convertWorkbook({ path, targetPath, password: 'wrong' })).rejects.toThrow(
      new WorkbookPasswordError('The password is incorrect.'),
    )
    expect(await readdir(directory)).toEqual([])

    await client.convertWorkbook({ path, targetPath, password: 'sesame' })
    const { sessionId } = (await client.open(targetPath)) as { sessionId: string }
    const range = { startRow: 0, endRow: 1, startColumn: 0, endColumn: 3 }
    const result = await client.readRange({ sessionId, sheetId: 'sheet-1', range })
    await client.close(sessionId)
    const values = workbookRangeResultSchema.parse(result).cells.map((cell) => cell.value)
    expect(values).toEqual(['Item', 'Price', 'Count', 'Total', 'Bolt M8', 0.35, 120, 42])
  } finally {
    client.stop()
    await rm(directory, { recursive: true, force: true })
  }
})

function sidecarBinaryPath(): string {
  const executable = process.platform === 'win32' ? 'xlsx-sidecar.exe' : 'xlsx-sidecar'
  return fileURLToPath(
    new URL(`../native/xlsx-engine/target/release/${executable}`, import.meta.url),
  )
}
