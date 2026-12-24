import { existsSync } from 'node:fs'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { expect, it } from 'vitest'
import { xlsxSidecarPath } from '../src/resources'
import { run, tempDir } from './helpers'

// LibreOffice Calc saved this file with the password "sesame".
const LOCKED = fileURLToPath(
  new URL('../../../apps/sheets/tests/fixtures/password-to-open.xls', import.meta.url),
)

it.skipIf(!xlsxSidecarPath())('converts an encrypted .xls with --password only', async () => {
  const out = join(tempDir(), 'prices.xlsx')
  const convert = (...password: string[]) =>
    run(['convert', LOCKED, '--to', 'xlsx', '--out', out, ...password, '--json'])

  expect((await convert()).json()).toMatchObject({
    code: 1,
    error: 'missing_argument',
    message: 'the workbook is encrypted',
    suggestion: 'pass --password <pw>',
  })
  expect((await convert('--password', 'wrong')).json()).toMatchObject({
    code: 1,
    error: 'invalid_argument',
    message: 'wrong password for this workbook',
    suggestion: 'check the --password value',
  })
  expect(existsSync(out)).toBe(false)

  const converted = await convert('--password', 'sesame')
  expect(converted.code).toBe(0)
  expect(converted.json().detail).toMatchObject({ sheets: 1 })
  const text = await run(['sheet', 'read', out, '--range', 'A1:D2', '--json'])
  expect(text.stdout).toContain('Bolt M8')
})
