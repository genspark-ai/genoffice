import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { settleGrant, type Grant, type GrantHost } from '../src/main/voice/voice-grants'

let root = ''
let resets: Grant[] = []
beforeEach(async () => {
  root = await mkdtemp(join(tmpdir(), 'voice-grants-'))
  resets = []
})
afterEach(() => rm(root, { recursive: true, force: true }))

const host = (signed: string | null, failing = false): GrantHost => ({
  marks: join(root, 'asked'),
  signature: async () => signed,
  reset: async (grant) => {
    if (failing) throw new Error('tccutil failed')
    resets.push(grant)
  },
})

describe('settleGrant', () => {
  it('forgets the entry the first time a signature is refused, and only then', async () => {
    expect(await settleGrant('ScreenCapture', host('team A'))).toBe(false)
    expect(await settleGrant('ScreenCapture', host('team A'))).toBe(true)
    expect(resets).toEqual(['ScreenCapture'])
  })

  it('forgets it again for a copy signed otherwise', async () => {
    await settleGrant('ScreenCapture', host('team A'))
    expect(await settleGrant('ScreenCapture', host('team B'))).toBe(false)
    expect(resets).toEqual(['ScreenCapture', 'ScreenCapture'])
  })

  it('keeps the two permissions apart', async () => {
    await settleGrant('Accessibility', host('team A'))
    expect(await settleGrant('ScreenCapture', host('team A'))).toBe(false)
    expect(resets).toEqual(['Accessibility', 'ScreenCapture'])
    expect(JSON.parse(await readFile(join(root, 'asked'), 'utf8'))).toEqual({
      Accessibility: 'team A',
      ScreenCapture: 'team A',
    })
  })

  it('tries again in the next run when the entry could not be forgotten', async () => {
    expect(await settleGrant('ScreenCapture', host('team A', true))).toBe(false)
    expect(await settleGrant('ScreenCapture', host('team A'))).toBe(false)
    expect(resets).toEqual(['ScreenCapture'])
  })

  it('touches nothing when the signature cannot be read', async () => {
    expect(await settleGrant('ScreenCapture', host(null))).toBe(false)
    expect(resets).toEqual([])
  })

  it('starts over from a file that is not what it wrote', async () => {
    await writeFile(join(root, 'asked'), 'not json')
    expect(await settleGrant('Accessibility', host('team A'))).toBe(false)
    expect(resets).toEqual(['Accessibility'])
  })
})
