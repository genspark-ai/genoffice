import { describe, expect, it } from 'vitest'
import { normalizeImageHostConfig } from '../src/main/image-host'
import { imageHostProblems } from '../src/shared/image-host-rules'
import type { ImageHostConfig } from '../src/shared/ipc'

const FULL: ImageHostConfig[] = [
  {
    kind: 's3',
    endpoint: 'https://acc.r2.cloudflarestorage.com',
    bucket: 'pics',
    accessKeyId: 'AK',
    secretAccessKey: 'SK',
  },
  { kind: 'smms', token: 'T' },
  { kind: 'github', token: 'T', owner: 'me', repo: 'pics' },
]

describe('imageHostProblems', () => {
  for (const full of FULL) {
    it(`${full.kind}: passes when complete, and names each required field that is empty`, () => {
      expect(imageHostProblems(full)).toEqual([])
      expect(normalizeImageHostConfig(full)).not.toBeNull()
      for (const field of Object.keys(full).filter((key) => key !== 'kind')) {
        const config = { ...full, [field]: '  ' }
        expect(imageHostProblems(config)).toEqual([{ field, reason: 'required' }])
        expect(normalizeImageHostConfig(config)).toBeNull()
      }
    })
  }

  it('wants https for the endpoint', () => {
    for (const endpoint of ['http://acc.r2', 'acc.r2', 'https:/acc.r2']) {
      const config = { ...FULL[0]!, endpoint }
      expect(imageHostProblems(config)).toEqual([{ field: 'endpoint', reason: 'https' }])
      expect(normalizeImageHostConfig(config)).toBeNull()
    }
    expect(imageHostProblems({ ...FULL[0]!, endpoint: ' HTTPS://acc.r2 ' })).toEqual([])
  })

  it('wants a host in the endpoint', () => {
    for (const endpoint of ['https://', 'https:///pics', 'https:// x', 'https://?a']) {
      const config = { ...FULL[0]!, endpoint }
      expect(imageHostProblems(config), endpoint).toEqual([
        { field: 'endpoint', reason: 'address' },
      ])
      expect(normalizeImageHostConfig(config)).toBeNull()
    }
    for (const endpoint of [
      'https://localhost:9000',
      'https://host.example/base/',
      'https://10.0.0.1',
    ])
      expect(imageHostProblems({ ...FULL[0]!, endpoint }), endpoint).toEqual([])
  })

  it('leaves the bucket name and the public base URL free', () => {
    const config = { ...FULL[0]!, bucket: 'Any Name', publicBase: 'http://cdn.example' }
    expect(imageHostProblems(config)).toEqual([])
    expect(normalizeImageHostConfig(config)).not.toBeNull()
  })
})
