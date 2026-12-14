import { describe, expect, it } from 'vitest'
import {
  MAX_PICTURE_ALTERNATES,
  loadWithAlternates,
  pictureAlternates,
  readPictureAlternates,
} from '../src/shared/picture-alternates'

describe('pictureAlternates', () => {
  it('offers the rest of the search, in order, without pictures other pages were given', () => {
    const used = new Set(['a1', 'a3', 'b1'])
    expect(
      pictureAlternates(
        [
          { url: 'a1', from: ['a1', 'a2', 'a3', 'a4'] },
          { url: 'b1', from: ['b1'] },
        ],
        used,
      ),
    ).toEqual([['a2', 'a4'], []])
  })

  it('offers a result to one pick only, shared out a round at a time', () => {
    const from = ['a1', 'a2', 'a3', 'a4', 'a5']
    const got = pictureAlternates(
      [
        { url: 'a1', from },
        { url: 'a2', from },
      ],
      new Set(['a1', 'a2']),
    )
    expect(got).toEqual([['a3', 'a5'], ['a4']])
  })

  it('caps the list', () => {
    const from = Array.from({ length: 12 }, (_, i) => `u${i}`)
    expect(pictureAlternates([{ url: 'u0', from }], new Set(['u0']))[0]).toHaveLength(
      MAX_PICTURE_ALTERNATES,
    )
  })
})

describe('readPictureAlternates', () => {
  it('keeps http(s) URLs only and drops anything that is not a list', () => {
    expect(
      readPictureAlternates({
        'https://a/1.jpg': ['https://a/2.jpg', 'file:///etc/passwd', 7],
        'https://b/1.jpg': 'https://b/2.jpg',
      }),
    ).toEqual({ 'https://a/1.jpg': ['https://a/2.jpg'] })
    expect(readPictureAlternates(undefined)).toEqual({})
    expect(readPictureAlternates(['x'])).toEqual({})
  })
})

describe('loadWithAlternates', () => {
  const loader = (ok: string[], asked: string[]) => async (url: string) => {
    asked.push(url)
    if (url === 'throws') throw new Error('refused')
    return ok.includes(url) ? `bytes of ${url}` : null
  }

  it('does not touch the alternates when the picture loads', async () => {
    const asked: string[] = []
    expect(await loadWithAlternates('p', { p: ['q'] }, loader(['p', 'q'], asked))).toBe(
      'bytes of p',
    )
    expect(asked).toEqual(['p'])
  })

  it('takes the first alternate that loads, past ones that fail or throw', async () => {
    const asked: string[] = []
    expect(
      await loadWithAlternates('p', { p: ['throws', 'q', 'r'] }, loader(['q', 'r'], asked)),
    ).toBe('bytes of q')
    expect(asked).toEqual(['p', 'throws', 'q'])
  })

  it('is null when nothing loads or the picture has no alternates', async () => {
    expect(await loadWithAlternates('p', { p: ['q'] }, loader([], []))).toBeNull()
    expect(await loadWithAlternates('p', {}, loader([], []))).toBeNull()
  })
})
