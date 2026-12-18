import { describe, expect, it } from 'vitest'
import { mkdtemp, readFile, readdir, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { inlineLazyMediaInHtml, writeStandaloneHtml } from '../src/main/lazy-media-inline'

const HASH = 'a'.repeat(64)
const url = (part: string) => `genoffice-docx-media://${HASH}/word/media/${part}`

describe('inlineLazyMediaInHtml', () => {
  it('replaces every lazily served picture with its bytes, reading each URL once', async () => {
    const reads: string[] = []
    const html = `<p><img src="${url('image1.png')}" width="10"><img src="${url('image1.png')}"><img src="${url("photo's%202.jpg")}"></p>`
    const out = await inlineLazyMediaInHtml(html, async (u) => {
      reads.push(u)
      return u.endsWith('.png')
        ? { body: new Uint8Array([137, 80, 78, 71]), mime: 'image/png' }
        : { body: new Uint8Array([255, 216]), mime: 'image/jpeg' }
    })
    expect(reads).toEqual([url('image1.png'), url("photo's%202.jpg")])
    expect(out).toBe(
      '<p><img src="data:image/png;base64,iVBORw==" width="10"><img src="data:image/png;base64,iVBORw=="><img src="data:image/jpeg;base64,/9g="></p>',
    )
  })

  it('keeps a reference the source cannot serve and leaves other URLs alone', async () => {
    const html = `<img src="${url('gone.png')}"><img src="data:image/png;base64,AAAA"><a href="https://example.com/x">x</a>`
    expect(await inlineLazyMediaInHtml(html, async () => null)).toBe(html)
  })

  it('embeds the same picture in an image and in an HTML-escaped CSS url', async () => {
    const picture = url("photo's%20(2).png")
    const html = `<img src="${picture}"><div style="background-image:url(&quot;${picture}&quot;);background-size:cover"></div>`
    const reads: string[] = []
    const actual = await inlineLazyMediaInHtml(html, async (ref) => {
      reads.push(ref)
      return ref === picture ? { body: Uint8Array.of(97), mime: 'image/png' } : null
    })
    expect(actual).toBe(html.replaceAll(picture, 'data:image/png;base64,YQ=='))
    expect(reads).toEqual([picture])
  })
})

describe('writeStandaloneHtml', () => {
  it('writes Unicode text, escaped CSS and repeated media with exact base64 across chunks', async () => {
    const dir = await mkdtemp(join(tmpdir(), 'fora-html-'))
    try {
      const path = join(dir, 'doc.html')
      const picture = url("photo's%20(2).png")
      const missing = url('gone.png')
      const bytes = Buffer.alloc(200_003, 251).subarray(3)
      const html = `🌲<img src="${picture}"><img src="${missing}">图<div style="background:url(&quot;${picture}&quot;)"></div><img src="${missing}">`
      const reads: string[] = []
      await writeStandaloneHtml(path, html, async (ref) => {
        reads.push(ref)
        return ref === picture ? { body: bytes, mime: 'image/png' } : null
      })
      expect(reads).toEqual([picture, missing])
      expect(await readFile(path, 'utf8')).toBe(
        html.replaceAll(picture, `data:image/png;base64,${bytes.toString('base64')}`),
      )
    } finally {
      await rm(dir, { recursive: true, force: true })
    }
  })

  it('preserves the existing export and removes the staging file after a media read fails', async () => {
    const dir = await mkdtemp(join(tmpdir(), 'fora-html-'))
    try {
      const path = join(dir, 'doc.html')
      await writeFile(path, 'previous')
      await expect(
        writeStandaloneHtml(path, `hello<img src="${url('bad.png')}">`, async () => {
          throw new Error('read failed')
        }),
      ).rejects.toThrow('read failed')
      expect(await readFile(path, 'utf8')).toBe('previous')
      expect(await readdir(dir)).toEqual(['doc.html'])
    } finally {
      await rm(dir, { recursive: true, force: true })
    }
  })
})
