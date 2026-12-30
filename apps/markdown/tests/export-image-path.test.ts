import { mkdirSync, mkdtempSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { afterEach, describe, expect, it } from 'vitest'
import { resolveServedImagePath } from '../src/main/asset-lifecycle'
import { resolveImageSrc } from '../src/renderer/editor/localImage'
import { localImagePath } from '../src/shared/local-image-path'

describe('localImagePath', () => {
  it('resolves a relative source against the document folder, decoded', () => {
    expect(localImagePath('figs/a%20b.png', '/docs')).toBe('/docs/figs/a b.png')
    expect(localImagePath('figs\\a.png', 'C:\\docs')).toBe('C:/docs/figs/a.png')
    expect(localImagePath('a.png', '/')).toBe('/a.png')
  })

  it('keeps an absolute source, Windows drive paths included', () => {
    expect(localImagePath('/docs/figs/a.png', null)).toBe('/docs/figs/a.png')
    expect(localImagePath('C:\\docs\\a.png', '/elsewhere')).toBe('C:/docs/a.png')
  })

  it('names no file for a URL or a relative source without a folder', () => {
    expect(localImagePath('https://example.com/a.png', '/docs')).toBeNull()
    expect(localImagePath('data:image/png;base64,AAAA', '/docs')).toBeNull()
    expect(localImagePath('a.png', null)).toBeNull()
  })

  it.each(['figs/a b.png', '/docs/figs/a.png', 'C:\\docs\\a.png', 'figs\\a.png'])(
    'is the file the canvas requests for %s',
    (src) => {
      const path = localImagePath(src, '/docs')!
      const requested = decodeURIComponent(new URL(resolveImageSrc(src, '/docs')).pathname)
      expect(requested.replace(/^\/(?=[a-zA-Z]:\/)/, '')).toBe(path)
    },
  )
})

describe('resolveServedImagePath (what the canvas shows is what the export reads)', () => {
  const cleanup: string[] = []
  afterEach(() => {
    for (const dir of cleanup.splice(0)) rmSync(dir, { recursive: true, force: true })
  })
  function folder(): string {
    const dir = realpathSync(mkdtempSync(join(tmpdir(), 'md-export-image-')))
    cleanup.push(dir)
    return dir
  }

  it('reads a picture authored by its absolute path inside the document folder', async () => {
    const dir = folder()
    mkdirSync(join(dir, 'figs'))
    writeFileSync(join(dir, 'figs', 'a.png'), 'png')
    const doc = join(dir, 'paper.md')
    const target = resolve(localImagePath(join(dir, 'figs', 'a.png'), dir)!)
    expect(await resolveServedImagePath(target, [doc], folder())).toBe(join(dir, 'figs', 'a.png'))
  })

  it('reads a picture in the vault from a note in another folder', async () => {
    const vault = folder()
    mkdirSync(join(vault, 'notes'))
    mkdirSync(join(vault, 'attachments'))
    writeFileSync(join(vault, 'attachments', 'a.png'), 'png')
    const doc = join(vault, 'notes', 'paper.md')
    const target = resolve(localImagePath('../attachments/a.png', join(vault, 'notes'))!)
    expect(await resolveServedImagePath(target, [doc], vault)).toBe(
      join(vault, 'attachments', 'a.png'),
    )
  })

  it('refuses a picture outside every open document folder and the vault', async () => {
    const dir = folder()
    const outside = folder()
    writeFileSync(join(outside, 'a.png'), 'png')
    const doc = join(dir, 'paper.md')
    expect(await resolveServedImagePath(join(outside, 'a.png'), [doc], folder())).toBeNull()
  })
})
