import { existsSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, describe, expect, it } from 'vitest'
import { buildPreviewDocument } from '../src/main/preview-document'
import { ASSET_MANIFEST_FILENAME, reconcileOwnedAssets } from '../src/main/asset-lifecycle'

const tempDirs: string[] = []

afterEach(() => {
  while (tempDirs.length > 0) {
    rmSync(tempDirs.pop()!, { recursive: true, force: true })
  }
})

function makeTempDir(): string {
  const dir = mkdtempSync(join(tmpdir(), 'html-main-perf-'))
  tempDirs.push(dir)
  return dir
}

describe('HTML main-process preview & asset lifecycle optimizations', () => {
  it('injects <base> properly via single-pass scanner in buildPreviewDocument', () => {
    const withHead =
      '<!doctype html><html><head><title>T</title></head><body><p>Hi</p></body></html>'
    const outHead = buildPreviewDocument(withHead, 'html-asset://doc/')
    expect(outHead).toContain('<base href="html-asset://doc/">')
    expect(outHead.indexOf('<base href')).toBeGreaterThan(outHead.indexOf('<head>'))
    expect(outHead.indexOf('<base href')).toBeLessThan(outHead.indexOf('<title>'))

    const existingBase =
      '<html><head><base href="https://example.com/"><title>T</title></head><body></body></html>'
    const outExistingBase = buildPreviewDocument(existingBase, 'html-asset://doc/')
    expect(outExistingBase).not.toContain('html-asset://doc/')
    expect(outExistingBase).toContain('<base href="https://example.com/">')

    const noHead = '<p>Fragment</p>'
    const outNoHead = buildPreviewDocument(noHead, 'html-asset://doc/')
    expect(outNoHead.startsWith('<base href="html-asset://doc/">')).toBe(true)
  })

  it('skips manifest work and writes on empty reconcileOwnedAssets', async () => {
    const dir = makeTempDir()
    const docPath = join(dir, 'doc.html')
    writeFileSync(docPath, '<p>no images</p>', 'utf8')

    const res = await reconcileOwnedAssets(docPath, [])
    expect(res.errors).toEqual([])
    expect(res.deleted).toEqual([])
    expect(existsSync(join(dir, ASSET_MANIFEST_FILENAME))).toBe(false)
  })
})
