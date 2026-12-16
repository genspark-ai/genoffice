import { join, sep } from 'node:path'
import { describe, expect, it } from 'vitest'
import { assetPath, siteOf, siteUrl } from '../src/main/assets'

const root = join(sep, 'app', 'docs')

describe('the genoffice: scheme', () => {
  it('names each site by its host', () => {
    expect(siteUrl('docs')).toBe('genoffice://docs/index.html')
    expect(siteOf('genoffice://sheets/assets/x.js')).toBe('sheets')
    expect(siteOf('genoffice://elsewhere/index.html')).toBeNull()
    expect(siteOf('https://docs/index.html')).toBeNull()
    expect(siteOf('not a url')).toBeNull()
  })

  it('maps a request to a file under the site’s root', () => {
    expect(assetPath(root, 'genoffice://docs/')).toBe(join(root, 'index.html'))
    expect(assetPath(root, 'genoffice://docs/assets/a%20b.js?v=1')).toBe(
      join(root, 'assets', 'a b.js'),
    )
  })

  it('never leaves the root', () => {
    for (const url of [
      'genoffice://docs/../secret',
      'genoffice://docs/%2e%2e/secret',
      'genoffice://docs/assets/%2e%2e/%2e%2e/secret',
      'genoffice://docs/a%5C..%5C..%5Csecret',
      'genoffice://docs/a%00.js',
    ]) {
      const file = assetPath(root, url)
      expect(file === null || file.startsWith(root + sep), url).toBe(true)
    }
    expect(assetPath(root, 'genoffice://docs/a%00.js')).toBeNull()
    expect(assetPath(root, 'genoffice://docs/%E0%A4%A')).toBeNull()
  })
})
