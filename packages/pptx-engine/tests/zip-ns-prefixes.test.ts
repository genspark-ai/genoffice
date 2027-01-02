import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { PackageArchive } from '../src/index'
import { canonicalizeNsPrefixes } from '../src/xml-utils'

const P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const PKG = 'http://schemas.openxmlformats.org/package/2006/relationships'
const P159_A = 'http://schemas.microsoft.com/office/powerpoint/2015/09/main'
const P159_B = 'http://schemas.microsoft.com/office/powerpoint/2015/main'

// What Python's ElementTree writes back after editing presentation.xml.
const presentationNs0 =
  `<?xml version='1.0' encoding='utf-8'?>\n` +
  `<ns0:presentation xmlns:ns0="${P}" xmlns:ns1="${R}" saveSubsetFonts="1">` +
  `<ns0:sldIdLst><ns0:sldId id="256" ns1:id="rId7" /><ns0:sldId id="257" ns1:id="rId8" /></ns0:sldIdLst>` +
  `<ns0:sldSz cx="12192000" cy="6858000" type="screen4x3" /></ns0:presentation>`
const relsNs0 =
  `<?xml version='1.0' encoding='utf-8'?>\n` +
  `<ns0:Relationships xmlns:ns0="${PKG}">` +
  `<ns0:Relationship Id="rId7" Type="${R}/slide" Target="slides/slide1.xml" />` +
  `<ns0:Relationship Id="rId8" Type="${R}/slide" Target="slides/slide2.xml" />` +
  `</ns0:Relationships>`

describe('canonicalizeNsPrefixes', () => {
  it('renames ElementTree prefixes to the PowerPoint ones', () => {
    const out = canonicalizeNsPrefixes(presentationNs0)
    expect(out).toContain(`<p:presentation xmlns:p="${P}" xmlns:r="${R}"`)
    expect(out).toContain('<p:sldId id="256" r:id="rId7" />')
    expect(out).toContain('</p:presentation>')
    expect(out).not.toContain('ns0')
  })

  it('turns a prefixed package-relationships namespace back into the default one', () => {
    const out = canonicalizeNsPrefixes(relsNs0)
    expect(out).toContain(`<Relationships xmlns="${PKG}">`)
    expect(out).toContain('<Relationship Id="rId7"')
    expect(out).toContain('</Relationships>')
  })

  it('leaves canonical markup untouched and refuses a colliding rename', () => {
    const canonical = `<p:sld xmlns:p="${P}" xmlns:a="x"><p:cSld/></p:sld>`
    expect(canonicalizeNsPrefixes(canonical)).toBe(canonical)
    const colliding = `<ns0:sld xmlns:ns0="${P}" xmlns:p="urn:other"><ns0:cSld/></ns0:sld>`
    expect(canonicalizeNsPrefixes(colliding)).toBe(colliding)
    // Same-URI alias alongside an already-declared canonical prefix would emit duplicate xmlns:p.
    const sameUriAlias = `<p:sld xmlns:p="${P}" xmlns:ns0="${P}"><ns0:cSld/></p:sld>`
    expect(canonicalizeNsPrefixes(sameUriAlias)).toBe(sameUriAlias)
    const defaultAlias = `<Relationships xmlns="${PKG}" xmlns:ns0="${PKG}"><ns0:Relationship/></Relationships>`
    expect(canonicalizeNsPrefixes(defaultAlias)).toBe(defaultAlias)
    // Two distinct URIs mapped to the same canonical prefix ('p159') would collide on xmlns:p159.
    const twoToOne = `<ns0:sld xmlns:ns0="${P159_A}" xmlns:ns1="${P159_B}"><ns0:a/><ns1:b/></ns0:sld>`
    expect(canonicalizeNsPrefixes(twoToOne)).toBe(twoToOne)
  })

  it('does not rewrite prefix-like text inside text nodes, comments, CDATA, or attribute values', () => {
    const slide =
      `<ns0:sld xmlns:ns0="${P}" xmlns:ns1="${A}">` +
      `<!-- ns0:comment -->` +
      `<ns0:cSld name="note ns0:title > xmlns:p='urn:fake'"><ns1:t>See ns0:summary <![CDATA[ns0:raw]]> and ns1:note</ns1:t></ns0:cSld>` +
      `</ns0:sld>`
    const out = canonicalizeNsPrefixes(slide)
    expect(out).toBe(
      `<p:sld xmlns:p="${P}" xmlns:a="${A}">` +
        `<!-- ns0:comment -->` +
        `<p:cSld name="note ns0:title > xmlns:p='urn:fake'"><a:t>See ns0:summary <![CDATA[ns0:raw]]> and ns1:note</a:t></p:cSld>` +
        `</p:sld>`,
    )
  })

  it('refuses rewrites that collide via whitespace around =, descendant shadowing, or default-ns edge cases', () => {
    // Fake xmlns inside an attribute value must not trigger canonicalization of an unrelated prefix.
    const fakeAttr = `<ns0:sld xmlns:ns0="urn:custom" desc="xmlns:ns0='${P}'"><ns0:cSld/></ns0:sld>`
    expect(canonicalizeNsPrefixes(fakeAttr)).toBe(fakeAttr)
    // Whitespace around `=` in xmlns declaration is valid XML and must still detect collision.
    const spacedCollision = `<ns0:sld xmlns:ns0="${P}" xmlns:p = "urn:other"><ns0:cSld/></ns0:sld>`
    expect(canonicalizeNsPrefixes(spacedCollision)).toBe(spacedCollision)
    // Descendant re-binding the target prefix to a different URI must abort atomically.
    const childShadow = `<ns0:sld xmlns:ns0="${P}"><ns0:cSld xmlns:p="urn:other"><p:x/></ns0:cSld></ns0:sld>`
    expect(canonicalizeNsPrefixes(childShadow)).toBe(childShadow)
    // Turning a prefix into the default namespace cannot strip a prefixed attribute or capture unprefixed elements.
    const prefixedAttr = `<ns0:Relationships xmlns:ns0="${PKG}"><ns0:Relationship Id="rId1" ns0:Id="extra"/></ns0:Relationships>`
    expect(canonicalizeNsPrefixes(prefixedAttr)).toBe(prefixedAttr)
    const unprefixedChild = `<ns0:Relationships xmlns:ns0="${PKG}"><ns0:Relationship Id="rId1"/><ext/></ns0:Relationships>`
    expect(canonicalizeNsPrefixes(unprefixedChild)).toBe(unprefixedChild)
    // Truncated/unclosed trailing constructs must return the input untouched instead of a partial rewrite.
    const truncated = `<ns0:sld xmlns:ns0="${P}"><ns0:cSld/><!-- unclosed`
    expect(canonicalizeNsPrefixes(truncated)).toBe(truncated)
  })
})

describe('PackageArchive with non-canonical prefixes', () => {
  it('reads the slide list from an ElementTree-serialized presentation', async () => {
    const zip = new JSZip()
    zip.file('ppt/presentation.xml', presentationNs0)
    zip.file('ppt/_rels/presentation.xml.rels', relsNs0)
    zip.file('ppt/slides/slide1.xml', `<p:sld xmlns:p="${P}"/>`)
    zip.file('ppt/slides/slide2.xml', `<p:sld xmlns:p="${P}"/>`)
    const archive = await PackageArchive.open(await zip.generateAsync({ type: 'uint8array' }))
    const { size, slidePaths } = archive.readPresentation()
    expect(size).toEqual({ cx: 12192000, cy: 6858000 })
    expect(slidePaths).toEqual(['ppt/slides/slide1.xml', 'ppt/slides/slide2.xml'])
    expect(archive.readText('ppt/slides/slide1.xml')).toBe(`<p:sld xmlns:p="${P}"/>`)
  })
})
