// @vitest-environment node
import { readFileSync } from 'node:fs'
import { resolve } from 'node:path'
import { describe, expect, it } from 'vitest'
import { tableOffset } from '../src/main/font-cmap'
import { variationFor } from '../src/main/font-instance'
import { subsetTtf } from '../src/main/font-subset'

/** A variable face shipped in the repo: wght 200–800 plus wdth and slnt axes */
const vf = readFileSync(resolve(__dirname, '../../docs/src/renderer/fonts/MonaspaceNeon-VF.ttf'))
const staticFace = readFileSync(
  resolve(__dirname, '../../../packages/ui/src/fonts/Carlito-Regular.ttf'),
)

const pinned = (ps: string) =>
  Object.fromEntries((variationFor(vf, ps) ?? []).map((p) => [p.tag, p.value]))

const weightClass = (font: Buffer) => font.readUInt16BE(tableOffset(font, 'OS/2') + 4)

describe('variationFor', () => {
  it('has nothing to pin on a static face', () => {
    expect(variationFor(staticFace, 'Carlito-Bold')).toBeNull()
  })

  it('reads the weight from the PostScript name, semibold before bold', () => {
    expect(pinned('MonaspaceNeon-SemiBold').wght).toBe(600)
    expect(pinned('XYZABC+MonaspaceNeon-Bold').wght).toBe(700)
    expect(pinned('MonaspaceNeon-ExtraLight').wght).toBe(200)
    expect(pinned('MonaspaceNeon-Medium').wght).toBe(500)
  })

  it('takes a named instance by its PostScript name', () => {
    // The fixture's instances are named MonaspaceNeonVar-*: an exact hit on the record
    expect(pinned('MonaspaceNeonVar-SemiBold').wght).toBe(600)
    expect(pinned('ABCDEF+MonaspaceNeonVar-ExtraLight').wght).toBe(200)
  })

  it('reads whole style words after the family, split at case changes', () => {
    expect(pinned('MonaspaceNeon-SemiBoldItalic').wght).toBe(600)
    expect(pinned('MonaspaceNeon-SemiBoldItalic').slnt).toBeLessThan(0)
    // "Something" holds "thin", and a family may hold "Light": neither is a weight
    expect(pinned('MonaspaceNeon-Something').wght).toBe(400)
    expect(pinned('SpotlightSans-Bold').wght).toBe(700)
    expect(pinned('Spotlight').wght).toBe(400)
  })

  it('draws a name without a weight word at Regular, not at the face default', () => {
    expect(pinned('MonaspaceNeon').wght).toBe(400)
    expect(pinned('MonaspaceNeon-Regular').wght).toBe(400)
  })

  it('clamps to the axis and leans an italic name to the slant end', () => {
    expect(pinned('MonaspaceNeon-Black').wght).toBe(800)
    const italic = pinned('MonaspaceNeon-BoldItalic')
    expect(italic.wght).toBe(700)
    expect(italic.slnt).toBeLessThan(0)
    expect(pinned('MonaspaceNeon-Bold').slnt).toBe(0)
  })

  it('pins every axis, so the embedded face is static', () => {
    const tags = (variationFor(vf, 'MonaspaceNeon-SemiBold') ?? []).map((p) => p.tag)
    expect(tags).toEqual(expect.arrayContaining(['wght', 'wdth', 'slnt']))
  })
})

describe('subsetTtf with pinned axes', () => {
  it('embeds the named weight as a static face', async () => {
    const semi = await subsetTtf(vf, 'Hello', variationFor(vf, 'MonaspaceNeon-SemiBold'))
    expect(tableOffset(semi, 'fvar')).toBe(-1)
    expect(tableOffset(semi, 'gvar')).toBe(-1)
    expect(weightClass(semi)).toBe(600)
    const regular = await subsetTtf(vf, 'Hello', variationFor(vf, 'MonaspaceNeon-Regular'))
    expect(weightClass(regular)).toBe(400)
    // Different outlines, not just a relabelled header
    const glyf = (f: Buffer) => {
      const at = tableOffset(f, 'glyf')
      return f.subarray(at, at + 200).toString('hex')
    }
    expect(glyf(semi)).not.toBe(glyf(regular))
  })

  it('leaves a subset without pins as before', async () => {
    const plain = await subsetTtf(vf, 'Hello')
    expect(tableOffset(plain, 'fvar')).toBeGreaterThan(0)
  })
})
