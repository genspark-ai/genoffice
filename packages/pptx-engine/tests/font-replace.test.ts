import { describe, it, expect } from 'vitest'
import { readFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { dirname, join } from 'node:path'
import {
  commitSaved,
  listReplaceableFonts,
  openPptx,
  patchSlideXml,
  replaceFontInArchive,
  replaceFontInXml,
  reparseDeck,
} from '../src/index'

const here = dirname(fileURLToPath(import.meta.url))
const fx = (name: string) => readFileSync(join(here, 'fixtures', name))

const RUN =
  '<a:r><a:rPr lang="en-US" b="1">' +
  '<a:latin typeface="Old &amp; Sans" panose="020B0604020202020204" pitchFamily="34" charset="0"/>' +
  '<a:ea typeface="Old &amp; Sans"/><a:cs typeface="Other Font"/><a:sym typeface="+mn-lt"/>' +
  '</a:rPr><a:t>typeface="Old &amp; Sans"</a:t></a:r>'

describe('Replace Fonts', () => {
  it('rewrites the Latin and East Asian faces of a run and nothing else', () => {
    expect(replaceFontInXml(RUN, 'Old & Sans', 'New "Serif"')).toBe(
      '<a:r><a:rPr lang="en-US" b="1">' +
        '<a:latin typeface="New &quot;Serif&quot;"/>' +
        '<a:ea typeface="New &quot;Serif&quot;"/><a:cs typeface="Other Font"/><a:sym typeface="+mn-lt"/>' +
        '</a:rPr><a:t>typeface="Old &amp; Sans"</a:t></a:r>',
    )
  })

  it('leaves XML that does not use the font byte for byte', () => {
    expect(replaceFontInXml(RUN, 'Old', 'New')).toBe(RUN)
  })

  it('lists the theme fonts and the explicit ones, not the theme references', async () => {
    const opened = await openPptx(fx('01_standard_business.pptx'))
    const slides = opened.deck.slides.map(patchSlideXml)
    expect(listReplaceableFonts(opened, slides)).toEqual(['Calibri'])
    expect(listReplaceableFonts(opened, [...slides, RUN])).toEqual([
      'Calibri',
      'Old & Sans',
      'Other Font',
    ])
  })

  it('rewrites the theme heading and body fonts where nothing else names the font', async () => {
    const opened = await openPptx(fx('01_standard_business.pptx'))
    commitSaved(opened)
    const before = new Map([...opened.archive.entries].map(([path, bytes]) => [path, bytes]))
    const r = replaceFontInArchive(opened, 'Calibri', 'Arial')
    expect(r.themes).toBeGreaterThan(0)
    const changed = [...opened.archive.entries.keys()].filter(
      (path) =>
        !Buffer.from(before.get(path)!).equals(Buffer.from(opened.archive.entries.get(path)!)),
    )
    expect(changed.every((path) => /^ppt\/(theme|slides)\//.test(path))).toBe(true)
    const reparsed = reparseDeck(opened)
    expect(listReplaceableFonts(reparsed, reparsed.deck.slides.map(patchSlideXml))).toEqual([
      'Arial',
    ])
    expect(replaceFontInArchive(reparsed, 'Calibri', 'Arial')).toEqual({
      changedSlides: [],
      themes: 0,
      otherParts: 0,
    })
  })

  it('reaches layouts, masters, notes, the notes and handout masters, charts and SmartArt', async () => {
    const opened = await openPptx(fx('01_standard_business.pptx'))
    commitSaved(opened)
    const { entries } = opened.archive
    const layout = [...entries.keys()].find((path) => path.startsWith('ppt/slideLayouts/'))!
    const master = [...entries.keys()].find((path) => path.startsWith('ppt/slideMasters/'))!
    const inject = (path: string) => {
      const xml = opened.archive.readText(path) ?? '<p:x><a:endParaRPr/></p:x>'
      const at = xml.lastIndexOf('</')
      entries.set(path, Buffer.from(xml.slice(0, at) + RUN + xml.slice(at), 'utf8'))
    }
    const parts = [
      layout,
      master,
      'ppt/notesSlides/notesSlide1.xml',
      'ppt/notesMasters/notesMaster1.xml',
      'ppt/handoutMasters/handoutMaster1.xml',
      'ppt/charts/chart1.xml',
      'ppt/diagrams/data1.xml',
    ]
    parts.forEach(inject)
    const slides = opened.deck.slides.map(patchSlideXml)
    expect(listReplaceableFonts(opened, slides)).toContain('Old & Sans')

    const r = replaceFontInArchive(opened, 'Old & Sans', 'Arial')
    expect(r).toEqual({ changedSlides: [], themes: 0, otherParts: parts.length })
    for (const path of parts) {
      const xml = opened.archive.readText(path)!
      expect(xml).toContain('<a:latin typeface="Arial"/><a:ea typeface="Arial"/>')
      expect(xml).toContain('<a:cs typeface="Other Font"/>')
    }
    expect(listReplaceableFonts(opened, slides)).not.toContain('Old & Sans')
  })
})
