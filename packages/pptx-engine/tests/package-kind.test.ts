import { describe, it, expect } from 'vitest'
import { mkdtemp, readFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import {
  createBlankPptx,
  openPptx,
  packageKind,
  readPackageThumbnail,
  savePptx,
  saveTemplateToFile,
  setPackageKind,
} from '../src/index'

const TEMPLATE = 'application/vnd.openxmlformats-officedocument.presentationml.template.main+xml'
const PRESENTATION =
  'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml'
const CT = '[Content_Types].xml'
const types = (o: Awaited<ReturnType<typeof openPptx>>) =>
  o.archive.readText('[Content_Types].xml')!

describe('presentation and template packages', () => {
  it('a deck saved as a template declares the template type, and nothing else differs', async () => {
    const opened = await openPptx(await createBlankPptx())
    const before = types(opened)
    const dir = await mkdtemp(join(tmpdir(), 'package-kind-'))
    try {
      await saveTemplateToFile(opened, join(dir, 't.potx'))
      const template = await openPptx(await readFile(join(dir, 't.potx')))
      expect(packageKind(template.archive)).toBe('template')
      expect(types(template)).toBe(before.replace(PRESENTATION, TEMPLATE))
      expect(template.deck.slides.length).toBe(opened.deck.slides.length)
    } finally {
      await rm(dir, { recursive: true, force: true })
    }
  })

  it('a template takes the preview picture it is given, unless the deck already carries one', async () => {
    const opened = await openPptx(await createBlankPptx())
    const relsBefore = opened.archive.readText('_rels/.rels')
    const jpeg = Uint8Array.from([0xff, 0xd8, 0xff, 0xe0, 1, 2, 3, 0xff, 0xd9])
    const dir = await mkdtemp(join(tmpdir(), 'package-kind-'))
    try {
      expect(await readPackageThumbnail(await savePptx(opened))).toBeNull()
      await saveTemplateToFile(opened, join(dir, 't.potx'), jpeg)
      const bytes = await readFile(join(dir, 't.potx'))
      const picture = await readPackageThumbnail(bytes)
      expect(picture?.mime).toBe('image/jpeg')
      expect([...picture!.data]).toEqual([...jpeg])
      const template = await openPptx(bytes)
      expect(types(template)).toContain('<Default Extension="jpeg" ContentType="image/jpeg"/>')
      expect(template.archive.readText('_rels/.rels')).toContain(
        'relationships/metadata/thumbnail" Target="docProps/thumbnail.jpeg"',
      )
      // the open deck is untouched
      expect(opened.archive.readText('_rels/.rels')).toBe(relsBefore)
      expect(opened.archive.has('docProps/thumbnail.jpeg')).toBe(false)

      // a deck made from that template keeps the picture it came with
      const other = Uint8Array.from([0xff, 0xd8, 9, 9, 0xff, 0xd9])
      await saveTemplateToFile(template, join(dir, 'u.potx'), other)
      const kept = await readPackageThumbnail(await readFile(join(dir, 'u.potx')))
      expect([...kept!.data]).toEqual([...jpeg])
    } finally {
      await rm(dir, { recursive: true, force: true })
    }
  })

  it('the open deck stays a presentation while its template is being written', async () => {
    const opened = await openPptx(await createBlankPptx())
    const entry = opened.archive.entries.get(CT)
    const dir = await mkdtemp(join(tmpdir(), 'package-kind-'))
    try {
      let done = false
      const write = saveTemplateToFile(opened, join(dir, 't.potx')).finally(() => (done = true))
      let looks = 0
      do {
        // what an autosave or a history snapshot taken now would copy
        const snapshot = new Map(opened.archive.entries)
        expect(snapshot.get(CT)).toBe(entry)
        expect(Buffer.from(snapshot.get(CT)!).toString('utf8')).toContain(PRESENTATION)
        expect(packageKind(opened.archive)).toBe('presentation')
        looks++
        await new Promise((r) => setImmediate(r))
      } while (!done)
      await write
      expect(looks).toBeGreaterThan(1)
      expect(packageKind((await openPptx(await savePptx(opened))).archive)).toBe('presentation')
    } finally {
      await rm(dir, { recursive: true, force: true })
    }
  })

  it('a template opened as a new deck is a presentation again, byte for byte', async () => {
    const opened = await openPptx(await createBlankPptx())
    const before = types(opened)
    setPackageKind(opened.archive, 'template')
    const fromTemplate = await openPptx(await savePptx(opened))

    expect(setPackageKind(fromTemplate.archive, 'presentation')).toBe(true)
    const deck = await openPptx(await savePptx(fromTemplate))
    expect(packageKind(deck.archive)).toBe('presentation')
    expect(types(deck)).toBe(before)
  })
})
