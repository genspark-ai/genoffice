import { describe, it, expect } from 'vitest'
import {
  addElement,
  createBlankPptx,
  openPptx,
  patchSlideXml,
  reparseDeck,
  savePptx,
} from '@genoffice/pptx-engine'
import { runTxn } from '../src/ops/executor'
import '../src/ops/index'

async function deckWithFont(family: string) {
  const opened = await openPptx(await createBlankPptx())
  addElement(opened.deck.slides[0]!, {
    kind: 'textbox',
    offset: { x: 0, y: 0, cx: 1828800, cy: 914400 },
    paragraphs: [
      {
        runs: [
          { text: 'Hello ', fontFamily: family },
          { text: 'world', fontFamily: 'Verdana' },
        ],
      },
    ],
  })
  return opened
}

const faces = (xml: string, tag: string) =>
  [...xml.matchAll(new RegExp(`<a:${tag} typeface="([^"]*)"`, 'g'))].map((m) => m[1])

describe('replaceFont', () => {
  it('rewrites the Latin and East Asian face of the runs that use the font, unsaved ones too', async () => {
    const opened = await deckWithFont('Georgia')
    const before = patchSlideXml(opened.deck.slides[0]!)
    expect(faces(before, 'latin')).toEqual(['Georgia', 'Verdana'])

    const r = runTxn(opened, { ops: [{ op: 'replaceFont', from: 'Georgia', to: 'Arial' }] })
    expect(r.applied).toBe(true)
    expect(r.records![0]!.after).toMatchObject({ changedSlides: [0] })

    const reopened = await openPptx(await savePptx(reparseDeck(opened)))
    const after = patchSlideXml(reopened.deck.slides[0]!)
    expect(faces(after, 'latin')).toEqual(['Arial', 'Verdana'])
    expect(faces(after, 'ea')).toEqual(
      faces(before, 'ea').map((f) => (f === 'Georgia' ? 'Arial' : f)),
    )
    // the only difference is the face name
    expect(after.replaceAll('Arial', 'Georgia')).toBe(before)
  })

  it('refuses a font nothing uses, and the same font twice', async () => {
    const opened = await deckWithFont('Georgia')
    const missing = runTxn(opened, { ops: [{ op: 'replaceFont', from: 'Nope Sans', to: 'Arial' }] })
    expect(missing.applied).toBe(false)
    expect(missing.failures![0]!.error).toContain('nothing in the deck uses "Nope Sans"')
    const same = runTxn(opened, { ops: [{ op: 'replaceFont', from: 'Georgia', to: 'Georgia' }] })
    expect(same.applied).toBe(false)
  })
})
