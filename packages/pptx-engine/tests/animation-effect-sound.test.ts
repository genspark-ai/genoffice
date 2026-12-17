/**
 * The sound an effect plays as it starts (`<p:audio>` … `<p:sndTgt r:embed>` inside the
 * effect): kept with the effect, and still tied to it after the list is written again.
 */
import { describe, it, expect } from 'vitest'
import {
  animEffectSound,
  buildTimingXml,
  createBlankPptx,
  openPptx,
  readSlideSoundBytes,
  readSlideTimingXml,
  type SlideAnimation,
} from '../src/index'

const fade = (spid: number): SlideAnimation => ({
  spid,
  effect: 'fade',
  trigger: 'onClick',
  durationMs: 500,
  delayMs: 0,
})
const body = (timing: string): string => `</p:cSld>${timing}</p:sld>`

/** The effect node's id and the id its sound waits on, for each effect that has a sound */
const soundTies = (xml: string): Array<[string, string]> =>
  [...xml.matchAll(/<p:cTn id="(\d+)"[^>]*\bpresetClass=[\s\S]*?<\/p:par>/g)].flatMap((m) => {
    const waits = /<p:audio>[\s\S]*?<p:tn val="(\d+)"\/>/.exec(m[0])?.[1]
    return waits ? [[m[1]!, waits] as [string, string]] : []
  })

/** `fade` on shape 5 with a sound, the way an effect holds one among its behaviours */
function withSound(): string {
  const xml = buildTimingXml([fade(4), fade(5)])
  const node = /<p:cTn id="(\d+)"[^>]*\bpresetClass=[^>]*>(?=[\s\S]*?spid="5")/g
  let id = ''
  for (const m of xml.matchAll(node)) id = m[1]!
  const audio =
    `<p:audio><p:cMediaNode><p:cTn id="99"><p:stCondLst><p:cond evt="begin" delay="0"><p:tn val="${id}"/></p:cond></p:stCondLst>` +
    '<p:endCondLst><p:cond evt="onStopAudio" delay="0"/></p:endCondLst></p:cTn>' +
    '<p:tgtEl><p:sndTgt r:embed="rId7" name="click.wav"/></p:tgtEl></p:cMediaNode></p:audio>'
  const at = xml.lastIndexOf('</p:animEffect>') + '</p:animEffect>'.length
  return xml.slice(0, at) + audio + xml.slice(at)
}

describe('the sound of an effect', () => {
  it('is read with the effect it is on, and only that one', () => {
    const read = readSlideTimingXml(body(withSound()))
    expect(read.map((a) => [a.spid, a.effect, animEffectSound(a.presetXml)])).toEqual([
      [4, 'fade', null],
      [5, 'fade', 'rId7'],
    ])
  })

  it('still waits on its own effect when the list is written in another order', () => {
    const original = withSound()
    expect(soundTies(original)).toHaveLength(1)
    const [first, second] = readSlideTimingXml(body(original))
    const again = buildTimingXml([second!, first!, fade(6)])
    const ties = soundTies(again)
    expect(ties).toHaveLength(1)
    expect(ties[0]![1]).toBe(ties[0]![0])
    expect(ties[0]![0]).not.toBe(soundTies(original)[0]![0])
    expect(readSlideTimingXml(body(again)).map((a) => animEffectSound(a.presetXml))).toEqual([
      'rId7',
      null,
      null,
    ])
  })

  it('is the bytes of the audio part the slide relates to, and of no other part', async () => {
    const opened = await openPptx(await createBlankPptx())
    const slide = opened.deck.slides[0]!
    const rels = `${slide.path.replace(/([^/]+)$/, '_rels/$1')}.rels`
    const wav = new Uint8Array([82, 73, 70, 70, 1, 2, 3])
    opened.archive.entries.set('ppt/media/click.wav', wav)
    opened.archive.entries.set(
      rels,
      new TextEncoder().encode(
        opened.archive
          .readText(rels)!
          .replace(
            '</Relationships>',
            '<Relationship Id="rId7" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/audio" Target="../media/click.wav"/></Relationships>',
          ),
      ),
    )
    expect(readSlideSoundBytes(opened, 0, 'rId7')).toEqual({ bytes: wav, ext: 'wav' })
    const layout = [...opened.archive.readRels(slide.path).values()].find((r) =>
      r.type.endsWith('/slideLayout'),
    )!
    expect(readSlideSoundBytes(opened, 0, layout.id)).toBeNull()
    expect(readSlideSoundBytes(opened, 0, 'rId404')).toBeNull()
  })
})
