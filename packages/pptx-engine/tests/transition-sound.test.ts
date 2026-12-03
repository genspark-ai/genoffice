import { describe, it, expect } from 'vitest'
import {
  createBlankPptx,
  openPptx,
  readSlideTransitionSoundBytes,
  readSlideTransitionSoundXml,
  savePptx,
  setSlideTransition,
  setSlideTransitionSound,
  setSlideTransitionSoundLoop,
} from '../src/index'
import {
  copySlideTransitionXml,
  patchSlideTransitionSoundXml,
  patchSlideTransitionXml,
} from '../src/generate'

const P14 = 'xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main"'
const SND = '<p:sndAc><p:stSnd><p:snd r:embed="rId2" name="applause.wav"/></p:stSnd></p:sndAc>'
// as PowerPoint saves a Fade with a sound
const FADE_WITH_SOUND =
  '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
  `<mc:Choice ${P14} Requires="p14"><p:transition spd="slow" p14:dur="2000"><p:fade/>${SND}</p:transition></mc:Choice>` +
  `<mc:Fallback><p:transition spd="slow"><p:fade/>${SND}</p:transition></mc:Fallback></mc:AlternateContent>`
const body = (transition: string) =>
  `<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>${transition}</p:sld>`

describe('transition sound', () => {
  it('reads the sound, its loop and "stop previous sound" as PowerPoint writes them', () => {
    expect(readSlideTransitionSoundXml(body(FADE_WITH_SOUND))).toEqual({
      kind: 'file',
      name: 'applause.wav',
      loop: false,
      rId: 'rId2',
    })
    const looped = body(
      '<p:transition spd="slow"><p:sndAc><p:stSnd loop="1"><p:snd r:embed="rId7" name="a &amp; b.wav"/></p:stSnd></p:sndAc></p:transition>',
    )
    expect(readSlideTransitionSoundXml(looped)).toEqual({
      kind: 'file',
      name: 'a & b.wav',
      loop: true,
      rId: 'rId7',
    })
    expect(
      readSlideTransitionSoundXml(
        body('<p:transition><p:sndAc><p:endSnd/></p:sndAc></p:transition>'),
      ),
    ).toEqual({ kind: 'stop' })
    expect(readSlideTransitionSoundXml(body('<p:transition><p:fade/></p:transition>'))).toEqual({
      kind: 'none',
    })
  })

  it('another transition kind, or none, keeps the sound the slide had', () => {
    const pushed = patchSlideTransitionXml(body(FADE_WITH_SOUND), 'push')
    expect(pushed).toContain(`<p:push dir="u"/>${SND}</p:transition>`)
    expect(pushed).not.toContain('<p:fade/>')
    const morph = patchSlideTransitionXml(body(FADE_WITH_SOUND), 'morph')
    expect(morph.match(/<p:sndAc>/g)).toHaveLength(2)
    const none = patchSlideTransitionXml(body(FADE_WITH_SOUND), 'none')
    expect(none).toContain(`<p:transition>${SND}</p:transition>`)
    expect(readSlideTransitionSoundXml(none)).toMatchObject({ kind: 'file', rId: 'rId2' })
  })

  it('goes into both halves of the transition, ahead of an extension list; removed, it leaves the effect', () => {
    const stop = '<p:sndAc><p:endSnd/></p:sndAc>'
    const out = patchSlideTransitionSoundXml(body(FADE_WITH_SOUND), stop)
    expect(out.match(/<p:fade\/><p:sndAc><p:endSnd\/><\/p:sndAc><\/p:transition>/g)).toHaveLength(2)
    expect(out).not.toContain('applause')
    const ext = body('<p:transition><p:fade/><p:extLst><p:ext uri="x"/></p:extLst></p:transition>')
    expect(patchSlideTransitionSoundXml(ext, stop)).toContain(`<p:fade/>${stop}<p:extLst>`)
    const cleared = patchSlideTransitionSoundXml(body(FADE_WITH_SOUND), null)
    expect(cleared).not.toContain('sndAc')
    expect(cleared.match(/<p:fade\/><\/p:transition>/g)).toHaveLength(2)
    // a slide with nothing but the sound loses the whole transition; a timed advance stays
    expect(patchSlideTransitionSoundXml(body(`<p:transition>${SND}</p:transition>`), null)).toBe(
      body(''),
    )
    expect(
      patchSlideTransitionSoundXml(body(`<p:transition advTm="3000">${SND}</p:transition>`), null),
    ).toBe(body('<p:transition advTm="3000"/>'))
    expect(patchSlideTransitionSoundXml(body(''), stop)).toBe(
      body(`<p:transition>${stop}</p:transition>`),
    )
  })

  it('a transition given to another slide leaves that slide its own sound', () => {
    const own = '<p:sndAc><p:stSnd><p:snd r:embed="rId9" name="own.wav"/></p:stSnd></p:sndAc>'
    const to = body(`<p:transition><p:wipe/>${own}</p:transition>`)
    const out = copySlideTransitionXml(body(FADE_WITH_SOUND), to)
    expect(out).not.toContain('applause')
    expect(out.match(/own\.wav/g)).toHaveLength(2)
    expect(copySlideTransitionXml(body(FADE_WITH_SOUND), body(''))).not.toContain('sndAc')
  })

  it('embeds a picked WAV as an audio part of the slide and reads it back after a save', async () => {
    const opened = await openPptx(await createBlankPptx())
    const wav = new Uint8Array([82, 73, 70, 70, 1, 2, 3, 4])
    expect(setSlideTransitionSound(opened, 0, { kind: 'none' })).toBe(false)
    expect(
      setSlideTransitionSound(opened, 0, { kind: 'file', name: 'ding "1".wav', bytes: wav }),
    ).toBe(true)
    setSlideTransition(opened.deck.slides[0]!, 'fade')
    const reopened = await openPptx(await savePptx(opened))
    const slide = reopened.deck.slides[0]!
    expect(readSlideTransitionSoundXml(slide.bodySuffix)).toMatchObject({
      kind: 'file',
      name: 'ding "1".wav',
      loop: false,
    })
    expect(slide.bodySuffix).toContain('<p:fade/><p:sndAc>')
    expect([...readSlideTransitionSoundBytes(reopened, 0)!]).toEqual([...wav])
    expect(reopened.archive.readText('[Content_Types].xml')).toContain(
      '<Default Extension="wav" ContentType="audio/x-wav"/>',
    )
    const rels = reopened.archive.readText(slide.path.replace('slides/', 'slides/_rels/') + '.rels')
    expect(rels).toMatch(/relationships\/audio" Target="\.\.\/media\/audio\d+\.wav"/)

    expect(setSlideTransitionSound(reopened, 0, { kind: 'stop' })).toBe(true)
    expect(readSlideTransitionSoundXml(slide.bodySuffix)).toEqual({ kind: 'stop' })
    expect(readSlideTransitionSoundBytes(reopened, 0)).toBeNull()
    expect(setSlideTransitionSound(reopened, 0, { kind: 'none' })).toBe(true)
    expect(slide.bodySuffix).not.toContain('sndAc')
  })

  it('Loop Until Next Sound is written on the sound the slide has, in both halves', () => {
    const slide = {
      bodySuffix: body(FADE_WITH_SOUND),
      structureDirty: false,
    } as never as Parameters<typeof setSlideTransitionSoundLoop>[0]
    expect(setSlideTransitionSoundLoop(slide, false)).toBe(false)
    expect(setSlideTransitionSoundLoop(slide, true)).toBe(true)
    expect(slide.bodySuffix.match(/<p:stSnd loop="1"><p:snd r:embed="rId2"/g)).toHaveLength(2)
    expect(readSlideTransitionSoundXml(slide.bodySuffix)).toMatchObject({ loop: true })
    expect(setSlideTransitionSoundLoop(slide, false)).toBe(true)
    expect(slide.bodySuffix).toBe(body(FADE_WITH_SOUND))
    const silent = { bodySuffix: body('<p:transition><p:fade/></p:transition>') } as typeof slide
    expect(setSlideTransitionSoundLoop(silent, true)).toBe(false)
  })

  it('a replaced or removed sound takes its relationship and its part with it', async () => {
    const opened = await openPptx(await createBlankPptx())
    const relsPath = opened.deck.slides[0]!.path.replace('slides/', 'slides/_rels/') + '.rels'
    const audio = () =>
      [...opened.archive.entries.keys()].filter((path) => /^ppt\/media\/audio\d+\.wav$/.test(path))
    const audioRels = () =>
      (opened.archive.readText(relsPath) ?? '').match(/relationships\/audio"/g)?.length ?? 0

    setSlideTransitionSound(opened, 0, { kind: 'file', name: 'a.wav', bytes: new Uint8Array([1]) })
    const first = audio()
    expect(first).toHaveLength(1)
    setSlideTransitionSound(opened, 0, { kind: 'file', name: 'b.wav', bytes: new Uint8Array([2]) })
    expect(audio()).toHaveLength(1)
    expect(audio()).not.toEqual(first)
    expect(audioRels()).toBe(1)

    setSlideTransitionSound(opened, 0, { kind: 'none' })
    expect(audio()).toEqual([])
    expect(audioRels()).toBe(0)

    setSlideTransitionSound(opened, 0, { kind: 'file', name: 'c.wav', bytes: new Uint8Array([3]) })
    setSlideTransitionSound(opened, 0, { kind: 'stop' })
    expect(audio()).toEqual([])
    expect(audioRels()).toBe(0)
    // the package still opens and saves
    const reopened = await openPptx(await savePptx(opened))
    expect(readSlideTransitionSoundXml(reopened.deck.slides[0]!.bodySuffix)).toEqual({
      kind: 'stop',
    })
  })
})
