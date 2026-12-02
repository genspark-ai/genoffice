import { describe, it, expect } from 'vitest'
import {
  createBlankPptx,
  openPptx,
  readSlideTransitionSoundBytes,
  readSlideTransitionSoundXml,
  savePptx,
} from '@genoffice/pptx-engine'
import { runTxn } from '../src/ops/executor'
import '../src/ops/index'

const WAV = Buffer.from('RIFF\x04\x00\x00\x00WAVE', 'latin1')
const target = { slide: 0 }
const sound = (opened: Awaited<ReturnType<typeof openPptx>>) =>
  readSlideTransitionSoundXml(opened.deck.slides[0]!.bodySuffix)

describe('setTransitionSound', () => {
  it('embeds a WAV, keeps it through a change of transition, and stops or clears it', async () => {
    const opened = await openPptx(await createBlankPptx())
    const file = { name: 'ding.wav', wavBase64: WAV.toString('base64') }
    const notWav = { name: 'x.mp3', wavBase64: Buffer.from('ID3').toString('base64') }
    expect(
      runTxn(opened, { ops: [{ op: 'setTransitionSound', target, sound: notWav }] }).applied,
    ).toBe(false)
    expect(
      runTxn(opened, { ops: [{ op: 'setTransitionSound', target, sound: 'none' }] }).applied,
    ).toBe(false)

    expect(
      runTxn(opened, { ops: [{ op: 'setTransitionSound', target, sound: file }] }).applied,
    ).toBe(true)
    expect(runTxn(opened, { ops: [{ op: 'setTransition', target, kind: 'push' }] }).applied).toBe(
      true,
    )
    const reopened = await openPptx(await savePptx(opened))
    expect(sound(reopened)).toMatchObject({ kind: 'file', name: 'ding.wav' })
    expect(Buffer.from(readSlideTransitionSoundBytes(reopened, 0)!)).toEqual(WAV)

    expect(
      runTxn(reopened, { ops: [{ op: 'setTransitionSound', target, loop: true }] }).applied,
    ).toBe(true)
    expect(sound(reopened)).toMatchObject({ kind: 'file', loop: true })
    expect(
      runTxn(reopened, { ops: [{ op: 'setTransitionSound', target, loop: true }] }).applied,
    ).toBe(false)
    expect(
      runTxn(reopened, { ops: [{ op: 'setTransitionSound', target, sound: 'stop' }] }).applied,
    ).toBe(true)
    expect(sound(reopened)).toEqual({ kind: 'stop' })
    expect(
      runTxn(reopened, { ops: [{ op: 'setTransitionSound', target, sound: 'none' }] }).applied,
    ).toBe(true)
    expect(sound(reopened)).toEqual({ kind: 'none' })
  })
})
