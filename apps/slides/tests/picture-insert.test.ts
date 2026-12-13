import { describe, expect, it } from 'vitest'
import { fittedPictureFrame } from '../src/renderer/picture-insert'

const slide = { widthPx: 1280, heightPx: 720, scale: 1 }

describe('fittedPictureFrame', () => {
  it('centers a picture smaller than the slide at its own size', () => {
    expect(fittedPictureFrame({ width: 400, height: 200 }, slide)).toEqual({
      x: 440,
      y: 260,
      w: 400,
      h: 200,
    })
  })

  it('shrinks a wide picture to the slide width, keeping its proportions', () => {
    expect(fittedPictureFrame({ width: 2560, height: 720 }, slide)).toEqual({
      x: 0,
      y: 180,
      w: 1280,
      h: 360,
    })
  })

  it('shrinks a tall picture to the slide height', () => {
    expect(fittedPictureFrame({ width: 720, height: 1440 }, slide)).toEqual({
      x: 460,
      y: 0,
      w: 360,
      h: 720,
    })
  })

  it('measures the picture in the pixels the slide is rendered at', () => {
    // a 4:3 deck is 960 px wide and rendered at 1280
    const scaled = { widthPx: 1280, heightPx: 960, scale: 1280 / 960 }
    expect(fittedPictureFrame({ width: 480, height: 240 }, scaled)).toEqual({
      x: 320,
      y: 320,
      w: 640,
      h: 320,
    })
  })
})
