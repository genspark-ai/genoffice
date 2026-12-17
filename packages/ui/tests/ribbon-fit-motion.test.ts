/** @vitest-environment jsdom */
import { describe, expect, it, vi } from 'vitest'
import { ribbonMotionRunning, withRibbonMotion } from '../src/ribbon-fit-motion'

const SPEC = { parts: 'button', steps: '.tight', captions: 'span', skip: '.panel' }

function band(): HTMLElement {
  const el = document.createElement('div')
  el.innerHTML = '<button><span>Paste</span></button><button><span>Copy</span></button>'
  // only controls still in the document are animated
  document.body.appendChild(el)
  return el
}

describe('withRibbonMotion', () => {
  it('only runs the fit where there is nothing to animate with', () => {
    // jsdom has no Web Animations API
    const fit = vi.fn()
    withRibbonMotion(band(), SPEC, fit)
    expect(fit).toHaveBeenCalledTimes(1)
  })

  it('runs the fit once and animates nothing while the width stays the same', () => {
    const el = band()
    const animate = vi.fn()
    el.getAnimations = () => []
    for (const button of el.querySelectorAll('button')) button.animate = animate
    const fit = vi.fn(() => el.classList.add('tight'))
    withRibbonMotion(el, SPEC, fit)
    withRibbonMotion(el, SPEC, fit)
    expect(fit).toHaveBeenCalledTimes(2)
    expect(animate).not.toHaveBeenCalled()
  })

  it('slides the controls a step moved once the width has changed', () => {
    const el = band()
    el.getAnimations = () => []
    let width = 900
    Object.defineProperty(el, 'clientWidth', { get: () => width })
    const [first, second] = [...el.querySelectorAll('button')]
    let left = 300
    first!.getBoundingClientRect = () => ({ left: 0, width: 40 }) as DOMRect
    second!.getBoundingClientRect = () => ({ left, width: 40 }) as DOMRect
    const moved = vi.fn()
    const stayed = vi.fn()
    first!.animate = stayed
    second!.animate = moved
    withRibbonMotion(el, SPEC, () => {})
    width = 800
    withRibbonMotion(el, SPEC, () => {
      el.classList.add('tight')
      left = 240
    })
    expect(stayed).not.toHaveBeenCalled()
    expect(moved).toHaveBeenCalledTimes(1)
    expect(moved.mock.calls[0]![0]).toEqual([
      { transform: 'translateX(60px)' },
      { transform: 'none' },
    ])
  })

  it('leaves the band alone when a narrower window takes no step', () => {
    const el = band()
    el.getAnimations = () => []
    let width = 900
    Object.defineProperty(el, 'clientWidth', { get: () => width })
    const animate = vi.fn()
    for (const button of el.querySelectorAll('button')) button.animate = animate
    withRibbonMotion(el, SPEC, () => {})
    width = 880
    withRibbonMotion(el, SPEC, () => {})
    expect(animate).not.toHaveBeenCalled()
  })
})

describe('a slide under way while the window goes on changing', () => {
  /** an animation the helper started earlier, 40ms into its run */
  const flight = () => ({
    id: 'ribbon-fit-motion',
    currentTime: 40 as number | null,
    finish: vi.fn(),
    play: vi.fn(),
    cancel: vi.fn(),
  })

  function draggedBand() {
    const el = band()
    let width = 900
    Object.defineProperty(el, 'clientWidth', { get: () => width })
    const animate = vi.fn()
    for (const button of el.querySelectorAll('button')) button.animate = animate
    const slide = flight()
    el.getAnimations = () => [slide as unknown as Animation]
    return { el, animate, slide, narrow: () => (width -= 4) }
  }

  it('keeps its clock when the new width takes no step', () => {
    const { el, animate, slide, narrow } = draggedBand()
    withRibbonMotion(el, SPEC, () => {})
    narrow()
    withRibbonMotion(el, SPEC, () => {})
    // taken to its end for the fit to measure, then put back where it was
    expect(slide.finish).toHaveBeenCalled()
    expect(slide.currentTime).toBe(40)
    expect(slide.play).toHaveBeenCalled()
    expect(slide.cancel).not.toHaveBeenCalled()
    expect(animate).not.toHaveBeenCalled()
  })

  it('gives way to a new slide when the new width takes another step', () => {
    const { el, slide, narrow } = draggedBand()
    withRibbonMotion(el, SPEC, () => {})
    narrow()
    withRibbonMotion(el, SPEC, () => el.classList.add('tight'))
    expect(slide.cancel).toHaveBeenCalledTimes(1)
  })
})

describe('ribbonMotionRunning', () => {
  it('is false for a band nothing is sliding in', () => {
    expect(ribbonMotionRunning(band())).toBe(false)
  })
})
