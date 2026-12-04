import { ScrollBar } from '@univerjs/engine-render'

/// Excel draws its scrollbars on a visible rail: a light grey track edged by a
/// hairline, the thumb a solid grey on it. Univer paints the track in
/// half-transparent white, so on a white sheet only a faint thumb shows and
/// the bars are hard to find. These are canvas UI chrome, not document
/// content: Univer's canvas colour service inverts them for the dark page, so
/// both themes start from the same light values.
export const SCROLLBAR_CANVAS_COLORS = {
  track: '#F1F1F1',
  trackBorder: '#DCDCDC',
  thumb: '#C1C1C1',
  thumbHover: '#A8A8A8',
  thumbActive: '#8F8F8F',
} as const

interface ScrollBarColors {
  _trackBackgroundColor: string
  _trackBorderColor: string
  _thumbDefaultBackgroundColor: string
  _thumbHoverBackgroundColor: string
  _thumbActiveBackgroundColor: string
  _initialScrollRect(): void
}

let installed = false

/// Patch before any sheet renders: the bars read these colours when they build
/// their rectangles.
export function installScrollbarTrack(): void {
  if (installed) return
  const proto = ScrollBar.prototype as unknown as ScrollBarColors
  const original = proto._initialScrollRect
  if (!original) return
  installed = true
  proto._initialScrollRect = function (this: ScrollBarColors) {
    this._trackBackgroundColor = SCROLLBAR_CANVAS_COLORS.track
    this._trackBorderColor = SCROLLBAR_CANVAS_COLORS.trackBorder
    this._thumbDefaultBackgroundColor = SCROLLBAR_CANVAS_COLORS.thumb
    this._thumbHoverBackgroundColor = SCROLLBAR_CANVAS_COLORS.thumbHover
    this._thumbActiveBackgroundColor = SCROLLBAR_CANVAS_COLORS.thumbActive
    return original.call(this)
  }
}

installScrollbarTrack()
