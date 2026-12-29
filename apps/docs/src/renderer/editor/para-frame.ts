import type { ParaFrame, TextFlowDirection } from '@genoffice/docx-engine'

/** CSS writing mode for a w:textDirection value (frames and section blocks share it) */
export function textFlowCss(dir: TextFlowDirection | null | undefined): string[] {
  if (dir === 'tbRl') return ['writing-mode:vertical-rl']
  if (dir === 'tbRlV') return ['writing-mode:vertical-rl', 'text-orientation:sideways']
  if (dir === 'btLr') return ['writing-mode:sideways-lr']
  return []
}

const pt = (twips: number) => `${(twips / 20).toFixed(2)}pt`

/** which side of an x-positioned frame the body text takes */
export type FrameTextSide = 'left' | 'right'

/** the side a frame floats at; a centered frame cannot float (auto margins do not center floats) */
export function frameFloatSide(
  frame: ParaFrame,
  textSide?: FrameTextSide | null,
): 'left' | 'right' | null {
  const wraps =
    frame.wrap === 'around' ||
    frame.wrap === 'through' ||
    frame.wrap === 'tight' ||
    frame.wrap === 'auto'
  if (!wraps || frame.xAlign === 'center') return null
  if (!frame.xAlign) return textSide === 'left' ? 'right' : 'left'
  return frame.xAlign === 'right' || frame.xAlign === 'outside' ? 'right' : 'left'
}

/**
 * A wrapping frame placed by w:x has text on both sides in Word; a float has
 * one, so the text takes the wider side. Null when the frame does not wrap or
 * is placed by w:xAlign.
 */
export function frameTextSide(
  frame: ParaFrame,
  column: { widthTwips: number; marginLeftTwips: number },
): FrameTextSide | null {
  if (frame.xAlign || !frameFloatSide(frame)) return null
  const anchored = frame.hAnchor === 'margin' || frame.hAnchor === 'text'
  const left = frame.xTwips - (anchored ? 0 : column.marginLeftTwips)
  return left > column.widthTwips - left - frame.wTwips ? 'left' : 'right'
}

/**
 * Inline styles + classes for a w:framePr paragraph. The frame is a fixed-width
 * box floated at its horizontal position (page-anchored x is measured from the
 * page edge, so the section's left margin is subtracted through the
 * --doc-margin-left variable); body text wraps beside it for wrap=around/
 * through/tight/auto. The frame-group wrapper and paginator place explicit
 * page coordinates vertically. Other non-text anchors stay in flow.
 */
export function paraFrameCss(
  frame: ParaFrame,
  dir: TextFlowDirection | null | undefined,
  textSide?: FrameTextSide | null,
): { classes: string[]; styles: string[] } {
  const width = pt(frame.wTwips)
  const styles: string[] = [
    'box-sizing:border-box',
    frame.pagePositioned ? `width:var(--frame-width,${width})` : `width:${width}`,
  ]
  const flow = textFlowCss(dir)
  if (frame.hTwips) {
    // sideways text: the height is the line length, so it is fixed even for
    // atLeast (an auto orthogonal box would take the page height instead)
    const fixed = frame.hRule === 'exact' || flow.length > 0
    styles.push(`${fixed ? 'height' : 'min-height'}:${pt(frame.hTwips)}`)
    if (frame.hRule === 'exact') styles.push('overflow:hidden')
  }
  styles.push(...flow)
  const side = frameFloatSide(frame, textSide)
  const classes = ['doc-para-frame']
  if (side) {
    classes.push('doc-para-frame-float')
    styles.push(`float:${side}`)
    if (frame.hSpaceTwips)
      styles.push(`margin-${side === 'left' ? 'right' : 'left'}:${pt(frame.hSpaceTwips)}`)
    // the left indent is not part of a frame placed by x: it would narrow the text beside it
    else if (side === 'right' && !frame.xAlign) styles.push('margin-left:0')
  }
  if (frame.xAlign === 'center') {
    styles.push('margin-left:auto', 'margin-right:auto')
  } else if (!frame.xAlign) {
    const anchored = frame.hAnchor === 'margin' || frame.hAnchor === 'text'
    const x = anchored
      ? pt(frame.xTwips)
      : `calc(${pt(frame.xTwips)} - var(--doc-margin-left, 0px))`
    styles.push(
      side === 'right'
        ? `margin-right:calc(100% - ${x} - ${pt(frame.wTwips)})`
        : `margin-left:${x}`,
    )
  }
  if (frame.vAnchor === 'text' && frame.yTwips > 0) styles.push(`margin-top:${pt(frame.yTwips)}`)
  if (frame.vSpaceTwips) styles.push(`margin-bottom:${pt(frame.vSpaceTwips)}`)
  return { classes, styles }
}
