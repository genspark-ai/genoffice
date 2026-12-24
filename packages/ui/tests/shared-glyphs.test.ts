import { describe, expect, it } from 'vitest'
import { OFFICE_GLYPHS } from '../src/office-glyphs'
import { SHARED_GLYPHS, SMALL_GLYPHS } from '../src/shared-glyphs'

/**
 * shared-glyphs is a second name for the suite's one table of hand-drawn
 * glyphs, not another copy of it. The drawings themselves are checked
 * against Docs' source in office-glyphs.test.ts; this holds the names the
 * PDF, Whiteboard, HTML and Markdown editors read them by.
 */
const READ_BY_THE_EDITORS = [
  'alignCenter',
  'alignJustify',
  'alignLeft',
  'alignRight',
  'arrangeAlign',
  'arrangeBackward',
  'arrangeForward',
  'arrangeGroup',
  'blankPage',
  'bold',
  'bullets',
  'comment',
  'designThemes',
  'designWatermark',
  'drawEraser',
  'drawPen',
  'duplicate',
  'formatPainter',
  'growFont',
  'highlight',
  'italic',
  'layoutSize',
  'link',
  'numbering',
  'paste',
  'picture',
  'reviewAiComments',
  'reviewCompare',
  'reviewProtect',
  'reviewShowComments',
  'reviewSpelling',
  'shapes',
  'shrinkFont',
  'strike',
  'table',
  'textBox',
  'underline',
  'viewDarkPage',
  'viewGridlines',
  'viewMultiPage',
  'viewNavPane',
  'viewOnePage',
  'viewOutline',
  'viewPageWidth',
  'viewSplit',
  'viewWeb',
]

describe('shared glyphs', () => {
  it('is the one table, not a copy of it', () => {
    expect(SHARED_GLYPHS).toBe(OFFICE_GLYPHS)
  })

  it.each(READ_BY_THE_EDITORS)('%s is in the table', (key) => {
    expect(SHARED_GLYPHS).toHaveProperty(key)
  })

  it('marks only glyphs the table has as letterforms', () => {
    for (const key of SMALL_GLYPHS) expect(SHARED_GLYPHS).toHaveProperty(key)
  })
})
