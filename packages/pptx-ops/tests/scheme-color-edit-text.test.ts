import { describe, it, expect, beforeEach } from 'vitest'
import JSZip from 'jszip'
import {
  addElement,
  createBlankPptx,
  openPptx,
  savePptx,
  type OpenedPptx,
  type Paragraph,
} from '@genoffice/pptx-engine'
import { runTxn } from '../src/ops/executor'
import { applyEditParagraphs } from '../src/edit-text'
import '../src/ops/index'

const SPEC = { scheme: 'accent1' as const, lumMod: 60000, lumOff: 40000 }
const NODE =
  '<a:schemeClr val="accent1"><a:lumMod val="60000"/><a:lumOff val="40000"/></a:schemeClr>'

describe('applyEditParagraphs: a theme colour picked in the editor', () => {
  it('links the run to the theme, also when the shown colour did not change', () => {
    const old: Paragraph[] = [
      { runs: [{ text: 'a', color: '#8FAADC', colorFollowsTheme: true, colorInherited: true }] },
    ]
    const [p] = applyEditParagraphs(old, [
      { runs: [{ text: 'a', color: '#8FAADC', colorScheme: SPEC, srcRun: 0 }] },
    ])
    const run = p!.runs[0]!
    expect(run.colorNodeXml).toBe(NODE)
    expect(run.colorFollowsTheme).toBeUndefined()
    expect(run.colorInherited).toBeUndefined()
  })

  it('a hex colour still drops an earlier theme link', () => {
    const old: Paragraph[] = [{ runs: [{ text: 'a', color: '#8FAADC', colorNodeXml: NODE }] }]
    const [p] = applyEditParagraphs(old, [{ runs: [{ text: 'a', color: '#FF0000', srcRun: 0 }] }])
    expect(p!.runs[0]!.colorNodeXml).toBeUndefined()
  })
})

describe('applyEditParagraphs: spacing the run inherits', () => {
  const old: Paragraph[] = [{ runs: [{ text: 'a', letterSpacingInherited: 6 }] }]

  it('is not baked into the run when the editor reads it back unchanged', () => {
    const [p] = applyEditParagraphs(old, [{ runs: [{ text: 'ab', letterSpacing: 6, srcRun: 0 }] }])
    expect(p!.runs[0]!.letterSpacing).toBeUndefined()
  })

  it('is overridden by a spacing set in the editor, 0 included', () => {
    const [p] = applyEditParagraphs(old, [{ runs: [{ text: 'a', letterSpacing: 0, srcRun: 0 }] }])
    expect(p!.runs[0]!.letterSpacing).toBe(0)
  })
})

describe('setText with a theme-coloured run', () => {
  let opened: OpenedPptx
  let id: string
  beforeEach(async () => {
    opened = await openPptx(await createBlankPptx())
    id = addElement(opened.deck.slides[0]!, {
      kind: 'textbox',
      offset: { x: 0, y: 0, cx: 1000000, cy: 500000 },
      paragraphs: [{ runs: [{ text: 'hello', fontSize: 20, color: '#111111' }] }],
    }).id
  })
  const setText = (colorScheme: unknown) =>
    runTxn(opened, {
      ops: [
        {
          op: 'setText',
          target: { slide: 0, el: id },
          paragraphs: [{ runs: [{ text: 'hello', color: '#8FAADC', colorScheme, srcRun: 0 }] }],
        },
      ],
    })

  it('saves the run as a schemeClr node', async () => {
    expect(setText(SPEC).applied).toBe(true)
    const xml = await (
      await JSZip.loadAsync(await savePptx(opened))
    )
      .file('ppt/slides/slide1.xml')!
      .async('string')
    expect(xml).toContain(`<a:solidFill>${NODE}</a:solidFill>`)
  })

  it('refuses an unknown slot before anything changes', () => {
    const r = setText({ scheme: 'accent9' })
    expect(r.applied).toBe(false)
    expect(JSON.stringify(r.failures)).toContain('runs[].colorScheme')
  })
})
