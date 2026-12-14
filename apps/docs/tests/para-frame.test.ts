import { describe, expect, it } from 'vitest'
import { Editor } from '@tiptap/core'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { blocksToPmDoc } from '../src/renderer/editor/convert'
import { frameTextSide, paraFrameCss, textFlowCss } from '../src/renderer/editor/para-frame'

function paraEl(attrs: Record<string, unknown>): HTMLParagraphElement {
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: {
      type: 'doc',
      content: [
        {
          type: 'docParagraph',
          attrs: { docxIndex: null, ...attrs },
          content: [{ type: 'text', text: 'x' }],
        },
      ],
    },
  })
  const p = editor.view.dom.querySelector('p')!.cloneNode(true) as HTMLParagraphElement
  editor.destroy()
  return p
}

describe('w:framePr paragraph frames', () => {
  it('a page-anchored wrap-around frame floats at its x minus the section margin', () => {
    const frame = {
      wTwips: 2851,
      hTwips: 3241,
      hRule: 'atLeast',
      xTwips: 1816,
      yTwips: 299,
      vAnchor: 'text',
      wrap: 'around',
      hSpaceTwips: 180,
    }
    const p = paraEl({ frame: JSON.stringify(frame), textDirection: 'tbRl' })
    expect(p.classList.contains('doc-para-frame')).toBe(true)
    expect(p.classList.contains('doc-para-frame-float')).toBe(true)
    expect(p.style.width).toBe('142.55pt')
    expect(p.style.height).toBe('162.05pt')
    expect(p.style.minHeight).toBe('')
    expect(p.style.cssFloat).toBe('left')
    expect(p.style.marginLeft).toBe('calc(90.80pt - var(--doc-margin-left, 0px))')
    expect(p.style.marginRight).toBe('9pt')
    expect(p.style.marginTop).toBe('14.95pt')
    expect(p.style.writingMode).toBe('vertical-rl')
  })

  it('a tight-wrap frame floats like an around-wrap one', () => {
    const p = paraEl({
      frame: JSON.stringify({ wTwips: 1200, xTwips: 0, yTwips: 0, wrap: 'tight', xAlign: 'right' }),
    })
    expect(p.classList.contains('doc-para-frame-float')).toBe(true)
    expect(p.style.cssFloat).toBe('right')
  })

  it('exact height clips; notBeside frames stay in flow', () => {
    const { classes, styles } = paraFrameCss(
      {
        wTwips: 1200,
        hTwips: 600,
        hRule: 'exact',
        xTwips: 0,
        yTwips: 0,
        wrap: 'notBeside',
        xAlign: 'right',
      },
      null,
    )
    expect(classes).toEqual(['doc-para-frame'])
    expect(styles).toContain('height:30.00pt')
    expect(styles).toContain('overflow:hidden')
    expect(styles.some((s) => s.startsWith('float:'))).toBe(false)
    expect(styles.some((s) => s.startsWith('margin-left'))).toBe(false)
  })

  it('a centered wrap-around frame takes its own line instead of floating', () => {
    const { classes, styles } = paraFrameCss(
      { wTwips: 1200, xTwips: 0, yTwips: 0, wrap: 'around', xAlign: 'center' },
      null,
    )
    expect(classes).toEqual(['doc-para-frame'])
    expect(styles).toContain('margin-left:auto')
    expect(styles.some((s) => s.startsWith('float:'))).toBe(false)
  })

  it('a wrap-around frame placed at the right of the text column leaves the text on its left', () => {
    const column = { widthTwips: 10080, marginLeftTwips: 1440 }
    const right = { wTwips: 2880, xTwips: 8634, yTwips: 721, wrap: 'around' as const }
    expect(frameTextSide(right, column)).toBe('left')
    expect(frameTextSide({ ...right, xTwips: 1174 }, column)).toBe('right')
    expect(frameTextSide({ ...right, hAnchor: 'margin', xTwips: 7194 }, column)).toBe('left')
    expect(frameTextSide({ ...right, hAnchor: 'margin', xTwips: 3000 }, column)).toBe('right')
    expect(frameTextSide({ ...right, wrap: 'notBeside' }, column)).toBeNull()
    expect(frameTextSide({ ...right, wrap: 'none' }, column)).toBeNull()
    expect(frameTextSide({ ...right, xAlign: 'left' }, column)).toBeNull()
    expect(frameTextSide({ ...right, xAlign: 'center' }, column)).toBeNull()

    const p = paraEl({
      frame: JSON.stringify({ ...right, hSpaceTwips: 187 }),
      frameTextSide: 'left',
    })
    expect(p.style.cssFloat).toBe('right')
    expect(p.style.marginRight).toBe(
      'calc(100% - calc(431.70pt - var(--doc-margin-left, 0px)) - 144.00pt)',
    )
    expect(p.style.marginLeft).toBe('9.35pt')

    const inColumn = paraFrameCss({ ...right, hAnchor: 'text', xTwips: 7200 }, null, 'left')
    expect(inColumn.styles).toContain('margin-right:calc(100% - 360.00pt - 144.00pt)')
    const notBeside = paraFrameCss({ ...right, wrap: 'notBeside' }, null, 'left')
    expect(notBeside.styles).toContain('margin-left:calc(431.70pt - var(--doc-margin-left, 0px))')
    expect(notBeside.styles.some((s) => s.startsWith('float:'))).toBe(false)
  })

  it('a frame floated right drops the paragraph left indent, as one floated left does', () => {
    const frame = { wTwips: 2880, xTwips: 8634, yTwips: 0, wrap: 'around' as const }
    const bare = paraFrameCss(frame, null, 'left').styles
    expect(bare.indexOf('margin-left:0')).toBeGreaterThan(-1)
    expect(paraFrameCss({ ...frame, hSpaceTwips: 187 }, null, 'left').styles).not.toContain(
      'margin-left:0',
    )
    expect(paraFrameCss({ ...frame, xAlign: 'right' }, null).styles).not.toContain('margin-left:0')
    expect(paraFrameCss(frame, null).styles).not.toContain('margin-left:0')

    const style = paraEl({
      frame: JSON.stringify(frame),
      frameTextSide: 'left',
      indentLeft: 720,
    }).getAttribute('style')!
    expect(style.indexOf('margin-inline-start')).toBeGreaterThan(-1)
    expect(style.indexOf('margin-left: 0')).toBeGreaterThan(style.indexOf('margin-inline-start'))
  })

  it('a copied frame keeps the side its text is on', () => {
    const frame = { wTwips: 2880, xTwips: 8634, yTwips: 0, wrap: 'around' }
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: {
        type: 'doc',
        content: [
          {
            type: 'docParagraph',
            attrs: { docxIndex: null, frame: JSON.stringify(frame), frameTextSide: 'left' },
            content: [{ type: 'text', text: 'x' }],
          },
        ],
      },
    })
    editor.commands.setContent(editor.getHTML())
    const pasted = editor.state.doc.firstChild!
    expect(pasted.attrs.frame).toBe(JSON.stringify(frame))
    expect(pasted.attrs.frameTextSide).toBe('left')
    expect((editor.view.dom.querySelector('p') as HTMLElement).style.cssFloat).toBe('right')
    editor.destroy()
  })

  it('the side comes from the section the frame paragraph is in', () => {
    const settings = {
      pageWidth: 12240,
      pageHeight: 15840,
      marginLeft: 1440,
      marginRight: 720,
      marginTop: 1440,
      marginBottom: 720,
    }
    const frame = { wTwips: 2880, xTwips: 8634, yTwips: 721, wrap: 'around' }
    const blocks = [
      { type: 'paragraph', docxIndex: 0, runs: [], format: { frame } },
      { type: 'paragraph', docxIndex: 1, runs: [], format: { frame: { ...frame, xTwips: 1500 } } },
      { type: 'paragraph', docxIndex: 2, runs: [] },
    ]
    const sections = [{ firstBlockIndex: 0, lastBlockIndex: 2, settings }]
    const sided = blocksToPmDoc(blocks as never, sections as never).content ?? []
    expect(sided.map((n) => n.attrs?.frameTextSide ?? null)).toEqual(['left', 'right', null])
    const unsided = blocksToPmDoc(blocks as never).content ?? []
    expect(unsided.map((n) => n.attrs?.frameTextSide ?? null)).toEqual([null, null, null])
  })

  it('maps the three sideways flows to writing modes', () => {
    expect(textFlowCss('tbRl')).toEqual(['writing-mode:vertical-rl'])
    expect(textFlowCss('tbRlV')).toEqual(['writing-mode:vertical-rl', 'text-orientation:sideways'])
    expect(textFlowCss('btLr')).toEqual(['writing-mode:sideways-lr'])
    expect(textFlowCss(null)).toEqual([])
  })

  it('a paragraph without a frame carries no frame styling even with a text direction', () => {
    const p = paraEl({ textDirection: 'tbRl' })
    expect(p.classList.contains('doc-para-frame')).toBe(false)
    expect(p.style.writingMode).toBe('')
  })
})
