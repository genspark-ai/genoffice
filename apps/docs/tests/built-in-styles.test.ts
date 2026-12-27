/** Word's own styles in a document that does not define them: listed, defined with their first use, undone with it. */
import { Editor } from '@tiptap/core'
import { TextSelection } from '@tiptap/pm/state'
import { afterEach, describe, expect, it } from 'vitest'
import {
  buildBlankDocx,
  builtInQuickStyleInfos,
  parseDocx,
  type StyleInfo,
} from '@genoffice/docx-engine'
import { applyGalleryStyle } from '../src/renderer/components/ribbon-tabs'
import {
  replayedDesign,
  withDesignStep,
  type DesignChange,
} from '../src/renderer/editor/design-history'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { selectRanges } from '../src/renderer/editor/multi-select'
import { selectedWordCount } from '../src/renderer/word-count'
import {
  allStyleEntries,
  offeredQuickStyles,
  undefinedBuiltIns,
} from '../src/renderer/style-gallery'

const mapOf = (...infos: StyleInfo[]) => new Map(infos.map((s) => [s.styleId, s]))
const ids = (list: StyleInfo[]) => list.map((s) => s.styleId)
const NONE = new Set<string>()

describe('the built-in styles of a document', () => {
  it('without any styles are the ones Word recommends', async () => {
    const builtIns = undefinedBuiltIns(await builtInQuickStyleInfos(), new Map())
    const listed = offeredQuickStyles(new Map(), builtIns, NONE)
    expect(ids(listed).slice(0, 7)).toEqual([
      'Normal',
      'NoSpacing',
      'Heading1',
      'Heading2',
      'Heading3',
      'Title',
      'Subtitle',
    ])
    expect(ids(listed)).not.toContain('Heading4')
    expect(ids(allStyleEntries(builtIns))).toContain('Heading9')
  })

  it('give way to its own by name, and stand on its own default style', async () => {
    const own = mapOf(
      {
        styleId: 'a',
        name: 'Normal',
        type: 'paragraph',
        isDefault: true,
        display: { font: 'Georgia', sizeHalfPoints: 30 },
      },
      { styleId: '1', name: 'Heading 1', type: 'paragraph', headingLevel: 1, qFormat: true },
      { styleId: 'Title', name: 'My Title', type: 'paragraph', qFormat: true },
    )
    const builtIns = undefinedBuiltIns(await builtInQuickStyleInfos(), own)
    for (const id of ['Normal', 'Heading1', 'Title']) expect(builtIns.has(id)).toBe(false)
    expect(builtIns.get('Subtitle')).toMatchObject({
      basedOn: 'a',
      display: { sizeHalfPoints: 28, color: '595959' },
    })
  })

  it('leave the styles of a converted document without quick styles listed', async () => {
    const own = mapOf({ styleId: 'Body', name: 'Body', type: 'paragraph' })
    const builtIns = undefinedBuiltIns(await builtInQuickStyleInfos(), own)
    expect(ids(offeredQuickStyles(own, builtIns, NONE))).toContain('Body')
  })

  it('are all defined in a new document', async () => {
    const { styles } = await parseDocx(await buildBlankDocx())
    const missing = undefinedBuiltIns(await builtInQuickStyleInfos(), styles)
    expect([...missing.keys()]).toEqual(['Heading7', 'Heading8', 'Heading9'])
  })
})

describe('the first use of a built-in style', () => {
  let editor: Editor | null = null
  afterEach(() => {
    editor?.destroy()
    editor = null
  })

  it.each(['Heading1', 'Strong'])('%s takes its definition back when undone', async (id) => {
    const info = (await builtInQuickStyleInfos()).get(id)!
    editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: {
        type: 'doc',
        content: [{ type: 'docParagraph', content: [{ type: 'text', text: 'words' }] }],
      },
    })
    const before = editor.state.doc
    editor.view.dispatch(editor.state.tr.setSelection(TextSelection.create(before, 1, 6)))
    const replayed: string[] = []
    editor.on('transaction', ({ transaction }) => {
      for (const { side } of replayedDesign(transaction)) replayed.push(side)
    })
    const change = { parsed: {}, undo: {}, redo: {}, stated: new Promise(() => {}) } as DesignChange
    applyGalleryStyle(editor, null, info, new Map(), null, (tr) => withDesignStep(tr, { change }))
    expect(JSON.stringify(editor.getJSON())).toContain(`"styleId":"${id}"`)
    expect(replayed).toEqual([])
    editor.commands.undo()
    expect(editor.state.doc.eq(before)).toBe(true)
    expect(replayed).toEqual(['undo'])
    expect(editor.can().undo()).toBe(false)
    editor.commands.redo()
    expect(replayed).toEqual(['undo', 'redo'])
  })

  it.each(['Quote', 'Heading1', 'Strong'])(
    '%s goes on every selected range, and one undo takes it off all of them',
    async (id) => {
      const info = (await builtInQuickStyleInfos()).get(id)!
      editor = new Editor({
        element: document.createElement('div'),
        extensions: editorExtensions,
        content: {
          type: 'doc',
          content: ['one two', 'left alone', 'three four'].map((text) => ({
            type: 'docParagraph',
            content: [{ type: 'text', text }],
          })),
        },
      })
      const before = editor.state.doc
      const ranges = [
        { from: 1, to: 8 },
        { from: 22, to: 32 },
      ]
      selectRanges(editor.view, ranges)
      const { doc, selection } = editor.state
      expect(selectedWordCount(doc, selection)).toBe(2)
      expect(selectedWordCount(doc, selection, null, ranges)).toBe(4)
      const change = { parsed: {}, undo: {}, redo: {}, stated: new Promise(() => {}) }
      applyGalleryStyle(editor, null, info, new Map(), null, (tr) =>
        withDesignStep(tr, { change: change as DesignChange }),
      )
      const styled = editor.getJSON().content!.map((p) => JSON.stringify(p).includes(`"${id}"`))
      expect(styled).toEqual([true, false, true])
      editor.commands.undo()
      expect(editor.state.doc.eq(before)).toBe(true)
      expect(editor.can().undo()).toBe(false)
    },
  )
})
