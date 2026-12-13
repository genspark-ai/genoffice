/**
 * "Selection only" AI requests (genspark-ai/genoffice#3161): the request
 * carries the selection and its position, never the document outline or
 * earlier chat turns, and every edit stays inside the selected blocks, so the
 * rest of the document is unchanged byte for byte.
 */
import { afterEach, describe, expect, it } from 'vitest'
import { Editor } from '@tiptap/core'
import { TextSelection } from '@tiptap/pm/state'
import {
  AgentLoop,
  type AgentMessage,
  type AgentStreamCallbacks,
  type AgentToolCall,
  type AgentTransport,
} from '@genoffice/agent-core'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { createDocsSkill } from '../src/renderer/ai/docs-skill'
import { buildSelectionOnlyContext, getSelectionScope } from '../src/renderer/ai/protocol'
import {
  SCOPE_EDIT_ERROR,
  SCOPE_OFF_TOOLS,
  runScopedTool,
} from '../src/renderer/ai/selection-scope'
import { aiScopeRange, withAiScopeEnforced } from '../src/renderer/editor/ai-scope-guard'

interface JsonNode {
  type: string
  attrs?: Record<string, unknown>
  content?: JsonNode[]
  text?: string
}

const text = (t: string): JsonNode => ({ type: 'text', text: t })
const heading = (t: string): JsonNode => ({
  type: 'docHeading',
  attrs: { docxIndex: null, level: 2 },
  content: [text(t)],
})
const para = (t: string): JsonNode => ({
  type: 'docParagraph',
  attrs: { docxIndex: null },
  content: [text(t)],
})

/** a CV: 0 Name | 1 Summary heading | 2 summary | 3 Experience heading | 4 experience */
const CV = () => [
  para('Jane Doe'),
  heading('Summary'),
  para('Engineer with ten years of experience building web apps.'),
  heading('Experience'),
  para('Lead engineer at Example Corp since 2019.'),
]

const liveEditors: Editor[] = []
afterEach(() => {
  for (const editor of liveEditors.splice(0)) editor.destroy()
})

function createEditor(content: JsonNode[]): Editor {
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: { type: 'doc', content },
  })
  liveEditors.push(editor)
  return editor
}

/** select the whole text of top-level block `index` */
function selectBlock(editor: Editor, index: number): void {
  let from = 0
  editor.state.doc.forEach((node, offset, i) => {
    if (i === index) from = offset
  })
  const node = editor.state.doc.child(index)
  editor.view.dispatch(
    editor.state.tr.setSelection(
      TextSelection.create(editor.state.doc, from + 1, from + node.nodeSize - 1),
    ),
  )
}

/** the JSON of every top-level block except `index`: what must not change */
const outside = (editor: Editor, index: number): string =>
  JSON.stringify(
    (editor.getJSON().content ?? []).filter((_, i) => i !== index) as unknown as JsonNode[],
  )

const NUM_IDS = { bullet: null, ordered: null }
/** a message's text; tool-result messages carry none */
const textOf = (m: AgentMessage | undefined): string => (m && 'text' in m ? m.text : '')
const flush = () => new Promise((r) => setTimeout(r, 0))

function skillFor(editor: Editor, selectionOnly: () => boolean) {
  return createDocsSkill(
    () => editor,
    () => NUM_IDS,
    undefined,
    undefined,
    undefined,
    undefined,
    undefined,
    undefined,
    undefined,
    undefined,
    undefined,
    selectionOnly,
  )
}

const call = (name: string, input: Record<string, unknown>): AgentToolCall => ({
  id: name,
  name,
  input,
})

describe('the selection-only context', () => {
  it('carries the selection and its position, and no document outline', () => {
    const editor = createEditor(CV())
    selectBlock(editor, 2)
    const context = buildSelectionOnlyContext(editor, getSelectionScope(editor))
    expect(context).toContain('Engineer with ten years of experience')
    expect(context).toContain('blocks 2-2')
    expect(context).toContain('5 top-level blocks')
    expect(context).not.toContain('Document block list')
    expect(context).not.toContain('Jane Doe')
    expect(context).not.toContain('Example Corp')
  })
})

describe('a Selection only request through the agent loop', () => {
  /** transport recording what each model request carries */
  function recording(script: Array<(cb: AgentStreamCallbacks) => void>) {
    const requests: Array<{ messages: AgentMessage[]; tools: string[] }> = []
    let turn = 0
    const transport: AgentTransport = {
      stream(request, cb) {
        requests.push({
          messages: request.messages.map((m) => ({ ...m })),
          tools: request.tools.map((t) => t.name),
        })
        const step = script[turn++]
        if (step) queueMicrotask(() => step(cb))
        return { cancel: () => queueMicrotask(() => cb.onDone()) }
      },
    }
    return { transport, requests }
  }
  const answer = (cb: AgentStreamCallbacks) => {
    cb.onDelta('done')
    cb.onDone()
  }

  it('sends no outline and no earlier turns, and hides the tools that reach outside the body', async () => {
    const editor = createEditor(CV())
    let scoped = false
    const { transport, requests } = recording([answer, answer])
    const loop = new AgentLoop({ transport, skill: skillFor(editor, () => scoped) })

    loop.run('What is this document about?')
    await flush()
    expect(textOf(requests[0]!.messages[0])).toContain('Document block list')

    selectBlock(editor, 2)
    scoped = true
    loop.run('Rewrite this in a more senior tone', undefined, { isolated: true })
    await flush()
    const sent = requests[1]!
    expect(sent.messages).toHaveLength(1)
    const payload = textOf(sent.messages[0])
    expect(payload).toContain('Rewrite this in a more senior tone')
    expect(payload).toContain('Engineer with ten years of experience')
    expect(payload).not.toContain('Document block list')
    expect(payload).not.toContain('What is this document about?')
    expect(payload).not.toContain('Example Corp')
    for (const name of SCOPE_OFF_TOOLS) expect(sent.tools).not.toContain(name)
    expect(sent.tools).toContain('replace_blocks')
  })

  it('is off by default: the same send carries the outline', async () => {
    const editor = createEditor(CV())
    selectBlock(editor, 2)
    const { transport, requests } = recording([answer])
    const loop = new AgentLoop({ transport, skill: skillFor(editor, () => false) })
    loop.run('Rewrite this')
    await flush()
    expect(textOf(requests[0]!.messages[0])).toContain('Document block list')
    expect(requests[0]!.tools).toContain('set_header_footer')
  })
})

describe('edits in a Selection only run', () => {
  /** a scoped skill whose context has been built for the selection on block 2 */
  function scopedSkill() {
    const editor = createEditor(CV())
    selectBlock(editor, 2)
    const skill = skillFor(editor, () => true)
    skill.buildContext?.()
    return { editor, skill }
  }

  it('applies an edit inside the selected blocks and leaves the rest byte for byte', async () => {
    const { editor, skill } = scopedSkill()
    const before = outside(editor, 2)
    const exec = await skill.executeTool(
      call('replace_blocks', {
        startBlockIndex: 2,
        endBlockIndex: 2,
        html: '<p>Senior engineer leading web platforms for ten years.</p>',
      }),
    )
    expect(exec.isError).toBeFalsy()
    expect(editor.state.doc.child(2).textContent).toBe(
      'Senior engineer leading web platforms for ten years.',
    )
    expect(outside(editor, 2)).toBe(before)
  })

  it('refuses an edit outside the selected blocks and changes nothing', async () => {
    const { editor, skill } = scopedSkill()
    const before = JSON.stringify(editor.getJSON())
    const exec = await skill.executeTool(
      call('replace_blocks', { startBlockIndex: 4, endBlockIndex: 4, html: '<p>Changed</p>' }),
    )
    expect(exec.isError).toBe(true)
    expect(exec.output).toMatch(/limited to the user’s selection/)
    expect(JSON.stringify(editor.getJSON())).toBe(before)
  })

  it('refuses a document-wide find and replace that reaches past the selection', async () => {
    const { editor, skill } = scopedSkill()
    const before = JSON.stringify(editor.getJSON())
    const exec = await skill.executeTool(
      call('apply_ops', { ops: [{ op: 'findReplace', find: 'engineer', replace: 'developer' }] }),
    )
    // "Lead engineer" in block 4 is outside: the edit is refused as a whole
    expect(exec.isError).toBe(true)
    expect(JSON.stringify(editor.getJSON())).toBe(before)
  })

  it('refuses the tools that change the document outside its body', async () => {
    const { editor, skill } = scopedSkill()
    const before = JSON.stringify(editor.getJSON())
    const exec = await skill.executeTool(
      call('set_header_footer', { type: 'default', part: 'header', html: '<p>New</p>' }),
    )
    expect(exec.isError).toBe(true)
    expect(JSON.stringify(editor.getJSON())).toBe(before)
  })

  it('keeps a block the AI adds inside the selection editable for the rest of the run', async () => {
    const { editor, skill } = scopedSkill()
    const before = outside(editor, 2)
    await skill.executeTool(
      call('replace_blocks', {
        startBlockIndex: 2,
        endBlockIndex: 2,
        html: '<p>Line one.</p><p>Line two.</p>',
      }),
    )
    const exec = await skill.executeTool(
      call('replace_blocks', { startBlockIndex: 3, endBlockIndex: 3, html: '<p>Line 2.</p>' }),
    )
    expect(exec.isError).toBeFalsy()
    expect(editor.state.doc.child(3).textContent).toBe('Line 2.')
    // the blocks around the selection are untouched
    const all = editor.getJSON().content ?? []
    expect(JSON.stringify([...all.slice(0, 2), ...all.slice(4)])).toBe(before)
  })

  it('never blocks the user’s own typing outside the selection', () => {
    const { editor } = scopedSkill()
    expect(aiScopeRange(editor)).not.toBeNull()
    const end = editor.state.doc.content.size - 1
    editor.view.dispatch(editor.state.tr.insertText('!', end))
    expect(editor.state.doc.child(4).textContent).toBe('Lead engineer at Example Corp since 2019.!')
  })

  it('lets the user type outside the selection while a tool waits on the network', async () => {
    const { editor } = scopedSkill()
    let finish!: () => void
    const waiting = new Promise<void>((resolve) => (finish = resolve))
    const done = runScopedTool(editor, call('generate_image', {}), async () => {
      await waiting
      return { output: 'Inserted the image.', mutated: true, summary: 'image' }
    })
    const end = editor.state.doc.content.size - 1
    editor.view.dispatch(editor.state.tr.insertText('!', end))
    expect(editor.state.doc.child(4).textContent).toBe('Lead engineer at Example Corp since 2019.!')
    finish()
    // the user's edit is not counted against the tool
    expect(await done).toEqual({ output: 'Inserted the image.', mutated: true, summary: 'image' })
  })

  it('still refuses a write outside the selection that a tool makes after waiting', async () => {
    const { editor } = scopedSkill()
    const done = runScopedTool(editor, call('insert_picture', {}), async () => {
      await Promise.resolve()
      // the user types elsewhere meanwhile: the document changes, the tool's write must not
      editor.view.dispatch(editor.state.tr.insertText('!', editor.state.doc.content.size - 1))
      withAiScopeEnforced(editor, () => editor.view.dispatch(editor.state.tr.insertText('AI', 1)))
      return { output: 'Inserted the picture.', mutated: true, summary: 'picture' }
    })
    const exec = await done
    expect(exec.isError).toBe(true)
    expect(exec.output).toBe(SCOPE_EDIT_ERROR)
    expect(editor.state.doc.child(0).textContent).not.toContain('AI')
    expect(editor.state.doc.child(4).textContent).toContain('!')
  })

  it('an ordinary run clears the scope', () => {
    const editor = createEditor(CV())
    selectBlock(editor, 2)
    let scoped = true
    const skill = skillFor(editor, () => scoped)
    skill.buildContext?.()
    expect(aiScopeRange(editor)).not.toBeNull()
    scoped = false
    skill.buildContext?.()
    expect(aiScopeRange(editor)).toBeNull()
  })
})
