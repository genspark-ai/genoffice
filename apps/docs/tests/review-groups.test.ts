import { describe, expect, it } from 'vitest'
import { Editor } from '@tiptap/core'
import {
  BLANK_BULLET_NUM_ID,
  BLANK_ORDERED_NUM_ID,
  buildBlankDocx,
  parseDocx,
} from '@genoffice/docx-engine'
import { blocksToPmDoc } from '../src/renderer/editor/convert'
import {
  applyRevisions,
  collectRevisions,
  type RevisionRange,
} from '../src/renderer/editor/revisions'
import { buildReviewEntries } from '../src/renderer/editor/revision-filters'
import {
  groupReviewEntries,
  replaceExcerpts,
  type ReviewGroup,
} from '../src/renderer/editor/review-groups'
import { executeTool } from '../src/renderer/ai/tools'
import { listsRead } from '../src/renderer/editor/listed-positions'
import { handleRevisionRanges, type ReviewContext } from '../src/renderer/review-actions'

/**
 * The AI panel lists pending changes a row per change, not a row per recorded
 * revision: a tracked rewrite (old text struck through, new text after it) is
 * one "replace" row that accept / reject resolve as a whole.
 */

const NUM_IDS = { bullet: BLANK_BULLET_NUM_ID, ordered: BLANK_ORDERED_NUM_ID }
const TRACK = { author: 'AI Assistant' }

async function createEditor(html?: string) {
  const { editorExtensions } = await import('../src/renderer/editor/extensions')
  const parsed = await parseDocx(await buildBlankDocx())
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
  })
  editor.commands.setContent(blocksToPmDoc(parsed.blocks) as never)
  if (html)
    await executeTool(editor, { id: 'seed', name: 'insert_content', input: { html } }, NUM_IDS)
  return editor
}

const rewrite = (editor: Editor, start: number, end: number, html: string) =>
  executeTool(
    editor,
    {
      id: 't',
      name: 'replace_blocks',
      input: { startBlockIndex: start, endBlockIndex: end, html },
    },
    NUM_IDS,
    TRACK,
  )

function groupsOf(editor: Editor): ReviewGroup[] {
  const doc = editor.state.doc
  const ranges = collectRevisions(doc)
  // as the app does where it reads the lists
  listsRead(editor, ranges)
  return groupReviewEntries(doc, buildReviewEntries(doc, ranges))
}

/** top-level index of the block holding the text */
function blockIndexOf(editor: Editor, text: string): number {
  let found = -1
  editor.state.doc.forEach((node, _pos, index) => {
    if (found === -1 && node.textContent.includes(text)) found = index
  })
  return found
}

const SEED =
  '<p>Original first paragraph.</p><p>Original second paragraph.</p><p>Kept as it is.</p>'

describe('pending changes listed a row per change', () => {
  it('a tracked rewrite of one paragraph is one replace row', async () => {
    const editor = await createEditor(SEED)
    await rewrite(editor, 0, 0, '<p>Rewritten first paragraph.</p>')
    const groups = groupsOf(editor)
    expect(groups.map((g) => g.kind)).toEqual(['replace'])
    expect(groups[0]!.text).toBe('Original first paragraph.')
    expect(groups[0]!.newText).toBe('Rewritten first paragraph.')
    expect(groups[0]!.entries.map((e) => e.rev.kind)).toEqual(['del', 'ins'])
    editor.destroy()
  })

  it('a rewrite spanning several paragraphs is still one row', async () => {
    const editor = await createEditor(SEED)
    await rewrite(editor, 0, 1, '<p>New opening.</p><p>New middle.</p><p>New close.</p>')
    const groups = groupsOf(editor)
    expect(groups.map((g) => g.kind)).toEqual(['replace'])
    expect(groups[0]!.entries.map((e) => e.rev.kind)).toEqual(['del', 'del', 'ins', 'ins', 'ins'])
    expect(groups[0]!.text).toBe('Original first paragraph. Original second paragraph.')
    expect(groups[0]!.newText).toBe('New opening. New middle. New close.')
    editor.destroy()
  })

  it('two rewrites back to back stay two rows', async () => {
    const editor = await createEditor(SEED)
    await rewrite(editor, 0, 0, '<p>Rewritten first paragraph.</p>')
    const second = blockIndexOf(editor, 'Original second')
    await rewrite(editor, second, second, '<p>Rewritten second paragraph.</p>')
    const groups = groupsOf(editor)
    expect(groups.map((g) => g.kind)).toEqual(['replace', 'replace'])
    expect(groups.map((g) => g.newText)).toEqual([
      'Rewritten first paragraph.',
      'Rewritten second paragraph.',
    ])
    editor.destroy()
  })

  it('unchanged text between two changes keeps them apart', async () => {
    const editor = await createEditor(SEED)
    await rewrite(editor, 0, 0, '<p>Rewritten first paragraph.</p>')
    const last = blockIndexOf(editor, 'Kept as it is')
    await executeTool(
      editor,
      { id: 'i', name: 'insert_content', input: { html: '<p>Added.</p>', afterBlockIndex: last } },
      NUM_IDS,
      TRACK,
    )
    const groups = groupsOf(editor)
    expect(groups.map((g) => g.kind)).toEqual(['replace', 'insert'])
    expect(groups[1]!.text).toBe('Added.')
    editor.destroy()
  })

  it('a rewrite of a rewrite reads as one change from the original to the latest text', async () => {
    const editor = await createEditor(SEED)
    await rewrite(editor, 0, 0, '<p>First attempt at the paragraph.</p>')
    const draft = blockIndexOf(editor, 'First attempt')
    await rewrite(editor, draft, draft, '<p>Second attempt at the paragraph.</p>')
    const groups = groupsOf(editor)
    expect(groups.map((g) => g.kind)).toEqual(['replace'])
    expect(groups[0]!.text).toBe('Original first paragraph.')
    expect(groups[0]!.newText).toBe('Second attempt at the paragraph.')
    editor.destroy()
  })

  it('accepting a row keeps only the latest text, rejecting it only the original', async () => {
    for (const mode of ['accept', 'reject'] as const) {
      const editor = await createEditor(SEED)
      await rewrite(editor, 0, 0, '<p>First attempt at the paragraph.</p>')
      const draft = blockIndexOf(editor, 'First attempt')
      await rewrite(editor, draft, draft, '<p>Second attempt at the paragraph.</p>')
      const [group] = groupsOf(editor)
      applyRevisions(
        editor,
        group!.entries.map((e) => e.rev),
        mode,
      )
      const text = editor.state.doc.textContent
      expect(text).not.toContain('First attempt')
      expect(text.includes('Second attempt')).toBe(mode === 'accept')
      expect(text.includes('Original first')).toBe(mode === 'reject')
      expect(text).toContain('Original second paragraph.')
      expect(collectRevisions(editor.state.doc)).toEqual([])
      editor.destroy()
    }
  })

  it('the same words put back are a format row, not a replace of a text by itself', async () => {
    const editor = await createEditor(SEED)
    await rewrite(editor, 0, 0, '<h2>Original first paragraph.</h2>')
    const groups = groupsOf(editor)
    expect(groups.map((g) => g.kind)).toEqual(['format'])
    expect(groups[0]!.text).toBe('Original first paragraph.')
    expect(groups[0]!.newText).toBeUndefined()
    editor.destroy()
  })

  it('an empty table that text takes the place of is a replace row', async () => {
    const editor = await createEditor('<p>A</p><table><tr><td></td></tr></table><p>B</p>')
    await executeTool(
      editor,
      {
        id: 'r',
        name: 'replace_blocks',
        input: { startBlockIndex: 1, endBlockIndex: 1, html: '<p>Instead.</p>' },
      },
      NUM_IDS,
      TRACK,
    )
    expect(groupsOf(editor).map((g) => [g.kind, g.newText])).toEqual([['replace', 'Instead.']])
    editor.destroy()
  })

  it('inserted text alone is an insert row', async () => {
    const editor = await createEditor(SEED)
    await executeTool(
      editor,
      { id: 'i', name: 'insert_content', input: { html: '<p>Added.</p>', afterBlockIndex: 0 } },
      NUM_IDS,
      TRACK,
    )
    expect(groupsOf(editor).map((g) => [g.kind, g.text])).toEqual([['insert', 'Added.']])
    editor.destroy()
  })
})

describe('a written piece', () => {
  const ARTICLE =
    '<h1>The title of the piece</h1><h2>One, the opening</h2><p>First paragraph of the body.</p><p>Second paragraph of the body.</p>'

  /** the recorder's own path: tracking on in the document, the write credited to the AI */
  const write = (editor: Editor, afterBlockIndex?: number) => {
    editor.storage.trackChanges.enabled = true
    return executeTool(
      editor,
      {
        id: 'w',
        name: 'insert_content',
        input:
          afterBlockIndex === undefined ? { html: ARTICLE } : { html: ARTICLE, afterBlockIndex },
      },
      NUM_IDS,
    )
  }

  it('recorded as a mark and a text a paragraph, under a format change, is one insert row', async () => {
    // the shape a streamed write leaves: "paragraph format / insert paragraph
    // mark / insert / insert paragraph mark / insert …" when listed as recorded
    const editor = await createEditor(ARTICLE)
    const doc = editor.state.doc
    const author = 'AI Assistant'
    const ranges: RevisionRange[] = []
    doc.forEach((node, pos) => {
      if (!node.isTextblock || !node.textContent) return
      if (ranges.length === 0)
        ranges.push({ from: pos, to: pos + node.nodeSize, kind: 'pPrChange', author })
      ranges.push({ from: pos, to: pos + node.nodeSize, kind: 'paraMarkIns', author })
      ranges.push({ from: pos + 1, to: pos + node.nodeSize - 1, kind: 'ins', author })
    })
    expect(ranges.map((r) => r.kind)).toEqual([
      'pPrChange',
      'paraMarkIns',
      'ins',
      'paraMarkIns',
      'ins',
      'paraMarkIns',
      'ins',
      'paraMarkIns',
      'ins',
    ])
    const groups = groupReviewEntries(doc, buildReviewEntries(doc, ranges))
    expect(groups.map((g) => g.kind)).toEqual(['insert'])
    expect(groups[0]!.entries.map((e) => e.rev)).toEqual(ranges)
    expect(groups[0]!.text.startsWith('The title of the piece One, the opening')).toBe(true)
    editor.destroy()
  })

  it('written into a blank document is one insert row, the blank paragraph it took over with it', async () => {
    const editor = await createEditor()
    await write(editor)
    const recorded = collectRevisions(editor.state.doc)
    expect(recorded.length).toBeGreaterThan(1)
    const groups = groupsOf(editor)
    expect(groups.map((g) => g.kind)).toEqual(['insert'])
    expect(groups[0]!.entries).toHaveLength(recorded.length)
    editor.destroy()
  })

  it('rejecting the row takes the piece out, accepting it leaves nothing pending', async () => {
    for (const mode of ['accept', 'reject'] as const) {
      const editor = await createEditor()
      await write(editor)
      const [group] = groupsOf(editor)
      applyRevisions(
        editor,
        group!.entries.map((e) => e.rev),
        mode,
      )
      expect(editor.state.doc.textContent.includes('First paragraph of the body.')).toBe(
        mode === 'accept',
      )
      expect(collectRevisions(editor.state.doc)).toEqual([])
      editor.destroy()
    }
  })

  it('added after existing text is one insert row beside it', async () => {
    const editor = await createEditor(SEED)
    await write(editor, blockIndexOf(editor, 'Kept as it is'))
    const groups = groupsOf(editor)
    expect(groups.map((g) => g.kind)).toEqual(['insert'])
    editor.destroy()
  })

  it('a paragraph mark or format change on text that stays is still its own row', async () => {
    const editor = await createEditor(SEED)
    const doc = editor.state.doc
    const size = doc.child(0).nodeSize
    const author = 'AI Assistant'
    const lone = buildReviewEntries(doc, [
      { from: 0, to: size, kind: 'pPrChange', author },
      { from: 0, to: size, kind: 'paraMarkDel', author },
      // an insertion inside the paragraph does not make the whole paragraph new
      { from: 3, to: 6, kind: 'ins', author },
    ])
    expect(groupReviewEntries(doc, lone).map((g) => g.kind)).toEqual(['single', 'single', 'insert'])
    editor.destroy()
  })
})

describe('a listed change resolves as a whole', () => {
  const ctxFor = (editor: Editor) => {
    const status: string[] = []
    const ctx = {
      editor,
      dirtyRef: { current: false },
      setStatus: (s: string) => status.push(s),
      applyStoryRevisions: () => 0,
    } as unknown as ReviewContext
    return { ctx, status }
  }

  it('both sides of a rewrite go together, found again after the document moved', async () => {
    const editor = await createEditor(SEED)
    const second = blockIndexOf(editor, 'Original second')
    await rewrite(editor, second, second, '<p>Rewritten second paragraph.</p>')
    const [group] = groupsOf(editor)
    const { ctx, status } = ctxFor(editor)
    // the list is a moment old by the click: text was typed ahead of the change
    editor.view.dispatch(editor.state.tr.insertText('xy', 1))
    handleRevisionRanges(
      ctx,
      'accept',
      group!.entries.map((e) => e.rev),
    )
    const text = editor.state.doc.textContent
    expect(collectRevisions(editor.state.doc)).toEqual([])
    expect(text).toContain('Rewritten second paragraph.')
    expect(text).not.toContain('Original second')
    expect(status).toEqual([])
    expect(ctx.dirtyRef.current).toBe(true)
    editor.destroy()
  })

  it('is found by where all of it moved to, not by what now overlaps its old place', async () => {
    const editor = await createEditor(SEED)
    await rewrite(editor, 0, 0, '<p>Rewritten first paragraph.</p>')
    const second = blockIndexOf(editor, 'Original second')
    await rewrite(editor, second, second, '<p>Rewritten second paragraph.</p>')
    const groups = groupsOf(editor)
    expect(groups.map((g) => g.kind)).toEqual(['replace', 'replace'])
    const firstDel = groups[0]!.entries[0]!.rev
    const revs = groups[1]!.entries.map((e) => e.rev)
    const { ctx, status } = ctxFor(editor)
    // enough text typed ahead that the first rewrite's deletion now stands where
    // the second one's was listed, and the second is far past its old place
    editor.view.dispatch(editor.state.tr.insertText('x'.repeat(revs[0]!.from - firstDel.from), 1))
    handleRevisionRanges(ctx, 'accept', revs)
    const text = editor.state.doc.textContent
    expect(status).toEqual([])
    expect(text).toContain('Rewritten second paragraph.')
    expect(text).not.toContain('Original second')
    // the first rewrite is untouched: still one deletion and one insertion pending
    expect(collectRevisions(editor.state.doc).map((r) => r.kind)).toEqual(['del', 'ins'])
    expect(text).toContain('Original first paragraph.')
    editor.destroy()
  })

  it('takes what a listed revision has become: text typed into it since goes with it', async () => {
    const editor = await createEditor(SEED)
    await rewrite(editor, 0, 0, '<p>Rewritten first paragraph.</p>')
    const [group] = groupsOf(editor)
    const revs = group!.entries.map((e) => e.rev)
    const { ctx, status } = ctxFor(editor)
    // the same reviewer goes on writing inside the new text before the list is read again
    editor.storage.trackChanges.enabled = true
    editor.storage.trackChanges.author = revs[1]!.author
    editor.view.dispatch(editor.state.tr.insertText('much ', revs[1]!.from + 2))
    handleRevisionRanges(ctx, 'accept', revs)
    expect(status).toEqual([])
    expect(collectRevisions(editor.state.doc)).toEqual([])
    expect(editor.state.doc.textContent).not.toContain('Original first')
    editor.destroy()
  })

  it('an identical change that moved onto its listed place is not taken for it', async () => {
    const editor = await createEditor(
      '<p>Same words here.</p><p>Kept between them.</p><p>Same words here.</p>',
    )
    await rewrite(editor, 0, 0, '<p>Other words here.</p>')
    let last = -1
    editor.state.doc.forEach((node, _pos, index) => {
      if (node.textContent === 'Same words here.') last = index
    })
    await rewrite(editor, last, last, '<p>Other words here.</p>')
    const groups = groupsOf(editor)
    expect(groups.map((g) => g.kind)).toEqual(['replace', 'replace'])
    const firstRevs = groups[0]!.entries.map((e) => e.rev)
    const revs = groups[1]!.entries.map((e) => e.rev)
    // the two rewrites are alike in every kind, author and length
    expect(revs.map((r) => [r.kind, r.to - r.from])).toEqual(
      firstRevs.map((r) => [r.kind, r.to - r.from]),
    )
    const { ctx } = ctxFor(editor)
    // text typed ahead moves the first rewrite exactly onto the second one's listed place
    editor.view.dispatch(
      editor.state.tr.insertText('x'.repeat(revs[0]!.from - firstRevs[0]!.from), 1),
    )
    handleRevisionRanges(ctx, 'reject', revs)
    const blocks: string[] = []
    editor.state.doc.forEach((node) => {
      if (node.textContent) blocks.push(node.textContent)
    })
    // the second is the one put back; the first still shows both its texts, pending
    expect(blocks[blocks.length - 1]).toBe('Same words here.')
    expect(collectRevisions(editor.state.doc).map((r) => r.kind)).toEqual(['del', 'ins'])
    editor.destroy()
  })

  it('does nothing when part of it is no longer there', async () => {
    const editor = await createEditor(SEED)
    await rewrite(editor, 0, 0, '<p>Rewritten first paragraph.</p>')
    const [group] = groupsOf(editor)
    const revs = group!.entries.map((e) => e.rev)
    expect(revs.map((r) => r.kind)).toEqual(['del', 'ins'])
    const { ctx, status } = ctxFor(editor)
    // the deletion was resolved elsewhere (the Reviewing Pane) after the list was drawn
    applyRevisions(editor, [revs[0]!], 'accept')
    handleRevisionRanges(ctx, 'reject', revs)
    // the new text is not thrown away on its own: the rewrite is not left half undone
    expect(collectRevisions(editor.state.doc).map((r) => r.kind)).toEqual(['ins'])
    expect(editor.state.doc.textContent).toContain('Rewritten first paragraph.')
    expect(status).toHaveLength(1)
    expect(ctx.dirtyRef.current).toBe(false)
    editor.destroy()
  })
})

describe('excerpts of a replace', () => {
  it('open where the two texts first differ, with a little of what precedes', () => {
    const [before, after] = replaceExcerpts(
      'The opening sentence stays the same, then the old ending.',
      'The opening sentence stays the same, then a new ending.',
    )
    expect(before).toBe('…then the old ending.')
    expect(after).toBe('…then a new ending.')
  })

  it('keep the opening when the difference is near the start', () => {
    expect(replaceExcerpts('Old words here.', 'New words here.')).toEqual([
      'Old words here.',
      'New words here.',
    ])
  })
})
