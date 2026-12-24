import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { Editor } from '@tiptap/core'
import JSZip from 'jszip'
import { parseDocx, saveDocx } from '@genoffice/docx-engine'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import {
  applyRevisions,
  collectRevisions,
  type TrackChangesStorage,
} from '../src/renderer/editor/revisions'

// Every case runs twice: with a text edit written into the paragraph's own XML, and with that
// switched off so the paragraph is rebuilt. Both must save the same anchors, fields and links.
const path = vi.hoisted(() => ({ rebuild: false }))
vi.mock('../src/renderer/editor/text-in-place', async (original) => {
  const real = await original<typeof import('../src/renderer/editor/text-in-place')>()
  const textEditedInPlace: typeof real.textEditedInPlace = (...args) =>
    path.rebuild ? null : real.textEditedInPlace(...args)
  return { ...real, textEditedInPlace }
})

const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
const COMMENTS = {
  extraParts: [
    {
      path: 'word/comments.xml',
      xml:
        XML_DECL +
        '<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
        '<w:comment w:id="7" w:author="Alice"><w:p><w:r><w:t>note</w:t></w:r></w:p></w:comment>' +
        '</w:comments>',
      contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml',
    },
  ],
}
const LINK_REL = {
  extraRels:
    '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/y" TargetMode="External"/>',
}

const R = (t: string, rPr = '') => `<w:r>${rPr}<w:t xml:space="preserve">${t}</w:t></w:r>`
const LINK_STYLE = '<w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr>'
const FLD = (instr: string, result: string) =>
  '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
  `<w:r><w:instrText xml:space="preserve"> ${instr} </w:instrText></w:r>` +
  `<w:r><w:fldChar w:fldCharType="separate"/></w:r>${result}<w:r><w:fldChar w:fldCharType="end"/></w:r>`
const P = (inner: string) => `<w:p>${inner}</w:p>`
const TARGET = P(
  '<w:bookmarkStart w:id="0" w:name="bm1"/>' + R('Target') + '<w:bookmarkEnd w:id="0"/>',
)
const REF_P = P(R('See ') + FLD('REF bm1 \\h', R('Target')) + R(' above')) + TARGET
const LINK_FIELD_P = P(
  R('Go ') + FLD('HYPERLINK "https://example.com/x"', R('here', LINK_STYLE)) + R(' ok'),
)
const HYPERLINK_P = P(
  R('Go ') + `<w:hyperlink r:id="rId9">${R('here', LINK_STYLE)}</w:hyperlink>` + R(' ok'),
)
const COMMENT_P = P(
  R('before ') +
    '<w:commentRangeStart w:id="7"/>' +
    R('marked') +
    '<w:commentRangeEnd w:id="7"/><w:r><w:commentReference w:id="7"/></w:r>' +
    R(' after'),
)
const BOOKMARK_P = P(
  R('before ') +
    '<w:bookmarkStart w:id="5" w:name="spot"/>' +
    R('marked') +
    '<w:bookmarkEnd w:id="5"/>' +
    R(' after'),
)
// one comment from "beta" in the first paragraph to "gamma" in the second
const SPANNING =
  P(R('alpha ') + '<w:commentRangeStart w:id="7"/>' + R('beta')) +
  P(
    R('gamma') +
      '<w:commentRangeEnd w:id="7"/><w:r><w:commentReference w:id="7"/></w:r>' +
      R(' delta'),
  )
const PLAIN = P(R('first'))
const SECOND = P(R('second'))

const live: Editor[] = []
afterEach(() => {
  for (const editor of live.splice(0)) editor.destroy()
})

async function open(bodyXml: string, options: Record<string, unknown> = {}) {
  const parsed = await parseDocx(await buildDocx({ bodyXml, ...options }))
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  live.push(editor)
  return { editor, parsed }
}

function posOf(editor: Editor, needle: string, offset = 0): number {
  let at = -1
  editor.state.doc.descendants((node, pos) => {
    if (at === -1 && node.isText && node.text!.includes(needle))
      at = pos + node.text!.indexOf(needle) + offset
  })
  if (at === -1) throw new Error(`text not found: ${needle}`)
  return at
}

type Edit = (editor: Editor) => void
const remove =
  (needle: string, offset: number, length: number): Edit =>
  (editor) => {
    const at = posOf(editor, needle, offset)
    editor.view.dispatch(editor.state.tr.delete(at, at + length))
  }
const type =
  (needle: string, offset: number, text: string): Edit =>
  (editor) =>
    editor.view.dispatch(editor.state.tr.insertText(text, posOf(editor, needle, offset)))
const rewrite =
  (needle: string, text: string): Edit =>
  (editor) => {
    const $pos = editor.state.doc.resolve(posOf(editor, needle))
    editor.view.dispatch(editor.state.tr.insertText(text, $pos.start(), $pos.end()))
  }
const enter =
  (needle: string, offset: number): Edit =>
  (editor) =>
    editor.view.dispatch(editor.state.tr.split(posOf(editor, needle, offset)))
/** Backspace at the start of the paragraph that holds the text */
const joinBefore =
  (needle: string): Edit =>
  (editor) => {
    const $pos = editor.state.doc.resolve(posOf(editor, needle))
    editor.view.dispatch(editor.state.tr.join($pos.before()))
  }
const moveToEnd =
  (needle: string, offset: number, length: number): Edit =>
  (editor) => {
    const at = posOf(editor, needle, offset)
    const slice = editor.state.doc.slice(at, at + length)
    const tr = editor.state.tr.delete(at, at + length)
    editor.view.dispatch(tr.insert(tr.doc.content.size - 1, slice.content))
  }

const count = (xml: string, needle: string | RegExp) =>
  typeof needle === 'string' ? xml.split(needle).length - 1 : (xml.match(needle) ?? []).length

const EMPTY_RUNS = '(?:<w:r>(?:<w:rPr>(?:(?!</w:rPr>).)*</w:rPr>)?<w:t[^>]*>(?:</w:t>)?</w:r>)*'
const EMPTY_FIELD = new RegExp(
  `<w:fldChar w:fldCharType="separate"/></w:r>${EMPTY_RUNS}<w:r><w:fldChar w:fldCharType="end"/>`,
  'g',
)
const EMPTY_LINK = new RegExp(`<w:hyperlink[^>]*>${EMPTY_RUNS}</w:hyperlink>`, 'g')

async function saved(bodyXml: string, edit: Edit, options: Record<string, unknown> = {}) {
  const { editor, parsed } = await open(bodyXml, options)
  edit(editor)
  const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
  const bytes = await saveDocx(parsed, plan.saveBlocks)
  const zip = await JSZip.loadAsync(bytes)
  const xml = await zip.file('word/document.xml')!.async('string')
  const body = xml.slice(xml.indexOf('<w:body>') + 8, xml.lastIndexOf('<w:sectPr'))
  const reread = await parseDocx(bytes)
  return {
    body,
    kinds: plan.saveBlocks.map((block) => block.kind),
    texts: reread.blocks
      .filter((block) => !block.hidden)
      .map((block) => (block.runs ?? []).map((run) => run.text).join('')),
    /** [range starts, range ends, references] of comment 7 */
    comment: [
      count(body, '<w:commentRangeStart w:id="7"/>'),
      count(body, '<w:commentRangeEnd w:id="7"/>'),
      count(body, '<w:commentReference w:id="7"/>'),
    ],
    refFields: count(body, 'REF bm1'),
    links: count(body, '<w:hyperlink') + count(body, 'HYPERLINK'),
    emptyShells: count(body, EMPTY_FIELD) + count(body, EMPTY_LINK),
    bookmark: [count(body, 'w:name="spot"'), count(body, /<w:bookmarkEnd\b/g)],
  }
}

describe.each([
  ['written in place', false],
  ['rebuilt', true],
])('a text edit beside a field, a link, a comment or a bookmark, %s', (_name, rebuild) => {
  beforeEach(() => {
    path.rebuild = rebuild
  })

  describe('a complex field', () => {
    it('goes with its result when the cross-reference is deleted', async () => {
      const out = await saved(REF_P, remove('See ', 4, 6))
      expect(out.refFields).toBe(0)
      expect(out.emptyShells).toBe(0)
      expect(out.texts).toEqual(['See  above', 'Target'])
    })

    it('goes when the paragraph is rewritten', async () => {
      const out = await saved(REF_P, rewrite('See ', 'New sentence.'))
      expect(out.refFields).toBe(0)
      expect(out.texts).toEqual(['New sentence.', 'Target'])
    })

    it('moves to the new paragraph when Enter is pressed before it', async () => {
      const out = await saved(REF_P, enter('See ', 4))
      expect(out.refFields).toBe(1)
      expect(out.emptyShells).toBe(0)
      expect(out.texts).toEqual(['See ', 'Target above', 'Target'])
    })

    it('is a field with a result on each side when Enter is pressed inside the result', async () => {
      const out = await saved(REF_P, enter('Target', 3))
      expect(out.refFields).toBe(2)
      expect(out.emptyShells).toBe(0)
      expect(out.texts).toEqual(['See Tar', 'get above', 'Target'])
    })

    it('stays one field when its paragraph is joined to the one before', async () => {
      const out = await saved(PLAIN + REF_P, joinBefore('See '))
      expect(out.refFields).toBe(1)
      expect(out.emptyShells).toBe(0)
      expect(out.texts).toEqual(['firstSee Target above', 'Target'])
    })

    it('keeps its bytes when text inside the result is edited', async () => {
      const out = await saved(REF_P, type('Target', 3, 'X'))
      expect(out.refFields).toBe(1)
      expect(out.texts[0]).toBe('See TarXget above')
      expect(out.kinds[0]).toBe(rebuild ? 'generated' : 'xml')
    })
  })

  describe('a hyperlink', () => {
    it('written as a field goes when the paragraph is rewritten', async () => {
      const out = await saved(LINK_FIELD_P, rewrite('Go ', 'New sentence.'))
      expect(out.links).toBe(0)
      expect(out.texts).toEqual(['New sentence.'])
    })

    it('written as a field is one link after Enter before it', async () => {
      const out = await saved(LINK_FIELD_P, enter('Go ', 3))
      expect(out.links).toBe(1)
      expect(out.emptyShells).toBe(0)
      expect(out.texts).toEqual(['Go ', 'here ok'])
    })

    it('written as a field is a link on each side after Enter inside it', async () => {
      const out = await saved(LINK_FIELD_P, enter('here', 2))
      expect(out.links).toBe(2)
      expect(out.emptyShells).toBe(0)
      expect(out.texts).toEqual(['Go he', 're ok'])
    })

    it('is a link on each side after Enter inside it', async () => {
      const out = await saved(HYPERLINK_P, enter('here', 2), LINK_REL)
      expect(out.links).toBe(2)
      expect(out.emptyShells).toBe(0)
      expect(out.texts).toEqual(['Go he', 're ok'])
    })

    it('is one link after Enter before it', async () => {
      const out = await saved(HYPERLINK_P, enter('here', 0), LINK_REL)
      expect(out.links).toBe(1)
      expect(out.emptyShells).toBe(0)
    })

    it('goes when its text is deleted', async () => {
      const out = await saved(HYPERLINK_P, remove('here', 0, 4), LINK_REL)
      expect(out.links).toBe(0)
      expect(out.texts).toEqual(['Go  ok'])
    })

    it('stays one link when its paragraph is joined to the one before', async () => {
      for (const body of [LINK_FIELD_P, HYPERLINK_P]) {
        const out = await saved(PLAIN + body, joinBefore('Go '), LINK_REL)
        expect(out.links).toBe(1)
        expect(out.emptyShells).toBe(0)
        expect(out.texts).toEqual(['firstGo here ok'])
      }
    })
  })

  describe('a comment on a word', () => {
    it('is anchored once after Enter before the word', async () => {
      const out = await saved(COMMENT_P, enter('before ', 7), COMMENTS)
      expect(out.comment).toEqual([1, 1, 1])
      expect(out.texts).toEqual(['before ', 'marked after'])
    })

    it('is anchored once after Enter inside the word', async () => {
      const out = await saved(COMMENT_P, enter('marked', 3), COMMENTS)
      expect(out.comment).toEqual([1, 1, 1])
      expect(out.texts).toEqual(['before mar', 'ked after'])
      expect(out.body.indexOf('commentReference')).toBeLessThan(out.body.indexOf('ked'))
    })

    it('is anchored once after Enter behind the word', async () => {
      const out = await saved(COMMENT_P, enter('marked', 6), COMMENTS)
      expect(out.comment).toEqual([1, 1, 1])
    })

    it('goes with the word to another paragraph', async () => {
      const out = await saved(COMMENT_P + SECOND, moveToEnd('marked', 0, 6), COMMENTS)
      expect(out.comment).toEqual([1, 1, 1])
      expect(out.texts).toEqual(['before  after', 'secondmarked'])
      expect(out.body.indexOf('commentRangeStart')).toBeGreaterThan(out.body.indexOf('second'))
    })

    it('stays where it was when half of the word moves to another paragraph', async () => {
      const out = await saved(COMMENT_P + SECOND, moveToEnd('marked', 3, 3), COMMENTS)
      expect(out.comment).toEqual([1, 1, 1])
      expect(out.texts).toEqual(['before mar after', 'secondked'])
      expect(out.body.indexOf('commentReference')).toBeLessThan(out.body.indexOf('second'))
    })

    it('loses its anchors when the word is deleted', async () => {
      const out = await saved(COMMENT_P, remove('marked', 0, 6), COMMENTS)
      expect(out.comment).toEqual([0, 0, 0])
      expect(out.texts).toEqual(['before  after'])
    })

    it('keeps its anchors when part of the word is deleted', async () => {
      const out = await saved(COMMENT_P, remove('marked', 0, 3), COMMENTS)
      expect(out.comment).toEqual([1, 1, 1])
      if (!rebuild) expect(out.kinds).toEqual(['xml'])
    })

    it('is anchored once when its paragraph is joined to the one before or after', async () => {
      const before = await saved(PLAIN + COMMENT_P, joinBefore('before '), COMMENTS)
      expect(before.comment).toEqual([1, 1, 1])
      expect(before.texts).toEqual(['firstbefore marked after'])
      const after = await saved(COMMENT_P + PLAIN, joinBefore('first'), COMMENTS)
      expect(after.comment).toEqual([1, 1, 1])
      expect(after.texts).toEqual(['before marked afterfirst'])
    })
  })

  describe('a comment from one paragraph into the next', () => {
    it.each([
      ['text before it', type('alpha', 2, 'X')],
      ['its text in the first paragraph', type('beta', 2, 'X')],
      ['its text in the second paragraph', type('gamma', 2, 'X')],
      ['text behind it', type('delta', 2, 'X')],
      ['its first paragraph, emptied of commented text', remove('beta', 0, 4)],
      ['its second paragraph, emptied of commented text', remove('gamma', 0, 5)],
      ['its first paragraph, split', enter('beta', 2)],
    ])('is anchored once after an edit to %s', async (_what, edit) => {
      const out = await saved(SPANNING, edit, COMMENTS)
      expect(out.comment).toEqual([1, 1, 1])
    })
  })

  describe('a bookmark around a word', () => {
    it.each([
      ['is deleted', BOOKMARK_P, remove('marked', 0, 6)],
      ['moves to another paragraph', BOOKMARK_P + SECOND, moveToEnd('marked', 0, 6)],
      ['half moves to another paragraph', BOOKMARK_P + SECOND, moveToEnd('marked', 3, 3)],
      ['is split by Enter', BOOKMARK_P, enter('marked', 3)],
      ['has Enter pressed before it', BOOKMARK_P, enter('marked', 0)],
      ['has the next paragraph joined to it', BOOKMARK_P + PLAIN, joinBefore('first')],
    ])('is there once, start and end, when the word %s', async (_what, body, edit) => {
      const out = await saved(body, edit)
      expect(out.bookmark).toEqual([1, 1])
    })
  })

  describe('text in a wrapper the editor does not model', () => {
    const SMART = P(
      R('abc ') +
        `<w:smartTag w:uri="urn:x" w:element="place">${R('xyz')}</w:smartTag>` +
        R(' def'),
    )

    it('is edited inside the wrapper', async () => {
      const out = await saved(SMART, type('xyz', 1, 'Q'))
      expect(out.texts).toEqual(['abc xQyz def'])
      if (!rebuild) {
        expect(out.kinds).toEqual(['xml'])
        expect(out.body).toContain(
          `<w:smartTag w:uri="urn:x" w:element="place">${R('xQyz')}</w:smartTag>`,
        )
      }
    })

    it('does not take the text of a rewritten paragraph', async () => {
      const out = await saved(SMART, rewrite('abc ', 'New sentence.'))
      expect(out.texts).toEqual(['New sentence.'])
      expect(out.kinds).toEqual(['generated'])
    })
  })

  describe('tracked changes', () => {
    const REVISED = P(
      R('keep ') +
        `<w:ins w:id="1" w:author="Alice" w:date="2026-07-01T10:00:00Z">${R('added')}</w:ins>` +
        '<w:del w:id="2" w:author="Alice" w:date="2026-07-01T10:00:00Z"><w:r><w:delText xml:space="preserve"> gone</w:delText></w:r></w:del>' +
        R(' tail'),
    )

    it('typing with tracking on is saved as an insertion, not as plain text', async () => {
      const out = await saved(P(R('plain words')), (editor) => {
        const storage = editor.storage.trackChanges as TrackChangesStorage
        storage.enabled = true
        storage.author = 'Tester'
        editor.commands.insertContentAt(posOf(editor, 'plain', 5), ' new')
      })
      expect(out.kinds).toEqual(['generated'])
      expect(out.body).toMatch(/<w:ins [^>]*w:author="Tester"[^>]*><w:r><w:t[^>]*> new<\/w:t>/)
      expect(out.texts).toEqual(['plain new words'])
    })

    it('deleting with tracking on is saved as a deletion', async () => {
      const out = await saved(P(R('plain words')), (editor) => {
        const storage = editor.storage.trackChanges as TrackChangesStorage
        storage.enabled = true
        storage.author = 'Tester'
        const at = posOf(editor, 'plain')
        editor.commands.deleteRange({ from: at, to: at + 6 })
      })
      expect(out.kinds).toEqual(['generated'])
      expect(out.body).toMatch(/<w:del [^>]*w:author="Tester"[^>]*><w:r><w:delText[^>]*>plain </)
    })

    const resolve =
      (kind: 'ins' | 'del', action: 'accept' | 'reject'): Edit =>
      (editor) => {
        const range = collectRevisions(editor.state.doc).find((r) => r.kind === kind)!
        applyRevisions(editor, [range], action)
      }

    it.each([
      ['accepted', 'accept', 'keep added gone tXail'],
      ['rejected', 'reject', 'keep  gone tXail'],
    ] as const)(
      'one insertion %s and a text edit: the deletion stays as it was',
      async (_name, action, text) => {
        const out = await saved(REVISED, (editor) => {
          resolve('ins', action)(editor)
          type('tail', 1, 'X')(editor)
        })
        expect(count(out.body, '<w:ins ')).toBe(0)
        expect(out.body).toMatch(
          /<w:del [^>]*w:author="Alice"[^>]*><w:r><w:delText xml:space="preserve"> gone<\/w:delText>/,
        )
        expect(out.texts).toEqual([text])
      },
    )

    it.each([
      ['accepted', 'accept', 'keep added tXail'],
      ['rejected', 'reject', 'keep added gone tXail'],
    ] as const)(
      'one deletion %s and a text edit: the insertion stays as it was',
      async (_name, action, text) => {
        const out = await saved(REVISED, (editor) => {
          resolve('del', action)(editor)
          type('tail', 1, 'X')(editor)
        })
        expect(count(out.body, '<w:del ')).toBe(0)
        expect(out.body).toMatch(/<w:ins [^>]*w:author="Alice"[^>]*><w:r><w:t[^>]*>added<\/w:t>/)
        expect(out.texts).toEqual([text])
      },
    )
  })
})
