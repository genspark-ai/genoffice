import { expect, test } from '@playwright/test'
import { build } from 'esbuild'
import { resolve } from 'node:path'

test('single-paragraph CJK edits preserve unrelated decorations without reading their geometry', async ({
  page,
}) => {
  const bundle = await build({
    stdin: {
      resolveDir: resolve(__dirname, '..'),
      loader: 'ts',
      contents: `
        import { Editor, Node } from '@tiptap/core';
        import { CjkPunctShrinkExtension, cjkPunctShrinkPluginKey, DOC_CSS_COMMITTED_EVENT }
          from './apps/docs/src/renderer/editor/cjk-punct-shrink';
        const Doc = Node.create({ name: 'doc', topNode: true, content: 'block+' });
        const Text = Node.create({ name: 'text', group: 'inline' });
        const Paragraph = Node.create({
          name: 'paragraph', group: 'block', content: 'inline*',
          addAttributes: () => ({ dropCap: { default: false, renderHTML: a => a.dropCap ? {class: 'has-drop-cap'} : {} } }),
          parseHTML: () => [{ tag: 'p' }], renderHTML: ({HTMLAttributes}) => ['p', HTMLAttributes, 0],
        });
        window.measureLocalCjkEdit = async (text, { coupled, joined, replaceUnchanged, editPunctuation, ime }) => {
          const root = document.createElement('article');
          root.style.width = '169px';
          document.body.append(root);
          const paragraph = { type: 'docParagraph', attrs: {dropCap: coupled}, content: [{ type: 'text', text }] };
          const editor = new Editor({
            element: root,
            extensions: [Doc, Text, Paragraph.extend({ name: 'docParagraph' }), CjkPunctShrinkExtension],
            content: { type: 'doc', content: [
              { type: 'docParagraph', content: [{ type: 'text', text: editPunctuation ? text : 'ABC 中文' }] },
              paragraph,
              paragraph,
            ] },
          });
          try {
            editor.storage.cjkPunctShrink.enabled = true;
            editor.storage.cjkPunctShrink.legacyLayout = true;
            if (joined) editor.view.dom.firstElementChild.classList.add('doc-para-join-head');
            document.dispatchEvent(new Event(DOC_CSS_COMMITTED_EVENT));
            const decorations = () => {
              const leading = editor.state.doc.firstChild.nodeSize;
              return cjkPunctShrinkPluginKey.getState(editor.state).find(leading + 1)
                .map(({ from, to, spec, type }) => [from - leading, to - leading, type.attrs.style, spec.hang]);
            };

            const leadingDecorations = (set, doc) => set.find(1, doc.firstChild.nodeSize - 1)
              .map(({ from, to, spec, type }) => [from, to, type.attrs.style, spec.hang]);
            let mappedBefore;
            let untouchedReads = 0;
            let compositionTransactions = 0;
            if (ime) {
              editor.on('transaction', ({ transaction }) => {
                if (editor.view.composing && transaction.docChanged) compositionTransactions++;
              });
              editor.view.focus();
              editor.commands.setTextSelection(3);
              await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)));
            }
            const previous = decorations();
            const width = Object.getOwnPropertyDescriptor(HTMLElement.prototype, 'offsetWidth');
            Object.defineProperty(HTMLElement.prototype, 'offsetWidth', { ...width, get() {
              if (this.parentElement === editor.view.dom && this !== editor.view.dom.firstElementChild)
                untouchedReads++;
              return width.get.call(this);
            } });
            try {
              if (ime) {
                await new Promise(resolve => { window.finishMeasuredIme = resolve; });
                delete window.finishMeasuredIme;
              } else {
                const revision = editor.state.tr.insertText('試', 3);
                if (replaceUnchanged) {
                  const start = revision.doc.firstChild.nodeSize + 1;
                  revision.insertText(text, start, start + text.length);
                }
                const mapped = cjkPunctShrinkPluginKey.getState(editor.state).map(revision.mapping, revision.doc);
                mappedBefore = leadingDecorations(mapped, revision.doc);
                editor.view.dispatch(revision);
              }
            } finally {
              Object.defineProperty(HTMLElement.prototype, 'offsetWidth', width);
            }
            const origin = editor.view.dom.firstElementChild.getBoundingClientRect();
            const caret = editor.view.coordsAtPos(ime ? editor.state.selection.head : editPunctuation ? 24 : 4);
            return {
              untouchedReads, previous, offscreen: decorations(), mappedBefore, compositionTransactions, head: editor.state.selection.head,
              leadingAfter: leadingDecorations(cjkPunctShrinkPluginKey.getState(editor.state), editor.state.doc),
              text: editor.state.doc.firstChild.textContent, caret: [caret.left - origin.left, caret.top - origin.top],
            };
          } finally {
            editor.destroy();
            root.remove();
          }
        };
      `,
    },
    bundle: true,
    write: false,
    format: 'esm',
  })
  await page.setContent(`<style>
    article { font: 16px/19px "Noto Sans CJK SC", SimSun, sans-serif; font-kerning: none; }
    p { margin: 0; text-align: justify; }
    .doc-inline-img--wrap-square-left { float: left; width: 46px; height: 38px; }
    .page-gap-inline { display: inline-block; width: 100%; height: 31px; }
  </style>`)
  await page.addScriptTag({ type: 'module', content: bundle.outputFiles[0].text })
  await page.waitForFunction(() => 'measureLocalCjkEdit' in window)
  const text = '文字標點，留意「文章」如何換行。（正文，標點。文字看下一行。'.repeat(3)
  const edits = await page.evaluate((input) => {
    const { measureLocalCjkEdit } = window as unknown as {
      measureLocalCjkEdit: (
        text: string,
        options: {
          ime?: boolean
          coupled?: boolean
          joined?: boolean
          replaceUnchanged?: boolean
          editPunctuation?: boolean
        },
      ) => Promise<{
        untouchedReads: number
        previous: unknown[]
        offscreen: unknown[]
        mappedBefore: unknown[]
        leadingAfter: unknown[]
        text: string
        caret: number[]
      }>
    }
    return Promise.all([
      measureLocalCjkEdit(input, {}),
      measureLocalCjkEdit(input, { coupled: true }),
      measureLocalCjkEdit(input, { replaceUnchanged: true }),
      measureLocalCjkEdit(input, { editPunctuation: true }),
      measureLocalCjkEdit(input, { editPunctuation: true, coupled: true }),
      measureLocalCjkEdit(input, { joined: true }),
    ])
  }, text)
  const session = await page.context().newCDPSession(page)
  async function typeComposition(coupled: boolean) {
    const pending = page.evaluate(
      ({ text, coupled }) =>
        (
          window as unknown as {
            measureLocalCjkEdit(
              text: string,
              options: { ime: true; editPunctuation: true; coupled: boolean },
            ): Promise<{
              text: string
              head: number
              untouchedReads: number
              compositionTransactions: number
              previous: unknown[]
              offscreen: unknown[]
              leadingAfter: unknown[]
              caret: number[]
            }>
          }
        ).measureLocalCjkEdit(text, { ime: true, editPunctuation: true, coupled }),
      { text, coupled },
    )
    await page.waitForFunction(() => 'finishMeasuredIme' in window)
    await session.send('Input.imeSetComposition', {
      text: 'shi',
      selectionStart: 3,
      selectionEnd: 3,
    })
    await session.send('Input.insertText', { text: '試' })
    await page.evaluate(() =>
      (window as unknown as { finishMeasuredIme(): void }).finishMeasuredIme(),
    )
    return pending
  }
  const committed = await typeComposition(false)
  const full = await typeComposition(true)
  expect(committed.head).toBe(4)
  expect(committed.text).toBe(text.slice(0, 2) + '試' + text.slice(2))
  expect(committed.compositionTransactions).toBeGreaterThan(0)
  expect(committed.caret).toEqual(full.caret)
  expect(committed.leadingAfter.length).toBeGreaterThan(0)
  expect(committed.leadingAfter).toEqual(full.leadingAfter)
  expect(committed.offscreen).toEqual(committed.previous)
  expect(committed.untouchedReads).toBe(0)
  expect(full.untouchedReads).toBeGreaterThan(0)
  expect(edits[5]!.untouchedReads).toBeGreaterThan(0)
  expect(edits[0]!.previous.length).toBeGreaterThan(0)
  expect(edits[0]!.untouchedReads).toBe(0)
  expect(edits[0]!.offscreen).toEqual(edits[0]!.previous)
  expect(edits[0]!.text).toBe('AB試C 中文')
  expect(edits[1]!.untouchedReads).toBeGreaterThan(0)
  expect(edits[2]!.untouchedReads).toBeGreaterThan(0)
  expect(edits[2]!.offscreen).toEqual(edits[2]!.previous)
  expect(edits[3]!.untouchedReads).toBe(0)
  expect(edits[3]!.leadingAfter).not.toEqual(edits[3]!.mappedBefore)
  expect(edits[3]!.leadingAfter).toEqual(edits[4]!.leadingAfter)
  expect(edits[3]!.caret).toEqual(edits[4]!.caret)
})
