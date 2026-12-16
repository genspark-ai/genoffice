import type { Plugin } from 'vite'

/**
 * prosemirror-view builds and extends a DecorationSet by walking the children
 * of a node and, for each child, scanning every decoration not yet placed
 * (`takeSpansForNode`). A streamed chunk of a long document adds tens of
 * thousands of decorations to a document of tens of thousands of top-level
 * blocks: (blocks × decorations) per chunk, seconds of frozen page on a
 * 600-page file.
 *
 * Both callers (buildTree and DecorationSet.addInner) walk siblings in order,
 * so each call's offset is at least the previous call's end. A span whose
 * start lies at or before a sibling's end can never be taken by a later
 * sibling, so one pass over the spans sorted by start serves the whole walk.
 * The result is the same spans, in the same order, nulled out of the array
 * the same way; a call that breaks the pattern starts a new pass.
 */

/** the upstream function, verbatim; the build fails if prosemirror-view changes it */
export const ORIGINAL_TAKE_SPANS = `function takeSpansForNode(spans, node, offset) {
    if (node.isLeaf)
        return null;
    let end = offset + node.nodeSize, found = null;
    for (let i = 0, span; i < spans.length; i++) {
        if ((span = spans[i]) && span.from > offset && span.to < end) {
            (found || (found = [])).push(span);
            spans[i] = null;
        }
    }
    return found;
}`

export const FAST_TAKE_SPANS = `const takeSpansPass = new WeakMap();
function takeSpansForNode(spans, node, offset) {
    if (node.isLeaf)
        return null;
    let end = offset + node.nodeSize, found = null;
    if (spans.length < 64) {
        for (let i = 0, span; i < spans.length; i++) {
            if ((span = spans[i]) && span.from > offset && span.to < end) {
                (found || (found = [])).push(span);
                spans[i] = null;
            }
        }
        return found;
    }
    let pass = takeSpansPass.get(spans);
    if (!pass || offset < pass.end || pass.length !== spans.length) {
        let order = [];
        for (let i = 0; i < spans.length; i++)
            if (spans[i])
                order.push(i);
        order.sort((a, b) => spans[a].from - spans[b].from || a - b);
        pass = { order, cursor: 0, end: 0, length: spans.length };
        takeSpansPass.set(spans, pass);
    }
    let order = pass.order, i = pass.cursor, taken = null;
    for (; i < order.length; i++) {
        let span = spans[order[i]];
        if (!span)
            continue;
        if (span.from >= end)
            break;
        if (span.from > offset && span.to < end)
            (taken || (taken = [])).push(order[i]);
    }
    pass.cursor = i;
    pass.end = end;
    if (!taken)
        return null;
    taken.sort((a, b) => a - b);
    found = [];
    for (let k = 0; k < taken.length; k++) {
        found.push(spans[taken[k]]);
        spans[taken[k]] = null;
    }
    return found;
}`

/** swaps prosemirror-view's quadratic takeSpansForNode for FAST_TAKE_SPANS */
export function prosemirrorFastSpans(): Plugin {
  return {
    name: 'genoffice:prosemirror-fast-spans',
    enforce: 'pre',
    transform(code, id) {
      if (!/[\\/]prosemirror-view[\\/]dist[\\/]index\.js$/.test(id.split('?')[0])) return null
      if (!code.includes(ORIGINAL_TAKE_SPANS)) {
        this.error(
          'prosemirror-view changed takeSpansForNode: review vite-prosemirror-spans.ts against the new version',
        )
      }
      return { code: code.replace(ORIGINAL_TAKE_SPANS, FAST_TAKE_SPANS), map: null }
    },
  }
}
