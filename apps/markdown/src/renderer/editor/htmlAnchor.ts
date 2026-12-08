import { Node } from '@tiptap/core'

/** An empty `<a id="…"></a>` (or `name`) written as raw HTML: a place a `#fragment` link can land. */
export const HtmlAnchor = Node.create({
  name: 'htmlAnchor',
  group: 'inline',
  inline: true,
  atom: true,
  selectable: false,

  addAttributes() {
    return {
      id: { default: '' },
      attr: { default: 'id' },
      // whitespace written inside the anchor: it may be all that separates two words
      space: { default: '' },
    }
  },

  parseHTML() {
    return [
      {
        tag: 'a:not([href])',
        // above the link mark, and only when empty: an anchor around text keeps its text
        priority: 60,
        getAttrs: (el) => {
          const attr = el.hasAttribute('id') ? 'id' : 'name'
          const id = el.getAttribute('data-html-anchor') ?? el.getAttribute(attr) ?? ''
          if (!id || el.children.length || el.textContent?.trim()) return false
          return {
            id,
            attr: el.getAttribute('data-anchor-attr') ?? attr,
            space: el.textContent ?? '',
          }
        },
      },
    ]
  },

  // not a live `id`: document text must not collide with the app's own element ids
  renderHTML({ node }) {
    const attrs = { 'data-html-anchor': node.attrs.id, 'data-anchor-attr': node.attrs.attr }
    return node.attrs.space ? ['a', attrs, node.attrs.space] : ['a', attrs]
  },

  renderMarkdown: (node) => {
    const attr = node.attrs?.attr === 'name' ? 'name' : 'id'
    const id = String(node.attrs?.id ?? '').replace(/"/g, '&quot;')
    return `<a ${attr}="${id}">${String(node.attrs?.space ?? '')}</a>`
  },
})
