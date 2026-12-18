import type { Node as PmNode } from '@tiptap/pm/model'
import { Plugin, type PluginKey, type Transaction } from '@tiptap/pm/state'
import type { DecorationSet, EditorProps } from '@tiptap/pm/view'

type BuildTypography = (doc: PmNode) => DecorationSet

/** The native editor requests the complete set. A detached model has no use
 * for it until it actually mounts a native view. */
export interface TypographyState {
  readonly resolved: DecorationSet | undefined
  whole(): DecorationSet
}

const windowBuilders = new WeakMap<object, BuildTypography>()

/** These providers depend only on complete top-level blocks. Other plugins
 * still project from the full revision so cross-block spans are not clipped. */
export function blockLocalTypography(
  key: PluginKey<TypographyState>,
  build: BuildTypography,
  update: (tr: Transaction, previous: DecorationSet) => DecorationSet,
  rebuild?: (tr: Transaction) => boolean,
  handleDOMEvents?: EditorProps['handleDOMEvents'],
): Plugin<TypographyState> {
  const revision = (doc: PmNode, value?: DecorationSet): TypographyState => ({
    get resolved() {
      return value
    },
    whole: () => (value ??= build(doc)),
  })
  const plugin = new Plugin<TypographyState>({
    key,
    state: {
      init: (_, state) => revision(state.doc),
      apply: (tr, previous) => {
        if (rebuild?.(tr)) return revision(tr.doc)
        if (!tr.docChanged) return previous
        const old = previous.resolved
        return revision(tr.doc, old && update(tr, old))
      },
    },
    props: {
      decorations: (state) => key.getState(state)?.whole(),
      handleDOMEvents,
    },
  })
  windowBuilders.set(plugin, build)
  return plugin
}

export function windowTypography(plugin: Plugin) {
  return windowBuilders.get(plugin)
}
