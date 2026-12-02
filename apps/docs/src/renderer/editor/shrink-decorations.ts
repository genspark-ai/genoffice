import type { Node as ProseMirrorNode } from '@tiptap/pm/model'
import { DecorationSet, type Decoration } from '@tiptap/pm/view'

interface Patch {
  base: DecorationSet
  remove: Decoration[]
  add: Decoration[]
}

const patches = new WeakMap<Decoration[], Patch>()

function keyOf(d: Decoration): string {
  const attrs = (d as unknown as { type?: { attrs?: { style?: string } } }).type?.attrs
  const spec = d.spec as { hang?: boolean; key?: string } | undefined
  return `${d.from}:${d.to}:${attrs?.style ?? ''}:${spec?.hang === true}:${spec?.key ?? ''}`
}

/**
 * Note what separates the decorations in place from the ones a pass is about
 * to dispatch. An edit moves the set along with the text, so most keystrokes
 * change nothing, and rebuilding the set from the full list walks the whole
 * document every time.
 */
export function planDecorations(old: DecorationSet | undefined, next: Decoration[]): void {
  const base = old ?? DecorationSet.empty
  const have = new Map<string, Decoration[]>()
  for (const d of base.find()) {
    const key = keyOf(d)
    const same = have.get(key)
    if (same) same.push(d)
    else have.set(key, [d])
  }
  const add: Decoration[] = []
  for (const d of next) {
    const same = have.get(keyOf(d))
    if (same?.length) same.pop()
    else add.push(d)
  }
  patches.set(next, { base, remove: Array.from(have.values()).flat(), add })
}

type SetParts = { local: unknown; children: unknown }
const SetCtor = DecorationSet as unknown as new (local: unknown, children: unknown) => DecorationSet

/**
 * The plugin state after a pass dispatched `next`. Always a set of its own:
 * the measuring loops and the hyphenation pass run again when the state
 * object changes, as they did when every dispatch rebuilt it.
 */
export function applyDecorations(
  old: DecorationSet,
  doc: ProseMirrorNode,
  next: Decoration[],
): DecorationSet {
  if (next.length === 0) return DecorationSet.empty
  const patch = patches.get(next)
  if (!patch || patch.base !== old || (patch.remove.length + patch.add.length) * 4 > next.length)
    return DecorationSet.create(doc, [...next])
  if (patch.remove.length + patch.add.length === 0) {
    const { local, children } = old as unknown as SetParts
    return new SetCtor(local, children)
  }
  // remove() and add() null out entries of the array they are handed
  return old.remove([...patch.remove]).add(doc, [...patch.add])
}
