import { extractJsonObject } from './lenient-json'

type Json = Record<string, unknown>
const isObject = (v: unknown): v is Json => !!v && typeof v === 'object' && !Array.isArray(v)

/**
 * Applies a patch to a page spec: `{"changes":[{"element":"3.1","set":{…}}]}`,
 * where "element" is the path the review names an element by and "set" holds
 * the fields to replace. Children are not a field to set: that is a rewrite.
 */
export function applyPagePatch(
  specRaw: string,
  patchRaw: string,
): { ok: true; spec: string } | { ok: false; error: string } {
  const spec = extractJsonObject(specRaw)
  if (!spec.ok) return spec
  const patch = extractJsonObject(patchRaw)
  if (!patch.ok) return patch
  const changes = isObject(patch.value) ? patch.value.changes : undefined
  if (!Array.isArray(changes) || changes.length === 0)
    return { ok: false, error: 'the patch has no "changes"' }
  for (const change of changes) {
    if (!isObject(change) || !isObject(change.set) || Object.keys(change.set).length === 0)
      return { ok: false, error: 'a change needs an "element" and a "set" object' }
    // A JSON number cannot tell 3 from 3.0 or 1.1 from 1.10: only a string names a child.
    const path =
      typeof change.element === 'number' && !Number.isInteger(change.element)
        ? ''
        : String(change.element ?? '')
    if (!/^\d+(\.\d+)*$/.test(path)) return { ok: false, error: `no element "${path}"` }
    let list: unknown = isObject(spec.value) ? spec.value.elements : undefined
    let target: Json | undefined
    for (const index of path.split('.')) {
      const entry: unknown = Array.isArray(list) ? list[Number(index)] : undefined
      if (!isObject(entry)) return { ok: false, error: `no element "${path}"` }
      target = entry
      list = entry.children
    }
    if ('children' in change.set || 'type' in change.set)
      return { ok: false, error: `element "${path}": a patch does not set children or type` }
    if (typeof change.element === 'number' && Array.isArray(target!.children))
      return { ok: false, error: `element ${path}: a container or its child is named by a string` }
    Object.assign(target!, change.set)
  }
  return { ok: true, spec: JSON.stringify(spec.value) }
}
