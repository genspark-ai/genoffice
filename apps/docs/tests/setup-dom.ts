import { afterAll } from 'vitest'
/**
 * jsdom has no layout and leaves Range without the rectangle readers every
 * browser has. The editor scrolls its selection into view a frame after a
 * focus command; without them that frame throws outside any test.
 */
const none = { length: 0, item: () => null, [Symbol.iterator]: [][Symbol.iterator] }
if (typeof Range !== 'undefined') {
  Range.prototype.getClientRects ??= () => none as unknown as DOMRectList
  Range.prototype.getBoundingClientRect ??= () => new DOMRect()
}

// an editor a test never destroyed keeps window timers; one firing after the
// file's jsdom is torn down fails the whole run outside any test
if (typeof window !== 'undefined') {
  const pending = new Set<unknown>()
  const set = window.setTimeout.bind(window) as (...args: unknown[]) => unknown
  window.setTimeout = ((handler: unknown, ...rest: unknown[]) => {
    const id = set(
      (...args: unknown[]) => {
        pending.delete(id)
        if (typeof handler === 'function') handler(...args)
      },
      ...rest,
    )
    pending.add(id)
    return id
  }) as unknown as typeof window.setTimeout
  afterAll(() => {
    for (const id of pending) window.clearTimeout(id as number)
    pending.clear()
  })
}
