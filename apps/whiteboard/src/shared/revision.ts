/** Numbers each distinct object, so undoing back to an earlier board gives its number back. */
export function revisionCounter<T extends object>(first: T): (value: T) => number {
  const ids = new WeakMap<T, number>([[first, 0]])
  let next = 1
  return (value) => {
    let id = ids.get(value)
    if (id === undefined) ids.set(value, (id = next++))
    return id
  }
}
