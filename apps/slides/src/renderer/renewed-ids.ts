/**
 * An edit that reparses the slide gives its objects new ids. Between the edit and the slide that
 * brings them, a pane still names the object by its old one: what it sends then waits here for the
 * new id instead of going to an object that is no longer there.
 */
export function createIdRenewal(): {
  /** an edit is on its way; it resolves with the new ids, old to new */
  track: (edit: Promise<ReadonlyMap<string, string>>) => Promise<void>
  /** the id the object has once every edit on its way has landed */
  resolve: (id: string) => Promise<string>
} {
  let last: Promise<ReadonlyMap<string, string>> | null = null
  return {
    async track(edit) {
      const before = last
      const mine = (async () => {
        const earlier = await before
        const now = await edit.catch((): ReadonlyMap<string, string> => new Map())
        // an id of before the earlier edit leads through both
        return new Map([
          ...now,
          ...[...(earlier ?? [])].map(([a, b]) => [a, now.get(b) ?? b] as const),
        ])
      })()
      last = mine
      await mine
      if (last === mine) last = null
      await edit
    },
    async resolve(id) {
      for (let seen = null as typeof last; last && last !== seen;) {
        seen = last
        id = (await seen).get(id) ?? id
      }
      return id
    },
  }
}
