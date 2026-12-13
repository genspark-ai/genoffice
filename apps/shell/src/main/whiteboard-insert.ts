export type InsertKind = 'docs' | 'slides'

export function mostRecentlyActive<T extends { lastActiveAt: number }>(
  tabs: readonly T[],
): T | undefined {
  let latest: T | undefined
  for (const tab of tabs) if (!latest || tab.lastActiveAt > latest.lastActiveAt) latest = tab
  return latest
}

export interface InsertHost<Picture> {
  latestTab(kind: InsertKind): number | undefined
  /** resolves once the new tab takes edits; a tab that never does is closed by the host */
  openBlankTab(kind: InsertKind): Promise<number>
  abandonBlankTab(kind: InsertKind, wcId: number): void
  insert(kind: InsertKind, wcId: number, picture: Picture): Promise<void>
  reveal(kind: InsertKind, wcId: number): void
}

export async function insertIntoLatestTab<Picture>(
  host: InsertHost<Picture>,
  kind: InsertKind,
  picture: Picture,
): Promise<void> {
  const open = host.latestTab(kind)
  const wcId = open ?? (await host.openBlankTab(kind))
  try {
    await host.insert(kind, wcId, picture)
  } catch (error) {
    if (open === undefined) host.abandonBlankTab(kind, wcId)
    throw error
  }
  host.reveal(kind, wcId)
}
