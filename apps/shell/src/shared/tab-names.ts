/**
 * Telling apart open tabs that carry the same name.
 *
 * Two files called "Report.docx" read the same on the strip, in the hover card
 * and in the tab list. Where that happens — and only there — each one is given
 * the folder it is in, as much of the path as it takes to differ from the
 * others: "Project A" and "Project B", or "a/drafts" and "b/drafts" when the
 * folders have the same name too.
 *
 * Free of Electron and the DOM: the strip, the card and the list all ask here.
 */

export interface NamedTab {
  id: string
  title: string
  /** absent while the document has no file yet */
  filePath?: string
}

/** the folders a path runs through, outermost first, without the file itself */
function folderParts(filePath: string): string[] {
  return filePath.split(/[\\/]+/).slice(0, -1)
}

/**
 * The folder label of every tab whose name another open tab shares, by tab id.
 * A tab with a name of its own, or without a file, has no entry.
 */
export function tabFolderLabels(tabs: readonly NamedTab[]): Map<string, string> {
  const byTitle = new Map<string, NamedTab[]>()
  for (const tab of tabs) {
    const same = byTitle.get(tab.title)
    if (same) same.push(tab)
    else byTitle.set(tab.title, [tab])
  }
  const labels = new Map<string, string>()
  for (const same of byTitle.values()) {
    if (same.length < 2) continue
    const filed = same.flatMap((tab) =>
      tab.filePath ? [{ id: tab.id, parts: folderParts(tab.filePath) }] : [],
    )
    // one more folder at a time, until every label is the only one of its kind
    const deepest = Math.max(0, ...filed.map((entry) => entry.parts.length))
    for (let depth = 1; depth <= Math.max(deepest, 1); depth++) {
      const tails = filed.map((entry) => entry.parts.slice(-depth).join('/'))
      const settled = new Set(tails).size === tails.length || depth >= deepest
      if (!settled) continue
      filed.forEach((entry, index) => {
        // a file at the root of a drive has no folder to name but the root
        labels.set(entry.id, tails[index] || '/')
      })
      break
    }
  }
  return labels
}

/** a tab's name with the folder that tells it from its namesakes: "Report.docx — Project A" */
export function tabNameWithFolder(title: string, folder: string | undefined): string {
  return folder ? `${title} — ${folder}` : title
}
