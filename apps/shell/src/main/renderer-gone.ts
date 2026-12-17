/**
 * A document renderer that dies (out of memory, a crash, killed by the OS)
 * left its tab blank: nothing in the main process watched for it, so a
 * document too large for the memory a machine has free looked like a file
 * that never opened. This records what is known about the loss under
 * userData and offers to reopen the document through the regular open path
 * (which may pick a lighter open tier) or close its tab.
 */
export interface GoneDocumentInfo {
  kind: string
  title: string
  filePath?: string
}

export interface GoneDetails {
  reason: string
  exitCode: number
}

export type GoneStringKey =
  | 'rendererGoneTitle'
  | 'rendererGoneBody'
  | 'rendererGoneTaskLimit'
  | 'rendererGoneReopen'
  | 'watchdogClose'

export interface RendererGoneDeps {
  /** the document tab a renderer showed; null for chrome renderers and tabs already closed */
  describe: (webContentsId: number) => GoneDocumentInfo | null
  /** writes the diagnostics record; best effort */
  record: (name: string, data: unknown) => Promise<void>
  /** shows the prompt and resolves with the index of the button pressed */
  ask: (options: {
    message: string
    detail: string
    buttons: string[]
    defaultId: number
    cancelId: number
  }) => Promise<number>
  /** closes the dead tab (no save prompt can run in a dead renderer) */
  closeTab: (webContentsId: number) => Promise<void> | void
  /** opens a file the way the user would */
  reopen: (filePath: string) => void
  t: (key: GoneStringKey, params?: Record<string, string | number>) => string
  /** app.getAppMetrics() and process.getSystemMemoryInfo(), for the record */
  metrics?: () => unknown
  /** the task limit refusing new threads right now, if one is (Linux) */
  taskLimit?: () => { limit: number } | null
  now?: () => number
}

/**
 * A renderer ended on purpose exits cleanly: closing or hibernating a tab
 * closes its webContents, and quitting ends them all. Anything else lost the
 * document under the user.
 */
export function isUnexpectedGone(reason: string): boolean {
  return reason !== 'clean-exit'
}

/** what the user is told and offered when a document's renderer is gone */
export async function handleRendererGone(
  webContentsId: number,
  details: GoneDetails,
  deps: RendererGoneDeps,
): Promise<'ignored' | 'reopened' | 'closed'> {
  if (!isUnexpectedGone(details.reason)) return 'ignored'
  // Electron names memory itself; anything else may be a refused thread
  const taskLimit = details.reason === 'oom' ? null : (deps.taskLimit?.() ?? null)
  const info = deps.describe(webContentsId)
  if (!info) return 'ignored'
  const stamp = (deps.now ?? Date.now)()
  try {
    await deps.record(`renderer-gone-${stamp}.json`, {
      at: new Date(stamp).toISOString(),
      reason: details.reason,
      exitCode: details.exitCode,
      document: info,
      taskLimit: taskLimit ?? undefined,
      metrics: deps.metrics?.(),
    })
  } catch {
    /* diagnostics are best effort and must never stand in the way of the prompt */
  }
  const reopenable = info.filePath !== undefined
  const buttons = reopenable
    ? [deps.t('rendererGoneReopen'), deps.t('watchdogClose')]
    : [deps.t('watchdogClose')]
  let response = buttons.length - 1
  try {
    response = await deps.ask({
      message: deps.t('rendererGoneTitle'),
      detail: taskLimit
        ? deps.t('rendererGoneTaskLimit', {
            title: info.title,
            reason: details.reason,
            limit: taskLimit.limit,
          })
        : deps.t('rendererGoneBody', { title: info.title, reason: details.reason }),
      buttons,
      // reopening under a limit still in force only fails again
      defaultId: taskLimit ? buttons.length - 1 : 0,
      cancelId: buttons.length - 1,
    })
  } catch {
    /* a failed prompt still clears the dead tab below */
  }
  // the tab shows nothing any more either way: a reopen starts a fresh one
  await deps.closeTab(webContentsId)
  if (reopenable && response === 0) {
    deps.reopen(info.filePath!)
    return 'reopened'
  }
  return 'closed'
}
