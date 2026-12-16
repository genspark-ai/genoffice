/// Messages between the page and the formula worker (`formula-worker.ts`)
/// besides Univer's own RPC traffic. They travel on the same channel, so an
/// update always reaches the worker before the mutations sent after it.
/// Univer's RPC ignores message types it does not know.
import type { Lang } from '@genoffice/i18n'

export interface FormulaWorkerUpdate {
  type: 'genoffice-formula-worker-update'
  lang?: Lang
  /// The workbook's saved path, for CELL("filename"); null when never saved.
  path?: string | null
}

export function isFormulaWorkerUpdate(data: unknown): data is FormulaWorkerUpdate {
  return (
    typeof data === 'object' &&
    data !== null &&
    (data as { type?: unknown }).type === 'genoffice-formula-worker-update'
  )
}

export interface FormulaWorker {
  /// Goes to `UniverSheetsCorePreset({ workerURL })`.
  worker: Worker
  /// Sends the language and path when they differ from what was last sent.
  sync(lang: Lang, path: string | null): void
}

export function startFormulaWorker(lang: Lang, path: string | null): FormulaWorker {
  const worker = new Worker(new URL('./formula-worker.ts', import.meta.url), { type: 'module' })
  let sentLang: Lang | undefined
  let sentPath: string | null | undefined
  const sync = (nextLang: Lang, nextPath: string | null): void => {
    if (nextLang === sentLang && nextPath === sentPath) return
    sentLang = nextLang
    sentPath = nextPath
    const update: FormulaWorkerUpdate = {
      type: 'genoffice-formula-worker-update',
      lang: nextLang,
      path: nextPath,
    }
    worker.postMessage(update)
  }
  sync(lang, path)
  return { worker, sync }
}
