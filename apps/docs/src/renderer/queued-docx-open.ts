import type { DocsEditorApi, OpenDocxResult } from '../shared/ipc'
import { fetchDocBytes } from './doc-bytes'
import type { ModelLayoutReservation } from './model-layout-port'
import { beginDocxParse, type DocxParse, type ParseOffThreadOptions } from './parse-off-thread'

export interface QueuedDocxOpen {
  result: OpenDocxResult
  begin?: Promise<DocxParse | undefined>
  layout?: ModelLayoutReservation
}

/** Start the native tab's assigned file independently of the editor bundle. */
export function prepareQueuedDocxOpen(
  host?: Pick<DocsEditorApi, 'consumeQueuedTabOpenDocx'>,
  opening?: ParseOffThreadOptions['opening'],
): Promise<QueuedDocxOpen | null> {
  const queued = host?.consumeQueuedTabOpenDocx?.()
  if (!queued) return Promise.resolve(null)
  const prepared = queued.then((open) => {
    const result = open?.result
    if (!open || !result || 'needsPassword' in result || result.hosted) return open
    const begin = (
      result.data ? Promise.resolve(new Uint8Array(result.data)) : fetchDocBytes(result.dataUrl)
    ).then((bytes) =>
      bytes.byteLength
        ? beginDocxParse(bytes, {
            owned: true,
            ...(opening && result.openingRecoveryToken ? { opening } : {}),
          })
        : undefined,
    )
    void begin.catch(() => {})
    return { result, begin }
  })
  void prepared.catch(() => {})
  return prepared
}
