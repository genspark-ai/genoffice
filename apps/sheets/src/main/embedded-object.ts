/** The file an embedded object holds, out of the workbook as a copy and opened. */
import { randomUUID } from 'node:crypto'
import { mkdir, rm, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { opensAsProgram } from '@genoffice/electron-utils/program-files'
import type { EmbeddedFile } from '../../../../packages/compound-file/src'
import type { WorkbookOpenObjectRequest, WorkbookOpenObjectResult } from '../shared/desktop-api'

export const EMBEDDED_COPIES_DIR = 'genoffice-embedded-objects'

export interface EmbeddedCopyHost {
  readonly tempRoot: string
  /** shows a dialog; resolves to the index of the button pressed */
  readonly say: (options: {
    type: 'warning' | 'question'
    message: string
    detail: string
    buttons?: string[]
    defaultId?: number
    cancelId?: number
  }) => Promise<number>
  /** a GenOffice tab for the file; false when no app here takes its type */
  readonly openInSuite: (path: string) => boolean
  /** the system's app for the file; '' when it opened */
  readonly openWithSystem: (path: string) => Promise<string>
}

/**
 * The workbook may come from anyone: a program is never handed to the system,
 * and a file of the sender's choosing (a Package object's) or one that another
 * application opens only after a yes.
 * The copy sits in a folder of its own, so what opens it never touches the
 * workbook's bytes.
 */
export async function openEmbeddedCopy(
  file: EmbeddedFile,
  labels: WorkbookOpenObjectRequest['labels'],
  host: EmbeddedCopyHost,
): Promise<WorkbookOpenObjectResult> {
  if (opensAsProgram(file.fileName)) {
    await host.say({ type: 'warning', message: labels.blocked, detail: file.fileName })
    return 'asked'
  }
  const agreed = async (): Promise<boolean> =>
    (await host.say({
      type: 'question',
      buttons: [labels.open, labels.cancel],
      defaultId: 1,
      cancelId: 1,
      message: labels.ask.replace('{name}', file.fileName),
      detail: labels.warn,
    })) === 0
  if (file.packaged && !(await agreed())) return 'asked'
  const dir = join(host.tempRoot, EMBEDDED_COPIES_DIR, randomUUID())
  await mkdir(dir, { recursive: true })
  const path = join(dir, file.fileName)
  await writeFile(path, file.data, { flag: 'wx' })
  if (host.openInSuite(path)) return 'opened'
  // another application opens it as a file made here, without the caution it has for a download
  if (!file.packaged && !(await agreed())) {
    await rm(dir, { recursive: true, force: true }).catch(() => undefined)
    return 'asked'
  }
  return (await host.openWithSystem(path)) === '' ? 'opened' : 'failed'
}
