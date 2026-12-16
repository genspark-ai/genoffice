/**
 * The `cfb` package, run in its own VM context with a time limit: on some
 * damaged files its reader never returns (an on-demand sector walk with no
 * cycle check), and a differential test has to survive that to count it.
 */
import { readFileSync } from 'node:fs'
import { createRequire } from 'node:module'
import { createContext, runInContext } from 'node:vm'

const require = createRequire(import.meta.url)
const source = readFileSync(require.resolve('cfb/cfb.js'), 'utf8')

/** `cfb` did not return within the limit */
export class CfbHang extends Error {}

const context = createContext({ module: { exports: {} }, Buffer, process })
runInContext(`${source}\nmodule.exports = CFB;`, context)

function guarded<T>(script: string, args: Record<string, unknown>): T {
  Object.assign(context, args)
  try {
    return runInContext(script, context, { timeout: 1000 }) as T
  } catch (err) {
    if ((err as { code?: string }).code === 'ERR_SCRIPT_EXECUTION_TIMEOUT') throw new CfbHang()
    // errors from the other realm: rethrow as this realm's, keeping the kind
    const e = err as Error
    throw e?.name === 'RangeError' ? new RangeError(e.message) : new Error(e?.message)
  }
}

export interface CFB$Entry {
  name: string
  type: number
  content?: unknown
  clsid?: string
}
export interface CFB$Container {
  FileIndex: CFB$Entry[]
  FullPaths: string[]
}

export const read = (bytes: Uint8Array, options: { type: 'buffer' }): CFB$Container =>
  guarded('module.exports.read(input, options)', { input: bytes, options })
export const write = (container: unknown, options: { type: 'buffer' }): any =>
  guarded('module.exports.write(container, options)', { container, options })
export const utils = {
  cfb_new: (): CFB$Container => guarded('module.exports.utils.cfb_new()', {}),
  cfb_add: (container: unknown, name: string, content: unknown): any =>
    guarded('module.exports.utils.cfb_add(container, name, content)', { container, name, content }),
}
