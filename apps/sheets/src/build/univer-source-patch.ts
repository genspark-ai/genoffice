import { readFile } from 'node:fs/promises'
import type { Plugin } from 'vite'

export interface UniverSourcePatch {
  readonly name: string
  /** The one file of the package the patch rewrites. */
  readonly entry: RegExp
  /** The package, for the error when that file never went through the build. */
  readonly module: string
  /** The rewritten source, or null when upstream no longer has the expected text. */
  readonly patch: (code: string) => string | null
}

export function univerSourcePatchPlugin({ name, entry, module, patch }: UniverSourcePatch): Plugin {
  // a Univer upgrade that reshapes the code must be looked at, not shipped unpatched
  const patchedOrThrow = (code: string): string => {
    const next = patch(code)
    if (next === null) throw new Error(`${name}: the code in ${module} changed shape`)
    return next
  }
  let building = false
  let patched = false
  return {
    name,
    enforce: 'pre',
    // the dev server pre-bundles dependencies without running transform hooks
    config(_, env) {
      building = env.command === 'build'
      return {
        optimizeDeps: {
          esbuildOptions: {
            plugins: [
              {
                name,
                setup(build) {
                  build.onLoad({ filter: entry }, async (args) => ({
                    contents: patchedOrThrow(await readFile(args.path, 'utf8')),
                    loader: 'js',
                  }))
                },
              },
            ],
          },
        },
      }
    },
    transform(code, id) {
      if (!entry.test(id.replace(/\?.*$/, ''))) return null
      patched = true
      return { code: patchedOrThrow(code), map: null }
    },
    buildEnd(error) {
      if (building && !error && !patched) this.error(`${name}: ${module} was not seen`)
    },
  }
}
