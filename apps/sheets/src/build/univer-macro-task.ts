import { readFile } from 'node:fs/promises'
import type { Plugin } from 'vite'

const UPSTREAM = `function requestImmediateMacroTask(callback) {
	const channel = new MessageChannel();
	let cancelled = false;
	const handler = () => {
		if (!cancelled) callback();
	};
	channel.port1.onmessage = handler;
	channel.port2.postMessage(null);
	return () => {
		cancelled = true;
		channel.port1.onmessage = null;
		channel.port1.close();
		channel.port2.close();
	};
}`

const CLOSING = `function requestImmediateMacroTask(callback) {
	const channel = new MessageChannel();
	let cancelled = false;
	const close = () => {
		channel.port1.onmessage = null;
		channel.port1.close();
		channel.port2.close();
	};
	channel.port1.onmessage = () => {
		close();
		if (!cancelled) callback();
	};
	channel.port2.postMessage(null);
	return () => {
		cancelled = true;
		close();
	};
}`

/**
 * Univer closes the channel of a macro task only when the task is cancelled.
 * One that runs leaves both ports open, and an open port with a handler is
 * never collected: the cell cursor blinks through this twice a second, so a
 * workbook left open grows by a few hundred megabytes a day.
 */
export function closeMacroTaskChannel(code: string): string | null {
  const at = code.indexOf(UPSTREAM)
  if (at < 0 || code.indexOf(UPSTREAM, at + 1) >= 0) return null
  return code.slice(0, at) + CLOSING + code.slice(at + UPSTREAM.length)
}

const CORE_ENTRY = /[\\/]@univerjs[\\/]core[\\/]lib[\\/]es[\\/]index\.js$/

function closedOrThrow(code: string): string {
  const next = closeMacroTaskChannel(code)
  // a Univer upgrade that reshapes the function must be looked at, not shipped unpatched
  if (next === null) throw new Error('requestImmediateMacroTask in @univerjs/core changed shape')
  return next
}

export function univerMacroTaskPlugin(): Plugin {
  let building = false
  let patched = false
  return {
    name: 'genoffice:univer-macro-task',
    enforce: 'pre',
    // the dev server pre-bundles dependencies without running transform hooks
    config(_, env) {
      building = env.command === 'build'
      return {
        optimizeDeps: {
          esbuildOptions: {
            plugins: [
              {
                name: 'genoffice:univer-macro-task',
                setup(build) {
                  build.onLoad({ filter: CORE_ENTRY }, async (args) => ({
                    contents: closedOrThrow(await readFile(args.path, 'utf8')),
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
      if (!CORE_ENTRY.test(id.replace(/\?.*$/, ''))) return null
      patched = true
      return { code: closedOrThrow(code), map: null }
    },
    buildEnd(error) {
      if (building && !error && !patched)
        this.error('@univerjs/core was not seen: the macro-task fix did not apply')
    },
  }
}
