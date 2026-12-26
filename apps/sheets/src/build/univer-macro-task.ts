import type { Plugin } from 'vite'
import { univerSourcePatchPlugin } from './univer-source-patch'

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

export function univerMacroTaskPlugin(): Plugin {
  return univerSourcePatchPlugin({
    name: 'genoffice:univer-macro-task',
    entry: /[\\/]@univerjs[\\/]core[\\/]lib[\\/]es[\\/]index\.js$/,
    module: '@univerjs/core',
    patch: closeMacroTaskChannel,
  })
}
