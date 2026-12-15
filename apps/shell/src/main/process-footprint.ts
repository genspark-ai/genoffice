import { execFile } from 'node:child_process'

const UNIT_MB: Record<string, number> = { B: 1 / 1048576, K: 1 / 1024, M: 1, G: 1024, T: 1048576 }

/** the MEM column of `top -stats mem`: `2032K`, `1021M+`, `12G` */
export function parseTopMemoryMB(output: string): number | undefined {
  const match = /^\s*(\d+(?:\.\d+)?)([BKMGT])[+-]?\s*$/m.exec(output)
  return match ? Number(match[1]) * UNIT_MB[match[2]!]! : undefined
}

/**
 * What a process really holds, in megabytes; undefined where the platform
 * has no cheap way to ask. On macOS the resident size keeps counting pages
 * the process already freed until the system takes them back, so a renderer
 * that scrolled through a large document reads about twice what it uses.
 */
export function processFootprintMB(pid: number): Promise<number | undefined> {
  if (process.platform !== 'darwin') return Promise.resolve(undefined)
  return new Promise((resolve) => {
    execFile(
      '/usr/bin/top',
      ['-l', '1', '-pid', String(pid), '-stats', 'mem'],
      { timeout: 10_000 },
      (error, stdout) => resolve(error ? undefined : parseTopMemoryMB(stdout)),
    )
  })
}
