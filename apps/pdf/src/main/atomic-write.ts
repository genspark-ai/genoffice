import { writeFile } from 'node:fs/promises'

/**
 * Write a whole PDF. In the page the file is in memory and one write is
 * already atomic; the file bridge (src/browser/files.ts) hands the finished
 * bytes to the host.
 */
export async function writePdfAtomically(targetPath: string, bytes: Uint8Array): Promise<void> {
  await writeFile(targetPath, bytes)
}
