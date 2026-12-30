import { app } from 'electron'
import { atomicWriteFile } from '@genoffice/electron-utils/atomic-write'
import { versionCommit } from '@genoffice/doc-versioning'
import { isEncryptedPdfBytes } from './pdf-crypt'

/**
 * Shared temp + rename writer: retries the transient Windows EPERM/EBUSY rename
 * locks (Defender, indexer, an open preview) and falls back to an in-place write.
 * Also commits the written bytes to the git-backed version history.
 */
export async function writePdfAtomically(targetPath: string, bytes: Uint8Array): Promise<void> {
  await atomicWriteFile(targetPath, Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength))
  // git-backed version history: commit the bytes that just landed.
  // Encrypted PDFs are skipped (isEncrypted callback): ciphertext can never
  // be restored through the editor and the password is not in the store.
  versionCommit(app.getPath('userData'), targetPath, bytes, 'manual', () =>
    isEncryptedPdfBytes(bytes),
  )
}
