import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { PDFDocument } from 'pdf-lib'
import { readPdfText } from '../src/main/read-text'
import {
  CertificateEncryptionError,
  decryptDocument,
  isEncryptedPdfBytes,
  WrongPasswordError,
} from '../src/main/pdf-crypt'

/**
 * Real files: qpdf writes each variant from one base document with object
 * streams on, which is the shape an encrypted PDF actually arrives in —
 * pdf-lib cannot parse one before the streams are decrypted.
 */
const fixture = (name: string): Uint8Array =>
  new Uint8Array(readFileSync(join(__dirname, 'fixtures', name)))

describe('opening a password-protected document', () => {
  it.each(['enc256.pdf', 'enc128.pdf', 'encrc4.pdf'])(
    'decrypts %s and the pages survive',
    async (name) => {
      const out = await decryptDocument(fixture(name), 'user123')
      const doc = await PDFDocument.load(out.bytes)
      expect(doc.getPageCount()).toBe(2)
      // the strongest check there is: a real parser reads the decrypted text
      const text = await readPdfText(new Uint8Array(out.bytes))
      expect(text.pages[0]!.text).toContain('confidential')
    },
  )

  it('rejects a wrong password', async () => {
    await expect(decryptDocument(fixture('enc256.pdf'), 'nope')).rejects.toBeInstanceOf(
      WrongPasswordError,
    )
  })

  it('names certificate encryption instead of asking for a password', async () => {
    // the shell suite's certEncrypted.pdf is Adobe public-key encrypted: no
    // password exists, so "wrong password" would be a lie the user cannot act on
    const bytes = new Uint8Array(
      readFileSync(join(__dirname, '../../shell/tests/fixtures/certEncrypted.pdf')),
    )
    await expect(decryptDocument(bytes, '')).rejects.toBeInstanceOf(CertificateEncryptionError)
  })
})

describe('isEncryptedPdfBytes (version-history skip)', () => {
  // writePdfAtomically feeds this to versionCommit's isEncrypted callback:
  // encrypted PDFs must never enter the version store (ciphertext is not
  // restorable and the password is not kept there).
  it('returns false for a plain pdf-lib document', async () => {
    const doc = await PDFDocument.create()
    doc.addPage([200, 200])
    expect(isEncryptedPdfBytes(await doc.save({ useObjectStreams: false }))).toBe(false)
  })

  it.each(['enc256.pdf', 'enc128.pdf', 'encrc4.pdf'])('returns true for %s', (name) => {
    expect(isEncryptedPdfBytes(fixture(name))).toBe(true)
  })

  it('returns true for a certificate-encrypted document', () => {
    const bytes = new Uint8Array(
      readFileSync(join(__dirname, '../../shell/tests/fixtures/certEncrypted.pdf')),
    )
    expect(isEncryptedPdfBytes(bytes)).toBe(true)
  })

  it('does not flag plain text that merely mentions /Encrypt', () => {
    // the trailer-reference regex must not fire on a stray literal: a false
    // positive would silently skip versioning for an unencrypted document
    const doc = Buffer.from('%PDF-1.7\n/trailer has /Encrypt nowhere near a ref\n%%EOF\n')
    expect(isEncryptedPdfBytes(new Uint8Array(doc))).toBe(false)
  })
})
