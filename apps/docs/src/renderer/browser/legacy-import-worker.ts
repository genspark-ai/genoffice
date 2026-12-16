// the converters' shared code reads Buffer and process: a worker has neither
// until these run, so they come first
import '@genoffice/host/buffer-global'
import '@genoffice/host/process-global'
import { ownBuffer, serveOneShot } from '@genoffice/host/one-shot-worker'
import type { LegacyImportRequest } from './legacy-import'

/**
 * Worker entry: convert one .doc, .hwp/.hwpx or .odt/.ott file to .docx off the
 * editor's page. The caller starts a fresh worker per file and terminates it
 * afterwards.
 */

async function convert({ kind, bytes }: LegacyImportRequest): Promise<Uint8Array> {
  const input = new Uint8Array(bytes)
  if (kind === 'word97') {
    const { convertLegacyDocToDocx } = await import('../../../../../packages/doc2docx/src')
    return (await convertLegacyDocToDocx(input)).docx
  }
  if (kind === 'hwp') {
    const { convertHwpToDocx } = await import('../../../../../packages/hwp2docx/src')
    return (await convertHwpToDocx(input)).docx
  }
  const { convertOdtToDocx } = await import('../../../../../packages/odf2ooxml/src')
  return (await convertOdtToDocx(input)).docx
}

serveOneShot<LegacyImportRequest, ArrayBuffer>(async (request) => {
  const docx = ownBuffer(await convert(request))
  return { value: docx, transfer: [docx] }
})
