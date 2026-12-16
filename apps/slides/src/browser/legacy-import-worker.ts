// the converters' shared code reads Buffer and process: a worker has neither
// until these run, so they come first
import '@genoffice/host/buffer-global'
import '@genoffice/host/process-global'
import { ownBuffer, serveOneShot } from '@genoffice/host/one-shot-worker'
import type { LegacyDeckRequest } from './legacy-import'

/**
 * Worker entry: convert one .ppt or .odp/.otp deck to .pptx off the editor's
 * page. The caller starts a fresh worker per file and terminates it afterwards.
 */

async function convert({ kind, bytes }: LegacyDeckRequest): Promise<Uint8Array> {
  const input = new Uint8Array(bytes)
  if (kind === 'ppt') {
    const { convertPptToPptx } = await import('../../../../packages/ppt2pptx/src')
    return (await convertPptToPptx(input)).bytes
  }
  const { convertOdpToPptx } = await import('../../../../packages/odf2ooxml/src')
  return (await convertOdpToPptx(input)).pptx
}

serveOneShot<LegacyDeckRequest, ArrayBuffer>(async (request) => {
  const pptx = ownBuffer(await convert(request))
  return { value: pptx, transfer: [pptx] }
})
