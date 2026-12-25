import { convertLegacyDocToDocx, convertRtfToDocx, LegacyDocError } from '@genoffice/doc2docx'
import { CliError, EXIT } from '../result'

/**
 * .doc/.dot → .docx through the in-process legacy importer: the OLE2/FIB parse
 * and the OOXML rebuild run here, without the app renderer (same engine as the
 * docs app's legacy import route).
 */
export function convertLegacyDoc(input: Uint8Array): Promise<{
  bytes: Uint8Array
  detail: Record<string, unknown>
}> {
  return convertWith(convertLegacyDocToDocx, input)
}

/** RTF saved under a .doc/.dot name converts in-process too, as Word opens it */
export function convertRtfNamedDoc(input: Uint8Array): Promise<{
  bytes: Uint8Array
  detail: Record<string, unknown>
}> {
  return convertWith(convertRtfToDocx, input)
}

async function convertWith(
  convert: (bytes: Uint8Array) => Promise<{ docx: Uint8Array; warnings: string[] }>,
  input: Uint8Array,
): Promise<{ bytes: Uint8Array; detail: Record<string, unknown> }> {
  try {
    const result = await convert(input)
    return { bytes: result.docx, detail: { warnings: result.warnings } }
  } catch (error) {
    // stable importer codes (bad_clx, bad_table, ...) stay in detail for scripts
    if (error instanceof LegacyDocError)
      throw new CliError(EXIT.conversion, error.message, { reason: error.code })
    throw error
  }
}
