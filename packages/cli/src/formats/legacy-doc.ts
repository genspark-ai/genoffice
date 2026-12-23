import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { convertLegacyDocToDocx, LegacyDocError } from '@genoffice/doc2docx'
import { CliError, EXIT } from '../result'
import { exportViaApp, type AppExportOptions } from './app-export'

/**
 * .doc/.dot → .docx through the in-process legacy importer: the OLE2/FIB parse
 * and the OOXML rebuild run here, without the app renderer (same engine as the
 * docs app's legacy import route). Only a .doc that holds HTML needs the app.
 */
export async function convertLegacyDoc(
  input: Uint8Array,
  app: AppExportOptions = {},
): Promise<{
  bytes: Uint8Array
  detail: Record<string, unknown>
}> {
  try {
    const result = await convertLegacyDocToDocx(input, {
      htmlToDocx: (html) => htmlToDocxViaApp(html, app),
    })
    return { bytes: result.docx, detail: { warnings: result.warnings } }
  } catch (error) {
    // stable importer codes (bad_clx, bad_table, ...) stay in detail for scripts
    if (error instanceof LegacyDocError)
      throw new CliError(EXIT.conversion, error.message, { reason: error.code })
    throw error
  }
}

/** the page goes to the app as an .html file, the way `convert page.html --to docx` does */
async function htmlToDocxViaApp(html: string, app: AppExportOptions): Promise<Uint8Array> {
  const dir = mkdtempSync(join(tmpdir(), 'genoffice-convert-'))
  try {
    const page = join(dir, 'page.html')
    writeFileSync(page, html, 'utf8')
    const { outputPath } = await exportViaApp(page, 'docx', join(dir, 'page.docx'), app)
    return new Uint8Array(readFileSync(outputPath))
  } finally {
    try {
      rmSync(dir, { recursive: true, force: true })
    } catch (err) {
      app.log?.(`could not remove temp dir ${dir}: ${String(err)}`)
    }
  }
}
