/// The parts of a split PDF export (pdf-export.ts) as one document, their
/// pages in order.
export async function joinPdfs(parts: readonly Uint8Array[]): Promise<Buffer> {
  const { PDFDocument } = await import('pdf-lib')
  const joined = await PDFDocument.create()
  for (const part of parts) {
    const source = await PDFDocument.load(part)
    for (const page of await joined.copyPages(source, source.getPageIndices())) {
      joined.addPage(page)
    }
  }
  return Buffer.from(await joined.save())
}
