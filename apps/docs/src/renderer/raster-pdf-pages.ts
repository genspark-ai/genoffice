/** The embedded and isolated Electron paths use identical PDF.js options and canvas encoding. */
export async function rasterPdfPages(
  data: Uint8Array,
  ready: (count: number) => void,
  write: (page: number, png: Uint8Array) => Promise<void>,
) {
  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs')
  const { default: workerUrl } = await import('pdfjs-dist/legacy/build/pdf.worker.min.mjs?url')
  pdfjs.GlobalWorkerOptions.workerSrc = workerUrl
  const task = pdfjs.getDocument({ data, useWasm: false })
  const canvas = document.createElement('canvas')
  try {
    const pdf = await task.promise
    ready(pdf.numPages)
    for (let i = 1; i <= pdf.numPages; i++) {
      const page = await pdf.getPage(i)
      const viewport = page.getViewport({ scale: 192 / 72 })
      canvas.width = Math.round(viewport.width)
      canvas.height = Math.round(viewport.height)
      try {
        // Output renders the printed page in full, even when the renderer has no visible viewport.
        await page.render({ canvas, viewport, intent: 'print' }).promise
      } finally {
        page.cleanup()
      }
      const blob = await new Promise<Blob | null>((resolve) => canvas.toBlob(resolve, 'image/png'))
      if (!blob) throw new Error('PNG encoding failed')
      await write(i, new Uint8Array(await blob.arrayBuffer()))
    }
    return pdf.numPages
  } finally {
    canvas.width = canvas.height = 0
    await task.destroy()
  }
}
