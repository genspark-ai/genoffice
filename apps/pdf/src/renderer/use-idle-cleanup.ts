import { useEffect } from 'react'
import type { PDFDocumentProxy } from 'pdfjs-dist'

const IDLE_MS = 20_000
const RETRY_MS = 5_000
const RETRIES = 3

/** PDF.js never lets go of the fonts and glyph outlines of pages it has drawn;
    release them once `activity` has stood still (painted pages are unaffected) */
export function useIdlePdfCleanup(doc: PDFDocumentProxy | null, activity: string): void {
  useEffect(() => {
    if (!doc) return
    let left = RETRIES
    let stopped = false
    let timer = window.setTimeout(function release() {
      // refused while a page is still rendering: try again shortly
      doc.cleanup().catch(() => {
        if (!stopped && left-- > 0) timer = window.setTimeout(release, RETRY_MS)
      })
    }, IDLE_MS)
    return () => {
      stopped = true
      window.clearTimeout(timer)
    }
  }, [doc, activity])
}
