/**
 * PDF export pages: every visible slide as vector SVG (text stays text), with
 * the whole-page PNG raster as the safety net for a page the SVG backend
 * cannot build, plus the @font-face CSS the print window needs for them.
 */
import type { RenderSlide } from '@genoffice/pptx-render'
import type { ExportPdfPage } from '../shared/ipc'
import { collectExportFontCss } from './export-fonts'
import { fetchExportJpegs } from './export-jpeg'
import { rasterizeSlideNode, renderSlidesToPngBase64 } from './export-render'
import { renderSlideToSvg } from './export-svg'
import { collectSlideImageUrls } from './slide-image-urls'

export interface PdfExportPages {
  pages: ExportPdfPage[]
  fontCss: string
}

export async function renderSlidesToPdfPages(
  slides: RenderSlide[],
  images: Map<string, HTMLImageElement>,
): Promise<PdfExportPages> {
  const pages: ExportPdfPage[] = []
  const fonts = new Set<string>()
  // JPEG pictures keep their own bytes (DCTDecode in the PDF) instead of a full-size PNG
  const originals = new Map<HTMLImageElement, string>()
  for (const [url, dataUrl] of await fetchExportJpegs(
    [...collectSlideImageUrls(slides)].filter((url) => images.has(url)),
  )) {
    const img = images.get(url)
    if (img) originals.set(img, dataUrl)
  }
  for (const [i, slide] of slides.entries()) {
    try {
      const page = await renderSlideToSvg(slide, images, {
        rasterizeNode: (node) => rasterizeSlideNode(node, slide, images),
        idPrefix: `p${i + 1}-`,
        originals,
      })
      for (const f of page.fontFamilies) fonts.add(f)
      pages.push({ svg: page.svg })
    } catch {
      const [png] = await renderSlidesToPngBase64([slide], images)
      pages.push({ png: png ?? '' })
    }
  }
  let fontCss = ''
  try {
    fontCss = await collectExportFontCss(fonts)
  } catch {
    // no embedded faces: the print window falls back to the CSS chains' system fonts
  }
  return { pages, fontCss }
}
