import type { HfImage, SectionInfo } from '@genoffice/docx-engine'
import type { HfView } from '../doc-state'
import type { HfResolved } from '../hf-sections'
import { pageMargins } from '../page-margins'
import type { PageCut } from '../pagination-cuts'
import { hfPartWidthPx } from '../pagination-hf'
import { effectiveBottomPx, effectiveTopPx, sectionPageBox } from '../pagination-sections'
import { hfImageHangsOnPara, hfStripGeom, makeGapHfEl, makeHfFloatImgEl } from './hf-dom'
import { tagHfFloatEl } from './hf-float-edit'
import type { ModelViewportPage } from './model-viewport-layout'

export function storyFloatImages(
  images: HfImage[] | null | undefined,
  watermarkDirty: boolean,
  pending: HfImage | null,
) {
  const floats = (images ?? []).filter(
    (img) =>
      img.floating &&
      !hfImageHangsOnPara(img) &&
      !(watermarkDirty && (img.wordArt || img.watermark)),
  )
  if (pending) floats.unshift(pending)
  return floats
}

const storyDisplays = new WeakMap<HTMLElement, HTMLElement>()

export function restoreModelStoryDisplay(editor: HTMLElement): boolean {
  const display = storyDisplays.get(editor)
  if (!display) return false
  storyDisplays.delete(editor)
  editor.replaceChildren(...display.childNodes)
  return true
}

/** Keep the focused story mounted while the paper and its floating drawings repaint. */
export function publishModelPageStories(host: HTMLElement, fragment: DocumentFragment): void {
  const editor = host.querySelector<HTMLElement>(':scope > .page-hf-editing')
  if (editor) {
    const { hfKind, hfSection, hfVariant, hfPageIdx } = editor.dataset
    const strip = Array.from(fragment.children).find(
      (child): child is HTMLElement =>
        child instanceof HTMLElement &&
        child.classList.contains('page-gap-hf') &&
        child.dataset.hfKind === hfKind &&
        child.dataset.hfSection === hfSection &&
        child.dataset.hfVariant === hfVariant &&
        child.dataset.hfPageIdx === hfPageIdx,
    )
    if (strip) {
      editor.style.cssText = strip.style.cssText
      Object.assign(editor.dataset, strip.dataset)
      storyDisplays.set(editor, strip)
      strip.remove()
      for (const child of Array.from(host.children)) if (child !== editor) child.remove()
      host.append(fragment)
      return
    }
  }
  host.replaceChildren(fragment)
}

/** The strip and floating image factories are shared with the normal page gaps.
 * This sheet has its own page origin, independent of the preceding gap. */
export function modelPageStories(options: {
  page: ModelViewportPage
  cut: PageCut
  total: number
  sectionPages: number
  sections: SectionInfo[]
  mirrorMargins: boolean
  legacyBands: boolean
  resolve(section: number, kind: 'header' | 'footer', variant: HfView): HfResolved
  watermarkDirty: boolean
  pendingWatermark: HfImage | null
}) {
  const { page, cut, sections } = options
  const section = page.section
  const box = sectionPageBox(section)
  const margins = pageMargins(section, cut.pageNo, options.mirrorMargins)
  const left = margins.left / 15
  const fragment = document.createDocumentFragment()
  for (const kind of ['header', 'footer'] as const) {
    const { value, images, owner } = options.resolve(cut.section, kind, cut.hf.variant)
    const inline = images?.filter((img) => !img.floating || hfImageHangsOnPara(img))
    if (value || images?.length) {
      const strip = makeGapHfEl({
        kind,
        value: value ?? { text: '' },
        images: inline,
        pageNo: cut.display,
        pageTotal: options.total,
        sectionPages: options.sectionPages,
        geom: {
          ...hfStripGeom(section, options.legacyBands),
          stripLeft: left,
          ...(sections.length
            ? { columnW: hfPartWidthPx(sections, cut.section, kind, cut.hf.variant, owner) }
            : {}),
        },
      })
      Object.assign(strip.style, {
        pointerEvents: 'auto',
        left: `${left}px`,
        width: `${box.contentWidth}px`,
        transform: 'none',
        top: kind === 'header' ? `${box.headerDist}px` : 'auto',
        bottom: kind === 'footer' ? `${box.footerDist}px` : 'auto',
      })
      Object.assign(strip.dataset, {
        hfKind: kind,
        hfSection: String(cut.section),
        hfVariant: cut.hf.variant,
        hfPageIdx: String(page.cutIndex),
        hfPage: cut.display,
        hfTotal: String(options.total),
        hfSectionPages: String(options.sectionPages),
      })
      fragment.append(strip)
    }
    const floats = storyFloatImages(
      images,
      options.watermarkDirty,
      kind === 'header' ? options.pendingWatermark : null,
    )
    if (floats.length) {
      const marginTop = effectiveTopPx(section, cut.hf.headerPx)
      const layer = document.createElement('div')
      layer.style.cssText = `position:absolute;left:0;top:${marginTop}px;pointer-events:none`
      for (const img of floats) {
        const element = makeHfFloatImgEl(
          img,
          {
            pageW: box.width,
            pageH: box.height,
            marginLeft: left,
            marginRight: margins.right / 15,
            marginTop,
            marginBottom: effectiveBottomPx(section, cut.hf.footerPx),
            headerDist: box.headerDist,
            sectMarginTop: section.marginTop / 15,
            sectMarginBottom: section.marginBottom / 15,
            hostLeft: 0,
            ...(kind === 'footer'
              ? { paraOriginY: box.height - box.footerDist - cut.hf.footerPx }
              : {}),
          },
          'lead',
        )
        if (kind === 'header')
          tagHfFloatEl(element, { section: cut.section, variant: cut.hf.variant }, page.cutIndex)
        layer.append(element)
      }
      fragment.append(layer)
    }
  }
  return fragment
}
