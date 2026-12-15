import { commitTypographyWidth } from './typography-width'
import type { SectionInfo } from '@genoffice/docx-engine'
import type { Node as PmNode } from '@tiptap/pm/model'
import type { EditorState, Plugin } from '@tiptap/pm/state'
import { applyModelRowFills, type ModelRowFills } from '../pagination-model-tables'
import { planBreakFlags, type BlockPlan } from '../pagination-plan'
import {
  sectionCharSpaceSpecs,
  sectionGridPitchSpecs,
  sectionPageStartSpecs,
  sectionTopMarginSpecs,
  sectionWidthSpecs,
} from '../pagination-sections'
import type { BlockBox, ColumnBlockPlacement, SectionGeom } from '../pagination-types'
import { cjkPunctShrinkPluginKey } from './cjk-punct-shrink'
import { columnLayoutKey, setColumnLayout } from './column-layout'
import { tabStopPluginKey } from './decoration-extensions'
import { justifyShrinkPluginKey } from './justify-shrink'
import type { MountedModelWindow } from './model-measure-window'

interface PreparationOptions {
  source: EditorState
  sections: SectionInfo[]
  geoms: SectionGeom[]
  plans: Pick<ReadonlyMap<PmNode, BlockPlan>, 'get'>
  balanced: boolean
  signal: AbortSignal
  /** Output keeps the browser fallback for missing authored images. */
  layoutOnlyImages?: boolean | 'output'
  previousDocument?: PmNode
}

const sectionsByDocument = new WeakMap<
  PmNode,
  {
    sections: SectionInfo[]
    positions: Map<number, number>
  }
>()

function hasFixedImageSize(img: HTMLImageElement) {
  if (img.loading === 'lazy') return false
  const axes = ['width', 'height'] as const
  for (const axis of axes) {
    const css = img.style.getPropertyValue(axis)
    const pixels = css
      ? /^(\d+(?:\.\d+)?)px$/.exec(css)?.[1]
      : /^\d+$/.exec(img.getAttribute(axis) ?? '')?.[0]
    if (!pixels || Number(pixels) <= 0) return false
  }
  // getComputedStyle returns used pixels even for auto and percentage sizes.
  const style = img.computedStyleMap?.()
  return axes.every((axis) => {
    const size = style?.get(axis) as CSSUnitValue | undefined
    return size?.unit === 'px' && size.value > 0
  })
}

function waitForSizedImage(img: HTMLImageElement, signal: AbortSignal, allowBroken: boolean) {
  return new Promise<void>((resolve, reject) => {
    const failed = () =>
      allowBroken
        ? resolve()
        : reject(new DOMException('Measurement image unavailable', 'EncodingError'))
    const loaded = () =>
      img.complete && img.naturalWidth > 0 && img.naturalHeight > 0 ? resolve() : failed()
    if (img.complete) loaded()
    else {
      img.addEventListener('load', loaded, { signal })
      img.addEventListener('error', failed, { signal })
    }
  })
}

/** A stalled image or font load must not keep a superseded layout revision alive. */
export async function waitForMeasurementResources(
  root: HTMLElement,
  signal: AbortSignal,
  layoutOnlyImages: PreparationOptions['layoutOnlyImages'] = false,
) {
  signal.throwIfAborted()
  const listeners = new AbortController()
  const sizing =
    layoutOnlyImages === true && root.isConnected && root.matches('.ProseMirror.measuring-natural')
  let onAbort: () => void
  const canceled = new Promise<never>((_resolve, reject) => {
    onAbort = () => reject(signal.reason)
    signal.addEventListener('abort', onAbort, { once: true })
  })
  try {
    const images = Array.from(root.querySelectorAll<HTMLImageElement>('img[src],img[srcset]'))
      .filter((img) => img.getAttribute('src') || img.getAttribute('srcset'))
      .map((img) => {
        if (layoutOnlyImages === 'output') {
          if (img.loading === 'lazy') img.loading = 'eager'
          return waitForSizedImage(img, listeners.signal, true)
        }
        return sizing && hasFixedImageSize(img)
          ? waitForSizedImage(img, listeners.signal, false)
          : img.decode()
      })
    // Force style resolution first so fonts used only by this window have been requested.
    root.getBoundingClientRect()
    await Promise.race([Promise.all([...images, root.ownerDocument.fonts.ready]), canceled])
  } finally {
    listeners.abort()
    signal.removeEventListener('abort', onAbort!)
  }
}

/** Prepare the mounted natural flow in an isolated document presentation host.
 * The host supplies its real fonts, document CSS, paper width and unscaled canvas.
 * Numbering and paragraph properties come from the full revision. The three
 * typography plugin views measure only this range, after its widths are in place. */
export function createModelMeasurePreparation({
  source,
  sections,
  geoms,
  plans,
  balanced,
  signal,
  layoutOnlyImages,
  previousDocument,
}: PreparationOptions) {
  const column = columnLayoutKey.get(source)
  const typography = [cjkPunctShrinkPluginKey, justifyShrinkPluginKey, tabStopPluginKey]
    .map((key) => key.get(source))
    .filter((plugin): plugin is Plugin => plugin !== undefined)
  // New paragraphs have no docxIndex and inherit their preceding section,
  // including when that predecessor is outside this window.
  const previous = sectionsByDocument.get(previousDocument ?? source.doc)
  const sectionsByPosition =
    previous?.sections === sections ? previous.positions : new Map<number, number>()
  if (sectionsByPosition !== previous?.positions) {
    let section = 0
    source.doc.forEach((node, pos) => {
      const idx = node.attrs.docxIndex
      if (typeof idx === 'number') {
        const found = sections.findIndex((s) => idx <= s.lastBlockIndex)
        section = found < 0 ? Math.max(0, sections.length - 1) : found
      }
      sectionsByPosition.set(pos, section)
    })
  }
  sectionsByDocument.set(source.doc, { sections, positions: sectionsByPosition })

  const prepare = async (mounted: MountedModelWindow, rowFills?: ModelRowFills) => {
    signal.throwIfAborted()
    const { view, sourceFrom } = mounted
    const root = view.dom
    root.classList.add('measuring-natural', 'measuring-columns')
    const width = parseFloat(getComputedStyle(root).width)
    if (
      !root.isConnected ||
      !root.offsetWidth ||
      Math.abs(root.getBoundingClientRect().width - width) > 0.5
    )
      throw new Error('Model measurement needs a connected document page at natural scale')

    const blocks: BlockBox[] = []
    view.state.doc.forEach((node, pos) => {
      const el = view.nodeDOM(pos)
      if (!(el instanceof HTMLElement)) return
      const plan = plans.get(node)
      blocks.push({
        el,
        top: 0,
        height: 0,
        docxIndex: plan?.docxIndex,
        section: sectionsByPosition.get(sourceFrom + pos),
        floated: plan?.tableGeom?.floated || plan?.anchorGeom?.floated,
        ...(plan && planBreakFlags(plan)),
      })
    })
    const specs = new Map<HTMLElement, ColumnBlockPlacement>()
    for (const list of [
      sectionGridPitchSpecs(blocks, sections),
      sectionCharSpaceSpecs(blocks, sections, balanced),
      sectionTopMarginSpecs(blocks, sections),
      sectionPageStartSpecs(blocks, sections),
      sectionWidthSpecs(blocks, sections, geoms),
    ])
      for (const spec of list) {
        const prev = specs.get(spec.el)
        specs.set(
          spec.el,
          prev ? { ...prev, ...spec, dx: prev.dx + spec.dx, dy: prev.dy + spec.dy } : spec,
        )
      }
    if (column) {
      view.updateState(view.state.reconfigure({ plugins: [...view.state.plugins, column] }))
      setColumnLayout(view, [...specs.values()])
    }
    if (rowFills) applyModelRowFills(mounted, rowFills)
    await waitForMeasurementResources(root, signal, layoutOnlyImages)
    signal.throwIfAborted()
    view.updateState(view.state.reconfigure({ plugins: [...view.state.plugins, ...typography] }))
    commitTypographyWidth(root)
  }
  return Object.assign(prepare, { sectionAt: (pos: number) => sectionsByPosition.get(pos) })
}
