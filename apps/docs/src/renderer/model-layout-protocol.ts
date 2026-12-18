import type { SectionSettings } from '@genoffice/docx-engine'
import type { PmNode } from './editor/convert'
import type { DocumentKeyboardBoundaries } from './editor/document-keyboard-boundary'
import type { ModelViewportBody } from './editor/model-viewport-layout'
import type { ModelLayoutEnvironment } from './model-layout-environment'
import type { ModelPageSettings, paginateModelDocument } from './pagination-model-layout'
import type { RetainedPagePrefix, RetainedPageTail } from './pagination-model-tail'
import type { BlockPlan } from './pagination-plan'
import type { BlockMeta } from './pagination-types'

export interface LayoutAncestor {
  tag: string
  className: string
  style: string
  dir?: string
  lang?: string
  theme?: string
  data?: Record<string, string>
  id?: string
}
export interface LayoutAppearance {
  html: LayoutAncestor
  body: LayoutAncestor
  ancestors: LayoutAncestor[]
  css: string[]
  pageAttributes: Record<string, string>
}
export type WirePageSettings = Omit<ModelPageSettings, 'cuts'> & {
  evenOddHf?: boolean
  titlePg: (boolean | undefined)[]
  pageNumberFormats: (string | undefined)[]
}
export interface LayoutInputBlock {
  node: PmNode
  plan?: Omit<BlockPlan, 'node' | 'pos'>
  meta?: BlockMeta
}
type LayoutInput = LayoutInputBlock | { gridAttrs: Record<string, unknown> }
export type LayoutRequest =
  | {
      type: 'init'
      environment: ModelLayoutEnvironment
      appearance: LayoutAppearance
      fallback: SectionSettings
      mirrorMargins: boolean
    }
  | {
      type: 'begin'
      revision: number
      from: number
      remove: number
      gridPos?: number
      basePublication?: number
      visiblePages?: readonly number[]
      settings: WirePageSettings
      marginTopPx: number
      hasVertical: boolean
      prefix: boolean
    }
  | { type: 'append'; revision: number; blocks: LayoutInput[] }
  | {
      type: 'solve'
      revision: number
      following?: { index: number; plan: NonNullable<LayoutInputBlock['plan']> }
    }
  | { type: 'cancel'; revision: number }
  | { type: 'page'; revision: number; publication: number; request: number; index: number }
  | {
      type: 'locate'
      revision: number
      publication: number
      request: number
      position: number
      active?: number
    }
  | { type: 'close' }
export const INITIAL_LAYOUT_BLOCKS = 32

type ModelLayout = Awaited<ReturnType<typeof paginateModelDocument>>

export type WireLayout = Omit<
  ModelLayout,
  'document' | 'paint' | 'blocks' | 'retainedTail' | 'retainedPrefix'
> & {
  blocks: Omit<ModelLayout['blocks'][number], 'tableLines' | 'tableRows' | 'rowPlan'>[]
  keyboardBoundaries?: DocumentKeyboardBoundaries
  /** Rendered fragments prepared against the same publication as the page cuts. */
  preparedPages?: { index: number; body: ModelViewportBody }[]
}
export type LayoutResponse =
  | { type: 'ready' }
  | { type: 'opening-complete'; revision: number }
  | {
      type: 'grid-paint'
      revision: number
      basePublication: number
      pages: NonNullable<WireLayout['preparedPages']>
    }
  | { type: 'source-accepted'; revision: number }
  | {
      type: 'layout'
      revision: number
      publication: number
      partial: boolean
      layout: WireLayout
      retainedPrefix?: RetainedPagePrefix & { publication: number }
      retainedTail?: RetainedPageTail & { publication: number }
    }
  | {
      type: 'page'
      revision: number
      publication: number
      request: number
      body: ModelViewportBody | { unavailable: string }
    }
  | {
      type: 'locate'
      revision: number
      publication: number
      request: number
      target?: { index: number; y: number }
    }
  | { type: 'error'; revision?: number; request?: number; message: string; aborted?: boolean }
