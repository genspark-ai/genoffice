/**
 * Slide master editing view (modeled on PowerPoint View → Slide Master).
 * Full-screen overlay: [master, ...layouts] thumbnails on the left, editable canvas for the
 * current part on the right. All edits go through slides:master-* IPC; App only mounts it and
 * refreshes all slides after exit.
 */
import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react'
import type { RenderFill, RenderNode, RenderSlide, ShapeRenderNode } from '@genoffice/pptx-render'
import { useEscapeLayer } from '@genoffice/ui'
import { SlideCanvas } from './SlideCanvas'
import { SlideThumb } from './SlideThumb'
import { TextEditOverlay } from './TextEditOverlay'
import { armColorInput } from './color-input'
import { ContextMenu, type CtxItem } from './components/ContextMenu'
import { ShapeGalleryContent } from './components/ShapeGalleryPopover'
import { Sg } from './components/ribbon-glyphs'
import { IconPageSize, IconShapes, IconTextBox } from './components/icons'
import { CompressPicturesDialog } from './components/RibbonPictureMenus'
import { takesCompress } from './picture-format-actions'
import { defaultShapeStyle, shapeTextStart } from './default-shape'
import { isLineDrawKind, type DrawRect } from './draw-shape'
import { textBoxInsertSpec } from './textbox-insert'
import type {
  EditParagraph,
  HandoutSetup,
  MasterPartItem,
  MasterViewKind,
  PageMasterPlaceholder,
  ViewGuide,
} from '../shared/ipc'
import type { CommandId } from '../shared/commands'
import { GuideLines } from './components/GuideLines'
import { guideMenuItems } from './context-menu-items'
import { newGuidePosition } from './use-grid-guides'
import { t, type StringKey } from './i18n/locale'
import { setImageSource } from './image-loader'
import { isModalOpen } from './modal-open'
import { HANDOUT_PICKS, handoutSlideBoxes, type HandoutPick } from '../shared/handout-page'

interface Props {
  view: MasterViewKind
  /** width / height of the deck's slides: the handout master outlines them */
  slideRatio: number
  /** Handout Master's Slides Per Page: kept for the session, not in the file, as in PowerPoint */
  slidesPerPage: HandoutPick
  onSlidesPerPage: (pick: HandoutPick) => void
  initialItems: MasterPartItem[]
  onClose: () => void
  /** Without a menu bar the master bar itself moves between the three masters */
  onSwitch?: (view: MasterViewKind) => void
  /** View > Guides: the open master's or layout's guides are drawn */
  showGuides: boolean
  /** while the slide master is open, the guide commands act on the part shown here */
  guideActions: React.RefObject<MasterGuideActions | null>
  runCommand: (id: CommandId, payload?: string) => void
}

export interface MasterGuideActions {
  /** `step`: how far past the last guide of its orientation, as a fraction of the page */
  add: (axis: 'v' | 'h', step: number) => void
  deleteGuide: (index: number) => void
  setGuideColor: (index: number, color: string) => void
}

/** Width the master is drawn at: the slide's, or one that keeps a portrait notes page on screen */
export const masterFitWidth = (view: MasterViewKind): number => (view === 'slide' ? 1280 : 540)

/** PowerPoint's order in View > Master Views */
const MASTER_VIEWS: readonly MasterViewKind[] = ['slide', 'handout', 'notes']

const MASTER_GLYPH = {
  slide: 'slideMaster',
  handout: 'handoutMaster',
  notes: 'notesMaster',
} as const

const TITLE: Record<MasterViewKind, StringKey> = {
  slide: 'appMasterTitle',
  notes: 'appMasterTitleNotes',
  handout: 'appMasterTitleHandout',
}

/** The Placeholders check boxes of each page master, in PowerPoint's column order */
export const MASTER_PLACEHOLDERS: Record<
  Exclude<MasterViewKind, 'slide'>,
  ReadonlyArray<readonly [PageMasterPlaceholder, StringKey]>
> = {
  notes: [
    ['hdr', 'appMasterPhHeader'],
    ['sldImg', 'appMasterPhSlideImage'],
    ['ftr', 'appMasterPhFooter'],
    ['dt', 'appMasterPhDate'],
    ['body', 'appMasterPhBody'],
    ['sldNum', 'appMasterPhPageNumber'],
  ],
  handout: [
    ['hdr', 'appMasterPhHeader'],
    ['ftr', 'appMasterPhFooter'],
    ['dt', 'appMasterPhDate'],
    ['sldNum', 'appMasterPhPageNumber'],
  ],
}

/** Labels of the placeholders that show no text of their own on a page master */
const EMPTY_LABEL: Partial<Record<string, StringKey>> = {
  hdr: 'appMasterPhHeader',
  ftr: 'appMasterPhFooter',
  sldImg: 'appMasterPhSlideImage',
}

const hasText = (node: RenderNode): boolean =>
  'text' in node && !!node.text?.lines.some((l) => l.runs.some((r) => r.text.trim()))

export function MasterView({
  view,
  slideRatio,
  slidesPerPage,
  onSlidesPerPage,
  initialItems,
  onClose,
  onSwitch,
  showGuides,
  guideActions,
  runCommand,
}: Props) {
  const fitWidthPx = masterFitWidth(view)
  const [handout, setHandout] = useState<HandoutSetup | null>(null)
  useEffect(() => {
    if (view === 'handout') void window.slidesApi.handoutSetup().then(setHandout)
  }, [view])
  const [items, setItems] = useState(initialItems)
  const [sel, setSel] = useState(0)
  const [selectedIds, setSelectedIds] = useState<string[]>([])
  const [editing, setEditing] = useState<{
    sourceId: string
    caret?: { x: number; y: number }
  } | null>(null)
  const [ctxMenu, setCtxMenu] = useState<{
    x: number
    y: number
    targetId: string | null
    guide?: number
  } | null>(null)
  const [images, setImages] = useState<Map<string, HTMLImageElement>>(new Map())
  const [drawKind, setDrawKind] = useState<string | null>(null)
  const [shapesOpen, setShapesOpen] = useState(false)
  const [switchOpen, setSwitchOpen] = useState(false)
  const switchRef = useRef<HTMLDivElement>(null)
  useEffect(() => {
    if (!switchOpen) return
    const close = (e: Event) => {
      if (!switchRef.current?.contains(e.target as Node)) setSwitchOpen(false)
    }
    document.addEventListener('pointerdown', close, true)
    return () => document.removeEventListener('pointerdown', close, true)
  }, [switchOpen])
  useEscapeLayer(shapesOpen || switchOpen, () => {
    setShapesOpen(false)
    setSwitchOpen(false)
  })
  const colorInputRef = useRef<HTMLInputElement>(null)
  const colorTargetRef = useRef<{ kind: 'fill' | 'stroke'; sourceId: string } | null>(null)
  const drawKindRef = useRef<string | null>(null)
  const toolsRef = useRef<HTMLDivElement>(null)

  const slide = items[sel]?.slide

  // the guides of the part on show, and under a layout's the ones of its master
  const partPath = items[sel]?.partPath
  const partKind = items[sel]?.kind ?? 'master'
  const [guides, setGuides] = useState<ViewGuide[]>([])
  const [masterGuides, setMasterGuides] = useState<ViewGuide[]>([])
  const guidesRef = useRef(guides)
  guidesRef.current = guides
  useEffect(() => {
    if (view !== 'slide' || !partPath) return
    let live = true
    setGuides([])
    setMasterGuides([])
    void window.slidesApi.masterGuides().then((found) => live && setGuides(found))
    void window.slidesApi
      .inheritedGuides(partPath)
      .then((found) => live && setMasterGuides(found.master))
    return () => {
      live = false
    }
  }, [view, partPath])
  const commitGuides = useCallback((next: ViewGuide[]) => {
    setGuides(next)
    void window.slidesApi.masterSetGuides(next)
  }, [])
  useEffect(() => {
    if (view !== 'slide') return
    guideActions.current = {
      add: (axis, step) =>
        commitGuides([
          ...guidesRef.current,
          { axis, pos: newGuidePosition(guidesRef.current, axis, step) },
        ]),
      deleteGuide: (index) => commitGuides(guidesRef.current.filter((_, i) => i !== index)),
      setGuideColor: (index, color) =>
        commitGuides(guidesRef.current.map((g, i) => (i === index ? { ...g, color } : g))),
    }
    return () => {
      guideActions.current = null
    }
  }, [view, guideActions, commitGuides])

  const applyCurrent = useCallback(
    (updated: RenderSlide | null) => {
      if (updated)
        setItems((prev) => prev.map((it, i) => (i === sel ? { ...it, slide: updated } : it)))
    },
    [sel],
  )

  // Lazy image loading (picture elements + picture fills + background images; including the decoration layer)
  useEffect(() => {
    const urls = new Set<string>()
    const addFill = (fill: RenderFill | undefined) => {
      if (fill && fill.kind === 'image' && fill.dataUrl) urls.add(fill.dataUrl)
    }
    const walk = (nodes: readonly RenderNode[]) => {
      for (const n of nodes) {
        if (n.type === 'picture' && n.dataUrl) urls.add(n.dataUrl)
        if ((n.type === 'shape' || n.type === 'text') && n.fill) addFill(n.fill)
        if (n.type === 'group' && Array.isArray(n.children)) walk(n.children)
      }
    }
    for (const it of items) {
      addFill(it.slide.background)
      walk(it.slide.nodes)
    }
    urls.forEach((u) => {
      if (images.has(u)) return
      const img = new Image()
      img.onload = () => setImages((prev) => new Map(prev).set(u, img))
      setImageSource(img, u)
    })
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [items])

  const [compressOpen, setCompressOpen] = useState(false)
  const compressible = useMemo(() => {
    const holds = (n: RenderNode): boolean =>
      takesCompress(n) || (n.type === 'group' && n.children.some(holds))
    return !!slide?.nodes.some((n) => selectedIds.includes(n.sourceId) && holds(n))
  }, [slide, selectedIds])
  const compressPictures = async (choice: {
    ppi: number | null
    deleteCropped: boolean
    selectedOnly: boolean
    original?: true
  }): Promise<void> => {
    setCompressOpen(false)
    const r = await window.slidesApi.compressPictures({
      slideIndex: 0,
      ppi: choice.ppi,
      deleteCropped: choice.deleteCropped,
      ...(choice.original ? { original: true } : {}),
      ...(choice.selectedOnly ? { sourceIds: selectedIds } : {}),
    })
    const shown = r?.master && new Map(r.master.map((m) => [m.partPath, m.slide]))
    if (shown)
      setItems((prev) => prev.map((it) => ({ ...it, slide: shown.get(it.partPath) ?? it.slide })))
  }

  const selectPart = useCallback(
    async (i: number) => {
      if (i === sel) return
      const it = items[i]
      if (!it) return
      setEditing(null)
      setSelectedIds([])
      const rs = await window.slidesApi.masterOpen(it.partPath)
      if (rs) {
        setItems((prev) => prev.map((x, k) => (k === i ? { ...x, slide: rs } : x)))
        setSel(i)
      }
    },
    [sel, items],
  )

  const onTransform = useCallback(
    async (
      sourceId: string,
      box: { x: number; y: number; w: number; h: number; rotationDeg: number },
      preview?: boolean,
    ) => {
      applyCurrent(
        await window.slidesApi.masterEditTransform({
          sourceId,
          xPx: box.x,
          yPx: box.y,
          wPx: box.w,
          hPx: box.h,
          rotationDeg: box.rotationDeg,
          fitWidthPx,
          ...(preview ? { preview: true } : {}),
        }),
      )
    },
    [applyCurrent, fitWidthPx],
  )

  const commitEdit = useCallback(
    async (paragraphs: EditParagraph[]) => {
      if (!editing) return
      applyCurrent(
        await window.slidesApi.masterEditText({ sourceId: editing.sourceId, paragraphs }),
      )
      setEditing(null)
      setSelectedIds([editing.sourceId])
    },
    [editing, applyCurrent],
  )

  const deleteSelected = useCallback(async () => {
    for (const id of selectedIds) {
      applyCurrent(await window.slidesApi.masterDeleteElement({ sourceId: id }))
    }
    setSelectedIds([])
  }, [selectedIds, applyCurrent])

  const pickColor = useCallback((kind: 'fill' | 'stroke', sourceId: string) => {
    colorTargetRef.current = { kind, sourceId }
    if (colorInputRef.current) {
      armColorInput(colorInputRef.current)
      colorInputRef.current.click()
    }
  }, [])

  const onColorPicked = useCallback(
    async (hex: string) => {
      const target = colorTargetRef.current
      if (!target) return
      colorTargetRef.current = null
      applyCurrent(
        target.kind === 'fill'
          ? await window.slidesApi.masterEditFill({ sourceId: target.sourceId, fill: hex })
          : await window.slidesApi.masterEditStroke({
              sourceId: target.sourceId,
              stroke: { color: hex, widthPt: 1 },
            }),
      )
    },
    [applyCurrent],
  )

  const setDraw = useCallback((kind: string | null) => {
    drawKindRef.current = kind
    setDrawKind(kind)
  }, [])

  // Draw-mode commit: text box / shape / line onto the current part. A text box
  // opens straight into typing like the slide path; shapes take the install's
  // default shape style, lines a plain black stroke.
  const commitDraw = useCallback(
    async (rect: DrawRect) => {
      const kind = drawKindRef.current
      setDraw(null)
      if (!kind || !slide) return
      const box = kind === 'textbox' ? textBoxInsertSpec(rect) : null
      const spec = box ?? rect
      const r = await window.slidesApi.masterAddElement({
        kind,
        xPx: Math.round(spec.x),
        yPx: Math.round(spec.y),
        wPx: Math.round(spec.w),
        hPx: Math.round(spec.h),
        fitWidthPx,
        ...(isLineDrawKind(kind)
          ? { stroke: { color: '#000000', widthPt: 1 } }
          : kind === 'textbox'
            ? { bodyPr: box!.bodyPr }
            : { ...defaultShapeStyle(), ...shapeTextStart() }),
      })
      if (!r) return
      applyCurrent(r.slide)
      setSelectedIds([r.sourceId])
      if (kind === 'textbox') setEditing({ sourceId: r.sourceId })
    },
    [applyCurrent, setDraw, slide, fitWidthPx],
  )

  // Close the shapes dropdown on any click outside the toolbar
  useEffect(() => {
    if (!shapesOpen) return
    const onDown = (ev: MouseEvent) => {
      if (toolsRef.current && !toolsRef.current.contains(ev.target as Node)) setShapesOpen(false)
    }
    document.addEventListener('mousedown', onDown)
    return () => document.removeEventListener('mousedown', onDown)
  }, [shapesOpen])

  // Delete/Backspace deletes selected elements (not intercepted while editing)
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (editing || !selectedIds.length || isModalOpen() || e.defaultPrevented) return
      const el = e.target as HTMLElement | null
      if (el && (el.tagName === 'INPUT' || el.tagName === 'TEXTAREA' || el.isContentEditable))
        return
      if (e.key === 'Delete' || e.key === 'Backspace') {
        e.preventDefault()
        void deleteSelected()
      }
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [editing, selectedIds, deleteSelected])

  const editNode = useMemo(() => {
    if (!editing || !slide) return null
    return (
      (slide.nodes.find((n) => n.sourceId === editing.sourceId) as ShapeRenderNode | undefined) ??
      null
    )
  }, [editing, slide])

  const ctxItems = useMemo<Array<CtxItem | null>>(() => {
    if (!ctxMenu?.targetId)
      return view !== 'slide'
        ? []
        : [
            {
              label: t('appCtxGridAndGuides'),
              sub: [
                { label: t('appCtxAddVGuide'), onClick: () => runCommand('add-guide', 'v') },
                { label: t('appCtxAddHGuide'), onClick: () => runCommand('add-guide', 'h') },
                null,
                {
                  label: t('ribbonGuides'),
                  checked: showGuides,
                  onClick: () => runCommand('toggle-guides'),
                },
              ],
            },
          ]
    const id = ctxMenu.targetId
    const node = slide?.nodes.find((n) => n.sourceId === id)
    const textual = node && (node.type === 'text' || node.type === 'shape')
    return [
      ...(textual
        ? [{ label: t('appCtxEditText'), onClick: () => setEditing({ sourceId: id }) } as CtxItem]
        : []),
      ...(textual
        ? [
            { label: t('appMasterFill'), onClick: () => pickColor('fill', id) },
            {
              label: t('appMasterFillNone'),
              onClick: () =>
                void window.slidesApi
                  .masterEditFill({ sourceId: id, fill: 'none' })
                  .then(applyCurrent),
            },
            { label: t('appMasterStroke'), onClick: () => pickColor('stroke', id) },
            {
              label: t('appMasterStrokeNone'),
              onClick: () =>
                void window.slidesApi
                  .masterEditStroke({ sourceId: id, stroke: null })
                  .then(applyCurrent),
            },
          ]
        : []),
      null,
      { label: t('appCtxDelete'), hint: '⌫', danger: true, onClick: () => void deleteSelected() },
    ]
  }, [ctxMenu, slide, pickColor, applyCurrent, deleteSelected, view, showGuides, runCommand])

  if (!slide) return null

  const shown = new Set(slide.nodes.map((n) => ('placeholder' in n ? n.placeholder : undefined)))
  const turnHandout = async (orientation: HandoutSetup['orientation']) => {
    setEditing(null)
    setSelectedIds([])
    applyCurrent(await window.slidesApi.masterSetHandoutSetup({ orientation }))
    setHandout(await window.slidesApi.handoutSetup())
  }
  const setPlaceholder = async (placeholder: PageMasterPlaceholder, visible: boolean) => {
    setEditing(null)
    setSelectedIds([])
    applyCurrent(await window.slidesApi.masterSetPlaceholder({ placeholder, visible }))
  }

  return (
    <div className="master-view" data-master={view}>
      <div className="master-bar">
        {onSwitch ? (
          <div className="master-tool-anchor" ref={switchRef}>
            <button
              className="master-bar-title master-switch"
              aria-haspopup="menu"
              aria-expanded={switchOpen}
              onClick={() => setSwitchOpen((v) => !v)}
            >
              {t(TITLE[view])}
            </button>
            {switchOpen && (
              <div className="master-tool-drop master-switch-menu" role="menu">
                {MASTER_VIEWS.map((kind) => (
                  <button
                    key={kind}
                    role="menuitemradio"
                    aria-checked={kind === view}
                    onClick={() => {
                      setSwitchOpen(false)
                      if (kind !== view) onSwitch(kind)
                    }}
                  >
                    <span className="rb-menu-glyph" aria-hidden="true">
                      <Sg name={MASTER_GLYPH[kind]} size={16} />
                    </span>
                    {t(TITLE[kind])}
                  </button>
                ))}
              </div>
            )}
          </div>
        ) : (
          <span className="master-bar-title">{t(TITLE[view])}</span>
        )}
        {view !== 'slide' && (
          <div className="master-placeholders">
            {MASTER_PLACEHOLDERS[view].map(([type, label]) => (
              <label key={type} className="master-placeholder" data-tip={t(label)}>
                <input
                  type="checkbox"
                  checked={shown.has(type)}
                  onChange={(e) => void setPlaceholder(type, e.target.checked)}
                />
                <span>{t(label)}</span>
              </label>
            ))}
          </div>
        )}
        {view === 'handout' && handout && (
          <div className="master-page-setup">
            <label data-tip={t('appMasterHandoutOrientation')}>
              <span>{t('appMasterHandoutOrientation')}</span>
              <select
                value={handout.orientation}
                onChange={(e) => void turnHandout(e.target.value as HandoutSetup['orientation'])}
              >
                <option value="portrait">{t('appPrintPortrait')}</option>
                <option value="landscape">{t('appPrintLandscape')}</option>
              </select>
            </label>
          </div>
        )}
        {view === 'handout' && (
          <div
            className="master-handout-picks"
            role="radiogroup"
            aria-label={t('appMasterSlidesPerPage')}
          >
            {HANDOUT_PICKS.map((pick) => {
              const name =
                pick === 'outline' ? t('appMasterSlideOutline') : t('appMasterNSlides', { n: pick })
              return (
                <button
                  key={pick}
                  role="radio"
                  aria-checked={slidesPerPage === pick}
                  className={slidesPerPage === pick ? 'active' : ''}
                  data-tip={name}
                  onClick={() => onSlidesPerPage(pick)}
                >
                  {name}
                </button>
              )
            })}
          </div>
        )}
        <div className="master-tools" ref={toolsRef} hidden={view !== 'slide'}>
          <button
            className={`master-tool ${drawKind === 'textbox' ? 'active' : ''}`}
            data-tip={t('appMasterInsertTextBox')}
            aria-label={t('appMasterInsertTextBox')}
            onClick={() => setDraw(drawKind === 'textbox' ? null : 'textbox')}
          >
            <IconTextBox size={16} />
          </button>
          <div className="master-tool-anchor">
            <button
              className={`master-tool ${drawKind && drawKind !== 'textbox' ? 'active' : ''}`}
              data-tip={t('appMasterInsertShape')}
              aria-label={t('appMasterInsertShape')}
              onClick={() => setShapesOpen((v) => !v)}
            >
              <IconShapes size={16} />
            </button>
            {shapesOpen && (
              <div className="master-tool-drop">
                <ShapeGalleryContent
                  includeLines
                  onPick={(prst) => {
                    setShapesOpen(false)
                    setDraw(prst)
                  }}
                />
              </div>
            )}
          </div>
        </div>
        <div className="master-tools">
          <button
            className="master-tool"
            data-tip={t('ribbonPicCompressMenu')}
            aria-label={t('ribbonPicCompressMenu')}
            onClick={() => setCompressOpen(true)}
          >
            <IconPageSize size={16} />
          </button>
        </div>
        <button className="master-close-btn" onClick={onClose}>
          {t('appMasterClose')}
        </button>
      </div>
      <div className="master-body">
        <div className="slide-list master-list" hidden={view !== 'slide'}>
          {items.map((it, i) => (
            <div
              key={it.partPath}
              className={`thumb master-thumb ${i === sel ? 'active' : ''} ${it.kind === 'layout' ? 'master-thumb-layout' : ''}`}
              onClick={() => void selectPart(i)}
              data-tip={it.kind === 'master' ? t('appMasterThumbMaster') : it.name}
            >
              <SlideThumb
                slide={it.slide}
                images={images}
                width={it.kind === 'layout' ? 108 : 126}
              />
              <span className="master-thumb-label">
                {it.kind === 'master'
                  ? t('appMasterThumbMaster')
                  : it.name || t('appMasterThumbLayout', { n: i })}
              </span>
            </div>
          ))}
        </div>
        <div className="master-stage">
          <div
            className="stage-rel"
            style={{ position: 'relative', width: slide.widthPx, height: slide.heightPx }}
          >
            <SlideCanvas
              slide={slide}
              selectedIds={selectedIds}
              onSelect={(id, additive) =>
                setSelectedIds((prev) => {
                  if (!id) return []
                  if (additive)
                    return prev.includes(id) ? prev.filter((x) => x !== id) : [...prev, id]
                  return [id]
                })
              }
              onEditText={(sourceId, caret) => setEditing({ sourceId, caret })}
              onTransform={onTransform}
              // Master edits have no snapshot undo to pop: settle the gesture on its start box
              onTransformCancel={(id, startBox) => void onTransform(id, startBox)}
              onEditTableCell={() => {}}
              onTableColResize={() => {}}
              onContextMenu={(sourceId, x, y) => {
                if (editing) return
                if (sourceId)
                  setSelectedIds((prev) => (prev.includes(sourceId) ? prev : [sourceId]))
                setCtxMenu({ x, y, targetId: sourceId })
              }}
              onMarqueeSelect={setSelectedIds}
              images={images}
              editingText={editing ? { sourceId: editing.sourceId } : null}
              drawMode={drawKind ? { kind: drawKind } : null}
              onDrawCommit={(rect) => void commitDraw(rect)}
              onDrawCancel={() => setDraw(null)}
            />
            {view === 'slide' && showGuides && (
              <>
                <GuideLines guides={masterGuides} kind="master" />
                <GuideLines
                  guides={guides}
                  kind={partKind}
                  edit={{
                    tip: t('appGuideDragTip'),
                    preview: setGuides,
                    commit: commitGuides,
                    remove: (index) => commitGuides(guides.filter((_, i) => i !== index)),
                    menu: (guide, x, y) => setCtxMenu({ x, y, targetId: null, guide }),
                  }}
                />
              </>
            )}
            {view !== 'slide' && (
              <div className="master-page-marks">
                {view === 'handout' &&
                  handoutSlideBoxes(slidesPerPage, slide.widthPx, slide.heightPx, slideRatio).map(
                    (b, i) => (
                      <div
                        key={`slide_${i}`}
                        className="master-handout-slide"
                        style={{ left: b.x, top: b.y, width: b.w, height: b.h }}
                      />
                    ),
                  )}
                {slide.nodes
                  .filter((n) => 'placeholder' in n && n.placeholder)
                  .map((n) => {
                    const label = EMPTY_LABEL[(n as ShapeRenderNode).placeholder!]
                    const editingIt = editing?.sourceId === n.sourceId
                    return (
                      <div
                        key={n.sourceId}
                        className="master-ph-mark"
                        style={{ left: n.box.x, top: n.box.y, width: n.box.w, height: n.box.h }}
                      >
                        {label && !hasText(n) && !editingIt ? t(label) : null}
                      </div>
                    )
                  })}
              </div>
            )}
            {editing && editNode && (
              <TextEditOverlay
                node={editNode}
                scale={slide.scale}
                caretPoint={editing.caret}
                onCommit={commitEdit}
                onCancel={() => setEditing(null)}
              />
            )}
          </div>
        </div>
      </div>
      <input
        ref={colorInputRef}
        type="color"
        style={{ position: 'fixed', left: -9999, top: -9999 }}
        onChange={(e) => void onColorPicked(e.target.value.toUpperCase())}
      />
      {compressOpen && (
        <CompressPicturesDialog
          hasSelection={compressible}
          onApply={(choice) => void compressPictures(choice)}
          onClose={() => setCompressOpen(false)}
        />
      )}
      {ctxMenu && (
        <ContextMenu
          x={ctxMenu.x}
          y={ctxMenu.y}
          items={ctxMenu.guide === undefined ? ctxItems : guideMenuItems(ctxMenu.guide, runCommand)}
          onClose={() => setCtxMenu(null)}
        />
      )}
    </div>
  )
}
