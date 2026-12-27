import { useEffect, useId, useMemo, useRef, useState, useSyncExternalStore } from 'react'
import type { KeyboardEvent, ReactNode } from 'react'
import { NodeSelection } from '@tiptap/pm/state'
import type { Editor } from '@tiptap/core'
import type { HfPictureEdit } from '@genoffice/docx-engine'
import { SpinField } from '@genoffice/ui'
import type { ActionCommandId } from '../../shared/commands'
import { NONE } from '../commands/menu-commands'
import { getActiveSubEditor } from '../editor/active-editor'
import {
  POSITIONS_H,
  POSITIONS_V,
  arrangeEditor,
  arrangeStateOf,
  type ArrangeState,
} from '../editor/arrange-target'
import { selectedGraphicFill } from '../editor/graphics-fill'
import type { HfFloatPick, HfFloatTarget } from '../editor/hf-float-edit'
import { clipboardHasPicture } from '../editor/paste-actions'
import { setPictureAspectLock, usePictureAspectLock } from '../editor/picture-aspect-lock'
import { restatedOffset } from '../editor/picture-layout'
import {
  selectedPictureAlt,
  selectedPictureGeometry,
  type PictureGeometry,
  type PictureGeometryPatch,
} from '../editor/picture-props'
import { pictureTurning, watchPictureTurning } from '../editor/picture-rotate'
import {
  PICTURE_TWIPS_MAX,
  PICTURE_TWIPS_MIN,
  ownPictureSize,
  scaleOf,
  sizeAtScale,
  sizeWithSide,
  type PictureSizePx,
} from '../editor/picture-size'
import { useI18n, type StringKey } from '../i18n/locale'
import { pxToTwips, twipsToPx } from '../units'
import { ColorDropdown } from './ColorDropdown'
import { WRAP_OPTIONS } from './ContextMenu'
import {
  FormatPaneFrame,
  PaneDropdown,
  PaneSection,
  Row,
  UnitField,
  useFormatPane,
} from './format-pane-parts'
import { IconFlipH, IconFlipV, IconRotateLeft, IconRotateRight } from './icons'
import { LengthInput } from './LengthInput'
import {
  FRAME_LABELS,
  OFFSET_TWIPS_MAX,
  PRESET_H,
  PRESET_V,
  WRAP_DIST_SIDES,
  WRAP_DIST_TWIPS_MAX,
  type OfferedFrame,
} from './MenuDialogs'
import type { RibbonFormatState } from './ribbon-format-state'
import {
  ARTISTIC_EFFECTS,
  BEVEL_PRESETS,
  LINE_DASHES,
  pictureFormatDetails,
  pictureFormatState,
  type PictureOp,
} from '@genoffice/docx-engine/picture-fx'
import { applyPictureFormat, previewPictureFormat, selectedPicture } from '../editor/picture-format'
import { pictureFxScheme } from '../editor/picture-fx-view'

type RunCommand = (id: ActionCommandId, payload?: string) => void

const TABS = ['fill', 'effects', 'layout', 'picture'] as const
type PaneTab = (typeof TABS)[number]

const TAB_FACE: Record<
  PaneTab,
  { label: StringKey; icon: 'paneFill' | 'paneLayout' | 'panePicture' | 'paneTextEffects' }
> = {
  fill: { label: 'ribbonBsFill', icon: 'paneFill' },
  effects: { label: 'ribbonPicPaneEffects', icon: 'paneTextEffects' },
  layout: { label: 'ribbonLayoutProperties', icon: 'paneLayout' },
  picture: { label: 'ribbonPicture', icon: 'panePicture' },
}

type SectionId =
  | 'fill'
  | 'line'
  | 'shadow'
  | 'reflection'
  | 'glow'
  | 'softEdge'
  | 'bevel'
  | 'rotation'
  | 'corrections'
  | 'color'
  | 'transparency'
  | 'artistic'
  | 'size'
  | 'wrap'
  | 'position'
  | 'alt'
  | 'edit'
  | 'change'

const DASH_KEYS: Record<(typeof LINE_DASHES)[number], StringKey> = {
  solid: 'ribbonPicDashSolid',
  sysDot: 'ribbonPicDashRoundDot',
  sysDash: 'ribbonPicDashSquareDot',
  dash: 'ribbonPicDashDash',
  dashDot: 'ribbonPicDashDashDot',
  lgDash: 'ribbonPicDashLongDash',
  lgDashDot: 'ribbonPicDashLongDashDot',
  lgDashDotDot: 'ribbonPicDashLongDashDotDot',
}

/** a value with a slider and a number box: moving previews, letting go applies */
function FxField({
  label,
  value,
  min,
  max,
  step = 1,
  unit,
  disabled,
  onPreview,
  onCommit,
}: {
  label: string
  value: number
  min: number
  max: number
  step?: number
  unit: string
  disabled: boolean
  onPreview: (v: number) => void
  onCommit: (v: number) => void
}) {
  const [draft, setDraft] = useState(String(value))
  const [moving, setMoving] = useState<number | null>(null)
  useEffect(() => setDraft(String(value)), [value])
  const clampTo = (v: number) => Math.min(max, Math.max(min, v))
  const commitDraft = () => {
    const v = Number(draft.replace(',', '.'))
    if (Number.isFinite(v) && clampTo(v) !== value) onCommit(clampTo(v))
    else setDraft(String(value))
  }
  const shown = moving ?? value
  return (
    <label className="pic-pane-field">
      <span className="pic-pane-field-label">{label}</span>
      <input
        type="range"
        min={min}
        max={max}
        step={step}
        value={shown}
        disabled={disabled}
        onChange={(e) => {
          const v = Number(e.target.value)
          setMoving(v)
          setDraft(String(v))
          onPreview(v)
        }}
        onPointerUp={() => {
          if (moving !== null && moving !== value) onCommit(moving)
          setMoving(null)
        }}
        onKeyUp={() => {
          if (moving !== null && moving !== value) onCommit(moving)
          setMoving(null)
        }}
      />
      <span className="pic-pane-number">
        <input
          type="text"
          inputMode="decimal"
          value={draft}
          disabled={disabled}
          aria-label={label}
          onChange={(e) => setDraft(e.target.value)}
          onBlur={commitDraft}
          onKeyDown={(e) => {
            if (e.key === 'Enter') commitDraft()
          }}
        />
        <span>{unit}</span>
      </span>
    </label>
  )
}

/** the tab and the folded sections stay as they were left, from picture to picture and when the pane reopens */
const kept: { tab: PaneTab; folded: ReadonlySet<SectionId> } = {
  tab: 'layout',
  folded: new Set(),
}

const SOLID_FILL = '000000'
const ALT_PAUSE_MS = 600

/** a command run from a control of the pane leaves the focus on that control, for the next key */
const TAKES_FOCUS: ReadonlySet<ActionCommandId> = new Set([
  'picture-wrap',
  'picture-rotate',
  'picture-flip',
  'picture-position',
])

/** Picture format pane: what this editor can change of a picture */
export function PictureFormatPane({
  editor,
  fs,
  onCommand,
  hfPicture,
  onHfPicture,
  onClose,
}: {
  editor: Editor
  fs: RibbonFormatState
  onCommand: RunCommand
  /** a floating header picture: selected on the page, in no editor */
  hfPicture: HfFloatPick | null
  onHfPicture: (target: HfFloatTarget, edit: HfPictureEdit) => void
  onClose: () => void
}) {
  const { t } = useI18n()
  const [tab, setTab] = useState<PaneTab>(kept.tab)
  const [folded, setFolded] = useState(kept.folded)

  const sub = getActiveSubEditor()
  const target = arrangeEditor(editor, sub)
  // the fields read the picture from the editor: a change redraws them
  const [, setFxTick] = useState(0)
  useEffect(() => {
    const bump = () => setFxTick((v) => v + 1)
    target.on('transaction', bump)
    return () => {
      target.off('transaction', bump)
    }
  }, [target])
  const inPicture = !hfPicture && fs.imageSelected && (!fs.sub || fs.inlinePicture)
  const sel = target.state.selection
  const node = inPicture && sel instanceof NodeSelection ? sel.node : null
  const at = sel.from
  const arrange = arrangeStateOf(editor, sub)
  // a header, footer or text box states no place on the page for its pictures
  const inBody = target === editor && !hfPicture
  /** where the focus goes back to, and whose history is undone */
  const home = hfPicture ? (sub ?? editor) : target
  const { state } = target
  const geometry = useMemo(
    () => (node && !fs.pictureBox ? selectedPictureGeometry(target) : null),
    // the frames are measured on the page: once for each state of the document
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [state, node, fs.pictureBox],
  )

  const pane = useFormatPane({ editor, home, inBody, onCommand })
  const { paneRef, typedRef, redraw, toDocument } = pane

  const run: RunCommand = (id, payload) => {
    const live = arrangeEditor(editor, getActiveSubEditor())
    if (live !== target || live.state.selection.from !== at) return
    const active = document.activeElement
    const held = paneRef.current?.contains(active) ? (active as HTMLElement) : null
    onCommand(id, payload)
    if (!held || !TAKES_FOCUS.has(id)) return
    // the document takes the focus a frame later
    requestAnimationFrame(() =>
      requestAnimationFrame(() => {
        if (held.isConnected && document.activeElement?.closest('.ProseMirror')) held.focus()
      }),
    )
  }
  const patch = (next: PictureGeometryPatch) => {
    typedRef.current = false
    run('picture-geometry', JSON.stringify(next))
  }

  // ---- picture effects, colour and corrections (picture-fx) ----
  const pic = selectedPicture(target)
  const fxDetails = pictureFormatDetails(pic?.format, pictureFxScheme())
  const fxState = pictureFormatState(pic?.format)
  const fxDisabled = !fs.editable || !pic
  const applyFx = (ops: PictureOp[]) => {
    previewPictureFormat(target, null)
    applyPictureFormat(target, ops)
  }
  const previewFx = (ops: PictureOp[]) => previewPictureFormat(target, ops)
  const fxField = (
    label: string,
    value: number,
    min: number,
    max: number,
    unit: string,
    ops: (v: number) => PictureOp[],
    step = 1,
  ) => (
    <FxField
      label={label}
      value={value}
      min={min}
      max={max}
      step={step}
      unit={unit}
      disabled={fxDisabled}
      onPreview={(v) => previewFx(ops(v))}
      onCommit={(v) => applyFx(ops(v))}
    />
  )
  const shadow = fxDetails.shadow ?? {
    kind: 'outer' as const,
    color: '000000',
    transparency: 60,
    size: 100,
    blur: 4,
    angle: 45,
    distance: 3,
  }
  const shadowOps = (change: Partial<typeof shadow>): PictureOp[] => [
    { op: 'shadowCustom', ...shadow, ...change },
  ]
  const glow = fxDetails.glow ?? { color: '4472C4', sizePt: 0, transparency: 60 }
  const glowOps = (change: Partial<typeof glow>): PictureOp[] => {
    const g = { ...glow, ...change }
    return [{ op: 'glowCustom', size: g.sizePt, color: g.color, transparency: g.transparency }]
  }
  const refl = fxDetails.reflection ?? { transparency: 50, size: 0, distancePt: 0, blurPt: 0.5 }
  const reflOps = (change: Partial<typeof refl>): PictureOp[] => {
    const r = { ...refl, ...change }
    return [
      {
        op: 'reflectionCustom',
        transparency: r.transparency,
        size: r.size,
        distance: r.distancePt,
        blur: r.blurPt,
      },
    ]
  }
  const bevel = fxDetails.bevel ?? { preset: 'circle', widthPt: 0, heightPt: 0 }
  const bevelOps = (change: Partial<typeof bevel>): PictureOp[] => {
    const b = { ...bevel, ...change }
    return [{ op: 'bevelCustom', preset: b.preset, width: b.widthPt, height: b.heightPt }]
  }
  const rot = fxDetails.rotation
  const rotOps = (change: Partial<typeof rot>): PictureOp[] => [
    { op: 'cameraRotation', ...rot, ...change },
  ]
  const line = fxDetails.line

  const sections: Record<PaneTab, SectionId[]> = { fill: [], effects: [], layout: [], picture: [] }
  if (node) {
    if (fs.graphicSelected) sections.fill.push('fill')
    if (pic) {
      sections.fill.push('line')
      sections.effects.push('shadow', 'reflection', 'glow', 'softEdge', 'bevel', 'rotation')
      sections.picture.push('corrections', 'color', 'transparency', 'artistic')
    }
    if (geometry || arrange.canRotate || arrange.canFlip) sections.layout.push('size')
    if (arrange.canWrap) sections.layout.push('wrap')
    if (geometry?.floating && inBody && (arrange.canPosition || geometry.shownOffsetPx))
      sections.layout.push('position')
    if (inBody && selectedPictureAlt(editor) !== null) sections.layout.push('alt')
    if (fs.pictureEditable) sections.picture.push('edit')
    if (fs.pictureChangeable) sections.picture.push('change')
  }
  if (hfPicture) sections.layout.push('size', 'position')
  const tabs = TABS.filter((id) => sections[id].length > 0)
  const shownTab = tabs.includes(tab) ? tab : (tabs.find((id) => id === 'layout') ?? tabs[0])
  const pickTab = (id: PaneTab) => {
    kept.tab = id
    setTab(id)
  }
  // a picture without the tab leads to Layout & Properties, and the next one stays there
  useEffect(() => {
    if (shownTab && shownTab !== tab) pickTab(shownTab)
  }, [shownTab, tab])

  const fold = (id: SectionId) => {
    const next = new Set(folded)
    if (!next.delete(id)) next.add(id)
    kept.folded = next
    setFolded(next)
  }

  const section = (id: SectionId, title: string, body: ReactNode) => (
    <PaneSection key={id} id={id} title={title} open={!folded.has(id)} onFold={() => fold(id)}>
      {body}
    </PaneSection>
  )

  const key = `${at}:${redraw}`
  const hfFields = (part: 'size' | 'position') =>
    hfPicture && (
      <HfPictureFields
        key={`${JSON.stringify(hfPicture.target)}:${redraw}`}
        part={part}
        box={hfPicture.box}
        onCommit={(edit) => {
          typedRef.current = false
          onHfPicture(hfPicture.target, edit)
        }}
        onEnter={toDocument}
      />
    )
  const bodies: Record<SectionId, () => ReactNode> = {
    fill: () =>
      section('fill', t('ribbonBsFill'), <FillFields fs={fs} editor={editor} run={run} />),
    line: () =>
      section(
        'line',
        t('ribbonPicLine'),
        <>
          <div className="pic-pane-choices" role="radiogroup">
            <label>
              <input
                type="radio"
                name="pic-line"
                checked={!line}
                disabled={fxDisabled}
                onChange={() => applyFx([{ op: 'lineNone' }])}
              />
              {t('ribbonPicNoLine')}
            </label>
            <label>
              <input
                type="radio"
                name="pic-line"
                checked={!!line}
                disabled={fxDisabled}
                onChange={() => applyFx([{ op: 'lineColor', color: '000000' }])}
              />
              {t('ribbonPicSolidLine')}
            </label>
          </div>
          <label className="pic-pane-field">
            <span className="pic-pane-field-label">{t('ribbonPbColor')}</span>
            <input
              type="color"
              value={`#${(line?.color ?? '000000').toLowerCase()}`}
              disabled={fxDisabled}
              onChange={(e) => applyFx([{ op: 'lineColor', color: e.target.value.slice(1) }])}
            />
          </label>
          {fxField(
            t('ribbonPbWidth'),
            line?.widthPt ?? 0.75,
            0.25,
            20,
            'pt',
            (v) => [{ op: 'lineWeight', value: v }],
            0.25,
          )}
          <label className="pic-pane-field">
            <span className="pic-pane-field-label">{t('ribbonPicDashType')}</span>
            <select
              value={line?.dash ?? 'solid'}
              disabled={fxDisabled}
              onChange={(e) => applyFx([{ op: 'lineDash', value: e.target.value }])}
            >
              {LINE_DASHES.map((dash) => (
                <option key={dash} value={dash}>
                  {t(DASH_KEYS[dash])}
                </option>
              ))}
            </select>
          </label>
        </>,
      ),
    shadow: () =>
      section(
        'shadow',
        t('ribbonPbShadow'),
        <>
          <label className="pic-pane-field">
            <span className="pic-pane-field-label">{t('ribbonPicShadowKind')}</span>
            <select
              value={fxDetails.shadow ? fxDetails.shadow.kind : 'none'}
              disabled={fxDisabled}
              onChange={(e) =>
                applyFx(
                  e.target.value === 'none'
                    ? [{ op: 'shadow', kind: 'none' }]
                    : shadowOps({ kind: e.target.value as 'outer' | 'inner' }),
                )
              }
            >
              <option value="none">{t('ribbonPicNoShadow')}</option>
              <option value="outer">{t('ribbonPicOuter')}</option>
              <option value="inner">{t('ribbonPicInner')}</option>
            </select>
          </label>
          <label className="pic-pane-field">
            <span className="pic-pane-field-label">{t('ribbonPbColor')}</span>
            <input
              type="color"
              value={`#${shadow.color.toLowerCase()}`}
              disabled={fxDisabled}
              onChange={(e) => applyFx(shadowOps({ color: e.target.value.slice(1) }))}
            />
          </label>
          {fxField(t('ribbonPicTransparency'), shadow.transparency, 0, 100, '%', (v) =>
            shadowOps({ transparency: v }),
          )}
          {fxField(t('ribbonPicSize'), shadow.size, 1, 200, '%', (v) => shadowOps({ size: v }))}
          {fxField(t('ribbonPicBlur'), shadow.blur, 0, 100, 'pt', (v) => shadowOps({ blur: v }))}
          {fxField(t('ribbonTfxGradientAngle'), shadow.angle, 0, 359, '°', (v) =>
            shadowOps({ angle: v }),
          )}
          {fxField(t('ribbonPicDistance'), shadow.distance, 0, 200, 'pt', (v) =>
            shadowOps({ distance: v }),
          )}
        </>,
      ),
    reflection: () =>
      section(
        'reflection',
        t('ribbonTfxReflection'),
        <>
          {fxField(t('ribbonPicTransparency'), refl.transparency, 0, 100, '%', (v) =>
            reflOps({ transparency: v }),
          )}
          {fxField(t('ribbonPicSize'), refl.size, 0, 100, '%', (v) => reflOps({ size: v }))}
          {fxField(t('ribbonPicDistance'), refl.distancePt, 0, 100, 'pt', (v) =>
            reflOps({ distancePt: v }),
          )}
          {fxField(
            t('ribbonPicBlur'),
            refl.blurPt,
            0,
            100,
            'pt',
            (v) => reflOps({ blurPt: v }),
            0.5,
          )}
        </>,
      ),
    glow: () =>
      section(
        'glow',
        t('ribbonTfxGlow'),
        <>
          <label className="pic-pane-field">
            <span className="pic-pane-field-label">{t('ribbonPbColor')}</span>
            <input
              type="color"
              value={`#${glow.color.toLowerCase()}`}
              disabled={fxDisabled}
              onChange={(e) =>
                applyFx(glowOps({ color: e.target.value.slice(1), sizePt: glow.sizePt || 5 }))
              }
            />
          </label>
          {fxField(t('ribbonPicSize'), glow.sizePt, 0, 150, 'pt', (v) => glowOps({ sizePt: v }))}
          {fxField(t('ribbonPicTransparency'), glow.transparency, 0, 100, '%', (v) =>
            glowOps({ transparency: v }),
          )}
        </>,
      ),
    softEdge: () =>
      section(
        'softEdge',
        t('ribbonPicSoftEdges'),
        fxField(t('ribbonPicSize'), fxDetails.softEdgePt, 0, 100, 'pt', (v) => [
          { op: 'softEdgeCustom', size: v },
        ]),
      ),
    bevel: () =>
      section(
        'bevel',
        t('ribbonPic3dFormat'),
        <>
          <label className="pic-pane-field">
            <span className="pic-pane-field-label">{t('ribbonPicTopBevel')}</span>
            <select
              value={fxDetails.bevel ? bevel.preset : 'none'}
              disabled={fxDisabled}
              onChange={(e) =>
                applyFx(
                  e.target.value === 'none'
                    ? [{ op: 'bevel', index: null }]
                    : bevelOps({
                        preset: e.target.value,
                        widthPt: bevel.widthPt || 6,
                        heightPt: bevel.heightPt || 6,
                      }),
                )
              }
            >
              <option value="none">{t('ribbonPicNoBevel')}</option>
              {BEVEL_PRESETS.map((prst) => (
                <option key={prst} value={prst}>
                  {t(`ribbonPicBevel${prst[0]!.toUpperCase()}${prst.slice(1)}` as StringKey)}
                </option>
              ))}
            </select>
          </label>
          {fxField(t('ribbonPbWidth'), bevel.widthPt, 0, 100, 'pt', (v) =>
            bevelOps({ widthPt: v }),
          )}
          {fxField(t('ribbonPicHeight'), bevel.heightPt, 0, 100, 'pt', (v) =>
            bevelOps({ heightPt: v }),
          )}
        </>,
      ),
    rotation: () =>
      section(
        'rotation',
        t('ribbonPic3dRotation'),
        <>
          {fxField(t('ribbonPicXRotation'), rot.x, 0, 359, '°', (v) => rotOps({ x: v }))}
          {fxField(t('ribbonPicYRotation'), rot.y, 0, 359, '°', (v) => rotOps({ y: v }))}
          {fxField(t('ribbonPicZRotation'), rot.z, 0, 359, '°', (v) => rotOps({ z: v }))}
          {fxField(t('ribbonStyleSetPerspective'), rot.perspective, 0, 120, '°', (v) =>
            rotOps({ perspective: v }),
          )}
        </>,
      ),
    corrections: () =>
      section(
        'corrections',
        t('ribbonPicCorrections'),
        <>
          {fxField(
            t('ribbonPicSharpness'),
            Math.round(fxState.sharpen * 100),
            -100,
            100,
            '%',
            (v) => [{ op: 'sharpen', value: v / 100 }],
          )}
          {fxField(
            t('ribbonTfxBrightness'),
            Math.round(fxState.bright * 100),
            -100,
            100,
            '%',
            (v) => [{ op: 'brightContrast', bright: v / 100, contrast: fxState.contrast }],
          )}
          {fxField(
            t('ribbonPicContrast'),
            Math.round(fxState.contrast * 100),
            -100,
            100,
            '%',
            (v) => [{ op: 'brightContrast', bright: fxState.bright, contrast: v / 100 }],
          )}
        </>,
      ),
    color: () =>
      section(
        'color',
        t('ribbonPicColor'),
        <>
          {fxField(
            t('ribbonPicSaturationLabel'),
            Math.round(fxState.saturation * 100),
            0,
            400,
            '%',
            (v) => [{ op: 'saturation', value: v / 100 }],
          )}
          {fxField(
            t('ribbonPicTemperature'),
            fxState.temperature,
            1500,
            11500,
            'K',
            (v) => [{ op: 'temperature', value: v }],
            100,
          )}
        </>,
      ),
    transparency: () =>
      section(
        'transparency',
        t('ribbonPicTransparency'),
        fxField(
          t('ribbonPicTransparency'),
          Math.round(fxState.transparency * 100),
          0,
          100,
          '%',
          (v) => [{ op: 'transparency', value: v / 100 }],
        ),
      ),
    artistic: () =>
      section(
        'artistic',
        t('ribbonPicArtistic'),
        <label className="pic-pane-field">
          <span className="pic-pane-field-label">{t('ribbonPicArtistic')}</span>
          <select
            value={fxState.artistic}
            disabled={fxDisabled}
            onChange={(e) => applyFx([{ op: 'artistic', kind: e.target.value }])}
          >
            <option value="none">{t('ribbonNone')}</option>
            {ARTISTIC_EFFECTS.map((kind) => (
              <option key={kind} value={kind}>
                {t(`ribbonPicArt${kind.slice(8).replace('Mosiaic', 'Mosaic')}` as StringKey)}
              </option>
            ))}
          </select>
        </label>,
      ),
    size: () =>
      section(
        'size',
        t(geometry || hfPicture ? 'ribbonGroupSize' : 'ribbonArrangeRotate'),
        hfFields('size') ?? (
          <SizeFields
            key={key}
            target={target}
            geometry={geometry}
            arrange={arrange}
            url={fs.imageDataUrl}
            run={run}
            patch={patch}
            onEnter={toDocument}
          />
        ),
      ),
    wrap: () =>
      section(
        'wrap',
        t('ribbonWrapText'),
        <WrapFields
          key={key}
          geometry={inBody ? geometry : null}
          arrange={arrange}
          run={run}
          patch={patch}
          onEnter={toDocument}
        />,
      ),
    position: () =>
      hfPicture
        ? section('position', t('ribbonPosition'), hfFields('position'))
        : geometry &&
          section(
            'position',
            t('ribbonPosition'),
            <PositionFields
              key={redraw}
              geometry={geometry}
              arrange={arrange}
              run={run}
              patch={patch}
              onEnter={toDocument}
            />,
          ),
    alt: () =>
      section(
        'alt',
        t('ribbonTabAltText'),
        <AltField
          key={key}
          value={selectedPictureAlt(editor) ?? ''}
          onCommit={(text) => {
            typedRef.current = false
            run('picture-set-alt', text)
          }}
        />,
      ),
    edit: () =>
      section(
        'edit',
        t('ribbonPicEdit'),
        <div className="pfp-actions">
          <button type="button" className="gs-btn" onClick={() => run('picture-edit', 'crop')}>
            {t('appCropMenu')}…
          </button>
          {inBody && geometry && (
            <button type="button" className="gs-btn" onClick={() => run('picture-auto-crop')}>
              {t('appAutoCrop')}
            </button>
          )}
          <button type="button" className="gs-btn" onClick={() => run('picture-edit', 'cutout')}>
            {t('ribbonRemoveBg')}…
          </button>
        </div>,
      ),
    change: () => section('change', t('appChangePicture'), <ChangeButtons run={run} />),
  }

  return (
    <FormatPaneFrame
      pane={pane}
      title={t(shownTab ? 'appFormatPicture' : 'ribbonFormatPane').replace(/…$/, '')}
      tabs={tabs.map((id) => ({ id, label: t(TAB_FACE[id].label), icon: TAB_FACE[id].icon }))}
      shownTab={shownTab}
      onTab={pickTab}
      disabled={!fs.editable}
      empty={t('ribbonFormatPaneEmpty')}
      onClose={onClose}
    >
      {shownTab && sections[shownTab].map((id) => bodies[id]())}
    </FormatPaneFrame>
  )
}

function LengthRow({
  label,
  name = label,
  px,
  min,
  max,
  onCommit,
  onEnter,
}: {
  label: string
  /** the spoken name, where the label alone does not say what it measures */
  name?: string
  px: number
  min: number
  max: number
  onCommit: (twips: number) => void
  onEnter: () => void
}) {
  return (
    <Row label={label}>
      <SpinField>
        <LengthInput
          value={pxToTwips(px)}
          min={min}
          max={max}
          ariaLabel={name}
          onCommit={(twips) => twips !== null && onCommit(twips)}
          onEnter={onEnter}
        />
      </SpinField>
    </Row>
  )
}

function SizeFields({
  target,
  geometry,
  arrange,
  url,
  run,
  patch,
  onEnter,
}: {
  target: Editor
  geometry: PictureGeometry | null
  arrange: ArrangeState
  url: string | null
  run: RunCommand
  patch: (next: PictureGeometryPatch) => void
  onEnter: () => void
}) {
  const { t } = useI18n()
  const locked = usePictureAspectLock()
  const [own, setOwn] = useState<PictureSizePx | null>(null)
  const share = geometry?.shownShare
  useEffect(() => {
    let live = true
    if (url && share)
      ownPictureSize(target, url).then(
        (size) => {
          if (live && size.w > 0 && size.h > 0) setOwn(size)
        },
        () => {},
      )
    return () => {
      live = false
    }
  }, [target, url, share?.w, share?.h]) // eslint-disable-line react-hooks/exhaustive-deps
  const now = geometry && { w: geometry.widthPx, h: geometry.heightPx }
  const resize = (size: PictureSizePx | null) =>
    size && patch({ widthPx: size.w, heightPx: size.h })
  const turn = (deg: number) => geometry && patch({ rotDeg: deg })
  // follows the picture while its grip is dragged
  const turning = useSyncExternalStore(watchPictureTurning, pictureTurning)
  return (
    <>
      {now && (
        <>
          {(['h', 'w'] as const).map((dim) => (
            <LengthRow
              key={dim}
              label={t(dim === 'h' ? 'ribbonPicHeight' : 'ribbonPicWidth')}
              px={now[dim]}
              min={PICTURE_TWIPS_MIN}
              max={PICTURE_TWIPS_MAX}
              onCommit={(twips) => resize(sizeWithSide(now, dim, twips, locked))}
              onEnter={onEnter}
            />
          ))}
          {geometry?.canRotate && (
            <Row label={t('ribbonArrangeRotate')}>
              <UnitField
                value={turning ?? geometry.rotDeg}
                unit="°"
                step={1}
                min={-3600}
                max={3600}
                ariaLabel={t('ribbonArrangeRotate')}
                onCommit={turn}
                onEnter={onEnter}
              />
            </Row>
          )}
          <Row label={t('ribbonSizeScale')}>
            <UnitField
              value={own && scaleOf(own, now)}
              unit="%"
              step={1}
              min={1}
              max={10000}
              ariaLabel={t('ribbonSizeScale')}
              onCommit={(percent) => own && resize(sizeAtScale(own, percent))}
              onEnter={onEnter}
            />
          </Row>
          <LockRow locked={locked} />
        </>
      )}
      <div className="pfp-row pfp-tools">
        {arrange.canRotate && (
          <>
            <IconButton label="ribbonRotateLeft" onClick={() => run('picture-rotate', '-90')}>
              <IconRotateLeft />
            </IconButton>
            <IconButton label="ribbonRotateRight" onClick={() => run('picture-rotate', '90')}>
              <IconRotateRight />
            </IconButton>
          </>
        )}
        {arrange.canFlip && (
          <>
            <IconButton label="ribbonFlipH" onClick={() => run('picture-flip', 'h')}>
              <IconFlipH />
            </IconButton>
            <IconButton label="ribbonFlipV" onClick={() => run('picture-flip', 'v')}>
              <IconFlipV />
            </IconButton>
          </>
        )}
        {geometry && (
          <button
            type="button"
            className="gs-btn pfp-reset"
            data-tip={t('ribbonResetSizeTip')}
            onClick={() => run('picture-reset-size')}
          >
            {t('ribbonResetSize')}
          </button>
        )}
      </div>
    </>
  )
}

/** A floating header picture has a size and a place measured from the page's edges. */
function HfPictureFields({
  part,
  box,
  onCommit,
  onEnter,
}: {
  part: 'size' | 'position'
  box: HfFloatPick['box']
  onCommit: (edit: HfPictureEdit) => void
  onEnter: () => void
}) {
  const { t } = useI18n()
  const locked = usePictureAspectLock()
  const { widthPx, heightPx } = box
  if (part === 'position')
    return (
      <>
        {(['posXPx', 'posYPx'] as const).map((axis) => (
          <LengthRow
            key={axis}
            label={t(axis === 'posXPx' ? 'ribbonWatermarkHorizontal' : 'ribbonPicVertical')}
            px={box[axis]}
            min={-OFFSET_TWIPS_MAX}
            max={OFFSET_TWIPS_MAX}
            onCommit={(twips) => onCommit({ widthPx, heightPx, [axis]: twipsToPx(twips) })}
            onEnter={onEnter}
          />
        ))}
        <Row label={t('ribbonPicRelativeTo')}>
          <span>{t(FRAME_LABELS.page)}</span>
        </Row>
      </>
    )
  return (
    <>
      {(['h', 'w'] as const).map((dim) => (
        <LengthRow
          key={dim}
          label={t(dim === 'h' ? 'ribbonPicHeight' : 'ribbonPicWidth')}
          px={dim === 'h' ? heightPx : widthPx}
          min={PICTURE_TWIPS_MIN}
          max={PICTURE_TWIPS_MAX}
          onCommit={(twips) => {
            const size = sizeWithSide({ w: widthPx, h: heightPx }, dim, twips, locked)
            onCommit({ widthPx: size.w, heightPx: size.h })
          }}
          onEnter={onEnter}
        />
      ))}
      <LockRow locked={locked} />
    </>
  )
}

function LockRow({ locked }: { locked: boolean }) {
  const { t } = useI18n()
  return (
    <label className="pfp-row pfp-check">
      <input
        type="checkbox"
        checked={locked}
        onChange={(e) => setPictureAspectLock(e.target.checked)}
      />
      {t('ribbonLockAspectRatio')}
    </label>
  )
}

function IconButton({
  label,
  onClick,
  children,
}: {
  label: StringKey
  onClick: () => void
  children: ReactNode
}) {
  const { t } = useI18n()
  return (
    <button
      type="button"
      className="gs-btn icon"
      aria-label={t(label)}
      data-tip={t(label)}
      onClick={onClick}
    >
      {children}
    </button>
  )
}

function WrapFields({
  geometry,
  arrange,
  run,
  patch,
  onEnter,
}: {
  geometry: PictureGeometry | null
  arrange: ArrangeState
  run: RunCommand
  patch: (next: PictureGeometryPatch) => void
  onEnter: () => void
}) {
  const { t } = useI18n()
  const options = WRAP_OPTIONS.filter((o) => !o.picturesOnly || arrange.kind !== 'pictureFrame')
  const sides = WRAP_DIST_SIDES.filter((o) => geometry?.wrapDistPx[o.side] !== undefined)
  return (
    <>
      <Row label={t('ribbonWrapStyle')}>
        <PaneDropdown
          wide
          value={arrange.wrap ?? NONE}
          options={options.map((o) => ({ value: o.value ?? NONE, label: t(o.labelKey) }))}
          ariaLabel={t('ribbonWrapStyle')}
          onPick={(value) => value !== (arrange.wrap ?? NONE) && run('picture-wrap', value)}
        />
      </Row>
      {sides.length > 0 && (
        <div className="pfp-group" role="group" aria-label={t('ribbonDropCapDistance')}>
          <div className="pfp-row pfp-group-title">{t('ribbonDropCapDistance')}</div>
          {sides.map(({ side, label }) => (
            <LengthRow
              key={side}
              label={t(label)}
              name={`${t('ribbonDropCapDistance')}: ${t(label)}`}
              px={geometry?.wrapDistPx[side] ?? 0}
              min={0}
              max={WRAP_DIST_TWIPS_MAX}
              onCommit={(twips) => patch({ wrapDistPx: { [side]: twipsToPx(twips) } })}
              onEnter={onEnter}
            />
          ))}
        </div>
      )}
    </>
  )
}

function PositionFields({
  geometry,
  arrange,
  run,
  patch,
  onEnter,
}: {
  geometry: PictureGeometry
  arrange: ArrangeState
  run: RunCommand
  patch: (next: PictureGeometryPatch) => void
  onEnter: () => void
}) {
  const { t } = useI18n()
  const { shownOffsetPx: offsetPx, frame, frameOrigins } = geometry
  // a picture placed in this session is saved with one frame for both axes: it is named, not offered
  const bothFrames =
    offsetPx && !frameOrigins.h && !frameOrigins.v && frame.h === frame.v ? frame.h : null
  const axis = (name: 'h' | 'v') => {
    if (!offsetPx) return null
    const along = name === 'h' ? 'x' : 'y'
    const label = t(name === 'h' ? 'ribbonWatermarkHorizontal' : 'ribbonPicVertical')
    const relative = t(
      name === 'h' ? 'ribbonPicHorizontalRelativeTo' : 'ribbonPicVerticalRelativeTo',
    )
    const origins = frameOrigins[name] as Partial<Record<OfferedFrame, number>> | null
    return (
      <>
        <LengthRow
          label={label}
          px={offsetPx[along]}
          min={-OFFSET_TWIPS_MAX}
          max={OFFSET_TWIPS_MAX}
          onCommit={(twips) => patch({ offsetPx: { ...offsetPx, [along]: twipsToPx(twips) } })}
          onEnter={onEnter}
        />
        {origins && (
          <Row label={relative}>
            <PaneDropdown
              value={frame[name] as OfferedFrame}
              options={(Object.keys(origins) as OfferedFrame[]).map((f) => ({
                value: f,
                label: t(FRAME_LABELS[f]),
              }))}
              ariaLabel={relative}
              onPick={(to) => {
                // the offset is restated with its frame, so the picture stays where it is on the page
                const moved = restatedOffset(
                  offsetPx[along],
                  frame[name] as OfferedFrame,
                  to,
                  origins,
                )
                if (moved !== null && to !== frame[name])
                  patch({
                    offsetPx: { ...offsetPx, [along]: moved },
                    frame: { ...frame, [name]: to },
                  })
              }}
            />
          </Row>
        )}
      </>
    )
  }
  return (
    <>
      {arrange.canPosition && (
        <div className="pfp-row pfp-place">
          <span className="pfp-label">{t('ribbonSizePosAlignment')}</span>
          <PlaceGrid
            at={arrange.posH && arrange.posV ? `${arrange.posH},${arrange.posV}` : null}
            onPick={(place) => run('picture-position', place)}
          />
        </div>
      )}
      {axis('h')}
      {axis('v')}
      {(bothFrames === 'margin' || bothFrames === 'page') && (
        <Row label={t('ribbonPicRelativeTo')}>
          <span>{t(FRAME_LABELS[bothFrames])}</span>
        </Row>
      )}
    </>
  )
}

const PLACES = POSITIONS_V.flatMap((v) => POSITIONS_H.map((h) => ({ h, v, id: `${h},${v}` })))
const PLACE_X = { left: 4, center: 8.5, right: 13 }
const PLACE_Y = { top: 4, center: 8.5, bottom: 13 }

/** The nine places of a picture on the text area; each cell draws its own. */
function PlaceGrid({ at, onPick }: { at: string | null; onPick: (place: string) => void }) {
  const { t } = useI18n()
  const here = PLACES.findIndex((p) => p.id === at)
  const onKeyDown = (e: KeyboardEvent<HTMLDivElement>) => {
    const cells = Array.from(e.currentTarget.querySelectorAll('button'))
    const i = cells.indexOf(document.activeElement as HTMLButtonElement)
    const step = { ArrowLeft: -1, ArrowRight: 1, ArrowUp: -3, ArrowDown: 3 }[e.key]
    if (i < 0 || step === undefined) return
    e.preventDefault()
    // left and right stay on their row
    const to =
      Math.abs(step) === 1 && Math.floor((i + step) / 3) !== Math.floor(i / 3) ? i : i + step
    cells[to]?.focus()
  }
  return (
    <div
      className="pfp-grid"
      role="group"
      aria-label={t('ribbonSizePosAlignment')}
      onKeyDown={onKeyDown}
    >
      {PLACES.map(({ h, v, id }, i) => {
        const name = [
          t(PRESET_V.find((o) => o.value === v)!.label),
          t(PRESET_H.find((o) => o.value === h)!.label),
        ].join(' · ')
        return (
          <button
            key={id}
            type="button"
            aria-pressed={i === here}
            aria-label={name}
            data-tip={name}
            data-place={id}
            tabIndex={i === Math.max(here, 0) ? 0 : -1}
            onClick={() => onPick(id)}
          >
            <svg width="24" height="24" viewBox="2 2 18 18" aria-hidden="true">
              <rect className="pfp-page" x="2.5" y="2.5" width="17" height="17" rx="1" />
              <rect
                className="pfp-spot"
                x={PLACE_X[h]}
                y={PLACE_Y[v]}
                width="5"
                height="5"
                rx="0.5"
              />
            </svg>
          </button>
        )
      })}
    </div>
  )
}

/** Typed text is the picture's after a pause, and when the field is left. */
function AltField({ value, onCommit }: { value: string; onCommit: (text: string) => void }) {
  const { t } = useI18n()
  const ref = useRef<HTMLTextAreaElement>(null)
  const timer = useRef(0)
  const commitRef = useRef(onCommit)
  commitRef.current = onCommit
  const valueRef = useRef(value)
  valueRef.current = value
  useEffect(() => {
    if (ref.current && document.activeElement !== ref.current) ref.current.value = value
  }, [value])
  useEffect(() => () => window.clearTimeout(timer.current), [])
  const commit = () => {
    window.clearTimeout(timer.current)
    const text = ref.current?.value.trim()
    if (text !== undefined && text !== valueRef.current) commitRef.current(text)
  }
  return (
    <textarea
      ref={ref}
      className="dlg-input pfp-alt"
      rows={4}
      defaultValue={value}
      aria-label={t('ribbonAltDescription')}
      placeholder={t('ribbonAltDescription')}
      onChange={() => {
        window.clearTimeout(timer.current)
        timer.current = window.setTimeout(commit, ALT_PAUSE_MS)
      }}
      onBlur={commit}
    />
  )
}

function FillFields({
  fs,
  editor,
  run,
}: {
  fs: RibbonFormatState
  editor: Editor
  run: RunCommand
}) {
  const { t } = useI18n()
  const name = useId()
  // undefined: not read yet, or not one plain colour
  const [fill, setFill] = useState<string | null | undefined>(undefined)
  const [last, setLast] = useState(SOLID_FILL)
  useEffect(() => {
    let live = true
    // the fill is read from the picture's SVG, which may have to be fetched
    void selectedGraphicFill(editor).then((next) => {
      if (!live) return
      setFill(next)
      if (next) setLast(next)
    })
    return () => {
      live = false
    }
  }, [editor, fs.imageKey, fs.imageDataUrl])
  const pick = (hex: string | null) => {
    setFill(hex)
    if (hex) setLast(hex)
    run('picture-graphics-fill', hex ?? NONE)
  }
  return (
    <>
      <div className="pfp-radios" role="radiogroup" aria-label={t('ribbonBsFill')}>
        <label>
          <input type="radio" name={name} checked={fill === null} onChange={() => pick(null)} />
          {t('ribbonPicNoFill')}
        </label>
        <label>
          <input type="radio" name={name} checked={!!fill} onChange={() => pick(last)} />
          {t('ribbonTfxSolidFill')}
        </label>
      </div>
      {fill && (
        <Row label={t('ribbonPbColor')}>
          <span className="pfp-color">
            <ColorDropdown
              value={fill}
              ariaLabel={t('ribbonPbColor')}
              onPick={(hex) => hex && pick(hex)}
            />
          </span>
        </Row>
      )}
    </>
  )
}

function ChangeButtons({ run }: { run: RunCommand }) {
  const { t } = useI18n()
  const [onClipboard, setOnClipboard] = useState(false)
  useEffect(() => {
    let live = true
    const look = () =>
      void clipboardHasPicture().then((has) => {
        if (live) setOnClipboard(has)
      })
    look()
    // copied in another app, or in this window
    window.addEventListener('focus', look)
    document.addEventListener('copy', look)
    return () => {
      live = false
      window.removeEventListener('focus', look)
      document.removeEventListener('copy', look)
    }
  }, [])
  return (
    <div className="pfp-actions">
      <button type="button" className="gs-btn" onClick={() => run('picture-replace')}>
        {t('appChangePictureFromFile')}
      </button>
      <button type="button" className="gs-btn" onClick={() => run('picture-replace-icon')}>
        {t('appChangePictureFromIcons')}
      </button>
      <button
        type="button"
        className="gs-btn"
        disabled={!onClipboard}
        onClick={() => run('picture-replace-clipboard')}
      >
        {t('appChangePictureFromClipboard')}
      </button>
    </div>
  )
}
