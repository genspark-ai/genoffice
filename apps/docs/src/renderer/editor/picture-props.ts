import type { Editor } from '@tiptap/core'
import { closeHistory } from '@tiptap/pm/history'
import { NodeSelection } from '@tiptap/pm/state'
import {
  NEW_PICTURE_TOKEN_PREFIX,
  pictureCropOf,
  runPictureAltOf,
  setPictureCrop,
} from '@genoffice/docx-engine'
import {
  presetAttrs,
  runPictureMovesToBlock,
  runPictureTakesPreset,
  runPictureToPresetTr,
  runPresetAttrs,
} from './arrange-target'
import { autoCropDataUrl, type CropWindow } from './auto-crop'
import { heldPictureToken } from './convert'
import { settlePagePlace } from './page-place'
import { replaceSelectedPictureBytes } from './picture-bytes'
import {
  NO_FRAME_ORIGINS,
  honouredWrapDistSides,
  isOfferedFrameH,
  isOfferedFrameV,
  measureFrameOrigins,
  placedOffsetPx,
  pictureLayoutFacts,
  relAttrOf,
  restatableAxes,
  shownWrapDistPx,
  wrapDistAttr,
  type FrameOrigins,
  type WrapDistSide,
} from './picture-layout'
import type { PictureVector } from './picture-vectors'

const EMU_PER_PX = 9525

/** what Size and Position shows of the selected picture */
export interface PictureGeometry {
  widthPx: number
  heightPx: number
  /** degrees clockwise, 0-359 */
  rotDeg: number
  /** a picture drawn from several of a group has no one turn to set */
  canRotate: boolean
  /** a floating picture placed by offsets: where it is, px from what its anchor measures from */
  offsetPx: { x: number; y: number } | null
  /** where a floating picture stands, its offsets or not: the pane shows it */
  shownOffsetPx: { x: number; y: number } | null
  /** it can stand at a preset place of the text area; one in a line of text leaves the line for it */
  canPreset: boolean
  /** the preset place it stands at; in the result, the one to move it to */
  preset: PicturePreset | null
  /** it floats: text wraps around it, or it lies over or under the text */
  floating: boolean
  /** px, for the sides the page keeps clear under this wrap */
  wrapDistPx: Partial<Record<WrapDistSide, number>>
  /** a frame the page does not lay out is named as the file spells it */
  frame: { h: string; v: string }
  frameOrigins: FrameOrigins
  /** the picture's bytes, for the size it was made at */
  dataUrl: string
  /** the share of those bytes the file's crop shows, each way: Word counts that part as the picture's own size */
  shownShare: { w: number; h: number }
}

/** The share of its bitmap a picture in a line of text shows each way (over 1: the crop adds space). */
export function runPictureShownShare(attrs: Record<string, unknown>): { w: number; h: number } {
  const crop = attrs.layers ? null : pictureCropOf(String(attrs.xml ?? ''))
  const share = (a: number, b: number) => (1 - a - b > 0 ? 1 - a - b : 1)
  return crop ? { w: share(crop.l, crop.r), h: share(crop.t, crop.b) } : { w: 1, h: 1 }
}

export interface PicturePreset {
  h: 'left' | 'center' | 'right'
  v: 'top' | 'center' | 'bottom'
}

const PRESET_H = ['left', 'center', 'right'] as const
const PRESET_V = ['top', 'center', 'bottom'] as const

interface Selected {
  pos: number
  inline: boolean
  attrs: Record<string, unknown>
}

function selectedPicture(editor: Editor): Selected | null {
  const sel = editor.state.selection
  if (!(sel instanceof NodeSelection)) return null
  const { node } = sel
  if (node.type.name === 'docInlineImage') return { pos: sel.from, inline: true, attrs: node.attrs }
  if (node.type.name === 'docProtected' && node.attrs.blockType === 'image')
    return { pos: sel.from, inline: false, attrs: node.attrs }
  return null
}

// the turn is written on the one a:xfrm of a DrawingML picture
const turnsInLine = (attrs: Record<string, unknown>): boolean => {
  const xml = String(attrs.xml ?? '')
  return !attrs.rule && !attrs.layers && (!xml || /<wp:(?:inline|anchor)[\s>]/.test(xml))
}

export function selectedPictureGeometry(editor: Editor): PictureGeometry | null {
  const picked = selectedPicture(editor)
  if (!picked) return null
  const a = picked.attrs
  const widthPx = Number(picked.inline ? a.widthPx : a.imageWidthPx)
  const heightPx = Number(picked.inline ? a.heightPx : a.imageHeightPx)
  if (!(widthPx > 0) || !(heightPx > 0)) return null
  const x = picked.inline ? a.offsetXEmu : a.imageOffsetXEmu
  const y = picked.inline ? a.offsetYEmu : a.imageOffsetYEmu
  const wrap = picked.inline ? a.wrap : a.imageWrap
  const presetH = PRESET_H.find((k) => k === a.imagePosH)
  const presetV = PRESET_V.find((k) => k === a.imagePosV)
  const facts = pictureLayoutFacts(picked.inline, a)
  const placed = !!wrap && x != null && y != null
  const offsetPx = placed ? { x: Number(x) / EMU_PER_PX, y: Number(y) / EMU_PER_PX } : null
  const shownOffsetPx = offsetPx ?? (wrap ? placedOffsetPx(editor.view, picked.pos) : null)
  return {
    widthPx,
    heightPx,
    rotDeg: Number(picked.inline ? a.rotDeg : a.imageRotDeg) || 0,
    canRotate: !picked.inline || turnsInLine(a),
    offsetPx,
    shownOffsetPx,
    wrapDistPx: shownWrapDistPx(facts, a),
    frame: facts.frame,
    // a picture block put in this session is saved with one frame for both axes
    frameOrigins:
      shownOffsetPx && (picked.inline || a.docxIndex != null)
        ? measureFrameOrigins(editor.view, picked.pos)
        : NO_FRAME_ORIGINS,
    canPreset: !picked.inline || runPictureTakesPreset(editor),
    preset: !picked.inline && presetH && presetV ? { h: presetH, v: presetV } : null,
    floating: !!wrap,
    dataUrl: String((picked.inline ? a.dataUrl : a.imageDataUrl) ?? ''),
    shownShare: picked.inline ? runPictureShownShare(a) : { w: 1, h: 1 },
  }
}

/** A value left as the dialog showed it keeps its attr: a distance the file does not name stays unnamed. */
function layoutAttrs(
  picked: Selected,
  next: PictureGeometry,
  placed: boolean,
): Record<string, unknown> {
  const facts = pictureLayoutFacts(picked.inline, picked.attrs)
  const shown = shownWrapDistPx(facts, picked.attrs)
  const out: Record<string, unknown> = {}
  for (const side of honouredWrapDistSides(facts)) {
    const px = next.wrapDistPx[side]
    if (px === undefined || !Number.isFinite(px)) continue
    const emu = Math.max(0, Math.round(px * EMU_PER_PX))
    if (emu !== Math.round((shown[side] ?? 0) * EMU_PER_PX))
      out[wrapDistAttr(picked.inline, side)] = emu
  }
  if (!placed) return out
  const [relH, relV] = picked.inline ? ['relH', 'relV'] : ['imageRelH', 'imageRelV']
  const axes = restatableAxes(facts)
  if (axes.h && next.frame.h !== facts.frame.h && isOfferedFrameH(next.frame.h))
    out[relH] = relAttrOf(next.frame.h)
  if (axes.v && next.frame.v !== facts.frame.v && isOfferedFrameV(next.frame.v))
    out[relV] = relAttrOf(next.frame.v)
  return out
}

/** what the Format Picture pane changes at once, the rest staying as the file has it */
export type PictureGeometryPatch = Partial<
  Pick<PictureGeometry, 'widthPx' | 'heightPx' | 'rotDeg' | 'offsetPx' | 'wrapDistPx' | 'frame'>
>

const same = (a: unknown, b: unknown): boolean =>
  typeof a === 'number' && typeof b === 'number' ? Math.abs(a - b) < 1e-6 : a === b

/** a field that sends the value the picture has already must not leave an empty undo step */
const changesNothing = (now: PictureGeometry, patch: PictureGeometryPatch): boolean =>
  (Object.keys(patch) as Array<keyof PictureGeometryPatch>).every((field) => {
    const was = now[field] as unknown
    const next = patch[field] as unknown
    if (!was || !next || typeof was !== 'object' || typeof next !== 'object') return same(was, next)
    return Object.entries(next).every(([k, v]) => same((was as Record<string, unknown>)[k], v))
  })

/** One edit of the Format Picture pane, one undo step: only what the patch names is written again. */
export function patchPictureGeometry(editor: Editor, patch: PictureGeometryPatch): boolean {
  const now = selectedPictureGeometry(editor)
  if (!now || changesNothing(now, patch)) return false
  return applyPictureGeometry(
    editor,
    { ...now, ...patch, wrapDistPx: { ...now.wrapDistPx, ...patch.wrapDistPx }, preset: null },
    patch,
  )
}

/**
 * Size and Position's OK: the picture takes the size, turn and place in one undo step.
 * With `only`, a size or turn it does not name keeps the fraction the file gave it.
 */
export function applyPictureGeometry(
  editor: Editor,
  next: PictureGeometry,
  only?: PictureGeometryPatch,
): boolean {
  const picked = selectedPicture(editor)
  if (!picked || !editor.isEditable) return false
  const keeps = (field: keyof PictureGeometryPatch) => !!only && only[field] === undefined
  const widthPx = keeps('widthPx') ? next.widthPx : Math.max(1, Math.round(next.widthPx))
  const heightPx = keeps('heightPx') ? next.heightPx : Math.max(1, Math.round(next.heightPx))
  const rot = keeps('rotDeg')
    ? next.rotDeg || null
    : ((Math.round(next.rotDeg) % 360) + 360) % 360 || null
  const offset = next.offsetPx
    ? {
        x: Math.round(next.offsetPx.x * EMU_PER_PX),
        y: Math.round(next.offsetPx.y * EMU_PER_PX),
      }
    : null
  const preset = picked.inline && !runPictureTakesPreset(editor) ? null : next.preset
  const layout = preset ? {} : layoutAttrs(picked, next, !!offset)
  const attrs = picked.inline
    ? {
        ...picked.attrs,
        ...layout,
        widthPx,
        heightPx,
        ...(turnsInLine(picked.attrs) ? { rotDeg: rot } : {}),
        ...(offset && !preset ? { offsetXEmu: offset.x, offsetYEmu: offset.y } : {}),
      }
    : {
        ...picked.attrs,
        ...layout,
        imageWidthPx: widthPx,
        imageHeightPx: heightPx,
        imageRotDeg: rot,
        ...(preset
          ? {
              // the same place the Position gallery gives
              ...presetAttrs(picked.attrs.imageWrap, preset.h, preset.v),
            }
          : offset
            ? {
                imageOffsetXEmu: offset.x,
                imageOffsetYEmu: offset.y,
                // offsets take the place of an alignment
                imagePosH: null,
                imagePosV: null,
              }
            : {}),
      }
  const { state, view } = editor
  if (picked.inline && preset) {
    if (runPictureMovesToBlock(editor)) {
      view.dispatch(runPictureToPresetTr(editor, { pos: picked.pos, attrs }, preset.h, preset.v))
      return true
    }
    const own = { ...attrs, ...runPresetAttrs(picked.attrs.wrap, preset.h, preset.v) }
    const tr = state.tr.setNodeMarkup(picked.pos, undefined, own)
    view.dispatch(tr.setSelection(NodeSelection.create(tr.doc, picked.pos)))
    return true
  }
  // edits made one right after the other in the pane are undone one by one
  const start = only ? closeHistory(state.tr) : state.tr
  const tr = start.setNodeMarkup(picked.pos, undefined, attrs)
  tr.setSelection(NodeSelection.create(tr.doc, picked.pos))
  view.dispatch(preset || only?.offsetPx ? settlePagePlace(view, tr, picked.pos) : tr)
  return true
}

/** the alternative text of the selected picture; null when no picture that can hold one is selected */
export function selectedPictureAlt(editor: Editor): string | null {
  const picked = selectedPicture(editor)
  if (!picked) return null
  if (!picked.inline) return String(picked.attrs.imageAlt ?? '')
  if (picked.attrs.rule) return null
  if (picked.attrs.altText != null) return String(picked.attrs.altText)
  const xml = String(picked.attrs.xml ?? '')
  // a picture inserted in this session gets its drawing when the file is saved
  return xml ? runPictureAltOf(xml) : ''
}

/** `focus` false leaves the focus in the pane the text is typed in */
export function setSelectedPictureAlt(editor: Editor, alt: string, focus = true): boolean {
  const picked = selectedPicture(editor)
  const current = selectedPictureAlt(editor)
  if (!picked || current === null || !editor.isEditable) return false
  const text = alt.trim()
  if (text === current) return false
  if (!picked.inline && focus)
    return editor
      .chain()
      .focus()
      .updateAttributes('docProtected', { imageAlt: text || null })
      .run()
  const { state, view } = editor
  const tr = (focus ? state.tr : closeHistory(state.tr)).setNodeMarkup(picked.pos, undefined, {
    ...picked.attrs,
    ...(picked.inline ? { altText: text } : { imageAlt: text || null }),
  })
  view.dispatch(tr.setSelection(NodeSelection.create(tr.doc, picked.pos)))
  return true
}

/**
 * Word's Auto Crop: the uniform border around the selected picture goes, and
 * what is left keeps the scale it was shown at. False when there is no border.
 */
export async function autoCropSelectedPicture(editor: Editor): Promise<boolean> {
  const picked = selectedPicture(editor)
  if (!picked || !editor.isEditable) return false
  const srcOf = (p: Selected) => String((p.inline ? p.attrs.dataUrl : p.attrs.imageDataUrl) ?? '')
  const src = srcOf(picked)
  if (!src) return false
  const keepsPart = keepsVectorPart(picked)
  const drawing = picked.inline && !keepsPart ? inlineDrawingForNewBytes(picked.attrs) : ''
  if (drawing === null) return false
  // a picture the file crops shows a part of its bytes: the border is looked for in that part
  const fileCrop: CropWindow | null = picked.inline
    ? pictureCropOf(String(picked.attrs.xml ?? ''))
    : (picked.attrs.imageCrop as CropWindow | null)
  let cropped: Awaited<ReturnType<typeof autoCropDataUrl>>
  try {
    cropped = await autoCropDataUrl(src, fileCrop)
  } catch {
    return false
  }
  if (!cropped) return false
  // the decode took a moment: only the picture that was asked about is cropped
  const now = selectedPicture(editor)
  if (!now || now.pos !== picked.pos || srcOf(now) !== src) return true
  const shownW = Number(picked.inline ? picked.attrs.widthPx : picked.attrs.imageWidthPx)
  const shownH = Number(picked.inline ? picked.attrs.heightPx : picked.attrs.imageHeightPx)
  const shown = {
    widthPx: ((shownW || cropped.width) * cropped.box.w) / cropped.width,
    heightPx: ((shownH || cropped.height) * cropped.box.h) / cropped.height,
  }
  const widthPx = Math.max(1, Math.round(shown.widthPx))
  const heightPx = Math.max(1, Math.round(shown.heightPx))
  if (keepsPart && !picked.inline) {
    editor
      .chain()
      .focus()
      .updateAttributes('docProtected', {
        imageCrop: cropped.window,
        imageWidthPx: widthPx,
        imageHeightPx: heightPx,
      })
      .run()
    return true
  }
  if (!picked.inline) {
    await replaceSelectedPictureBytes(editor, cropped.dataUrl, shown)
    return true
  }
  const { state, view } = editor
  const tr = state.tr.setNodeMarkup(
    picked.pos,
    undefined,
    keepsPart
      ? {
          ...now.attrs,
          // a picture in a line of text carries its crop in its drawing
          xml: setPictureCrop(String(now.attrs.xml), cropped.window),
          widthPx,
          heightPx,
        }
      : {
          ...now.attrs,
          dataUrl: cropped.dataUrl,
          vector: null,
          metafile: false,
          fillRect: null,
          xml: drawing,
          widthPx,
          heightPx,
        },
  )
  view.dispatch(tr.setSelection(NodeSelection.create(tr.doc, picked.pos)))
  return true
}

/**
 * A picture of the file drawn from a vector part (an SVG beside its bitmap,
 * an EMF or a WMF): cropping it leaves the part alone and writes the crop,
 * where new bytes would put a bitmap in the vector's place.
 */
function keepsVectorPart(picked: Selected): boolean {
  const a = picked.attrs
  if (picked.inline) {
    const xml = String(a.xml ?? '')
    if (a.rule || a.layers || a.fillRect || !isOnePictureOfTheFile(xml)) return false
    const vector = a.vector as PictureVector | null
    return !!a.metafile || (!!vector?.url && vector.for === a.dataUrl)
  }
  if (a.docxIndex == null || a.imageReplace || a.imageFillRect) return false
  const vector = a.imageVector as PictureVector | null
  return !!a.imageMetafile || (!!vector?.url && vector.for === a.imageDataUrl)
}

const BLIP_EMBED = /(<a:blip\b[^>]*\br:embed=")[^"]*(")/

/** the drawing holds one picture whose bytes are still the file's own */
function isOnePictureOfTheFile(xml: string): boolean {
  return (
    (xml.match(/<pic:pic[\s>]/g) ?? []).length === 1 &&
    /<pic:blipFill\b/.test(xml) &&
    BLIP_EMBED.test(xml) &&
    !xml.includes(NEW_PICTURE_TOKEN_PREFIX)
  )
}

/**
 * The drawing a picture in a line of text saves once its bytes are others:
 * the file's own drawing pointed at them, '' for one the save draws itself.
 * Null when the drawing cannot take them: a rule, a vector picture, or more
 * than one picture.
 */
export function inlineDrawingForNewBytes(attrs: Record<string, unknown>): string | null {
  if (attrs.rule || attrs.vector || attrs.layers) return null
  const xml = String(attrs.xml ?? '')
  if (!xml) return ''
  if ((xml.match(/<pic:pic[\s>]/g) ?? []).length !== 1 || !BLIP_EMBED.test(xml)) return null
  if (/svgBlip\b/.test(xml)) return null
  // the new bytes are the part the file's crop showed: the crop goes with the old ones
  return (
    xml
      .replace(BLIP_EMBED, `$1${heldPictureToken()}$2`)
      .replace(/<a:srcRect\b[^>]*?(?:\/>|>\s*<\/a:srcRect>)/, '')
      // a fill window would clip the new bytes as the crop would
      .replace(/<a:fillRect\b[^>]+\/>/, '<a:fillRect/>')
  )
}
