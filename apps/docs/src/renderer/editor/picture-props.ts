import type { Editor } from '@tiptap/core'
import { NodeSelection } from '@tiptap/pm/state'
import {
  NEW_PICTURE_TOKEN_PREFIX,
  pictureCropOf,
  runPictureAltOf,
  setPictureCrop,
} from '@genoffice/docx-engine'
import { runPictureTakesPreset, runPictureToPresetTr } from './arrange-target'
import { autoCropDataUrl, type CropWindow } from './auto-crop'
import { heldPictureToken } from './convert'
import { replaceSelectedPictureBytes } from './picture-bytes'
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
  /** it can stand at a preset place of the text area; one in a line of text leaves the line for it */
  canPreset: boolean
  /** the preset place it stands at; in the result, the one to move it to */
  preset: PicturePreset | null
  /** it floats: text wraps around it, or it lies over or under the text */
  floating: boolean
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
  return {
    widthPx,
    heightPx,
    rotDeg: Number(picked.inline ? a.rotDeg : a.imageRotDeg) || 0,
    canRotate: !picked.inline || turnsInLine(a),
    offsetPx:
      wrap && x != null && y != null
        ? { x: Number(x) / EMU_PER_PX, y: Number(y) / EMU_PER_PX }
        : null,
    canPreset: !picked.inline || runPictureTakesPreset(editor),
    preset: !picked.inline && presetH && presetV ? { h: presetH, v: presetV } : null,
    floating: !!wrap,
    dataUrl: String((picked.inline ? a.dataUrl : a.imageDataUrl) ?? ''),
    shownShare: picked.inline ? runPictureShownShare(a) : { w: 1, h: 1 },
  }
}

/** Size and Position's OK: the picture takes the size, turn and place in one undo step. */
export function applyPictureGeometry(editor: Editor, next: PictureGeometry): boolean {
  const picked = selectedPicture(editor)
  if (!picked || !editor.isEditable) return false
  const widthPx = Math.max(1, Math.round(next.widthPx))
  const heightPx = Math.max(1, Math.round(next.heightPx))
  const rot = ((Math.round(next.rotDeg) % 360) + 360) % 360 || null
  const offset = next.offsetPx
    ? {
        x: Math.round(next.offsetPx.x * EMU_PER_PX),
        y: Math.round(next.offsetPx.y * EMU_PER_PX),
      }
    : null
  const preset = picked.inline && !runPictureTakesPreset(editor) ? null : next.preset
  const attrs = picked.inline
    ? {
        ...picked.attrs,
        widthPx,
        heightPx,
        ...(turnsInLine(picked.attrs) ? { rotDeg: rot } : {}),
        ...(offset && !preset ? { offsetXEmu: offset.x, offsetYEmu: offset.y } : {}),
      }
    : {
        ...picked.attrs,
        imageWidthPx: widthPx,
        imageHeightPx: heightPx,
        imageRotDeg: rot,
        ...(preset
          ? {
              // the same place the Position gallery gives
              imageWrap: preset.h === 'right' ? 'square-right' : 'square-left',
              imagePosH: preset.h,
              imagePosV: preset.v,
              // what the save writes the pair against, so the page shows it there before a reopen
              imageRelH: 'margin',
              imageRelV: 'margin',
              imageOffsetXEmu: null,
              imageOffsetYEmu: null,
            }
          : offset
            ? { imageOffsetXEmu: offset.x, imageOffsetYEmu: offset.y }
            : {}),
      }
  const { state, view } = editor
  if (picked.inline && preset) {
    view.dispatch(runPictureToPresetTr(editor, { pos: picked.pos, attrs }, preset.h, preset.v))
    return true
  }
  const tr = state.tr.setNodeMarkup(picked.pos, undefined, attrs)
  view.dispatch(tr.setSelection(NodeSelection.create(tr.doc, picked.pos)))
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

export function setSelectedPictureAlt(editor: Editor, alt: string): boolean {
  const picked = selectedPicture(editor)
  const current = selectedPictureAlt(editor)
  if (!picked || current === null || !editor.isEditable) return false
  const text = alt.trim()
  if (text === current) return false
  if (!picked.inline)
    return editor
      .chain()
      .focus()
      .updateAttributes('docProtected', { imageAlt: text || null })
      .run()
  const { state, view } = editor
  const tr = state.tr.setNodeMarkup(picked.pos, undefined, { ...picked.attrs, altText: text })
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
