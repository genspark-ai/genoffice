/**
 * Picture formatting: the formatting model read from and written to a
 * picture's drawing XML, the ribbon / pane operations, and a renderer that
 * draws the result as the format specifies.
 */
export * from './color'
export { attr, child, local, parseEl, toXml, type FxEl } from './el'
export * from './edit'
export * from './extent'
export * from './format'
export * from './presets'
export { Img, Mask } from './render/img'
export { buildSpec, type FrameInfo, type Spec } from './render/spec'
export { renderPicture, type RenderResult } from './render/render'
export { has3D, sceneView } from './render/camera'
export { applyImgEffect, applyBlipFx, TUNE } from './render/effects'
