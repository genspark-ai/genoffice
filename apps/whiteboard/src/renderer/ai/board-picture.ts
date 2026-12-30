import type { AgentImage } from '@genoffice/agent-core'
import type { Canvas } from '../../shared/board'
import { pagePicture } from '../page-picture'

// the longest side a vision model reads without scaling the picture down itself
const MAX_SIDE = 1568

/** The size a picture of that many pixels is sent at: whole, and no side past 1568. */
export function sentSize(width: number, height: number): { width: number; height: number } {
  const scale = Math.min(1, MAX_SIDE / Math.max(width, height, 1))
  return {
    width: Math.max(1, Math.round(width * scale)),
    height: Math.max(1, Math.round(height * scale)),
  }
}

/** The objects as the board draws them, for a model that takes images; none where there is nothing to draw or it cannot be drawn. */
export async function boardPicture(canvas: Canvas): Promise<AgentImage | undefined> {
  if (!canvas.shapes.length) return
  const { markup, pixelWidth, pixelHeight } = pagePicture(canvas, 'ai-')
  const url = URL.createObjectURL(new Blob([markup], { type: 'image/svg+xml' }))
  try {
    const image = new Image()
    await new Promise((resolve, reject) => {
      image.onload = resolve
      image.onerror = reject
      image.src = url
    })
    const size = sentSize(pixelWidth, pixelHeight)
    const sheet = document.createElement('canvas')
    sheet.width = size.width
    sheet.height = size.height
    const ctx = sheet.getContext('2d')
    if (!ctx) return
    ctx.drawImage(image, 0, 0, size.width, size.height)
    const base64 = sheet.toDataURL('image/png').split(',')[1]
    return base64 ? { base64, mime: 'image/png' } : undefined
  } catch {
    return
  } finally {
    URL.revokeObjectURL(url)
  }
}
