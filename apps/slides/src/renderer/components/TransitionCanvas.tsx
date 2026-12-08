/**
 * Plays a page transition over the stage it covers. The page left is a snapshot taken
 * before the turn; the page entered is snapshotted once it has rendered underneath, and
 * the canvas composites the two frame by frame (the same drawing the video export uses).
 */
import React, { useLayoutEffect, useRef } from 'react'
import type Konva from 'konva'
import { STAGE_BACKDROP, STAGE_CONTENT, type TransitionPlay } from '../transition-options'
import { drawTransition, WHOLE_PAGE } from '../video-export/transitions'

/** A stage snapshot; with its background and its content apart when the stage keeps them so. */
export type StageShot = HTMLCanvasElement & {
  backdrop?: HTMLCanvasElement
  content?: HTMLCanvasElement
}

/** Whether a transition of this kind is drawn from each page's background and content apart. */
export const needsParts = (kind: TransitionPlay['kind'] | undefined): boolean =>
  kind != null && kind !== 'morph' && WHOLE_PAGE.includes(kind)

/**
 * The stage as it is drawn now, at device resolution; null when it cannot be read.
 * `apart` also takes its two parts: two more draws of the stage, so only when they are used.
 */
export function snapshotStage(stage: Konva.Stage | null, apart = true): StageShot | null {
  if (!stage || stage.width() < 1 || stage.height() < 1) return null
  try {
    const shoot = (): HTMLCanvasElement => {
      // react-konva schedules a batchDraw; the picture is needed now
      for (const layer of stage.getLayers()) layer.draw()
      return stage.toCanvas({ pixelRatio: window.devicePixelRatio || 1 })
    }
    const shot: StageShot = shoot()
    const backdrop = apart && stage.findOne(`.${STAGE_BACKDROP}`)
    const content = apart && stage.findOne(`.${STAGE_CONTENT}`)
    if (backdrop && content) {
      try {
        content.visible(false)
        shot.backdrop = shoot()
        content.visible(true)
        backdrop.visible(false)
        shot.content = shoot()
      } finally {
        content.visible(true)
        backdrop.visible(true)
        for (const layer of stage.getLayers()) layer.draw()
      }
    }
    return shot
  } catch {
    return null
  }
}

function sized(
  src: HTMLCanvasElement | null | undefined,
  w: number,
  h: number,
  clear = false,
): HTMLCanvasElement {
  if (src && src.width === w && src.height === h) return src
  const out = document.createElement('canvas')
  out.width = w
  out.height = h
  const ctx = out.getContext('2d')
  if (ctx) {
    if (!clear) {
      ctx.fillStyle = '#000'
      ctx.fillRect(0, 0, w, h)
    }
    if (src) ctx.drawImage(src, 0, 0, w, h)
  }
  return out
}

/** The two parts of a snapshot at the canvas size; null when the stage did not give them apart. */
function parts(
  shot: StageShot | null,
  w: number,
  h: number,
): { backdrop: HTMLCanvasElement; content: HTMLCanvasElement } | null {
  return shot?.backdrop && shot.content
    ? { backdrop: sized(shot.backdrop, w, h), content: sized(shot.content, w, h, true) }
    : null
}

export function TransitionCanvas({
  play,
  prev,
  nextFrame,
  width,
  height,
  onDone,
}: {
  play: TransitionPlay
  /** the page left; null plays out of black */
  prev: StageShot | null
  /** called once the page entered has rendered under the canvas */
  nextFrame: () => StageShot | null
  /** CSS size of the stage covered */
  width: number
  height: number
  onDone: () => void
}) {
  const ref = useRef<HTMLCanvasElement>(null)
  const doneRef = useRef(onDone)
  doneRef.current = onDone
  const nextRef = useRef(nextFrame)
  nextRef.current = nextFrame

  useLayoutEffect(() => {
    const canvas = ref.current
    const ctx = canvas?.getContext('2d')
    const kind = play.kind
    // full-viewport motion is the highest vestibular risk: reduced motion turns the page at once
    const still = window.matchMedia?.('(prefers-reduced-motion: reduce)').matches
    if (!canvas || !ctx || kind === 'morph' || still) {
      doneRef.current()
      return
    }
    const w = canvas.width
    const h = canvas.height
    const from = sized(prev, w, h)
    // Dynamic Content holds the backgrounds and moves the content, when both pages give them apart
    const fromParts = WHOLE_PAGE.includes(kind) ? parts(prev, w, h) : null
    let toParts: ReturnType<typeof parts> = null
    // hold the page left until the page entered can be read: it must never show early
    ctx.drawImage(from, 0, 0)
    let raf = 0
    let to: HTMLCanvasElement | null = null
    let startedAt = 0
    let waited = 0
    const frame = (now: number) => {
      if (!to) {
        // one frame for effects that settle the entered page (its animations' first state)
        if (waited++ < 1) {
          raf = requestAnimationFrame(frame)
          return
        }
        const entered = nextRef.current()
        to = sized(entered, w, h)
        toParts = fromParts && parts(entered, w, h)
        startedAt = now
      }
      const u = play.durationMs > 0 ? (now - startedAt) / play.durationMs : 1
      if (u >= 1) {
        doneRef.current()
        return
      }
      if (fromParts && toParts) {
        drawTransition(ctx, fromParts.content, toParts.content, kind, u, w, h, play.variant, {
          prev: fromParts.backdrop,
          next: toParts.backdrop,
        })
      } else drawTransition(ctx, from, to, kind, u, w, h, play.variant)
      raf = requestAnimationFrame(frame)
    }
    raf = requestAnimationFrame(frame)
    return () => cancelAnimationFrame(raf)
    // one run per mount: the parent remounts it (key) for every transition
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [])

  const ratio = window.devicePixelRatio || 1
  return (
    <canvas
      ref={ref}
      className="ss-transition"
      data-transition={play.kind}
      width={Math.max(1, Math.round(width * ratio))}
      height={Math.max(1, Math.round(height * ratio))}
      style={{ width, height }}
    />
  )
}
