/**
 * Show tween for the Morph transition — a Konva approximation of PowerPoint "Morph".
 *
 * Pairing rules: elements of the previous and target pages match by stable keys — cNvPr id first
 * (same-id elements produced by duplicating a page), then cNvPr name (same-named shapes); each key
 * is consumed one-to-one. Paired elements tween position/size/rotation (around the target box
 * center), new elements on the target page fade in, elements unique to the previous page fade out.
 * The decoration layer (master/layout) renders statically per the target page — in the common
 * same-layout case it's identical anyway; with different layouts we accept an instant switch.
 */
import React, { useEffect, useMemo, useRef, useState } from 'react'
import { Stage, Layer, Rect, Group } from 'react-konva'
import type Konva from 'konva'
import type {
  GlyphRun,
  RenderNode,
  RenderSlide,
  RenderTextLayout,
  ShapeRenderNode,
} from '@genoffice/pptx-render'
import type { ShapeKey } from '../../shared/ipc'
import { fillToKonva } from '../konva-adapter'
import { StaticNode } from '../NodeBody'
import { lettersOnly, withoutText } from '../anim-draw'
import {
  enteringOpacity,
  leavingOpacity,
  travellingColor,
  wordPlan,
  type MeasureRun,
  type MorphTextUnit,
  type TextPiece,
} from '../morph-text'

/** Tween duration (ms); PowerPoint Morph defaults to longer, we use a snappier 500ms. */
const MORPH_MS = 500

function easeInOut(t: number): number {
  return t < 0.5 ? 2 * t * t : 1 - ((2 - 2 * t) * (2 - 2 * t)) / 2
}

function lerp(a: number, b: number, t: number): number {
  return a + (b - a) * t
}

/** Tween source for each content node on the target page (no from = new, fades in). */
interface MorphPlan {
  /** Target node sourceId → paired node on the previous page */
  fromOf: Map<string, RenderNode>
  /** Nodes unique to the previous page (fade out) */
  leaving: RenderNode[]
}

function buildPlan(
  from: RenderSlide,
  to: RenderSlide,
  fromKeys: ShapeKey[],
  toKeys: ShapeKey[],
): MorphPlan {
  const keyOf = (keys: ShapeKey[]) => new Map(keys.map((k) => [k.sourceId, k]))
  const fk = keyOf(fromKeys)
  const tk = keyOf(toKeys)
  // Previous page content node index: one table each for cNvPr id and name (same keys queue up, first come first paired)
  const bySpid = new Map<number, RenderNode[]>()
  const byName = new Map<string, RenderNode[]>()
  for (const n of from.nodes) {
    if (n.decoration) continue
    const k = fk.get(n.sourceId)
    if (!k) continue
    if (k.spid != null) {
      const arr = bySpid.get(k.spid) ?? []
      arr.push(n)
      bySpid.set(k.spid, arr)
    }
    if (k.name) {
      const arr = byName.get(k.name) ?? []
      arr.push(n)
      byName.set(k.name, arr)
    }
  }
  const used = new Set<RenderNode>()
  const take = (arr: RenderNode[] | undefined): RenderNode | null => {
    for (const n of arr ?? []) {
      if (!used.has(n)) {
        used.add(n)
        return n
      }
    }
    return null
  }
  const fromOf = new Map<string, RenderNode>()
  for (const n of to.nodes) {
    if (n.decoration) continue
    const k = tk.get(n.sourceId)
    if (!k) continue
    const match =
      (k.spid != null ? take(bySpid.get(k.spid)) : null) ??
      (k.name ? take(byName.get(k.name)) : null)
    if (match) fromOf.set(n.sourceId, match)
  }
  const leaving = from.nodes.filter((n) => !n.decoration && !used.has(n))
  return { fromOf, leaving }
}

type MorphOption = 'byObject' | 'byWord' | 'byChar'
/** Morph's option as the slide's transition names it; anything else is Objects */
export const morphOption = (variant: string | null | undefined): MorphOption =>
  variant === 'byWord' || variant === 'byChar' ? variant : 'byObject'

let measureCtx: CanvasRenderingContext2D | null | undefined
/** Width of a piece of a run in the run's own font */
export const measureRun: MeasureRun = (run: GlyphRun, text: string) => {
  if (measureCtx === undefined) measureCtx = document.createElement('canvas').getContext('2d')
  if (!measureCtx) return text.length
  measureCtx.font = `${run.italic ? 'italic ' : ''}${run.bold ? 'bold ' : ''}${run.fontSizePx}px "${run.fontFamily}"`
  return measureCtx.measureText(text).width
}

const textOf = (node: RenderNode): RenderTextLayout | undefined =>
  node.type === 'shape' || node.type === 'text' ? (node as ShapeRenderNode).text : undefined

/** One piece of a node's text as a node of its own: the letters, where the node draws them */
function pieceNode(node: RenderNode, piece: TextPiece): RenderNode {
  const text = textOf(node)!
  const lines = text.lines.map((line, i) => ({
    ...line,
    runs: i === piece.line ? [piece.run] : [],
  }))
  return { ...lettersOnly(node), text: { ...text, lines } } as RenderNode
}

/** Where a piece starts on the slide: the left end of its baseline, turned with its shape */
function pieceAt(node: RenderNode, piece: TextPiece): { x: number; y: number } {
  const ins = textOf(node)!.insets
  const x = node.box.x + ins.l + piece.run.x
  const y = node.box.y + ins.t + piece.run.baselineY
  const turn = (node.box.rotationDeg * Math.PI) / 180
  if (!turn) return { x, y }
  const dx = x - node.box.centerX
  const dy = y - node.box.centerY
  return {
    x: node.box.centerX + dx * Math.cos(turn) - dy * Math.sin(turn),
    y: node.box.centerY + dx * Math.sin(turn) + dy * Math.cos(turn),
  }
}

export function MorphStage({
  from,
  to,
  fromKeys,
  toKeys,
  images,
  width,
  onDone,
  durationMs = MORPH_MS,
  progress,
  stageRef,
  option = 'byObject',
}: {
  from: RenderSlide
  to: RenderSlide
  fromKeys: ShapeKey[]
  toKeys: ShapeKey[]
  images: Map<string, HTMLImageElement>
  width: number
  /** Tween finished (guaranteed to fire only once) */
  onDone: () => void
  /** How long the tween runs when the slide's transition sets a duration */
  durationMs?: number
  /** Driven from outside (video export renders one frame per call): 0..1 raw, the stage eases it; no clock runs */
  progress?: number
  stageRef?: (stage: Konva.Stage | null) => void
  /** What Morph matches inside paired text: the shape whole, its words, or its characters */
  option?: 'byObject' | 'byWord' | 'byChar' | null
}) {
  const [clockT, setT] = useState(0)
  const t = progress ?? clockT
  const onDoneRef = useRef(onDone)
  onDoneRef.current = onDone

  useEffect(() => {
    if (progress != null) return
    let raf = 0
    const t0 = performance.now()
    const tick = () => {
      const u = durationMs > 0 ? (performance.now() - t0) / durationMs : 1
      if (u >= 1) {
        setT(1)
        onDoneRef.current()
      } else {
        setT(u)
        raf = requestAnimationFrame(tick)
      }
    }
    raf = requestAnimationFrame(tick)
    return () => cancelAnimationFrame(raf)
  }, [progress, durationMs])

  const plan = useMemo(() => buildPlan(from, to, fromKeys, toKeys), [from, to, fromKeys, toKeys])
  const unit: MorphTextUnit | null =
    option === 'byWord' ? 'word' : option === 'byChar' ? 'char' : null
  const words = useMemo(
    () => (unit ? wordPlan(from, to, plan.fromOf, unit, measureRun) : null),
    [plan, from, to, unit],
  )
  /** The pieces of a cut node of the slide entered: travelling from where they were, or fading in */
  const movedPieces = (n: RenderNode): React.ReactNode => {
    const cut = words?.to.get(n)
    if (!cut) return null
    return cut.pieces.map((piece, i) => {
      const src = cut.from[i]
      if (!src) {
        return (
          <Group key={`new-${n.id}-${i}`} opacity={enteringOpacity(raw)} listening={false}>
            <StaticNode node={pieceNode(n, piece)} images={images} />
          </Group>
        )
      }
      const at = pieceAt(n, piece)
      const start = pieceAt(src.node, src.piece)
      const grow = src.piece.run.fontSizePx / Math.max(1, piece.run.fontSizePx)
      const color = travellingColor(src.piece.run, piece.run, q)
      const travelling = { ...piece, run: { ...piece.run, color } }
      return (
        <Group
          key={`piece-${n.id}-${i}`}
          x={lerp(start.x, at.x, q)}
          y={lerp(start.y, at.y, q)}
          offsetX={at.x}
          offsetY={at.y}
          scaleX={lerp(grow, 1, q)}
          scaleY={lerp(grow, 1, q)}
          rotation={lerp(src.node.box.rotationDeg - n.box.rotationDeg, 0, q)}
          listening={false}
        >
          <StaticNode node={pieceNode(n, travelling)} images={images} />
        </Group>
      )
    })
  }
  /** The pieces of a cut node of the slide left that nothing took: fading out where they are */
  const gonePieces = (f: RenderNode): React.ReactNode =>
    words?.gone.get(f)?.map((piece, i) => (
      <Group key={`gone-${f.id}-${i}`} opacity={leavingOpacity(raw)} listening={false}>
        <StaticNode node={pieceNode(f, piece)} images={images} />
      </Group>
    )) ?? null

  const scale = width / to.widthPx
  const h = to.heightPx * scale
  const bg = fillToKonva(to.background, to.widthPx, to.heightPx, images)
  const raw = Math.min(1, Math.max(0, t))
  const q = easeInOut(raw)

  return (
    <Stage
      width={width}
      height={h}
      listening={false}
      style={{ pointerEvents: 'none' }}
      ref={stageRef}
    >
      <Layer scaleX={scale} scaleY={scale} listening={false}>
        <Rect
          x={0}
          y={0}
          width={to.widthPx}
          height={to.heightPx}
          {...(Object.keys(bg).length ? bg : { fill: '#ffffff' })}
        />
        {/* Elements unique to the previous page: fade out in place */}
        {plan.leaving.map((n) =>
          words?.gone.has(n) ? (
            // its text is cut: the shape fades, each piece fades or travels on its own
            <React.Fragment key={`out-${n.id}`}>
              <Group opacity={1 - q} listening={false}>
                <StaticNode node={withoutText(n)} images={images} />
              </Group>
              {gonePieces(n)}
            </React.Fragment>
          ) : (
            <Group key={`out-${n.id}`} opacity={1 - q} listening={false}>
              <StaticNode node={n} images={images} />
            </Group>
          ),
        )}
        {/* Target page elements: paired → geometry tween; new → fade in; decoration → static */}
        {to.nodes.map((n) => {
          if (n.decoration) return <StaticNode key={n.id} node={n} images={images} />
          const f = plan.fromOf.get(n.sourceId)
          if (!f) {
            return words?.to.has(n) ? (
              <React.Fragment key={n.id}>
                <Group opacity={q} listening={false}>
                  <StaticNode node={withoutText(n)} images={images} />
                </Group>
                {movedPieces(n)}
              </React.Fragment>
            ) : (
              <Group key={n.id} opacity={q} listening={false}>
                <StaticNode node={n} images={images} />
              </Group>
            )
          }
          // Tween around the target box center: position along the line between centers, size by width/height ratios, rotation by angle difference
          const b0 = f.box
          const b1 = n.box
          if (words?.to.has(n)) {
            // the shape moves as it does whole, without its text; each word or character
            // goes from where it was to where it is, and one with no partner fades
            return (
              <React.Fragment key={n.id}>
                <Group
                  x={lerp(b0.centerX, b1.centerX, q)}
                  y={lerp(b0.centerY, b1.centerY, q)}
                  offsetX={b1.centerX}
                  offsetY={b1.centerY}
                  scaleX={lerp(b0.w / Math.max(1, b1.w), 1, q)}
                  scaleY={lerp(b0.h / Math.max(1, b1.h), 1, q)}
                  rotation={lerp(b0.rotationDeg - b1.rotationDeg, 0, q)}
                  listening={false}
                >
                  <StaticNode node={withoutText(n)} images={images} />
                </Group>
                {gonePieces(f)}
                {movedPieces(n)}
              </React.Fragment>
            )
          }
          return (
            <Group
              key={n.id}
              x={lerp(b0.centerX, b1.centerX, q)}
              y={lerp(b0.centerY, b1.centerY, q)}
              offsetX={b1.centerX}
              offsetY={b1.centerY}
              scaleX={lerp(b0.w / Math.max(1, b1.w), 1, q)}
              scaleY={lerp(b0.h / Math.max(1, b1.h), 1, q)}
              rotation={lerp(b0.rotationDeg - b1.rotationDeg, 0, q)}
              listening={false}
            >
              <StaticNode node={n} images={images} />
            </Group>
          )
        })}
      </Layer>
    </Stage>
  )
}
