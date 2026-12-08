/**
 * Show tween for the Morph transition — a Konva approximation of PowerPoint "Morph".
 *
 * What pairs with what is in morph-plan.ts. Paired elements tween position/size/rotation (around
 * the target box center), a text's colour and size with them, and a pair flipped on one side is
 * turned over like a card; elements unique to the previous page are gone in the first quarter, new
 * elements of the target page come in over the second half. A group is one element.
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
  TextLine,
} from '@genoffice/pptx-render'
import type { ShapeKey } from '../../shared/ipc'
import { fillToKonva } from '../konva-adapter'
import { StaticNode } from '../NodeBody'
import { lettersOnly, withoutText } from '../anim-draw'
import {
  TURN_CAMERA,
  arrivingOpacity,
  collapseScale,
  flipTurn,
  morphEase,
  morphPlan,
  turnAngle,
  turnBetween,
  turnStrips,
  turnedCorners,
  type CardTurn,
} from '../morph-plan'
import {
  enteringOpacity,
  leavingOpacity,
  rewrapPlan,
  stretchPose,
  textGrow,
  textMiddle,
  textPose,
  travellingColor,
  travellingText,
  wordPlan,
  type MeasureRun,
  type MorphTextUnit,
  type RewrapPiece,
  type TextPiece,
} from '../morph-text'

/** Tween duration (ms); PowerPoint Morph defaults to longer, we use a snappier 500ms. */
const MORPH_MS = 500

function lerp(a: number, b: number, t: number): number {
  return a + (b - a) * t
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

const turnedBack = new WeakMap<RenderNode, RenderNode>()
/** The node with no turn of its own: the tween turns it, after sizing it along its own sides */
function upright(node: RenderNode): RenderNode {
  if (!node.box.rotationDeg) return node
  let hit = turnedBack.get(node)
  if (!hit) turnedBack.set(node, (hit = { ...node, box: { ...node.box, rotationDeg: 0 } }))
  return hit
}

const laidFlat = new WeakMap<RenderNode, RenderNode>()
/** The node neither turned nor flipped: its text as it lies before its box turns it */
function unflipped(node: RenderNode): RenderNode {
  const plain = upright(node)
  if (!plain.box.flipH && !plain.box.flipV) return plain
  let hit = laidFlat.get(plain)
  if (!hit) {
    laidFlat.set(plain, (hit = { ...plain, box: { ...plain.box, flipH: false, flipV: false } }))
  }
  return hit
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

const emptied = new WeakMap<RenderTextLayout, TextLine[]>()
/** The letters of `node` with one stretch of one line of its text, `q` of the way to its own colours */
function stretchNode(node: RenderNode, piece: RewrapPiece, q: number): RenderNode {
  const text = textOf(node)!
  let blank = emptied.get(text)
  if (!blank) emptied.set(text, (blank = text.lines.map((line) => ({ ...line, runs: [] }))))
  const lines = blank.slice()
  const runs = piece.runs.map((r, i) => ({ ...r, color: travellingColor(piece.olds[i]!, r, q) }))
  lines[piece.line] = { ...blank[piece.line]!, runs }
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

/** Wider than any slide: a strip at the card's edge takes all that hangs over it */
const FAR = 1e6
/** How far a strip runs under the next one, in screen px, so no seam shows between them */
const LAP = 1.5

interface Pose {
  x: number
  y: number
  scaleX: number
  scaleY: number
  rotation: number
}

/** A node drawn about the middle of its own box at `pose`; turned over as `turn` says when it is given */
function Posed({
  node,
  images,
  pose,
  opacity = 1,
  turn,
  px = 1,
}: {
  node: RenderNode
  images: Map<string, HTMLImageElement>
  pose: Pose
  opacity?: number
  turn?: CardTurn | null
  /** screen px to one px of the slide */
  px?: number
}) {
  const box = node.box
  const place = { offsetX: box.centerX, offsetY: box.centerY, listening: false }
  if (!turn) {
    return (
      <Group {...pose} {...place} opacity={opacity}>
        <StaticNode node={node} images={images} />
      </Group>
    )
  }
  const flat = Math.cos(turn.angle)
  if (Math.abs(flat) < 1e-3) return null
  const across = turn.axis === 'x'
  const size = across ? box.w * pose.scaleX : box.h * pose.scaleY
  // how far any of the card is from where the camera looks: a strip seen larger moves that much more
  const reach =
    Math.hypot(pose.x - turn.eye.x, pose.y - turn.eye.y) +
    Math.hypot(box.w * pose.scaleX, box.h * pose.scaleY) / 2
  const strips = turnStrips(size, turn, reach)
  const span = across ? box.w : box.h
  const apart = Math.abs(strips[1]!.near - strips[0]!.near) * reach
  const lap =
    (LAP / px + apart) / Math.max(1e-3, Math.abs(flat * (across ? pose.scaleX : pose.scaleY)))
  // each strip runs under the nearer one painted after it
  const rising = strips[0]!.lo < strips.at(-1)!.lo
  return (
    <Group opacity={opacity} listening={false}>
      {strips.map((strip, i) => {
        const lo = strip.lo <= -0.5 ? -FAR : strip.lo * span - (rising ? 0 : lap)
        const hi = strip.hi >= 0.5 ? FAR : strip.hi * span + (rising ? lap : 0)
        return (
          <Group
            key={i}
            x={turn.eye.x}
            y={turn.eye.y}
            offsetX={turn.eye.x}
            offsetY={turn.eye.y}
            scaleX={strip.near}
            scaleY={strip.near}
            listening={false}
          >
            <Group
              {...pose}
              {...place}
              scaleX={pose.scaleX * (across ? flat : 1)}
              scaleY={pose.scaleY * (across ? 1 : flat)}
              clipX={across ? box.centerX + lo : -FAR}
              clipY={across ? -FAR : box.centerY + lo}
              clipWidth={across ? hi - lo : 2 * FAR}
              clipHeight={across ? 2 * FAR : hi - lo}
            >
              <StaticNode node={node} images={images} />
            </Group>
          </Group>
        )
      })}
    </Group>
  )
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

  const unit: MorphTextUnit | null =
    option === 'byWord' ? 'word' : option === 'byChar' ? 'char' : null
  const plan = useMemo(
    () => morphPlan(from, to, fromKeys, toKeys, !unit),
    [from, to, fromKeys, toKeys, unit],
  )
  const words = useMemo(
    () => (unit ? wordPlan(from.nodes, to.nodes, plan.fromOf, unit, measureRun) : null),
    [plan, from, to, unit],
  )
  const rewrap = useMemo(
    () => (words ? null : rewrapPlan(to.nodes, plan.fromOf, measureRun)),
    [plan, to, words],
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
          rotation={lerp(-turnBetween(src.node.box.rotationDeg, n.box.rotationDeg), 0, q)}
          listening={false}
        >
          <StaticNode node={pieceNode(n, travelling)} images={images} />
        </Group>
      )
    })
  }
  /**
   * The text of a pair moved whole: its colour and size go from the old to the new with the
   * move, about the middle of its lines. It lies flat while its shape is turned over, and
   * shows only inside the shape's frame then; it shrinks and grows with a shape folded
   * through a point.
   */
  const letters = (
    f: RenderNode,
    n: RenderNode,
    oldText: RenderTextLayout,
    newText: RenderTextLayout,
    center: { x: number; y: number },
    turn: CardTurn | null,
    fold = 1,
  ): React.ReactNode => {
    const [b0, b1] = [f.box, n.box]
    const stretches = rewrap?.get(n)
    const home = textMiddle(n)
    const at = textPose(f, n, q)
    const size = lerp(textGrow(oldText, newText), 1, q)
    const node = stretches
      ? null
      : { ...lettersOnly(unflipped(n)), text: travellingText(oldText, newText, q) }
    const rotation = b1.rotationDeg - turnBetween(b0.rotationDeg, b1.rotationDeg) * (1 - q)
    const frame =
      turn && turnedCorners(center, lerp(b0.w, b1.w, q), lerp(b0.h, b1.h, q), rotation, turn)
    return (
      <Group
        listening={false}
        clipFunc={
          frame
            ? (ctx: Konva.Context) => {
                frame.forEach((p, i) => (i ? ctx.lineTo(p.x, p.y) : ctx.moveTo(p.x, p.y)))
                ctx.closePath()
              }
            : undefined
        }
      >
        <Group {...center} rotation={rotation} scaleX={fold} scaleY={fold} listening={false}>
          {stretches?.map((piece, i) => {
            const [at, home] = [stretchPose(piece, f, n, q), stretchPose(piece, f, n, 1)]
            return (
              <Group
                key={i}
                x={at.x}
                y={at.y}
                offsetX={b1.centerX + home.x}
                offsetY={b1.centerY + home.y}
                scaleX={at.scale}
                scaleY={at.scale}
                listening={false}
              >
                <StaticNode node={stretchNode(upright(n), piece, q)} images={images} />
              </Group>
            )
          })}
          {node && (
            <Group
              x={at.x}
              y={at.y}
              offsetX={b1.centerX + home.x}
              offsetY={b1.centerY + home.y}
              scaleX={size}
              scaleY={size}
              rotation={at.turn}
              listening={false}
            >
              <StaticNode node={node as RenderNode} images={images} />
            </Group>
          )}
        </Group>
      </Group>
    )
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
  const q = morphEase(raw)
  const going = leavingOpacity(raw)
  const coming = arrivingOpacity(raw)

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
        {/* Elements unique to the previous page: gone early, in place */}
        {plan.leaving.map((n) =>
          words?.gone.has(n) ? (
            // its text is cut: the shape fades, each piece fades or travels on its own
            <React.Fragment key={`out-${n.id}`}>
              <Group opacity={going} listening={false}>
                <StaticNode node={withoutText(n)} images={images} />
              </Group>
              {gonePieces(n)}
            </React.Fragment>
          ) : (
            <Group key={`out-${n.id}`} opacity={going} listening={false}>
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
                <Group opacity={coming} listening={false}>
                  <StaticNode node={withoutText(n)} images={images} />
                </Group>
                {movedPieces(n)}
              </React.Fragment>
            ) : (
              <Group key={n.id} opacity={coming} listening={false}>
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
                  rotation={b1.rotationDeg - turnBetween(b0.rotationDeg, b1.rotationDeg) * (1 - q)}
                  listening={false}
                >
                  <StaticNode node={withoutText(upright(n))} images={images} />
                </Group>
                {gonePieces(f)}
                {movedPieces(n)}
              </React.Fragment>
            )
          }
          const flip = n.type === 'group' ? null : flipTurn(b0, b1)
          const turn = turnBetween(b0.rotationDeg, b1.rotationDeg)
          // flipped both ways: through a point at its middle
          const fold = (entered: boolean): number =>
            flip === 'both' ? collapseScale(q, entered) || 1e-4 : 1
          const blend = plan.blend.get(n.sourceId)
          const [oldText, newText] = [textOf(f), textOf(n)]
          const apart = !!oldText && !!newText?.lines.some((line) => line.runs.length)
          const center = { x: lerp(b0.centerX, b1.centerX, q), y: lerp(b0.centerY, b1.centerY, q) }
          const card = (entered: boolean): CardTurn | null =>
            (flip === 'x' || flip === 'y') && q < 1
              ? {
                  axis: flip,
                  angle: turnAngle(q, entered),
                  eye: { x: to.widthPx / 2, y: to.heightPx / 2 },
                  camera: TURN_CAMERA * to.widthPx,
                }
              : null
          const body = (node: RenderNode): RenderNode =>
            apart ? withoutText(upright(node)) : upright(node)
          const moved = (
            <Posed
              key={n.id}
              node={body(n)}
              images={images}
              pose={{
                ...center,
                scaleX: lerp(b0.w / Math.max(1, b1.w), 1, q) * fold(true),
                scaleY: lerp(b0.h / Math.max(1, b1.h), 1, q) * fold(true),
                rotation: b1.rotationDeg - turn * (1 - q),
              }}
              opacity={blend ? q : 1}
              turn={card(true)}
              px={scale}
            />
          )
          // painted otherwise than its partner: the old picture is stretched to the frame
          // on its way, under the new one coming in
          const old = blend && q < 1 && (
            <Posed
              node={body(f)}
              images={images}
              pose={{
                ...center,
                scaleX: lerp(1, b1.w / Math.max(1, b0.w), q) * fold(false),
                scaleY: lerp(1, b1.h / Math.max(1, b0.h), q) * fold(false),
                rotation: b0.rotationDeg + turn * q,
              }}
              opacity={blend === 'fade' ? 1 - q : 1}
              turn={card(false)}
              px={scale}
            />
          )
          if (!old && !apart) return moved
          return (
            <React.Fragment key={n.id}>
              {old}
              {moved}
              {apart && letters(f, n, oldText!, newText!, center, card(true), Math.abs(fold(true)))}
            </React.Fragment>
          )
        })}
      </Layer>
    </Stage>
  )
}
