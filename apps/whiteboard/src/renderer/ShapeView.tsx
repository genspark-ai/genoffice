import type { Shape } from '../shared/board'

const fontFamily = 'Noto Sans, system-ui, sans-serif'
let measure: CanvasRenderingContext2D | null | undefined

function linesFor(text: string, width: number, size: number): string[] {
  if (measure === undefined) measure = document.createElement('canvas').getContext('2d')
  if (measure) measure.font = `${size}px ${fontFamily}`
  const fits = (line: string) => (measure?.measureText(line).width ?? line.length * size) <= width
  return text.split('\n').flatMap((paragraph) => {
    const lines: string[] = []
    let line = ''
    const words = paragraph.match(/[^\s\u3000-\u9fff]+|[\u3000-\u9fff]|\s+/gu) ?? []
    for (let word of words) {
      if (!fits(line + word) && line) {
        lines.push(line.trimEnd())
        line = ''
        word = word.trimStart()
      }
      if (fits(word)) {
        line += word
        continue
      }
      for (const character of word) {
        if (!fits(line + character) && line) {
          lines.push(line)
          line = ''
        }
        line += character
      }
    }
    lines.push(line)
    return lines
  })
}

export function ShapeView({ shape, editing = false }: { shape: Shape; editing?: boolean }) {
  const { type, x, y, width, height, color, id } = shape
  const stroke = '#334155'
  const box = { x: 0, y: 0, width, height }
  const frame = type === 'frame'
  const textOnly = type === 'text'
  const filled = type === 'note' || type === 'comment'
  const padding = textOnly ? 3 : 12
  const size = textOnly ? 24 : 16
  return (
    <g data-shape={id} transform={`translate(${x} ${y})`}>
      {type === 'image' && <image {...box} href={shape.src} preserveAspectRatio="none" />}
      {'points' in shape && (
        <>
          <polyline
            points={shape.points.map((point) => `${point.x},${point.y}`).join(' ')}
            fill="none"
            stroke={color}
            strokeWidth={3}
            strokeLinecap="round"
            strokeLinejoin="round"
          />
          {type === 'arrow' &&
            (() => {
              const [start, end] = shape.points
              const angle = Math.atan2(end.y - start.y, end.x - start.x)
              const arm = (offset: number) =>
                `${end.x - 13 * Math.cos(angle + offset)},${end.y - 13 * Math.sin(angle + offset)}`
              return (
                <polyline
                  points={`${arm(-0.52)} ${end.x},${end.y} ${arm(0.52)}`}
                  fill="none"
                  stroke={color}
                  strokeWidth={3}
                  strokeLinecap="round"
                  strokeLinejoin="round"
                />
              )
            })()}
        </>
      )}
      {type === 'ellipse' && (
        <ellipse
          cx={width / 2}
          cy={height / 2}
          rx={width / 2}
          ry={height / 2}
          fill={color}
          stroke={stroke}
        />
      )}
      {type === 'diamond' && (
        <polygon
          points={`${width / 2},0 ${width},${height / 2} ${width / 2},${height} 0,${height / 2}`}
          fill={color}
          stroke={stroke}
        />
      )}
      {(filled || type === 'rectangle' || frame || textOnly) && (
        <rect
          {...box}
          rx={filled ? 4 : type === 'rectangle' ? 3 : 0}
          fill={textOnly || frame ? 'transparent' : color}
          stroke={frame || type === 'rectangle' ? stroke : 'none'}
          strokeDasharray={frame ? '6 4' : undefined}
          pointerEvents={frame ? 'stroke' : undefined}
        />
      )}
      {'text' in shape && !editing && shape.text && (
        <svg
          x={padding}
          y={frame ? -26 : padding}
          width={Math.max(1, width - padding * 2)}
          height={frame ? 24 : Math.max(1, height - padding * 2)}
          pointerEvents="none"
        >
          <text x={0} y={size} fontFamily={fontFamily} fontSize={size} fill="#253247">
            {linesFor(shape.text, width - padding * 2, size).map((line, index) => (
              <tspan key={index} x={0} dy={index ? size * 1.35 : 0}>
                {line || '\u00a0'}
              </tspan>
            ))}
          </text>
        </svg>
      )}
    </g>
  )
}
