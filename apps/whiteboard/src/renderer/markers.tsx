import type { ReactNode } from 'react'
import { markerSign } from '../shared/mind-markers'

// a marker is part of the document: its colours are its own in both themes
const TINT: Record<string, string> = {
  red: '#e5484d',
  orange: '#f76808',
  yellow: '#e5b300',
  green: '#30a46c',
  blue: '#3b9eff',
  'dark-blue': '#3451b2',
  purple: '#8e4ec6',
  gray: '#8b8d98',
}
const RANK = [
  '#e5484d',
  '#f76808',
  '#e5b300',
  '#30a46c',
  '#3b9eff',
  '#3451b2',
  '#8e4ec6',
  '#8b8d98',
  '#60646c',
]
const TASK: Record<string, number> = {
  start: 0,
  oct: 1,
  quarter: 2,
  '3oct': 3,
  half: 4,
  '5oct': 5,
  '3quar': 6,
  '7oct': 7,
  done: 8,
}
const WAY: Record<string, number> = {
  up: 0,
  'up-right': 45,
  right: 90,
  'down-right': 135,
  down: 180,
  'down-left': 225,
  left: 270,
  'up-left': 315,
}
const SIGN: Record<string, [string, string]> = {
  plus: ['#30a46c', 'M4.5 9h9M9 4.5v9'],
  minus: ['#e5484d', 'M4.5 9h9'],
  question: ['#3b9eff', 'M6.6 7a2.4 2.4 0 1 1 3.6 2.1c-.8.5-1.2.9-1.2 1.7M9 13.2v.1'],
  exclam: ['#f76808', 'M9 4.6v5.6M9 13.1v.1'],
  info: ['#3b9eff', 'M9 8.2v5M9 5v.1'],
  wrong: ['#e5484d', 'M6 6l6 6M12 6l-6 6'],
  right: ['#30a46c', 'M5.2 9.4l2.6 2.6 5-5.6'],
}
const FACE: Record<string, string> = {
  smile: 'M5.8 10.6c1.7 2 4.7 2 6.4 0',
  laugh: 'M5.4 10h7.2c-.4 2.2-1.9 3.3-3.6 3.3S5.8 12.2 5.4 10z',
  angry: 'M5.8 12.6c1.7-1.8 4.7-1.8 6.4 0M5 6l2.6 1M13 6l-2.6 1',
  cry: 'M5.8 12.6c1.7-1.8 4.7-1.8 6.4 0M6.6 9.4v2',
  surprise: 'M7.6 11.800a1.4 1.4 0 1 0 2.8 0a1.4 1.4 0 1 0 -2.8 0',
  boring: 'M6 12h6',
  embarrass: 'M6 12c1-.8 2-.8 3 0s2 .8 3 0',
}
const LINE = { fill: 'none', strokeLinecap: 'round', strokeLinejoin: 'round' } as const

function drawn(name: string): ReactNode {
  const [group, ...rest] = name.split('-')
  const kind = rest.join('-')
  if (group === 'priority' && /^[1-9]$/.test(kind))
    return (
      <>
        <circle cx={9} cy={9} r={8} fill={RANK[Number(kind) - 1]} />
        <text
          x={9}
          y={13}
          textAnchor="middle"
          fontSize={11.5}
          fontWeight={700}
          fontFamily="system-ui, sans-serif"
          fill="#ffffff"
        >
          {kind}
        </text>
      </>
    )
  if (group === 'task' && kind in TASK) {
    const share = TASK[kind] / 8
    const turn = share * 2 * Math.PI
    const to = { x: 9 + 5.5 * Math.sin(turn), y: 9 - 5.5 * Math.cos(turn) }
    return (
      <>
        <circle
          cx={9}
          cy={9}
          r={7.2}
          fill={share === 1 ? '#30a46c' : '#ffffff'}
          stroke="#30a46c"
          strokeWidth={1.5}
        />
        {share > 0 && share < 1 && (
          <path
            d={`M9 9V3.5A5.5 5.5 0 ${share > 0.5 ? 1 : 0} 1 ${to.x.toFixed(2)} ${to.y.toFixed(2)}Z`}
            fill="#30a46c"
          />
        )}
        {share === 1 && (
          <path d="M5.4 9.3l2.4 2.4 4.8-5.2" stroke="#ffffff" strokeWidth={1.8} {...LINE} />
        )}
      </>
    )
  }
  const tint = TINT[kind]
  if (group === 'flag' && tint)
    return (
      <>
        <path d="M5 2.5v13" stroke="#60646c" strokeWidth={1.6} {...LINE} />
        <path d="M5.8 3.2c3-1.4 5 1.4 8.2 0v7c-3.2 1.4-5.2-1.4-8.2 0z" fill={tint} />
      </>
    )
  if (group === 'star' && tint)
    return <path d="M9 1.8l2.2 4.5 5 .7-3.6 3.5.9 5-4.5-2.4-4.5 2.4.9-5L1.8 7l5-.7z" fill={tint} />
  if (group === 'people' && tint)
    return (
      <>
        <circle cx={9} cy={5.8} r={3.3} fill={tint} />
        <path d="M2.8 16c0-3.6 2.8-5.6 6.2-5.600s6.2 2 6.2 5.600z" fill={tint} />
      </>
    )
  if (group === 'smiley' && kind in FACE)
    return (
      <>
        <circle cx={9} cy={9} r={8} fill="#ffc53d" />
        <circle cx={6.3} cy={7.4} r={1} fill="#5c3d00" />
        <circle cx={11.7} cy={7.4} r={1} fill="#5c3d00" />
        <path
          d={FACE[kind]}
          stroke="#5c3d00"
          strokeWidth={1.3}
          {...LINE}
          fill={kind === 'laugh' ? '#5c3d00' : 'none'}
        />
        {kind === 'cry' && <path d="M6.3 9.400v2.2" stroke="#3b9eff" strokeWidth={1.6} {...LINE} />}
      </>
    )
  if (group === 'arrow' && kind in WAY)
    return (
      <>
        <circle cx={9} cy={9} r={8} fill="#3b9eff" />
        <path
          d="M9 13.200V5M5.6 8.200L9 4.800l3.4 3.4"
          stroke="#ffffff"
          strokeWidth={1.8}
          {...LINE}
          transform={`rotate(${WAY[kind]} 9 9)`}
        />
      </>
    )
  if (name === 'arrow-refresh')
    return (
      <>
        <circle cx={9} cy={9} r={8} fill="#3b9eff" />
        <path
          d="M13 9a4 4 0 0 1-7 2.600M5 9a4 4 0 0 1 7-2.600M12.2 4v2.600H9.600M5.8 14v-2.600h2.6"
          stroke="#ffffff"
          strokeWidth={1.5}
          {...LINE}
        />
      </>
    )
  if (name === 'symbol-attention')
    return (
      <>
        <path d="M9 1.8l7.6 13.400H1.400z" fill="#e5b300" strokeLinejoin="round" />
        <path d="M9 6.800v4M9 13v.1" stroke="#ffffff" strokeWidth={1.7} {...LINE} />
      </>
    )
  if (group === 'symbol' && kind in SIGN)
    return (
      <>
        <circle cx={9} cy={9} r={8} fill={SIGN[kind][0]} />
        <path d={SIGN[kind][1]} stroke="#ffffff" strokeWidth={1.8} {...LINE} />
      </>
    )
  const sign = markerSign(name)
  return sign ? (
    <text x={9} y={14} textAnchor="middle" fontSize={14}>
      {sign}
    </text>
  ) : (
    <>
      <circle cx={9} cy={9} r={7.2} fill="#ffffff" stroke="#8b8d98" strokeWidth={1.5} />
      <circle cx={9} cy={9} r={2.2} fill="#8b8d98" />
    </>
  )
}

/** A marker as it is drawn on a topic, in a square of `MARK` from the point given. */
export function MarkerGlyph({ name, x = 0, y = 0 }: { name: string; x?: number; y?: number }) {
  return (
    <g data-marker={name} transform={`translate(${x} ${y})`}>
      {drawn(name)}
    </g>
  )
}
