import type { ReactNode } from 'react'
import type { ChartType } from './chart-types'

/**
 * Word for Mac's Insert ▸ Chart gallery tiles: a small picture of each chart
 * type, light-blue and mid-blue shapes over a thin grey axis. Chrome, not
 * document data: the colours are the --wd-ico-* tokens (word-icons.tsx
 * classes), so both themes draw them.
 */
const AXIS = <path className="chart-thumb-axis" d="M8 38.5h32M8.5 10v28.5" />

const THUMBS: Record<ChartType, ReactNode> = {
  bar: (
    <>
      {AXIS}
      <rect className="wd-f-blue-soft wd-s-blue" x="12.5" y="22.5" width="4" height="16" />
      <rect className="wd-f-blue wd-s-blue" x="16.5" y="14.5" width="4" height="24" />
      <rect className="wd-f-blue-soft wd-s-blue" x="25.5" y="18.5" width="4" height="20" />
      <rect className="wd-f-blue wd-s-blue" x="29.5" y="24.5" width="4" height="14" />
    </>
  ),
  barH: (
    <>
      {AXIS}
      <rect className="wd-f-blue-soft wd-s-blue" x="8.5" y="12.5" width="18" height="4" />
      <rect className="wd-f-blue wd-s-blue" x="8.5" y="16.5" width="26" height="4" />
      <rect className="wd-f-blue-soft wd-s-blue" x="8.5" y="25.5" width="22" height="4" />
      <rect className="wd-f-blue wd-s-blue" x="8.5" y="29.5" width="14" height="4" />
    </>
  ),
  line: (
    <>
      {AXIS}
      <path className="chart-thumb-soft" d="m10 30 8-8 8 4 12-12" />
      <path className="wd-s-blue chart-thumb-line" d="m10 22 8 10 8-6 12 4" />
    </>
  ),
  area: (
    <>
      {AXIS}
      <path className="wd-f-blue-soft wd-s-blue" d="M9 38.5V22l9-8 9 6 11-8v26.5z" />
      <path className="wd-f-blue wd-s-blue" d="M9 38.5V30l9-4 9 4 11-6v14.5z" />
    </>
  ),
  pie: (
    <>
      <circle className="wd-f-blue-soft wd-s-blue" cx="24" cy="24" r="14" />
      <path className="wd-f-blue wd-s-blue" d="M24 24V10a14 14 0 0 1 13.3 18.3z" />
      <path className="wd-f-paper wd-s-blue" d="m24 24 13.3 4.3A14 14 0 0 1 24 38z" />
    </>
  ),
  treemap: (
    <>
      <rect className="wd-f-blue wd-s-blue" x="8.5" y="10.5" width="16" height="28" />
      <rect className="wd-f-blue-soft wd-s-blue" x="24.5" y="10.5" width="15" height="15" />
      <rect className="wd-f-paper wd-s-blue" x="24.5" y="25.5" width="8" height="13" />
      <rect className="wd-f-blue-soft wd-s-blue" x="32.5" y="25.5" width="7" height="13" />
    </>
  ),
  sunburst: (
    <>
      <circle className="wd-f-blue-soft wd-s-blue" cx="24" cy="24" r="14" />
      <path className="wd-f-blue wd-s-blue" d="M24 10a14 14 0 0 1 14 14h-6a8 8 0 0 0-8-8z" />
      <circle className="wd-f-paper wd-s-blue" cx="24" cy="24" r="8" />
      <path className="wd-f-blue wd-s-blue" d="M24 24v-8a8 8 0 0 1 7.6 10.5z" />
      <circle className="wd-f-paper" cx="24" cy="24" r="3" style={{ stroke: 'none' }} />
    </>
  ),
  histogram: (
    <>
      {AXIS}
      <g className="wd-f-blue wd-s-blue">
        <rect x="10.5" y="28.5" width="5" height="10" />
        <rect x="15.5" y="18.5" width="5" height="20" />
        <rect x="20.5" y="12.5" width="5" height="26" />
        <rect x="25.5" y="20.5" width="5" height="18" />
        <rect x="30.5" y="30.5" width="5" height="8" />
      </g>
    </>
  ),
  pareto: (
    <>
      {AXIS}
      <g className="wd-f-blue wd-s-blue">
        <rect x="10.5" y="14.5" width="5" height="24" />
        <rect x="16.5" y="22.5" width="5" height="16" />
        <rect x="22.5" y="28.5" width="5" height="10" />
        <rect x="28.5" y="32.5" width="5" height="6" />
      </g>
      <path className="chart-thumb-line chart-thumb-accent" d="M13 20c6-6 12-8 24-9" />
    </>
  ),
  boxWhisker: (
    <>
      {AXIS}
      <path
        className="wd-s-blue"
        d="M16 12v6M16 30v5M13.5 12h5M13.5 35h5M31 16v6M31 30v4M28.5 16h5M28.5 34h5"
      />
      <rect className="wd-f-blue-soft wd-s-blue" x="12.5" y="18.5" width="7" height="12" />
      <rect className="wd-f-blue wd-s-blue" x="27.5" y="22.5" width="7" height="8" />
      <path className="wd-s-blue" d="M12.5 24.5h7" />
    </>
  ),
  scatter: (
    <>
      {AXIS}
      <g className="wd-f-blue-mark" style={{ stroke: 'none' }}>
        <rect x="13" y="29" width="3" height="3" />
        <rect x="18" y="23" width="3" height="3" />
        <rect x="23" y="26" width="3" height="3" />
        <rect x="27" y="17" width="3" height="3" />
        <rect x="33" y="13" width="3" height="3" />
        <rect x="31" y="22" width="3" height="3" />
      </g>
    </>
  ),
  waterfall: (
    <>
      {AXIS}
      <rect className="wd-f-blue wd-s-blue" x="10.5" y="20.5" width="5" height="18" />
      <rect className="wd-f-blue-soft wd-s-blue" x="16.5" y="12.5" width="5" height="8" />
      <rect className="wd-f-paper wd-s-blue" x="22.5" y="12.5" width="5" height="12" />
      <rect className="wd-f-blue-soft wd-s-blue" x="28.5" y="16.5" width="5" height="8" />
      <rect className="wd-f-blue wd-s-blue" x="34.5" y="16.5" width="4" height="22" />
    </>
  ),
  funnel: (
    <>
      <g className="wd-f-blue wd-s-blue">
        <rect x="8.5" y="10.5" width="31" height="5" />
        <rect x="12.5" y="17.5" width="23" height="5" />
        <rect x="16.5" y="24.5" width="15" height="5" />
        <rect x="20.5" y="31.5" width="7" height="5" />
      </g>
    </>
  ),
  stock: (
    <>
      {AXIS}
      <path
        className="wd-s-blue"
        d="M14 16v16M11.5 22H14M14 27h2.5M22 12v14M19.5 15H22M22 22h2.5M30 18v16M27.5 30H30M30 21h2.5M37 14v12M34.5 24H37M37 17h2.5"
      />
    </>
  ),
  surface: (
    <>
      <path
        className="wd-f-blue-soft wd-s-blue"
        d="M6 30c6-8 12-10 18-6s12 2 18-6v12c-6 8-12 10-18 6S12 34 6 42z"
      />
      <path className="wd-f-blue wd-s-blue" d="M6 30c6-8 12-10 18-6v12c-6-4-12-2-18 6z" />
      <path className="wd-s-blue" d="M15 25v12M33 23v12" />
    </>
  ),
  radar: (
    <>
      <path
        className="chart-thumb-axis"
        d="M24 9 37 17.5v15L24 41 11 32.5v-15zM24 9v32M11 17.5l26 15M37 17.5l-26 15"
      />
      <path className="wd-f-blue-soft wd-s-blue" d="m24 14 9 6v10l-9 7-7-5V19z" />
    </>
  ),
}

export function ChartThumb({ type }: { type: ChartType }) {
  return (
    <svg
      className="wd-icon chart-thumb"
      viewBox="0 0 48 48"
      width="48"
      height="48"
      fill="none"
      stroke="none"
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden
    >
      {THUMBS[type]}
    </svg>
  )
}
