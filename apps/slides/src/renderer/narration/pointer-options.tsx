/** The pointer choices of a narrated video, each with a small picture of what it draws. */
import React from 'react'
import type { DropdownOption } from '@genoffice/ui'
import type { NarrationPointer } from '../video-export/narration-overlay'
import type { TFunc } from '../i18n/locale'
import { POINTERS } from './prefs'

function PointerGlyph({ kind }: { kind: NarrationPointer }) {
  const lines = (
    <path d="M9 6.5h10M9 9.5h14M9 12.5h8" stroke="currentColor" strokeWidth="1.2" opacity="0.55" />
  )
  return (
    <svg
      className="narr-pointer-glyph"
      viewBox="0 0 32 19"
      width="32"
      height="19"
      aria-hidden="true"
    >
      <rect
        x="0.5"
        y="0.5"
        width="31"
        height="18"
        rx="2.5"
        fill="none"
        stroke="currentColor"
        opacity="0.3"
      />
      {kind === 'spotlight' && (
        <path
          fillRule="evenodd"
          d="M1 1h30v17H1zM6 4.5h20v10H6z"
          fill="currentColor"
          opacity="0.28"
        />
      )}
      {lines}
      {kind === 'box' && (
        <rect
          x="6"
          y="4"
          width="20"
          height="11"
          rx="2"
          fill="var(--accent-soft)"
          stroke="var(--accent)"
          strokeWidth="1.2"
        />
      )}
      {kind === 'box' && lines}
      {kind === 'cursor' && (
        <>
          <circle cx="22" cy="11" r="5" fill="var(--accent)" opacity="0.4" />
          <path
            d="M20 6.5v8l2-1.8 1.3 3 1.2-.5-1.3-3h2.6z"
            fill="currentColor"
            stroke="var(--surface)"
            strokeWidth="0.6"
            strokeLinejoin="round"
          />
        </>
      )}
    </svg>
  )
}

export function pointerOptions(t: TFunc): DropdownOption<NarrationPointer>[] {
  return POINTERS.map(([value, key]) => ({
    value,
    label: t(key),
    render: (
      <span className="narr-pointer-opt">
        {t(key)}
        <PointerGlyph kind={value} />
      </span>
    ),
  }))
}
