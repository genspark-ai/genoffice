const paths = {
  draw: 'M4 20h4L20 8l-4-4L4 16zM14 6l4 4M4 4h6M4 4v6',
  sync: 'M4 9a8 8 0 0 1 13-3l3 3m0-6v6h-6M20 15a8 8 0 0 1-13 3l-3-3m0 6v-6h6',
  upload: 'M12 21V9m-5 5 5-5 5 5M5 4h14',
  download: 'M12 3v12m-5-5 5 5 5-5M5 17v4h14v-4',
  save: 'M4 4h13l3 3v13H4zm4 0v6h8V4M8 20v-6h8v6',
  close: 'm6 6 12 12M6 18 18 6',
  more: 'M5 12h.01m7 0h.01m7 0h.01',
  warning: 'M12 3 2 20h20zM12 9v5m0 3h.01',
  check: 'm5 12 5 5L20 6',
  chevron: 'm6 9 6 6 6-6',
  pen: 'm4 16-1 5 5-1L21 7l-4-4zm10-10 4 4',
  shapes: 'M6 4 2 11h8zM19 11a4 4 0 1 0 0-8 4 4 0 0 0 0 8zm-7 3h8v7h-8z',
  image: 'M5 5h14v14H5zm0 11 4-4 4 4 3-3 3 3M15 9h.1',
  undo: 'M9 5 4 10l5 5m-5-5h10a5 5 0 0 1 0 10',
  redo: 'm15 5 5 5-5 5m5-5H10a5 5 0 0 0 0 10',
  code: 'm9 18-6-6 6-6m6 12 6-6-6-6',
  rectangle: 'M4 6h16v12H4z',
  ellipse: 'M20 12a8 6 0 1 1-16 0 8 6 0 1 1 16 0z',
  text: 'M4 7V4h16v3M12 4v16m-3 0h6',
  hand: 'M8 12V6a1.5 1.5 0 0 1 3 0v5-7a1.5 1.5 0 0 1 3 0v7-5a1.5 1.5 0 0 1 3 0v5-3a1.5 1.5 0 0 1 3 0v7a6 6 0 0 1-6 6h-1a6 6 0 0 1-5-3l-4-5a1.5 1.5 0 0 1 2-2l2 2',
  cursor: 'm4 3 15 10-7 1-4 6z',
  sidebar: 'M3 5h18v14H3zM9 5v14',
  inspector: 'M3 5h18v14H3zM15 5v14',
  fit: 'M9 4H4v5m11-5h5v5M4 15v5h5m11-5v5h-5',
  align: 'M5 4v16m3-13h9v4H8zm0 7h13v4H8z',
} as const

export type IconName = keyof typeof paths

export function Icon({ name, size = 18 }: { name: IconName; size?: number }) {
  return (
    <svg
      viewBox="0 0 24 24"
      width={size}
      height={size}
      aria-hidden="true"
      fill="none"
      stroke="currentColor"
      strokeWidth={1.7}
      strokeLinecap="round"
      strokeLinejoin="round"
    >
      <path d={paths[name]} />
    </svg>
  )
}
