const paths = {
  back: 'M19 12H5m7-7-7 7 7 7',
  board: 'M4 4h16v13H4zM8 21l2-4m6 4-2-4M8 8h4v4H8zm7 5 2-5',
  select: 'm5 3 15 9-8 1-3 7z',
  hand: 'M7 13V8a1.5 1.5 0 0 1 3 0v4-7a1.5 1.5 0 0 1 3 0v7-6a1.5 1.5 0 0 1 3 0v6-4a1.5 1.5 0 0 1 3 0v7a6 6 0 0 1-6 6h-1c-2 0-4-1-5-3l-3-4a1.6 1.6 0 0 1 2.5-2z',
  note: 'M5 4h14a1 1 0 0 1 1 1v9l-6 6H5a1 1 0 0 1-1-1V5a1 1 0 0 1 1-1zm9 16v-6h6',
  text: 'M4 7V4h16v3M12 4v16m-4 0h8',
  rectangle: 'M5 4h14a1 1 0 0 1 1 1v14a1 1 0 0 1-1 1H5a1 1 0 0 1-1-1V5a1 1 0 0 1 1-1z',
  ellipse: 'M21 12a9 9 0 1 1-18 0 9 9 0 0 1 18 0z',
  arrow: 'M6 18 18 6m-8 0h8v8',
  pen: 'm4 16-1 5 5-1L21 7l-4-4zm10-10 4 4',
  eraser: 'm13 4 7 7-8 9H8l-5-5zm-6 7 8 8m-3 1h9',
  frame: 'M8 4H4v4m12-4h4v4M4 16v4h4m12-4v4h-4',
  comment: 'M4 5h16v12H9l-5 4z',
  templates: 'M4 4h16v16H4zM4 9h16m-10 0v11',
  shapes: 'M6 4 2 11h8zM19 11a4 4 0 1 0 0-8 4 4 0 0 0 0 8zm-7 3h8v7h-8z',
  diamond: 'm12 3 9 9-9 9-9-9z',
  image: 'M5 5h14v14H5zm0 11 4-4 4 4 3-3 3 3M15 9h.1',
  add: 'M21 12a9 9 0 1 1-18 0 9 9 0 0 1 18 0zm-9-4v8m-4-4h8',
  undo: 'M9 5 4 10l5 5m-5-5h10a5 5 0 0 1 0 10',
  redo: 'm15 5 5 5-5 5m5-5H10a5 5 0 0 0 0 10',
  snap: 'M5 4v8a7 7 0 0 0 14 0V4h-4v8a3 3 0 0 1-6 0V4zm0 4h4m6 0h4',
  save: 'M4 4h13l3 3v13H4zm4 0v6h8V4M8 20v-6h8v6',
  download: 'M12 3v12m-5-5 5 5 5-5M5 17v4h14v-4',
  command: 'M9 8V6A2 2 0 1 0 7 8h10a2 2 0 1 0-2-2v12a2 2 0 1 0 2-2H7a2 2 0 1 0 2 2z',
  settings: 'M4 7h16M4 17h16M8 4v6m8 4v6',
  more: 'M5 12h.01m7 0h.01m7 0h.01',
  timer: 'M12 8v5l3 2m-6-12h6m-3 18a8 8 0 1 0 0-16 8 8 0 0 0 0 16z',
  search: 'M16 10a6 6 0 1 1-12 0 6 6 0 0 1 12 0zm-2 4 6 6',
  map: 'm3 6 6-3 6 3 6-3v15l-6 3-6-3-6 3zm6-3v15m6-12v15',
  list: 'M8 6h12M8 12h12M8 18h12M4 6h.01M4 12h.01M4 18h.01',
  present: 'M3 4h18v12H3zm9 12v5m-4 0h8',
  minus: 'M5 12h14',
  plus: 'M12 5v14M5 12h14',
  help: 'M21 12a9 9 0 1 1-18 0 9 9 0 0 1 18 0zM9 9a3 3 0 1 1 4 3c-1 .5-1 1-1 2m0 3h.01',
  copy: 'M9 9h11v11H9zM5 15H4V4h11v1',
  trash: 'M4 6h16M9 6V3h6v3M6 6l1 15h10l1-15M10 10v7m4-7v7',
  close: 'm6 6 12 12M6 18 18 6',
} as const

export type IconName = keyof typeof paths

export function Icon({ name }: { name: IconName }) {
  return (
    <svg
      viewBox="0 0 24 24"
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
