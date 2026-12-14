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
  // fit the board to the window: arrows out to the four corners, so it does
  // not read as the frame tool's brackets
  fit: 'M14 10l6-6m-5 0h5v5M10 14l-6 6m0-5v5h5M14 14l6 6m0-5v5h-5M10 10 4 4m0 5V4h5',
  comment: 'M4 5h16v12H9l-5 4z',
  // the comments list: two bubbles, where the comment tool is one
  comments: 'M3 4h13v10H7l-4 3zm15 4h3v13l-4-3H9v-2',
  templates: 'M4 4h16v16H4zM4 9h16m-10 0v11',
  // the shape library: a disc behind a rounded square, the mark Slides and Docs use for
  // Shapes (the disc is drawn only where it shows, so nothing needs a fill to hide it),
  // drawn across the 4..20 box the rectangle beside it fills
  shapes:
    'M13.46 11.03A4.97 4.97 0 1 0 11.03 13.46M12.13 11.03h6.78a1.1 1.1 0 0 1 1.1 1.1v6.78a1.1 1.1 0 0 1-1.1 1.1h-6.78a1.1 1.1 0 0 1-1.1-1.1v-6.78a1.1 1.1 0 0 1 1.1-1.1z',
  diamond: 'm12 3 9 9-9 9-9-9z',
  image: 'M5 5h14v14H5zm0 11 4-4 4 4 3-3 3 3M15 9h.1',
  add: 'M21 12a9 9 0 1 1-18 0 9 9 0 0 1 18 0zm-9-4v8m-4-4h8',
  undo: 'M9 5 4 10l5 5m-5-5h10a5 5 0 0 1 0 10',
  redo: 'm15 5 5 5-5 5m5-5H10a5 5 0 0 0 0 10',
  snap: 'M5 4v8a7 7 0 0 0 14 0V4h-4v8a3 3 0 0 1-6 0V4zm0 4h4m6 0h4',
  grid: 'M4 9h16M4 15h16M9 4v16m6-16v16',
  save: 'M4 4h13l3 3v13H4zm4 0v6h8V4M8 20v-6h8v6',
  download: 'M12 3v12m-5-5 5 5 5-5M5 17v4h14v-4',
  settings: 'M4 7h16M4 17h16M8 4v6m8 4v6',
  // dots drawn as small rings: a zero-length stroke is only as wide as the line weight
  more: 'M5.6 12a.6.6 0 1 1-1.2 0 .6.6 0 0 1 1.2 0zm7 0a.6.6 0 1 1-1.2 0 .6.6 0 0 1 1.2 0zm7 0a.6.6 0 1 1-1.2 0 .6.6 0 0 1 1.2 0z',
  timer: 'M12 8v5l3 2m-6-12h6m-3 18a8 8 0 1 0 0-16 8 8 0 0 0 0 16z',
  search: 'M16 10a6 6 0 1 1-12 0 6 6 0 0 1 12 0zm-2 4 6 6',
  map: 'm3 6 6-3 6 3 6-3v15l-6 3-6-3-6 3zm6-3v15m6-12v15',
  present: 'M3 4h18v12H3zm9 12v5m-4 0h8',
  minus: 'M5 12h14',
  plus: 'M12 5v14M5 12h14',
  help: 'M21 12a9 9 0 1 1-18 0 9 9 0 0 1 18 0zM9 9a3 3 0 1 1 4 3c-1 .5-1 1-1 2m0 3h.01',
  copy: 'M9 9h11v11H9zM5 15H4V4h11v1',
  trash: 'M4 6h16M9 6V3h6v3M6 6l1 15h10l1-15M10 10v7m4-7v7',
  close: 'm6 6 12 12M6 18 18 6',
  arrange: 'M4 4h9v9H4zm7 7h9v9h-9',
  lock: 'M6 11h12v9H6zm2 0V8a4 4 0 0 1 8 0v3',
  link: 'M10 14a4 4 0 0 0 5.7 0l3-3a4 4 0 0 0-5.7-5.7l-1 1m2 3.7a4 4 0 0 0-5.7 0l-3 3a4 4 0 0 0 5.7 5.7l1-1',
  unlock: 'M6 11h12v9H6zm2 0V8a4 4 0 0 1 7.5-2',
  elbow: 'M4 6h8v12h8m-3-3 3 3-3 3',
  straight: 'M4 20 20 4m-7 0h7v7',
  // a level line hopping an upright one
  jumps: 'M12 3v5m0 8v5M3 12h5a4 4 0 0 1 8 0h5',
  curved: 'M4 19c9 0 5-12 15-12m-4-3 4 3-3 4',
  alignLeft: 'M4 3v18M8 7h10v4H8zm0 6h6v4H8z',
  alignCenter: 'M12 3v18M6 7h12v4H6zm3 6h6v4H9z',
  alignRight: 'M20 3v18M6 7h10v4H6zm4 6h6v4h-6z',
  alignTop: 'M3 4h18M7 8h4v10H7zm6 0h4v6h-4z',
  alignMiddle: 'M3 12h18M7 6h4v12H7zm6 3h4v6h-4z',
  alignBottom: 'M3 20h18M7 6h4v10H7zm6 4h4v6h-4z',
  distributeH: 'M4 3v18m16-18v18M9 8h6v8H9z',
  distributeV: 'M3 4h18M3 20h18M8 9h8v6H8z',
  bringFront: 'M8 8h12v12H8zM4 4h10v2M4 4v10h2',
  sendBack: 'M4 4h12v12H4zm16 4v12H8',
  group: 'M3 3h4v4H3zm14 0h4v4h-4zM3 17h4v4H3zm14 0h4v4h-4zM7 5h10M7 19h10M5 7v10m14-10v10',
  relayout: 'M9 3h6v5H9zM3 16h6v5H3zm12 0h6v5h-6zM12 8v4m-6 4v-4h12v4',
  relayoutRight: 'M3 9h5v6H3zm13-6h5v5h-5zm0 13h5v5h-5zM8 12h4m4-6.5h-4v13h4',
  style: 'M4 21h16M7 16l5-12 5 12M9 12h6',
  bold: 'M7 4h6a4 4 0 0 1 0 8H7zm0 8h7a4 4 0 0 1 0 8H7z',
  italic: 'M10 4h8M6 20h8M14 4l-4 16',
  textLeft: 'M4 6h16M4 12h10M4 18h13',
  textCenter: 'M4 6h16M7 12h10M5 18h14',
  textRight: 'M4 6h16M10 12h10M7 18h13',
  rotateRight: 'M20 4v6h-6m5.5 0A8 8 0 1 0 20 13',
  rotateLeft: 'M4 4v6h6M4.5 10A8 8 0 1 1 4 13',
  laneAdd: 'M3 4h18v6H3zM3 14h10M3 20h10m5-6v6m-3-3h6',
  laneRemove: 'M3 4h18v6H3zM3 14h10M3 20h10m2-3h6',
  cut: 'M6 9a3 3 0 1 0 0-6 3 3 0 0 0 0 6zm0 12a3 3 0 1 0 0-6 3 3 0 0 0 0 6zM20 4 8.1 15.9m6.4-1.4L20 20M8.1 8.1 12 12',
  paste: 'M9 4H6v17h12V4h-3M9 2h6v4H9z',
  selectAll: 'M4 8V4h4m8 0h4v4m0 8v4h-4m-8 0H4v-4M9 9h6v6H9z',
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
