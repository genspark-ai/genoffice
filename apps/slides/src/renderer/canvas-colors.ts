/**
 * Konva-drawn editing chrome colours. The redact frame rides into thumbnails
 * over the picture it marks, so it is drawn the same in both UI themes.
 */
export const CANVAS_COLORS = {
  redactFrame: {
    stroke: 'rgba(0,0,0,0.55)',
    chip: 'rgba(0,0,0,0.55)',
    label: '#ffffff',
  },
  /** cells picked inside a table: a grey veil over whatever the cell is filled with */
  cellSelection: {
    fill: 'rgba(60,60,67,0.28)',
  },
  /** handles on the series or the data point picked inside a chart */
  chartPick: {
    fill: '#ffffff',
    stroke: 'rgba(60,60,67,0.9)',
  },
  /** the frame around the item picked inside a diagram; grey reads on any fill */
  smartArtPick: {
    stroke: 'rgba(60,60,67,0.9)',
  },
  /** `[Text]` in an item of a diagram that has none yet: shown while editing only */
  smartArtPrompt: {
    fill: 'rgba(128,128,128,0.95)',
  },
  /** the icon in an empty picture place of a diagram; white under grey reads on any fill */
  smartArtPicture: {
    fill: 'rgba(60,60,67,0.75)',
    halo: 'rgba(255,255,255,0.85)',
  },
  /** View Gridlines: the edges of table cells that have no border; grey reads on light and dark slides */
  tableGridline: {
    stroke: 'rgba(128,128,128,0.9)',
  },
  /** the path a part eraser has swept and the loop Lasso Select is drawing; grey reads on any slide */
  inkGesture: {
    eraser: 'rgba(128,128,128,0.45)',
    lasso: 'rgba(96,96,104,0.95)',
  },
  /** the motion path of the picked effect: grey line, green where it starts, red where it ends, as PowerPoint draws it */
  motionPath: {
    line: 'rgba(96,96,104,0.95)',
    start: '#2e9e46',
    end: '#d23b30',
    point: '#000000',
    control: '#ffffff',
  },
} as const
