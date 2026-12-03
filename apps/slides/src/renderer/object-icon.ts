/**
 * The picture an embedded object shows on the slide: a file glyph tagged with
 * its kind, and the file's name under it. Document content, so the colours are
 * fixed and do not follow the UI theme.
 */
const WORD = { letter: 'W', color: '#2B579A' }
const EXCEL = { letter: 'X', color: '#217346' }
const POWERPOINT = { letter: 'P', color: '#C43E1C' }
const KIND: Record<string, { letter: string; color: string }> = {
  docx: WORD,
  docm: WORD,
  doc: WORD,
  xlsx: EXCEL,
  xlsm: EXCEL,
  xlsb: EXCEL,
  xls: EXCEL,
  pptx: POWERPOINT,
  pptm: POWERPOINT,
  ppt: POWERPOINT,
}

const W = 128
const H = 104
const SCALE = 2

function fitName(g: CanvasRenderingContext2D, name: string, max: number): string {
  if (g.measureText(name).width <= max) return name
  let cut = name.length
  while (cut > 1 && g.measureText(`${name.slice(0, cut)}…`).width > max) cut--
  return `${name.slice(0, cut)}…`
}

export function drawObjectIcon(
  name: string,
  ext: string,
): { base64: string; wPx: number; hPx: number } {
  const canvas = document.createElement('canvas')
  canvas.width = W * SCALE
  canvas.height = H * SCALE
  const g = canvas.getContext('2d')!
  g.scale(SCALE, SCALE)
  const kind = KIND[ext] ?? { letter: '', color: '#666666' }
  const x = W / 2 - 24
  const fold = 14
  g.beginPath()
  g.moveTo(x, 6)
  g.lineTo(x + 48 - fold, 6)
  g.lineTo(x + 48, 6 + fold)
  g.lineTo(x + 48, 70)
  g.lineTo(x, 70)
  g.closePath()
  g.fillStyle = '#FFFFFF'
  g.fill()
  g.lineWidth = 1.5
  g.strokeStyle = '#8A8886'
  g.stroke()
  g.beginPath()
  g.moveTo(x + 48 - fold, 6)
  g.lineTo(x + 48 - fold, 6 + fold)
  g.lineTo(x + 48, 6 + fold)
  g.stroke()
  g.fillStyle = kind.color
  g.fillRect(x - 8, 34, 34, 26)
  g.fillStyle = '#FFFFFF'
  g.font = 'bold 18px Arial, sans-serif'
  g.textAlign = 'center'
  g.textBaseline = 'middle'
  g.fillText(kind.letter, x + 9, 48)
  g.fillStyle = '#000000'
  g.font = '12px Arial, sans-serif'
  g.fillText(fitName(g, name, W - 8), W / 2, 88)
  return { base64: canvas.toDataURL('image/png').split(',')[1]!, wPx: W, hPx: H }
}
