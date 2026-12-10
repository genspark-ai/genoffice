/// The paper sizes a print queue offers, for the print dialog's Page Setup:
/// the queue's PPD lists each one with its dimensions (`*PaperDimension A4/A4:
/// "595 842"`) and marks the default (`*DefaultPageSize: A4`), which is what
/// macOS's own Page Setup shows. Without a readable PPD the queue's
/// `lpoptions` PageSize names are matched against the standard papers, and
/// without either (Windows, Linux, "Any Printer") the standard papers stand in.
/// Names go back to lp as `-o media=<name>`, so they are charset-guarded.
import { execFile } from 'node:child_process'
import { readFile } from 'node:fs/promises'

export interface PaperSize {
  /** the queue's keyword (`A4`, `Letter`, `A4.Fullbleed`) */
  name: string
  /** the driver's display name, or the keyword */
  label: string
  /** portrait size in points */
  width: number
  height: number
}

const NAME_RE = /^[A-Za-z0-9_.+-]{1,64}$/

const mm = (v: number) => Math.round(((v * 72) / 25.4) * 100) / 100

/** The papers offered when no queue says otherwise */
export const STANDARD_PAPERS: readonly PaperSize[] = [
  { name: 'A4', label: 'A4', width: mm(210), height: mm(297) },
  { name: 'A3', label: 'A3', width: mm(297), height: mm(420) },
  { name: 'A5', label: 'A5', width: mm(148), height: mm(210) },
  { name: 'B5', label: 'B5', width: mm(176), height: mm(250) },
  { name: 'Letter', label: 'US Letter', width: 612, height: 792 },
  { name: 'Legal', label: 'US Legal', width: 612, height: 1008 },
  // F4 / Folio, the usual office paper in Indonesia
  { name: 'FanFoldGermanLegal', label: 'F4 (Folio)', width: mm(215), height: mm(330) },
  { name: 'Executive', label: 'Executive', width: 522, height: 756 },
  { name: 'Tabloid', label: 'Tabloid', width: 792, height: 1224 },
]

export function isValidPaperName(value: unknown): value is string {
  return typeof value === 'string' && NAME_RE.test(value)
}

/** `*PaperDimension` entries and `*DefaultPageSize` from a PPD's text */
export function parsePpdPaperSizes(text: string): { sizes: PaperSize[]; defaultName?: string } {
  const sizes: PaperSize[] = []
  let defaultName: string | undefined
  // the display names live on the *PageSize choices; *PaperDimension often has none
  const labels = new Map<string, string>()
  for (const raw of text.split(/\r?\n/)) {
    const m = /^\*PageSize\s+([^/:\s]+)\/([^:]+):/.exec(raw.trim())
    if (m?.[1] && m[2]?.trim() && !labels.has(m[1])) labels.set(m[1], m[2].trim())
  }
  for (const raw of text.split(/\r?\n/)) {
    const line = raw.trim()
    const def = /^\*DefaultPageSize:\s*(\S+)/.exec(line)
    if (def?.[1] && isValidPaperName(def[1])) defaultName = def[1]
    const m = /^\*PaperDimension\s+([^/:\s]+)(?:\/([^:]*))?:\s*"\s*([\d.]+)\s+([\d.]+)\s*"/.exec(
      line,
    )
    if (!m || !m[1] || !isValidPaperName(m[1])) continue
    const width = Number(m[3])
    const height = Number(m[4])
    if (!(width > 0 && height > 0 && width < 20_000 && height < 20_000)) continue
    if (sizes.some((s) => s.name === m[1])) continue
    sizes.push({
      name: m[1],
      label: labels.get(m[1]) ?? ((m[2] ?? '').trim() || m[1]),
      width,
      height,
    })
  }
  return { sizes, ...(defaultName ? { defaultName } : {}) }
}

/** A queue's PageSize keywords matched to the standard papers */
function fromKeywords(names: readonly string[]): PaperSize[] {
  const out: PaperSize[] = []
  for (const name of names) {
    const hit = STANDARD_PAPERS.find((p) => p.name.toLowerCase() === name.toLowerCase())
    if (hit) out.push({ ...hit, name })
  }
  return out
}

/** The system's default print queue on the Mac (`lpstat -d`), or undefined */
export async function defaultPrinterName(
  execFileFn: typeof execFile = execFile,
): Promise<string | undefined> {
  return new Promise((resolve) => {
    execFileFn('/usr/bin/lpstat', ['-d'], (err, stdout) => {
      if (err) return resolve(undefined)
      const name = /:\s*(\S+)\s*$/.exec(String(stdout).trim())?.[1]
      resolve(name && isValidPaperName(name) ? name : undefined)
    })
  })
}

/** The standard papers, with the locale's usual one as the default */
export function standardPapers(locale = 'en'): { sizes: PaperSize[]; defaultName: string } {
  // Letter in the US, Canada, Mexico and the Philippines; A4 everywhere else
  const letter = /^(en-US|en-CA|es-MX|fil|en-PH)/i.test(locale)
  return { sizes: [...STANDARD_PAPERS], defaultName: letter ? 'Letter' : 'A4' }
}

/** The papers `queue` offers; any failure falls back to the standard papers. */
export async function queryPaperSizes(
  queue: string,
  readFileFn: (path: string) => Promise<string> = (p) => readFile(p, 'latin1'),
  execFileFn: typeof execFile = execFile,
): Promise<{ sizes: PaperSize[]; defaultName?: string }> {
  const standard = { sizes: [...STANDARD_PAPERS] }
  if (!isValidPaperName(queue)) return standard
  try {
    const parsed = parsePpdPaperSizes(await readFileFn(`/etc/cups/ppd/${queue}.ppd`))
    if (parsed.sizes.length > 0) return parsed
  } catch {
    // no PPD (or not readable): try the queue's option list
  }
  return new Promise((resolve) => {
    execFileFn('/usr/bin/lpoptions', ['-p', queue, '-l'], (err, stdout) => {
      if (err) return resolve(standard)
      const line = String(stdout)
        .split('\n')
        .find((l) => /^PageSize\//.test(l.trim()))
      if (!line) return resolve(standard)
      const tokens = line
        .slice(line.indexOf(':') + 1)
        .trim()
        .split(/\s+/)
      const defaultName = tokens.find((t) => t.startsWith('*'))?.slice(1)
      const sizes = fromKeywords(tokens.map((t) => t.replace(/^\*/, '')).filter(isValidPaperName))
      resolve(
        sizes.length > 0
          ? { sizes, ...(defaultName && isValidPaperName(defaultName) ? { defaultName } : {}) }
          : standard,
      )
    })
  })
}
