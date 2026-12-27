// Read-only cross-app ribbon check: boots the BUILT shell (npm run build:all,
// or `npx electron-vite build` in apps/shell and each app to compare) against
// a scratch userData dir, opens one document per app, and measures the same
// ribbon numbers in every app so a category PR can show it stands like Docs.
// It changes nothing in the documents (never saves) and writes only to <outDir>.
//
//   node packages/ui/scripts/ribbon-metrics-probe.mjs [outDir] [--apps docs,sheets] [--width 1360]
//
/* global document, location, getComputedStyle -- measure() runs in the renderer */
//
// Output: <outDir>/ribbon-metrics.json, <outDir>/ribbon-metrics.md (a table of
// every app against Docs, with the RIBBON-SPEC.md target beside it) and a
// 2x screenshot of each app's Home tab at the same window size,
// <outDir>/<app>-home-<width>.png. Run from the repo root.
import { _electron as electron } from 'playwright-core'
import { copyFileSync, mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { createRequire } from 'node:module'
import { tmpdir } from 'node:os'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'

const ROOT = resolve(dirname(fileURLToPath(import.meta.url)), '../../..')
const SHELL = join(ROOT, 'apps/shell')
const args = process.argv.slice(2)
const flag = (name, fallback) => {
  const i = args.indexOf(name)
  return i >= 0 ? args.splice(i, 2)[1] : fallback
}
// PDF and Whiteboard are not measured: there is no committed English PDF
// fixture, and the Whiteboard has no ribbon band
const appsArg = flag('--apps', 'docs,sheets,slides,markdown,html')
const width = Number(flag('--width', '1360'))
const out = resolve(args[0] ?? join(tmpdir(), 'ribbon-metrics'))
mkdirSync(out, { recursive: true })

/** the spec's targets (RIBBON-SPEC.md / ribbon-metrics.ts) */
const SPEC = {
  bandHeight: 80,
  bigPlateHeight: 32,
  smallPlateHeight: 22,
  plateRadius: '5px',
  captionFont: '12px',
  glyphBig: 32,
  glyphSmall: 20,
  glyphStack: 16,
}

/** one sample document per app (copied to a scratch dir, never saved) */
const SAMPLES = {
  docs: 'e2e/assets/cover-photo-with-textboxes.docx',
  sheets: 'apps/shell/build/shell-new/blank.xlsx',
  slides: 'packages/pptx-engine/tests/fixtures/01_standard_business.pptx',
  pdf: null,
  markdown: null,
  html: null,
}
const scratch = mkdtempSync(join(tmpdir(), 'ribbon-metrics-'))
const userData = join(scratch, 'user-data')
mkdirSync(userData)
writeFileSync(join(userData, 'app-settings.json'), JSON.stringify({ onboardingSeen: true }))
const files = []
for (const app of appsArg.split(',')) {
  const sample = SAMPLES[app]
  const ext = {
    docs: 'docx',
    sheets: 'xlsx',
    slides: 'pptx',
    pdf: 'pdf',
    markdown: 'md',
    html: 'html',
  }[app]
  if (!ext) throw new Error(`ribbon-metrics-probe: no sample for "${app}"`)
  const file = join(scratch, `ribbon-metrics.${ext}`)
  if (sample) copyFileSync(join(ROOT, sample), file)
  else if (app === 'markdown') writeFileSync(file, '# Ribbon metrics\n\nSample text.\n')
  else if (app === 'html')
    writeFileSync(file, '<!doctype html><title>Ribbon</title><p>Sample text.</p>')
  else if (app === 'pdf') {
    console.warn('ribbon-metrics-probe: pdf skipped (no committed English PDF fixture)')
    continue
  }
  files.push([app, file])
}

const require = createRequire(join(SHELL, 'package.json'))
const { ELECTRON_RUN_AS_NODE: _drop, ...env } = process.env
const deadline = setTimeout(() => process.exit(3), 600_000)
const app = await electron.launch({
  executablePath: require('electron'),
  args: [SHELL, ...files.map(([, f]) => f)],
  env: {
    ...env,
    GENOFFICE_USER_DATA: userData,
    GENOFFICE_LANG: 'en',
    GENOFFICE_E2E: '1',
    GENOFFICE_NO_SPARE_VIEW: '1',
  },
})
const sleep = (ms) => new Promise((r) => setTimeout(r, ms))
/** a main-process call; the inspector can drop its result ("promise was garbage collected"), so retry */
const inMain = async (fn, arg) => {
  for (let i = 0; i < 5; i++) {
    try {
      return await app.evaluate(fn, arg)
    } catch (e) {
      if (!String(e).includes('garbage collected')) throw e
      await sleep(200)
    }
  }
}
await inMain(({ BrowserWindow }, w) => {
  for (const win of BrowserWindow.getAllWindows())
    win.setBounds({ x: 0, y: 0, width: w, height: 900 })
}, width)

const pageFor = async (name) => {
  for (let i = 0; i < 120; i++) {
    for (const w of app.windows()) {
      const href = await w.evaluate(() => location.href).catch(() => '')
      if (href.includes(`://${name}/`)) return w
    }
    await sleep(500)
  }
  return null
}

/** measured inside one app's renderer: the same numbers for every app */
const measure = () => {
  const q = (s) => document.querySelector(s)
  const cs = (el) => (el ? getComputedStyle(el) : null)
  const rect = (el) => (el ? el.getBoundingClientRect() : null)
  const band = q('[data-ribbon-body]') ?? q('.ribbon-body') ?? q('.ribbon')
  const tabs = q('.ribbon-tabs')
  const big = band?.querySelector('.rb-big')
  const bigPlate = big?.querySelector('.rb-big-icon')
  const iconBtn = band?.querySelector('.rb-icon')
  const sep = band?.querySelector('.ribbon-sep')
  const status = q('.status-bar') ?? q('.statusbar')
  const glyphs = {}
  for (const svg of band?.querySelectorAll('svg') ?? []) {
    const r = svg.getBoundingClientRect()
    if (!r.width) continue
    const k = `${Math.round(r.width)}`
    glyphs[k] = (glyphs[k] ?? 0) + 1
  }
  const kinds = {}
  for (const svg of band?.querySelectorAll('svg') ?? []) {
    const k = svg.classList.contains('fl-icon')
      ? 'fluent'
      : svg.classList.contains('wd-icon')
        ? 'glyph'
        : 'other'
    kinds[k] = (kinds[k] ?? 0) + 1
  }
  const root = cs(document.documentElement)
  // hover plate on the first big button
  return {
    frameBg: root.getPropertyValue('--ribbon-frame-bg').trim(),
    tabsHeight: rect(tabs)?.height ?? null,
    tabFont: cs(q('.ribbon-tab'))?.font ?? null,
    bandHeight: rect(band)?.height ?? null,
    bandPadding: cs(band)?.padding ?? null,
    bigButton: big
      ? {
          w: rect(big).width,
          h: rect(big).height,
          padding: cs(big).padding,
          font: cs(big).fontSize,
        }
      : null,
    bigPlate: bigPlate ? { h: rect(bigPlate).height, radius: cs(bigPlate).borderRadius } : null,
    iconButton: iconBtn
      ? { w: rect(iconBtn).width, h: rect(iconBtn).height, radius: cs(iconBtn).borderRadius }
      : null,
    sepMargin: cs(sep)?.margin ?? null,
    statusHeight: rect(status)?.height ?? null,
    statusFont: cs(status)?.fontSize ?? null,
    hover: root.getPropertyValue('--toolbar-hover').trim(),
    glyphWidths: glyphs,
    glyphKinds: kinds,
    wdIcoBlue: root.getPropertyValue('--wd-ico-blue').trim(),
  }
}

const results = {}
for (const [name] of files) {
  const page = await pageFor(name)
  if (!page) {
    results[name] = { error: 'no page' }
    continue
  }
  // bring the tab to the front so it lays out at the window size
  const shell = app.windows().find((w) => /shell|5199/.test(w.url())) ?? (await app.firstWindow())
  await shell
    .locator('.tab-item', { hasText: 'ribbon-metrics' })
    .nth(files.findIndex(([n]) => n === name))
    .click({ timeout: 5_000 })
    .catch(() => {})
  await sleep(1500)
  await page
    .addStyleTag({ content: '*{transition:none!important;animation:none!important}' })
    .catch(() => {})
  results[name] = await page.evaluate(measure).catch((e) => ({ error: String(e) }))
  const cdp = await page.context().newCDPSession(page)
  const { data } = await cdp.send('Page.captureScreenshot', { format: 'png' }).catch(() => ({}))
  if (data) writeFileSync(join(out, `${name}-home-${width}.png`), Buffer.from(data, 'base64'))
}

const rows = [
  ['band height', (m) => m.bandHeight, SPEC.bandHeight],
  ['tab row height', (m) => m.tabsHeight, '-'],
  ['tab font', (m) => m.tabFont?.replace(/,.*$/, ''), '-'],
  ['band padding', (m) => m.bandPadding, '-'],
  [
    'big plate h / radius',
    (m) => m.bigPlate && `${m.bigPlate.h} / ${m.bigPlate.radius}`,
    `${SPEC.bigPlateHeight} / ${SPEC.plateRadius}`,
  ],
  ['caption font', (m) => m.bigButton?.font, SPEC.captionFont],
  [
    'icon button w x h / radius',
    (m) => m.iconButton && `${m.iconButton.w} x ${m.iconButton.h} / ${m.iconButton.radius}`,
    `>=24 x ${SPEC.smallPlateHeight} / ${SPEC.plateRadius}`,
  ],
  ['group divider margin', (m) => m.sepMargin, '-'],
  ['hover plate', (m) => m.hover, '--toolbar-hover'],
  ['frame bg', (m) => m.frameBg, '#f5f5f5 (Docs)'],
  [
    'glyph widths (px: count)',
    (m) =>
      m.glyphWidths &&
      Object.entries(m.glyphWidths)
        .map(([k, v]) => `${k}:${v}`)
        .join(' '),
    `${SPEC.glyphBig}/${SPEC.glyphSmall}/18/${SPEC.glyphStack}`,
  ],
  [
    'glyph kinds',
    (m) =>
      m.glyphKinds &&
      Object.entries(m.glyphKinds)
        .map(([k, v]) => `${k}:${v}`)
        .join(' '),
    'fluent + glyph only',
  ],
  ['--wd-ico-blue', (m) => m.wdIcoBlue, '#3b9adc'],
  [
    'status bar h / font',
    (m) => m.statusHeight && `${m.statusHeight} / ${m.statusFont}`,
    '28 / 12px',
  ],
]
const names = Object.keys(results)
const md = [
  `| metric | spec | ${names.join(' | ')} |`,
  `|---|---|${names.map(() => '---').join('|')}|`,
  ...rows.map(
    ([label, get, spec]) =>
      `| ${label} | ${spec} | ${names.map((n) => (results[n].error ? results[n].error : (get(results[n]) ?? '-'))).join(' | ')} |`,
  ),
].join('\n')
writeFileSync(join(out, 'ribbon-metrics.json'), JSON.stringify({ width, results }, null, 1))
writeFileSync(join(out, 'ribbon-metrics.md'), `${md}\n`)
console.log(md)

const pid = app.process().pid
await inMain(({ dialog }) => {
  dialog.showMessageBox = async () => ({ response: 1, checkboxChecked: false })
}).catch(() => {})
await Promise.race([app.close(), sleep(15_000)])
try {
  process.kill(pid, 'SIGKILL')
} catch {
  // already gone
}
rmSync(scratch, { recursive: true, force: true })
clearTimeout(deadline)
process.exit(0)
