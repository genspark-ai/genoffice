/**
 * electron-builder configuration (moved out of package.json "build" so the
 * auto-update feed URL can be injected at build time instead of living in
 * the repo).
 *
 * GENOFFICE_UPDATE_URL — public base URL of the update channel (the generic
 * provider prefix that serves latest.yml / latest-mac.yml). Required for
 * release builds; CI provides it as a repository secret. For local release
 * builds put it in apps/shell/electron-builder.env (gitignored) — the
 * electron-builder CLI loads that file automatically.
 *
 * When the variable is unset (forks, PR smoke builds, plain local packaging)
 * the publish config is omitted: electron-builder then bakes no
 * app-update.yml into the app and in-app auto-update stays disabled.
 *
 * GENOFFICE_GA4_MEASUREMENT_ID / GENOFFICE_GA4_API_SECRET — GA4 Measurement
 * Protocol credentials for anonymous usage analytics, injected the same way
 * (CI secrets, or apps/shell/electron-builder.env locally). They are written
 * into the packaged app's package.json via extraMetadata and read back by
 * src/main/analytics.ts. When either is unset — every source/fork build —
 * nothing is injected and the app runs with analytics fully disabled.
 *
 * GENOFFICE_FONT_CDN_URL — base URL for the curated downloadable-font catalog.
 * Official release jobs inject it through extraMetadata so the endpoint stays
 * out of source. Without it, font download prompts/catalog entries are hidden;
 * users can still install local font files.
 *
 * GENOFFICE_GSK_APP_ID — the app id official packages send to the Genspark
 * model proxy as X-Genspark-App, injected through extraMetadata. Without it
 * the header is not sent.
 */

// Buffer comes from node:buffer, not the global: this file is evaluated
// inside a vm sandbox (the packaging tests) that has no Buffer global.
const { Buffer } = require('node:buffer')
const { execFileSync } = require('node:child_process')
const { closeSync, existsSync, openSync, readFileSync, readSync, rmSync } = require('node:fs')
const { join } = require('node:path')

function normalizeHttpsBaseUrl(name, value) {
  if (!value || !value.trim()) return null
  try {
    const url = new URL(value.trim())
    if (url.protocol !== 'https:' || url.username || url.password || url.search || url.hash) {
      throw new Error('invalid')
    }
    return `${url.origin}${url.pathname.replace(/\/+$/, '')}`
  } catch {
    throw new Error(`${name} must be an HTTPS base URL without credentials, query, or fragment`)
  }
}

const updateUrl = process.env.GENOFFICE_UPDATE_URL
const ga4MeasurementId = process.env.GENOFFICE_GA4_MEASUREMENT_ID
const ga4ApiSecret = process.env.GENOFFICE_GA4_API_SECRET
const fontCdnUrl = normalizeHttpsBaseUrl(
  'GENOFFICE_FONT_CDN_URL',
  process.env.GENOFFICE_FONT_CDN_URL,
)
const gskAppId = (process.env.GENOFFICE_GSK_APP_ID || '').trim()

// GENOFFICE_MAC_X64=1 — opt into packaging the Intel (x64) dmg/zip alongside
// arm64. Off by default: Intel packages must only ever ship signed with the
// company certificate (planned dual-track pipeline), so the current release
// pipeline stays arm64-only and never produces a personally-signed Intel
// artifact. The downstream layout (feed archive name, GenOffice-intel.dmg
// alias) keys off which dmgs exist, so flipping this flag is the single
// switch.
const includeMacX64 = process.env.GENOFFICE_MAC_X64 === '1'

// GENOFFICE_WIN_ARM64=1 — package the Windows ARM64 installer instead of x64.
// CI runs it as a second electron-builder pass (own BUILD_DIR) after the
// unchanged x64 pass, so the two never share an output dir or a sidecar path:
// the sidecar comes from the matching cargo target dir and is checked to
// exist at beforePack because electron-builder exits 0 on a missing
// extraResources source (Sheets would ship dead on every ARM install).
const winArm64 = process.env.GENOFFICE_WIN_ARM64 === '1'
// 7-Zip packs ARM64 executables with its ARM64 branch filter, which the NSIS
// install-time extractor (Nsis7z) cannot decode: it silently skips
// GenOffice.exe and every dll (electron-builder#9983). BCJ it can decode.
if (winArm64 && !process.env.ELECTRON_BUILDER_7Z_FILTER) {
  process.env.ELECTRON_BUILDER_7Z_FILTER = 'BCJ'
}
const winArch = winArm64 ? 'arm64' : 'x64'
const winSidecarTarget = winArm64 ? 'aarch64-pc-windows-msvc' : 'x86_64-pc-windows-gnu'
// Where the release pipeline puts the sidecar: an explicit cross-compilation
// triple (CI builds it that way). A Windows contributor's plain
// `npm run build:all` instead leaves it in cargo's host-native target/release
// (MSVC, statically linked per native/xlsx-engine/.cargo/config.toml), so that
// output is accepted too — but only when the host arch really matches the
// packaged one: an x64 host build must never be shipped inside an arm64
// installer, which has to come from a cross build.
const winSidecarCandidates = [
  `../sheets/native/xlsx-engine/target/${winSidecarTarget}/release/xlsx-sidecar.exe`,
  ...(process.platform === 'win32' && (process.arch === 'arm64') === winArm64
    ? ['../sheets/native/xlsx-engine/target/release/xlsx-sidecar.exe']
    : []),
]
const WIN_SIDECAR =
  winSidecarCandidates.find((rel) => existsSync(join(__dirname, rel))) ?? winSidecarCandidates[0]

// Same layout rule as the sidecar: cross-build triple from the release
// pipeline, or the host-native MSVC build on a matching Windows contributor
// machine. Windows-only by purpose — the EMF clipboard helper has no role off
// Windows, so its absence from other platforms' bundles is the normal state
// and the sheets resolver degrades to a silent no-op when it is missing.
const winClipboardCandidates = [
  `../sheets/native/win-clipboard-helper/target/${winSidecarTarget}/release/win-clipboard-helper.exe`,
  ...(process.platform === 'win32' && (process.arch === 'arm64') === winArm64
    ? ['../sheets/native/win-clipboard-helper/target/release/win-clipboard-helper.exe']
    : []),
]
const WIN_CLIPBOARD_HELPER =
  winClipboardCandidates.find((rel) => existsSync(join(__dirname, rel))) ??
  winClipboardCandidates[0]

// GENOFFICE_LINUX_ARM64=1 — package the arm64 Linux artifacts instead of x64.
// Config support only: no CI job runs a second Linux pass yet, and whether
// Linux arm64 joins the release matrix is decided on the maintainers' side.
// With the flag set the AppImage/deb/rpm targets switch to arm64, and the
// sidecar has to be an aarch64 build — cargo's host-native target/release when
// the build host is arm64 Linux itself (a native ubuntu-arm64 runner needs no
// cross toolchain), or an explicit cross-compilation triple otherwise.
// beforePack checks the ELF machine type either way, because
// electron-builder exits 0 on a missing/odd extraResources source and would
// otherwise ship Sheets dead on every install.
const linuxArm64 = process.env.GENOFFICE_LINUX_ARM64 === '1'
const linuxSidecarTarget = linuxArm64 ? 'aarch64-unknown-linux-gnu' : 'x86_64-unknown-linux-gnu'
// Mirrors the Windows candidate list above: the explicit triple first, then
// cargo's plain host-native output — but only when the host really is the
// packaged architecture, so an arm64 host can never hand its native sidecar
// to an x64 package (and the other way round). The x64 pass therefore keeps
// the historical host-native source on an x64 Linux host.
const linuxSidecarCandidates = [
  `../sheets/native/xlsx-engine/target/${linuxSidecarTarget}/release/xlsx-sidecar`,
  ...(process.platform === 'linux' && (process.arch === 'arm64') === linuxArm64
    ? ['../sheets/native/xlsx-engine/target/release/xlsx-sidecar']
    : []),
]
const LINUX_SIDECAR =
  linuxSidecarCandidates.find((rel) => existsSync(join(__dirname, rel))) ??
  linuxSidecarCandidates[0]

function assertExtraResourceSources() {
  for (const rel of [
    '../../node_modules/@genspark/cli',
    '../../node_modules/@genspark/cli/node_modules/commander',
    '../../node_modules/ws',
    '../../node_modules/electron/dist/LICENSES.chromium.html',
    '../../node_modules/@embedpdf/pdfium/dist/pdfium.wasm',
    '../pdf/node_modules/harfbuzzjs/hb-subset.wasm',
    '../../node_modules/@rhwp/core/rhwp_bg.wasm',
  ]) {
    if (!existsSync(join(__dirname, rel))) {
      throw new Error(
        `electron-builder extraResources source missing: ${rel} (npm hoisting changed?)`,
      )
    }
  }
}

/** ELF e_machine check (little-endian header): refuse a sidecar whose
 *  architecture does not match the package being built. 0x3E = EM_X86_64,
 *  0xB7 = EM_AARCH64. */
function assertLinuxSidecarArch(sidecarPath, wantArm64) {
  const fd = openSync(sidecarPath, 'r')
  try {
    const header = Buffer.alloc(20)
    if (
      readSync(fd, header, 0, 20, 0) < 20 ||
      header.subarray(0, 4).toString('latin1') !== '\x7fELF'
    ) {
      throw new Error(`not an ELF binary: ${sidecarPath}`)
    }
    const machine = header.readUInt16LE(18)
    const got = machine === 0xb7 ? 'aarch64' : machine === 0x3e ? 'x86_64' : `e_machine=${machine}`
    const want = wantArm64 ? 'aarch64' : 'x86_64'
    if (got !== want) {
      throw new Error(
        `linux sidecar is ${got} but this package ships ${want}: ${sidecarPath} — ` +
          (wantArm64
            ? 'cross-build it (cargo zigbuild --target aarch64-unknown-linux-gnu) or build natively on an arm64 host'
            : 'rebuild it for x64'),
      )
    }
  } finally {
    closeSync(fd)
  }
}

// macOS local-OCR helper (scanned-page text recovery): a swiftc output, not
// an npm artifact — compiled here on demand so CI runners and fresh checkouts
// need no manual step. Universal (arm64 + x86_64) when both targets compile,
// host-arch otherwise; mac installers must not silently ship without it.
const VISION_OCR_HELPER = '../../packages/pdf2docx/ocr-helper/vision-ocr'

// Compile the helper. universalOnly=true has NO host-arch fallback: dual-arch
// packaging must fail loudly rather than ship a host-arch binary to both dmgs.
function compileVisionOcr({ universalOnly } = { universalOnly: false }) {
  const src = join(__dirname, `${VISION_OCR_HELPER}.swift`)
  const out = join(__dirname, VISION_OCR_HELPER)
  try {
    try {
      const slices = ['arm64', 'x86_64'].map((arch) => {
        const slice = `${out}.${arch}`
        execFileSync('swiftc', ['-O', src, '-target', `${arch}-apple-macos12`, '-o', slice], {
          stdio: 'inherit',
        })
        return slice
      })
      execFileSync('lipo', ['-create', ...slices, '-output', out], { stdio: 'inherit' })
      for (const slice of slices) rmSync(slice, { force: true })
    } catch (err) {
      if (universalOnly) throw err
      // cross-target SDK unavailable — a host-arch helper still serves this build
      execFileSync('swiftc', ['-O', src, '-o', out], { stdio: 'inherit' })
    }
  } catch (err) {
    throw new Error(`vision-ocr helper compile failed: ${err}`, { cause: err })
  }
}

const WIN_OCR_HELPER = '../../packages/pdf2docx/ocr-helper/win-ocr.exe'

function ensurePlatformHelpers() {
  if (process.platform === 'darwin' && !existsSync(join(__dirname, VISION_OCR_HELPER))) {
    compileVisionOcr()
  }
  if (process.platform === 'win32' && !existsSync(join(__dirname, WIN_OCR_HELPER))) {
    try {
      execFileSync(
        process.execPath,
        [join(__dirname, '../../packages/pdf2docx/ocr-helper/build-win.mjs')],
        { stdio: 'inherit' },
      )
    } catch (err) {
      throw new Error(`win-ocr helper compile failed: ${err}`, { cause: err })
    }
  }
}

// Desktop sidecar of the experimental voice control (read and operate other
// applications). Universal on macOS so either arch package can run it. A
// compile failure only warns: without the sidecar the voice tools for other
// applications are simply not offered.
const DESKTOP_SIDECAR = 'native/desktop-sidecar'

function ensureDesktopSidecar() {
  try {
    if (process.platform === 'darwin') {
      const out = join(__dirname, DESKTOP_SIDECAR)
      const src = `${out}.swift`
      const slices = ['arm64', 'x86_64'].map((arch) => {
        const slice = `${out}.${arch}`
        execFileSync('swiftc', ['-O', src, '-target', `${arch}-apple-macos12`, '-o', slice], {
          stdio: 'inherit',
        })
        return slice
      })
      execFileSync('lipo', ['-create', ...slices, '-output', out], { stdio: 'inherit' })
      for (const slice of slices) rmSync(slice, { force: true })
    } else if (process.platform === 'win32') {
      execFileSync(process.execPath, [join(__dirname, 'native/build-win.mjs')], {
        stdio: 'inherit',
      })
    }
  } catch (err) {
    rmSync(join(__dirname, DESKTOP_SIDECAR), { force: true })
    console.warn(`desktop sidecar not built, voice control ships without it: ${err}`)
  }
}

// Dual-arch packs share one extraResources path, so the shipped helper must be
// a lipo fat binary. A stale host-arch build (dev path above) is rebuilt in
// place; if a universal build cannot be produced, packaging aborts — otherwise
// the other arch's OCR silently fails and every scanned page ships as bitmap.
function assertUniversalVisionOcr() {
  const helper = join(__dirname, VISION_OCR_HELPER)
  const wanted = ['x86_64', 'arm64']
  const archsOf = () =>
    existsSync(helper)
      ? execFileSync('lipo', ['-archs', helper], { encoding: 'utf8' }).trim().split(/\s+/)
      : []
  if (!wanted.every((w) => archsOf().includes(w))) {
    rmSync(helper, { force: true })
    compileVisionOcr({ universalOnly: true })
  }
  const archs = archsOf()
  for (const want of wanted) {
    if (!archs.includes(want)) {
      throw new Error(
        `vision-ocr helper is [${archs.join(', ')}] but both mac arch packages ship it`,
      )
    }
  }
}

// The module trees are electron-vite outputs produced by build:all; a missing
// one means that module's build did not run or failed. electron-builder only
// logs "file source doesn't exist" for an absent extraResources source and
// still exits 0, so without this the installer launches normally and is simply
// missing that editor — it surfaces only when a user opens the tab.
//
// Runs from the beforePack hook, not at module load: gen-third-party-notices
// requires this config to read extraResources, and the dist:* scripts run
// notices before build:all, when the out dirs legitimately don't exist yet.
// When the mac build packages BOTH arches (GENOFFICE_MAC_X64=1) its
// extraResources entry is a single path shared by the two packs, so the
// sidecar there must be a lipo fat binary — a host-arch-only build (the plain
// `native:build` dev path) would silently ship an arm64 sidecar inside the
// Intel dmg, where every workbook open fails. Runs from beforePack, dual-arch
// mac packs only.
function assertUniversalSidecar() {
  const sidecar = join(__dirname, '../sheets/native/xlsx-engine/target/release/xlsx-sidecar')
  if (!existsSync(sidecar)) {
    throw new Error(
      `mac extraResources source missing: ${sidecar} (run "npm run native:build:universal -w @genoffice/sheets" first)`,
    )
  }
  const archs = execFileSync('lipo', ['-archs', sidecar], { encoding: 'utf8' }).trim().split(/\s+/)
  for (const want of ['x86_64', 'arm64']) {
    if (!archs.includes(want)) {
      throw new Error(
        `xlsx-sidecar is [${archs.join(', ')}] but both mac arch packages ship it — ` +
          'run "npm run native:build:universal -w @genoffice/sheets" before packaging mac',
      )
    }
  }
}

function assertModuleTreesPresent() {
  for (const rel of [
    '../docs/out',
    '../sheets/out',
    '../slides/out',
    '../pdf/out',
    '../markdown/out',
    '../html/out',
    '../whiteboard/out',
    '../../packages/cli/dist/genoffice.cjs',
    '../../packages/cli/dist/node_modules/jsdom',
  ]) {
    if (!existsSync(join(__dirname, rel))) {
      throw new Error(
        `electron-builder extraResources source missing: ${rel} (run npm run build:all first)`,
      )
    }
  }
}

const CLI_BUNDLE_REL = '../../packages/cli/dist/genoffice.cjs'
const CLI_BUILD_REL = '../../packages/cli/build.mjs'
const CLI_VERSION_ENV = 'GENOFFICE_APP_VERSION'
const CLI_VERSION_BANNER = /^const __cliAppVersion = ("(?:[^"\\]|\\.)*");$/m

/**
 * The version the packaged app reports: CI's -c.extraMetadata.version deep-merges
 * into the block below, and without it electron-builder ships apps/shell/package.json.
 */
function packagedAppVersion() {
  const injected = config.extraMetadata && config.extraMetadata.version
  if (typeof injected === 'string' && injected.trim()) return injected.trim()
  return require('./package.json').version
}

function bundledCliVersion(bundlePath) {
  const baked = CLI_VERSION_BANNER.exec(readFileSync(bundlePath, 'utf-8'))
  if (!baked) return null
  try {
    return JSON.parse(baked[1])
  } catch {
    return null
  }
}

/**
 * `genoffice --version` is baked into the CLI bundle, which is built before
 * electron-builder runs and therefore before a release version is known. Rebuild
 * it here with the app version whenever the two disagree, so the packaged
 * command line can never answer with the workspace CLI version.
 */
function ensureCliBundleCarriesAppVersion() {
  const bundlePath = join(__dirname, CLI_BUNDLE_REL)
  const appVersion = packagedAppVersion()
  if (bundledCliVersion(bundlePath) === appVersion) return
  execFileSync(process.execPath, [join(__dirname, CLI_BUILD_REL)], {
    stdio: 'inherit',
    env: { ...process.env, [CLI_VERSION_ENV]: appVersion },
  })
  const baked = bundledCliVersion(bundlePath)
  if (baked !== appVersion) {
    throw new Error(
      `packaged genoffice CLI reports ${baked ?? 'no version'} but the app ships ${appVersion} ` +
        `(rebuild it with ${CLI_VERSION_ENV}=${appVersion})`,
    )
  }
}

const NOTICE_PATH = join(__dirname, 'build/THIRD-PARTY-NOTICES.txt')
const PDFIUM_NOTICE_TERMS = ['@embedpdf/pdfium', 'Copyright 2014 PDFium Authors', 'Apache License']

function hasValidThirdPartyNotice() {
  if (!existsSync(NOTICE_PATH)) return false
  try {
    const text = readFileSync(NOTICE_PATH, 'utf8')
    return PDFIUM_NOTICE_TERMS.every((term) => text.includes(term))
  } catch {
    return false
  }
}

function ensureThirdPartyNotices() {
  if (!hasValidThirdPartyNotice()) {
    execFileSync(process.execPath, [join(__dirname, '../../tools/gen-third-party-notices.mjs')], {
      stdio: 'inherit',
    })
  }
  if (!hasValidThirdPartyNotice()) {
    throw new Error('third-party notice missing PDFium redistribution terms')
  }
}

/** @type {import('electron-builder').Configuration} */
// electron-builder appends a platform's fileAssociations to this list, so a
// Windows-only subset cannot be declared here. NSIS makes every declared ProgId
// the extension's default opener; build/installer.nsh hands plain text, JSON,
// legacy .doc/.dot/.ppt and Visio back to the system right after
// (GenOfficeOpenWithOnlyTypes), leaving GenOffice in their Open with list.
const FILE_ASSOCIATIONS = [
  {
    ext: 'docx',
    name: 'Word Document',
    description: 'Word Document',
    role: 'Editor',
    icon: 'docx',
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  },
  {
    // import-only: opens as a converted .docx copy, GenOffice never writes .doc
    ext: 'doc',
    name: 'Word 97-2003 Document',
    role: 'Editor',
    icon: 'docx',
    mimeType: 'application/msword',
  },
  {
    // import-only: the template opens as a converted .docx copy
    ext: 'dot',
    name: 'Word 97-2003 Template',
    role: 'Editor',
    icon: 'docx',
    mimeType: 'application/msword',
  },
  {
    ext: 'xlsx',
    name: 'Excel Workbook',
    description: 'Excel Workbook',
    role: 'Editor',
    icon: 'xlsx',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  },
  {
    ext: 'xlsm',
    name: 'Excel Macro-Enabled Workbook',
    role: 'Editor',
    icon: 'xlsx',
    mimeType: 'application/vnd.ms-excel.sheet.macroEnabled.12',
  },
  {
    ext: 'pptx',
    name: 'PowerPoint Presentation',
    description: 'PowerPoint Presentation',
    role: 'Editor',
    icon: 'pptx',
    mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  },
  {
    // import-only: opens as a converted .pptx copy, GenOffice never writes .ppt
    ext: 'ppt',
    name: 'PowerPoint 97-2003 Presentation',
    role: 'Editor',
    icon: 'pptx',
    mimeType: 'application/vnd.ms-powerpoint',
  },
  {
    ext: 'xls',
    name: 'Excel 97-2003 Workbook',
    role: 'Editor',
    icon: 'xlsx',
    mimeType: 'application/vnd.ms-excel',
  },
  {
    ext: 'csv',
    name: 'CSV Document',
    role: 'Editor',
    icon: 'xlsx',
    mimeType: 'text/csv',
  },
  {
    // opens as a converted copy and saves as .xlsx (genoffice#1146)
    ext: 'tsv',
    name: 'TSV Document',
    role: 'Editor',
    icon: 'xlsx',
    mimeType: 'text/tab-separated-values',
  },
  {
    // import-only: opens as a converted .xlsx copy, GenOffice never writes ODF
    ext: 'ods',
    name: 'OpenDocument Spreadsheet',
    role: 'Editor',
    icon: 'xlsx',
    mimeType: 'application/vnd.oasis.opendocument.spreadsheet',
  },
  {
    ext: 'ots',
    name: 'OpenDocument Spreadsheet Template',
    role: 'Editor',
    icon: 'xlsx',
    mimeType: 'application/vnd.oasis.opendocument.spreadsheet-template',
  },
  {
    // import-only: opens as a converted .docx copy, GenOffice never writes ODF
    ext: 'odt',
    name: 'OpenDocument Text',
    role: 'Editor',
    icon: 'docx',
    mimeType: 'application/vnd.oasis.opendocument.text',
  },
  {
    ext: 'ott',
    name: 'OpenDocument Text Template',
    role: 'Editor',
    icon: 'docx',
    mimeType: 'application/vnd.oasis.opendocument.text-template',
  },
  {
    // import-only: opens as a converted .docx copy, GenOffice never writes HWPX
    ext: 'hwpx',
    name: 'Hancom HWPX Document',
    role: 'Editor',
    icon: 'docx',
    mimeType: 'application/hwp+zip',
  },
  {
    // import-only, like .hwpx: HWP binaries are read through rhwp into HWPX first
    ext: 'hwp',
    name: 'Hancom HWP Document',
    role: 'Editor',
    icon: 'docx',
    mimeType: 'application/x-hwp',
  },
  {
    // import-only: opens as a converted .pptx copy, GenOffice never writes ODF
    ext: 'odp',
    name: 'OpenDocument Presentation',
    role: 'Editor',
    icon: 'pptx',
    mimeType: 'application/vnd.oasis.opendocument.presentation',
  },
  {
    ext: 'otp',
    name: 'OpenDocument Presentation Template',
    role: 'Editor',
    icon: 'pptx',
    mimeType: 'application/vnd.oasis.opendocument.presentation-template',
  },
  {
    ext: 'pdf',
    name: 'PDF Document',
    role: 'Editor',
    icon: 'pdf',
    mimeType: 'application/pdf',
  },
  {
    ext: 'md',
    name: 'Markdown Document',
    role: 'Editor',
    icon: 'md',
    mimeType: 'text/markdown',
  },
  {
    ext: 'markdown',
    name: 'Markdown Document',
    role: 'Editor',
    icon: 'md',
    mimeType: 'text/markdown',
  },
  {
    ext: 'txt',
    name: 'Text Document',
    description: 'Text Document',
    role: 'Editor',
    icon: 'txt',
    mimeType: 'text/plain',
  },
  {
    ext: 'json',
    name: 'JSON Document',
    description: 'JSON Document',
    role: 'Editor',
    icon: 'json',
    mimeType: 'application/json',
  },
  {
    ext: 'html',
    name: 'HTML Document',
    role: 'Editor',
    icon: 'html',
    mimeType: 'text/html',
  },
  {
    ext: 'htm',
    name: 'HTML Document',
    role: 'Editor',
    icon: 'html',
    mimeType: 'text/html',
  },
  {
    ext: 'board',
    name: 'AI Whiteboard Document',
    role: 'Editor',
    icon: 'whiteboard',
    mimeType: 'application/x-genoffice-whiteboard',
  },
  {
    // what a board was saved as before .board
    ext: 'whiteboard',
    name: 'AI Whiteboard Document',
    role: 'Editor',
    icon: 'whiteboard',
    mimeType: 'application/x-genoffice-whiteboard',
  },
  {
    // import-only: opens as an unsaved whiteboard, GenOffice never writes Visio files
    ext: 'vsdx',
    name: 'Visio Drawing',
    role: 'Viewer',
    icon: 'whiteboard',
    mimeType: 'application/vnd.ms-visio.drawing',
  },
  {
    ext: 'vsdm',
    name: 'Visio Macro-Enabled Drawing',
    role: 'Viewer',
    icon: 'whiteboard',
    mimeType: 'application/vnd.ms-visio.drawing.macroEnabled.12',
  },
  {
    // import-only, as Visio: a mind map of another app opens as an unsaved whiteboard. Offered
    // beside the apps that own these files, never ahead of them
    ext: 'xmind',
    name: 'XMind Mind Map',
    role: 'Viewer',
    rank: 'Alternate',
    icon: 'whiteboard',
    mimeType: 'application/vnd.xmind.workbook',
  },
  {
    ext: 'mm',
    name: 'FreeMind Mind Map',
    role: 'Viewer',
    rank: 'Alternate',
    icon: 'whiteboard',
    mimeType: 'application/x-freemind',
  },
  {
    ext: 'opml',
    name: 'OPML Outline',
    role: 'Viewer',
    rank: 'Alternate',
    icon: 'whiteboard',
    mimeType: 'text/x-opml+xml',
  },
]

const config = {
  appId: 'com.genoffice.app',
  productName: 'GenOffice',
  // Resolved from the installed electron package so dependency bumps can
  // never leave a stale hard-coded pin behind (packaging would silently ship
  // the old runtime).
  electronVersion: require('electron/package.json').version,
  directories: {
    output: process.env.BUILD_DIR || 'release',
  },
  files: ['out/**'],
  extraResources: [
    {
      from: 'build/THIRD-PARTY-NOTICES.txt',
      to: 'THIRD-PARTY-NOTICES.txt',
    },
    {
      from: '../../node_modules/electron/dist/LICENSES.chromium.html',
      to: 'LICENSES.chromium.html',
    },
    {
      from: '../docs/out',
      to: 'modules/docs',
    },
    {
      from: '../sheets/out',
      to: 'modules/sheets',
    },
    {
      from: '../slides/out',
      to: 'modules/slides',
    },
    {
      from: '../pdf/out',
      to: 'modules/pdf',
    },
    {
      from: '../markdown/out',
      to: 'modules/markdown',
    },
    {
      from: '../html/out',
      to: 'modules/html',
    },
    { from: '../whiteboard/out', to: 'modules/whiteboard' },
    // PDF text editing engines: the bundled main resolves these under
    // Resources/wasm when node_modules is absent (apps/pdf/src/main/wasm-path.ts)
    {
      from: '../../node_modules/@embedpdf/pdfium/dist/pdfium.wasm',
      to: 'wasm/pdfium.wasm',
    },
    {
      from: '../pdf/node_modules/harfbuzzjs/hb-subset.wasm',
      to: 'wasm/hb-subset.wasm',
    },
    // .hwp import (packages/hwp2docx/src/hwp.ts): rhwp reads HWP binaries into HWPX
    {
      from: '../../node_modules/@rhwp/core/rhwp_bg.wasm',
      to: 'wasm/rhwp_bg.wasm',
    },
    // platform system-OCR helpers for scanned-page recovery (each exists only
    // on its own build platform; electron-builder skips absent sources and the
    // engine resolver degrades to the bitmap fallback when missing)
    {
      from: '../../packages/pdf2docx/ocr-helper/vision-ocr',
      to: 'ocr/vision-ocr',
    },
    {
      from: '../../packages/pdf2docx/ocr-helper/win-ocr.exe',
      to: 'ocr/win-ocr.exe',
    },
    { from: 'native/desktop-sidecar', to: 'native/desktop-sidecar' },
    { from: 'native/desktop-sidecar.exe', to: 'native/desktop-sidecar.exe' },
    {
      from: '../../node_modules/@genspark/cli',
      to: 'gsk/node_modules/@genspark/cli',
    },
    // genoffice command line: runs on the app binary with ELECTRON_RUN_AS_NODE (as
    // the gsk CLI above already does), so the RunAsNode fuse must stay enabled.
    // Layout (Resources/cli next to wasm/, native/, ocr/) is what
    // packages/cli/src/resources.ts expects.
    {
      from: '../../packages/cli/dist/genoffice.cjs',
      to: 'cli/genoffice.cjs',
    },
    {
      from: '../../packages/cli/bin/genoffice',
      to: 'cli/genoffice',
    },
    {
      from: '../../packages/cli/bin/genoffice.cmd',
      to: 'cli/genoffice.cmd',
    },
    // the CLI's version (Settings → Integrations shows it) and the agent skill
    // the same pane installs into Claude Code / Codex / …; bytes identical to the repo file
    {
      from: '../../packages/cli/package.json',
      to: 'cli/package.json',
    },
    {
      from: '../../skills/genoffice/SKILL.md',
      to: 'cli/skills/genoffice/SKILL.md',
    },
    {
      from: '../../skills/recommended',
      to: 'cli/skills/recommended',
    },
    // runtime deps the genoffice bundle leaves external (jsdom for the Word/Markdown
    // paths); collected by packages/cli/collect-deps.mjs during its build
    {
      from: '../../packages/cli/dist/node_modules',
      to: 'cli/node_modules',
    },
    {
      from: '../../node_modules/@genspark/cli/node_modules/commander',
      to: 'gsk/node_modules/commander',
    },
    {
      from: '../../node_modules/ws',
      to: 'gsk/node_modules/ws',
    },
  ],
  // `mimeType` is read only by the Linux target, where it becomes the
  // desktop entry's MimeType= list; associations without it are dropped
  // there. macOS and Windows ignore the field and key off `ext`.
  //
  // `icon` is extension-less on purpose: electron-builder resolves it against
  // build/ as <icon>.icns for the mac CFBundleDocumentTypes entry and
  // <icon>.ico for the NSIS DefaultIcon registry value. Without it both
  // platforms fall back to the app icon, so every associated file shows the
  // bare GenOffice logo instead of a per-type document icon. The icns/ico
  // pairs are generated from the shell renderer's file-type tiles by
  // tools/gen-file-association-icons.mjs.
  fileAssociations: FILE_ASSOCIATIONS,
  npmRebuild: false,
  mac: {
    // Two separate arch packages (NOT universal): arm64 keeps the exact
    // artifact names and update-feed entries it always had, x64 (opt-in via
    // GENOFFICE_MAC_X64=1, see includeMacX64 above) adds Intel support with
    // electron-builder's default arch-less names (GenOffice-<v>.dmg /
    // GenOffice-<v>-mac.zip). Both zips land in one latest-mac.yml and
    // electron-updater picks by process.arch. Dual-arch packs ship the same
    // lipo fat xlsx-sidecar (see assertUniversalSidecar above).
    target: [
      { target: 'dmg', arch: includeMacX64 ? ['arm64', 'x64'] : ['arm64'] },
      { target: 'zip', arch: includeMacX64 ? ['arm64', 'x64'] : ['arm64'] },
    ],
    category: 'public.app-category.productivity',
    hardenedRuntime: true,
    gatekeeperAssess: false,
    entitlements: 'build/entitlements.mac.plist',
    entitlementsInherit: 'build/entitlements.mac.plist',
    // Slides' Slide Show > Record: the hardened runtime refuses the microphone without the
    // audio-input entitlement, and macOS asks for it with this text
    extendInfo: {
      NSMicrophoneUsageDescription:
        'GenOffice records your narration when you record a slide show, and listens for your commands while voice control is on.',
      // Photo Booth's library sits behind the Photos permission: macOS asks with this text, and
      // only when the hardened runtime carries the photos-library entitlement
      NSPhotoLibraryUsageDescription:
        'GenOffice reads a photo another application saved to your library when you ask voice control to use it.',
    },
    notarize: true,
    extraResources: [
      {
        from: '../sheets/native/xlsx-engine/target/release/xlsx-sidecar',
        to: 'native/xlsx-sidecar',
      },
    ],
  },
  win: {
    target: [
      {
        target: 'nsis',
        arch: [winArch],
      },
    ],
    extraResources: [
      {
        from: WIN_SIDECAR,
        to: 'native/xlsx-sidecar.exe',
      },
      {
        from: WIN_CLIPBOARD_HELPER,
        to: 'native/win-clipboard-helper.exe',
      },
      {
        from: 'build/shell-new',
        to: 'shell-new',
        filter: ['*.docx', '*.xlsx', '*.pptx'],
      },
    ],
  },
  // Unlike win (which cross-compiles the sidecar to an explicit target
  // triple), linux takes it from cargo's host-native target/release/ — the
  // same source mac uses. So no `arch` is pinned here beyond the flag below:
  // electron-builder defaults to the build host's architecture, which is the
  // only one the sidecar was actually built for — and GENOFFICE_LINUX_ARM64=1
  // switches every target to arm64, where the sidecar must come from a native
  // arm64 host or an explicit cross build (see linuxSidecarCandidates and the
  // ELF check). That flag is config support only: no second Linux pass runs
  // anywhere yet, so the arm64 artifacts are not produced by this repo.
  linux: {
    // AppImage (self-contained, any distro) + deb (apt install, pulls in the
    // GTK/NSS runtime deps) + rpm (dnf/zypper install on Fedora / RHEL /
    // openSUSE). Default artifact names are kept on purpose —
    // GenOffice-<v>.AppImage / genoffice_<v>_amd64.deb — because the public
    // README download links and the already-published linux-v0.5.149 release
    // use them. The arm64 targets reuse the ${arch}-templated deb/rpm names
    // (genoffice_<v>_arm64.deb).
    target: [
      { target: 'AppImage', arch: [linuxArm64 ? 'arm64' : 'x64'] },
      { target: 'deb', arch: [linuxArm64 ? 'arm64' : 'x64'] },
      { target: 'rpm', arch: [linuxArm64 ? 'arm64' : 'x64'] },
    ],
    // deb control metadata; values match the manually published 0.5.149 deb
    // so apt sees the new packages as the same lineage. Homepage comes from
    // package.json "homepage"; the Package field is pinned in the deb block
    // below (packageName is a per-target option, rejected here by the schema).
    maintainer: 'Mainfunc, Inc. <team@genspark.ai>',
    vendor: 'Mainfunc, Inc. <team@genspark.ai>',
    category: 'Office',
    // Icon SET directory, not the single 1024px png: electron-builder does
    // not resize a lone png, so deb/rpm would install only
    // hicolor/1024x1024/apps/genoffice.png — a size absent from the hicolor
    // theme index, leaving GNOME/KDE launchers on the generic fallback icon
    // (genspark-ai/genoffice#90). The set ships every standard raster size.
    icon: 'build/icons',
    // mac and win name the binary from productName; linux instead derives it
    // from package.json "name", and "@genoffice/shell" sanitizes to the
    // invalid "@genofficeshell". Setting it explicitly also makes the
    // generated genoffice.desktop match the WM_CLASS Electron reports (it
    // takes that from the executable basename), so the running window links
    // back to its launcher entry.
    executableName: 'genoffice',
    // Electron takes its X11 app_id from package.json "desktopName"
    // (genoffice.desktop); syncDesktopName makes electron-builder name the
    // .desktop file and its StartupWMClass from the same value. Without it
    // StartupWMClass falls back to productName ("GenOffice"), which does not
    // match the "genoffice" WM_CLASS the window actually reports — and X11
    // compares case-sensitively, so the taskbar shows an unlinked window.
    syncDesktopName: true,
    extraResources: [
      {
        from: LINUX_SIDECAR,
        to: 'native/xlsx-sidecar',
      },
      // Same blank templates the Windows installer registers for Explorer's
      // "New" menu. The deb/rpm post-install step copies them into
      // /usr/share/templates, which KDE Plasma's Dolphin "Create New" menu
      // scans (genoffice#2384). AppImage gets the payload too but runs no
      // install script, so it adds no templates.
      {
        from: 'build/shell-new',
        to: 'shell-new',
        filter: ['*.docx', '*.xlsx', '*.pptx'],
      },
    ],
  },
  // Read by AppImage managers; the update source itself is the .upd_info
  // section written by scripts/linux-appimage-update-info.cjs.
  appImage: {
    desktop: {
      entry: {
        'X-AppImage-Homepage': 'https://github.com/genspark-ai/genoffice',
        'X-AppImage-UpdateURL': 'https://github.com/genspark-ai/genoffice',
      },
    },
  },
  // Same "@genoffice/shell" problem as executableName above: the default deb
  // artifact name derives from package.json "name", and the scope's "/" makes
  // fpm treat "@genoffice" as a directory. Spell the published name out
  // (genoffice_<version>_amd64.deb, matching the linux-v0.5.149 release).
  // packageName pins the control Package field to the same value the 0.5.149
  // deb shipped with — apt treats a different Package name as an unrelated
  // install, breaking upgrades. Without it, fpm receives productName
  // "GenOffice" and only happens to downcase it to the right value.
  deb: {
    artifactName: 'genoffice_${version}_${arch}.deb',
    packageName: 'genoffice',
    // expose the genoffice command line shipped inside the app
    afterInstall: 'build/linux-after-install.sh',
    afterRemove: 'build/linux-after-remove.sh',
  },
  // Same "@genoffice/shell" naming problem as deb: spell the artifact name
  // out (${arch} expands to the rpm arch string, x86_64) and pin the rpm
  // Package name so dnf/zypper treat successive releases as upgrades of the
  // same package. Unlike deb, rpm installs run no in-app updater — users
  // upgrade with `dnf install ./<new>.rpm` (the rpm is a GitHub-Release-only
  // artifact; the self-updating electron-updater feed carries AppImage + deb,
  // so the rpm bake carries no publish config or package-type).
  // Packaging needs rpmbuild on the
  // build host (the `rpm` apt package on Ubuntu; CI installs it).
  //
  // publish: null (explicit) keeps the rpm out of the electron-updater feed
  // and off the CDN entirely: the rpm is a GitHub-Release download only, so
  // latest-linux.yml keeps listing exactly what the CDN pipeline uploads
  // (AppImage + deb) and the promote workflow needs no rpm alias.
  rpm: {
    artifactName: 'genoffice-${version}.${arch}.rpm',
    packageName: 'genoffice',
    publish: null,
    afterInstall: 'build/linux-after-install.sh',
    afterRemove: 'build/linux-after-remove.sh',
    // rpmbuild links every packaged ELF file into /usr/lib/.build-id/<hash>.
    // Two Electron apps built on the same Electron release ship identical
    // binaries, so the links are identical too and dnf refuses the install
    // with a file conflict against the other app (genoffice#1145). The links exist only
    // to locate detached debuginfo, which this package does not ship, so turn
    // them off. rpm-level `fpm` (not linux-level) keeps it away from the deb.
    fpm: ['--rpm-rpmbuild-define=_build_id_links none'],
  },
  nsis: {
    oneClick: false,
    allowToChangeInstallationDirectory: true,
  },
  beforePack: async (context) => {
    ensurePlatformHelpers()
    ensureDesktopSidecar()
    assertExtraResourceSources()
    ensureThirdPartyNotices()
    assertModuleTreesPresent()
    ensureCliBundleCarriesAppVersion()
    if (context.electronPlatformName === 'darwin' && includeMacX64) {
      assertUniversalSidecar()
      assertUniversalVisionOcr()
    }
    if (context.electronPlatformName === 'win32' && !existsSync(join(__dirname, WIN_SIDECAR))) {
      throw new Error(
        `win extraResources source missing: ${winSidecarCandidates.join(' or ')} ` +
          `(run "npm run native:build -w @genoffice/sheets", or cargo build --target ${winSidecarTarget})`,
      )
    }
    if (context.electronPlatformName === 'linux') {
      const sidecar = join(__dirname, LINUX_SIDECAR)
      if (!existsSync(sidecar)) {
        // The candidate list is picked by the flag, so the x64 pass never
        // points at an aarch64 build (and the arm64 pass never at an x64 one).
        const hint = linuxArm64
          ? 'cross-build with "cargo zigbuild --release --target aarch64-unknown-linux-gnu", ' +
            'or build natively on an arm64 Linux host'
          : 'run "npm run native:build -w @genoffice/sheets" on an x64 Linux host, ' +
            'or cross-build with "cargo zigbuild --release --target x86_64-unknown-linux-gnu"'
        throw new Error(
          `linux extraResources source missing: ${linuxSidecarCandidates.join(' or ')} (${hint})`,
        )
      }
      assertLinuxSidecarArch(sidecar, linuxArm64)
    }
  },
  dmg: {
    sign: true,
  },
  afterAllArtifactBuild: 'build/notarize-dmg.js',
}

// Windows in-package code signing. Security features that judge every PE
// individually (Smart App Control, WDAC/AppLocker, AV heuristics) block
// unsigned child processes — the unsigned xlsx-sidecar.exe died with
// "spawn UNKNOWN" on such machines even though the installer itself was
// signed. Release builds are signed outside electron-builder, by the
// pipeline's signing jobs, so nothing is configured here for them.
// GENOFFICE_WIN_SIGN_MODE=test is the alpha path for every other CI build:
// each binary electron-builder signs for win (GenOffice.exe, the NSIS
// uninstaller, elevate.exe and the installer) goes through
// scripts/win-sign.cjs with the self-signed PFX, and the workflow signs the
// static extraResources binaries before packaging, since electron-builder
// does not sign those. Unset (release, local and fork builds):
// electron-builder has no signing config and packages everything unsigned.
const winSignMode = process.env.GENOFFICE_WIN_SIGN_MODE
if (winSignMode) {
  if (winSignMode !== 'test') {
    throw new Error(`GENOFFICE_WIN_SIGN_MODE must be "test" or unset, got "${winSignMode}"`)
  }
  config.win.signtoolOptions = {
    // Single pass per file: the sha1+sha256 dual-signing default is a
    // pre-Win8 relic and would invoke the hook twice per binary.
    signingHashAlgorithms: ['sha256'],
    sign: (configuration) => {
      execFileSync(
        process.execPath,
        [join(__dirname, '../../scripts/win-sign.cjs'), winSignMode, configuration.path],
        { stdio: 'inherit' },
      )
      return Promise.resolve()
    },
  }
}

if (updateUrl) {
  config.publish = [
    {
      provider: 'generic',
      url: updateUrl.replace(/\/+$/, ''),
      channel: 'latest',
    },
  ]
}

// CI's "-c.extraMetadata.version=..." CLI override deep-merges with this block,
// so the version and all injected feature settings survive together.
const extraMetadata = {}
if (ga4MeasurementId && ga4ApiSecret) {
  extraMetadata.genofficeAnalytics = {
    measurementId: ga4MeasurementId,
    apiSecret: ga4ApiSecret,
  }
}
if (fontCdnUrl) extraMetadata.genofficeFontCdn = { baseUrl: fontCdnUrl }
if (gskAppId) extraMetadata.genofficeGskApp = { id: gskAppId }
if (Object.keys(extraMetadata).length) config.extraMetadata = extraMetadata

module.exports = config
