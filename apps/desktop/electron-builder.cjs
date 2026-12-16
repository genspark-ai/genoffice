/**
 * Installers for the desktop app (`npm run dist -w @genoffice/desktop`, after
 * `npm run build` at the root): a .dmg on macOS, an NSIS .exe on Windows,
 * an AppImage and a .deb on Linux, written to apps/desktop/release.
 *
 * Unsigned unless the platform's signing credentials are in the environment
 * (electron-builder reads CSC_LINK / CSC_KEY_PASSWORD, and APPLE_ID /
 * APPLE_APP_SPECIFIC_PASSWORD / APPLE_TEAM_ID for notarization).
 *
 * No auto-update feed and no telemetry: the app makes no network requests.
 */
const { MIME_TYPES, OPEN_EXTENSIONS } = require('./out/file-types.cjs')
// the Electron the workspace installed (hoisted to the root node_modules)
const electronVersion = require('electron/package.json').version

/** each editor's file types, with the editor's document icon */
const associations = [
  { app: 'docs', name: 'Word document', icon: 'docx' },
  { app: 'sheets', name: 'Spreadsheet', icon: 'xlsx' },
  { app: 'slides', name: 'Presentation', icon: 'pptx' },
].map(({ app, name, icon }) => {
  // PDFs open in Word, but the app does not ask to be their default viewer
  const ext = OPEN_EXTENSIONS[app].filter((e) => e !== 'pdf')
  return {
    ext,
    name,
    role: 'Editor',
    icon: `build/${icon}`,
    mimeType: [...new Set(ext.map((e) => MIME_TYPES[e]))].join(';'),
  }
})

module.exports = {
  appId: 'dev.officefoundry.app',
  productName: 'OfficeFoundry',
  electronVersion,
  executableName: 'officefoundry',
  copyright: 'Apache-2.0',
  directories: { output: 'release', buildResources: 'build' },
  artifactName: 'OfficeFoundry-${version}-${arch}.${ext}',
  files: ['out/**', 'package.json'],
  extraResources: ['docs', 'sheets', 'slides'].map((app) => ({
    from: `../${app}/dist`,
    to: `apps/${app}`,
  })),
  asar: true,
  npmRebuild: false,
  nodeGypRebuild: false,
  fileAssociations: associations,
  mac: {
    target: ['dmg'],
    category: 'public.app-category.productivity',
    icon: 'build/icon.icns',
    hardenedRuntime: true,
    entitlements: 'build/entitlements.mac.plist',
    entitlementsInherit: 'build/entitlements.mac.plist',
  },
  win: { target: ['nsis'], icon: 'build/icon.ico' },
  nsis: { oneClick: false, allowToChangeInstallationDirectory: true, perMachine: false },
  linux: {
    target: ['AppImage', 'deb'],
    icon: 'build/icon.png',
    category: 'Office',
    maintainer: 'OfficeFoundry',
    // the .deb's package name (the npm name has a scope, which dpkg refuses)
    executableName: 'officefoundry',
  },
  deb: { packageName: 'officefoundry' },
  publish: null,
}
