/**
 * Compile the Windows desktop-control helper (desktop-sidecar-win.cs ->
 * desktop-sidecar.exe) with the in-box .NET Framework compiler; UI Automation,
 * System.Drawing and WindowsBase ship with the framework, so no SDK is needed.
 * Used by apps/shell/electron-builder.cjs (packaging preflight). Idempotent.
 */
import { execFileSync } from 'node:child_process'
import { existsSync, statSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'

const here = dirname(fileURLToPath(import.meta.url))
const src = join(here, 'desktop-sidecar-win.cs')
const out = join(here, 'desktop-sidecar.exe')

if (process.platform !== 'win32') {
  console.error('build-win.mjs only runs on Windows')
  process.exit(1)
}
if (existsSync(out) && statSync(out).mtimeMs >= statSync(src).mtimeMs) {
  console.log('desktop-sidecar.exe is up to date')
  process.exit(0)
}

const windir = process.env.WINDIR ?? 'C:\\Windows'
const framework = join(windir, 'Microsoft.NET', 'Framework64', 'v4.0.30319')
const csc = join(framework, 'csc.exe')
if (!existsSync(csc)) {
  console.error(`csc.exe not found at ${csc} (.NET Framework 4.x missing?)`)
  process.exit(1)
}
// WindowsBase carries System.Windows.Rect (UIA bounding rectangles); the UIA
// assemblies live in the reference-assembly dir, not the runtime dir
const refDir =
  'C:\\Program Files (x86)\\Reference Assemblies\\Microsoft\\Framework\\.NETFramework\\v4.8'
const ref = (name) => (existsSync(join(refDir, name)) ? join(refDir, name) : name)
execFileSync(
  csc,
  [
    '/nologo',
    '/o',
    '/target:exe',
    '/platform:x64',
    `/out:${out}`,
    `/r:${ref('UIAutomationClient.dll')}`,
    `/r:${ref('UIAutomationTypes.dll')}`,
    `/r:${ref('WindowsBase.dll')}`,
    '/r:System.Drawing.dll',
    src,
  ],
  { stdio: 'inherit' },
)
console.log(`built ${out}`)
