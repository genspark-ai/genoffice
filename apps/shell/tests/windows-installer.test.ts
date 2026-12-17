import { readFileSync } from 'node:fs'
import { resolve } from 'node:path'
import { describe, expect, it } from 'vitest'

const INSTALLER_NSH = readFileSync(resolve(import.meta.dirname, '../build/installer.nsh'), 'utf8')

describe('Windows NSIS installer script', () => {
  it('broadcasts Environment changes with SMTO_ABORTIFHUNG instead of blocking SendMessage', () => {
    // NSIS SendMessage /TIMEOUT uses SMTO_NORMAL, stalling for the full timeout on every hung top-level window.
    expect(INSTALLER_NSH).not.toMatch(/SendMessage\s+\$\{HWND_BROADCAST\}/)
    expect(INSTALLER_NSH).toContain('!define SMTO_ABORTIFHUNG 0x0002')
    expect(INSTALLER_NSH).toContain('!macro GenOfficeBroadcastEnvironmentChange')
    expect(INSTALLER_NSH).toContain(
      `System::Call 'user32::SendMessageTimeoutW(p \${HWND_BROADCAST}, i \${WM_WININICHANGE}, p 0, w "Environment", i \${SMTO_ABORTIFHUNG}, i 5000, p 0)'`,
    )
  })

  it('uses the SMTO_ABORTIFHUNG broadcast macro in both PATH install and uninstall functions', () => {
    const addFn = INSTALLER_NSH.match(/Function GenOfficeAddToUserPath[\s\S]*?FunctionEnd/)?.[0]
    const removeFn = INSTALLER_NSH.match(
      /Function un\.GenOfficeRemoveFromUserPath[\s\S]*?FunctionEnd/,
    )?.[0]
    expect(addFn).toBeDefined()
    expect(removeFn).toBeDefined()
    expect(addFn).toContain('!insertmacro GenOfficeBroadcastEnvironmentChange')
    expect(removeFn).toContain('!insertmacro GenOfficeBroadcastEnvironmentChange')
  })
})
