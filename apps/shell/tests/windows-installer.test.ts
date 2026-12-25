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

  // genoffice#3324: the old version must outlive a failed or interrupted update
  describe('silent update keeps the old version until the new one is complete', () => {
    const macro = (name: string): string => {
      const body = INSTALLER_NSH.match(new RegExp(`!macro ${name}\\b[\\s\\S]*?!macroend`))?.[0]
      expect(body, name).toBeDefined()
      return body!
    }

    it('redirects only a silent update of an existing install, from the app-running hook', () => {
      expect(macro('customCheckAppRunning')).toContain('!insertmacro GenOfficeBeginStagedUpdate')
      const begin = macro('GenOfficeBeginStagedUpdate')
      expect(begin).toContain('${andIf} ${isUpdated}')
      expect(begin).toContain('${andIf} ${Silent}')
      expect(begin).toContain('${andIf} ${FileExists} "$INSTDIR\\${APP_EXECUTABLE_FILENAME}"')
      expect(begin).toContain('StrCpy $INSTDIR "$INSTDIR${GENOFFICE_STAGING_SUFFIX}"')
    })

    it('hides the old uninstaller from the template and puts it back straight after', () => {
      expect(macro('GenOfficeBeginStagedUpdate')).toContain(
        'DeleteRegValue SHELL_CONTEXT "${UNINSTALL_REGISTRY_KEY}" UninstallString',
      )
      const check = macro('customUnInstallCheck')
      expect(check).toContain(
        'WriteRegStr SHELL_CONTEXT "${UNINSTALL_REGISTRY_KEY}" UninstallString "$genofficeOldUninstall"',
      )
      // defining the macro replaces the template's own failure check
      expect(check).toContain('$(uninstallFailed)')
      expect(check).toContain('Quit')
    })

    it('swaps with two renames, the old version first, and undoes the first when the second fails', () => {
      const finish = macro('GenOfficeFinishStagedUpdate')
      const retire = finish.indexOf(
        'Rename "$genofficeStagedFrom" "$genofficeStagedFrom${GENOFFICE_RETIRED_SUFFIX}"',
      )
      const promote = finish.indexOf(
        'Rename "$genofficeStagedFrom${GENOFFICE_STAGING_SUFFIX}" "$genofficeStagedFrom"',
      )
      const undo = finish.indexOf(
        'Rename "$genofficeStagedFrom${GENOFFICE_RETIRED_SUFFIX}" "$genofficeStagedFrom"',
      )
      expect(retire).toBeGreaterThan(-1)
      expect(promote).toBeGreaterThan(retire)
      expect(undo).toBeGreaterThan(promote)
      // nothing is swapped in unless the staged copy is whole
      expect(finish.indexOf('resources\\app.asar')).toBeLessThan(retire)
    })

    it('finishes the swap before the rest of customInstall uses $INSTDIR', () => {
      const install = macro('customInstall')
      expect(install.indexOf('GenOfficeFinishStagedUpdate')).toBeLessThan(
        install.indexOf('$INSTDIR\\resources\\cli'),
      )
    })

    it('puts back an app left under the retired name by an interrupted swap', () => {
      expect(macro('customInit')).toContain(
        'Rename "$INSTDIR${GENOFFICE_RETIRED_SUFFIX}" "$INSTDIR"',
      )
    })
  })

  // genoffice#3199: a choice stored as Applications\<exe> shows the app icon for every file type
  describe('file types chosen by browsing to the exe keep their own icon', () => {
    const macro = (name: string): string =>
      INSTALLER_NSH.match(new RegExp(`!macro ${name}\\b[\\s\\S]*?!macroend`))?.[0] ?? ''

    it('registers under Default apps every extension whose default class opens this install', () => {
      const register = macro('GenOfficeRegisterDefaultApp')
      expect(register).toContain(
        'WriteRegStr SHELL_CONTEXT "Software\\RegisteredApplications" "${PRODUCT_NAME}" "${GENOFFICE_CAPABILITIES}"',
      )
      // electron-builder writes the path unquoted; a quoted one is ours as well
      expect(register).toContain(
        `StrCmp $R4 '$INSTDIR\\\${APP_EXECUTABLE_FILENAME} "%1"' genofficeClassOurs`,
      )
      expect(register).toContain(
        `StrCmp $R4 '"$INSTDIR\\\${APP_EXECUTABLE_FILENAME}" "%1"' 0 genofficeClassLoop`,
      )
      expect(register).toContain(
        'WriteRegStr SHELL_CONTEXT "${GENOFFICE_CAPABILITIES}\\FileAssociations" "$R1" "$R3"',
      )
      // entries of a type dropped by a newer version do not linger
      expect(
        register.indexOf('DeleteRegKey SHELL_CONTEXT "${GENOFFICE_CAPABILITIES}"'),
      ).toBeLessThan(register.indexOf('WriteRegStr'))
    })

    it('drops only a choice that names the type-less class of our own exe', () => {
      const drop = macro('GenOfficeDropGenericChoice')
      const deletes = drop.match(/DeleteRegKey[^\n]*/g) ?? []
      expect(deletes).toHaveLength(3)
      expect(drop.match(/== "Applications\\\$\{APP_EXECUTABLE_FILENAME\}"/g)).toHaveLength(2)
      // a user who would fall back to another app keeps the choice they made
      expect(drop).toContain('ReadRegStr $R5 HKLM "Software\\Classes\\${EXT}" ""')
      expect(drop).toContain('ReadRegStr $R5 HKU "${USER_KEY}\\Software\\Classes\\${EXT}" ""')
      expect(drop.indexOf('StrCpy $R6 "-"')).toBeLessThan(drop.indexOf('DeleteRegKey'))
      // a newer choice of another app wins over a stale generic one
      expect(drop).toContain('${ElseIf} $R6 == ""')
    })

    it('repairs after the document types are registered, on install and on update', () => {
      const install = macro('customInstall')
      expect(install.indexOf('GenOfficeFinishStagedUpdate')).toBeLessThan(
        install.indexOf('GenOfficeRegisterDefaultApp'),
      )
      expect(install.indexOf('GenOfficeRegisterDefaultApp')).toBeLessThan(
        install.indexOf('UPDATEFILEASSOC'),
      )
      expect(macro('GenOfficeRegisterDefaultApp')).toContain(
        '!insertmacro GenOfficeDropGenericChoice "$R9" "$R1" "$R3"',
      )
      // an elevated all-users install runs as another account than the signed-in user
      expect(macro('GenOfficeRegisterDefaultApp')).toContain('EnumRegKey $R9 HKU "" $R8')
    })

    it('uninstall takes the Default apps entry away and leaves user choices alone', () => {
      const unregister = macro('GenOfficeUnregisterDefaultApp')
      // the uninstaller an update runs must not strip what the still-installed app relies on
      expect(macro('customUnInstall')).toMatch(
        /\$\{IfNot\} \$\{isUpdated\}\s+!insertmacro GenOfficeUnregisterDefaultApp\s+\$\{EndIf\}/,
      )
      expect(unregister).toContain(
        'DeleteRegValue SHELL_CONTEXT "Software\\RegisteredApplications" "${PRODUCT_NAME}"',
      )
      expect(unregister).not.toContain('UserChoice')
      // an extension default left naming a deleted class hides the machine's own default
      const release = unregister.indexOf('DeleteRegValue SHELL_CONTEXT "Software\\Classes\\$R1" ""')
      expect(unregister).toContain('StrCmp $R3 $R2 0 genofficeReleaseLoop')
      expect(release).toBeGreaterThan(-1)
      expect(release).toBeLessThan(
        unregister.indexOf('DeleteRegKey SHELL_CONTEXT "${GENOFFICE_CAPABILITIES}"'),
      )
    })
  })
})
