import { extname } from 'node:path'

/** Executable, script, shortcut, and launcher extensions that should not be launched via default app */
const PROGRAM_EXTENSIONS = new Set([
  // Windows executables, scripts, shortcuts, and installers
  '.exe',
  '.com',
  '.scr',
  '.msi',
  '.bat',
  '.cmd',
  '.ps1',
  '.vbs',
  '.vbe',
  '.js',
  '.jse',
  '.wsf',
  '.hta',
  '.lnk',
  '.url',
  '.reg',
  '.cpl',
  '.pif',
  '.gadget',
  '.msc',
  '.inf',
  '.ins',
  '.isp',
  // macOS applications, scripts, workflows, and packages
  '.app',
  '.command',
  '.action',
  '.workflow',
  '.scpt',
  '.applescript',
  '.terminal',
  '.pkg',
  '.mpkg',
  // Linux launchers, binaries, and shell scripts
  '.desktop',
  '.sh',
  '.bash',
  '.zsh',
  '.csh',
  '.ksh',
  '.bin',
  '.run',
  '.out',
  // Java archives
  '.jar',
])

export function isProgramFile(path: string): boolean {
  return PROGRAM_EXTENSIONS.has(extname(path).toLowerCase())
}

// what the system would run, install or mount rather than show
const PROGRAMS = new Set(
  (
    'app command tool sh bash zsh csh ksh fish terminal workflow action scpt scptd applescript osax ' +
    'pkg mpkg dmg jar py pyc rb pl php exe com bat cmd msi msp scr pif ps1 psm1 vb vbs vbe js jse ' +
    'wsf wsh hta cpl reg inf lnk url webloc inetloc fileloc desktop appimage run bin deb rpm ' +
    'pyw pyz jnlp chm hlp msc gadget scf wsc sct mst ins isp out xll ps1xml psd1 application ' +
    'appref-ms settingcontent-ms diagcab msix msixbundle appx appxbundle appinstaller iso img vhd vhdx ' +
    'rdp library-ms search-ms theme themepack msu wsb xbap vsto website accde mde ade adp ' +
    'xlam xla ppam iqy mobileconfig prefpane saver wdgt sparseimage sparsebundle shortcut'
  ).split(' '),
)

/** A file taken out of a document that the system would run when asked to open it */
export const opensAsProgram = (path: string): boolean =>
  PROGRAMS.has(extname(path).slice(1).toLowerCase())

const LINK_SOURCE_EXTENSIONS = new Set([
  '.docx',
  '.doc',
  '.dotx',
  '.rtf',
  '.txt',
  '.md',
  '.pdf',
  '.xlsx',
  '.xls',
  '.csv',
  '.pptx',
  '.ppt',
  '.odt',
  '.ods',
  '.odp',
  '.png',
  '.jpg',
  '.jpeg',
  '.gif',
])

/** A file a document's link may open in its default app; a document names the path, so anything else is only shown in its folder */
export function isOpenableLinkSource(path: string): boolean {
  return LINK_SOURCE_EXTENSIONS.has(extname(path).toLowerCase())
}
