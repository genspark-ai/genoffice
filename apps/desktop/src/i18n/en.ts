/** The desktop shell's own strings (the editors carry theirs). */
export const strings = {
  // the home window
  homeTitle: 'OfficeFoundry',
  homeNew: 'New',
  homeWord: 'Word document',
  homeExcel: 'Excel workbook',
  homePowerPoint: 'PowerPoint presentation',
  homeOpen: 'Open…',
  homeRecent: 'Recent',
  homeNoRecent: 'Documents you open or save appear here.',

  // dialogs
  unsavedTitle: 'Close without saving?',
  unsavedDetail: 'Changes you made since you last saved will be lost.',
  closeAnyway: 'Close without saving',
  keepEditing: 'Keep editing',
  cannotOpenTitle: 'This file cannot be opened',
  cannotOpenDetail: (name: string) =>
    `${name} is not a document Word, Excel or PowerPoint here can open.`,
  documents: 'Documents',
  allFiles: 'All files',
  allDocuments: 'All documents',
  wordDocuments: 'Word documents',
  workbooks: 'Spreadsheets',
  presentations: 'Presentations',

  // the macOS menu
  menuFile: 'File',
  menuEdit: 'Edit',
  menuView: 'View',
  newWord: 'New Word Document',
  newWorkbook: 'New Excel Workbook',
  newPresentation: 'New PowerPoint Presentation',
  openEllipsis: 'Open…',
  openRecent: 'Open Recent',
  noRecent: 'No recent documents',
  home: 'Home',
}
