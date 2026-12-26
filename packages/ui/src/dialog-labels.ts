/** A dialog label as shown beside its field: some strings end in a colon, the dialogs show none */
export const fieldLabel = (text: string): string => text.replace(/\s*[:：]\s*$/, '')

/** A menu label as a dialog's title: the dots say that the item opens a dialog, the title shows none */
export const dialogTitle = (text: string): string => text.replace(/\s*(?:\u2026|\.{3})$/, '')
