/**
 * The platform's command modifier: ⌘ on the Mac, Ctrl on Windows and Linux.
 *
 * Treating either key as the command key on every platform takes Control
 * away from the Mac's text system, which the editors' text fields and
 * documents rely on (⌃A / ⌃E line start and end, ⌃K delete to the end of the
 * line, ⌃F / ⌃B / ⌃N / ⌃P cursor moves, ⌃O, ⌃T), and makes the Windows or
 * Super key act as Ctrl elsewhere. A chord Office itself puts on the Mac's
 * Control key (Word's ⌃H Replace, Excel's ⌃Space) is tested on its own.
 */
export const IS_MAC_PLATFORM = typeof navigator !== 'undefined' && /mac/i.test(navigator.platform)

export function isCommandKey(
  event: { readonly metaKey: boolean; readonly ctrlKey: boolean },
  mac: boolean = IS_MAC_PLATFORM,
): boolean {
  return mac ? event.metaKey : event.ctrlKey && !event.metaKey
}
