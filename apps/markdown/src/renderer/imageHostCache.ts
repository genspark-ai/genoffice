// The paste path needs to know whether an image host takes the picture, but
// must not ask the main process on every paste; the dialog refreshes the cache
// on save so the next paste follows the new configuration at once. A failed
// read keeps the cache unset and retries on the next paste (the dialog is the
// only writer). That one fact is all that is kept: the host's key has no
// business staying in the renderer's memory.
let ready: boolean | null = null

/** whether a paste goes to the image host first: one is configured, and its key can be read */
export async function imageHostReady(): Promise<boolean> {
  if (ready !== null) return ready
  try {
    ready = (await window.markdownApi.getImageHost()).usable === true
    return ready
  } catch {
    return false
  }
}

export function setImageHostReady(next: boolean): void {
  ready = next
}
