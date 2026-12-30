import React, { useEffect, useRef, useState } from 'react'
import type { Lang } from '@genoffice/i18n'
import { endpointSupportsVision } from '@genoffice/ai-provider/browser'
import type { AiModelPickerBridge } from './AiModelPicker'
import { attachPicture, MAX_ATTACHED, pictureUrl, type AttachedPicture } from './attached-picture'
import { AI_PICTURE_LABELS } from './strings-ai-pictures'

export interface AttachedPicturesState {
  readonly pictures: readonly AttachedPicture[]
  /** how many pasted files are still being read: the message waits for them */
  readonly reading: number
  /** what to tell the user about them; empty when there is nothing to say */
  readonly notice: string
  /** the composer's onPasteFiles */
  paste(files: File[]): void
  remove(id: string): void
  /** the pictures for the message being sent, which leave the box with it */
  take(): readonly AttachedPicture[]
  /** back into an empty box, for a message that was stopped before its reply */
  putBack(pictures: readonly AttachedPicture[]): void
}

/** The pictures of the message being written. */
export function useAttachedPictures(
  bridge: Pick<AiModelPickerBridge, 'getSettings' | 'onSettingsChanged'>,
  lang: Lang,
): AttachedPicturesState {
  const labels = AI_PICTURE_LABELS[lang]
  const [pictures, setPictures] = useState<readonly AttachedPicture[]>([])
  const [reading, setReading] = useState(0)
  const [problem, setProblem] = useState('')
  const [seen, setSeen] = useState(true)
  const now = useRef(pictures)
  // bumped as the box is emptied: a picture still being read then belongs to no message
  const round = useRef(0)
  const set = (next: readonly AttachedPicture[]) => {
    now.current = next
    setPictures(next)
  }

  // said while the picture can still be taken out or another model chosen
  const attached = pictures.length > 0
  useEffect(() => {
    if (!attached) return
    let gone = false
    const check = () =>
      void bridge
        .getSettings()
        .then((settings) => {
          if (!gone) setSeen(endpointSupportsVision(settings))
        })
        .catch(() => {})
    check()
    const unsubscribe = bridge.onSettingsChanged?.(check)
    return () => {
      gone = true
      unsubscribe?.()
    }
  }, [bridge, attached])

  const paste = async (files: File[]) => {
    const started = round.current
    setProblem('')
    setReading((count) => count + files.length)
    const read = await Promise.allSettled(files.map(attachPicture))
    if (started !== round.current) return
    setReading((count) => count - files.length)
    const added = read.flatMap((result) => (result.status === 'fulfilled' ? [result.value] : []))
    const all = [...now.current, ...added]
    set(all.slice(0, MAX_ATTACHED))
    setProblem(
      [
        ...files
          .filter((_, index) => read[index]!.status === 'rejected')
          .map((file) => labels.unreadable.replace('{name}', () => file.name)),
        ...(all.length > MAX_ATTACHED
          ? [labels.tooMany.replace('{max}', String(MAX_ATTACHED))]
          : []),
      ].join(' '),
    )
  }

  return {
    pictures,
    reading,
    notice: problem || (attached && !seen ? labels.noVision : ''),
    paste: (files) => void paste(files),
    remove: (id) => {
      set(now.current.filter((picture) => picture.id !== id))
      setProblem('')
    },
    take: () => {
      const taken = now.current
      round.current += 1
      setReading(0)
      set([])
      setProblem('')
      return taken
    },
    putBack: (back) => {
      if (!now.current.length) set(back)
    },
  }
}

/** The pictures over the message being written, each with a button that takes it out. */
export function AttachedPictures({
  state: { pictures, reading, remove },
  lang,
}: {
  state: AttachedPicturesState
  lang: Lang
}): React.JSX.Element | null {
  if (!pictures.length && !reading) return null
  const label = AI_PICTURE_LABELS[lang].remove
  return (
    <div className="ai-pictures">
      {pictures.map((picture) => (
        <span key={picture.id} className="ai-picture" title={picture.name}>
          <img src={pictureUrl(picture)} alt={picture.name} />
          <button
            type="button"
            className="ai-picture-remove"
            data-tip={label}
            aria-label={label}
            onClick={() => remove(picture.id)}
          >
            <svg width="16" height="16" viewBox="0 0 32 32" aria-hidden>
              <path
                d="M24 9.4L22.6 8L16 14.6L9.4 8L8 9.4l6.6 6.6L8 22.6L9.4 24l6.6-6.6l6.6 6.6l1.4-1.4l-6.6-6.6L24 9.4z"
                fill="currentColor"
              />
            </svg>
          </button>
        </span>
      ))}
      {Array.from({ length: reading }, (_, index) => (
        <span key={index} className="ai-picture ai-picture-reading" />
      ))}
    </div>
  )
}

/** What is to be said about the pasted pictures, over the message box. */
export function AttachedPicturesNotice({
  state: { notice },
}: {
  state: AttachedPicturesState
}): React.JSX.Element | null {
  if (!notice) return null
  return (
    <div className="ai-pictures-notice" role="status" dir="auto">
      {notice}
    </div>
  )
}

/** The pictures a sent message carried, above its text. */
export function SentPictures({
  pictures,
}: {
  pictures?: readonly AttachedPicture[] | undefined
}): React.JSX.Element | null {
  if (!pictures?.length) return null
  return (
    <div className="ai-pictures-sent">
      {pictures.map((picture) => (
        <img key={picture.id} src={pictureUrl(picture)} alt={picture.name} title={picture.name} />
      ))}
    </div>
  )
}
