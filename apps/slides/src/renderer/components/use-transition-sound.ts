import { useEffect, useRef, type MutableRefObject } from 'react'
import type { ShowTiming } from '../../shared/ipc'
import { transitionSoundAction } from '../slideshow-utils'

/**
 * Transition sound of a show: starts with the slide change and runs on over later
 * slides until another sound, a Stop Previous Sound or the end of the show.
 */
export function useTransitionSound(
  curIdx: number | undefined,
  timings: ShowTiming[] | null,
  navModeRef: MutableRefObject<'fresh' | 'all'>,
  lap: number,
  ended: boolean,
): void {
  const soundRef = useRef<HTMLAudioElement | null>(null)
  useEffect(() => {
    const sound = curIdx == null ? undefined : timings?.[curIdx]?.sound
    const action = transitionSoundAction(sound, navModeRef.current)
    if (action === 'keep' || curIdx == null) return
    soundRef.current?.pause()
    soundRef.current = null
    if (action === 'stop') return
    let stale = false
    void window.slidesApi.getTransitionSoundUrl(curIdx).then((url) => {
      if (stale || !url) return
      const audio = new Audio(url)
      audio.loop = sound?.kind === 'file' && sound.loop
      soundRef.current = audio
      void audio.play().catch(() => {})
    })
    return () => {
      stale = true
    }
  }, [curIdx, timings, lap])
  useEffect(() => () => soundRef.current?.pause(), [])
  useEffect(() => {
    if (!ended) return
    soundRef.current?.pause()
    soundRef.current = null
  }, [ended])
}
