import '@genoffice/ui/tokens.css'
import {
  VOICE_SAMPLE_RATE,
  type VoiceConfirm,
  type VoiceEvent,
  type VoiceFile,
  type VoiceFileRejection,
  type VoiceSpeechPart,
  type VoiceSpeechReport,
  type VoiceWindowApi,
} from '../../../shared/voice-api'
import { isLang, type Lang } from '@genoffice/i18n'
import { applyDocumentLang, voiceUiStrings, windowLang } from './i18n/strings-voice-ui'
import {
  type SpeechDecoder,
  createSpeechDecoder,
  createStretcher,
  stretchMs,
} from './speech-decoder'
import { type SpeechScorer, loadSpeechScorer } from './speech-model'
import { createVad, toPcm16 } from './vad'

const api = (window as unknown as { genofficeVoice: VoiceWindowApi }).genofficeVoice

const el = <T extends HTMLElement>(id: string): T => document.getElementById(id) as T
const mic = el<HTMLButtonElement>('mic')
const stateLine = el('state')
const docLine = el('doc')
const hint = el('hint')
const level = el('level')
const log = el('log')
const form = el<HTMLFormElement>('form')
const textInput = el<HTMLInputElement>('text')
const deviceSelect = el<HTMLSelectElement>('device')
const filesRow = el('files')
const attachButton = el<HTMLButtonElement>('attach')
const confirmCard = el('confirm')
const confirmText = el('confirm-text')
const DEVICE_KEY = 'voice.micDeviceId'

type Phase = 'idle' | 'transcribing' | 'thinking'
let phase: Phase = 'idle'
let listening = false
let starting = false
let speaking = false
let audio: { context: AudioContext; streams: MediaStream[] } | null = null

let strings = voiceUiStrings(windowLang())

function applyLanguage(lang: Lang): void {
  strings = voiceUiStrings(lang)
  applyDocumentLang(lang)
  document.title = strings.windowTitle
  textInput.placeholder = strings.placeholder
  el('send').textContent = strings.send
  attachButton.title = attachButton.ariaLabel = strings.attach
  for (const remove of filesRow.querySelectorAll('button')) {
    remove.title = remove.ariaLabel = strings.removeFile
  }
  el('stop').textContent = strings.stop
  el('clear').textContent = strings.clear
  el('settings').title = el('settings').ariaLabel = strings.openSettings
  el('confirm-yes').textContent = strings.confirmYes
  el('confirm-no').textContent = strings.confirmNo
  if (asking) confirmText.textContent = confirmQuestion(asking)
}

// the action waiting for the user's go-ahead, if any
let asking: VoiceConfirm | null = null

const CONFIRM_KEYS = {
  press: 'confirmPress',
  keys: 'confirmKeys',
  enter: 'confirmEnter',
  password: 'confirmPassword',
  passwordEnter: 'confirmPasswordEnter',
  drop: 'confirmDrop',
  drag: 'confirmDrag',
} as const

function confirmQuestion(ask: VoiceConfirm): string {
  // a label is one line of a button: a long or many-lined one would bury the question
  const label = ask.label.replace(/\s+/g, ' ').trim().slice(0, 80)
  // one pass, and by function: a label is another application's text and may hold "{app}" or "$&"
  return strings[CONFIRM_KEYS[ask.kind]].replace(/\{(label|app)\}/g, (_all, key: string) =>
    key === 'label' ? label : ask.app,
  )
}

function showConfirm(ask: VoiceConfirm | null): void {
  asking = ask
  confirmCard.hidden = !ask
  if (ask) confirmText.textContent = confirmQuestion(ask)
}

function answerConfirm(yes: boolean): void {
  if (!asking) return
  api.confirm(asking.id, yes)
  showConfirm(null)
  // the question is answered: reading the rest of it aloud would talk over what happens next
  hush()
}

function renderState(): void {
  mic.dataset.on = String(listening)
  mic.dataset.speaking = String(speaking)
  mic.ariaPressed = String(listening)
  mic.title = mic.ariaLabel = listening ? strings.micTurnOff : strings.micTurnOn
  level.dataset.speaking = String(speaking)
  stateLine.textContent =
    phase === 'thinking'
      ? strings.thinking
      : phase === 'transcribing'
        ? strings.transcribing
        : !listening
          ? strings.micOffState
          : speaking
            ? strings.hearing
            : replying()
              ? strings.replying
              : strings.listening
}

function addLine(kind: 'heard' | 'reply' | 'error' | 'note', text: string): void {
  const line = document.createElement('div')
  line.className = `line ${kind}`
  line.textContent = text
  log.append(line)
  while (log.childElementCount > 60) log.firstElementChild?.remove()
  log.scrollTop = log.scrollHeight
}

function renderFiles(files: VoiceFile[]): void {
  filesRow.hidden = files.length === 0
  filesRow.replaceChildren(
    ...files.map((file) => {
      const chip = document.createElement('div')
      chip.className = 'file'
      chip.title = file.name
      if (file.thumb) {
        const thumb = document.createElement('img')
        thumb.src = file.thumb
        thumb.alt = ''
        chip.append(thumb)
      }
      const name = document.createElement('span')
      name.textContent = file.name
      const remove = document.createElement('button')
      remove.type = 'button'
      remove.textContent = '\u00d7'
      remove.title = remove.ariaLabel = strings.removeFile
      remove.addEventListener('click', () => api.detach(file.path))
      chip.append(name, remove)
      return chip
    }),
  )
}

function showRejected(rejected: VoiceFileRejection[]): void {
  const reasons = { type: strings.fileType, size: strings.fileSize, count: strings.fileCount }
  for (const { name, reason } of rejected) {
    addLine('error', reasons[reason].replace('{name}', name))
  }
}

function attachFiles(files: File[]): void {
  if (files.length) void api.attach(files).then(showRejected)
}

async function refreshStatus(): Promise<void> {
  const status = await api.status()
  docLine.textContent = status.document?.title ?? strings.noDocument
  const first = status.notReady[0]
  hint.textContent = first ? strings[`${first}NotReady`] : ''
}

// Spoken only while the microphone is on: a typed command gets a typed answer. Replies play through this
// window's own audio output, which is what the microphone's echo canceller subtracts.
let deafUntil = 0
let player: AudioContext | null = null
let playing: AudioBufferSourceNode[] = []
// A reply whose audio is still arriving is not over when what has arrived runs out.
let midReply = false
const replying = (): boolean => playing.length > 0 || midReply
let playUntil = 0
let playGen = 0
let spokenChain: Promise<void> = Promise.resolve()
// A reply is paused the moment speech starts, so the rest of the sentence is recorded without it;
// it goes on when nothing was said after all and is dropped when something was.
let held = false
// utterances with the recognizer, by id: what they say decides whether a reply arriving now is still wanted
const recognizing = new Set<string>()

// what the detector made of the last frame, for the log of a reply it stops
let lastSpeech: number | undefined
let lastLevel = 0
interface Playback {
  report: VoiceSpeechReport
  startedAt?: number
  last?: AudioBufferSourceNode
  heldSince?: number
}
const playbacks = new Set<Playback>()

function hold(): void {
  if (!replying()) return
  if (!held) {
    held = true
    mic.dataset.held = 'true'
    void player?.suspend()
  }
  // a reply that starts while another is held is held with it
  for (const playback of playbacks) {
    if (playback.startedAt === undefined || playback.heldSince !== undefined || !player) continue
    playback.heldSince = performance.now()
    playback.report.pauses.push({
      atMs: Math.max(0, (player.currentTime - playback.startedAt) * 1000),
      by: speaking ? 'speaking' : 'recognizing',
      ...(lastSpeech === undefined ? {} : { score: lastSpeech }),
      level: lastLevel,
    })
  }
}

function release(): void {
  if (!held) return
  held = false
  mic.dataset.held = 'false'
  for (const playback of playbacks) {
    const pause = playback.report.pauses.at(-1)
    if (pause && playback.heldSince !== undefined)
      pause.forMs = performance.now() - playback.heldSince
    playback.heldSince = undefined
  }
  void player?.resume()
}

/** A held reply goes on only once nobody is talking and nothing said is still undecided. */
function resume(): void {
  if (!speaking && recognizing.size === 0) release()
}

function renderReplying(): void {
  mic.dataset.replying = String(replying())
  renderState()
}

function setPlaying(next: AudioBufferSourceNode[]): void {
  playing = next
  renderReplying()
}

function setMidReply(next: boolean): void {
  if (midReply === next) return
  midReply = next
  renderReplying()
}

function hush(): void {
  playGen++
  release()
  for (const source of playing) source.stop()
  setPlaying([])
  playUntil = 0
  speechSynthesis.cancel()
  // a dropped reply still waiting for its audio would keep the next one waiting behind it
  for (const reply of spoken.values()) reply.wake()
}

function sayWithSystemVoice(text: string): void {
  const utterance = new SpeechSynthesisUtterance(text)
  utterance.lang = /[\u4e00-\u9fff]/.test(text) ? 'zh-CN' : 'en-US'
  utterance.rate = 1.15
  // not cancellable as echo: stay deaf while it speaks and for the room's echo after
  utterance.onend = utterance.onerror = () => (deafUntil = performance.now() + 400)
  speechSynthesis.speak(utterance)
}

interface SpokenReply {
  parts: VoiceSpeechPart[]
  /** what the service could not say; undefined while it is still sending */
  left?: string
  wake: () => void
}
const spoken = new Map<string, SpokenReply>()
let spokenCount = 0

/** Stretches of PCM join without a click only when the output runs at their own rate. */
function playerAt(sampleRate?: number): AudioContext {
  if (player && sampleRate && player.sampleRate !== sampleRate && !playing.length) {
    void player.close()
    player = null
    playUntil = 0
  }
  return (player ??= new AudioContext(sampleRate ? { sampleRate } : undefined))
}

function pcmBuffer(context: AudioContext, samples: Float32Array, sampleRate: number): AudioBuffer {
  const buffer = context.createBuffer(1, samples.length, sampleRate)
  buffer.getChannelData(0).set(samples)
  return buffer
}

const queuedMs = (): number => (player ? Math.max(0, playUntil - player.currentTime) * 1000 : 0)

function finish(playback: Playback, dropped: boolean): void {
  if (!playbacks.delete(playback)) return
  const { report } = playback
  report.ended = dropped ? 'dropped' : report.audioMs ? 'played' : 'no-audio'
  api.spoke(report)
}

function say(raw: string): void {
  const text = raw
    .replace(/\(\d+ \/ \d+\)/g, '')
    .replace(/[*#`>|]|^\s*-\s/gm, '')
    .trim()
  if (!listening || !text) return
  const gen = playGen
  const id = String(++spokenCount)
  const reply: SpokenReply = { parts: [], wake: () => {} }
  spoken.set(id, reply)
  const asked = performance.now()
  const playback: Playback = {
    report: {
      chars: text.length,
      detector: mic.dataset.detector === 'model' ? 'model' : 'level',
      audioMs: 0,
      gaps: 0,
      gapMs: 0,
      pauses: [],
      ended: 'no-audio',
    },
  }
  const current = (): boolean => gen === playGen && listening
  const queue = (buffer: AudioBuffer): void => {
    setMidReply(true)
    playback.report.firstAudioMs ??= performance.now() - asked
    play(buffer, playback)
  }
  let decoder: SpeechDecoder | null = null
  const stretcher = createStretcher(
    // a reply's own start does not lean on what another left in the queue
    () => stretchMs(playback.startedAt === undefined ? 0 : queuedMs()),
    (samples, sampleRate) => {
      if (current()) queue(pcmBuffer(playerAt(sampleRate), samples, sampleRate))
    },
  )
  api.speech(id, text)
  // replies play in order, each stretch as it arrives
  spokenChain = spokenChain.then(async () => {
    playbacks.add(playback)
    try {
      for (;;) {
        if (!current()) return
        const part = reply.parts.shift()
        if (part && 'mp3' in part) {
          playback.report.format = 'mp3'
          decoder ??= createSpeechDecoder(stretcher.add)
          decoder.push(part.mp3)
        } else if (part && 'pcm' in part) {
          playback.report.format = 'pcm'
          const samples = Float32Array.from(new Int16Array(part.pcm), (sample) => sample / 32768)
          stretcher.add(samples, part.sampleRate)
        } else if (part) {
          playback.report.format = 'file'
          const buffer = await playerAt()
            .decodeAudioData(part.audio)
            .catch(() => null)
          if (!current()) return
          if (buffer) queue(buffer)
        } else if (reply.left === undefined) {
          await new Promise<void>((resolve) => (reply.wake = resolve))
        } else {
          await decoder?.end()
          stretcher.flush()
          if (current() && reply.left) sayWithSystemVoice(reply.left)
          return
        }
      }
    } finally {
      decoder?.close()
      spoken.delete(id)
      setMidReply(false)
      // the log is of the reply as it was heard: it waits for the audio to play out
      const { last } = playback
      if (current() && last && playing.includes(last))
        last.addEventListener('ended', () => finish(playback, gen !== playGen))
      else finish(playback, !current())
    }
  })
}

function play(buffer: AudioBuffer, playback: Playback): void {
  if (!player) return
  const source = player.createBufferSource()
  source.buffer = buffer
  source.connect(player.destination)
  const at = Math.max(player.currentTime, playUntil)
  const { report } = playback
  if (playback.startedAt === undefined) playback.startedAt = at
  else if (at > playUntil + 0.005) {
    report.gaps++
    report.gapMs += (at - playUntil) * 1000
  }
  report.audioMs += buffer.duration * 1000
  playback.last = source
  source.start(at)
  playUntil = at + buffer.duration
  setPlaying([...playing, source])
  // the user is talking, or has just spoken, when the reply arrives: it waits, as one they talk over does
  if (speaking || recognizing.size > 0) hold()
  source.onended = () => setPlaying(playing.filter((other) => other !== source))
}

let partial: HTMLElement | null = null

function showPartial(text: string): void {
  if (!text) {
    partial?.remove()
    partial = null
    return
  }
  if (!partial) {
    partial = document.createElement('div')
    partial.className = 'line heard partial'
  }
  partial.textContent = text
  log.append(partial)
  log.scrollTop = log.scrollHeight
}

function seconds(ms: number): string {
  return `${(ms / 1000).toFixed(1)}s`
}

function onEvent(event: VoiceEvent): void {
  switch (event.type) {
    case 'state':
      phase = event.state
      if (event.state === 'idle') void refreshStatus()
      break
    case 'partial':
      showPartial(event.text)
      break
    case 'heard':
      hush()
      showPartial('')
      addLine('heard', event.files ? `${event.text} [${event.files.join(', ')}]` : event.text)
      break
    case 'files':
      renderFiles(event.files)
      break
    case 'ignored':
      showPartial('')
      if (event.reason === 'stop') {
        hush()
        addLine('note', strings.stopped)
      } else resume()
      break
    case 'settled':
      recognizing.delete(event.id)
      resume()
      break
    case 'speech': {
      const reply = spoken.get(event.id)
      reply?.parts.push(event)
      reply?.wake()
      break
    }
    case 'spoken': {
      const reply = spoken.get(event.id)
      if (reply) reply.left = event.left
      reply?.wake()
      break
    }
    case 'reply': {
      const text =
        event.text ||
        (event.unfinished ? strings.unfinished : event.mutated ? strings.done : strings.nothingDone)
      addLine('reply', `${text} (${seconds(event.totalMs)})`)
      if (!event.quiet) say(text)
      break
    }
    case 'note':
      addLine('reply', event.text)
      say(event.text)
      break
    case 'confirm': {
      const { type: _type, ...ask } = event
      showConfirm(ask)
      say(confirmQuestion(ask))
      break
    }
    case 'confirmed':
      if (asking?.id === event.id) showConfirm(null)
      break
    case 'error':
      showPartial('')
      resume()
      addLine('error', event.message)
      break
  }
  renderState()
}

function openMic(deviceId: string | null, echoCancellation = false): Promise<MediaStream> {
  return navigator.mediaDevices.getUserMedia({
    audio: {
      channelCount: 1,
      // recognition gets the raw signal: every stage of the call-style processing costs it accuracy
      echoCancellation,
      noiseSuppression: false,
      autoGainControl: false,
      ...(deviceId ? { deviceId: { ideal: deviceId } } : {}),
    },
  })
}

const openProcessedMic = (deviceId: string | null): Promise<MediaStream> =>
  navigator.mediaDevices.getUserMedia({
    audio: deviceId ? { deviceId: { ideal: deviceId } } : true,
  })

// some Windows drivers open the raw capture and then deliver nothing but zeros
let rawIsSilent = false
let captureIsRaw = false

/** The raw capture, or the processed one where a driver refuses the raw one or gives no sound through it. */
async function openRecognitionMic(deviceId: string | null): Promise<MediaStream> {
  captureIsRaw = !rawIsSilent
  if (rawIsSilent) return openProcessedMic(deviceId)
  try {
    return await openMic(deviceId)
  } catch (error) {
    captureIsRaw = false
    const name = error instanceof DOMException ? error.name : ''
    if (name === 'NotAllowedError' || name === 'NotFoundError') throw error
    console.warn('voice: raw microphone capture failed, opening the processed one', error)
    return openProcessedMic(deviceId)
  }
}

// until the speech model is loaded, and where it cannot be, the detector goes by level
let scorer: SpeechScorer | null = null
let scorerAsked = false

function loadScorer(): void {
  if (scorerAsked) return
  scorerAsked = true
  mic.dataset.detector = 'level'
  loadSpeechScorer(VOICE_SAMPLE_RATE).then(
    (loaded) => {
      scorer = loaded
      mic.dataset.detector = 'model'
    },
    (error: unknown) => console.warn('voice: no speech model, detecting speech by level', error),
  )
}

const SOUND_CHECK_MS = 3000
// below one step of a 16-bit sample: no microphone that is on is this quiet
const SILENCE = 1e-5
let soundCheck = 0

/** Fills the picker; resolves the device to switch to when `stream` is not on the preferred one. */
async function listMics(stream: MediaStream): Promise<string | null> {
  const mics = (await navigator.mediaDevices.enumerateDevices()).filter(
    (device) =>
      device.kind === 'audioinput' &&
      device.deviceId !== 'default' &&
      device.deviceId !== 'communications',
  )
  const current = stream.getAudioTracks()[0]?.getSettings().deviceId ?? ''
  const saved = localStorage.getItem(DEVICE_KEY)
  // a headset microphone runs over the narrow-band call link, which the recognizer mishears
  const builtIn = mics.find((device) => /built-in|macbook|internal/i.test(device.label))
  const preferred =
    mics.find((device) => device.deviceId === saved)?.deviceId ?? builtIn?.deviceId ?? current
  deviceSelect.replaceChildren(
    ...mics.map((device) => new Option(device.label || strings.microphone, device.deviceId)),
  )
  deviceSelect.value = preferred
  deviceSelect.hidden = mics.length < 2
  return preferred && preferred !== current ? preferred : null
}

const ON_WINDOWS = navigator.userAgent.includes('Windows')

function micFailure(error: unknown): string {
  const name = error instanceof DOMException ? error.name : ''
  if (name === 'NotFoundError' || name === 'OverconstrainedError') return strings.micMissing
  if (name === 'NotReadableError' || name === 'AbortError') return strings.micBusy
  return ON_WINDOWS ? strings.micBlockedWindows : strings.micDenied
}

async function startListening(): Promise<void> {
  if (!(await api.micAccess())) {
    addLine('error', ON_WINDOWS ? strings.micBlockedWindows : strings.micDenied)
    return
  }
  let stream: MediaStream
  try {
    stream = await openRecognitionMic(localStorage.getItem(DEVICE_KEY))
    const wanted = await listMics(stream)
    if (wanted) {
      stream.getTracks().forEach((track) => track.stop())
      stream = await openRecognitionMic(wanted)
    }
  } catch (error) {
    const detail = error instanceof Error ? ` (${error.name}: ${error.message})` : ''
    addLine('error', micFailure(error) + detail)
    return
  }
  const track = stream.getAudioTracks()[0]
  addLine('note', track?.label ?? '')
  const context = new AudioContext({ sampleRate: VOICE_SAMPLE_RATE })
  void context.resume()
  let frames = 0
  let peak = 0
  window.clearTimeout(soundCheck)
  soundCheck = window.setTimeout(() => {
    if (audio?.context !== context || peak >= SILENCE) return
    if (frames > 0 && captureIsRaw) {
      rawIsSilent = true
      stopListening()
      begin()
      return
    }
    const detail = `${frames} frames, audio ${context.state}, track ${track?.readyState ?? 'none'}${track?.muted ? ' muted' : ''}${captureIsRaw ? '' : ', processed'}`
    addLine('error', `${strings.micSilent} (${detail})`)
  }, SOUND_CHECK_MS)
  // A second, echo-cancelled capture of the same microphone only tells whether somebody talks over a reply.
  const deviceId = stream.getAudioTracks()[0]?.getSettings().deviceId ?? null
  const cancelled = await openMic(deviceId, true).catch(() => null)
  const merger = context.createChannelMerger(2)
  context.createMediaStreamSource(stream).connect(merger, 0, 0)
  if (cancelled) context.createMediaStreamSource(cancelled).connect(merger, 0, 1)
  // 1024 frames at 16 kHz = 64 ms, fine-grained enough for the start/end timing
  const node = context.createScriptProcessor(1024, 2, 1)
  const vad = createVad({ sampleRate: context.sampleRate })
  loadScorer()
  scorer?.reset()
  const heard = async (frame: Float32Array, processed: boolean): Promise<void> => {
    let speech: number | undefined
    try {
      speech = await scorer?.(frame)
    } catch (error) {
      console.warn('voice: the speech model failed, detecting speech by level', error)
      scorer = null
      mic.dataset.detector = 'level'
    }
    if (audio?.context !== context) return
    const result = vad(frame, speech, processed)
    lastSpeech = speech
    lastLevel = result.level
    // starting again drops what was sent of the utterance so far
    if (result.restarted) api.utteranceStart(toPcm16(result.restarted))
    else if (result.started) api.utteranceStart(toPcm16(result.started))
    else if (speaking) api.utteranceFrame(toPcm16(frame))
    if (result.paused) api.utterancePause()
    if (result.resumed) api.utteranceResume()
    if (speaking && !result.speaking && !result.utterance) api.utteranceCancel()
    level.style.width = `${Math.min(100, Math.sqrt(result.level) * 500)}%`
    if (result.speaking !== speaking) {
      speaking = result.speaking
      if (speaking) hold()
      else if (!result.utterance) resume()
      renderState()
    }
    if (result.utterance) {
      const id = crypto.randomUUID()
      recognizing.add(id)
      api.utterance(toPcm16(result.utterance), id, result.silentMs)
    }
  }
  // the model answers after the next frame may have arrived: frames are taken in the order they came
  let inOrder: Promise<void> = Promise.resolve()
  node.onaudioprocess = (event) => {
    const input = event.inputBuffer.getChannelData(0)
    frames++
    if (peak < SILENCE) for (const sample of input) peak = Math.max(peak, Math.abs(sample))
    const audible = replying() && !held
    // without the echo-cancelled capture nothing can be heard over a reply, but a pause in one is quiet
    const deaf =
      speechSynthesis.speaking ||
      performance.now() < deafUntil ||
      (playing.length > 0 && !held && !cancelled)
    // over a reply the raw microphone carries the reply itself: listen to the echo-cancelled one
    const processed = !deaf && audible && Boolean(cancelled)
    const frame = deaf
      ? new Float32Array(input.length)
      : (processed ? event.inputBuffer.getChannelData(1) : input).slice()
    inOrder = inOrder.then(() => heard(frame, processed))
  }
  merger.connect(node)
  node.connect(context.destination)
  audio = { context, streams: cancelled ? [stream, cancelled] : [stream] }
  listening = true
  renderState()
}

function stopListening(): void {
  window.clearTimeout(soundCheck)
  hush()
  audio?.streams.forEach((stream) => stream.getTracks().forEach((track) => track.stop()))
  void audio?.context.close()
  audio = null
  listening = false
  // the main process is still waiting for the end of a sentence that will not come
  if (speaking) api.utteranceCancel()
  speaking = false
  recognizing.clear()
  level.style.width = '0'
  renderState()
}

// the consent prompt can keep startListening pending: nothing else may start a second capture meanwhile
let pickedWhileStarting = false

function begin(): void {
  if (starting) return
  starting = true
  pickedWhileStarting = false
  void startListening().finally(() => {
    starting = false
    // a microphone was picked while this one was opening: which one it opened is not known
    if (listening && pickedWhileStarting) {
      stopListening()
      begin()
    }
  })
}

mic.addEventListener('click', () => {
  if (listening) stopListening()
  else begin()
})
deviceSelect.addEventListener('change', () => {
  localStorage.setItem(DEVICE_KEY, deviceSelect.value)
  pickedWhileStarting = starting
  if (!listening || starting) return
  stopListening()
  begin()
})
form.addEventListener('submit', (event) => {
  event.preventDefault()
  const command = textInput.value.trim()
  if (!command) return
  textInput.value = ''
  setComposing()
  api.text(command)
})
let composing = false
function setComposing(): void {
  const now = textInput.value.trim() !== ''
  if (now !== composing) api.composing((composing = now))
}
textInput.addEventListener('input', setComposing)
// the shortcut that brings the window forward is for typing or talking at once
window.addEventListener('focus', () => textInput.focus())
attachButton.addEventListener('click', () => void api.pickFiles().then(showRejected))
document.addEventListener('paste', (event) => {
  const files = [...(event.clipboardData?.files ?? [])]
  if (files.length === 0) return
  event.preventDefault()
  attachFiles(files)
})
const carriesFiles = (event: DragEvent): boolean =>
  Boolean(event.dataTransfer?.types.includes('Files'))
document.addEventListener('dragover', (event) => {
  if (!carriesFiles(event)) return
  event.preventDefault()
  document.body.dataset.dropping = 'true'
})
document.addEventListener('dragleave', (event) => {
  if (!event.relatedTarget) document.body.dataset.dropping = 'false'
})
document.addEventListener('drop', (event) => {
  if (!carriesFiles(event)) return
  event.preventDefault()
  document.body.dataset.dropping = 'false'
  attachFiles([...(event.dataTransfer?.files ?? [])])
})
el('confirm-yes').addEventListener('click', () => answerConfirm(true))
el('confirm-no').addEventListener('click', () => answerConfirm(false))
el('stop').addEventListener('click', () => api.stop())
el('settings').addEventListener('click', () => api.openSettings())
el('clear').addEventListener('click', () => {
  api.clear()
  log.replaceChildren()
})

api.onEvent(onEvent)
api.onLanguageChanged((lang) => {
  if (!isLang(lang)) return
  applyLanguage(lang)
  renderState()
  void refreshStatus()
})
applyLanguage(windowLang())
renderState()
void refreshStatus()
setInterval(() => void refreshStatus(), 5000)
