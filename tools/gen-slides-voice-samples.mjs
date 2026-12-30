#!/usr/bin/env node
// Makes the clip each narration voice is heard by in the Slides voice list: one sentence in the
// voice's own language, Opus 32 kbps mono. Voices that already have a clip are left alone.
// Needs the `gsk` CLI signed in and ffmpeg. Usage: node tools/gen-slides-voice-samples.mjs [--force]
import { execFile } from 'node:child_process'
import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, statSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { promisify } from 'node:util'

const run = promisify(execFile)
const root = join(dirname(fileURLToPath(import.meta.url)), '..')
const outDir = join(root, 'apps/slides/src/renderer/assets/voice-samples')
const texts = JSON.parse(
  readFileSync(join(root, 'apps/slides/src/shared/voice-sample-text.json'), 'utf8'),
)
const MODEL = 'bytedance/seed-tts-3.0'
const DEFAULT_VOICE = 'multi_female_tuanzi_v3_uranus_bigtts'
const force = process.argv.includes('--force')

const info = JSON.parse(
  (await run('gsk', ['get_model_info', MODEL], { maxBuffer: 64 << 20 })).stdout,
)
const speakers = (info.data ?? info).models[0].model_info.available_speakers
const jobs = [
  { file: 'default', speaker: DEFAULT_VOICE, language: 'English' },
  ...speakers.map((s) => ({ file: s.name, speaker: s.name, language: s.native_language })),
]

mkdirSync(outDir, { recursive: true })
const tmp = mkdtempSync(join(tmpdir(), 'voice-samples-'))
const failed = []
async function make({ file, speaker, language }) {
  const out = join(outDir, `${file}.ogg`)
  if (existsSync(out) && !force) return
  const sample = texts[language] ?? texts.English
  const mp3 = join(tmp, `${file}.mp3`)
  await run(
    'gsk',
    [
      'audio_generation',
      sample.text,
      '-m',
      MODEL,
      '-p',
      JSON.stringify({ speaker, language: sample.language }),
      '-o',
      mp3,
    ],
    { maxBuffer: 64 << 20 },
  )
  const trim = 'silenceremove=start_periods=1:start_threshold=-50dB'
  await run('ffmpeg', [
    '-v',
    'error',
    '-y',
    '-i',
    mp3,
    '-af',
    `${trim},areverse,${trim},areverse`,
    '-ac',
    '1',
    '-c:a',
    'libopus',
    '-b:a',
    '32k',
    '-application',
    'voip',
    out,
  ])
  console.log(`${file}.ogg ${statSync(out).size} bytes`)
}

const queue = [...jobs]
await Promise.all(
  Array.from({ length: 3 }, async () => {
    for (let job = queue.shift(); job; job = queue.shift()) {
      try {
        await make(job)
      } catch (err) {
        failed.push(job.file)
        console.error(`${job.file}: ${String(err.message ?? err).slice(0, 300)}`)
      }
    }
  }),
)
rmSync(tmp, { recursive: true, force: true })
if (failed.length) {
  console.error(`${failed.length} failed: ${failed.join(', ')}`)
  process.exit(1)
}
