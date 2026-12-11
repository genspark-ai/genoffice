#!/usr/bin/env node
/**
 * Builds the pinned draw.io web editor from the official source archive and
 * stages it in src/renderer/public/drawio.
 *
 * The archive is the GitHub tag tarball for v32.8.2, checked against the
 * pinned SHA-256. The official Ant target `app` runs the Closure Compiler in
 * etc/build/compiler.jar and writes the generated JavaScript into
 * src/main/webapp, so no WAR is involved. The staged tree is what the iframe
 * loads from the app's own origin.
 *
 * First run downloads and verifies the source and (only if Ant is missing)
 * an Apache Ant binary; later runs rebuild from the verified cache. Set
 * DRAWIO_SOURCE_TARBALL to a local copy of the same archive for fully offline
 * installs, and DRAWIO_CACHE_DIR to relocate the cache. DRAWIO_PROXY or the
 * standard HTTPS_PROXY variables route downloads through curl.
 */
import { spawnSync } from 'node:child_process'
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { fileURLToPath } from 'node:url'
import { readSourceManifest, readTarEntries, sha256, sha512 } from './drawio-source.mjs'

const APP_ROOT = path.join(path.dirname(fileURLToPath(import.meta.url)), '..')
const DEST = path.join(APP_ROOT, 'src', 'renderer', 'public', 'drawio')
const THEME_DIR = path.join(APP_ROOT, 'drawio', 'theme')
const THEME_CSS = path.join(THEME_DIR, 'genoffice-drawio.css')
const TOKENS_CSS = path.join(APP_ROOT, '..', '..', 'packages', 'ui', 'src', 'tokens.css')
const FORMAT = 1
const isWindows = process.platform === 'win32'

const { version, commit, sourceUrl, sourceSha256, ant } = readSourceManifest()
const cacheDir =
  process.env.DRAWIO_CACHE_DIR ||
  path.join(
    process.platform === 'win32'
      ? process.env.LOCALAPPDATA || path.join(os.homedir(), 'AppData', 'Local')
      : process.env.XDG_CACHE_HOME || path.join(os.homedir(), '.cache'),
    'genoffice',
    'drawio',
  )
const sourceTarball = path.join(cacheDir, `drawio-${version}-${sourceSha256.slice(0, 12)}.tar.gz`)
const sourceDir = path.join(cacheDir, `src-${version}-${sourceSha256.slice(0, 12)}`)
const antTarball = path.join(cacheDir, `apache-ant-${ant.version}-bin.tar.gz`)
const antDir = path.join(cacheDir, `apache-ant-${ant.version}`)

function log(message) {
  console.log(`[fetch-drawio] ${message}`)
}

function readJson(file) {
  try {
    return JSON.parse(fs.readFileSync(file, 'utf8'))
  } catch {
    return null
  }
}

function proxyUrl() {
  return (
    process.env.DRAWIO_PROXY ||
    process.env.HTTPS_PROXY ||
    process.env.https_proxy ||
    process.env.HTTP_PROXY ||
    process.env.http_proxy
  )
}

async function download(url, timeoutMs) {
  const proxy = proxyUrl()
  if (proxy) {
    const file = path.join(cacheDir, `.download-${process.pid}-${Date.now()}`)
    fs.mkdirSync(cacheDir, { recursive: true })
    const result = spawnSync(
      'curl',
      [
        '-fsSL',
        '--proxy',
        proxy,
        '--max-time',
        String(Math.ceil(timeoutMs / 1000)),
        '--retry',
        '2',
        '-o',
        file,
        url,
      ],
      { stdio: ['ignore', 'inherit', 'inherit'] },
    )
    if (result.error) throw result.error
    if (result.status !== 0) throw new Error(`curl exited with ${result.status}`)
    const buffer = fs.readFileSync(file)
    fs.rmSync(file, { force: true })
    return buffer
  }
  const response = await fetch(url, { signal: AbortSignal.timeout(timeoutMs) })
  if (!response.ok) throw new Error(`HTTP ${response.status} for ${url}`)
  return Buffer.from(await response.arrayBuffer())
}

async function ensureArchive({ file, url, expected, algorithm, timeoutMs, label }) {
  if (fs.existsSync(file)) {
    const actual = algorithm(fs.readFileSync(file))
    if (actual === expected) return
    log(`${label} cache failed its checksum; downloading it again`)
    fs.rmSync(file, { force: true })
  }
  fs.mkdirSync(path.dirname(file), { recursive: true })
  log(`Downloading ${label} ...`)
  const buffer = await download(url, timeoutMs)
  const actual = algorithm(buffer)
  if (actual !== expected) {
    throw new Error(`${label} checksum mismatch (expected ${expected}, got ${actual})`)
  }
  const tmp = `${file}.tmp-${process.pid}`
  fs.writeFileSync(tmp, buffer)
  fs.renameSync(tmp, file)
}

function relativeEntry(name) {
  const slash = name.indexOf('/')
  if (slash < 0) return null
  const rel = name.slice(slash + 1)
  if (!rel || rel.split('/').includes('..')) return null
  return rel
}

function extractArchive(tarball, destination, include) {
  const tmp = `${destination}.tmp-${process.pid}`
  fs.rmSync(tmp, { recursive: true, force: true })
  let count = 0
  for (const entry of readTarEntries(fs.readFileSync(tarball))) {
    const rel = relativeEntry(entry.name)
    if (!rel || (include && !include(rel))) continue
    const target = path.join(tmp, rel)
    if (!target.startsWith(tmp + path.sep)) {
      throw new Error(`Unsafe path in archive: ${entry.name}`)
    }
    fs.mkdirSync(path.dirname(target), { recursive: true })
    fs.writeFileSync(target, entry.data)
    count++
  }
  if (!count) throw new Error(`The archive did not contain ${path.basename(destination)}`)
  fs.rmSync(destination, { recursive: true, force: true })
  fs.renameSync(tmp, destination)
  return count
}

function sourceIsUsable() {
  return [
    'VERSION',
    path.join('etc', 'build', 'build.xml'),
    path.join('etc', 'build', 'compiler.jar'),
    path.join('src', 'main', 'webapp', 'index.html'),
  ].every((rel) => fs.existsSync(path.join(sourceDir, rel)))
}

async function prepareSource() {
  const local = process.env.DRAWIO_SOURCE_TARBALL
  if (local) {
    log(`Using DRAWIO_SOURCE_TARBALL=${local}`)
    const buffer = fs.readFileSync(local)
    const actual = sha256(buffer)
    if (actual !== sourceSha256) {
      throw new Error(`DRAWIO_SOURCE_TARBALL checksum mismatch (got ${actual})`)
    }
    if (!fs.existsSync(sourceTarball) || sha256(fs.readFileSync(sourceTarball)) !== sourceSha256) {
      fs.mkdirSync(path.dirname(sourceTarball), { recursive: true })
      fs.writeFileSync(sourceTarball, buffer)
    }
  } else {
    await ensureArchive({
      file: sourceTarball,
      url: sourceUrl,
      expected: sourceSha256,
      algorithm: sha256,
      timeoutMs: 15 * 60 * 1000,
      label: `draw.io ${version} source`,
    })
  }
  if (sourceIsUsable()) return
  log(`Extracting draw.io ${version} source into ${sourceDir}`)
  const count = extractArchive(
    sourceTarball,
    sourceDir,
    (rel) =>
      rel === 'VERSION' ||
      rel === 'LICENSE' ||
      rel.startsWith('etc/build/') ||
      rel.startsWith('src/main/webapp/'),
  )
  if (!sourceIsUsable()) throw new Error('The source archive is missing build inputs')
  log(`Extracted ${count} source files`)
}

function findOnPath(command) {
  const lookup = spawnSync(isWindows ? 'where' : 'which', [command], { encoding: 'utf8' })
  if (lookup.status !== 0) return null
  return (
    lookup.stdout
      .split(/\r?\n/)
      .map((line) => line.trim())
      .find(Boolean) || null
  )
}

async function ensureAnt() {
  const system = findOnPath('ant')
  if (system) {
    log(`Using Apache Ant at ${system}`)
    return system
  }
  await ensureArchive({
    file: antTarball,
    url: ant.url,
    expected: ant.sha512,
    algorithm: sha512,
    timeoutMs: 5 * 60 * 1000,
    label: `Apache Ant ${ant.version}`,
  })
  const executable = path.join(antDir, 'bin', isWindows ? 'ant.bat' : 'ant')
  if (!fs.existsSync(executable)) {
    log(`Extracting Apache Ant ${ant.version} into ${antDir}`)
    extractArchive(antTarball, antDir)
  }
  if (!isWindows) fs.chmodSync(executable, 0o755)
  log(`Using Apache Ant at ${executable}`)
  return executable
}

function checkJava() {
  const result = spawnSync('java', ['-version'], { encoding: 'utf8' })
  if (result.error || result.status !== 0) {
    throw new Error(
      'Building draw.io from source needs a Java runtime on PATH ' +
        '(the official Ant target runs the bundled Closure Compiler).',
    )
  }
  const line = `${result.stderr || ''}${result.stdout || ''}`.split(/\r?\n/).find(Boolean)
  if (line) log(line)
}

function runAnt(antExecutable) {
  const buildFile = path.join(sourceDir, 'etc', 'build', 'build.xml')
  const env = { ...process.env }
  if (!env.ANT_OPTS) env.ANT_OPTS = '-Xmx1g'
  log('Running the upstream static-asset target: ant -f etc/build/build.xml app')
  const result = isWindows
    ? spawnSync(
        process.env.ComSpec || 'cmd.exe',
        ['/d', '/s', '/c', `"${antExecutable}" -f "${buildFile}" app`],
        { cwd: sourceDir, stdio: 'inherit', env },
      )
    : spawnSync(antExecutable, ['-f', buildFile, 'app'], {
        cwd: sourceDir,
        stdio: 'inherit',
        env,
      })
  if (result.error) throw result.error
  if (result.status !== 0) throw new Error(`Apache Ant exited with ${result.status}`)
  const app = path.join(sourceDir, 'src', 'main', 'webapp', 'js', 'app.min.js')
  if (!fs.existsSync(app) || fs.statSync(app).size < 100_000) {
    throw new Error('The Ant app target did not write js/app.min.js')
  }
}

// The source cache is shared by every worktree on this machine, so only one
// process may run Ant in it. The lock directory carries the owner PID: a lock
// left by a killed process is reclaimed immediately, and a live one is waited
// on instead of corrupting the generated JavaScript.
const BUILD_LOCK_TIMEOUT = 10 * 60 * 1000

function sleep(ms) {
  Atomics.wait(new Int32Array(new SharedArrayBuffer(4)), 0, 0, ms)
}

function lockIsStale(lock) {
  try {
    const pid = Number.parseInt(fs.readFileSync(path.join(lock, 'pid'), 'utf8'), 10)
    if (Number.isInteger(pid) && pid > 0) {
      try {
        process.kill(pid, 0)
        return false
      } catch (error) {
        if (error.code === 'ESRCH') return true
        return false
      }
    }
  } catch {
    // No readable PID; fall through to the age check.
  }
  try {
    return Date.now() - fs.statSync(lock).mtimeMs > BUILD_LOCK_TIMEOUT
  } catch {
    return true
  }
}

function acquireBuildLock() {
  const lock = path.join(cacheDir, `.build-${version}-${sourceSha256.slice(0, 12)}.lock`)
  const deadline = Date.now() + BUILD_LOCK_TIMEOUT
  fs.mkdirSync(cacheDir, { recursive: true })
  for (;;) {
    try {
      fs.mkdirSync(lock)
      fs.writeFileSync(path.join(lock, 'pid'), `${process.pid}\n`)
      return lock
    } catch (error) {
      if (error.code !== 'EEXIST') throw error
    }
    if (lockIsStale(lock)) {
      fs.rmSync(lock, { recursive: true, force: true })
      continue
    }
    if (Date.now() >= deadline) {
      throw new Error('Timed out waiting for another draw.io source build to finish')
    }
    sleep(1000)
  }
}

async function ensureGeneratedAssets(buildKey) {
  const antStamp = path.join(sourceDir, '.genoffice-ant.json')
  const reused = () => log('Reusing the verified generated assets in the source cache')
  if (readJson(antStamp)?.buildKey === buildKey) {
    reused()
    return
  }
  const lock = acquireBuildLock()
  try {
    // Another process may have completed the build while we waited.
    if (readJson(antStamp)?.buildKey === buildKey) {
      reused()
      return
    }
    checkJava()
    runAnt(await ensureAnt())
    fs.writeFileSync(antStamp, `${JSON.stringify({ buildKey, version, commit }, null, 2)}\n`)
  } finally {
    fs.rmSync(lock, { recursive: true, force: true })
  }
}

function themeFiles() {
  const files = [{ name: 'packages/ui/src/tokens.css', data: fs.readFileSync(TOKENS_CSS) }]
  for (const name of fs.readdirSync(THEME_DIR).sort()) {
    if (!name.endsWith('.css')) continue
    files.push({
      name: `apps/draw/drawio/theme/${name}`,
      data: fs.readFileSync(path.join(THEME_DIR, name)),
    })
  }
  if (!files.some((file) => file.name.endsWith('/genoffice-drawio.css'))) {
    throw new Error(`Missing ${path.relative(APP_ROOT, THEME_CSS)}`)
  }
  return files
}

function themeKey(files) {
  return sha256(Buffer.concat(files.flatMap((file) => [Buffer.from(`${file.name}\0`), file.data])))
}

function copyTree(from, to, relative = '') {
  let count = 0
  fs.mkdirSync(to, { recursive: true })
  for (const entry of fs.readdirSync(from, { withFileTypes: true })) {
    const name = relative ? `${relative}/${entry.name}` : entry.name
    if (!relative && (entry.name === 'WEB-INF' || entry.name === 'META-INF')) continue
    const source = path.join(from, entry.name)
    const target = path.join(to, entry.name)
    if (fs.statSync(source).isDirectory()) {
      count += copyTree(source, target, name)
    } else {
      fs.copyFileSync(source, target)
      count++
    }
  }
  return count
}

function patchIndex(file) {
  let html = fs.readFileSync(file, 'utf8')
  if (html.includes('styles/genoffice-drawio.css')) return
  const links =
    '\t<link rel="stylesheet" type="text/css" href="styles/genoffice-tokens.css">\n' +
    '\t<link rel="stylesheet" type="text/css" href="styles/genoffice-drawio.css">\n'
  if (!html.includes('</head>')) throw new Error('index.html has no </head>')
  html = html.replace('</head>', `${links}</head>`)
  fs.writeFileSync(file, html)
}

function stage(files, key) {
  const tmp = `${DEST}.tmp-${process.pid}`
  fs.rmSync(tmp, { recursive: true, force: true })
  try {
    const count = copyTree(path.join(sourceDir, 'src', 'main', 'webapp'), tmp)
    const styles = path.join(tmp, 'styles')
    fs.mkdirSync(styles, { recursive: true })
    fs.copyFileSync(TOKENS_CSS, path.join(styles, 'genoffice-tokens.css'))
    for (const name of fs.readdirSync(THEME_DIR)) {
      if (name.endsWith('.css')) {
        fs.copyFileSync(path.join(THEME_DIR, name), path.join(styles, name))
      }
    }
    patchIndex(path.join(tmp, 'index.html'))
    fs.writeFileSync(path.join(tmp, '.version'), `${version}\n`)
    fs.writeFileSync(
      path.join(tmp, '.genoffice-build.json'),
      `${JSON.stringify(
        {
          key,
          version,
          tag: version,
          commit,
          sourceSha256,
          ant: ant.version,
          theme: themeKey(files),
        },
        null,
        2,
      )}\n`,
    )
    fs.rmSync(DEST, { recursive: true, force: true })
    fs.renameSync(tmp, DEST)
    log(`Staged ${count} draw.io files in ${path.relative(APP_ROOT, DEST)}`)
  } catch (error) {
    fs.rmSync(tmp, { recursive: true, force: true })
    throw error
  }
}

async function main() {
  const files = themeFiles()
  const buildKey = sha256(
    Buffer.from(JSON.stringify({ format: FORMAT, version, commit, sourceSha256 })),
  )
  const key = sha256(Buffer.from(JSON.stringify({ buildKey, theme: themeKey(files) })))
  if (readJson(path.join(DEST, '.genoffice-build.json'))?.key === key) {
    log(`draw.io ${version} is up to date`)
    return
  }

  await prepareSource()
  await ensureGeneratedAssets(buildKey)
  stage(files, key)
}

main().catch((error) => {
  console.error(`[fetch-drawio] ${error.stack || error}`)
  process.exit(1)
})
