#!/usr/bin/env node
// Mirror a GitHub Release to AtomGit (api.atomgit.com, Gitee-style v5 API).
//
//   ATOMGIT_TOKEN=... node scripts/publish-atomgit.mjs --tag v0.13.0 \
//       [--owner futuremeng] [--repo OneDesk] [--body "..."] file [file...]
//
// Creates the release when the tag has none yet (tags already live on AtomGit
// via the `both` remote, so CI never needs to cut one), then PUTs every file
// through the documented upload_url handshake:
//   GET  /repos/{owner}/{repo}/releases/tags/{tag}          -> find existing
//   POST /repos/{owner}/{repo}/releases?access_token=...    -> create
//   GET  /repos/{owner}/{repo}/releases/{tag}/upload_url?file_name=... -> {url, headers}
//   PUT  {url} with those headers                           -> attach asset
// Re-running is a no-op for files already attached under the same name.
//
// When any of the uploaded files is an electron-updater channel file
// (latest-mac.yml / latest.yml / latest-linux.yml) or the bootstrap
// install.sh the script additionally
// refreshes the ROLLING FEED release (tag `latest`, override with
// ATOMGIT_FEED_TAG): the channel files, rewritten so their `path:`/`url:`
// entries point at the versioned tag directory this run mirrored, plus
// install.sh byte-for-byte (the curl|sh entry for a machine with no CLI has
// to resolve from the stable path too), replace the
// previous ones there. That gives the packaged app's generic-provider feed a
// base URL that stays valid across releases
// (https://atomgit.com/<owner>/<repo>/releases/download/latest/) while the
// installers themselves keep downloading from their real tag directory.
// Old channel files on the feed release are deleted before the new ones go
// up, so a re-run converges instead of piling up duplicates.
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { Readable } from 'node:stream'
import { createRequire } from 'node:module'

const require = createRequire(import.meta.url)
const { rewriteFeedAssetUrls } = require('./update-feed-utils.cjs')

const API = 'https://api.atomgit.com/api/v5'
const WEB = 'https://atomgit.com'

function die(msg) {
  console.error(`::error::${msg}`)
  process.exit(1)
}

const argv = process.argv.slice(2)
let tag = null
let owner = process.env.ATOMGIT_OWNER || 'futuremeng'
// Commit used only when the API must cut the tag on AtomGit (tags are not
// pushed there; the release-creation endpoint creates a missing tag from this
// commit, defaulting to the repo's HEAD without it).
let commitish = process.env.ATOMGIT_COMMITISH || ''
// Default the repo to this repository's name: the AtomGit fork is a same-name
// clone pushed by the `both` remote.
let repo = process.env.ATOMGIT_REPO || (process.env.GITHUB_REPOSITORY || '').split('/')[1] || null
let name = null
let body = null
const files = []
for (let i = 0; i < argv.length; i++) {
  const a = argv[i]
  if (a === '--tag') tag = argv[++i]
  else if (a === '--commitish') commitish = argv[++i]
  else if (a === '--owner') owner = argv[++i]
  else if (a === '--repo') repo = argv[++i]
  else if (a === '--name') name = argv[++i]
  else if (a === '--body') body = argv[++i]
  else if (a.startsWith('--')) die(`unknown flag ${a}`)
  else files.push(a)
}
if (!tag)
  die('usage: publish-atomgit.mjs --tag vX.Y.Z [--owner o] [--repo r] [--body text] file...')
if (!repo) die('repo unknown: pass --repo or set GITHUB_REPOSITORY/ATOMGIT_REPO')
if (files.length === 0) die('no files to upload')
for (const f of files) if (!fs.existsSync(f) || !fs.statSync(f).isFile()) die(`not a file: ${f}`)

const token = process.env.ATOMGIT_TOKEN
if (!token) {
  die(
    'ATOMGIT_TOKEN is not set — create a private token at atomgit.com (个人设置 → 私人令牌) and export it',
  )
}

async function api(pathname, { method = 'GET', headers = {}, body: reqBody } = {}) {
  const res = await fetch(`${API}${pathname}`, {
    method,
    headers: { Accept: 'application/json', ...headers },
    body: reqBody,
  })
  const text = await res.text()
  let json = null
  try {
    json = JSON.parse(text)
  } catch {
    /* non-JSON body */
  }
  return { status: res.status, json, text }
}

// A release mirrors the GitHub tag's prerelease state: anything with a suffix
// (v1.0.0-rc1) is "pre", plain versions are "latest".
const releaseStatus = tag.includes('-') ? 'pre' : 'latest'

// 1. Find or create the release.
const found = await api(`/repos/${owner}/${repo}/releases/tags/${encodeURIComponent(tag)}`)
let release
if (found.status === 200 && found.json?.tag_name) {
  release = found.json
  console.log(`AtomGit release for ${tag} already exists (${(release.assets || []).length} assets)`)
} else if (found.status === 404) {
  const created = await api(
    `/repos/${owner}/${repo}/releases?access_token=${encodeURIComponent(token)}`,
    {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        tag_name: tag,
        name: name || tag,
        // the v5 endpoint rejects an empty body — fall back to the release name
        body: body || name || tag,
        release_status: releaseStatus,
        ...(commitish ? { target_commitish: commitish } : {}),
      }),
    },
  )
  if (created.status !== 200 || !created.json?.tag_name) {
    die(`create release failed: HTTP ${created.status} ${created.text.slice(0, 500)}`)
  }
  release = created.json
  console.log(`Created AtomGit release ${tag}`)
} else {
  die(`release lookup failed: HTTP ${found.status} ${found.text.slice(0, 500)}`)
}

// The documented upload_url -> PUT handshake, with the storage backend's
// intermittent 502s/stalls retried per file using a fresh upload_url each
// time before giving up.
async function putAsset(releaseTag, fileName, filePath) {
  const size = fs.statSync(filePath).size
  let put
  for (let attempt = 1; ; attempt++) {
    const up = await api(
      `/repos/${owner}/${repo}/releases/${encodeURIComponent(releaseTag)}/upload_url` +
        `?access_token=${encodeURIComponent(token)}&file_name=${encodeURIComponent(fileName)}`,
    )
    if (up.status !== 200 || !up.json?.url) {
      die(`upload_url for ${fileName} failed: HTTP ${up.status} ${up.text.slice(0, 500)}`)
    }
    const { url, headers } = up.json
    try {
      put = await fetch(url, {
        method: 'PUT',
        headers: { ...headers, 'Content-Length': String(size) },
        body: Readable.toWeb(fs.createReadStream(filePath)),
        duplex: 'half',
        // the storage backend intermittently stalls mid-PUT and node fetch has
        // no default timeout; a hung attempt must not eat the retry budget
        signal: AbortSignal.timeout(10 * 60 * 1000),
      })
    } catch {
      put = {
        ok: false,
        status: 0,
        text: async () => 'request aborted (timeout or transfer error)',
      }
    }
    if (put.ok) break
    const reason =
      put.status >= 400
        ? `HTTP ${put.status} ${(await put.text()).slice(0, 200)}`
        : 'transfer error'
    if (attempt >= 3) {
      die(`upload of ${fileName} failed: ${reason}`)
    }
    console.log(`retry ${fileName} after ${reason} in 15 s`)
    await new Promise((r) => setTimeout(r, 15000))
  }
  console.log(`uploaded ${fileName} (${(size / 1024 / 1024).toFixed(1)} MB)`)
}

// Channel files (electron-updater's latest*.yml) never live on a versioned
// release: AtomGit resolves /releases/download/<tag>/<name> by NAME, to the
// newest release carrying it — the named tag is not preferred (observed
// 2026-12-14: v0.14.626's plain ymls shadowed the rolling feed's rewritten
// copies even though the name existed on `latest`; 0.14.4 only worked because
// its feed happened to be created last). With the feed as the SOLE holder of
// latest*.yml, `download/latest/...` reaches the absolute-URL copies
// unambiguously no matter what created_at says. Per-tag copies left by
// releases made before this rule are deleted here.
const channelFiles = files.filter((f) => /^latest[^/]*\.yml$/.test(path.basename(f)))
const channelNames = new Set(channelFiles.map((f) => path.basename(f)))
// The zero-prerequisite bootstrap rides the same stable path: a bare machine
// has no CLI and no versioned tag to resolve, so
// …/releases/download/latest/install.sh must always reach the newest copy.
// It goes up byte-for-byte (it resolves the feed itself) and, unlike the
// channel files, keeps its per-tag copy too.
const bootstrapFiles = files.filter((f) => path.basename(f) === 'install.sh')
const feedNames = new Set([
  ...channelFiles.map((f) => path.basename(f)),
  ...bootstrapFiles.map((f) => path.basename(f)),
])

// 2. Attach every non-channel file that is not already on the release under
// its name; shed any channel yml still riding on it.
const attached = new Map((release.assets || []).map((a) => [a.name, a]))
for (const file of files) {
  const fileName = path.basename(file)
  if (channelNames.has(fileName)) continue // owned by the feed release below
  if (attached.has(fileName)) {
    console.log(`skip ${fileName} (already attached)`)
    continue
  }
  await putAsset(tag, fileName, file)
}
for (const [name, asset] of attached) {
  if (!channelNames.has(name) && !/^latest[^/]*\.yml$/.test(name)) continue
  if (asset.id == null) continue // auto-generated source archives carry none
  const del = await api(
    `/repos/${owner}/${repo}/releases/${encodeURIComponent(tag)}/attach_files/${asset.id}` +
      `?access_token=${encodeURIComponent(token)}`,
    { method: 'DELETE' },
  )
  if (del.status >= 200 && del.status < 300) {
    console.log(`deleted per-tag channel file ${name}`)
  } else {
    console.warn(`warn: could not delete per-tag channel file ${name}: HTTP ${del.status}`)
  }
}

// 3. Rolling update-feed release (tag `latest`): electron-updater's generic
//    provider reads `{feed base}/latest-mac.yml` etc., and a versioned release
//    directory goes stale the moment the next version ships. This release is
//    the one stable path and now the SOLE holder of latest*.yml (see above):
//    its channel files are copies rewritten to absolute asset URLs under the
//    tag directory mirrored above, and stale copies are deleted first so
//    reruns converge. Installations baked with
//    ONEDESK_UPDATE_URL=<...>/releases/download/latest/ therefore keep seeing
//    the newest release forever, while downloads still come from the real
//    per-tag directory.
if (feedNames.size > 0) {
  const feedTag = process.env.ATOMGIT_FEED_TAG || 'latest'
  const feedDir = `${WEB}/${owner}/${repo}/releases/download/${tag}/`
  const foundFeed = await api(
    `/repos/${owner}/${repo}/releases/tags/${encodeURIComponent(feedTag)}`,
  )
  // whether the status-restoring patch below has anything to patch: a fresh
  // creation already carries release_status latest, only an existing release
  // can have been demoted by a newer one
  const existed = foundFeed.status === 200 && Boolean(foundFeed.json?.tag_name)
  // channel-file names left on the feed after the deletion pass; the upload
  // loop warns and skips a name still present rather than duplicating it
  const keep = new Set()
  if (existed) {
    const replaceNames = new Set(feedNames)
    for (const name of (foundFeed.json.assets || []).map((a) => a.name)) keep.add(name)
    for (const asset of foundFeed.json.assets || []) {
      if (!replaceNames.has(asset.name)) continue
      const del = await api(
        `/repos/${owner}/${repo}/releases/${encodeURIComponent(feedTag)}/attach_files/${asset.id}` +
          `?access_token=${encodeURIComponent(token)}`,
        { method: 'DELETE' },
      )
      // 204 No Content is this endpoint's success answer — treating only 200
      // as success once declared a deleted asset still present and skipped
      // the replacement upload entirely
      if (del.status >= 200 && del.status < 300) {
        console.log(`deleted stale feed asset ${asset.name}`)
        keep.delete(asset.name)
      } else {
        console.warn(`warn: could not delete stale feed asset ${asset.name}: HTTP ${del.status}`)
      }
    }
  } else if (foundFeed.status === 404) {
    const created = await api(
      `/repos/${owner}/${repo}/releases?access_token=${encodeURIComponent(token)}`,
      {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          tag_name: feedTag,
          name: 'OneDesk 更新通道（滚动）',
          body: 'electron-updater 滚动更新通道：每个版本发布时替换其中的 latest*.yml，指向最新版本的安装文件。普通下载请用带版本号的发行版。',
          release_status: 'latest',
          ...(commitish ? { target_commitish: commitish } : {}),
        }),
      },
    )
    if (created.status !== 200 || !created.json?.tag_name) {
      die(`create feed release failed: HTTP ${created.status} ${created.text.slice(0, 500)}`)
    }
    console.log(`Created AtomGit feed release ${feedTag}`)
  } else {
    die(`feed release lookup failed: HTTP ${foundFeed.status} ${foundFeed.text.slice(0, 500)}`)
  }
  for (const file of [...channelFiles, ...bootstrapFiles]) {
    const fileName = path.basename(file)
    if (keep.has(fileName)) {
      // the stale copy above could not be deleted; uploading under the same
      // name would duplicate it on the release — leave the old one and say so
      console.warn(`warn: stale feed asset ${fileName} still present, not replaced`)
      continue
    }
    const rewritten = /^latest[^/]*\.yml$/.test(fileName)
      ? rewriteFeedAssetUrls(fs.readFileSync(file, 'utf8'), feedDir)
      : fs.readFileSync(file, 'utf8')
    const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'onedesk-feed-'))
    const tmp = path.join(tmpDir, fileName)
    fs.writeFileSync(tmp, rewritten)
    await putAsset(feedTag, fileName, tmp)
    fs.rmSync(tmpDir, { recursive: true, force: true })
  }
  // Restore `release_status: latest` on the feed release. Only latest-status
  // releases participate in /releases/download resolution — and any newer
  // release created with latest status demotes the feed to none, which made
  // `download/latest/latest-mac.yml` 404 even while the feed was the sole
  // holder of the name (observed 2026-12-14). The update endpoint is
  // PATCH /repos/{owner}/{repo}/releases/{tag} (the OpenAPI "update a
  // repository release" route); /releases/tags/{tag} is the lookup route and answers
  // 405 to PATCH (observed 2026-12-14: the first attempt patched the wrong
  // path). The spec marks `name` and `body` REQUIRED on the update body, so
  // echo the feed release's existing values back; a freshly created feed
  // already carries latest status and needs no patch.
  if (existed) {
    const feedName = foundFeed.json?.name || 'OneDesk 更新通道（滚动）'
    const feedBody =
      foundFeed.json?.body ||
      'electron-updater 滚动更新通道：每个版本发布时替换其中的 latest*.yml，指向最新版本的安装文件。普通下载请用带版本号的发行版。'
    const patched = await api(
      `/repos/${owner}/${repo}/releases/${encodeURIComponent(feedTag)}` +
        `?access_token=${encodeURIComponent(token)}`,
      {
        method: 'PATCH',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ name: feedName, body: feedBody, release_status: 'latest' }),
      },
    )
    if (!(patched.status >= 200 && patched.status < 300)) {
      die(`feed release status patch failed: HTTP ${patched.status} ${patched.text.slice(0, 500)}`)
    }
  }
  console.log(`update feed ready: ${WEB}/${owner}/${repo}/releases/download/${feedTag}/`)
}

console.log(`AtomGit release ready: ${WEB}/${owner}/${repo}/releases`)
