#!/usr/bin/env node
/**
 * Makes the AppImage updatable by AppImage managers (AppImageUpdate,
 * AppManager...), which read an update-information string from the runtime's
 * `.upd_info` ELF section and fetch a `.zsync` next to the release asset.
 * electron-builder has no option for either, so this runs after packaging.
 *
 * The embedded block map is dropped before the write and rebuilt after it,
 * and the latest-linux.yml entry is rewritten: the in-app updater compares
 * block maps for its differential download, then checks the feed's sha512.
 *
 * Usage: node scripts/linux-appimage-update-info.cjs <release-dir> [--no-zsync]
 */

const { execFileSync } = require('child_process')
const fs = require('fs')
const path = require('path')
const zlib = require('zlib')

const TAG = '[appimage-update-info]'
const GH_OWNER = 'genspark-ai'
const GH_REPO = 'genoffice'

function fatal(msg) {
  console.error(`${TAG} ERROR: ${msg}`)
  process.exit(1)
}

/** x64 artifacts carry no arch in the name; arm64 ones end in -arm64. */
function updateInformationFor(fileName) {
  const pattern = /-arm64\.AppImage$/.test(fileName)
    ? 'GenOffice-*-arm64.AppImage.zsync'
    : 'GenOffice-*.AppImage.zsync'
  return `gh-releases-zsync|${GH_OWNER}|${GH_REPO}|latest|${pattern}`
}

function findElfSection(fd, name) {
  const head = Buffer.alloc(64)
  fs.readSync(fd, head, 0, 64, 0)
  if (head.readUInt32BE(0) !== 0x7f454c46) throw new Error('not an ELF file')
  if (head[4] !== 2 || head[5] !== 1) throw new Error('only little-endian ELF64 is supported')
  const shoff = Number(head.readBigUInt64LE(0x28))
  const shentsize = head.readUInt16LE(0x3a)
  const shnum = head.readUInt16LE(0x3c)
  const shstrndx = head.readUInt16LE(0x3e)
  const table = Buffer.alloc(shentsize * shnum)
  fs.readSync(fd, table, 0, table.length, shoff)
  const section = (i) => ({
    nameOff: table.readUInt32LE(i * shentsize),
    offset: Number(table.readBigUInt64LE(i * shentsize + 0x18)),
    size: Number(table.readBigUInt64LE(i * shentsize + 0x20)),
  })
  const strtab = section(shstrndx)
  const names = Buffer.alloc(strtab.size)
  fs.readSync(fd, names, 0, names.length, strtab.offset)
  for (let i = 0; i < shnum; i++) {
    const s = section(i)
    const end = names.indexOf(0, s.nameOff)
    if (names.toString('latin1', s.nameOff, end) === name) return { offset: s.offset, size: s.size }
  }
  return null
}

/** Byte length of the trailing `<deflated block map><uint32 length>` electron-builder appends. */
function embeddedBlockMapLength(file) {
  const fd = fs.openSync(file, 'r')
  try {
    const fileSize = fs.fstatSync(fd).size
    const tail = Buffer.alloc(4)
    fs.readSync(fd, tail, 0, 4, fileSize - 4)
    const mapSize = tail.readUInt32BE(0)
    if (mapSize === 0 || mapSize + 4 >= fileSize) throw new Error('no embedded block map')
    const data = Buffer.alloc(mapSize)
    fs.readSync(fd, data, 0, mapSize, fileSize - 4 - mapSize)
    const map = JSON.parse(zlib.inflateRawSync(data).toString())
    const covered = map.files[0].sizes.reduce((a, b) => a + b, 0)
    if (covered !== fileSize - 4 - mapSize)
      throw new Error('embedded block map does not cover the file')
    return mapSize + 4
  } finally {
    fs.closeSync(fd)
  }
}

function writeUpdateInformation(file, info) {
  const fd = fs.openSync(file, 'r+')
  try {
    const section = findElfSection(fd, '.upd_info')
    if (!section) throw new Error('runtime has no .upd_info section')
    const bytes = Buffer.from(info, 'utf8')
    if (bytes.length >= section.size) throw new Error('update information does not fit .upd_info')
    const padded = Buffer.alloc(section.size)
    bytes.copy(padded)
    fs.writeSync(fd, padded, 0, padded.length, section.offset)
  } finally {
    fs.closeSync(fd)
  }
}

function readUpdateInformation(file) {
  const fd = fs.openSync(file, 'r')
  try {
    const section = findElfSection(fd, '.upd_info')
    if (!section) return null
    const data = Buffer.alloc(section.size)
    fs.readSync(fd, data, 0, data.length, section.offset)
    return data.toString('utf8', 0, data.indexOf(0))
  } finally {
    fs.closeSync(fd)
  }
}

/** Rewrite the feed entry (and the legacy top-level sha512) of one file. */
function refreshAppImageFeedEntry(text, fileName, info) {
  const lines = text.split('\n')
  const topLevelPath = lines.some((l) =>
    new RegExp(`^path:\\s*${escapeRegExp(fileName)}\\s*$`).test(l),
  )
  let inEntry = false
  for (let i = 0; i < lines.length; i++) {
    const url = /^\s*-\s+url:\s*(\S+)/.exec(lines[i])
    if (url) {
      inEntry = url[1].split('/').pop() === fileName
      continue
    }
    if (/^sha512:/.test(lines[i])) {
      if (topLevelPath) lines[i] = `sha512: ${info.sha512}`
      inEntry = false
    } else if (!inEntry) {
      continue
    } else if (/^\s+sha512:/.test(lines[i])) {
      lines[i] = lines[i].replace(/sha512:.*/, `sha512: ${info.sha512}`)
    } else if (/^\s+size:/.test(lines[i])) {
      lines[i] = lines[i].replace(/size:.*/, `size: ${info.size}`)
    } else if (/^\s+blockMapSize:/.test(lines[i])) {
      lines[i] = lines[i].replace(/blockMapSize:.*/, `blockMapSize: ${info.blockMapSize}`)
    } else if (!/^\s{4,}\S/.test(lines[i])) {
      inEntry = false
    }
  }
  return lines.join('\n')
}

function escapeRegExp(s) {
  return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
}

async function embedUpdateInformation(file, info, buildBlockMap) {
  fs.truncateSync(file, fs.statSync(file).size - embeddedBlockMapLength(file))
  writeUpdateInformation(file, info)
  return buildBlockMap(file, 'deflate')
}

async function main() {
  const args = process.argv.slice(2)
  const releaseDir = args.find((a) => !a.startsWith('--'))
  const withZsync = !args.includes('--no-zsync')
  if (!releaseDir)
    fatal('Usage: node scripts/linux-appimage-update-info.cjs <release-dir> [--no-zsync]')

  const appImages = fs.readdirSync(releaseDir).filter((f) => f.endsWith('.AppImage'))
  if (appImages.length === 0) fatal(`no AppImage in ${releaseDir}`)

  // app-builder-lib is hoisted to the repo root or kept under apps/shell
  const { buildBlockMap } = require(
    require.resolve('app-builder-lib/out/targets/blockmap/blockmap', {
      paths: [path.join(__dirname, '..', 'apps', 'shell'), path.join(__dirname, '..')],
    }),
  )

  const ymlPath = path.join(releaseDir, 'latest-linux.yml')
  let yml = fs.existsSync(ymlPath) ? fs.readFileSync(ymlPath, 'utf8') : null

  for (const name of appImages) {
    const file = path.join(releaseDir, name)
    const info = updateInformationFor(name)
    const feed = await embedUpdateInformation(file, info, buildBlockMap)
    if (readUpdateInformation(file) !== info)
      fatal(`${name}: update information did not round-trip`)
    if (feed.size !== fs.statSync(file).size) fatal(`${name}: block map size mismatch`)
    console.log(`${TAG} ${name}: ${info}`)
    console.log(`${TAG} ${name}: size ${feed.size}, blockMapSize ${feed.blockMapSize}`)

    if (yml) {
      const next = refreshAppImageFeedEntry(yml, name, feed)
      if (!next.includes(feed.sha512)) fatal(`latest-linux.yml has no entry for ${name}`)
      yml = next
    }
    if (withZsync) {
      // -u is the download URL recorded in the zsync file; a bare file name
      // resolves against wherever the .zsync itself was fetched from
      execFileSync('zsyncmake', ['-u', name, '-o', `${name}.zsync`, name], {
        cwd: releaseDir,
        stdio: 'inherit',
      })
      console.log(`${TAG} wrote ${name}.zsync`)
    }
  }
  if (yml) fs.writeFileSync(ymlPath, yml)
}

module.exports = {
  updateInformationFor,
  findElfSection,
  embeddedBlockMapLength,
  writeUpdateInformation,
  readUpdateInformation,
  refreshAppImageFeedEntry,
  embedUpdateInformation,
}

if (require.main === module) {
  main().catch((e) => fatal(e.stack || String(e)))
}
