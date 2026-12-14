const { app } = require('electron')
const fs = require('node:fs')
const { join, sep } = require('node:path')

const protectedPath = join(app.getAppPath(), 'Protected Documents')
app.setPath('documents', protectedPath)
app.setAppPath(process.env.FORAOFFICE_E2E_SHELL)

const sync = []
const pending = []
let deny
const answered = new Promise((resolve) => {
  deny = resolve
})
globalThis.documentsConsent = { sync, pending, deny }

const underDocuments = (file) => typeof file === 'string' && file.startsWith(protectedPath + sep)
const refused = () =>
  Object.assign(new Error('Documents folder consent refused'), { code: 'EACCES' })

for (const name of ['existsSync', 'accessSync', 'statSync', 'mkdirSync', 'readdirSync', 'watch']) {
  const original = fs[name]
  fs[name] = (file, ...args) => {
    if (!underDocuments(file)) return original(file, ...args)
    sync.push(name)
    // Match a main-thread system call that cannot return while consent is pending.
    Atomics.wait(new Int32Array(new SharedArrayBuffer(4)), 0, 0, 10_000)
    if (name === 'existsSync') return false
    throw refused()
  }
}

for (const name of ['access', 'stat', 'mkdir', 'readdir', 'opendir']) {
  const original = fs.promises[name]
  fs.promises[name] = async (file, ...args) => {
    if (!underDocuments(file)) return original(file, ...args)
    pending.push(name)
    await answered
    throw refused()
  }
}

require(join(app.getAppPath(), 'out/main/index.js'))
