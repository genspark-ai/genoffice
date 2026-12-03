#!/usr/bin/env node
// Builds apps/slides/src/renderer/assets/thesaurus-en.txt, the word list behind
// Slides' Tools > Thesaurus, from the WordNet database files.
//
//   npm pack wordnet-db@3.1.14 && tar -xzf wordnet-db-3.1.14.tgz
//   node tools/slides-thesaurus/build.mjs package/dict
//
// One synonym set per line: the part of speech (n, v, a, r), a space, the words
// separated by commas. Sets of one word, proper names and words with digits or
// punctuation are left out.
import { readFileSync, writeFileSync } from 'node:fs'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'

const dict = process.argv[2]
if (!dict) {
  console.error('usage: node tools/slides-thesaurus/build.mjs <wordnet dict dir>')
  process.exit(1)
}
const root = resolve(dirname(fileURLToPath(import.meta.url)), '../..')
const out = join(root, 'apps/slides/src/renderer/assets/thesaurus-en.txt')

const PARTS = { noun: 'n', verb: 'v', adj: 'a', adv: 'r' }
const WORD = /^[a-z][a-z' -]*$/
const lines = []
const seen = new Set()
for (const [name, tag] of Object.entries(PARTS)) {
  for (const raw of readFileSync(join(dict, `data.${name}`), 'utf8').split('\n')) {
    if (!raw || raw.startsWith('  ')) continue
    const head = raw.split(' | ')[0].split(' ')
    const count = parseInt(head[3], 16)
    const words = []
    for (let i = 0; i < count; i++) {
      const word = head[4 + 2 * i].split('(')[0].replaceAll('_', ' ')
      if (WORD.test(word) && word.length <= 24 && !words.includes(word)) words.push(word)
    }
    if (words.length < 2) continue
    const key = `${tag} ${[...words].sort().join(',')}`
    if (seen.has(key)) continue
    seen.add(key)
    lines.push(`${tag} ${words.join(',')}`)
  }
}
const header = [
  '# Synonym sets derived from the WordNet database (npm package wordnet-db 3.1.14).',
  '# WordNet 3.0 Copyright 2006 by Princeton University. All rights reserved.',
  '# Used under the WordNet license: see LICENSE-WORDNET.txt at the root of the repository.',
]
writeFileSync(out, [...header, ...lines].join('\n') + '\n')
console.log(`${lines.length} sets -> ${out}`)
