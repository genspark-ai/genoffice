import type { zh } from './zh'

export const ms = {
  windowTitle: 'Kawalan suara (percubaan)',
  takeoverBadge: 'Kawalan suara sedang beroperasi · Esc untuk berhenti',
  takeoverPaused:
    'Menunggu semasa anda menggunakan tetikus atau papan kekunci · Esc untuk berhenti',
  micTurnOn: 'Hidupkan mikrofon',
  micTurnOff: 'Matikan mikrofon',
  idle: 'Sedia',
  listening: 'Mendengar',
  hearing: 'Sedang mendengar anda…',
  transcribing: 'Mengecam…',
  thinking: 'Memproses…',
  replying: 'Bercakap…',
  micOffState: 'Mikrofon dimatikan — klik untuk mula',
  noDocument: 'Tiada dokumen dibuka',
  fastNotReady:
    'Model pantas belum disediakan. Log masuk ke Genspark, atau isikannya di Tetapan \u203a Umum \u203a Model kawalan suara.',
  asrNotReady:
    'Pengecaman pertuturan belum disediakan, jadi hanya arahan bertaip berfungsi. Log masuk ke Genspark, atau isikannya di Tetapan \u203a Umum \u203a Model kawalan suara.',
  ttsNotReady:
    'Balasan bersuara belum disediakan, jadi balasan dipaparkan sebagai teks sahaja. Log masuk ke Genspark, atau isikannya di Tetapan \u203a Umum \u203a Model kawalan suara.',
  micDenied: 'Akses mikrofon ditolak.',
  micMissing: 'Tiada mikrofon ditemui. Sambungkan mikrofon, kemudian cuba lagi.',
  micBusy: 'Mikrofon tidak dapat dibuka. Aplikasi lain mungkin sedang menggunakannya.',
  micSilent: 'Tiada bunyi daripada mikrofon. Semak sama ada ia diredam, atau pilih yang lain.',
  micBlockedWindows:
    'Windows menyekat mikrofon. Benarkan aplikasi desktop menggunakannya di Tetapan > Privasi & keselamatan > Mikrofon.',
  microphone: 'Mikrofon',
  placeholder: 'Atau taip arahan',
  attach: 'Lampirkan fail',
  removeFile: 'Buang',
  fileType: '{name}: jenis fail ini tidak boleh dilampirkan.',
  fileSize: '{name}: fail terlalu besar.',
  fileCount: '{name}: terlalu banyak fail dilampirkan.',
  send: 'Hantar',
  stop: 'Hentikan tugas semasa',
  clear: 'Kosongkan perbualan',
  stopped: 'Dihentikan.',
  done: 'Selesai.',
  nothingDone: 'Tiada apa-apa yang diubah. Cuba sebut dengan cara lain.',
  unfinished:
    'Tugas ini terhenti sebelum selesai. Semak sejauh mana ia telah dibuat, kemudian sebut apa yang masih tinggal.',
  title: 'Model kawalan suara',
  asr: 'Pengecaman pertuturan',
  tts: 'Balasan bersuara',
  fast: 'Model pantas',
  genspark: 'Genspark',
  main: 'Model utama',
  custom: 'Tersuai (serasi OpenAI)',
  voice: 'Suara',
  asrGenspark: 'Mengecam semasa anda bercakap, melalui akaun Genspark anda.',
  ttsGenspark: 'Suara melalui akaun Genspark anda.',
  fastGenspark:
    'DeepSeek V4.1 Flash Ultra-fast melalui akaun Genspark anda. Memahami setiap arahan dan memilih tindakan.',
  fastMain:
    'Menggunakan model yang dipilih di bawah Model AI (kini: {model}). Model itu mesti menyokong panggilan alat dan input imej; model yang lebih perlahan melambatkan setiap arahan.',
  fastMainNone: 'Belum ada model yang disediakan di bawah Model AI.',
  fastMainSignIn:
    'Model yang dipilih di bawah Model AI ialah model Genspark. Log masuk ke Genspark, atau pilih model lain di sana.',
  asrUrlHint: 'Mesti menyediakan /audio/transcriptions',
  ttsUrlHint: 'Mesti menyediakan /audio/speech',
  fastUrlHint: 'Mesti menyediakan /chat/completions dengan panggilan alat dan input imej',
  signedOut:
    'Anda belum log masuk ke Genspark. Log masuk untuk menggunakan Genspark bagi ketiga-tiganya, atau isikan penyedia anda sendiri di bawah.',
  notSetUp: 'Belum disediakan',
  needsSignIn: 'Log masuk ke Genspark',
  needs: 'Belum disediakan: {blocks}',
  prefsTitle: 'Keutamaan kawalan suara',
  shortcut: 'Pintasan',
  shortcutHint:
    'Membawa tetingkap suara ke hadapan daripada mana-mana aplikasi. Klik, kemudian tekan kekunci yang dikehendaki.',
  shortcutPress: 'Tekan kekunci…',
  shortcutTaken: 'Aplikasi lain sedang menggunakan pintasan ini.',
  shortcutReset: 'Tetapkan semula',
  pace: 'Rentak dalam aplikasi lain',
  paceHint:
    'Perlahan akan berhenti seketika sebelum setiap klik dan tekanan kekunci supaya anda boleh mengikutinya.',
  paceNormal: 'Biasa',
  paceSlow: 'Perlahan',
  notes: 'Untuk diingati',
  notesHint:
    'Dipatuhi dalam setiap arahan: cara memanggil anda, bahasa jawapan, aplikasi pilihan anda. Sebut “ingat…” untuk menambah baris dengan suara.',
} satisfies Record<keyof typeof zh, string>
