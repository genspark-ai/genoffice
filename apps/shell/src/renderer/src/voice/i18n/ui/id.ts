import type { zh } from './zh'

export const id = {
  windowTitle: 'Kontrol suara (eksperimental)',
  takeoverBadge: 'Kontrol suara sedang beroperasi · Esc untuk berhenti',
  takeoverPaused: 'Menunggu selagi Anda memakai mouse atau keyboard · Esc untuk berhenti',
  micTurnOn: 'Nyalakan mikrofon',
  micTurnOff: 'Matikan mikrofon',
  idle: 'Siap',
  listening: 'Mendengarkan',
  hearing: 'Mendengar Anda…',
  transcribing: 'Mengenali…',
  thinking: 'Memproses…',
  replying: 'Berbicara…',
  micOffState: 'Mikrofon mati — klik untuk memulai',
  noDocument: 'Tidak ada dokumen yang terbuka',
  fastNotReady:
    'Model cepat belum disiapkan. Masuk ke Genspark, atau isi di Pengaturan \u203a Umum \u203a Model kontrol suara.',
  asrNotReady:
    'Pengenalan ucapan belum disiapkan, jadi hanya perintah yang diketik yang berfungsi. Masuk ke Genspark, atau isi di Pengaturan \u203a Umum \u203a Model kontrol suara.',
  ttsNotReady:
    'Balasan suara belum disiapkan, jadi balasan hanya tampil sebagai teks. Masuk ke Genspark, atau isi di Pengaturan \u203a Umum \u203a Model kontrol suara.',
  micDenied: 'Akses mikrofon ditolak.',
  micMissing: 'Mikrofon tidak ditemukan. Sambungkan mikrofon, lalu coba lagi.',
  micBusy: 'Mikrofon tidak dapat dibuka. Mungkin sedang digunakan aplikasi lain.',
  micSilent:
    'Tidak ada suara dari mikrofon. Periksa apakah mikrofon dibisukan, atau pilih yang lain.',
  micBlockedWindows:
    'Windows memblokir mikrofon. Izinkan aplikasi desktop menggunakannya di Pengaturan > Privasi & keamanan > Mikrofon.',
  microphone: 'Mikrofon',
  placeholder: 'Atau ketik perintah',
  attach: 'Lampirkan file',
  removeFile: 'Hapus',
  fileType: '{name}: jenis file ini tidak dapat dilampirkan.',
  fileSize: '{name}: file terlalu besar.',
  fileCount: '{name}: terlalu banyak file yang dilampirkan.',
  send: 'Kirim',
  stop: 'Hentikan tugas saat ini',
  clear: 'Hapus percakapan',
  stopped: 'Dihentikan.',
  done: 'Selesai.',
  nothingDone: 'Tidak ada yang diubah. Coba ucapkan dengan cara lain.',
  unfinished: 'Proses berhenti sebelum selesai. Periksa sudah sampai mana, lalu sebutkan sisanya.',
  title: 'Model kontrol suara',
  asr: 'Pengenalan ucapan',
  tts: 'Balasan suara',
  fast: 'Model cepat',
  genspark: 'Genspark',
  main: 'Model utama',
  custom: 'Kustom (kompatibel dengan OpenAI)',
  voice: 'Suara',
  asrGenspark: 'Mengenali selagi Anda berbicara, melalui akun Genspark Anda.',
  ttsGenspark: 'Suara melalui akun Genspark Anda.',
  fastGenspark:
    'DeepSeek V4.1 Flash Ultra-fast melalui akun Genspark Anda. Memahami setiap perintah dan memilih tindakannya.',
  fastMain:
    'Menggunakan model yang dipilih di Model AI (saat ini: {model}). Model harus mendukung pemanggilan alat dan input gambar; model yang lebih lambat membuat setiap perintah lebih lambat.',
  fastMainNone: 'Belum ada model yang disiapkan di Model AI.',
  fastMainSignIn:
    'Model yang dipilih di Model AI adalah milik Genspark. Masuk ke Genspark, atau pilih model lain di sana.',
  asrUrlHint: 'Harus melayani /audio/transcriptions',
  ttsUrlHint: 'Harus melayani /audio/speech',
  fastUrlHint: 'Harus melayani /chat/completions dengan pemanggilan alat dan input gambar',
  signedOut:
    'Anda belum masuk ke Genspark. Masuk untuk memakai Genspark bagi ketiganya, atau isi penyedia Anda sendiri di bawah.',
  notSetUp: 'Belum disiapkan',
  needsSignIn: 'Masuk ke Genspark',
  needs: 'Belum disiapkan: {blocks}',
  prefsTitle: 'Preferensi kontrol suara',
  shortcut: 'Pintasan',
  shortcutHint:
    'Memunculkan jendela suara dari aplikasi mana pun. Klik, lalu tekan tombol yang diinginkan.',
  shortcutPress: 'Tekan tombol…',
  shortcutTaken: 'Aplikasi lain sedang memakai pintasan ini.',
  shortcutReset: 'Atur ulang',
  pace: 'Tempo di aplikasi lain',
  paceHint:
    'Lambat memberi jeda sebelum setiap klik dan penekanan tombol agar Anda bisa mengikutinya.',
  paceNormal: 'Normal',
  paceSlow: 'Lambat',
  notes: 'Untuk diingat',
  notesHint:
    'Diikuti di setiap perintah: cara memanggil Anda, bahasa jawaban, aplikasi yang Anda sukai. Ucapkan “ingat…” untuk menambah baris lewat suara.',
} satisfies Record<keyof typeof zh, string>
