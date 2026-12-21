import type { zh } from './zh'

export const it = {
  windowTitle: 'Controllo vocale (sperimentale)',
  takeoverBadge: 'Il controllo vocale è in azione · Esc per interrompere',
  takeoverPaused: 'In attesa mentre usi il mouse o la tastiera · Esc per interrompere',
  micTurnOn: 'Attiva il microfono',
  micTurnOff: 'Disattiva il microfono',
  idle: 'Pronto',
  listening: 'In ascolto',
  hearing: 'Ti sento…',
  transcribing: 'Riconoscimento…',
  thinking: 'Al lavoro…',
  replying: 'Sto parlando…',
  micOffState: 'Microfono disattivato — fai clic per iniziare',
  noDocument: 'Nessun documento aperto',
  fastNotReady:
    'Il modello rapido non è configurato. Accedi a Genspark oppure compilalo in Impostazioni \u203a Generale \u203a Modelli del controllo vocale.',
  asrNotReady:
    'Il riconoscimento vocale non è configurato, quindi funzionano solo i comandi digitati. Accedi a Genspark oppure compilalo in Impostazioni \u203a Generale \u203a Modelli del controllo vocale.',
  ttsNotReady:
    'Le risposte vocali non sono configurate, quindi le risposte compaiono solo come testo. Accedi a Genspark oppure compilale in Impostazioni \u203a Generale \u203a Modelli del controllo vocale.',
  micDenied: 'L\u2019accesso al microfono è stato negato.',
  micMissing: 'Nessun microfono trovato. Collegane uno e riprova.',
  micBusy: 'Impossibile aprire il microfono. Potrebbe essere in uso da un’altra app.',
  micSilent:
    'Dal microfono non arriva alcun suono. Controlla che non sia disattivato o scegline un altro.',
  micBlockedWindows:
    'Windows sta bloccando il microfono. Consenti alle app desktop di usarlo in Impostazioni > Privacy e sicurezza > Microfono.',
  microphone: 'Microfono',
  placeholder: 'Oppure digita un comando',
  attach: 'Allega file',
  removeFile: 'Rimuovi',
  fileType: '{name}: questo tipo di file non può essere allegato.',
  fileSize: '{name}: il file è troppo grande.',
  fileCount: '{name}: ci sono troppi file allegati.',
  send: 'Invia',
  stop: 'Interrompi l\u2019attività in corso',
  clear: 'Cancella la conversazione',
  stopped: 'Interrotto.',
  done: 'Fatto.',
  nothingDone: 'Non è stato modificato nulla. Prova a dirlo in un altro modo.',
  unfinished:
    'L\u2019operazione si è fermata prima della fine. Controlla fin dove è arrivata, poi di\u2019 che cosa manca.',
  title: 'Modelli del controllo vocale',
  asr: 'Riconoscimento vocale',
  tts: 'Risposte vocali',
  fast: 'Modello rapido',
  genspark: 'Genspark',
  main: 'Modello principale',
  custom: 'Personalizzato (compatibile con OpenAI)',
  voice: 'Voce',
  asrGenspark: 'Riconosce mentre parli, tramite il tuo account Genspark.',
  ttsGenspark: 'Voci tramite il tuo account Genspark.',
  fastGenspark:
    'DeepSeek V4.1 Flash Ultra-fast tramite il tuo account Genspark. Capisce ogni comando e sceglie l\u2019azione.',
  fastMain:
    'Usa il modello scelto in Modello IA (ora: {model}). Deve supportare le chiamate di strumenti e l\u2019input di immagini; un modello più lento rallenta ogni comando.',
  fastMainNone: 'In Modello IA non è ancora configurato alcun modello.',
  fastMainSignIn:
    'Il modello scelto in Modello IA è di Genspark. Accedi a Genspark oppure scegli lì un altro modello.',
  asrUrlHint: 'Deve esporre /audio/transcriptions',
  ttsUrlHint: 'Deve esporre /audio/speech',
  fastUrlHint: 'Deve esporre /chat/completions con chiamate di strumenti e input di immagini',
  signedOut:
    'Non hai effettuato l\u2019accesso a Genspark. Accedi per usare Genspark per tutti e tre, oppure compila qui sotto i tuoi provider.',
  notSetUp: 'Non configurato',
  needsSignIn: 'Accedi a Genspark',
  needs: 'Non configurato: {blocks}',
  prefsTitle: 'Preferenze del controllo vocale',
  shortcut: 'Scorciatoia',
  shortcutHint:
    'Porta in primo piano la finestra vocale da qualsiasi applicazione. Fai clic, poi premi i tasti desiderati.',
  shortcutPress: 'Premi i tasti…',
  shortcutTaken: 'Un’altra applicazione usa questa scorciatoia.',
  shortcutReset: 'Ripristina',
  pace: 'Ritmo nelle altre applicazioni',
  paceHint:
    'In modalità lenta c’è una pausa prima di ogni clic e pressione di tasto, così puoi seguire.',
  paceNormal: 'Normale',
  paceSlow: 'Lento',
  notes: 'Da tenere a mente',
  notesHint:
    'Seguito in ogni comando: come chiamarti, la lingua delle risposte, le app che preferisci. Di’ «ricorda…» per aggiungere una riga a voce.',
} satisfies Record<keyof typeof zh, string>
