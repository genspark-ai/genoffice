import type { zh } from './zh'

export const hu = {
  windowTitle: 'Hangvezérlés (kísérleti)',
  takeoverBadge: 'A hangvezérlés dolgozik · Leállítás: Esc',
  takeoverPaused: 'Vár, amíg Ön az egeret vagy a billentyűzetet használja · Leállítás: Esc',
  micTurnOn: 'Mikrofon bekapcsolása',
  micTurnOff: 'Mikrofon kikapcsolása',
  idle: 'Kész',
  listening: 'Figyel',
  hearing: 'Hallja, amit mondasz…',
  transcribing: 'Felismerés…',
  thinking: 'Dolgozik…',
  replying: 'Beszél…',
  micOffState: 'A mikrofon ki van kapcsolva — kattints az indításhoz',
  noDocument: 'Nincs megnyitott dokumentum',
  fastNotReady:
    'A gyors modell nincs beállítva. Jelentkezz be a Gensparkba, vagy add meg a Beállítások \u203a Általános \u203a Hangvezérlési modellek alatt.',
  asrNotReady:
    'A beszédfelismerés nincs beállítva, ezért csak a begépelt parancsok működnek. Jelentkezz be a Gensparkba, vagy add meg a Beállítások \u203a Általános \u203a Hangvezérlési modellek alatt.',
  ttsNotReady:
    'A hangos válaszok nincsenek beállítva, ezért a válaszok csak szövegként jelennek meg. Jelentkezz be a Gensparkba, vagy add meg a Beállítások \u203a Általános \u203a Hangvezérlési modellek alatt.',
  micDenied: 'A mikrofonhoz való hozzáférés megtagadva.',
  micMissing: 'Nem található mikrofon. Csatlakoztasson egyet, majd próbálja újra.',
  micBusy: 'A mikrofont nem sikerült megnyitni. Lehet, hogy egy másik alkalmazás használja.',
  micSilent:
    'A mikrofonból nem érkezik hang. Ellenőrizze, hogy nincs-e némítva, vagy válasszon másikat.',
  micBlockedWindows:
    'A Windows blokkolja a mikrofont. Engedélyezze az asztali alkalmazások számára a Gépház > Adatvédelem és biztonság > Mikrofon menüben.',
  microphone: 'Mikrofon',
  placeholder: 'Vagy írj be egy parancsot',
  attach: 'Fájlok csatolása',
  removeFile: 'Eltávolítás',
  fileType: '{name}: ilyen típusú fájl nem csatolható.',
  fileSize: '{name}: a fájl túl nagy.',
  fileCount: '{name}: túl sok fájl van csatolva.',
  send: 'Küldés',
  stop: 'Aktuális feladat leállítása',
  clear: 'Beszélgetés törlése',
  stopped: 'Leállítva.',
  done: 'Kész.',
  nothingDone: 'Semmi sem változott. Próbáld másképp megfogalmazni.',
  unfinished:
    'A művelet leállt, mielőtt befejeződött volna. Nézd meg, meddig jutott, majd mondd el, mi van még hátra.',
  title: 'Hangvezérlési modellek',
  asr: 'Beszédfelismerés',
  tts: 'Hangos válaszok',
  fast: 'Gyors modell',
  genspark: 'Genspark',
  main: 'Fő modell',
  custom: 'Egyéni (OpenAI-kompatibilis)',
  voice: 'Hang',
  asrGenspark: 'Beszéd közben ismeri fel, a Genspark-fiókodon keresztül.',
  ttsGenspark: 'Hangok a Genspark-fiókodon keresztül.',
  fastGenspark:
    'DeepSeek V4.1 Flash Ultra-fast a Genspark-fiókodon keresztül. Megérti az egyes parancsokat, és kiválasztja a műveletet.',
  fastMain:
    'Az AI-modell alatt kiválasztott modellt használja (most: {model}). Támogatnia kell az eszközhívásokat és a képbemenetet; lassabb modellel minden parancs lassabb lesz.',
  fastMainNone: 'Az AI-modell alatt még nincs beállítva modell.',
  fastMainSignIn:
    'Az AI-modell alatt kiválasztott modell a Gensparké. Jelentkezz be a Gensparkba, vagy válassz ott másik modellt.',
  asrUrlHint: 'Ki kell szolgálnia a /audio/transcriptions végpontot',
  ttsUrlHint: 'Ki kell szolgálnia a /audio/speech végpontot',
  fastUrlHint: 'Ki kell szolgálnia a /chat/completions végpontot eszközhívásokkal és képbemenettel',
  signedOut:
    'Nem vagy bejelentkezve a Gensparkba. Jelentkezz be, hogy mindháromhoz a Gensparkot használd, vagy add meg lent a saját szolgáltatóidat.',
  notSetUp: 'Nincs beállítva',
  needsSignIn: 'Jelentkezz be a Gensparkba',
  needs: 'Nincs beállítva: {blocks}',
  prefsTitle: 'Hangvezérlés beállításai',
  shortcut: 'Billentyűparancs',
  shortcutHint:
    'Bármely alkalmazásból előhozza a hangablakot. Kattintson, majd nyomja le a kívánt billentyűket.',
  shortcutPress: 'Nyomja le a billentyűket…',
  shortcutTaken: 'Ezt a billentyűparancsot egy másik alkalmazás használja.',
  shortcutReset: 'Visszaállítás',
  pace: 'Tempó más alkalmazásokban',
  paceHint:
    'Lassú módban minden kattintás és billentyűleütés előtt szünetet tart, hogy követni tudja.',
  paceNormal: 'Normál',
  paceSlow: 'Lassú',
  notes: 'Megjegyzendők',
  notesHint:
    'Minden parancsnál érvényes: hogyan szólítsa Önt, milyen nyelven válaszoljon, mely alkalmazásokat kedveli. Mondja: „jegyezd meg…”, ha hanggal adna hozzá egy sort.',
} satisfies Record<keyof typeof zh, string>
