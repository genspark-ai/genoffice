import type { zh } from './zh'

export const nl = {
  windowTitle: 'Spraakbesturing (experimenteel)',
  takeoverBadge: 'Spraakbesturing is bezig · Esc om te stoppen',
  takeoverPaused: 'Wacht terwijl u de muis of het toetsenbord gebruikt · Esc om te stoppen',
  micTurnOn: 'Microfoon aanzetten',
  micTurnOff: 'Microfoon uitzetten',
  idle: 'Gereed',
  listening: 'Luistert',
  hearing: 'Hoort je…',
  transcribing: 'Herkennen…',
  thinking: 'Bezig…',
  replying: 'Spreekt…',
  micOffState: 'Microfoon uit — klik om te beginnen',
  noDocument: 'Geen document geopend',
  fastNotReady:
    'Het snelle model is niet ingesteld. Log in bij Genspark of vul het in onder Instellingen \u203a Algemeen \u203a Modellen voor spraakbesturing.',
  asrNotReady:
    'Spraakherkenning is niet ingesteld, dus alleen getypte opdrachten werken. Log in bij Genspark of vul het in onder Instellingen \u203a Algemeen \u203a Modellen voor spraakbesturing.',
  ttsNotReady:
    'Gesproken antwoorden zijn niet ingesteld, dus antwoorden verschijnen alleen als tekst. Log in bij Genspark of vul ze in onder Instellingen \u203a Algemeen \u203a Modellen voor spraakbesturing.',
  micDenied: 'Toegang tot de microfoon is geweigerd.',
  micMissing: 'Er is geen microfoon gevonden. Sluit er een aan en probeer het opnieuw.',
  micBusy: 'De microfoon kon niet worden geopend. Mogelijk gebruikt een andere app hem.',
  micSilent:
    'Er komt geen geluid van de microfoon. Controleer of hij niet gedempt is of kies een andere.',
  micBlockedWindows:
    'Windows blokkeert de microfoon. Sta bureaublad-apps toe hem te gebruiken via Instellingen > Privacy en beveiliging > Microfoon.',
  microphone: 'Microfoon',
  placeholder: 'Of typ een opdracht',
  attach: 'Bestanden bijvoegen',
  removeFile: 'Verwijderen',
  fileType: '{name}: dit type bestand kan niet worden bijgevoegd.',
  fileSize: '{name}: het bestand is te groot.',
  fileCount: '{name}: er zijn te veel bestanden bijgevoegd.',
  send: 'Verzenden',
  stop: 'Huidige taak stoppen',
  clear: 'Gesprek wissen',
  stopped: 'Gestopt.',
  done: 'Klaar.',
  nothingDone: 'Er is niets gewijzigd. Probeer het anders te zeggen.',
  unfinished:
    'Dit is gestopt voordat het af was. Kijk hoe ver het is gekomen en zeg wat er nog moet gebeuren.',
  title: 'Modellen voor spraakbesturing',
  asr: 'Spraakherkenning',
  tts: 'Gesproken antwoorden',
  fast: 'Snel model',
  genspark: 'Genspark',
  main: 'Hoofdmodel',
  custom: 'Aangepast (OpenAI-compatibel)',
  voice: 'Stem',
  asrGenspark: 'Herkent terwijl je spreekt, via je Genspark-account.',
  ttsGenspark: 'Stemmen via je Genspark-account.',
  fastGenspark:
    'DeepSeek V4.1 Flash Ultra-fast via je Genspark-account. Begrijpt elke opdracht en kiest de actie.',
  fastMain:
    'Gebruikt het model dat onder AI-model is gekozen (nu: {model}). Het moet toolaanroepen en afbeeldingsinvoer ondersteunen; een trager model maakt elke opdracht trager.',
  fastMainNone: 'Onder AI-model is nog geen model ingesteld.',
  fastMainSignIn:
    'Het model dat onder AI-model is gekozen, is van Genspark. Log in bij Genspark of kies daar een ander model.',
  asrUrlHint: 'Moet /audio/transcriptions aanbieden',
  ttsUrlHint: 'Moet /audio/speech aanbieden',
  fastUrlHint: 'Moet /chat/completions aanbieden met toolaanroepen en afbeeldingsinvoer',
  signedOut:
    'Je bent niet ingelogd bij Genspark. Log in om Genspark voor alle drie te gebruiken, of vul hieronder je eigen providers in.',
  notSetUp: 'Niet ingesteld',
  needsSignIn: 'Log in bij Genspark',
  needs: 'Niet ingesteld: {blocks}',
  prefsTitle: 'Voorkeuren voor spraakbesturing',
  shortcut: 'Sneltoets',
  shortcutHint:
    'Haalt het spraakvenster naar voren vanuit elke app. Klik en druk daarna op de gewenste toetsen.',
  shortcutPress: 'Druk op de toetsen…',
  shortcutTaken: 'Een andere app gebruikt deze sneltoets.',
  shortcutReset: 'Herstellen',
  pace: 'Tempo in andere apps',
  paceHint: 'Bij langzaam volgt een pauze voor elke klik en toetsaanslag, zodat je kunt meekijken.',
  paceNormal: 'Normaal',
  paceSlow: 'Langzaam',
  notes: 'Onthouden',
  notesHint:
    'Wordt bij elke opdracht gevolgd: hoe je wordt aangesproken, de antwoordtaal, de apps die je verkiest. Zeg “onthoud…” om met je stem een regel toe te voegen.',
} satisfies Record<keyof typeof zh, string>
