import type { zh } from './zh'

export const pl = {
  windowTitle: 'Sterowanie głosem (eksperymentalne)',
  takeoverBadge: 'Sterowanie głosem działa · Esc zatrzymuje',
  takeoverPaused: 'Czeka, gdy używasz myszy lub klawiatury · Esc zatrzymuje',
  micTurnOn: 'Włącz mikrofon',
  micTurnOff: 'Wyłącz mikrofon',
  idle: 'Gotowy',
  listening: 'Słucham',
  hearing: 'Słyszę Cię…',
  transcribing: 'Rozpoznaję…',
  thinking: 'Pracuję…',
  replying: 'Mówię…',
  micOffState: 'Mikrofon wyłączony — kliknij, aby zacząć',
  noDocument: 'Brak otwartego dokumentu',
  fastNotReady:
    'Szybki model nie jest skonfigurowany. Zaloguj się do Genspark albo uzupełnij go w Ustawienia \u203a Ogólne \u203a Modele sterowania głosem.',
  asrNotReady:
    'Rozpoznawanie mowy nie jest skonfigurowane, więc działają tylko wpisywane polecenia. Zaloguj się do Genspark albo uzupełnij je w Ustawienia \u203a Ogólne \u203a Modele sterowania głosem.',
  ttsNotReady:
    'Odpowiedzi głosowe nie są skonfigurowane, więc odpowiedzi pojawiają się tylko jako tekst. Zaloguj się do Genspark albo uzupełnij je w Ustawienia \u203a Ogólne \u203a Modele sterowania głosem.',
  micDenied: 'Odmówiono dostępu do mikrofonu.',
  micMissing: 'Nie znaleziono mikrofonu. Podłącz mikrofon i spróbuj ponownie.',
  micBusy: 'Nie można otworzyć mikrofonu. Być może używa go inna aplikacja.',
  micSilent:
    'Z mikrofonu nie dochodzi żaden dźwięk. Sprawdź, czy nie jest wyciszony, lub wybierz inny.',
  micBlockedWindows:
    'System Windows blokuje mikrofon. Zezwól aplikacjom klasycznym na dostęp w obszarze Ustawienia > Prywatność i zabezpieczenia > Mikrofon.',
  microphone: 'Mikrofon',
  placeholder: 'Albo wpisz polecenie',
  attach: 'Dołącz pliki',
  removeFile: 'Usuń',
  fileType: '{name}: tego typu pliku nie można dołączyć.',
  fileSize: '{name}: plik jest za duży.',
  fileCount: '{name}: dołączono zbyt wiele plików.',
  send: 'Wyślij',
  stop: 'Zatrzymaj bieżące zadanie',
  clear: 'Wyczyść rozmowę',
  stopped: 'Zatrzymano.',
  done: 'Gotowe.',
  nothingDone: 'Nic nie zostało zmienione. Spróbuj powiedzieć to inaczej.',
  unfinished:
    'Zadanie zatrzymało się przed ukończeniem. Sprawdź, co zostało zrobione, i powiedz, co jeszcze zostało.',
  title: 'Modele sterowania głosem',
  asr: 'Rozpoznawanie mowy',
  tts: 'Odpowiedzi głosowe',
  fast: 'Szybki model',
  genspark: 'Genspark',
  main: 'Model główny',
  custom: 'Własny (zgodny z OpenAI)',
  voice: 'Głos',
  asrGenspark: 'Rozpoznaje na bieżąco, gdy mówisz, przez Twoje konto Genspark.',
  ttsGenspark: 'Głosy przez Twoje konto Genspark.',
  fastGenspark:
    'DeepSeek V4.1 Flash Ultra-fast przez Twoje konto Genspark. Rozumie każde polecenie i wybiera działanie.',
  fastMain:
    'Używa modelu wybranego w sekcji „Model AI” (teraz: {model}). Musi obsługiwać wywołania narzędzi i obrazy na wejściu; wolniejszy model spowalnia każde polecenie.',
  fastMainNone: 'W sekcji „Model AI” nie skonfigurowano jeszcze żadnego modelu.',
  fastMainSignIn:
    'Model wybrany w sekcji „Model AI” należy do Genspark. Zaloguj się do Genspark albo wybierz tam inny model.',
  asrUrlHint: 'Musi obsługiwać /audio/transcriptions',
  ttsUrlHint: 'Musi obsługiwać /audio/speech',
  fastUrlHint: 'Musi obsługiwać /chat/completions z wywołaniami narzędzi i obrazami na wejściu',
  signedOut:
    'Nie jesteś zalogowany do Genspark. Zaloguj się, aby używać Genspark we wszystkich trzech, albo wpisz poniżej własnych dostawców.',
  notSetUp: 'Nie skonfigurowano',
  needsSignIn: 'Zaloguj się do Genspark',
  needs: 'Nie skonfigurowano: {blocks}',
  prefsTitle: 'Preferencje sterowania głosem',
  shortcut: 'Skrót',
  shortcutHint:
    'Przywołuje okno głosowe z dowolnej aplikacji. Kliknij, a potem naciśnij wybrane klawisze.',
  shortcutPress: 'Naciśnij klawisze…',
  shortcutTaken: 'Tego skrótu używa inna aplikacja.',
  shortcutReset: 'Resetuj',
  pace: 'Tempo w innych aplikacjach',
  paceHint:
    'W trybie wolnym przed każdym kliknięciem i naciśnięciem klawisza jest pauza, żeby łatwiej było śledzić.',
  paceNormal: 'Normalne',
  paceSlow: 'Wolne',
  notes: 'Do zapamiętania',
  notesHint:
    'Stosowane w każdym poleceniu: jak się do Ciebie zwracać, język odpowiedzi, ulubione aplikacje. Powiedz „zapamiętaj…”, aby dodać wiersz głosem.',
} satisfies Record<keyof typeof zh, string>
