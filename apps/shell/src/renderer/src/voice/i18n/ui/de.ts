import type { zh } from './zh'

export const de = {
  windowTitle: 'Sprachsteuerung (experimentell)',
  takeoverBadge: 'Sprachsteuerung ist aktiv · Esc zum Stoppen',
  takeoverPaused: 'Wartet, während Sie Maus oder Tastatur benutzen · Esc zum Stoppen',
  micTurnOn: 'Mikrofon einschalten',
  micTurnOff: 'Mikrofon ausschalten',
  idle: 'Bereit',
  listening: 'Hört zu',
  hearing: 'Ich höre Sie…',
  transcribing: 'Wird erkannt…',
  thinking: 'Wird bearbeitet…',
  replying: 'Spricht…',
  micOffState: 'Mikrofon aus — zum Starten klicken',
  noDocument: 'Kein Dokument geöffnet',
  fastNotReady:
    'Das schnelle Modell ist nicht eingerichtet. Melden Sie sich bei Genspark an oder tragen Sie es unter Einstellungen \u203a Allgemein \u203a Modelle für die Sprachsteuerung ein.',
  asrNotReady:
    'Die Spracherkennung ist nicht eingerichtet, daher funktionieren nur getippte Befehle. Melden Sie sich bei Genspark an oder tragen Sie sie unter Einstellungen \u203a Allgemein \u203a Modelle für die Sprachsteuerung ein.',
  ttsNotReady:
    'Gesprochene Antworten sind nicht eingerichtet, daher erscheinen Antworten nur als Text. Melden Sie sich bei Genspark an oder tragen Sie sie unter Einstellungen \u203a Allgemein \u203a Modelle für die Sprachsteuerung ein.',
  micDenied: 'Der Zugriff auf das Mikrofon wurde verweigert.',
  micMissing:
    'Es wurde kein Mikrofon gefunden. Schließen Sie eines an und versuchen Sie es erneut.',
  micBusy:
    'Das Mikrofon konnte nicht geöffnet werden. Möglicherweise wird es von einer anderen App verwendet.',
  micSilent:
    'Vom Mikrofon kommt kein Ton. Prüfen Sie, ob es stummgeschaltet ist, oder wählen Sie ein anderes.',
  micBlockedWindows:
    'Windows blockiert das Mikrofon. Erlauben Sie Desktop-Apps den Zugriff unter Einstellungen > Datenschutz und Sicherheit > Mikrofon.',
  microphone: 'Mikrofon',
  placeholder: 'Oder Befehl eintippen',
  attach: 'Dateien anhängen',
  removeFile: 'Entfernen',
  fileType: '{name}: Dieser Dateityp kann nicht angehängt werden.',
  fileSize: '{name}: Die Datei ist zu groß.',
  fileCount: '{name}: Es sind zu viele Dateien angehängt.',
  send: 'Senden',
  stop: 'Aktuelle Aufgabe stoppen',
  clear: 'Unterhaltung löschen',
  stopped: 'Gestoppt.',
  done: 'Fertig.',
  nothingDone: 'Es wurde nichts geändert. Versuchen Sie es mit einer anderen Formulierung.',
  unfinished:
    'Der Vorgang wurde vorzeitig beendet. Prüfen Sie, wie weit er gekommen ist, und sagen Sie dann, was noch fehlt.',
  confirmPress: '„{label}“ in {app} drücken?',
  confirmKeys: '{label} in {app} drücken?',
  confirmEnter: 'Eingabetaste in {app} drücken? Das kann senden oder absenden.',
  confirmPassword: 'In das Passwortfeld von {app} schreiben?',
  confirmPasswordEnter:
    'In das Passwortfeld von {app} schreiben und die Eingabetaste drücken? Das kann anmelden.',
  confirmDrop: 'In {app} auf „{label}“ ablegen?',
  confirmDrag: '„{label}“ in {app} ziehen?',
  confirmYes: 'Ausführen',
  confirmNo: 'Abbrechen',
  title: 'Modelle für die Sprachsteuerung',
  asr: 'Spracherkennung',
  tts: 'Gesprochene Antworten',
  fast: 'Schnelles Modell',
  genspark: 'Genspark',
  main: 'Hauptmodell',
  custom: 'Benutzerdefiniert (OpenAI-kompatibel)',
  voice: 'Stimme',
  asrGenspark: 'Erkennt schon, während Sie sprechen, über Ihr Genspark-Konto.',
  ttsGenspark: 'Stimmen über Ihr Genspark-Konto.',
  fastGenspark:
    'DeepSeek V4.1 Flash Ultra-fast über Ihr Genspark-Konto. Versteht jeden Befehl und wählt die Aktion.',
  fastMain:
    'Verwendet das unter KI-Modell gewählte Modell (aktuell: {model}). Es muss Tool-Aufrufe und Bildeingabe unterstützen; ein langsameres Modell macht jeden Befehl langsamer.',
  fastMainNone: 'Unter KI-Modell ist noch kein Modell eingerichtet.',
  fastMainSignIn:
    'Das unter KI-Modell gewählte Modell stammt von Genspark. Melden Sie sich bei Genspark an oder wählen Sie dort ein anderes Modell.',
  asrUrlHint: 'Muss /audio/transcriptions bereitstellen',
  ttsUrlHint: 'Muss /audio/speech bereitstellen',
  fastUrlHint: 'Muss /chat/completions mit Tool-Aufrufen und Bildeingabe bereitstellen',
  signedOut:
    'Sie sind nicht bei Genspark angemeldet. Melden Sie sich an, um Genspark für alle drei zu nutzen, oder tragen Sie unten eigene Anbieter ein.',
  notSetUp: 'Nicht eingerichtet',
  needsSignIn: 'Bei Genspark anmelden',
  needs: 'Nicht eingerichtet: {blocks}',
  prefsTitle: 'Einstellungen der Sprachsteuerung',
  shortcut: 'Tastenkürzel',
  shortcutHint:
    'Holt das Sprachfenster aus jeder Anwendung nach vorn. Klicken, dann die gewünschten Tasten drücken.',
  shortcutPress: 'Tasten drücken…',
  shortcutTaken: 'Eine andere Anwendung verwendet dieses Tastenkürzel.',
  shortcutReset: 'Zurücksetzen',
  pace: 'Tempo in anderen Anwendungen',
  paceHint:
    'Bei „Langsam“ folgt vor jedem Klick und Tastendruck eine Pause, damit Sie mitverfolgen können.',
  paceNormal: 'Normal',
  paceSlow: 'Langsam',
  notes: 'Merken',
  notesHint:
    'Gilt für jeden Befehl: wie Sie angesprochen werden, die Antwortsprache, bevorzugte Apps. Mit „Merke dir …“ fügen Sie per Sprache eine Zeile hinzu.',
} satisfies Record<keyof typeof zh, string>
