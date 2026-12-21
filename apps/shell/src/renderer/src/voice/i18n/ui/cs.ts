import type { zh } from './zh'

export const cs = {
  windowTitle: 'Hlasové ovládání (experimentální)',
  takeoverBadge: 'Hlasové ovládání pracuje · Esc zastaví',
  takeoverPaused: 'Čeká, dokud používáte myš nebo klávesnici · Esc zastaví',
  micTurnOn: 'Zapnout mikrofon',
  micTurnOff: 'Vypnout mikrofon',
  idle: 'Připraveno',
  listening: 'Poslouchám',
  hearing: 'Slyším vás…',
  transcribing: 'Rozpoznávám…',
  thinking: 'Pracuji…',
  replying: 'Mluvím…',
  micOffState: 'Mikrofon je vypnutý — kliknutím spustíte',
  noDocument: 'Není otevřený žádný dokument',
  fastNotReady:
    'Rychlý model není nastavený. Přihlaste se do Genspark, nebo ho vyplňte v Nastavení \u203a Obecné \u203a Modely hlasového ovládání.',
  asrNotReady:
    'Rozpoznávání řeči není nastavené, takže fungují jen psané příkazy. Přihlaste se do Genspark, nebo ho vyplňte v Nastavení \u203a Obecné \u203a Modely hlasového ovládání.',
  ttsNotReady:
    'Mluvené odpovědi nejsou nastavené, takže se odpovědi zobrazují jen jako text. Přihlaste se do Genspark, nebo je vyplňte v Nastavení \u203a Obecné \u203a Modely hlasového ovládání.',
  micDenied: 'Přístup k mikrofonu byl zamítnut.',
  micMissing: 'Nebyl nalezen žádný mikrofon. Připojte jej a zkuste to znovu.',
  micBusy: 'Mikrofon se nepodařilo otevřít. Možná jej používá jiná aplikace.',
  micSilent:
    'Z mikrofonu nepřichází žádný zvuk. Zkontrolujte, zda není ztlumený, nebo vyberte jiný.',
  micBlockedWindows:
    'Systém Windows blokuje mikrofon. Povolte desktopovým aplikacím přístup v části Nastavení > Soukromí a zabezpečení > Mikrofon.',
  microphone: 'Mikrofon',
  placeholder: 'Nebo napište příkaz',
  attach: 'Připojit soubory',
  removeFile: 'Odebrat',
  fileType: '{name}: tento typ souboru nelze připojit.',
  fileSize: '{name}: soubor je příliš velký.',
  fileCount: '{name}: je připojeno příliš mnoho souborů.',
  send: 'Odeslat',
  stop: 'Zastavit aktuální úlohu',
  clear: 'Vymazat konverzaci',
  stopped: 'Zastaveno.',
  done: 'Hotovo.',
  nothingDone: 'Nic se nezměnilo. Zkuste to říct jinak.',
  unfinished:
    'Úloha se zastavila před dokončením. Zkontrolujte, kam až došla, a řekněte, co zbývá.',
  title: 'Modely hlasového ovládání',
  asr: 'Rozpoznávání řeči',
  tts: 'Mluvené odpovědi',
  fast: 'Rychlý model',
  genspark: 'Genspark',
  main: 'Hlavní model',
  custom: 'Vlastní (kompatibilní s OpenAI)',
  voice: 'Hlas',
  asrGenspark: 'Rozpoznává, už když mluvíte, přes váš účet Genspark.',
  ttsGenspark: 'Hlasy přes váš účet Genspark.',
  fastGenspark:
    'DeepSeek V4.1 Flash Ultra-fast přes váš účet Genspark. Rozumí každému příkazu a vybírá akci.',
  fastMain:
    'Používá model vybraný v části „Model AI“ (nyní: {model}). Musí podporovat volání nástrojů a obrazový vstup; pomalejší model zpomalí každý příkaz.',
  fastMainNone: 'V části „Model AI“ zatím není nastavený žádný model.',
  fastMainSignIn:
    'Model vybraný v části „Model AI“ patří Gensparku. Přihlaste se do Genspark, nebo tam vyberte jiný model.',
  asrUrlHint: 'Musí poskytovat /audio/transcriptions',
  ttsUrlHint: 'Musí poskytovat /audio/speech',
  fastUrlHint: 'Musí poskytovat /chat/completions s voláním nástrojů a obrazovým vstupem',
  signedOut:
    'Nejste přihlášeni do Genspark. Přihlaste se a používejte Genspark pro všechny tři, nebo níže vyplňte vlastní poskytovatele.',
  notSetUp: 'Nenastaveno',
  needsSignIn: 'Přihlaste se do Genspark',
  needs: 'Nenastaveno: {blocks}',
  prefsTitle: 'Předvolby hlasového ovládání',
  shortcut: 'Zkratka',
  shortcutHint:
    'Vyvolá hlasové okno z libovolné aplikace. Klikněte a stiskněte požadované klávesy.',
  shortcutPress: 'Stiskněte klávesy…',
  shortcutTaken: 'Tuto zkratku používá jiná aplikace.',
  shortcutReset: 'Obnovit',
  pace: 'Tempo v jiných aplikacích',
  paceHint:
    'V pomalém režimu je před každým kliknutím a stiskem klávesy pauza, abyste mohli sledovat.',
  paceNormal: 'Normální',
  paceSlow: 'Pomalé',
  notes: 'Pamatovat si',
  notesHint:
    'Dodržuje se u každého příkazu: jak vás oslovovat, jazyk odpovědí, aplikace, které preferujete. Řekněte „zapamatuj si…“ a přidáte řádek hlasem.',
} satisfies Record<keyof typeof zh, string>
