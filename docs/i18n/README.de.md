<p align="center">
  <a href="https://genoffice.ai/">
    <picture>
      <source srcset="../assets/readme/hero-dark.webp" media="(prefers-color-scheme: dark)">
      <img src="../assets/readme/hero.webp" alt="GenOffice – die Open-Source-KI-Office-Suite: Docs, Sheets, Slides, PDF, Markdown und HTML mit integriertem KI-Panel" width="100%">
    </picture>
  </a>
</p>

<h1 align="center">GenOffice</h1>

<p align="center"><b>Die weltweit erste vollwertige Open-Source-KI-Office-Suite.</b><br>
Word-, Excel-, PowerPoint- und PDF-Dateien, bearbeitet von dir und deiner KI, gespeichert in den echten Formaten.</p>

<p align="center"><b>Neu:</b> <a href="#voice-control"><b>Sprachsteuerung — wie OpenAI Skydive, aber Open Source</b></a>.<br>
Sprich einen Befehl, und er bearbeitet die echte Datei — auf Mac, Windows und Linux. Standardmäßig ausgeschaltet.</p>

<p align="center"><b>Neu:</b> <a href="#narrated-video"><b>Folien, die sich selbst präsentieren — vertontes Video und Kurzfilm</b></a>.<br>
Aus einem Deck wird ein Video, das die Zuschauer hindurchführt — mit einer vorgefertigten Stimme oder deiner eigenen. Jeder Satz bleibt bearbeitbar.</p>

<p align="center">
  <a href="../../LICENSE"><img src="https://img.shields.io/github/license/genspark-ai/genoffice" alt="Lizenz: Apache-2.0"></a>
  <a href="https://github.com/genspark-ai/genoffice/releases/latest"><img src="https://img.shields.io/github/v/release/genspark-ai/genoffice" alt="Neueste Version"></a>
  <a href="https://github.com/genspark-ai/genoffice/releases"><img src="https://img.shields.io/github/downloads/genspark-ai/genoffice/total" alt="Downloads"></a>
  <a href="https://github.com/genspark-ai/genoffice/stargazers"><img src="https://img.shields.io/github/stars/genspark-ai/genoffice?style=flat" alt="GitHub-Sterne"></a>
  <a href="https://x.com/merrickbuilds"><img src="https://img.shields.io/badge/follow-%40merrickbuilds-000000?logo=x&logoColor=white" alt="@merrickbuilds auf X folgen"></a>
</p>

<p align="center"><a href="../../README.md">English</a> · <a href="README.es.md">Español</a> · <a href="README.pt-BR.md">Português</a> · <b>Deutsch</b> · <a href="README.fr.md">Français</a> · <a href="README.zh-CN.md">简体中文</a> · <a href="README.zh-TW.md">繁體中文</a> · <a href="README.ko.md">한국어</a> · <a href="README.ja.md">日本語</a> · <a href="README.ar.md">العربية</a> · <a href="README.ru.md">Русский</a> · <a href="README.it.md">Italiano</a> · <a href="README.nl.md">Nederlands</a> · <a href="README.pl.md">Polski</a> · <a href="README.cs.md">Čeština</a> · <a href="README.id.md">Bahasa Indonesia</a> · <a href="README.ms.md">Bahasa Melayu</a> · <a href="README.th.md">ไทย</a> · <a href="README.hi.md">हिन्दी</a> · <a href="README.he.md">עברית</a> · <a href="README.vi.md">Tiếng Việt</a> · <a href="README.tr.md">Türkçe</a> · <a href="README.hu.md">Magyar</a></p>

<p align="center">
  <a href="#download"><b>Download</b></a> ·
  <a href="#voice-control"><b>Sprachsteuerung</b></a> ·
  <a href="#narrated-video"><b>Vertontes Video</b></a> ·
  <a href="#skills"><b>Skills</b></a> ·
  <a href="#command-line-and-agent-skill"><b>CLI</b></a> ·
  <a href="#mcp-server"><b>MCP</b></a> ·
  <a href="https://genoffice.ai/"><b>Website</b></a> ·
  <a href="https://genoffice.ai/join"><b>Community</b></a> ·
  <a href="https://x.com/merrickbuilds"><b>X</b></a> ·
  <a href="../../PRIVACY.md"><b>Datenschutz</b></a>
</p>

GenOffice ist eine kostenlose Open-Source-Alternative zu Microsoft Office für
macOS, Windows und Linux. Es öffnet und speichert native `.docx`-, `.xlsx`-
und `.pptx`-Dateien, bearbeitet PDF, Markdown und HTML und stellt jedem
Dokument einen KI-Agenten zur Seite – keine angeflanschte Chat-Box, sondern
ein Editor, der die Datei liest, die Änderung vornimmt und genau zeigt, was
er verändert hat. ODF-Dateien (`.odt`, `.ods`, `.odp` und die
`.ott`/`.ots`/`.otp`-Vorlagen) öffnen als bearbeitbare OOXML-Kopien, ebenso
ältere Word-Dateien (`.doc`/`.dot`), Excel-97-Dateien (`.xls`),
PowerPoint-97–2003-Dateien (`.ppt`) und Hancom-Dokumente (`.hwp`, `.hwpx`);
diese Importe umfassen nur das Öffnen – gespeichert wird OOXML, nie das
Quellformat.

- **Echte Formate, byteerhaltend.** Nur das, was du bearbeitest, wird neu
  geschrieben. Alles andere in der Datei bleibt Byte für Byte erhalten,
  sodass Dokumente in Word, Excel und PowerPoint weiter funktionieren.
- **KI, die du überprüfen kannst.** Änderungen kommen als nachverfolgte
  Änderungen und Diffs mit Rückgängig-Funktion per Klick an. Tabellen
  erhalten echte Formeln statt eingefügter Zahlen. Präsentationen und Seiten
  werden direkt auf der Arbeitsfläche erzeugt und bleiben vollständig
  bearbeitbar. Blendest du eine Docs-Auswahl oder einen Sheets-Zellbereich
  für das Modell aus, sieht die KI nur einen benannten Platzhalter; die
  Originalwörter bleiben in der Datei und kommen zurück. Das Ausblenden gilt
  nur für die KI dieser App – die CLI, die MCP-Tools und der Headless-Export
  lesen die Datei direkt und sehen diese Wörter weiterhin.
- **Lokal von Grund auf.** Dateien werden auf deinem Rechner geöffnet,
  bearbeitet, gespeichert und konvertiert. PDF → Word / Excel / PowerPoint,
  Markdown → Word und HTML → Word laufen vollständig auf dem Gerät. Nur die
  KI-Aufrufe verlassen den Rechner – zu dem Anbieter, den du wählst.
- **Dateien nach ihrem Inhalt finden.** Der Startbildschirm durchsucht Namen,
  Ordner und Volltext deiner `.docx`-, `.xlsx`-, `.pptx`-, PDF-, Markdown- und
  HTML-Dateien über einen lokalen SQLite-Index, CJK inklusive. Optional werden
  die besten Treffer von **[TypeSafe Jev](https://typesafe.ai/)**, dem
  System-One-Bewertungsmodell, neu gereiht, sodass die Datei, die deine Frage
  beantwortet, an erster Stelle steht.
- **Frag deine Dateien, mit Quellen.** Markiere eine Reihe von Dokumenten mit
  einem Stern, und **Ask AI** auf dem Startbildschirm beantwortet Fragen über
  alle hinweg und nennt zu jeder Aussage die Datei dahinter, sodass du sie
  öffnen und nachprüfen kannst.
- **Deine Schlüssel oder keine.** Melde dich mit Genspark an und du brauchst
  keine Schlüssel, oder bring deinen eigenen Schlüssel für Claude, OpenAI,
  Gemini, DeepSeek, Kimi, GLM, Qwen, Doubao, MiniMax, Grok, Mistral,
  OpenRouter, Requesty, Opper, Cheaper Inference, Atlas Cloud oder jeden
  OpenAI-kompatiblen Endpunkt mit – auch lokale Server werden unterstützt.
- **Sprich mit ihm.** Sprachsteuerung, im Geist von OpenAI
  Skydive und Open Source: Sag "make a three-slide deck from this" oder
  "undo that", und GenOffice bearbeitet die geöffnete Datei. Standardmäßig
  ausgeschaltet — siehe [Sprachsteuerung](#voice-control).
- **Schick den Vortrag mit, nicht nur die Folien.** Slides schreibt zu jeder
  Folie ein Skript, spricht es ein und exportiert ein Video mit Untertiteln und
  einem Zeiger auf dem, wovon gerade die Rede ist — oder setzt das Deck zu
  einem Kurzfilm neu zusammen. Siehe [Folien, die sich selbst
  präsentieren](#narrated-video).
- **Skriptbar und bereit für Agenten.** Die App bringt eine
  `genoffice`-Befehlszeile und einen Skill für Claude Code, Codex, Cursor,
  Gemini CLI, GitHub Copilot, OpenCode und Windsurf mit, sodass ein
  Coding-Agent echte Office-Dateien auf deinem Rechner erstellen,
  konvertieren, lesen und bearbeiten kann, ohne ein Fenster zu öffnen.

**Los geht's:** [macOS](https://github.com/genspark-ai/genoffice/releases/latest) (Apple Silicon und Intel) ·
[Windows](https://github.com/genspark-ai/genoffice/releases/latest) (x64 und Arm) ·
[Linux](https://github.com/genspark-ai/genoffice/releases/latest) (deb, rpm, AppImage) —
Details und Voraussetzungen unter [Download](#download).

## <a id="voice-control"></a>Sprachsteuerung — wie OpenAI Skydive, aber Open Source

**Sag es, und GenOffice macht es — in der echten Datei.** Skydive hat gezeigt,
wie es sich anfühlen kann, mit dem eigenen Rechner zu sprechen. GenOffice bringt
dieselbe Idee in eine Office-Suite, deren Quellcode du lesen kannst: Sprich
einen Befehl, und er bearbeitet das geöffnete Dokument, baut daraus ein neues
und nimmt den letzten Schritt zurück, wenn du "undo that" sagst.

<img src="../assets/readme/voice-control-motion.webp" alt="Das Video zur GenOffice-Sprachsteuerung als stumme Schleife: Die Sprachsteuerung wird in den Einstellungen eingeschaltet, ein gesprochener Befehl färbt die September-Zellen über 100.000 rot und ein weiterer macht das rückgängig, aus der Arbeitsmappe entsteht eine Präsentation, deren Titel größer und blau wird, auf einem Whiteboard wird ein Flussdiagramm gezeichnet, und eine Landingpage für ein Café wird erstellt, umbenannt und umgefärbt" width="100%">

Alles im Video ist eine Aufzeichnung der App, die den Befehl aus der
Bildunterschrift ausführt; die Wartezeiten sind beschleunigt, und die Befehle
wurden von einem Skript an das Sprachfenster geschickt.

- **"Give every September figure above one hundred thousand a red background."**
  Auf dem Blatt landet eine bedingte Formatierung. **"Undo that."** — sie ist wieder weg.
- **"Make a three-slide deck from this."** Die Arbeitsmappe wird an Slides übergeben
  und kommt als bearbeitbare `.pptx` zurück. **"Make the title bigger and turn it blue."**
  Der Titel ändert sich auf der Folie vor deinen Augen.
- **"Open a whiteboard and draw our order approval flow."** Ein neues Whiteboard
  mit dem Swimlane-Diagramm darauf.
- **"Make a landing page for a small neighborhood coffee shop."** Eine Seite wird
  geschrieben, danach bearbeiten **"Change the shop name to Blue Door Coffee."** und
  **"Make the buttons green."** sie weiter.

|                   | GenOffice-Sprachsteuerung                                                          | OpenAI Skydive                   |
| ----------------- | ---------------------------------------------------------------------------------- | -------------------------------- |
| Läuft auf         | macOS, Windows, Linux                                                              | macOS (Windows in Arbeit)        |
| Quellcode         | Offen, Apache-2.0                                                                  | Geschlossen                      |
| Zugang            | Kostenlose App; mit Genspark anmelden oder eigene Modelle nutzen                   | ChatGPT Pro und Business Premium |
| Womit es arbeitet | Das in GenOffice geöffnete Dokument und andere Anwendungen unter macOS und Windows | Die Anwendungen auf deinem Mac   |

**Standardmäßig ausgeschaltet.** Schalte sie unter
**Settings › Voice** ein; in der Tab-Leiste
erscheint eine Mikrofon-Schaltfläche. Sprich, oder tippe denselben Befehl in das
Sprachfenster. Wenn du bei Genspark angemeldet bist, gehen deine Sprache und der
Befehl an Genspark, um erkannt und ausgeführt zu werden; andernfalls trage unter
**Settings › Voice › Voice control models** deine eigenen Modelle ein. Das
Modell entscheidet, wie es jeden Befehl ausführt, daher nimmt derselbe Satz
nicht immer denselben Weg — sag "undo that", wenn ein Schritt nicht das war, was
du gemeint hast. Das Bedienen anderer Anwendungen braucht die
Bedienungshilfen- und Bildschirmaufnahme-Berechtigung des Systems und ist unter
macOS und Windows verfügbar.

## <a id="narrated-video"></a>Folien, die sich selbst präsentieren — vertontes Video und Kurzfilm

**Ein Deck, das du verschickst, kommt ohne dich an. Jetzt kann es den Vortrag
mitbringen.** Slides schreibt, was ein Vortragender zu jeder Folie sagen würde,
spricht es Satz für Satz ein und exportiert eine `.mp4`, in der das Deck
präsentiert wird: Untertitel unter der Folie und ein Zeiger auf dem Diagramm,
der Zahl oder der Zeile, um die es im jeweiligen Satz geht. Schick sie einem
Kunden vor dem Call, der Kollegin, die das Meeting verpasst hat, oder
veröffentliche sie — niemand muss sich hinsetzen und etwas aufnehmen.

<img src="../assets/readme/slides-narrated-video-motion.webp" alt="Eine stumme Schleife, in der GenOffice Slides ein vertontes Video aus einem Launch-Deck mit acht Folien für eine erfundene Espressomaschine namens Brio One erstellt: In den Einstellungen für den Sprecherkommentar werden eine vorgefertigte Stimme, der Cursor als Zeiger und leise Musik gewählt, ein Satz im Skript einer Folie wird neu getippt und nur dieser Satz wird neu eingesprochen, das Video wird exportiert, das fertige Video zeigt einen Cursor, der sich zu dem bewegt, worum es im jeweiligen Satz geht, mit dem Satz als Untertitel, und ein Kurzfilm aus demselben Deck zeigt dessen wichtigste Zahlen" width="100%">

Alles in der Schleife ist eine Aufzeichnung der App; die Wartezeiten sind
beschleunigt, und die Schleife hat keinen Ton.

- **Ein Skript, keine Blackbox.** Das Skript jeder Folie steht direkt daneben
  im Script-Bereich. Tippe einen Satz neu, füge einen hinzu, richte ihn auf ein
  anderes Element oder lass die KI eine Folie umschreiben — nur die geänderten
  Sätze werden neu eingesprochen.
- **Eine vorgefertigte Stimme oder deine eigene.** Wähle eine der
  vorgefertigten Stimmen in mehreren Sprachen oder die Stimme, die du unter
  **Settings › Voice** aufgenommen hast. Lege das Tempo fest, wie das Video
  zeigt — ein Cursor, ein Markierungsrahmen oder ein Spotlight —, ob Untertitel
  erscheinen, und die Hintergrundmusik.
- **Zwei Arten von Video aus einem Deck.** Das **vertonte Video** geht die
  Folien so durch, wie du sie präsentieren würdest — für den Fall, dass es auf
  den Inhalt ankommt. Der **Kurzfilm** setzt das ganze Deck zu 20 bis 40
  Sekunden Bewegung mit Soundtrack neu zusammen — für den Fall, dass sich das
  Deck die Aufmerksamkeit erst verdienen muss.
- **Es bleibt ein Deck.** Skript und Sprecherkommentar werden in der `.pptx`
  gespeichert, die Datei lässt sich also weiterhin als Folien öffnen,
  bearbeiten und präsentieren.

Beides findest du in Slides auf dem Tab **Video**: **Create Narrated Video**,
dann **Export Video**; oder **Generate short film**. Für die Stimmen ist eine
Genspark-Anmeldung nötig, und den Kurzfilm schreibt das Modell, das im KI-Panel
eingestellt ist. Aus einem Terminal oder von einem Agenten aus spricht
`genoffice slides narrate deck.pptx` ein Deck auf dieselbe Weise ein — siehe
[Befehlszeile und Agent-Skill](#command-line-and-agent-skill).

## Demo

Sieben Apps, ein KI-Panel, eine Dateisuche mit Neureihung durch TypeSafe Jev,
ein Ask AI, das aus deinen mit Stern markierten Dateien mit Quellenangaben
antwortet, und eine Befehlszeile für deinen Coding-Agenten.
Jeder Screenshot zeigt die echte App auf macOS, wobei die KI durch den
Prompt gesteuert wird, den du im Panel nachlesen kannst.

### 1 · Docs – `.docx` öffnen und bearbeiten mit einer KI, die du überprüfen kannst

<table>
<tr>
<td width="50%"><img src="../assets/readme/docs-report.webp" alt="GenOffice Docs stellt eine zweispaltige Geschäftsberichtsseite mit vollbreitem Titelbild, schattierter KPI-Tabelle, Kopf- und Fußzeile bei 80 % Zoom mit eingeklapptem KI-Panel dar"></td>
<td width="50%"><img src="../assets/readme/docs-ai.webp" alt="GenOffice Docs: eine Unternehmensübersicht mit einem Banner-Bild; die KI hat die Übersicht gestrafft und einen neuen Abschnitt mit Aufzählungspunkten eingefügt, und das Panel bietet ein Rückgängig per Klick"></td>
</tr>
<tr>
<td><b>Öffnet die Datei genau so, wie Word sie layoutet</b> — zweispaltige Abschnitte, randlose Bilder, schattierte Tabellen, Kopf- und Fußzeilen, Seitenumbruch nach Words Zeilenmetrik. Formatvorlagen, Kommentare, nachverfolgte Änderungen, Formeln, Tinteneingaben und Inhaltssteuerelemente bleiben beim Roundtrip unverändert. Ein <b>Mailings</b>-Tab macht aus dem Dokument eine Seriendruck-Vorlage: eine <code>.xlsx</code>- oder <code>.csv</code>-Empfängerliste auswählen, echte <code>MERGEFIELD</code>s einfügen, Datensatz für Datensatz in der Vorschau prüfen und zu einem Dokument oder einer <code>.docx</code> pro Datensatz zusammenführen.</td>
<td><b>Frag nach der Änderung</b> — die KI liest die Blöcke, die sie braucht, schreibt die Übersicht neu und fügt einen neuen Abschnitt mit Aufzählungspunkten ein. Jeder KI-Durchgang ist ein Snapshot, den du zurücksetzen kannst; ist <b>Änderungen nachverfolgen</b> aktiviert, kommen die Bearbeitungen als Word-typische Überarbeitungen an. Frag stattdessen nach einer Mindmap, und die Antwort ist ein interaktives Diagramm des gesamten Dokuments: einklappbare Zweige, Zoomen und Verschieben, ein Klick auf einen Knoten stellt eine Anschlussfrage, und Belege springen zu dem Block zurück, aus dem sie stammen.</td>
</tr>
</table>

### 2 · Sheets – `.xlsx` mit echten Formeln und Diagrammen statt eingefügter Zahlen

<table>
<tr>
<td width="50%"><img src="../assets/readme/sheets-ai.webp" alt="GenOffice Sheets: die KI hat ein Summary-Tabellenblatt mit Umsatz nach Region und Kategorie über SUMIF-Formeln sowie ein Säulendiagramm hinzugefügt und meldet 43 angewendete Änderungen mit einer Rückgängig-Schaltfläche"></td>
<td width="50%"><img src="../assets/readme/sheets-qa.webp" alt="GenOffice Sheets: auf die Frage, welche Region den Q2-Umsatz anführte, antwortet die KI mit Europa samt Aufschlüsselung nach Kategorie und verlinkt die verwendeten Zellen als Belege, neben dem Orders-Tabellenblatt"></td>
</tr>
<tr>
<td><b>Bau es</b> — aus einem einzigen Satz fügt der Agent ein Summary-Tabellenblatt mit echten <code>SUMIF</code>s nach Region und Kategorie hinzu, fügt ein Säulendiagramm ein und wendet die 43 Änderungen als einen einzigen, rückgängig machbaren Vorgang an.</td>
<td><b>Frag es</b> — Fragen zur Arbeitsmappe werden mit der Begründung und den genau verwendeten Zellen als klickbare Belege beantwortet. Im Hintergrund: eine hausgemachte Rust-<code>.xlsx</code>-Engine, Pivot-Tabellen, Datenschnitte, bedingte Formatierung, Formel-Tracing und Bilder, die als native Rich Values von Excel in Zellen eingebettet sind — Excel zeigt sie beim erneuten Öffnen weiterhin in der Zelle. Zellnotizen können ein Bild tragen, das unter dem Notiz-Popup erscheint.</td>
</tr>
</table>

### 3 · Slides – vom Prompt zur `.pptx`-Präsentation

<img src="../assets/readme/slides-generate.webp" alt="Zeitraffer von GenOffice Slides bei der Erstellung des Investoren-Decks für Aurora Home: Die KI plant die Storyline im Panel, die Folien erscheinen nacheinander auf der Leinwand, und das fertige Deck endet mit dem abschließenden Ask" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/slides-cover.webp" alt="GenOffice Slides: die Titelfolie einer von der KI erstellten Investoren-Präsentation für Aurora Home auf der Arbeitsfläche, mit dem ursprünglichen Ein-Zeilen-Prompt und der Zusammenfassung der KI im Panel, was sie erstellt hat"></td>
<td width="50%"><img src="../assets/readme/slides-ai.webp" alt="GenOffice Slides: die gestaltete Abschlussfolie derselben 11-Folien-Präsentation, mit der Miniaturansicht-Leiste links und dem KI-Panel, das den Handlungsbogen zusammenfasst"></td>
</tr>
<tr>
<td><b>Eine Zeile rein</b> — „Erstelle eine 10-Folien-Investoren-Präsentation für Aurora Home…“. GenOffice plant den Handlungsbogen, recherchiert die Zahlen und entwirft jede Folie direkt auf der Arbeitsfläche als echte <code>.pptx</code>.</td>
<td><b>Eine fertige Präsentation raus</b> — elf gestaltete Folien mit einheitlicher Typografie, Bildsprache und einem abschließenden Call-to-Action; weiter bearbeiten mit Master-Folien, Layouts, intelligenten Hilfslinien und zerstörungsfreiem Zuschneiden, oder das Panel bitten, neu zu stylen, umzuschreiben und neu zu ordnen. Füge eine <code>.glb</code> ein, und daraus wird ein echtes 3D-Modell: Im Editor drehst du es per Ziehen, gespeichert wird es so, wie PowerPoint 3D speichert, und in PowerPoint bleibt es 3D.</td>
</tr>
</table>

**Slide Show → Record** spricht das Deck Folie für Folie ein, mit Pause und
Fortsetzen. Der Sprecherkommentar und die dabei gemessenen automatischen
Folienwechsel-Zeiten werden in der `.pptx` gespeichert, und PowerPoint gibt
sie genauso wieder. Wenn du das Deck lieber für dich einsprechen lassen
möchtest, siehe [Folien, die sich selbst präsentieren](#narrated-video).

### 4 · PDF – PDF-Text direkt bearbeiten, PDF lokal in Word konvertieren

<table>
<tr>
<td width="50%"><img src="../assets/readme/pdf-edit.webp" alt="GenOffice PDF: Der Textbearbeitungsmodus umrahmt jeden Textblock auf der Seite zur direkten Bearbeitung, während das KI-Panel eine Frage zum Bericht mit Seitenangaben beantwortet"></td>
<td width="50%"><img src="../assets/readme/pdf-convert.webp" alt="GenOffice Docs zeigt ein Word-Dokument, das lokal aus dem PDF des Helios-Quartalsberichts konvertiert wurde, geöffnet in einem zweiten Tab neben dem Original-PDF"></td>
</tr>
<tr>
<td><b>Direkt auf der Seite bearbeiten</b> — der Textbearbeitungsmodus umrahmt jeden Textblock zum direkten Neutippen; der Inhaltsstream wird über PDFium mit den Originalschriften neu geschrieben, nicht mit einer überdeckenden Anmerkung. Frag die KI zu einem langen Bericht und erhalte Antworten mit Seitenangaben.</td>
<td><b>Lokal konvertieren</b> — <b>PDF-Konverter → PDF zu Word</b> erzeugt eine bearbeitbare <code>.docx</code>, die neben der Quelle in Docs geöffnet wird, mit intakten Überschriften, Kennzahlenzeilen und Absätzen. Die Ziele Excel und PowerPoint funktionieren genauso; gescannte Seiten laufen durch die System-OCR.</td>
</tr>
</table>

### 5 · HTML – ein KI-Seiten- und UI-Builder, zuerst das Design-Briefing

Sag, wofür die Seite gedacht ist und für wen. Die KI schlägt zunächst ein
**Design-Briefing** vor – Aufhänger, Farbpalette, Typografie und
Stilrichtungen – und baut dann eine einzige, in sich geschlossene `.html`-Datei
nach diesen Vorgaben.

<img src="../assets/readme/html-restyle-motion.webp" alt="Zeitraffer von GenOffice HTML beim Neugestalten der Lumen-Landingpage: Eine einzige Restyle-Anfrage im Panel verwandelt die dunkle Midnight Studio-Seite in die warme Solar Daybreak-Version, während jeder Abschnitt und der gesamte Text unverändert bleiben" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/html-ai.webp" alt="GenOffice HTML: eine generierte Landingpage für eine Solar-Schreibtischlampe in der dunklen Stilrichtung „Midnight Studio“, gezeigt in der Live-Vorschau mit dem KI-Panel, das die gerade erstellte Seite zusammenfasst"></td>
<td width="50%"><img src="../assets/readme/html-restyle.webp" alt="Dieselbe Lumen-Landingpage, von der KI in die warme Stilrichtung „Solar Daybreak“ umgestylt: Papierhintergrund, Serifen-Überschriften und ein Orange-Akzent, wobei jeder Abschnitt und der gesamte Text erhalten bleiben"></td>
</tr>
<tr>
<td><b>Aus einem Prompt generiert</b> — ein kräftiger Hero-Bereich, Feature-Karten, Preise und ein Warteliste-Formular für Lumen, gebaut in der Stilrichtung „Midnight Studio“. Klick auf ein beliebiges Element, um es umzustylen, doppelklicke, um Text zu bearbeiten, oder wechsle in die CodeMirror-Quellansicht.</td>
<td><b>Gleiches Design, neue Richtung</b> — eine einzige <b>Restyle</b>-Anfrage tauscht die Vorgaben des Briefings aus, und die Seite folgt: warmes Papier, editorielle Serifenschrift, sonnenoranger Akzent, ohne dass etwas neu geschrieben wird. Im Vollbild präsentieren oder als PDF oder natives, bearbeitbares Word-Dokument exportieren.</td>
</tr>
</table>
<table>
<tr>
<td width="50%"><img src="../assets/readme/html-dashboard.webp" alt="GenOffice HTML: ein generiertes persönliches Dashboard-UI für eine freiberufliche Designerin im warmen Leinen-Stil, mit einer linken Leiste, einer Begrüßung in Serifenschrift und vier Kennzahlen-Karten"></td>
<td width="50%"><img src="../assets/readme/html-report.webp" alt="GenOffice HTML: ein generierter Datenreport zum E-Auto-Markt im Broadsheet-Stil, mit einem Serifen-Kopf, einer Schlagzeile von 17,3 Millionen und einer Kennzahlenzeile"></td>
</tr>
<tr>
<td><b>UI-Mockups</b> — die Vorlage „Personal Dashboard“ macht aus einer Persona ein funktionierendes Layout: linke Leiste, Begrüßung, Sparkline für abrechenbare Stunden, Rechnungs- und Auslastungskarten – alles echtes HTML, das du direkt an eine Entwicklerin oder einen Entwickler weitergeben kannst.</td>
<td><b>Datengeschichten</b> — die Vorlage „Data Report“ baut ein editorielles Broadsheet: Serifen-Kopf, eine Schlagzeilenzahl, eine durch Linien abgetrennte Kennzahlenzeile, eingebettete SVG-Diagramme und eine Methodik-Notiz.</td>
</tr>
</table>

### 6 · Markdown – ein Block-Editor für einfaches `.md`, mit Ask AI

<table>
<tr>
<td width="50%"><img src="../assets/readme/markdown-ai.webp" alt="GenOffice Markdown: In einem ausgewählten Absatz erscheint ein Ask-AI-Popover mit einer eingegebenen Anweisung und Vorschlags-Chips wie „Polish“, „Make more concise“, „Expand“ und „Fix grammar“, außerdem den Schaltflächen „Send now“ und „Add to queue“"></td>
<td width="50%"><img src="../assets/readme/markdown-render.webp" alt="GenOffice Markdown stellt ein Launch-Notes-Dokument mit einer Tabelle, einem Mermaid-Flussdiagramm und einer Aufgabenliste dar, mit den Start-Prompts des KI-Panels links"></td>
</tr>
<tr>
<td><b>Ask AI zu einer Auswahl</b> — markiere eine beliebige Textstelle, und ein <b>Ask AI</b>-Chip erscheint: eine Anweisung eingeben oder einen Vorschlag auswählen, sofort senden, oder mehrere verankerte Änderungen in eine Warteschlange legen und in einem Durchgang ausführen. Denselben Einstiegspunkt gibt es in jeder App.</td>
<td><b>Gerendert, gespeichert als reines Markdown</b> — Überschriften, Listen, Tabellen, Bilder, Codeblöcke und Mermaid-Diagramme in einem Tiptap-Block-Editor, zurückgeschrieben als reines <code>.md</code>, mit einem vollständig lokalen Markdown-→-Word-Export.</td>
</tr>
</table>

**Verlinkte Notizen, wie Obsidian sie macht.** `[[wiki links]]` führen per
Klick zu der Notiz, die sie benennen, die Eingabe von `[[` bietet eine
Vervollständigung der Notiznamen an, und `![[…]]` bettet eine Notiz oder ein
Bild inline ein. Ein **Backlinks**-Panel listet jede Notiz auf, die auf die
geöffnete verweist, und die **Graph**-Ansicht bildet die Verknüpfungen des
gesamten Vaults ab.

### <a id="7--search--find-the-file-that-answers-the-question-with-typesafe-jev"></a>7 · Suche – die Datei finden, die die Frage beantwortet, mit TypeSafe Jev

Jede Datei in deinem Arbeitsordner wird auf dem Gerät indexiert: Namen, Ordner
und der extrahierte Text von Word-, Excel-, PowerPoint-, PDF-, Markdown- und
HTML-Dateien, in einem SQLite-Volltextindex mit CJK-fähiger Tokenisierung.
Schalte **Jev search reranking** ein, und die 20 besten lokalen Treffer werden
von [TypeSafe Jev](https://typesafe.ai/blog/introducing-system-one-models-and-jev)
bewertet, dem System-One-Modell, das in einem einzigen Aufruf pro Dokument
einen kalibrierten Relevanzwert zurückgibt, statt Text zu generieren. Die
Liste wird nach diesem Wert neu sortiert; schlägt der Aufruf fehl oder läuft
er in ein Timeout, bleibt die lokale Reihenfolge bestehen.

<img src="../assets/readme/search-jev-motion.webp" alt="Bildschirmaufnahme des GenOffice-Startbildschirms: Die Eingabe von laptop refresh policy listet zuerst eine Browser-Cache-Richtlinie, einen Brand-Refresh-Plan und einen Zeitplan für Dashboard-Aktualisierungen auf, während das Dokument mit den Ausstattungsstandards an letzter Stelle steht; die Einstellungsseite zeigt das eingeschaltete Jev search reranking unter KI-Medien & Suche mit dem TypeSafe-Endpunkt; dieselbe Suche zeigt danach das Dokument mit den Ausstattungsstandards an erster Stelle, mit einem Jev-Badge neben der Trefferzahl" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/search-jev-before-after.webp" alt="Zwei Ergebnislisten für die Suchanfrage laptop refresh policy nebeneinander: Ohne Jev stehen der Zeitplan für Dashboard-Aktualisierungen, der Brand-Refresh-Plan und die Richtlinie zum Leeren des Browser-Caches vorn, und das Dokument mit den Ausstattungsstandards des Unternehmens steht an fünfter Stelle; mit Jev steht das Dokument mit den Ausstattungsstandards, das den dreijährigen Austauschzyklus für Laptops nennt, an erster Stelle"></td>
<td width="50%"><img src="../assets/readme/search-jev-settings.webp" alt="GenOffice-Einstellungen, Seite KI-Medien & Suche: der Block Local file search mit dem Schalter Jev search reranking, der Endpunktauswahl zwischen OpenRouter und TypeSafe und dem Feld für den API-Schlüssel"></td>
</tr>
<tr>
<td><b>Gleiche Wörter, andere Antworten</b> — „laptop refresh policy“ trifft Wort für Wort auf eine Richtlinie zum Leeren des Browser-Caches, einen Brand-Refresh-Plan und einen Zeitplan für Dashboard-Aktualisierungen, sodass das Volltext-Ranking sie nach vorn stellt. Jev liest die Auszüge und setzt das Dokument mit den Ausstattungsstandards, das den dreijährigen Austauschzyklus nennt, an die Spitze. Das <b>Jev</b>-Badge neben der Trefferzahl zeigt an, wenn die Reihenfolge vom Modell stammt.</td>
<td><b>Standardmäßig aus, ein Schalter zum Einschalten</b> — Einstellungen → KI-Medien & Suche → Local file search. Wähle OpenRouter oder TypeSafe direkt, füge einen Schlüssel ein, klicke auf Test connection. Nur wenn der Schalter an ist, verlassen Auszüge der besten Treffer das Gerät; der Index selbst nie.</td>
</tr>
</table>

### 8 · Ask AI – deine mit Stern markierten Dateien, beantwortet mit Quellen

Markiere die Dateien, mit denen du arbeitest, mit einem Stern, und **Ask AI**
auf dem Startbildschirm behandelt sie als Wissensbasis. Stell eine Frage in
normaler Sprache; der Agent durchsucht die markierten Dateien, liest
diejenigen, die er braucht, und antwortet mit einem Beleg nach jeder Aussage.
Klick auf einen Beleg, und die Datei öffnet sich in der passenden App. Hänge
Dateien per Ziehen, Einfügen oder über das **+**-Menü an die Frage an – Bilder
gehen als visuelle Eingabe an das Modell –, und jede Frage bleibt als eigene
Unterhaltung erhalten: zwischen ihnen wechseln, eine neue beginnen, eine
löschen – die Liste übersteht einen Neustart.

<img src="../assets/readme/home-ask-ai-motion.webp" alt="Bildschirmaufnahme von GenOffice Ask AI: Auf dem Startbildschirm wird die Frage quick summary, what drove our Q3 growth and how did Asia-Pacific perform eingegeben; der Agent liest zwei mit Stern markierte Dateien und antwortet mit dem Start des Aurora X1 und der Expansion im Asien-Pazifik-Raum, wobei auf jede Aussage ein Beleg-Chip folgt, der den Quartalsbericht oder die Arbeitsmappe mit den regionalen Umsätzen nennt; ein Klick auf den Chip der Arbeitsmappe öffnet sie in Sheets mit hervorgehobener Asien-Pazifik-Zeile" width="100%">

Ask AI durchsucht denselben lokalen Volltextindex wie die
[Suche](#7--search--find-the-file-that-answers-the-question-with-typesafe-jev)
und liest Dateien seitenweise, sodass das Modell nur die Treffer und die
Passagen sieht, die es angefordert hat – über den Anbieter, den du gewählt
hast. Es kann außerdem die integrierte `genoffice`-CLI aufrufen, um Dateien
direkt zu erstellen; jede erscheint als Artefakt-Karte unter der Antwort, und
ein Klick öffnet sie.

### 9 · CLI – dein Coding-Agent steuert GenOffice, auf deinem Rechner

GenOffice bringt eine `genoffice`-Befehlszeile und einen Agent-Skill mit.
Installiere den Skill, und Claude Code, Codex, Cursor, Gemini CLI, GitHub
Copilot, OpenCode oder Windsurf können echte Office-Dateien über dieselben
Engines wie die Apps erstellen, konvertieren, lesen und bearbeiten, ohne ein
Fenster zu öffnen.

<img src="../assets/readme/cli-deck-in-app.webp" alt="GenOffice Slides zeigt eine Sonnensystem-Präsentation mit acht Folien, die ein Coding-Agent über die genoffice-Befehlszeile erstellt hat: die Titelfolie auf der Arbeitsfläche, acht Miniaturansichten links und das geöffnete KI-Panel" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/cli-slides-grid.webp" alt="Die acht gerenderten Folien der Sonnensystem-Präsentation nebeneinander: Titel, Zeitleiste der Erforschung, vier Kennzahlen, Balkendiagramm der Planetendurchmesser, Gesteinsplaneten gegen Riesen, die 99,8 % der Sonne als Hero-Zahl, das Raster der vier Riesen und die Kernaussagen"></td>
<td width="50%"><img src="../assets/readme/cli-integrations.webp" alt="GenOffice-Einstellungen, Seite Integrationen: der genoffice-Skill ist in Claude Code installiert, mit Installieren-Schaltflächen neben Codex und Cursor"></td>
</tr>
<tr>
<td><b>Ein Prompt an deinen Agenten</b> — „Erstelle eine Präsentation mit acht Folien über das Sonnensystem.“ Der Agent liest den Skill, schreibt ein Stylesheet, eine Gliederung und eine Seitenspezifikation pro Folie, generiert die beiden Fotos mit <code>genoffice image</code> und lässt <code>genoffice slides check</code> alles zurückweisen, was überläuft oder sich überlappt, bevor <code>genoffice create</code> die <code>.pptx</code> zusammensetzt und <code>slides render</code> pro Folie ein PNG zum Anschauen zurückgibt.</td>
<td><b>Einmal installieren, unter Einstellungen → Integrationen</b> — GenOffice listet die Coding-Agenten auf, die es auf diesem Rechner findet, und schreibt den Skill in jeden, den du auswählst. Oder lade den Skill als Zip herunter oder führe <code>npx skills add genspark-ai/genoffice</code> aus. Befehle und der vollständige Workflow stehen unter <a href="#command-line-and-agent-skill">Befehlszeile und Agent-Skill</a>.</td>
</tr>
</table>

### 10 · MCP – dieselben Tools über das Model Context Protocol

Jeder `genoffice`-Befehl ist auch ein MCP-Tool. Claude Code, Claude Desktop,
Cursor und jeder andere MCP-Client können `genoffice mcp` selbst starten,
ganz ohne Skill-Installation und ohne geöffnetes Fenster, und erhalten 29
Tools plus die Op-Referenzen als Ressourcen. Ein zweiter HTTP-Server in der
App lässt einen Agenten ein Word-Dokument in einem sichtbaren Editor-Tab
aufbauen, während du zusiehst.

<img src="../assets/readme/mcp-deck-motion.webp" alt="Zeitraffer von Claude Code beim Bau einer achtseitigen Investoren-Präsentation über erneuerbare Energien über den genoffice-MCP-Server: sucht nach Abbildungen und Fotos, prüft jedes Kandidatenbild mit media, deck_start schreibt das Stylesheet und die Gliederung, deck_page fügt Seite für Seite eine geprüfte Seite hinzu, deck_build stellt die .pptx zusammen und slides_render liefert ein Bild jeder Folie zurück; die fertige Präsentation öffnet sich danach in GenOffice Slides" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/mcp-deck-in-app.webp" alt="GenOffice Slides zeigt die achtseitige Präsentation Renewable Energy 2026, die Claude Code über den genoffice-MCP-Server erstellt hat: die Titelfolie mit einem Foto eines Windparks auf der Arbeitsfläche und acht Miniaturansichten links"></td>
<td width="50%"><img src="../assets/readme/mcp-integrations.webp" alt="GenOffice-Einstellungen, Seite Integrationen, MCP-Teil: der einzeilige claude mcp add-Befehl für Claude Code, der JSON-Block für Cursor, Claude Desktop und andere MCP-Clients, und die Option für den lokalen HTTP-Server darunter"></td>
</tr>
<tr>
<td><b>Ein Prompt, 38 Tool-Aufrufe, kein Terminal</b> — „Erstelle eine achtseitige Investoren-Präsentation über erneuerbare Energien im Jahr 2026, mit einem echten Foto auf dem Titelblatt und überall sonst, wo ein Foto hilft.“ Der Agent holt die Abbildungen und die Fotos mit <code>search</code>, fragt <code>media</code>, ob jedes Kandidatenbild eine echte Fotografie ist, ruft <code>deck_start</code> mit einem Stylesheet und einer Gliederung auf, dann <code>deck_page</code> einmal pro Folie; jede Seite wird gegen die Gliederung und die Palette geprüft, bevor sie behalten wird, <code>deck_build</code> stellt die <code>.pptx</code> zusammen, <code>slides_audit</code> sucht nach Überlauf, <code>slides_render</code> liefert pro Folie ein PNG als Bildinhalt zurück, den das Modell ansehen kann, und <code>deck_replace</code> überarbeitet die drei Seiten, die ihm nicht gefallen haben.</td>
<td><b>Einmal verbinden, unter Einstellungen → Integrationen</b> — kopiere die <code>claude mcp add</code>-Zeile für Claude Code oder den JSON-Block in Cursor, Claude Desktop oder einen anderen MCP-Client. Option B schaltet den lokalen HTTP-Server für den sichtbaren Word-Editor ein. Beides wird unter <a href="#mcp-server">MCP-Server</a> beschrieben.</td>
</tr>
</table>

### 11 · Alte Dateien — auch `.doc`, `.xls` und `.ppt` aus den 2000ern lassen sich öffnen

Eine Word-97–2003-Datei `.doc`, eine Excel-Datei `.xls` oder eine PowerPoint-Datei `.ppt` öffnet sich als konvertierte `.docx`-, `.xlsx`- oder `.pptx`-Kopie, die auf deinem Rechner entsteht; die Originaldatei wird nie verändert. Bilder, Tabellen, Formeln, Zahlenformate, Füllungen und Layout bleiben erhalten. Was jedes Format behält und was verloren geht, steht unter [Alte Formate und ODF-Dateien öffnen als konvertierte Kopien](#legacy-and-odf-files-open-as-converted-copies).

<img src="../assets/readme/legacy-formats-motion.webp" alt="Zeitraffer: GenOffice öffnet die .ppt-, .doc- und .xls-Dateien eines fiktiven Geschäftsberichts 2004, danach eine Folie in PowerPoint neben der konvertierten Präsentation in GenOffice" width="100%">

### 12 · Whiteboard — von einem Satz zum Diagramm, und die KI bearbeitet es weiter

Beschreibe ein System, einen Prozess oder ein Team, und die KI zeichnet es als Objekte aufs Board, die du verschieben und umgestalten kannst: Flussdiagramme, Swimlanes, Organigramme, Mindmaps, Schichtenarchitekturen und Sequenzdiagramme. Frag noch einmal, und sie färbt um, verschiebt, verbindet oder kommentiert, was schon da ist. Visio-Zeichnungen (`.vsdx`) öffnen sich als bearbeitbare Objekte, Mermaid-, draw.io- und Excalidraw-Dateien lassen sich importieren, und ein Board wird als PNG, SVG, PDF oder Visio exportiert – oder landet direkt auf einer Docs-Seite oder einer Slides-Folie.

<img src="../assets/readme/whiteboard-ai-motion.webp" alt="Zeitraffer des GenOffice-Whiteboards: Aus einem Satz im KI-Panel wird ein vierschichtiges Architekturdiagramm eines Onlineshops; eine zweite Anfrage färbt den Zahlungspfad orange und fügt eine Haftnotiz hinzu; danach fügt das Exportpanel das Board in eine neue Slides-Präsentation ein" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/whiteboard-ai-edit.webp" alt="GenOffice-Whiteboard: das Architekturdiagramm mit orangefarbenem Zahlungspfad und einer Haftnotiz, daneben das KI-Panel mit den angewendeten Änderungen"></td>
<td width="50%"><img src="../assets/readme/whiteboard-into-slides.webp" alt="GenOffice Slides: eine neue Präsentation mit dem Bild des Whiteboard-Diagramms auf der ersten Folie"></td>
</tr>
<tr>
<td><b>Bearbeiten per Anfrage</b> — „Färbe alles auf dem Zahlungspfad orange und füge neben dem Diagramm eine Haftnotiz hinzu.“ Die Antwort listet auf, was sich ändert (<i>Edit 4 · Add 1</i>), und nichts bewegt sich, bevor du es anwendest.</td>
<td><b>Vom Board in die Präsentation</b> — Export board → Insert into Slides setzt ein Bild des Boards auf eine Folie. Dasselbe Panel exportiert PNG, SVG, PDF und Visio <code>.vsdx</code>.</td>
</tr>
</table>

## Warum GenOffice

- **Open Source**, Apache-2.0, offen entwickelt auf GitHub.
- **Läuft auf deinem Rechner.** Native Apps für macOS, Windows und Linux;
  Dateien bleiben auf deiner Festplatte, und jede Bearbeitung, jedes Speichern
  und jede Konvertierung findet auf deinem Rechner statt.
- **Echte Office-Dateien.** Native `.docx`, `.xlsx` und `.pptx`, byteerhaltend:
  Teile der Datei, die du nicht angefasst hast, werden unverändert kopiert.
- **Eine KI, die das Dokument selbst bearbeitet.** Nachverfolgte Änderungen in
  Docs, echte Formeln und Diagramme in Sheets, Folien werden direkt auf die
  Arbeitsfläche gezeichnet, und jeder KI-Schritt hinterlässt einen Snapshot,
  den du zurückrollen kannst.
- **Dein Modell, dein Schlüssel.** Melde dich mit Genspark an oder bring einen
  eigenen Schlüssel für Claude, OpenAI, Gemini, DeepSeek und mehr mit – lokale
  Server und jeder OpenAI-kompatible Endpunkt sind ebenfalls möglich.
- **PDF richtig gemacht.** Text direkt auf der Seite bearbeiten und PDF lokal
  in Word, Excel oder PowerPoint konvertieren, mit System-OCR für Scans.
- **Auch Markdown und HTML**, mit demselben KI-Panel und lokalem Export nach
  Word.
- **Suche, die die Antwort findet, nicht das Stichwort.** Volltextsuche über
  jedes Dokument in deinen Ordnern, auf dem Gerät indexiert, mit optionaler
  Neureihung durch TypeSafe Jev, das System-One-Bewertungsmodell.
- **Ask AI über deine Dateien hinweg.** Markiere die wichtigen Dateien mit
  einem Stern und stelle Fragen in normaler Sprache; jede Antwort nennt die
  Datei, aus der sie stammt – einen Klick entfernt.
- **Skills.** Mitgelieferte Skills oder deine eigene `SKILL.md`, angehängt über das **+**-Menü jedes KI-Panels.
- **Skriptbar.** Eine `genoffice`-Befehlszeile, ein Agent-Skill und ein
  MCP-Server stellen jede Engine in den Dienst von Claude Code, Claude
  Desktop, Codex, Cursor und anderen Agenten – weiterhin auf dem Gerät.
- **Kostenlos**, für Einzelpersonen wie für Teams.

## KI-Backends

**Mit Genspark anmelden**, und es gibt nichts zu konfigurieren:
Modellaufrufe laufen über den Genspark-Proxy (die Modellfamilien Claude, GPT
und Gemini), und die Agenten erhalten Web- und Bildsuche, Bildgenerierung
sowie Bild-/Audio-/Videoanalyse.

**Oder bring deinen eigenen Schlüssel mit.** Unter Einstellungen → KI stehen
Claude, OpenAI, Gemini, DeepSeek, Kimi, GLM, Qwen, Doubao, MiniMax, Grok,
Mistral, OpenRouter, Requesty, Opper, Cheaper Inference, Atlas Cloud, SiliconFlow, PPIO, Command Code und OpenCode Zen/Go zur Wahl, plus ein freier Slot für
jeden OpenAI-kompatiblen Endpunkt (Basis-URL + Schlüssel), einschließlich
lokaler Modell-Server. Suche und Medien haben eigene Anbieter je Fähigkeit
unter **KI-Medien & Suche**: Serper, Serply, SearchApi, Tavily, Parallel, Keenable, Exa oder
Firecrawl für die Websuche und OpenAI, Gemini, Doubao/Seedream, GLM,
Grok, Qwen, MiniMax, Stability, FLUX oder jeder OpenAI-kompatible Bild-Endpunkt für
Bildgenerierung und Bild-/Videoanalyse sowie DeepSeek V4.1 Flash für die
Bildanalyse.

**TypeSafe Jev** reiht die Dateisuche des Startbildschirms neu. Schalte unter
**KI-Medien & Suche → Local file search** die Option Jev search reranking ein
und wähle einen Endpunkt: [OpenRouter](https://openrouter.ai/typesafe) (Modell
`typesafe/jev-1.13`) oder die eigene API von TypeSafe. Der Schlüssel wird nur
auf diesem Gerät gespeichert. Die Funktion ist standardmäßig aus; ist sie an,
werden die Auszüge der 20 besten lokalen Treffer zur Bewertung gesendet, und
sonst verlässt nichts den Rechner.

**Parallel** funktioniert ohne Konto: Sein kostenloses Search MCP
(ratenbegrenzt) ist die Standard-Websuche, wann immer weder eine
Genspark-Anmeldung noch ein Suchschlüssel konfiguriert ist, und es läuft vor
dem DuckDuckGo-Scraping. Wähle Parallel unter Websuche und gib einen
[Parallel](https://platform.parallel.ai/)-Schlüssel ein, um stattdessen die
Search API zu nutzen. Auch Keenable kommt ohne Schlüssel aus; ein Schlüssel
hebt nur die Ratenlimits.

Die gesamte Suite bringt ein helles, ein dunkles und einen
Systemdesign-Modus mit. Designs ändern nur, was auf dem Bildschirm zu sehen
ist: Exporte, Ausdrucke und gespeicherte Dateien behalten immer die eigenen
Farben des Dokuments.

## <a id="skills"></a>Skills

Ein Skill ist eine `SKILL.md`, die der KI sagt, wie sie eine Aufgabe gut erledigt: einen Wochenbericht, eine NDA, einen Unterrichtsplan.
GenOffice liefert eine Sammlung mit und nimmt deine eigenen an, im selben Format, das Coding-Agenten verwenden.

- **Einstellungen → Skills.** Einen empfohlenen Skill **installieren** oder einen Ordner, ein Zip oder eine einzelne `SKILL.md` **importieren**. Beim Import wird nichts ausgeführt. Der Tab **Alle** listet den ganzen empfohlenen Katalog an einem Ort auf, mit Beschreibungen in der Sprache der App.
- **Im Chat.** Das **+**-Menü neben dem Eingabefeld eines KI-Panels öffnen, **Skills** wählen, einen ankreuzen, senden. Der Skill geht nur mit dieser Nachricht mit.

---

## <a id="command-line-and-agent-skill"></a>Befehlszeile und Agent-Skill

Alles, was die Apps mit einer Datei tun können, kann die
`genoffice`-Befehlszeile aus einem Terminal heraus: Word, Excel, PowerPoint,
PDF, Markdown und HTML inspizieren, konvertieren, erstellen, lesen und
bearbeiten – auf denselben Engines, ohne Fenster. Sie wird mit GenOffice
installiert, braucht keine eigene Laufzeitumgebung und schickt nie ein
Dokument irgendwohin. Zusammen mit dem mitgelieferten **Agent-Skill** macht
sie aus einem Coding-Agenten einen Dokumentenarbeiter, der echte
Office-Dateien statt Markdown-Näherungen liefert.

**Funktioniert mit:** Claude Code, Codex, Cursor, Gemini CLI, GitHub Copilot,
OpenCode und Windsurf von Haus aus, mit jedem anderen Agenten, der Skills
liest, sowie über den [MCP-Server](#mcp-server) mit Claude Desktop und jedem
MCP-Client.

### Skill installieren

| Wie                                           | Was passiert                                                                                                                                                                                                             |
| --------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| **Einstellungen → Integrationen** in der App  | Listet die auf diesem Rechner gefundenen Agenten auf; ein Klick schreibt den Skill in jeden, den du auswählst. Eine **Aktualisieren**-Schaltfläche erscheint, wenn eine GenOffice-Version einen neueren Skill mitbringt. |
| **Als Zip herunterladen** auf derselben Seite | Das Layout, das claude.ai, die Claude-Desktop-Apps und andere Assistenten als hochgeladenen Skill akzeptieren.                                                                                                           |
| `npx skills add genspark-ai/genoffice`        | Installiert aus diesem Repository in jeden Skills-kompatiblen Agenten.                                                                                                                                                   |

Starte dann einen neuen Chat und bitte um ein Dokument. Der Skill bringt dem
Agenten bei, wann er zu `genoffice` greifen soll, wie er eine Datei vor dem
Bearbeiten liest und wie er seine eigene Arbeit prüft.

### Schnellstart im Terminal

```bash
genoffice --version
genoffice info report.docx --json                  # headings and blocks; or sheets, slides, pages
genoffice convert report.md --to pdf               # md/html/docx/xlsx/pptx → pdf, pdf → docx/xlsx/pptx/md/html, odt/ods/odp → docx/xlsx/pptx, doc/dot → docx, ppt → pptx, …
genoffice create --type docx --from notes.md --out notes.docx
genoffice create --type xlsx --from table.json --out sales.xlsx   # "=SUM(B2:B9)" cells stay live formulas
genoffice docs read report.docx --range 0-9 --json # then `docs apply --ops edits.json` edits in place
genoffice docs compare original.docx revised.docx --out redline.docx   # the differences as tracked Word revisions
genoffice render report.docx --out shots/          # one PNG per page, to look at what you made
genoffice open sales.xlsx                          # hand the result to the editor
```

Jeder Befehl gibt eine einzeilige Zusammenfassung aus, oder mit `--json` ein
einzelnes JSON-Objekt. Bearbeitungen sind atomar: Eine zurückgewiesene
Operation lässt die Datei unangetastet und kommt mit einer erklärenden
Fehlermeldung zurück. `genoffice help` listet die aktuellen Befehle auf; die
vollständige Referenz steht in
[packages/cli/README.md](../../packages/cli/README.md).

### Was der Agent tatsächlich ausführt

Die Sonnensystem-Präsentation in der [Demo](#demo) brauchte einen einzigen Prompt
in Claude Code. Dahinter folgte der Agent dem gestuften Workflow des Skills,
und die CLI prüfte jede Stufe, bevor die nächste begann:

```bash
genoffice capabilities --json                        # which cloud tools GenOffice has configured
genoffice guide slides design                        # the deck workflow and layout library
genoffice image "the eight planets in a row …" --aspect 16:9 --out deck/assets/cover.jpg
genoffice slides check deck/outline.json --json      # 8 pages, no findings
genoffice slides check deck/pages/01.json --json     # builds one slide, audits overflow and overlap
…                                                    # one page file per slide, fixed until each check is clean
genoffice create --type pptx --spec deck/pages --outline deck/outline.json --out deck/solar-system.pptx --json
genoffice slides render deck/solar-system.pptx --out deck/shots --json
genoffice slides audit deck/solar-system.pptx --json    # 8 slides, no layout issues
genoffice slides replace deck/solar-system.pptx --slide 4 --spec deck/pages/05.json --json
genoffice open deck/solar-system.pptx
```

Innerhalb von `genoffice` findet kein Modellaufruf statt: Der Agent denkt,
die CLI baut und prüft, und das Ergebnis öffnet sich in GenOffice oder
PowerPoint als gewöhnliche `.pptx`.

### <a id="mcp-server"></a>MCP-Server

Dieselben Befehle stehen auch als
[Model-Context-Protocol](https://modelcontextprotocol.io)-Tools zur
Verfügung, für Assistenten, die kein Terminal ausführen können oder denen du
lieber keins gibst. Es gibt zwei Wege hinein, beide mit kopierfertigen
Snippets unter **Einstellungen → Integrationen → MCP**:

| Weg                                 | Was es ist                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                 |
| ----------------------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| **A · `genoffice mcp`** (empfohlen) | Ein Stdio-Server, den der Assistent selbst startet; GenOffice muss dafür nicht geöffnet sein. Ein Tool pro Befehl (`info`, `convert`, `create_docx`, `create_xlsx`, `create_pptx`, `create_pdf`, `docs_read` / `docs_apply` / `docs_check`, `sheet_*`, `slides_*`, `render`, `guide`, `search`, `image`, `media`, `open`) plus der gestufte Deck-Ablauf `deck_start` → `deck_page` → `deck_build` → `deck_replace`. Ops, Specs und Markdown werden inline übergeben, sodass auch ein Client ohne Dateisystem funktioniert. |
| **B · Lokaler HTTP-Server**         | Läuft innerhalb der GenOffice-App unter `http://127.0.0.1:3093/mcp` (Streamable HTTP, mit Legacy-SSE). Seine Tools steuern einen sichtbaren Word-Editor-Tab: `create_session`, `insert_content`, `replace_blocks`, `apply_ops`, `read_document`, `save_session`, und du siehst zu, wie das Dokument entsteht. Standardmäßig aus; im selben Einstellungsbereich einschalten.                                                                                                                                                |
| **C · `genoffice mcp --http`**      | Der Stdio-Toolsatz als Streamable-HTTP-Server für Clients auf anderen Rechnern: ein Container, eine Sandbox, ein gemeinsam genutzter Rechner in deinem Netzwerk. Dateien reisen mit den Aufrufen: `PUT /files/<name>` lädt eine hoch und gibt eine URL zurück, jeder `file`-Parameter akzeptiert eine http(s)-URL, und ein Tool, das eine Datei schreibt, gibt sie als Download-URL zurück sowie, wenn sie klein ist, die Bytes als MCP-Ressource. `--host 0.0.0.0` öffnet ihn für das Netzwerk, `--token` schützt ihn.    |

```bash
# Claude Code
claude mcp add --transport stdio genoffice -- genoffice mcp
```

```jsonc
// Cursor, Claude Desktop or any other MCP client
{ "mcpServers": { "genoffice": { "command": "genoffice", "args": ["mcp"] } } }
```

```bash
# On the machine that has GenOffice (private network; add --token for a shared box)
genoffice mcp --http 3093 --host 0.0.0.0 --token "$GENOFFICE_MCP_TOKEN"

# From the client: upload, then use the URL wherever a tool takes a file
curl -T report.docx -H "Authorization: Bearer $GENOFFICE_MCP_TOKEN" http://server:3093/files/
#   → { "url": "http://server:3093/files/<id>/report.docx", ... }
#   docs_read({ "file": "http://server:3093/files/<id>/report.docx" })
#   docs_apply(...) → output_url, downloadable with curl -o
```

Über HTTP erhält jede Sitzung einen privaten Arbeitsordner, relative Pfade
und Deck-Ordner werden darin aufgelöst, `open` wird nicht angeboten, und ohne
gesetztes `GENOFFICE_ALLOWED_ROOTS` können die Tools den eigenen Dateispeicher
des Servers nicht verlassen. `render`, `convert` nach PDF und `create_pdf`
starten weiterhin einen versteckten GenOffice-Prozess, daher braucht ein
Headless-Host die installierte App und ein virtuelles Display (`xvfb-run`).

`genoffice` ist hier die CLI, die in der App enthalten ist (unter macOS
`/Applications/GenOffice.app/Contents/Resources/cli/genoffice`; der
Einstellungsbereich zeigt den genauen Pfad für deine Installation an). Der
Server bringt seine eigenen Workflow-Anweisungen mit und stellt die
Op-Referenzen als `genoffice://guide/*`-Ressourcen bereit, sodass kein
Skill nötig ist; der Skill und der MCP-Server können nebeneinander
bestehen, und der Assistent wählt einen davon. Cloud-Funktionen (`search`,
`image`, `media`) laufen weiterhin über den in GenOffice konfigurierten
Anbieter; alles andere läuft lokal, und `GENOFFICE_ALLOWED_ROOTS`
beschränkt jedes Tool auf die Ordner, die du angibst.

Die Präsentation über erneuerbare Energien aus der [Demo](#demo) zeigt, wie ein
einzelner Prompt in Claude Code mit nur dem `genoffice`-MCP-Server auf
Protokollebene aussieht:

```text
capabilities · guide(slides, spec) · guide(slides, design)
search(query) ×4                         → IEA, BNEF and IRENA figures for the slides
search(query, images) ×7 · media(url, ask) ×7
                                         → candidate photos, each one checked to be a real photograph
deck_start(dir, style, outline)          → outline checked: 8 pages to write
deck_page(dir, 0, page) … deck_page(dir, 7, page)
                                         → each page checked against the outline and the palette; one page sent again
deck_build(dir, out)                     → renewables-2026.pptx, no image failures
slides_audit(file) · slides_render(file, out)
                                         → no layout findings; 8 PNGs come back as image content
deck_replace(dir, n, page) ×3 · slides_render(file, out)
                                         → three pages fixed after looking at the renders
```

Achtunddreißig Aufrufe, etwa dreizehn Minuten, und der Assistent hat nie
ein Terminal angefasst: Die Abbildungen, die Fotos, die Guides, die
Prüfungen und die Renderings liefen alle als MCP-Tool-Ergebnisse. Nur
`search` und `media` haben die Maschine verlassen, zum in GenOffice
konfigurierten Provider.

## <a id="download"></a>Download

| Plattform                            | Voraussetzungen                                       | Download                                                                                    |
| ------------------------------------ | ----------------------------------------------------- | ------------------------------------------------------------------------------------------- |
| **macOS** – Apple Silicon (arm64)    | macOS 11+                                             | [Neueste `.dmg` (arm64)](https://github.com/genspark-ai/genoffice/releases/latest)          |
| **macOS** – Intel (x64)              | macOS 11+                                             | [Neueste `.dmg` (x64)](https://github.com/genspark-ai/genoffice/releases/latest)            |
| **Windows** (x64, die meisten PCs)   | Windows 10+, Intel/AMD                                | [Neuester `-x64.exe`-Installer](https://github.com/genspark-ai/genoffice/releases/latest)   |
| **Windows** auf Arm (ARM64)          | Windows 11 auf Arm (Snapdragon X und Ähnliche)        | [Neuester `-arm64.exe`-Installer](https://github.com/genspark-ai/genoffice/releases/latest) |
| **Linux** – Debian / Ubuntu          | x86_64, glibc 2.34+ (Ubuntu 22.04 oder neuer)         | [Neueste `.deb`](https://github.com/genspark-ai/genoffice/releases/latest)                  |
| **Linux** – Fedora / RHEL / openSUSE | x86_64, glibc 2.34+ (Fedora 35+, RHEL 9+, Leap 15.6+) | [Neueste `.rpm`](https://github.com/genspark-ai/genoffice/releases/latest)                  |
| **Linux** – andere Distributionen    | x86_64, glibc 2.34+, FUSE 2                           | [Neueste `.AppImage`](https://github.com/genspark-ai/genoffice/releases/latest)             |

Alle Builds stammen aus `main`; die macOS- und Windows-Installer sind
signiert. Ältere Versionen findest du auf der Seite
[Releases](https://github.com/genspark-ai/genoffice/releases).

<details>
<summary><b>Installation unter Linux</b></summary>

Das deb-Paket wird mit apt installiert – es zieht die Abhängigkeiten nach
und fügt GenOffice dem Anwendungsmenü hinzu:

```bash
sudo apt install ./genoffice_<version>_amd64.deb
```

Installiere auf Fedora / RHEL-Familie / openSUSE stattdessen das rpm-Paket:

```bash
sudo dnf install ./genoffice-<version>.x86_64.rpm     # Fedora / RHEL family
sudo zypper install ./genoffice-<version>.x86_64.rpm  # openSUSE
```

Das deb- und das rpm-Paket fügen außerdem leere Vorlagen für Dolphin unter
KDE Plasma hinzu: Rechtsklick in einem Ordner → **Neu erstellen** listet
_GenOffice Document_, _GenOffice Spreadsheet_ und _GenOffice Presentation_
auf. Sie liegen in `/usr/share/templates` und werden mit dem Paket entfernt.

Das AppImage läuft direkt: installiere die FUSE-2-Laufzeit
(`sudo apt install libfuse2`; auf Ubuntu 24.04 heißt das Paket
`libfuse2t64`), mache die Datei ausführbar und starte sie dann:

```bash
chmod +x GenOffice-<version>.AppImage
./GenOffice-<version>.AppImage
```

Auf einem Chromebook laufen dieselben Pakete in der Linux-Umgebung (Crostini) — Details in [docs/platforms/chromeos.md](../platforms/chromeos.md).

</details>

## Wie es funktioniert

Sieben Electron-Apps — Docs, Sheets, Slides, PDF, Markdown, HTML und die
Tab-Shell — teilen sich eine Engine-Schicht aus reinen TypeScript-Paketen
plus einem Rust-Sidecar für `.xlsx`. Die Originaldatei ist immer die Quelle
der Wahrheit: Änderungen werden als eng begrenzte Patches angewendet, und
alles, was der Editor nicht berührt hat, überlebt den Roundtrip unverändert.

```
open docx ─► archive original by hash (never touched)
          ─► parse word/document.xml into a block tree, each block anchored to its original XML
          ─► Tiptap editor (manual + AI editing, dirty tracking)
save      ─► dirty blocks → OOXML fragments (referencing existing styles only)
          ─► splice into the original document.xml; untouched blocks keep their bytes
          ─► repack the zip; every other entry is copied byte-for-byte
```

Die Paket-für-Paket-Tour (docx-/pptx-Engines, `pdf2docx`, `html2docx`, der
Agent-Kern und die Provider) findest du in
[CONTRIBUTING.md](../../CONTRIBUTING.md#engine-packages).

### <a id="legacy-and-odf-files-open-as-converted-copies"></a>Alte Formate und ODF-Dateien öffnen als konvertierte Kopien

Formate, die GenOffice nicht zurückschreiben kann – ältere Word-Dateien
`.doc`/`.dot`, Hancom `.hwp`/`.hwpx`, Excel 97 `.xls`, `.tsv`, ältere
PowerPoint-Dateien `.ppt` und die OpenDocument-Familie (`.odt`, `.ott`,
`.ods`, `.ots`, `.odp`, `.otp`) – sind Importe, keine nativen Dateien.
Beim Öffnen wird eine solche Datei auf deinem Rechner in eine `.docx`-,
`.xlsx`- oder `.pptx`-Kopie konvertiert, und diese Kopie wird geöffnet; das
Original wird nie wieder gelesen und nie geschrieben.

- Docs und Slides fragen zuerst, wohin die Kopie soll (standardmäßig die
  gleichnamige `.docx`/`.pptx` neben dem Original), sodass jedes spätere
  Speichern dort landet. Eine `.ppt` wird mit ihren Mastern, Formgeometrien,
  Füllungen, Bildern und Textformatierungen konvertiert, sodass die
  Präsentation so aussieht, wie PowerPoint sie gezeigt hat; Notizen,
  Animationen, Übergänge und Hyperlinks werden noch nicht übernommen.
- Sheets öffnet die konvertierte Arbeitsmappe sofort und leitet das erste
  Speichern über „Speichern unter“ in eine neue `.xlsx`. `.csv` ist die
  Ausnahme: Sie behält ihre Identität, und Speichern schreibt die Werte
  zurück in die `.csv`, wie Excel es tut.
- Die Konvertierung ist eine Einbahnstraße und kann Funktionen verlieren, die
  das Quellformat kennt, OOXML aber nicht. `.doc`, `.ppt`, `.hwp` und die
  ODF-Formate zeigen einen Bestätigungsdialog, der darauf hinweist; mit
  „Convert without asking next time“ überspringst du ihn, und „Ask before
  converting legacy files“ unter Einstellungen → Allgemein schaltet ihn
  wieder ein.

## Entwicklung

```bash
npm install
npm run fixtures     # generate test .docx fixtures
npm test             # engine + app unit tests (docs/sheets/slides need no display)
npm run typecheck    # tsc --noEmit across every workspace
npm run dev          # all six editors + shell against Vite dev servers
npm run dev:docs     # a single app (same pattern works per workspace)
npm run dist:mac     # package macOS dmg (regenerates third-party notices)
npm run dist:win     # package Windows nsis installer
npm run dist:linux   # package Linux AppImage + deb + rpm
```

Die Sheets-App benötigt zusätzlich eine Rust-Toolchain für ihren
xlsx-Sidecar (`cargo` im PATH); `npm run build -w @genoffice/sheets`
kompiliert ihn automatisch. Die Prüfungen, die jede Änderung bestehen muss,
und wie Pull Requests landen, stehen in
[CONTRIBUTING.md](../../CONTRIBUTING.md).

## Community

GenOffice wird aktiv weiterentwickelt, und dein Feedback prägt es mit.

- **Melde einen Bug oder wünsche dir ein Feature** in
  [GitHub Issues](https://github.com/genspark-ai/genoffice/issues).
- **Tritt dem GenOffice-Gruppenchat** auf
  [GenTeam](https://genoffice.ai/join) bei, um mit dem Team und anderen
  Nutzern zu sprechen.
- **Folge [@merrickbuilds](https://x.com/merrickbuilds) auf X** für
  Release-Notes, Demos und das, was als Nächstes gebaut wird.
- **Gib dem Repo einen Stern**, wenn dir GenOffice nützlich ist – das ist
  die beste Art, das Projekt zu unterstützen.

## FAQ

<details>
<summary><b>Ist GenOffice kostenlos?</b></summary>

Ja. GenOffice ist kostenlos und Open Source unter der Apache-2.0-Lizenz –
keine Testversion, keine kostenpflichtige Stufe für die Apps selbst.

</details>

<details>
<summary><b>Kann GenOffice Microsoft Word-, Excel- und PowerPoint-Dateien öffnen?</b></summary>

Ja. GenOffice öffnet und speichert native `.docx`-, `.xlsx`- und
`.pptx`-Dateien. Das Speichern ist byteerhaltend: Teile der Datei, die du
nicht angefasst hast, werden Byte für Byte zurückgeschrieben, sodass
Dokumente in Microsoft Office weiter funktionieren.
Ältere `.doc`/`.dot`-, `.xls`- und `.ppt`-Dateien lassen sich ebenfalls
öffnen, als konvertierte `.docx`/`.xlsx`/`.pptx`-Kopien – siehe [Alte Formate
und ODF-Dateien öffnen als konvertierte
Kopien](#legacy-and-odf-files-open-as-converted-copies).

</details>

<details>
<summary><b>Funktioniert GenOffice offline?</b></summary>

Die Dokumentbearbeitung ist vollständig lokal – Dateien verlassen deinen
Rechner nie, um geöffnet, bearbeitet, gespeichert oder konvertiert zu
werden. Die KI-Funktionen (Agenten, Suche, Bildwerkzeuge) benötigen eine
Netzwerkverbindung, entweder über eine Genspark-Anmeldung oder deinen
eigenen Modell-API-Schlüssel.

</details>

<details>
<summary><b>Kann GenOffice PDF-Dateien bearbeiten?</b></summary>

Ja – echte PDF-Text- und Bildbearbeitung, die den Seiteninhalts-Stream unter
Erhalt der Originalschriften neu schreibt, statt überdeckender Anmerkungen.

</details>

<details>
<summary><b>Kann GenOffice PDF in Word, Excel oder PowerPoint konvertieren?</b></summary>

Ja – vollständig lokal: zeichenweise Extraktion über PDFium plus
geometriebasierte Layoutanalyse, kein Cloud-Dienst, kein Upload. Auch
gescannte Seiten werden abgedeckt: Unter macOS und Windows liest die
System-OCR sie aus, sodass sie zu bearbeitbarem Text statt zu einem
Seitenbild konvertiert werden.

</details>

<details>
<summary><b>Kann ich mein eigenes KI-Modell oder meinen eigenen API-Schlüssel verwenden?</b></summary>

Ja. Neben der schlüssellosen Genspark-Anmeldung unterstützt GenOffice das
Mitbringen eigener Schlüssel für Claude, OpenAI, Gemini, DeepSeek, Kimi,
GLM, Qwen, Doubao, MiniMax, Grok, Mistral, OpenRouter, Requesty, Opper, Cheaper Inference, Atlas Cloud und OpenCode Zen/Go,
plus jeden OpenAI-kompatiblen Endpunkt – einschließlich lokaler
Modell-Server. Suche, Bildgenerierung und Bild-/Videoanalyse benötigen
eigene Schlüssel unter Einstellungen → KI-Medien & Suche.

</details>

<details>
<summary><b>Kann ich das KI-Panel ausschalten?</b></summary>

Ja. Unter Einstellungen → KI gibt es den Schalter **Show the AI sidebar**.
Ist er aus, blendet jeder Editor die Seitenleiste aus; neue Dokumente öffnen
sie nicht mehr von selbst. Eine ausdrückliche KI-Aktion – eine
Menüband-Schaltfläche, ein Menüeintrag – öffnet das Panel für dieses Dokument
weiterhin, und nach dem Schließen ist es wieder ausgeblendet.

</details>

<details>
<summary><b>Kann GenOffice HTML in Word konvertieren?</b></summary>

Ja – **Als Word exportieren** in der HTML-App erzeugt vollständig lokal
eine native, bearbeitbare `.docx`. Die Seite wird im eingebauten Chromium
gerendert und auf echte Word-Strukturen reduziert: Überschriften, Absätze,
Listen, Tabellen, Karten, KPI-Zeilen, Formularfelder und Seitenhintergründe;
nur visuelle Elemente ohne Word-Entsprechung (Diagramme, Icons, dekorierte
Boxen) werden als Bilder eingebettet.

</details>

<details>
<summary><b>Kann ich GenOffice aus Claude Code, Codex, Cursor oder einem Skript steuern?</b></summary>

Ja. GenOffice installiert eine `genoffice`-Befehlszeile, die dieselben
Engines ohne Fenster ausführt: Dokumente aus einem Terminal oder einem Skript
inspizieren, konvertieren, erstellen, lesen und bearbeiten, mit
`--json`-Ausgabe für Programme. Der mitgelieferte Agent-Skill bringt Claude
Code, Codex, Cursor, Gemini CLI, GitHub Copilot, OpenCode und Windsurf bei,
sie zu nutzen; installiere ihn unter **Einstellungen → Integrationen**. Siehe
[Befehlszeile und Agent-Skill](#command-line-and-agent-skill).

</details>

<details>
<summary><b>Erfasst GenOffice irgendwelche Daten?</b></summary>

Offizielle gepackte Builds senden standardmäßig begrenzte Nutzungsanalysen,
und du kannst die Übermittlung jederzeit unter Einstellungen → Allgemein
deaktivieren. Die Analysen senden niemals Dokumentinhalte, Dateinamen,
Dateipfade, Kontoidentität oder E-Mail-Adressen. Die vollständigen Angaben
zu Ereignissen und Daten stehen in
[GenOffice-Datenschutz](../../PRIVACY.md).

</details>

## Sicherheit

Die Sicherheitsarchitektur der Prozesse (Renderer-Sandboxing,
IPC-Validierung, Filterung externer Links) und die Bedrohungsmodelle für
KI-generierte Inhalte stehen in [SECURITY.md](../../SECURITY.md).

## Danksagungen

GenOffice wäre ohne diese Open-Source-Projekte nicht möglich:

- [Electron](https://www.electronjs.org/) – die Desktop-Laufzeitumgebung für jede App.
- [Univer](https://github.com/dream-num/univer) (Apache-2.0) – der
  Tabellenkalkulations-UI-Kern, den Sheets erweitert.
- [PDFium](https://pdfium.googlesource.com/pdfium/) (BSD-3-Clause, gebündelt
  über [@embedpdf/pdfium](https://github.com/embedpdf/embed-pdf-viewer)) –
  die Content-Stream-Engine hinter der echten PDF-Text- und
  Bildbearbeitung.
- [pdf.js](https://github.com/mozilla/pdf.js) (Apache-2.0) und
  [pdf-lib](https://github.com/Hopding/pdf-lib) (MIT) – PDF-Rendering und
  Dokumentenzusammenstellung.
- [Tiptap](https://tiptap.dev/) / [ProseMirror](https://prosemirror.net/) –
  die Block-Editoren in Docs und Markdown.
- [CodeMirror](https://codemirror.net/) (MIT) – der Quelltext-Editor in HTML.
- [Konva](https://konvajs.org/) – Canvas-Rendering für Slides und
  Sheets-Diagramme.
- [HarfBuzz](https://github.com/harfbuzz/harfbuzz) (wasm) –
  Text-Shaping-Metriken für komplexe Schriftsysteme.
- [calamine](https://github.com/tafia/calamine) und
  [IronCalc](https://github.com/ironcalc/IronCalc) – die Lese- und
  Berechnungsschichten des Rust-xlsx-Sidecars.
- [libeot](https://github.com/umanwizard/libeot) (MPL-2.0) – der
  MicroType-Express-Decoder für eingebettete PowerPoint-Schriften, nach
  TypeScript portiert.
- [rhwp](https://github.com/edwardkim/rhwp) (MIT) – liest binäre
  `.hwp`-Dokumente für den Hancom-Import in HWPX ein; sein WebAssembly-Build
  enthält die Rust-Crates und die Volexity-Portierung von hwp-extract, die in
  den Drittanbieter-Hinweisen aufgeführt sind. „한글“, „한컴“, „HWP“ und „HWPX“
  sind eingetragene Marken von Hancom Inc.; GenOffice steht in keiner
  Verbindung zu Hancom.
- [React](https://react.dev/) (MIT) – die UI-Schicht jeder App.
- [Mermaid](https://mermaid.js.org/) (MIT) und [KaTeX](https://katex.org/)
  (MIT) – Diagramme und Mathematik in Markdown und Docs.
- [opentype.js](https://opentype.js.org/) (MIT) – Font-Parsing für Metriken
  und Glyphen-Lookups.
- [JSZip](https://stuk.github.io/jszip/) (MIT) und
  [fast-xml-parser](https://github.com/NaturalIntelligence/fast-xml-parser)
  (MIT) – die OOXML-Container- und XML-Schichten.
- [Fluent UI System Icons](https://github.com/microsoft/fluentui-system-icons)
  (MIT) – das Icon-Set in den Menübändern.
- [electron-updater](https://www.electron.build/) (MIT) – In-App-Updates.
- Die Schriften Liberation, Carlito, Caladea und Noto CJK (OFL/Apache-2.0) –
  mitgelieferte Dokumentschriften.

`npm run notices` erzeugt die gebündelte Zusammenfassung der
Drittanbieter-Lizenzen neu (`tools/gen-third-party-notices.mjs`); alle
Laufzeitabhängigkeiten stehen unter MIT/Apache-2.0/BSD-3-Clause/OFL.

## Lizenz

GenOffice steht unter der [Apache License 2.0](../../LICENSE), mit einer
Ausnahme: Das Verzeichnis `ee/` ist für zukünftige Enterprise-Module
reserviert und unterliegt der
[GenOffice Enterprise License](../../ee/LICENSE).

Die Namen und Logos GenOffice und Genspark sind Marken von Mainfunc, Inc.
Die Apache-2.0-Lizenz gewährt keine Berechtigung zu ihrer Nutzung (siehe
Abschnitt 6); Forks sollten ihr eigenes Branding verwenden.
