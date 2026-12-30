<p align="center">
  <a href="https://genoffice.ai/">
    <picture>
      <source srcset="../assets/readme/hero-dark.webp" media="(prefers-color-scheme: dark)">
      <img src="../assets/readme/hero.webp" alt="GenOffice — la suite Office AI open source: Docs, Sheets, Slides, PDF, Markdown e HTML con un pannello AI integrato" width="100%">
    </picture>
  </a>
</p>

<h1 align="center">GenOffice</h1>

<p align="center"><b>La prima suite office AI open source e completa al mondo.</b><br>
File Word, Excel, PowerPoint e PDF, modificati da te e dalla tua AI, salvati negli stessi formati reali.</p>

<p align="center"><b>Novità:</b> <a href="#voice-control"><b>controllo vocale — come OpenAI Skydive, ma open source</b></a>.<br>
Pronuncia un comando e GenOffice modifica il file reale, su Mac, Windows e Linux. Disattivato per impostazione predefinita.</p>

<p align="center"><b>Novità:</b> <a href="#narrated-video"><b>slide che si presentano da sole — video narrato e cortometraggio</b></a>.<br>
Una presentazione diventa un video che accompagna chi guarda dall'inizio alla fine, con una voce predefinita o con la tua. Ogni frase resta modificabile.</p>

<p align="center">
  <a href="../../LICENSE"><img src="https://img.shields.io/github/license/genspark-ai/genoffice" alt="License: Apache-2.0"></a>
  <a href="https://github.com/genspark-ai/genoffice/releases/latest"><img src="https://img.shields.io/github/v/release/genspark-ai/genoffice" alt="Latest release"></a>
  <a href="https://github.com/genspark-ai/genoffice/releases"><img src="https://img.shields.io/github/downloads/genspark-ai/genoffice/total" alt="Downloads"></a>
  <a href="https://github.com/genspark-ai/genoffice/stargazers"><img src="https://img.shields.io/github/stars/genspark-ai/genoffice?style=flat" alt="GitHub stars"></a>
  <a href="https://x.com/merrickbuilds"><img src="https://img.shields.io/badge/follow-%40merrickbuilds-000000?logo=x&logoColor=white" alt="Follow @merrickbuilds on X"></a>
</p>

<p align="center"><a href="../../README.md">English</a> · <a href="README.es.md">Español</a> · <a href="README.pt-BR.md">Português</a> · <a href="README.de.md">Deutsch</a> · <a href="README.fr.md">Français</a> · <a href="README.zh-CN.md">简体中文</a> · <a href="README.zh-TW.md">繁體中文</a> · <a href="README.ko.md">한국어</a> · <a href="README.ja.md">日本語</a> · <a href="README.ar.md">العربية</a> · <a href="README.ru.md">Русский</a> · <b>Italiano</b> · <a href="README.nl.md">Nederlands</a> · <a href="README.pl.md">Polski</a> · <a href="README.cs.md">Čeština</a> · <a href="README.id.md">Bahasa Indonesia</a> · <a href="README.ms.md">Bahasa Melayu</a> · <a href="README.th.md">ไทย</a> · <a href="README.hi.md">हिन्दी</a> · <a href="README.he.md">עברית</a> · <a href="README.vi.md">Tiếng Việt</a> · <a href="README.tr.md">Türkçe</a> · <a href="README.hu.md">Magyar</a></p>

<p align="center">
  <a href="#download"><b>Download</b></a> ·
  <a href="#voice-control"><b>Controllo vocale</b></a> ·
  <a href="#narrated-video"><b>Video narrato</b></a> ·
  <a href="#skills"><b>Skills</b></a> ·
  <a href="#command-line-and-agent-skill"><b>CLI</b></a> ·
  <a href="#mcp-server"><b>MCP</b></a> ·
  <a href="https://genoffice.ai/"><b>Sito web</b></a> ·
  <a href="https://genoffice.ai/join"><b>Community</b></a> ·
  <a href="https://x.com/merrickbuilds"><b>X</b></a> ·
  <a href="../../PRIVACY.md"><b>Privacy</b></a>
</p>

GenOffice è un'alternativa gratuita e open source a Microsoft Office per
macOS, Windows e Linux. Apre e salva file nativi `.docx`, `.xlsx` e `.pptx`,
permette di modificare PDF, Markdown e HTML, e affianca un agente AI a ogni
documento — non una chat incollata a fianco, ma un editor che legge il file,
applica la modifica e ti mostra esattamente cosa ha toccato. I file ODF
(`.odt`, `.ods`, `.odp` e i modelli `.ott`/`.ots`/`.otp`) si aprono come copie
OOXML modificabili, e così anche i vecchi file Word `.doc`/`.dot`, Excel 97
`.xls` e PowerPoint 97–2003 `.ppt` e i documenti Hancom (`.hwp`, `.hwpx`);
le importazioni sono di sola apertura — il salvataggio scrive OOXML, mai il
formato di origine.

- **Formati reali, preservati byte per byte.** Viene riscritto solo ciò che
  modifichi. Tutto il resto del file resta identico byte per byte, così i
  documenti continuano a funzionare in Word, Excel e PowerPoint.
- **AI che puoi controllare.** Le modifiche arrivano come revisioni tracciate
  e diff con ripristino a un clic. I fogli di calcolo ottengono formule live,
  non numeri incollati. Le presentazioni e le pagine vengono generate
  direttamente sulla canvas e restano completamente modificabili. Nascondi al
  modello una selezione in Docs o un intervallo di celle in Sheets e l'AI vede
  solo un segnaposto con nome; le parole originali restano nel file e tornano.
  Il nascondimento riguarda l'AI di quest'app — la CLI, gli strumenti MCP e
  l'esportazione headless leggono il file direttamente e vedono comunque
  queste parole.
- **Locale per progettazione.** I file si aprono, si modificano, si salvano e
  si convertono sul tuo computer. Le conversioni PDF → Word / Excel /
  PowerPoint, Markdown → Word e HTML → Word avvengono tutte in locale. Solo
  le chiamate AI lasciano la macchina, verso il provider che scegli.
- **Trova i file da ciò che dicono.** La schermata iniziale cerca nei nomi,
  nelle cartelle e nel testo completo dei tuoi file `.docx`, `.xlsx`, `.pptx`,
  PDF, Markdown e HTML tramite un indice SQLite locale, CJK incluso.
  Facoltativamente, i primi risultati vengono riordinati da
  **[TypeSafe Jev](https://typesafe.ai/)**, il modello di giudizio System
  One, così il file che risponde alla tua domanda compare per primo.
- **Interroga i tuoi file, con le fonti.** Aggiungi una stella a un insieme
  di documenti e **Ask AI**, nella schermata iniziale, risponde alle domande
  attingendo a tutti, citando il file dietro ogni affermazione così puoi
  aprirlo e verificare.
- **Le tue chiavi, o nessuna.** Accedi con Genspark e non dovrai configurare
  nulla, oppure usa la tua chiave per Claude, OpenAI, Gemini, DeepSeek, Kimi,
  GLM, Qwen, Doubao, MiniMax, Grok, Mistral, OpenRouter, Requesty, Opper,
  Cheaper Inference, Atlas Cloud o qualsiasi endpoint compatibile con OpenAI,
  inclusi i server locali.
- **Parlagli.** Controllo vocale, nello spirito di OpenAI Skydive
  e open source: di' "make a three-slide deck from this" o "undo that" e
  GenOffice modifica il file aperto. Disattivato per impostazione predefinita
  — vedi [Controllo vocale](#voice-control).
- **Invia il discorso, non solo le slide.** Slides scrive un copione per ogni
  slide, gli dà voce ed esporta un video con i sottotitoli e un puntatore su
  ciò di cui si sta parlando — oppure ricompone la presentazione in un
  cortometraggio. Vedi [Slide che si presentano da sole](#narrated-video).
- **Scriptabile e pronto per gli agenti.** L'app include una riga di comando
  `genoffice` e uno skill per Claude Code, Codex, Cursor, Gemini CLI, GitHub
  Copilot, OpenCode e Windsurf, così un agente di coding può creare,
  convertire, leggere e modificare file Office reali sul tuo computer senza
  aprire una finestra.

**Scaricalo:** [macOS](https://github.com/genspark-ai/genoffice/releases/latest) (Apple Silicon e Intel) ·
[Windows](https://github.com/genspark-ai/genoffice/releases/latest) (x64 e Arm) ·
[Linux](https://github.com/genspark-ai/genoffice/releases/latest) (deb, rpm, AppImage) —
dettagli e requisiti nella sezione [Download](#download).

## <a id="voice-control"></a>Controllo vocale — come OpenAI Skydive, ma open source

**Dillo, e GenOffice lo fa — nel file reale.** Skydive ha mostrato che effetto
fa parlare al proprio computer. GenOffice porta la stessa idea in una suite
office di cui puoi leggere il codice sorgente: pronuncia un comando e l'app
modifica il documento aperto, ne crea uno nuovo a partire da esso e annulla
l'ultimo passaggio quando dici "undo that".

<img src="../assets/readme/voice-control-motion.webp" alt="Il video del controllo vocale di GenOffice riprodotto in loop senza audio: il controllo vocale viene attivato in Settings, un comando vocale colora di rosso le celle di settembre sopra 100.000 e un altro lo annulla, da una cartella di lavoro viene creato un deck il cui titolo viene ingrandito e reso blu, un diagramma di flusso viene disegnato su una lavagna, e la landing page di una caffetteria viene creata, rinominata e ricolorata" width="100%">

Tutto ciò che si vede nel video è una registrazione dell'app che esegue il
comando mostrato nel sottotitolo; le attese sono accelerate e i comandi sono
stati inviati alla finestra vocale da uno script.

- **"Give every September figure above one hundred thousand a red
  background."** Una formattazione condizionale viene applicata al foglio.
  **"Undo that."** — ed è sparita.
- **"Make a three-slide deck from this."** La cartella di lavoro viene passata
  a Slides e torna come `.pptx` modificabile. **"Make the title bigger and
  turn it blue."** Il titolo cambia sulla slide che hai davanti.
- **"Open a whiteboard and draw our order approval flow."** Una nuova lavagna,
  con sopra il diagramma a corsie.
- **"Make a landing page for a small neighborhood coffee shop."** Viene
  scritta una pagina, poi **"Change the shop name to Blue Door Coffee."** e
  **"Make the buttons green."** continuano a modificarla.

|                 | Controllo vocale di GenOffice                                            | OpenAI Skydive                 |
| --------------- | ------------------------------------------------------------------------ | ------------------------------ |
| Funziona su     | macOS, Windows, Linux                                                    | macOS (Windows in arrivo)      |
| Codice sorgente | Aperto, Apache-2.0                                                       | Chiuso                         |
| Accesso         | App gratuita; accedi con Genspark o usa i tuoi modelli                   | ChatGPT Pro e Business Premium |
| Su cosa agisce  | Il documento aperto in GenOffice e altre applicazioni su macOS e Windows | Le applicazioni sul tuo Mac    |

**Disattivato per impostazione predefinita.** Attivalo in
**Settings › Voice**; sulla barra delle
schede compare un pulsante con il microfono. Parla, oppure digita lo stesso
comando nella finestra vocale. Quando hai effettuato l'accesso a Genspark, la
tua voce e il comando vengono inviati a Genspark per essere riconosciuti ed
eseguiti; altrimenti indica i tuoi modelli in **Settings › Voice ›
Voice control models**. È il modello a decidere come eseguire ogni comando, quindi
la stessa frase non segue sempre lo stesso percorso — di' "undo that" quando
un passaggio non è quello che intendevi. Per operare su altre applicazioni
servono i permessi di accessibilità e di registrazione dello schermo del
sistema; la funzione è disponibile su macOS e Windows.

## <a id="narrated-video"></a>Slide che si presentano da sole — video narrato e cortometraggio

**Una presentazione che invii arriva senza di te. Ora può portarsi dietro anche
il discorso.** Slides scrive quello che un relatore direbbe su ogni slide, gli
dà voce frase per frase ed esporta un `.mp4` in cui la presentazione viene
presentata: i sottotitoli sotto la slide e un puntatore sul grafico, sul numero
o sulla riga di cui parla ogni frase. Invialo a un cliente prima della call, al
collega che ha saltato la riunione, oppure pubblicalo — nessuno deve mettersi
lì a registrare nulla.

<img src="../assets/readme/slides-narrated-video-motion.webp" alt="Un loop senza audio di GenOffice Slides che crea un video narrato da una presentazione di lancio di otto slide per una macchina per espresso inventata chiamata Brio One: nelle impostazioni della narrazione vengono scelti una voce predefinita, il puntatore a cursore e una musica delicata, una frase del copione di una slide viene riscritta e solo a quella frase viene data di nuovo voce, il video viene esportato, il video finito mostra un cursore che si sposta su ciò di cui parla ogni frase, con la frase come sottotitolo, e un cortometraggio ricavato dalla stessa presentazione mostra i suoi numeri chiave" width="100%">

Tutto ciò che si vede nel loop è una registrazione dell'app; le attese sono
accelerate e il loop è senza audio.

- **Un copione, non una scatola nera.** Il copione di ogni slide sta accanto
  alla slide, nel riquadro Script. Riscrivi una frase, aggiungine una, puntala
  su un altro elemento o chiedi all'AI di riscrivere una slide — viene data di
  nuovo voce solo alle frasi cambiate.
- **Una voce predefinita, o la tua.** Scegli una delle voci predefinite in
  diverse lingue, oppure la voce che hai registrato in **Settings › Voice**.
  Scegli la velocità, il modo in cui il video indica — un cursore, un riquadro
  di evidenziazione o un riflettore —, se mostrare i sottotitoli e la musica di
  sottofondo.
- **Due tipi di video da una sola presentazione.** Il **video narrato**
  percorre le slide come le presenteresti tu, per quando conta il contenuto. Il
  **cortometraggio** ricompone l'intera presentazione in 20-40 secondi di
  animazione con colonna sonora, per quando la presentazione deve prima
  guadagnarsi l'attenzione.
- **Resta una presentazione.** Il copione e la narrazione vengono salvati nel
  `.pptx`, quindi il file continua ad aprirsi, a essere modificato e a essere
  presentato come slide.

Entrambi si trovano nella scheda **Video** di Slides: **Create Narrated
Video**, poi **Export Video**; oppure **Generate short film**. Le voci
richiedono l'accesso a Genspark, e il cortometraggio è scritto dal modello
impostato nel pannello AI. Da un terminale o da un agente,
`genoffice slides narrate deck.pptx` dà voce a una presentazione allo stesso
modo — vedi [Riga di comando e skill per
agenti](#command-line-and-agent-skill).

## Demo

Sette app, un solo pannello AI, una ricerca di file riordinata da TypeSafe Jev,
un Ask AI che risponde dai tuoi file con stella citando le fonti, e una riga
di comando per il tuo agente di coding. Ogni screenshot mostra l'app reale su macOS, con l'AI guidata dal
prompt che puoi leggere nel pannello.

### 1 · Docs — apri e modifica `.docx` con un'AI che puoi controllare

<table>
<tr>
<td width="50%"><img src="../assets/readme/docs-report.webp" alt="GenOffice Docs visualizza una pagina di relazione annuale a due colonne con un'immagine di copertina a piena larghezza, una tabella KPI con sfondo colorato, intestazione e piè di pagina, a zoom 80% con il pannello AI ridotto a icona"></td>
<td width="50%"><img src="../assets/readme/docs-ai.webp" alt="GenOffice Docs: una panoramica aziendale con un'immagine banner; l'AI ha reso più conciso il paragrafo Overview e inserito una nuova sezione a elenco puntato, e il pannello offre un ripristino a un clic"></td>
</tr>
<tr>
<td><b>Apre il file esattamente come lo impagina Word</b> — sezioni a due colonne, immagini a piena pagina, tabelle con sfondo colorato, intestazioni e piè di pagina, impaginazione sulle stesse metriche di riga di Word. Stili, commenti, revisioni tracciate, equazioni, input a penna e content controls vengono preservati senza alterazioni. Una scheda <b>Mailings</b> trasforma il documento in un modello di stampa unione: scegli un elenco di destinatari <code>.xlsx</code> o <code>.csv</code>, inserisci veri <code>MERGEFIELD</code>, mostra l'anteprima record per record e unisci tutto in un unico documento o in un <code>.docx</code> per record.</td>
<td><b>Chiedi la modifica</b> — l'AI legge i blocchi di cui ha bisogno, riscrive l'Overview e inserisce una nuova sezione a elenco puntato. Ogni intervento dell'AI è uno snapshot che puoi ripristinare; con <b>Revisioni</b> attivate, le modifiche arrivano come revisioni in stile Word. Chiedi invece una mappa mentale e la risposta è un diagramma interattivo dell'intero documento: rami comprimibili, zoom e panoramica, un clic su un nodo invia una domanda di approfondimento, e le citazioni riportano al blocco da cui provengono.</td>
</tr>
</table>

### 2 · Sheets — file `.xlsx` con formule e grafici live, non numeri incollati

<table>
<tr>
<td width="50%"><img src="../assets/readme/sheets-ai.webp" alt="GenOffice Sheets: l'AI ha aggiunto un foglio Summary con i ricavi per area e categoria usando formule SUMIF, più un grafico a colonne, e segnala 43 modifiche applicate con un pulsante Annulla"></td>
<td width="50%"><img src="../assets/readme/sheets-qa.webp" alt="GenOffice Sheets: alla domanda su quale area ha guidato i ricavi del Q2, l'AI risponde Europa con la suddivisione per categoria e cita come link le celle utilizzate, accanto al foglio Orders"></td>
</tr>
<tr>
<td><b>Costruiscilo</b> — da una singola frase l'agente aggiunge un foglio Summary con vere <code>SUMIF</code> per area e categoria, inserisce un grafico a colonne e applica le 43 modifiche come un unico batch annullabile.</td>
<td><b>Interrogalo</b> — le domande sulla cartella di lavoro ottengono risposta con il ragionamento e le celle esatte usate come citazioni cliccabili. Dietro le quinte: un motore <code>.xlsx</code> Rust proprietario, tabelle pivot, filtri dati, formattazione condizionale, tracciamento delle formule e immagini incorporate nelle celle come rich value nativi di Excel — Excel le riapre ancora nella cella. Le note di cella possono contenere un’immagine, mostrata sotto il popup della nota.</td>
</tr>
</table>

### 3 · Slides — da un prompt a una presentazione `.pptx`

<img src="../assets/readme/slides-generate.webp" alt="Time-lapse di GenOffice Slides che genera il deck per investitori Aurora Home: l'IA pianifica la narrazione nel pannello, le diapositive appaiono sulla tela una dopo l'altra e il deck finito si conclude con la richiesta finale" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/slides-cover.webp" alt="GenOffice Slides: la slide di copertina di una presentazione per investitori Aurora Home generata dall'AI sulla canvas, con il prompt originale di una riga e il riepilogo dell'AI su cosa ha creato, nel pannello"></td>
<td width="50%"><img src="../assets/readme/slides-ai.webp" alt="GenOffice Slides: la slide di chiusura progettata della stessa presentazione di 11 slide, con la striscia di miniature a sinistra e il pannello AI che riassume la storyline"></td>
</tr>
<tr>
<td><b>Una riga in ingresso</b> — "Crea una presentazione per investitori di 10 slide per Aurora Home…". GenOffice pianifica la storyline, ricerca i numeri e disegna ogni slide sulla canvas come una vera <code>.pptx</code>.</td>
<td><b>Una presentazione finita in uscita</b> — undici slide progettate con tipografia e immagini coerenti e una call to action di chiusura; continua a modificare con master, layout, guide intelligenti e ritaglio non distruttivo, oppure chiedi al pannello di cambiare stile, riscrivere e riordinare. Inserisci un <code>.glb</code> ed è un vero modello 3D: si fa girare trascinandolo nell'editor, viene salvato nel modo in cui PowerPoint salva i 3D e resta 3D in PowerPoint.</td>
</tr>
</table>

**Slide Show → Record** narra la presentazione slide per slide, con pausa e
ripresa. La narrazione e i tempi di avanzamento automatico che misura vengono
salvati nel `.pptx`, e PowerPoint li riproduce allo stesso modo. Se invece vuoi
che la presentazione venga narrata al posto tuo, vedi [Slide che si presentano
da sole](#narrated-video).

### 4 · PDF — modifica il testo dei PDF sul posto, converti PDF in Word in locale

<table>
<tr>
<td width="50%"><img src="../assets/readme/pdf-edit.webp" alt="GenOffice PDF: la modalità Modifica testo delimita ogni blocco di testo della pagina per la modifica sul posto, mentre il pannello AI risponde a una domanda sul report con citazioni di pagina"></td>
<td width="50%"><img src="../assets/readme/pdf-convert.webp" alt="GenOffice Docs mostra un documento Word convertito in locale dal PDF Helios quarterly review, aperto in una seconda scheda accanto al PDF originale"></td>
</tr>
<tr>
<td><b>Modifica direttamente nella pagina</b> — la modalità Modifica testo delimita ogni blocco di testo per riscriverlo sul posto; il content stream viene riscritto tramite PDFium con i font originali, non con un'annotazione che copre il testo. Chiedi all'AI informazioni su un report lungo e ottieni risposte con citazioni di pagina.</td>
<td><b>Converti in locale</b> — <b>PDF Converter → PDF to Word</b> produce un <code>.docx</code> modificabile che si apre in Docs accanto all'originale, con titoli, righe di statistiche e paragrafi intatti. Le conversioni verso Excel e PowerPoint funzionano allo stesso modo; le pagine scansionate passano attraverso l'OCR di sistema.</td>
</tr>
</table>

### 5 · HTML — un generatore AI di pagine e interfacce, a partire da un design brief

Descrivi a cosa serve la pagina e a chi è destinata. L'AI propone prima un
**design brief** — hook, palette, tipografia e direzioni di stile — poi
costruisce un unico file `.html` autosufficiente basato su quei token.

<img src="../assets/readme/html-restyle-motion.webp" alt="Time-lapse di GenOffice HTML che ristilizza la landing page Lumen: una richiesta di Restyle nel pannello trasforma la pagina scura Midnight Studio nella calda versione Solar Daybreak, mantenendo invariate tutte le sezioni e tutti i testi" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/html-ai.webp" alt="GenOffice HTML: una landing page generata per una lampada da scrivania solare nella direzione scura Midnight Studio, mostrata nella live preview con il pannello AI che riassume la pagina appena creata"></td>
<td width="50%"><img src="../assets/readme/html-restyle.webp" alt="La stessa landing page Lumen ristilizzata dall'AI nella calda direzione Solar Daybreak: sfondo carta, titoli serif e un accento arancione, con tutte le sezioni e tutti i testi mantenuti"></td>
</tr>
<tr>
<td><b>Generata da un solo prompt</b> — un hero d'impatto, card delle funzionalità, pricing e un modulo waitlist per Lumen, realizzati nella direzione Midnight Studio. Clicca su qualsiasi elemento per cambiarne lo stile, fai doppio clic per modificare il testo, oppure passa alla vista sorgente di CodeMirror.</td>
<td><b>Stesso design, nuova direzione</b> — una singola richiesta di <b>Restyle</b> sostituisce i token del brief e la pagina si adatta: carta calda, serif editoriale, accento arancio sole, senza riscrivere nulla. Presenta a schermo intero, oppure esporta come PDF o come documento Word nativo e modificabile.</td>
</tr>
</table>
<table>
<tr>
<td width="50%"><img src="../assets/readme/html-dashboard.webp" alt="GenOffice HTML: un'interfaccia dashboard personale generata per un designer freelance in stile lino caldo, con una barra laterale sinistra, un saluto in serif e quattro card di metriche"></td>
<td width="50%"><img src="../assets/readme/html-report.webp" alt="GenOffice HTML: un report dati generato sul mercato dei veicoli elettrici in stile broadsheet, con una testata serif, una cifra principale di 17,3 milioni e una riga di statistiche"></td>
</tr>
<tr>
<td><b>Mockup UI</b> — lo starter "personal dashboard" trasforma una persona in un layout funzionante: barra laterale, saluto, sparkline delle ore fatturabili, card di fatture e utilizzo, tutto HTML reale che puoi consegnare a un developer.</td>
<td><b>Data stories</b> — lo starter "data report" costruisce un broadsheet editoriale: testata serif, un numero in evidenza, una riga di statistiche separata da un filetto, grafici SVG inline e una nota metodologica.</td>
</tr>
</table>

### 6 · Markdown — un block editor su file `.md` semplici, con Ask AI

<table>
<tr>
<td width="50%"><img src="../assets/readme/markdown-ai.webp" alt="GenOffice Markdown: un paragrafo selezionato mostra un popover Ask AI con un'istruzione digitata e chip di suggerimento come Migliora, Rendi più conciso, Espandi e Correggi la grammatica, più i pulsanti Invia ora e Aggiungi alla coda"></td>
<td width="50%"><img src="../assets/readme/markdown-render.webp" alt="GenOffice Markdown visualizza un documento di note di lancio con una tabella, un diagramma di flusso Mermaid e un elenco di attività, con i prompt di partenza del pannello AI a sinistra"></td>
</tr>
<tr>
<td><b>Ask AI su una selezione</b> — seleziona qualsiasi passaggio e appare un chip <b>Ask AI</b>: digita un'istruzione o scegli un suggerimento, invia subito, oppure accoda diverse modifiche ancorate ed eseguile in un'unica passata. Lo stesso punto di accesso esiste in ogni app.</td>
<td><b>Visualizzato, salvato come Markdown semplice</b> — titoli, elenchi, tabelle, immagini, blocchi di codice e diagrammi Mermaid in un block editor Tiptap, riscritti come <code>.md</code> semplice, con un'esportazione <b>Markdown → Word</b> completamente locale.</td>
</tr>
</table>

**Note collegate, come fa Obsidian.** I `[[wiki links]]` portano con un clic
alla nota che nominano, digitando `[[` si ottiene il completamento del nome
della nota, e `![[…]]` incorpora una nota o un'immagine inline. Un pannello
**Backlinks** elenca ogni nota che rimanda a quella aperta, e la vista
**Graph** mappa i collegamenti dell'intero vault.

### <a id="7--search--find-the-file-that-answers-the-question-with-typesafe-jev"></a>7 · Ricerca — trova il file che risponde alla domanda, con TypeSafe Jev

Ogni file nella tua cartella di lavoro viene indicizzato in locale: nomi,
cartelle e il testo estratto dei file Word, Excel, PowerPoint, PDF, Markdown
e HTML, in un indice full-text SQLite con tokenizzazione adatta al CJK.
Attiva **Jev search reranking** e i primi 20 risultati locali vengono
giudicati da
[TypeSafe Jev](https://typesafe.ai/blog/introducing-system-one-models-and-jev),
il modello System One che restituisce un punteggio di pertinenza calibrato
per documento in un'unica chiamata, invece di generare testo. L'elenco viene
riordinato in base a quel punteggio; se la chiamata fallisce o va in timeout,
resta l'ordine locale.

<img src="../assets/readme/search-jev-motion.webp" alt="Registrazione dello schermo della schermata iniziale di GenOffice: digitando laptop refresh policy compaiono per primi una policy sulla cache del browser, un piano di brand refresh e una pianificazione di aggiornamento delle dashboard, mentre il documento sugli standard delle dotazioni è ultimo; la pagina Impostazioni mostra Jev search reranking attivato sotto AI Media & Search con l'endpoint TypeSafe; la stessa ricerca mostra poi il documento sugli standard delle dotazioni per primo, con un badge Jev accanto al numero di risultati" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/search-jev-before-after.webp" alt="Due elenchi di risultati affiancati per la ricerca laptop refresh policy: senza Jev sono in testa la pianificazione di aggiornamento delle dashboard, il piano di brand refresh e la policy di aggiornamento della cache del browser, e il documento sugli standard delle dotazioni aziendali è quinto; con Jev il documento sugli standard delle dotazioni, che indica il ciclo di sostituzione triennale dei laptop, è primo"></td>
<td width="50%"><img src="../assets/readme/search-jev-settings.webp" alt="Impostazioni di GenOffice, pagina AI Media & Search: il blocco Local file search con l'interruttore Jev search reranking, la scelta dell'endpoint tra OpenRouter e TypeSafe e il campo della chiave API"></td>
</tr>
<tr>
<td><b>Stesse parole, risposte diverse</b> — "laptop refresh policy" corrisponde parola per parola a una policy di aggiornamento della cache del browser, a un piano di brand refresh e a una pianificazione di aggiornamento delle dashboard, quindi il ranking full-text li mette per primi. Jev legge gli estratti e porta in cima il documento sugli standard delle dotazioni, quello che indica il ciclo di sostituzione triennale. Il badge <b>Jev</b> accanto al numero di risultati mostra quando l'ordine arriva dal modello.</td>
<td><b>Disattivato di default, un interruttore per attivarlo</b> — Settings → AI Media & Search → Local file search. Scegli OpenRouter o TypeSafe diretto, incolla una chiave, premi Test connection. Solo quando l'interruttore è attivo gli estratti dei primi risultati lasciano il dispositivo; l'indice in sé mai.</td>
</tr>
</table>

### 8 · Ask AI — i tuoi file con stella, con risposte e fonti

Aggiungi una stella ai file con cui lavori e **Ask AI**, nella schermata
iniziale, li tratta come una knowledge base. Fai una domanda in linguaggio
naturale; l'agente cerca nei file con stella, legge quelli che gli servono e
risponde con una citazione dopo ogni affermazione. Clicca su una citazione e
il file si apre nell'app giusta. Allega file alla domanda trascinandoli,
incollandoli o dal menu **+** — le immagini arrivano al modello come input
visivo — e ogni domanda viene conservata come conversazione a sé: passa
dall'una all'altra, avviane una nuova, eliminane una; l'elenco sopravvive al
riavvio.

<img src="../assets/readme/home-ask-ai-motion.webp" alt="Registrazione dello schermo di Ask AI in GenOffice: nella schermata iniziale viene digitata la domanda quick summary, what drove our Q3 growth and how did Asia-Pacific perform; l'agente legge due file con stella e risponde con il lancio di Aurora X1 e l'espansione in Asia-Pacifico, e ogni affermazione è seguita da un chip di citazione che nomina il report trimestrale o la cartella di lavoro delle vendite regionali; un clic sul chip della cartella di lavoro la apre in Sheets con la riga Asia-Pacifico evidenziata" width="100%">

Ask AI cerca nello stesso indice full-text locale della
[Ricerca](#7--search--find-the-file-that-answers-the-question-with-typesafe-jev)
e legge i file a pagine, così il modello vede solo i risultati e i passaggi
che ha chiesto, tramite il provider che hai scelto. Può anche chiamare la
CLI `genoffice` integrata per creare direttamente dei file; ognuno compare
come scheda artefatto sotto la risposta, e un clic lo apre.

### 9 · CLI — il tuo agente di coding guida GenOffice, sul tuo computer

GenOffice include una riga di comando `genoffice` e uno skill per agenti.
Installa lo skill e Claude Code, Codex, Cursor, Gemini CLI, GitHub Copilot,
OpenCode o Windsurf potranno creare, convertire, leggere e modificare file
Office reali con gli stessi motori delle app, senza aprire una finestra.

<img src="../assets/readme/cli-deck-in-app.webp" alt="GenOffice Slides mostra una presentazione di otto slide sul Sistema Solare creata da un agente di coding tramite la riga di comando genoffice: la slide di copertina sulla canvas, otto miniature a sinistra e il pannello AI aperto" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/cli-slides-grid.webp" alt="Le otto slide renderizzate della presentazione sul Sistema Solare una accanto all'altra: copertina, cronologia dell'esplorazione, quattro numeri chiave, grafico a barre dei diametri dei pianeti, mondi rocciosi contro giganti, il numero in evidenza del 99,8% del Sole, la griglia dei quattro giganti e le conclusioni"></td>
<td width="50%"><img src="../assets/readme/cli-integrations.webp" alt="Impostazioni di GenOffice, pagina Integrazioni: lo skill genoffice installato in Claude Code, con pulsanti Installa accanto a Codex e Cursor"></td>
</tr>
<tr>
<td><b>Un solo prompt al tuo agente</b> — "Crea una presentazione di otto slide sul Sistema Solare." L'agente legge lo skill, scrive un foglio di stile, una scaletta e una specifica di pagina per ogni slide, genera le due foto con <code>genoffice image</code> e lascia che <code>genoffice slides check</code> respinga tutto ciò che sborda o si sovrappone prima che <code>genoffice create</code> assembli il <code>.pptx</code> e <code>slides render</code> restituisca un PNG per slide da controllare.</td>
<td><b>Installa una volta sola, da Impostazioni → Integrazioni</b> — GenOffice elenca gli agenti di coding che trova su questo computer e scrive lo skill in ognuno di quelli che scegli. Oppure scarica lo skill come zip, o esegui <code>npx skills add genspark-ai/genoffice</code>. I comandi e il flusso di lavoro completo sono in <a href="#command-line-and-agent-skill">Riga di comando e skill per agenti</a>.</td>
</tr>
</table>

### 10 · MCP — gli stessi strumenti tramite il Model Context Protocol

Ogni comando `genoffice` è anche uno strumento MCP. Claude Code, Claude
Desktop, Cursor e qualsiasi altro client MCP possono avviare `genoffice mcp`
da soli, senza alcuno skill da installare né finestre aperte, e ottengono 29
strumenti più i riferimenti delle operazioni come risorse. Un secondo
server HTTP dentro l'app permette a un agente di costruire un documento
Word in una scheda dell'editor visibile mentre osservi.

<img src="../assets/readme/mcp-deck-motion.webp" alt="Time-lapse di Claude Code che costruisce una presentazione per investitori di otto slide sulle energie rinnovabili tramite il server MCP di genoffice: cerca figure e foto, verifica ogni immagine candidata con media, deck_start scrive il foglio di stile e la scaletta, deck_page aggiunge una pagina controllata alla volta, deck_build assembla il .pptx e slides_render restituisce un'immagine di ogni slide; la presentazione finita si apre poi in GenOffice Slides" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/mcp-deck-in-app.webp" alt="GenOffice Slides mostra la presentazione Renewable Energy 2026 di otto slide che Claude Code ha costruito tramite il server MCP di genoffice: la slide di copertina con una fotografia di un parco eolico sulla canvas e otto miniature a sinistra"></td>
<td width="50%"><img src="../assets/readme/mcp-integrations.webp" alt="Impostazioni di GenOffice, pagina Integrazioni, parte MCP: il comando in una riga claude mcp add per Claude Code, il blocco JSON per Cursor, Claude Desktop e altri client MCP, e l'opzione del server HTTP locale sotto"></td>
</tr>
<tr>
<td><b>Un prompt, 38 chiamate a strumenti, nessun terminale</b> — "Crea una presentazione per investitori di otto slide sulle energie rinnovabili nel 2026, con una foto reale in copertina e ovunque una foto sia utile." L'agente recupera le figure e le foto con <code>search</code>, chiede a <code>media</code> se ogni immagine candidata è una fotografia reale, chiama <code>deck_start</code> con un foglio di stile e una scaletta, poi <code>deck_page</code> una volta per slide; ogni pagina viene controllata rispetto alla scaletta e alla palette prima di essere conservata, <code>deck_build</code> assembla il <code>.pptx</code>, <code>slides_audit</code> cerca sbordamenti, <code>slides_render</code> restituisce un PNG per slide come contenuto immagine che il modello può guardare, e <code>deck_replace</code> corregge le tre pagine che non gli erano piaciute.</td>
<td><b>Connettiti una volta sola, da Impostazioni → Integrazioni</b> — copia la riga <code>claude mcp add</code> per Claude Code, o il blocco JSON in Cursor, Claude Desktop o qualsiasi altro client MCP. L'opzione B attiva il server HTTP locale per l'editor Word visibile. Entrambe sono descritte in <a href="#mcp-server">Server MCP</a>.</td>
</tr>
</table>

### 11 · File datati — si aprono anche i `.doc`, `.xls` e `.ppt` degli anni 2000

Un `.doc` di Word 97–2003, un `.xls` di Excel o un `.ppt` di PowerPoint si apre come copia convertita `.docx`, `.xlsx` o `.pptx`, creata sul tuo computer; il file originale non viene mai modificato. Immagini, tabelle, formule, formati numerici, riempimenti e layout vengono mantenuti. Cosa conserva e cosa perde ciascun formato è descritto in [I file datati e ODF si aprono come copie convertite](#legacy-and-odf-files-open-as-converted-copies).

<img src="../assets/readme/legacy-formats-motion.webp" alt="Time-lapse di GenOffice che apre i file .ppt, .doc e .xls di un bilancio annuale fittizio del 2004, poi una diapositiva mostrata in PowerPoint accanto alla presentazione convertita in GenOffice" width="100%">

### 12 · Lavagna — da una frase a un diagramma, e l’AI continua a modificarlo

Descrivi un sistema, un processo o un team e l’AI lo disegna sulla lavagna come oggetti che puoi spostare e ristilizzare: diagrammi di flusso, swimlane, organigrammi, mappe mentali, architetture a livelli e diagrammi di sequenza. Chiedi ancora e ricolora, sposta, collega o annota ciò che c’è già. I disegni Visio `.vsdx` si aprono come oggetti modificabili, i file Mermaid, draw.io ed Excalidraw si importano, e una lavagna si esporta in PNG, SVG, PDF o Visio, oppure va direttamente in una pagina di Docs o in una slide di Slides.

<img src="../assets/readme/whiteboard-ai-motion.webp" alt="Time-lapse della lavagna di GenOffice: una frase nel pannello AI diventa un diagramma di architettura di un negozio online a quattro livelli; una seconda richiesta colora di arancione il percorso dei pagamenti e aggiunge una nota adesiva; poi il pannello di esportazione inserisce la lavagna in una nuova presentazione di Slides" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/whiteboard-ai-edit.webp" alt="Lavagna di GenOffice: il diagramma di architettura con il percorso dei pagamenti in arancione e una nota adesiva, accanto al pannello AI con le modifiche applicate"></td>
<td width="50%"><img src="../assets/readme/whiteboard-into-slides.webp" alt="GenOffice Slides: una nuova presentazione con l’immagine del diagramma della lavagna nella prima slide"></td>
</tr>
<tr>
<td><b>Modifica chiedendo</b> — «Colora di arancione tutto ciò che è sul percorso dei pagamenti e aggiungi una nota adesiva accanto al diagramma». La risposta elenca cosa cambierà (<i>Edit 4 · Add 1</i>) e nulla si muove finché non applichi.</td>
<td><b>Dalla lavagna alla presentazione</b> — Export board → Insert into Slides mette un’immagine della lavagna su una slide. Lo stesso pannello esporta PNG, SVG, PDF e Visio <code>.vsdx</code>.</td>
</tr>
</table>

## Perché GenOffice

- **Open source**, Apache-2.0, sviluppato in modo aperto su GitHub.
- **Tuo da eseguire.** App native per macOS, Windows e Linux; i file restano
  sul tuo disco e ogni modifica, salvataggio e conversione avviene sul tuo
  computer.
- **File Office reali.** `.docx`, `.xlsx` e `.pptx` nativi, con preservazione
  byte per byte: le parti del file che non hai toccato vengono copiate
  esattamente come erano.
- **Un'AI che modifica direttamente il documento.** Revisioni tracciate in
  Docs, formule e grafici live in Sheets, slide disegnate sulla canvas, ogni
  intervento dell'AI genera uno snapshot da cui puoi tornare indietro.
- **Il tuo modello, la tua chiave.** Accedi con Genspark, oppure usa una
  chiave per Claude, OpenAI, Gemini, DeepSeek e altri, con server locali e
  qualsiasi endpoint compatibile con OpenAI incluso.
- **PDF fatto bene.** Modifica il testo direttamente nella pagina e converti
  PDF in Word, Excel o PowerPoint in locale, con OCR di sistema per le
  scansioni.
- **Anche Markdown e HTML**, con lo stesso pannello AI e l'esportazione locale
  in Word.
- **Una ricerca che trova la risposta, non la parola chiave.** Ricerca
  full-text su ogni documento nelle tue cartelle, indicizzata in locale, con
  riordinamento facoltativo da parte di TypeSafe Jev, il modello di giudizio
  System One.
- **Ask AI su tutti i tuoi file.** Aggiungi una stella ai file che contano e
  fai domande in linguaggio naturale; ogni risposta cita il file da cui
  proviene, a un clic di distanza.
- **Skills.** Skill pronti all’uso o il tuo `SKILL.md`, allegati dal menu **+** di qualsiasi pannello IA.
- **Scriptabile.** Una riga di comando `genoffice`, uno skill per agenti e
  un server MCP mettono ogni motore al servizio di Claude Code, Claude
  Desktop, Codex, Cursor e altri agenti, sempre in locale.
- **Gratuito**, per singoli utenti e team.

## Backend AI

**Accedi con Genspark** e non c'è nulla da configurare: le chiamate ai
modelli passano attraverso il proxy Genspark (famiglie Claude, GPT e Gemini)
e gli agenti hanno accesso a ricerca web e per immagini, generazione di
immagini e analisi di immagini/audio/video.

**Oppure usa la tua chiave.** In Settings → AI trovi Claude, OpenAI, Gemini,
DeepSeek, Kimi, GLM, Qwen, Doubao, MiniMax, Grok, Mistral, OpenRouter, Requesty, Opper, Cheaper Inference, Atlas Cloud, SiliconFlow, PPIO, Command Code e
OpenCode Zen/Go, più uno slot personalizzato per qualsiasi endpoint
compatibile con OpenAI (base URL + chiave), inclusi i server con modelli
locali. Ricerca e media hanno i propri provider per singola funzionalità
sotto **AI Media & Search**: Serper, Serply, SearchApi, Tavily, Parallel, Keenable, Exa o
Firecrawl per la ricerca web, e OpenAI, Gemini, Doubao/Seedream, GLM, Grok,
Qwen, MiniMax, Stability, FLUX o qualsiasi endpoint di immagini compatibile con OpenAI per la
generazione di immagini e l'analisi di immagini/video, più DeepSeek V4.1
Flash per l'analisi delle immagini.

**TypeSafe Jev** riordina la ricerca di file della schermata iniziale. Sotto
**AI Media & Search → Local file search**, attiva Jev search reranking e
scegli un endpoint: [OpenRouter](https://openrouter.ai/typesafe) (modello
`typesafe/jev-1.13`) oppure l'API di TypeSafe. La chiave viene salvata solo
su questo dispositivo. È disattivato di default; quando è attivo, gli
estratti dei primi 20 risultati locali vengono inviati per il giudizio e
nient'altro lascia la macchina.

**Parallel** funziona senza account: il suo Search MCP gratuito (con limiti
di frequenza) è la ricerca web predefinita ogni volta che non è configurato
né un accesso Genspark né una chiave di ricerca, e viene eseguito prima dello
scraping di DuckDuckGo. Seleziona Parallel in Web search e inserisci una
chiave [Parallel](https://platform.parallel.ai/) per usare invece la Search
API. Anche Keenable funziona senza chiave; una chiave aumenta solo i limiti
di frequenza.

L'intera suite include i temi chiaro, scuro e di sistema. I temi cambiano
solo ciò che vedi a schermo: esportazioni, stampe e file salvati mantengono
sempre i colori originali del documento.

## <a id="skills"></a>Skills

Uno skill è un `SKILL.md` che spiega all’IA come svolgere bene un compito: un report settimanale, un NDA, un piano di lezione.
GenOffice ne include una raccolta e accetta i tuoi, nello stesso formato usato dagli agenti di codifica.

- **Impostazioni → Skills.** **Installa** uno skill consigliato oppure **Importa** una cartella, uno zip o un singolo `SKILL.md`. All’importazione non viene eseguito nulla. La scheda **Tutto** elenca l’intero catalogo consigliato in un unico posto, con descrizioni nella lingua dell’app.
- **In chat.** Apri il menu **+** accanto alla casella di testo di un pannello IA, scegli **Skills**, spuntane uno e invia. Lo skill accompagna solo quel messaggio.

---

## <a id="command-line-and-agent-skill"></a>Riga di comando e skill per agenti

Tutto ciò che le app possono fare a un file, la riga di comando `genoffice`
può farlo da un terminale: ispezionare, convertire, creare, leggere e
modificare Word, Excel, PowerPoint, PDF, Markdown e HTML con gli stessi
motori, senza interfaccia grafica. Si installa insieme a GenOffice, non ha
bisogno di un runtime proprio e non invia mai un documento da nessuna parte.
Abbinata allo **skill per agenti** incluso, trasforma un agente di coding in
un operaio dei documenti che produce file Office reali invece di
approssimazioni in Markdown.

**Funziona con:** Claude Code, Codex, Cursor, Gemini CLI, GitHub Copilot,
OpenCode e Windsurf senza configurazione, con qualsiasi altro agente che
legga gli skill e, tramite il [server MCP](#mcp-server), Claude Desktop e
qualsiasi client MCP.

### Installare lo skill

| Come                                     | Cosa succede                                                                                                                                                                                        |
| ---------------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| **Impostazioni → Integrazioni** nell'app | Elenca gli agenti trovati su questo computer; un clic scrive lo skill in ognuno di quelli che scegli. Un pulsante **Aggiorna** compare quando una release di GenOffice porta uno skill più recente. |
| **Scarica come zip** nella stessa pagina | Il formato che claude.ai, le app desktop di Claude e altri assistenti accettano come skill caricato.                                                                                                |
| `npx skills add genspark-ai/genoffice`   | Installa da questo repository in qualsiasi agente compatibile con gli skill.                                                                                                                        |

Poi apri una nuova chat e chiedi un documento. Lo skill insegna all'agente
quando ricorrere a `genoffice`, come leggere un file prima di modificarlo e
come controllare il proprio lavoro.

### Avvio rapido dal terminale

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

Ogni comando stampa un riepilogo di una riga, oppure un singolo oggetto JSON
con `--json`. Le modifiche sono atomiche: un'operazione respinta lascia il
file intatto e restituisce un errore guidato. `genoffice help` elenca i
comandi attualmente disponibili; il riferimento completo è in
[packages/cli/README.md](../../packages/cli/README.md).

### Cosa esegue davvero l'agente

La presentazione sul Sistema Solare della [demo](#demo) ha richiesto un
solo prompt in Claude Code. Dietro le quinte, l'agente ha seguito il flusso
di lavoro a fasi dello skill e la CLI ha controllato ogni fase prima di
avviare la successiva:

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

Nessuna chiamata a un modello avviene dentro `genoffice`: l'agente pensa, la
CLI costruisce e controlla, e il risultato si apre in GenOffice o PowerPoint
come un normale `.pptx`.

### <a id="mcp-server"></a>Server MCP

Gli stessi comandi sono disponibili come strumenti
[Model Context Protocol](https://modelcontextprotocol.io), per gli
assistenti che non possono eseguire un terminale o a cui preferisci non
darne uno. Ci sono due modi per collegarsi, entrambi mostrati con frammenti
pronti da copiare in **Impostazioni → Integrazioni → MCP**:

| Modo                                  | Cos'è                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                            |
| ------------------------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| **A · `genoffice mcp`** (consigliato) | Un server stdio che l'assistente avvia da sé; GenOffice non deve essere aperto. Uno strumento per comando (`info`, `convert`, `create_docx`, `create_xlsx`, `create_pptx`, `create_pdf`, `docs_read` / `docs_apply` / `docs_check`, `sheet_*`, `slides_*`, `render`, `guide`, `search`, `image`, `media`, `open`) più il flusso di presentazione a fasi `deck_start` → `deck_page` → `deck_build` → `deck_replace`. Operazioni, specifiche e Markdown vengono passati inline, quindi funziona anche un client senza file system. |
| **B · Server HTTP locale**            | Gira dentro l'app GenOffice su `http://127.0.0.1:3093/mcp` (Streamable HTTP, con SSE legacy). I suoi strumenti guidano una scheda dell'editor Word visibile: `create_session`, `insert_content`, `replace_blocks`, `apply_ops`, `read_document`, `save_session`, e osservi il documento prendere forma. Disattivato di default; attivalo nello stesso pannello delle impostazioni.                                                                                                                                               |
| **C · `genoffice mcp --http`**        | Il set di strumenti stdio come server Streamable HTTP per client su altre macchine: un container, una sandbox, una macchina condivisa nella tua rete. I file viaggiano con le chiamate: `PUT /files/<name>` ne carica uno e restituisce un URL, ogni parametro `file` accetta un URL http(s), e uno strumento che scrive un file lo restituisce come URL di download più, se è piccolo, i byte come risorsa MCP. `--host 0.0.0.0` lo apre alla rete, `--token` lo protegge.                                                      |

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

Via HTTP ogni sessione riceve una cartella di lavoro privata, i percorsi
relativi e le cartelle delle presentazioni vengono risolti al suo interno,
`open` non è disponibile e, se `GENOFFICE_ALLOWED_ROOTS` non è impostata, gli
strumenti non possono uscire dall'archivio file del server. `render`,
`convert` verso PDF e `create_pdf` avviano comunque un processo GenOffice
nascosto, quindi un host headless ha bisogno dell'app installata e di un
display virtuale (`xvfb-run`).

Qui `genoffice` è la CLI inclusa nell'app (su macOS
`/Applications/GenOffice.app/Contents/Resources/cli/genoffice`; il pannello
delle impostazioni mostra il percorso esatto della tua installazione). Il
server porta con sé le proprie istruzioni di workflow ed espone i
riferimenti delle operazioni come risorse `genoffice://guide/*`, quindi non
serve alcuno skill; lo skill e il server MCP possono coesistere e
l'assistente ne sceglie uno. Le funzionalità cloud (`search`, `image`,
`media`) passano comunque dal provider configurato in GenOffice; tutto il
resto gira in locale, e `GENOFFICE_ALLOWED_ROOTS` limita ogni strumento
alle cartelle che indichi.

La presentazione sulle energie rinnovabili della [demo](#demo) è come
appare, dal lato del protocollo, un solo prompt in Claude Code con
collegato solo il server MCP di `genoffice`:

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

Trentotto chiamate, circa tredici minuti, e l'assistente non ha mai
toccato un terminale: le figure, le foto, le guide, i controlli e i render
sono arrivati tutti come risultati di strumenti MCP. Solo `search` e
`media` hanno lasciato la macchina, verso il provider configurato in
GenOffice.

## <a id="download"></a>Download

| Piattaforma                                | Requisiti                                             | Download                                                                                   |
| ------------------------------------------ | ----------------------------------------------------- | ------------------------------------------------------------------------------------------ |
| **macOS** — Apple Silicon (arm64)          | macOS 11+                                             | [Ultima versione `.dmg` (arm64)](https://github.com/genspark-ai/genoffice/releases/latest) |
| **macOS** — Intel (x64)                    | macOS 11+                                             | [Ultima versione `.dmg` (x64)](https://github.com/genspark-ai/genoffice/releases/latest)   |
| **Windows** (x64, la maggior parte dei PC) | Windows 10+, Intel/AMD                                | [Ultimo installer `-x64.exe`](https://github.com/genspark-ai/genoffice/releases/latest)    |
| **Windows** su Arm (ARM64)                 | Windows 11 su Arm (Snapdragon X e simili)             | [Ultimo installer `-arm64.exe`](https://github.com/genspark-ai/genoffice/releases/latest)  |
| **Linux** — Debian / Ubuntu                | x86_64, glibc 2.34+ (Ubuntu 22.04 o successivo)       | [Ultimo `.deb`](https://github.com/genspark-ai/genoffice/releases/latest)                  |
| **Linux** — Fedora / RHEL / openSUSE       | x86_64, glibc 2.34+ (Fedora 35+, RHEL 9+, Leap 15.6+) | [Ultimo `.rpm`](https://github.com/genspark-ai/genoffice/releases/latest)                  |
| **Linux** — altre distribuzioni            | x86_64, glibc 2.34+, FUSE 2                           | [Ultimo `.AppImage`](https://github.com/genspark-ai/genoffice/releases/latest)             |

Tutte le build provengono da `main`; gli installer per macOS e Windows sono
firmati. Le versioni precedenti sono disponibili nella pagina
[Releases](https://github.com/genspark-ai/genoffice/releases).

<details>
<summary><b>Installazione su Linux</b></summary>

Il deb si installa con apt — scarica le dipendenze e aggiunge GenOffice al
menu delle applicazioni:

```bash
sudo apt install ./genoffice_<version>_amd64.deb
```

Su Fedora / famiglia RHEL / openSUSE, installa invece l'rpm:

```bash
sudo dnf install ./genoffice-<version>.x86_64.rpm     # Fedora / RHEL family
sudo zypper install ./genoffice-<version>.x86_64.rpm  # openSUSE
```

Il deb e l'rpm aggiungono anche modelli vuoti per Dolphin di KDE Plasma: clic
destro in una cartella → **Crea nuovo** elenca _GenOffice Document_,
_GenOffice Spreadsheet_ e _GenOffice Presentation_. Si trovano in
`/usr/share/templates` e vengono rimossi con il pacchetto.

L'AppImage viene eseguito così com'è: installa il runtime FUSE 2
(`sudo apt install libfuse2`; su Ubuntu 24.04 il pacchetto è `libfuse2t64`),
rendi il file eseguibile, poi eseguilo:

```bash
chmod +x GenOffice-<version>.AppImage
./GenOffice-<version>.AppImage
```

Su un Chromebook, gli stessi pacchetti girano nell’ambiente Linux (Crostini) — i dettagli sono in [docs/platforms/chromeos.md](../platforms/chromeos.md).

</details>

## Come funziona

Sette app Electron — Docs, Sheets, Slides, PDF, Markdown, HTML e la shell a
schede — condividono un unico livello motore fatto di package TypeScript
puri più un sidecar Rust per `.xlsx`. Il file originale è sempre la fonte di
verità: le modifiche vengono applicate come patch mirate, e tutto ciò che
l'editor non ha toccato sopravvive intatto al ciclo di apertura e
salvataggio.

```
open docx ─► archive original by hash (never touched)
          ─► parse word/document.xml into a block tree, each block anchored to its original XML
          ─► Tiptap editor (manual + AI editing, dirty tracking)
save      ─► dirty blocks → OOXML fragments (referencing existing styles only)
          ─► splice into the original document.xml; untouched blocks keep their bytes
          ─► repack the zip; every other entry is copied byte-for-byte
```

Il tour package per package (motori docx/pptx, `pdf2docx`, `html2docx`, il
core dell'agente e i provider) si trova in
[CONTRIBUTING.md](../../CONTRIBUTING.md#engine-packages).

### <a id="legacy-and-odf-files-open-as-converted-copies"></a>I file datati e ODF si aprono come copie convertite

I formati che GenOffice non può riscrivere — i vecchi Word `.doc`/`.dot`,
Hancom `.hwp`/`.hwpx`, Excel 97 `.xls`, `.tsv`, i vecchi PowerPoint `.ppt` e
la famiglia OpenDocument (`.odt`, `.ott`, `.ods`, `.ots`, `.odp`, `.otp`) —
sono importazioni, non file nativi.
Aprirne uno lo converte sul tuo computer in una copia `.docx`, `.xlsx` o
`.pptx` e apre quella copia; l'originale non viene mai più letto né scritto.

- Docs e Slides chiedono prima dove mettere la copia (per impostazione
  predefinita il `.docx`/`.pptx` omonimo accanto all'originale), così ogni
  salvataggio successivo finisce lì. Un `.ppt` viene convertito con i suoi
  master, la geometria delle forme, i riempimenti, le immagini e la
  formattazione del testo, quindi la presentazione appare come la mostrava
  PowerPoint; note, animazioni, transizioni e collegamenti ipertestuali non
  vengono ancora trasferiti.
- Sheets apre subito la cartella di lavoro convertita e instrada il primo
  salvataggio attraverso Salva con nome verso un nuovo `.xlsx`. `.csv` è
  l'eccezione: mantiene la propria identità e il salvataggio riscrive i
  valori nel `.csv`, come fa Excel.
- La conversione è a senso unico e può perdere funzionalità che il formato
  di origine ha ma OOXML no. `.doc`, `.ppt`, `.hwp` e i formati ODF mostrano
  una finestra di conferma che lo dice; spunta "Convert without asking next
  time" per saltarla, e "Ask before converting legacy files" in Settings →
  General la riattiva.

## Sviluppo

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

L'app sheets richiede inoltre una toolchain Rust per il suo sidecar xlsx
(`cargo` nel PATH); `npm run build -w @genoffice/sheets` la compila
automaticamente. Consulta [CONTRIBUTING.md](../../CONTRIBUTING.md) per i
controlli che ogni modifica deve superare e per come vengono accettate le
pull request.

## Community

GenOffice è in sviluppo attivo e il tuo feedback lo plasma.

- **Segnala un bug o richiedi una funzionalità** su
  [GitHub Issues](https://github.com/genspark-ai/genoffice/issues).
- **Unisciti alla chat di gruppo di GenOffice** su
  [GenTeam](https://genoffice.ai/join) per parlare con il team e con altri
  utenti.
- **Segui [@merrickbuilds](https://x.com/merrickbuilds) su X** per note di
  rilascio, demo e ciò che verrà costruito in seguito.
- **Metti una stella al repo** se GenOffice ti è utile — è il modo migliore
  per supportare il progetto.

## FAQ

<details>
<summary><b>GenOffice è gratuito?</b></summary>

Sì. GenOffice è gratuito e open source sotto licenza Apache-2.0 — nessuna
prova, nessun piano a pagamento per le app in sé.

</details>

<details>
<summary><b>GenOffice può aprire file Microsoft Word, Excel e PowerPoint?</b></summary>

Sì. GenOffice apre e salva file nativi `.docx`, `.xlsx` e `.pptx`. Il
salvataggio preserva i byte: le parti del file che non hai toccato vengono
riscritte byte per byte, così i documenti continuano a funzionare in
Microsoft Office.
Si aprono anche i vecchi file `.doc`/`.dot`, `.xls` e `.ppt`, come copie
convertite `.docx`/`.xlsx`/`.pptx` — vedi [I file datati e ODF si aprono come
copie convertite](#legacy-and-odf-files-open-as-converted-copies).

</details>

<details>
<summary><b>GenOffice funziona offline?</b></summary>

La modifica dei documenti è completamente locale — i file non lasciano mai
il tuo computer per essere aperti, modificati, salvati o convertiti. Le
funzionalità AI (agenti, ricerca, strumenti per le immagini) richiedono una
connessione di rete, con l'accesso Genspark oppure con una tua chiave API
per il modello.

</details>

<details>
<summary><b>GenOffice può modificare file PDF?</b></summary>

Sì — una vera modifica di testo e immagini nel PDF, che riscrive il content
stream della pagina preservando i font originali, non con annotazioni che
coprono il testo.

</details>

<details>
<summary><b>GenOffice può convertire PDF in Word, Excel o PowerPoint?</b></summary>

Sì — completamente in locale: estrazione a livello di carattere con PDFium
più un'analisi del layout basata sulla geometria, nessun servizio cloud,
nessun upload. Sono coperte anche le pagine scansionate: su macOS e Windows
l'OCR di sistema le legge, così vengono convertite in testo modificabile
invece che in un'immagine di pagina.

</details>

<details>
<summary><b>Posso usare un mio modello AI o una mia chiave API?</b></summary>

Sì. Oltre all'accesso Genspark senza chiavi, GenOffice supporta l'uso della
tua chiave per Claude, OpenAI, Gemini, DeepSeek, Kimi, GLM, Qwen, Doubao,
MiniMax, Grok, Mistral, OpenRouter, Requesty, Opper, Cheaper Inference, Atlas Cloud e OpenCode Zen/Go, più qualsiasi endpoint
compatibile con OpenAI — inclusi i server con modelli locali. Ricerca,
generazione di immagini e analisi di immagini/video richiedono le proprie
chiavi in Settings → AI Media & Search.

</details>

<details>
<summary><b>Posso disattivare il pannello AI?</b></summary>

Sì. Settings → AI include un interruttore **Show the AI sidebar**. Spento,
ogni editor nasconde la barra laterale e i nuovi documenti smettono di aprirla
da soli. Un'azione AI esplicita — un pulsante della barra multifunzione, una
voce di menu — apre comunque il pannello per quel documento, e chiudendolo
torna a essere nascosto.

</details>

<details>
<summary><b>GenOffice può convertire HTML in Word?</b></summary>

Sì — Export as Word nell'app HTML produce un `.docx` nativo e modificabile,
interamente in locale. La pagina viene renderizzata nel Chromium integrato e
ridotta a vere strutture Word: titoli, paragrafi, elenchi, tabelle, card,
righe KPI, campi modulo e sfondi di pagina; solo gli elementi visivi senza
un equivalente in Word (grafici, icone, box decorati) vengono incorporati
come immagini.

</details>

<details>
<summary><b>Posso guidare GenOffice da Claude Code, Codex, Cursor o da uno script?</b></summary>

Sì. GenOffice installa una riga di comando `genoffice` che esegue gli stessi
motori senza interfaccia grafica: ispeziona, converti, crea, leggi e modifica
documenti da un terminale o da uno script, con output `--json` per i
programmi. Lo skill per agenti incluso insegna a Claude Code, Codex, Cursor,
Gemini CLI, GitHub Copilot, OpenCode e Windsurf a usarla; installalo da
**Impostazioni → Integrazioni**. Vedi
[Riga di comando e skill per agenti](#command-line-and-agent-skill).

</details>

<details>
<summary><b>GenOffice raccoglie dati?</b></summary>

Le build ufficiali inviano per impostazione predefinita analytics d'uso
limitate, e puoi disattivare l'invio in qualsiasi momento in Settings →
General. Le analytics non inviano mai il contenuto dei documenti, i nomi dei
file, i percorsi dei file, l'identità dell'account o gli indirizzi email.
Consulta [GenOffice Privacy](../../PRIVACY.md) per l'elenco completo di
eventi e dati raccolti.

</details>

## Sicurezza

Consulta [SECURITY.md](../../SECURITY.md) per la postura di sicurezza dei
processi (sandboxing del renderer, validazione IPC, filtro dei link esterni)
e i modelli di minaccia per i contenuti generati dall'AI.

## Ringraziamenti

GenOffice non sarebbe possibile senza questi progetti open source:

- [Electron](https://www.electronjs.org/) — il runtime desktop per ogni app.
- [Univer](https://github.com/dream-num/univer) (Apache-2.0) — il core
  dell'interfaccia per fogli di calcolo che Sheets estende.
- [PDFium](https://pdfium.googlesource.com/pdfium/) (BSD-3-Clause, incluso
  tramite [@embedpdf/pdfium](https://github.com/embedpdf/embed-pdf-viewer))
  — il motore del content stream dietro la vera modifica di testo e immagini
  nei PDF.
- [pdf.js](https://github.com/mozilla/pdf.js) (Apache-2.0) e
  [pdf-lib](https://github.com/Hopding/pdf-lib) (MIT) — rendering PDF e
  assemblaggio dei documenti.
- [Tiptap](https://tiptap.dev/) / [ProseMirror](https://prosemirror.net/) —
  i block editor di Docs e Markdown.
- [CodeMirror](https://codemirror.net/) (MIT) — l'editor sorgente nell'app
  HTML.
- [Konva](https://konvajs.org/) — rendering su canvas per Slides e per i
  grafici di Sheets.
- [HarfBuzz](https://github.com/harfbuzz/harfbuzz) (wasm) — metriche di
  text-shaping per le scritture complesse.
- [calamine](https://github.com/tafia/calamine) e
  [IronCalc](https://github.com/ironcalc/IronCalc) — i livelli di lettura e
  calcolo del sidecar Rust per xlsx.
- [libeot](https://github.com/umanwizard/libeot) (MPL-2.0) — il decoder
  MicroType Express per i font PowerPoint incorporati, portato in
  TypeScript.
- [rhwp](https://github.com/edwardkim/rhwp) (MIT) — legge i documenti `.hwp`
  binari convertendoli in HWPX per l'importazione Hancom; la sua build
  WebAssembly include i crate Rust e il port Volexity di hwp-extract elencati
  nelle note di terze parti. "한글", "한컴", "HWP" e "HWPX" sono marchi
  registrati di Hancom Inc.; GenOffice non è affiliato a Hancom.
- [React](https://react.dev/) (MIT) — il livello dell'interfaccia utente di
  ogni app.
- [Mermaid](https://mermaid.js.org/) (MIT) e [KaTeX](https://katex.org/)
  (MIT) — diagrammi e formule matematiche in Markdown e Docs.
- [opentype.js](https://opentype.js.org/) (MIT) — l'analisi dei font per le
  metriche e la ricerca dei glifi.
- [JSZip](https://stuk.github.io/jszip/) (MIT) e
  [fast-xml-parser](https://github.com/NaturalIntelligence/fast-xml-parser)
  (MIT) — i livelli del contenitore OOXML e XML.
- [Fluent UI System Icons](https://github.com/microsoft/fluentui-system-icons)
  (MIT) — il set di icone usato nelle barre multifunzione.
- [electron-updater](https://www.electron.build/) (MIT) — gli aggiornamenti
  all'interno dell'app.
- I font Liberation, Carlito, Caladea e Noto CJK (OFL/Apache-2.0) — font per
  documenti incluse nel bundle.

`npm run notices` rigenera il riepilogo delle licenze di terze parti incluse
(`tools/gen-third-party-notices.mjs`); tutte le dipendenze a runtime sono
MIT/Apache-2.0/BSD-3-Clause/OFL.

## Licenza

GenOffice è distribuito con licenza [Apache License 2.0](../../LICENSE), con
un'unica eccezione: la directory `ee/` è riservata a futuri moduli
enterprise ed è coperta dalla
[GenOffice Enterprise License](../../ee/LICENSE).

I nomi e i loghi GenOffice e Genspark sono marchi di Mainfunc, Inc. La
licenza Apache-2.0 non concede il permesso di utilizzarli (vedi la sezione
6); i fork dovrebbero usare un proprio branding.
