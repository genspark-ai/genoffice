<p align="center">
  <a href="https://genoffice.ai/">
    <picture>
      <source srcset="../assets/readme/hero-dark.webp" media="(prefers-color-scheme: dark)">
      <img src="../assets/readme/hero.webp" alt="GenOffice — het open-source AI-kantoorpakket: Docs, Sheets, Slides, PDF, Markdown en HTML met een ingebouwd AI-paneel" width="100%">
    </picture>
  </a>
</p>

<h1 align="center">GenOffice</h1>

<p align="center"><b>De eerste volwaardige open-source AI-officesuite ter wereld.</b><br>
Word-, Excel-, PowerPoint- en PDF-bestanden, bewerkt door jou en je AI, opgeslagen in de echte formaten.</p>

<p align="center"><b>Nieuw:</b> <a href="#voice-control"><b>spraakbesturing — zoals OpenAI Skydive, maar open source</b></a>.<br>
Spreek een opdracht uit en het echte bestand wordt bewerkt, op Mac, Windows en Linux. Standaard uitgeschakeld.</p>

<p align="center"><b>Nieuw:</b> <a href="#narrated-video"><b>slides die zichzelf presenteren — ingesproken video en korte film</b></a>.<br>
Een deck wordt een video die de kijker erdoorheen praat, met een kant-en-klare stem of je eigen stem. Elke zin blijft bewerkbaar.</p>

<p align="center">
  <a href="../../LICENSE"><img src="https://img.shields.io/github/license/genspark-ai/genoffice" alt="Licentie: Apache-2.0"></a>
  <a href="https://github.com/genspark-ai/genoffice/releases/latest"><img src="https://img.shields.io/github/v/release/genspark-ai/genoffice" alt="Nieuwste release"></a>
  <a href="https://github.com/genspark-ai/genoffice/releases"><img src="https://img.shields.io/github/downloads/genspark-ai/genoffice/total" alt="Downloads"></a>
  <a href="https://github.com/genspark-ai/genoffice/stargazers"><img src="https://img.shields.io/github/stars/genspark-ai/genoffice?style=flat" alt="GitHub-sterren"></a>
  <a href="https://x.com/merrickbuilds"><img src="https://img.shields.io/badge/follow-%40merrickbuilds-000000?logo=x&logoColor=white" alt="Volg @merrickbuilds op X"></a>
</p>

<p align="center"><a href="../../README.md">English</a> · <a href="README.es.md">Español</a> · <a href="README.pt-BR.md">Português</a> · <a href="README.de.md">Deutsch</a> · <a href="README.fr.md">Français</a> · <a href="README.zh-CN.md">简体中文</a> · <a href="README.zh-TW.md">繁體中文</a> · <a href="README.ko.md">한국어</a> · <a href="README.ja.md">日本語</a> · <a href="README.ar.md">العربية</a> · <a href="README.ru.md">Русский</a> · <a href="README.it.md">Italiano</a> · <b>Nederlands</b> · <a href="README.pl.md">Polski</a> · <a href="README.cs.md">Čeština</a> · <a href="README.id.md">Bahasa Indonesia</a> · <a href="README.ms.md">Bahasa Melayu</a> · <a href="README.th.md">ไทย</a> · <a href="README.hi.md">हिन्दी</a> · <a href="README.he.md">עברית</a> · <a href="README.vi.md">Tiếng Việt</a> · <a href="README.tr.md">Türkçe</a> · <a href="README.hu.md">Magyar</a></p>

<p align="center">
  <a href="#download"><b>Download</b></a> ·
  <a href="#voice-control"><b>Spraakbesturing</b></a> ·
  <a href="#narrated-video"><b>Ingesproken video</b></a> ·
  <a href="#skills"><b>Skills</b></a> ·
  <a href="#command-line-and-agent-skill"><b>CLI</b></a> ·
  <a href="#mcp-server"><b>MCP</b></a> ·
  <a href="https://genoffice.ai/"><b>Website</b></a> ·
  <a href="https://genoffice.ai/join"><b>Community</b></a> ·
  <a href="https://x.com/merrickbuilds"><b>X</b></a> ·
  <a href="../../PRIVACY.md"><b>Privacy</b></a>
</p>

GenOffice is een gratis, open-source alternatief voor Microsoft Office voor
macOS, Windows en Linux. Het opent en bewaart native `.docx`-, `.xlsx`- en
`.pptx`-bestanden, bewerkt PDF, Markdown en HTML, en zet bij elk document een
AI-agent — geen los chatvenstertje erbij geplakt, maar een editor die het
bestand leest, de wijziging doorvoert en je precies laat zien wat er is
aangepast. ODF-bestanden (`.odt`, `.ods`, `.odp` en de
`.ott`/`.ots`/`.otp`-sjablonen) worden geopend als bewerkbare
OOXML-kopieën, net als oude Word-bestanden (`.doc`/`.dot`), Excel 97-bestanden
(`.xls`), PowerPoint 97–2003-bestanden (`.ppt`) en Hancom-documenten (`.hwp`,
`.hwpx`); de imports zijn open-only — opslaan schrijft OOXML, nooit het
bronformaat.

- **Echte formaten, byte-behoudend.** Alleen wat je bewerkt, wordt herschreven.
  Al het overige in het bestand blijft byte-voor-byte behouden, zodat
  documenten gewoon blijven werken in Word, Excel en PowerPoint.
- **AI die je kunt controleren.** Wijzigingen komen binnen als tracked changes
  en diffs met terugdraaien in één klik. Spreadsheets krijgen live formules,
  geen geplakte getallen. Decks en pagina's worden op het canvas gegenereerd
  en blijven volledig bewerkbaar. Verberg een Docs-selectie of een
  Sheets-celbereik voor het model en de AI ziet alleen een benoemde
  placeholder; de originele woorden blijven in het bestand staan en komen
  terug. Verbergen geldt alleen voor de AI in de app — de CLI, MCP-tools en
  headless export lezen het bestand direct en zien deze woorden nog steeds.
- **Lokaal by design.** Bestanden worden op je eigen machine geopend, bewerkt,
  opgeslagen en geconverteerd. PDF → Word / Excel / PowerPoint, Markdown →
  Word en HTML → Word draaien allemaal on-device. Alleen de AI-aanroepen
  verlaten de machine, naar de provider die jij kiest.
- **Vind bestanden op wat erin staat.** Het startscherm doorzoekt de namen,
  mappen en volledige tekst van je `.docx`-, `.xlsx`-, `.pptx`-, PDF-,
  Markdown- en HTML-bestanden vanuit een lokale SQLite-index, inclusief CJK.
  Optioneel worden de beste treffers opnieuw gerangschikt door
  **[TypeSafe Jev](https://typesafe.ai/)**, het System One-beoordelingsmodel,
  zodat het bestand dat je vraag beantwoordt bovenaan staat.
- **Stel vragen aan je bestanden, met bronnen.** Geef een set documenten een
  ster en **Ask AI** op het startscherm beantwoordt vragen over al die
  documenten heen, met bij elke bewering het bestand erachter, zodat je het
  kunt openen en controleren.
- **Jouw eigen keys, of geen enkele.** Log in met Genspark en je hoeft niets te
  regelen, of gebruik je eigen key voor Claude, OpenAI, Gemini, DeepSeek,
  Kimi, GLM, Qwen, Doubao, MiniMax, Grok, Mistral, OpenRouter, Requesty,
  Opper, Cheaper Inference, Atlas Cloud, of elk OpenAI-compatibel endpoint,
  inclusief lokale servers.
- **Praat ertegen.** Spraakbesturing, in de geest van OpenAI
  Skydive en open source: zeg "make a three-slide deck from this" of "undo
  that" en GenOffice bewerkt het geopende bestand. Standaard uitgeschakeld —
  zie [Spraakbesturing](#voice-control).
- **Stuur het verhaal mee, niet alleen de slides.** Slides schrijft voor elke
  slide een script, spreekt het in en exporteert een video met ondertitels en
  een aanwijzer op datgene waarover wordt gesproken — of stelt het deck opnieuw
  samen tot een korte film. Zie [Slides die zichzelf
  presenteren](#narrated-video).
- **Scriptbaar en klaar voor agents.** De app levert een
  `genoffice`-opdrachtregel en een skill voor Claude Code, Codex, Cursor,
  Gemini CLI, GitHub Copilot, OpenCode en Windsurf mee, zodat een coding
  agent echte Office-bestanden op je eigen machine kan maken, converteren,
  lezen en bewerken zonder een venster te openen.

**Haal het hier:** [macOS](https://github.com/genspark-ai/genoffice/releases/latest) (Apple Silicon en Intel) ·
[Windows](https://github.com/genspark-ai/genoffice/releases/latest) (x64 en Arm) ·
[Linux](https://github.com/genspark-ai/genoffice/releases/latest) (deb, rpm, AppImage) —
details en vereisten in [Download](#download).

## <a id="voice-control"></a>Spraakbesturing — zoals OpenAI Skydive, maar open source

**Zeg het, en GenOffice doet het — in het echte bestand.** Skydive liet zien
hoe het kan voelen om tegen je computer te praten. GenOffice brengt hetzelfde
idee naar een officesuite waarvan je de broncode kunt lezen: spreek een
opdracht uit en de app bewerkt het geopende document, maakt er een nieuw
document van, en draait de laatste stap terug wanneer je "undo that" zegt.

<img src="../assets/readme/voice-control-motion.webp" alt="De video over GenOffice-spraakbesturing, afgespeeld als stille loop: spraakbesturing wordt aangezet in Settings, een gesproken opdracht kleurt de septembercellen boven 100.000 rood en een tweede maakt dat ongedaan, van de werkmap wordt een deck gemaakt waarvan de titel groter en blauw wordt, op een whiteboard wordt een stroomdiagram getekend, en een landingspagina voor een koffiezaak wordt gebouwd, hernoemd en van kleur veranderd" width="100%">

Alles in de video is een opname van de app die de opdracht uit het
onderschrift uitvoert; de wachttijden zijn versneld en de opdrachten zijn door
een script naar het spraakvenster gestuurd.

- **"Give every September figure above one hundred thousand a red
  background."** Er komt een voorwaardelijke opmaak op het blad. **"Undo
  that."** — en die is weer weg.
- **"Make a three-slide deck from this."** De werkmap wordt aan Slides
  doorgegeven en komt terug als bewerkbare `.pptx`. **"Make the title bigger
  and turn it blue."** De titel verandert op de dia die je voor je hebt.
- **"Open a whiteboard and draw our order approval flow."** Een nieuw
  whiteboard, met het swimlanediagram erop.
- **"Make a landing page for a small neighborhood coffee shop."** Er wordt een
  pagina geschreven, waarna **"Change the shop name to Blue Door Coffee."** en
  **"Make the buttons green."** die verder bewerken.

|                   | GenOffice-spraakbesturing                                                           | OpenAI Skydive                  |
| ----------------- | ----------------------------------------------------------------------------------- | ------------------------------- |
| Draait op         | macOS, Windows, Linux                                                               | macOS (Windows in de maak)      |
| Broncode          | Open, Apache-2.0                                                                    | Gesloten                        |
| Toegang           | Gratis app; log in met Genspark of gebruik je eigen modellen                        | ChatGPT Pro en Business Premium |
| Waar het op werkt | Het document dat in GenOffice geopend is, en andere applicaties op macOS en Windows | De applicaties op je Mac        |

**Standaard uitgeschakeld.** Zet het aan onder **Settings › Voice**; er verschijnt een microfoonknop op
de tabbalk. Spreek, of typ dezelfde opdracht in het spraakvenster. Als je bij
Genspark bent ingelogd, gaan je spraak en de opdracht naar Genspark om te
worden herkend en uitgevoerd; vul anders je eigen modellen in onder **Settings
› Voice › Voice control models**. Het model bepaalt hoe elke opdracht wordt
uitgevoerd, dus dezelfde zin volgt niet altijd dezelfde route — zeg "undo
that" als een stap niet is wat je bedoelde. Het bedienen van andere
applicaties vereist de toegankelijkheids- en schermopnamerechten van het
systeem en is beschikbaar op macOS en Windows.

## <a id="narrated-video"></a>Slides die zichzelf presenteren — ingesproken video en korte film

**Een deck dat je verstuurt, komt aan zonder jou. Nu kan het het verhaal
meenemen.** Slides schrijft wat een presentator bij elke slide zou zeggen,
spreekt het zin voor zin in en exporteert een `.mp4` waarin het deck wordt
gepresenteerd: ondertitels onder de slide, en een aanwijzer op de grafiek, het
getal of de regel waar elke zin over gaat. Stuur de video naar een klant vóór
het gesprek, naar de collega die de vergadering miste, of post hem — niemand
hoeft ervoor te gaan zitten om iets op te nemen.

<img src="../assets/readme/slides-narrated-video-motion.webp" alt="Een stille loop waarin GenOffice Slides een ingesproken video maakt van een lanceringsdeck van acht slides voor een verzonnen espressomachine met de naam Brio One: in de instellingen voor de voice-over worden een kant-en-klare stem, de cursor als aanwijzer en zachte muziek gekozen, één zin uit het script van een slide wordt opnieuw getypt en alleen die zin wordt opnieuw ingesproken, de video wordt geëxporteerd, de voltooide video toont een cursor die beweegt naar waar elke zin over gaat, met de zin als ondertitel, en een korte film van hetzelfde deck toont de belangrijkste cijfers ervan" width="100%">

Alles in de loop is een opname van de app; de wachttijden zijn versneld en de
loop heeft geen geluid.

- **Een script, geen black box.** Het script van elke slide staat ernaast in
  het Script-paneel. Typ een zin opnieuw, voeg er een toe, laat hem naar een
  ander element wijzen, of laat de AI een slide herschrijven — alleen de
  gewijzigde zinnen worden opnieuw ingesproken.
- **Een kant-en-klare stem, of je eigen stem.** Kies een van de kant-en-klare
  stemmen in verschillende talen, of de stem die je hebt opgenomen onder
  **Settings › Voice**. Kies het tempo, hoe de video aanwijst — een cursor, een
  markeerkader of een spotlight —, of er ondertitels te zien zijn, en de
  achtergrondmuziek.
- **Twee soorten video uit één deck.** De **ingesproken video** loopt de slides
  door zoals jij ze zou presenteren, voor als het om de inhoud gaat. De **korte
  film** stelt het hele deck opnieuw samen tot 20 tot 40 seconden beweging met
  een soundtrack, voor als het deck eerst de aandacht moet verdienen.
- **Het blijft een deck.** Het script en de voice-over worden in de `.pptx`
  opgeslagen, dus het bestand is nog steeds als slides te openen, te bewerken
  en te presenteren.

Beide staan op het tabblad **Video** in Slides: **Create Narrated Video** en
daarna **Export Video**; of **Generate short film**. Voor de stemmen moet je
bij Genspark zijn ingelogd, en de korte film wordt geschreven door het model
dat in het AI-paneel is ingesteld. Vanuit een terminal of een agent spreekt
`genoffice slides narrate deck.pptx` een deck op dezelfde manier in — zie
[Opdrachtregel en agent-skill](#command-line-and-agent-skill).

## Demo

Zeven apps, één AI-paneel, een bestandszoekfunctie met herrangschikking door
TypeSafe Jev, een Ask AI die vanuit je bestanden met een ster antwoordt, met
bronnen, en een opdrachtregel voor je coding agent. Elke
screenshot toont de echte app op macOS, met de AI aangestuurd vanuit de
prompt die je in het paneel kunt lezen.

### 1 · Docs — open en bewerk `.docx` met een AI die je kunt controleren

<table>
<tr>
<td width="50%"><img src="../assets/readme/docs-report.webp" alt="GenOffice Docs toont een pagina van een jaarverslag in twee kolommen met een cover-afbeelding over de volledige breedte, een KPI-tabel met arcering, koptekst en voettekst, op 80% zoom met het AI-paneel ingeklapt"></td>
<td width="50%"><img src="../assets/readme/docs-ai.webp" alt="GenOffice Docs: een bedrijfsoverzicht met een bannerafbeelding; de AI heeft de Overview compacter gemaakt en een nieuwe sectie met opsommingstekens toegevoegd, en het paneel biedt een terugdraaifunctie met één klik"></td>
</tr>
<tr>
<td><b>Opent het bestand precies zoals Word het opmaakt</b> — secties in twee kolommen, beeldvullende afbeeldingen, tabellen met arcering, koppen en voetteksten, paginering op basis van Words regelmetriek. Stijlen, opmerkingen, tracked changes, vergelijkingen, inkt en content controls komen ongewijzigd terug. Het tabblad <b>Mailings</b> maakt van het document een samenvoegsjabloon: kies een ontvangerslijst als <code>.xlsx</code> of <code>.csv</code>, voeg echte <code>MERGEFIELD</code>s in, bekijk per record een voorbeeld en voeg samen tot één document of één <code>.docx</code> per record.</td>
<td><b>Vraag om de wijziging</b> — de AI leest de blokken die het nodig heeft, herschrijft de Overview en voegt een nieuwe sectie met opsommingstekens toe. Elke AI-beurt is een snapshot die je kunt terugdraaien; met <b>Track changes</b> ingeschakeld komen wijzigingen binnen als revisies in Word-stijl. Vraag in plaats daarvan om een mindmap en het antwoord is een interactief diagram van het hele document: inklapbare takken, zoomen en pannen, een klik op een knooppunt stelt een vervolgvraag, en verwijzingen springen terug naar het blok waar ze vandaan komen.</td>
</tr>
</table>

### 2 · Sheets — `.xlsx` met live formules en grafieken, geen geplakte getallen

<table>
<tr>
<td width="50%"><img src="../assets/readme/sheets-ai.webp" alt="GenOffice Sheets: de AI heeft een Summary-blad toegevoegd met omzet per regio en categorie via SUMIF-formules, plus een kolomdiagram, en meldt 43 toegepaste wijzigingen met een knop om ongedaan te maken"></td>
<td width="50%"><img src="../assets/readme/sheets-qa.webp" alt="GenOffice Sheets: gevraagd welke regio de omzet in Q2 aanvoerde, antwoordt de AI Europa met de uitsplitsing per categorie en verwijst als links naar de cellen die het heeft gebruikt, naast het Orders-blad"></td>
</tr>
<tr>
<td><b>Bouw het</b> — met één zin voegt de agent een Summary-blad toe met echte <code>SUMIF</code>-formules per regio en categorie, voegt een kolomdiagram in, en past de 43 wijzigingen toe als één batch die je in één keer ongedaan kunt maken.</td>
<td><b>Stel een vraag</b> — vragen over de werkmap komen terug met de redenering en de exacte cellen als klikbare verwijzingen. Onder de motorkap: een eigen Rust-<code>.xlsx</code>-engine, draaitabellen, slicers, voorwaardelijke opmaak, formule-traceren en afbeeldingen die als Excel-native rich values in cellen zijn ingesloten — bij het opnieuw openen in Excel zitten ze nog steeds in de cel. Celnotities kunnen een afbeelding bevatten, getoond onder de popup van de notitie.</td>
</tr>
</table>

### 3 · Slides — van een prompt naar een `.pptx`-deck

<img src="../assets/readme/slides-generate.webp" alt="Timelapse van GenOffice Slides dat de Aurora Home investeerdersdeck genereert: de AI plant het verhaal in het paneel, dia's verschijnen één voor één op het canvas, en de voltooide deck eindigt met de afsluitende vraag" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/slides-cover.webp" alt="GenOffice Slides: de openingsslide van een door AI gegenereerd investeerdersdeck voor Aurora Home op het canvas, met de oorspronkelijke prompt van één regel en de samenvatting van de AI over wat het heeft gebouwd, in het paneel"></td>
<td width="50%"><img src="../assets/readme/slides-ai.webp" alt="GenOffice Slides: de vormgegeven slotslide van hetzelfde deck van 11 slides, met de miniaturenstrook links en het AI-paneel dat de verhaallijn samenvat"></td>
</tr>
<tr>
<td><b>Eén regel als input</b> — "Create a 10-slide investor pitch deck for Aurora Home…". GenOffice bepaalt de verhaallijn, zoekt de cijfers uit en zet elke slide als een echte <code>.pptx</code> op het canvas.</td>
<td><b>Een afgewerkt deck als resultaat</b> — elf vormgegeven slides met consistente typografie, beeldmateriaal en een afsluitende call-to-action; blijf bewerken met masters, layouts, slimme hulplijnen en niet-destructief bijsnijden, of laat het paneel de stijl, tekst en volgorde aanpassen. Voeg een <code>.glb</code> in en het is een echt 3D-model: draai het rond door te slepen in de editor, opgeslagen zoals PowerPoint 3D opslaat, nog steeds 3D in PowerPoint.</td>
</tr>
</table>

**Slide Show → Record** spreekt het deck slide voor slide in, met pauzeren en
hervatten. De voice-over en de tijden voor automatisch doorschakelen die hij
meet, worden in de `.pptx` opgeslagen, en PowerPoint speelt ze op dezelfde
manier af. Wil je het deck liever voor je laten inspreken, zie dan [Slides die
zichzelf presenteren](#narrated-video).

### 4 · PDF — bewerk PDF-tekst direct op de pagina, converteer PDF naar Word on-device

<table>
<tr>
<td width="50%"><img src="../assets/readme/pdf-edit.webp" alt="GenOffice PDF: Edit text mode omkadert elk tekstblok op de pagina voor bewerking op de plek zelf, terwijl het AI-paneel een vraag over het rapport beantwoordt met paginaverwijzingen"></td>
<td width="50%"><img src="../assets/readme/pdf-convert.webp" alt="GenOffice Docs toont een Word-document dat lokaal is geconverteerd vanuit de kwartaalrapportage-PDF van Helios, geopend in een tweede tab naast de originele PDF"></td>
</tr>
<tr>
<td><b>Bewerk binnen de pagina</b> — Edit text mode omkadert elk tekstblok voor herschrijven op de plek zelf; de content stream wordt via PDFium herschreven met de originele fonts, geen overplaknotitie. Stel de AI een vraag over een lang rapport en krijg antwoorden met paginaverwijzingen.</td>
<td><b>Converteer on-device</b> — <b>PDF Converter → PDF to Word</b> levert een bewerkbare <code>.docx</code> op die naast de bron in Docs opent, met koppen, cijferrijen en alinea's intact. Excel- en PowerPoint-doelen werken op dezelfde manier; gescande pagina's gaan door de systeem-OCR.</td>
</tr>
</table>

### 5 · HTML — een AI-pagina- en UI-builder, eerst een design brief

Vertel waarvoor de pagina dient en voor wie hij bedoeld is. De AI stelt eerst
een **design brief** voor — hook, kleurenpalet, typografie en stijlrichtingen
— en bouwt daarna op basis van die tokens één zelfstandig `.html`-bestand.

<img src="../assets/readme/html-restyle-motion.webp" alt="Timelapse van GenOffice HTML dat de Lumen landingspagina van stijl verandert: één Restyle-verzoek in het paneel verandert de donkere Midnight Studio-pagina in de warme Solar Daybreak-versie, terwijl elke sectie en alle inhoud op hun plek blijven" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/html-ai.webp" alt="GenOffice HTML: een gegenereerde landingspagina voor een zonne-energie bureaulamp in de donkere stijlrichting Midnight Studio, getoond in de live preview met het AI-paneel dat de net gebouwde pagina samenvat"></td>
<td width="50%"><img src="../assets/readme/html-restyle.webp" alt="Dezelfde Lumen-landingspagina, door de AI omgezet naar de warme stijlrichting Solar Daybreak: papieren achtergrond, serif-koppen en een oranje accent, met behoud van elke sectie en alle tekst"></td>
</tr>
<tr>
<td><b>Gegenereerd vanuit één prompt</b> — een gedurfde hero, featurekaarten, prijzen en een wachtlijstformulier voor Lumen, gebouwd in de stijlrichting Midnight Studio. Klik op elk element om de stijl aan te passen, dubbelklik om tekst te bewerken, of schakel over naar de CodeMirror-broncodeweergave.</td>
<td><b>Zelfde ontwerp, nieuwe richting</b> — met één <b>Restyle</b>-verzoek wisselen de tokens van de brief en past de pagina zich aan: warm papier, redactionele serif, zonoranje accent, zonder dat er iets wordt herschreven. Presenteer in volledig scherm, of exporteer als PDF of een native bewerkbaar Word-document.</td>
</tr>
</table>
<table>
<tr>
<td width="50%"><img src="../assets/readme/html-dashboard.webp" alt="GenOffice HTML: een gegenereerde persoonlijke dashboard-UI voor een freelance designer in een warme linnen stijl, met een navigatiebalk links, een begroeting in serif en vier metriekkaarten"></td>
<td width="50%"><img src="../assets/readme/html-report.webp" alt="GenOffice HTML: een gegenereerd datarapport over de EV-markt in broadsheet-stijl, met een kopregel in serif, een hoofdcijfer van 17,3 miljoen en een rij met kerncijfers"></td>
</tr>
<tr>
<td><b>UI-mockups</b> — de starter "personal dashboard" zet een persona om in een werkende layout: navigatiebalk links, begroeting, sparkline voor factureerbare uren, facturen- en bezettingskaarten, allemaal echte HTML die je zo aan een developer kunt overdragen.</td>
<td><b>Datastories</b> — de starter "data report" bouwt een redactioneel broadsheet: kopregel in serif, één hoofdcijfer, een met lijnen afgescheiden rij kerncijfers, inline SVG-grafieken en een methodologienoot.</td>
</tr>
</table>

### 6 · Markdown — een blokeditor over platte `.md`, met Ask AI

<table>
<tr>
<td width="50%"><img src="../assets/readme/markdown-ai.webp" alt="GenOffice Markdown: bij een geselecteerde alinea verschijnt een Ask AI-popover met een getypte instructie en suggestiechips zoals Polish, Make more concise, Expand en Fix grammar, plus de knoppen Send now en Add to queue"></td>
<td width="50%"><img src="../assets/readme/markdown-render.webp" alt="GenOffice Markdown toont een document met lanceringsnotities met een tabel, een Mermaid-stroomdiagram en een taaklijst, met de startprompts van het AI-paneel aan de linkerkant"></td>
</tr>
<tr>
<td><b>Ask AI over een selectie</b> — selecteer een willekeurige passage en er verschijnt een <b>Ask AI</b>-chip: typ een instructie of kies een suggestie, verstuur die direct, of verzamel meerdere aan tekst verankerde wijzigingen en voer ze in één keer uit. Dezelfde toegang bestaat in elke app.</td>
<td><b>Weergegeven, opgeslagen als platte Markdown</b> — koppen, lijsten, tabellen, afbeeldingen, codeblokken en Mermaid-diagrammen in een Tiptap-blokeditor, terugweggeschreven als platte <code>.md</code>, met een volledig lokale <b>Markdown → Word</b>-export.</td>
</tr>
</table>

**Gekoppelde notities, zoals Obsidian dat doet.** `[[wiki links]]` springen
bij een klik naar de notitie die ze noemen, typ je `[[` dan krijg je
aanvulling van notitienamen, en `![[…]]` voegt een notitie of een afbeelding
inline in. Een **Backlinks**-paneel zet elke notitie op een rij die naar de
geopende verwijst, en de **Graph**-weergave brengt de koppelingen van de hele
vault in kaart.

### <a id="7--search--find-the-file-that-answers-the-question-with-typesafe-jev"></a>7 · Zoeken — vind het bestand dat de vraag beantwoordt, met TypeSafe Jev

Elk bestand in je werkmap wordt on-device geïndexeerd: namen, mappen en de
geëxtraheerde tekst van Word-, Excel-, PowerPoint-, PDF-, Markdown- en
HTML-bestanden, in een SQLite-fulltextindex met CJK-bewuste tokenisatie. Zet
**Jev search reranking** aan en de 20 beste lokale treffers worden beoordeeld
door [TypeSafe Jev](https://typesafe.ai/blog/introducing-system-one-models-and-jev),
het System One-model dat in één aanroep per document één gekalibreerde
relevantiescore teruggeeft in plaats van tekst te genereren. De lijst wordt
op die score opnieuw geordend; als de aanroep mislukt of een time-out krijgt,
blijft de lokale volgorde staan.

<img src="../assets/readme/search-jev-motion.webp" alt="Schermopname van het GenOffice-startscherm: het typen van laptop refresh policy toont eerst een beleid voor de browsercache, een brand-refreshplan en een schema voor dashboardvernieuwing, terwijl het document met de apparatuurstandaarden onderaan staat; de pagina Instellingen toont Jev search reranking ingeschakeld onder AI Media & Search met het TypeSafe-endpoint; dezelfde zoekopdracht toont daarna het document met de apparatuurstandaarden bovenaan, met een Jev-badge naast het aantal resultaten" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/search-jev-before-after.webp" alt="Twee resultatenlijsten voor de zoekopdracht laptop refresh policy naast elkaar: zonder Jev staan het schema voor dashboardvernieuwing, het brand-refreshplan en het beleid voor het vernieuwen van de browsercache bovenaan en staat het document met de apparatuurstandaarden van het bedrijf op de vijfde plaats; met Jev staat het document met de apparatuurstandaarden, dat de driejarige vervangingscyclus voor laptops vermeldt, bovenaan"></td>
<td width="50%"><img src="../assets/readme/search-jev-settings.webp" alt="GenOffice-instellingen, pagina AI Media & Search: het blok Local file search met de schakelaar Jev search reranking, de endpointkeuze tussen OpenRouter en TypeSafe, en het veld voor de API-key"></td>
</tr>
<tr>
<td><b>Dezelfde woorden, andere antwoorden</b> — "laptop refresh policy" komt woord voor woord overeen met een beleid voor het vernieuwen van de browsercache, een brand-refreshplan en een schema voor dashboardvernieuwing, dus zet de fulltextrangschikking die bovenaan. Jev leest de fragmenten en zet het document met de apparatuurstandaarden, het document dat de driejarige vervangingscyclus vermeldt, op de eerste plaats. De <b>Jev</b>-badge naast het aantal resultaten laat zien wanneer de volgorde van het model komt.</td>
<td><b>Standaard uit, één schakelaar om aan te zetten</b> — Settings → AI Media & Search → Local file search. Kies OpenRouter of TypeSafe direct, plak een key, klik op Test connection. Alleen als de schakelaar aan staat, verlaten fragmenten van de beste treffers het apparaat; de index zelf nooit.</td>
</tr>
</table>

### 8 · Ask AI — je bestanden met een ster, beantwoord met bronnen

Geef de bestanden waarmee je werkt een ster en **Ask AI** op het startscherm
behandelt ze als een kennisbank. Stel een vraag in gewone taal; de agent
doorzoekt de bestanden met een ster, leest de bestanden die hij nodig heeft
en antwoordt met een verwijzing na elke bewering. Klik op een verwijzing en
het bestand opent in de juiste app. Voeg bestanden aan de vraag toe door ze
te slepen, te plakken of via het **+**-menu — afbeeldingen gaan als visuele
invoer naar het model — en elke vraag wordt bewaard als een eigen gesprek:
wissel ertussen, begin een nieuw gesprek, verwijder er een; de lijst
overleeft een herstart.

<img src="../assets/readme/home-ask-ai-motion.webp" alt="Schermopname van GenOffice Ask AI: de vraag quick summary, what drove our Q3 growth and how did Asia-Pacific perform wordt op het startscherm getypt; de agent leest twee bestanden met een ster en antwoordt met de lancering van de Aurora X1 en de uitbreiding in Azië-Pacific, waarbij elke bewering wordt gevolgd door een verwijzingschip die het kwartaalrapport of de werkmap met regionale verkopen noemt; een klik op de chip van de werkmap opent die in Sheets met de rij Azië-Pacific gemarkeerd" width="100%">

Ask AI doorzoekt dezelfde on-device fulltextindex als
[Zoeken](#7--search--find-the-file-that-answers-the-question-with-typesafe-jev)
en leest bestanden per pagina, zodat het model alleen de treffers en de
passages ziet waar het om heeft gevraagd, via de provider die jij hebt
gekozen. Het kan ook de ingebouwde `genoffice`-CLI aanroepen om bestanden
direct te bouwen; elk bestand verschijnt als een artefactkaart onder het
antwoord, en een klik opent het.

### 9 · CLI — je coding agent stuurt GenOffice aan, op je eigen machine

GenOffice levert een `genoffice`-opdrachtregel en een agent-skill mee.
Installeer de skill en Claude Code, Codex, Cursor, Gemini CLI, GitHub
Copilot, OpenCode of Windsurf kunnen echte Office-bestanden maken,
converteren, lezen en bewerken via dezelfde engines als de apps, zonder een
venster te openen.

<img src="../assets/readme/cli-deck-in-app.webp" alt="GenOffice Slides toont een deck van acht slides over het zonnestelsel dat een coding agent via de genoffice-opdrachtregel heeft gebouwd: de openingsslide op het canvas, acht miniaturen links en het AI-paneel geopend" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/cli-slides-grid.webp" alt="De acht gerenderde slides van het zonnestelsel-deck naast elkaar: cover, tijdlijn van de ruimteverkenning, vier kerncijfers, staafdiagram van planeetdiameters, rotsplaneten tegenover reuzen, het hoofdcijfer van 99,8% voor de zon, het raster van de vier reuzen en de conclusies"></td>
<td width="50%"><img src="../assets/readme/cli-integrations.webp" alt="GenOffice-instellingen, pagina Integraties: de genoffice-skill geïnstalleerd in Claude Code, met Installeren-knoppen naast Codex en Cursor"></td>
</tr>
<tr>
<td><b>Eén prompt aan je agent</b> — "Bouw een deck van acht slides over het zonnestelsel." De agent leest de skill, schrijft een stylesheet, een outline en één paginaspecificatie per slide, genereert de twee foto's met <code>genoffice image</code> en laat <code>genoffice slides check</code> alles afwijzen wat overloopt of overlapt, voordat <code>genoffice create</code> de <code>.pptx</code> samenstelt en <code>slides render</code> per slide een PNG teruggeeft om te bekijken.</td>
<td><b>Eén keer installeren, via Instellingen → Integraties</b> — GenOffice toont de coding agents die het op deze computer vindt en schrijft de skill naar elke agent die je kiest. Of download de skill als zip, of voer <code>npx skills add genspark-ai/genoffice</code> uit. Commando's en de volledige workflow staan in <a href="#command-line-and-agent-skill">Opdrachtregel en agent-skill</a>.</td>
</tr>
</table>

### 10 · MCP — dezelfde tools via het Model Context Protocol

Elk `genoffice`-commando is ook een MCP-tool. Claude Code, Claude Desktop,
Cursor en elke andere MCP-client kunnen zelf `genoffice mcp` starten,
zonder skill om te installeren en zonder venster te openen, en krijgen 29
tools plus de op-referenties als resources. Een tweede, HTTP-server in de
app laat een agent een Word-document opbouwen in een zichtbaar
editortabblad terwijl je toekijkt.

<img src="../assets/readme/mcp-deck-motion.webp" alt="Time-lapse van Claude Code dat via de genoffice MCP-server een investeerderspresentatie van acht slides over hernieuwbare energie bouwt: zoekt naar figuren en foto's, controleert elke kandidaat-afbeelding met media, deck_start schrijft de stylesheet en de outline, deck_page voegt telkens één gecontroleerde pagina toe, deck_build stelt de .pptx samen en slides_render geeft een afbeelding van elke slide terug; het afgeronde deck opent daarna in GenOffice Slides" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/mcp-deck-in-app.webp" alt="GenOffice Slides toont het deck Renewable Energy 2026 van acht slides dat Claude Code via de genoffice MCP-server heeft gebouwd: de openingsslide met een foto van een windmolenpark op het canvas en acht miniaturen links"></td>
<td width="50%"><img src="../assets/readme/mcp-integrations.webp" alt="GenOffice-instellingen, pagina Integraties, MCP-onderdeel: het eenregelige commando claude mcp add voor Claude Code, het JSON-blok voor Cursor, Claude Desktop en andere MCP-clients, en de optie voor de lokale HTTP-server daaronder"></td>
</tr>
<tr>
<td><b>Eén prompt, 38 tool-aanroepen, geen terminal</b> — "Bouw een investeerderspresentatie van acht slides over hernieuwbare energie in 2026, met een echte foto op de omslag en overal waar een foto helpt." De agent haalt de figuren en de foto's op met <code>search</code>, vraagt <code>media</code> of elke kandidaat-afbeelding een echte foto is, roept <code>deck_start</code> aan met een stylesheet en een outline, daarna <code>deck_page</code> één keer per slide; elke pagina wordt tegen de outline en het kleurenpalet gecontroleerd voordat ze wordt bewaard, <code>deck_build</code> stelt de <code>.pptx</code> samen, <code>slides_audit</code> zoekt naar overloop, <code>slides_render</code> geeft per slide een PNG terug als beeldinhoud die het model kan bekijken, en <code>deck_replace</code> verbetert de drie pagina's die niet bevielen.</td>
<td><b>Eén keer verbinden, via Instellingen → Integraties</b> — kopieer de <code>claude mcp add</code>-regel voor Claude Code, of het JSON-blok in Cursor, Claude Desktop of een andere MCP-client. Optie B schakelt de lokale HTTP-server in voor de zichtbare Word-editor. Beide worden beschreven in <a href="#mcp-server">MCP-server</a>.</td>
</tr>
</table>

### 11 · Oude bestanden — ook `.doc`, `.xls` en `.ppt` uit de jaren 2000 gaan open

Een Word 97–2003-bestand `.doc`, een Excel-bestand `.xls` of een PowerPoint-bestand `.ppt` opent als geconverteerde `.docx`-, `.xlsx`- of `.pptx`-kopie die op je eigen computer wordt gemaakt; het originele bestand wordt nooit gewijzigd. Afbeeldingen, tabellen, formules, getalnotaties, opvullingen en opmaak blijven behouden. Wat elk formaat behoudt en laat vallen, staat in [Oude formaten en ODF-bestanden openen als geconverteerde kopieën](#legacy-and-odf-files-open-as-converted-copies).

<img src="../assets/readme/legacy-formats-motion.webp" alt="Timelapse van GenOffice dat de .ppt-, .doc- en .xls-bestanden van een fictief jaarverslag 2004 opent, daarna één dia in PowerPoint naast de geconverteerde presentatie in GenOffice" width="100%">

### 12 · Whiteboard — van één zin naar een diagram, en de AI blijft het bewerken

Beschrijf een systeem, een proces of een team en de AI tekent het op het bord als objecten die je kunt verplaatsen en opmaken: stroomdiagrammen, swimlanes, organogrammen, mindmaps, gelaagde architecturen en sequentiediagrammen. Vraag het opnieuw en de AI kleurt, verplaatst, verbindt of annoteert wat er al staat. Visio-tekeningen (`.vsdx`) openen als bewerkbare objecten, Mermaid-, draw.io- en Excalidraw-bestanden kun je importeren, en een bord exporteer je naar PNG, SVG, PDF of Visio — of zet je direct op een Docs-pagina of een Slides-dia.

<img src="../assets/readme/whiteboard-ai-motion.webp" alt="Timelapse van het GenOffice-whiteboard: één zin in het AI-paneel wordt een architectuurdiagram van een webwinkel in vier lagen; een tweede verzoek kleurt het betaalpad oranje en voegt een plaknotitie toe; daarna voegt het exportpaneel het bord in een nieuwe Slides-presentatie in" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/whiteboard-ai-edit.webp" alt="GenOffice-whiteboard: het architectuurdiagram met het betaalpad in oranje en een plaknotitie, naast het AI-paneel met de toegepaste wijzigingen"></td>
<td width="50%"><img src="../assets/readme/whiteboard-into-slides.webp" alt="GenOffice Slides: een nieuwe presentatie met de afbeelding van het whiteboarddiagram op de eerste dia"></td>
</tr>
<tr>
<td><b>Bewerken door te vragen</b> — “Maak alles op het betaalpad oranje en voeg een plaknotitie toe naast het diagram.” Het antwoord somt op wat er verandert (<i>Edit 4 · Add 1</i>) en er beweegt niets tot je het toepast.</td>
<td><b>Van het bord naar een presentatie</b> — Export board → Insert into Slides zet een afbeelding van het bord op een dia. Hetzelfde paneel exporteert PNG, SVG, PDF en Visio <code>.vsdx</code>.</td>
</tr>
</table>

## Waarom GenOffice

- **Open source**, Apache-2.0, in het openbaar ontwikkeld op GitHub.
- **Van jou om te draaien.** Native apps voor macOS, Windows en Linux;
  bestanden blijven op je eigen schijf en elke bewerking, opslag en conversie
  gebeurt op je eigen machine.
- **Echte Office-bestanden.** Native `.docx`, `.xlsx` en `.pptx`,
  byte-behoudend: de delen van een bestand die je niet hebt aangeraakt, worden
  precies zo gekopieerd als ze waren.
- **Een AI die het document zelf bewerkt.** Tracked changes in Docs, live
  formules en grafieken in Sheets, slides die direct op het canvas worden
  getekend, elke AI-beurt een snapshot waarnaar je kunt teruggaan.
- **Je eigen model, je eigen key.** Log in met Genspark, of gebruik een key
  voor Claude, OpenAI, Gemini, DeepSeek en meer, inclusief lokale servers en
  elk OpenAI-compatibel endpoint.
- **PDF goed gedaan.** Bewerk tekst direct op de pagina en converteer PDF
  naar Word, Excel of PowerPoint on-device, met systeem-OCR voor scans.
- **Ook Markdown en HTML**, met hetzelfde AI-paneel en lokale export naar
  Word.
- **Zoeken dat het antwoord vindt, niet het trefwoord.** Fulltext zoeken in
  elk document in je mappen, on-device geïndexeerd, met optionele
  herrangschikking door TypeSafe Jev, het System One-beoordelingsmodel.
- **Ask AI over al je bestanden.** Geef de bestanden die ertoe doen een ster
  en stel vragen in gewone taal; elk antwoord verwijst naar het bestand waar
  het vandaan komt, één klik verderop.
- **Skills.** Kant-en-klare skills of je eigen `SKILL.md`, toegevoegd via het **+**-menu van elk AI-paneel.
- **Scriptbaar.** Een `genoffice`-opdrachtregel, een agent-skill en een
  MCP-server stellen elke engine ter beschikking van Claude Code, Claude
  Desktop, Codex, Cursor en andere agents, nog altijd on-device.
- **Gratis**, voor individuen en teams.

## AI-backends

**Log in met Genspark** en er is niets te configureren: modelaanroepen lopen
via de Genspark-proxy (de Claude-, GPT- en Gemini-families) en de agents
krijgen toegang tot web- en beeldzoeken, beeldgeneratie en analyse van beeld,
audio en video.

**Of gebruik je eigen key.** Onder Settings → AI vind je Claude, OpenAI,
Gemini, DeepSeek, Kimi, GLM, Qwen, Doubao, MiniMax, Grok, Mistral, OpenRouter, Requesty, Opper, Cheaper Inference, Atlas Cloud, SiliconFlow, PPIO, Command Code
en OpenCode Zen/Go, plus een aangepast slot voor elk OpenAI-compatibel
endpoint (base URL + key), inclusief lokale modelservers. Zoeken en media
hebben elk hun eigen providers per capability onder **AI Media & Search**:
Serper, Serply, SearchApi, Tavily, Parallel, Keenable, Exa of Firecrawl voor webzoeken, en
OpenAI, Gemini, Doubao/Seedream, GLM, Grok, Qwen, MiniMax, Stability, FLUX of elk
OpenAI-compatibel images-endpoint voor beeldgeneratie en analyse van beeld en
video, plus DeepSeek V4.1 Flash voor beeldanalyse.

**TypeSafe Jev** herrangschikt de bestandszoekfunctie van het startscherm.
Zet onder **AI Media & Search → Local file search** Jev search reranking aan
en kies een endpoint: [OpenRouter](https://openrouter.ai/typesafe) (model
`typesafe/jev-1.13`) of de eigen API van TypeSafe. De key wordt alleen op dit
apparaat opgeslagen. Het staat standaard uit; als het aan staat, worden de
fragmenten van de 20 beste lokale treffers ter beoordeling verstuurd en
verlaat verder niets de machine.

**Parallel** werkt zonder account: de gratis Search MCP (met rate limit) is
de standaard voor webzoeken zolang er geen Genspark-login of search-key is
ingesteld, en gaat vóór de DuckDuckGo-scrape. Kies Parallel onder Web search
en vul een [Parallel](https://platform.parallel.ai/)-key in om in plaats
daarvan de Search API te gebruiken. Keenable werkt ook keyless; een key
verhoogt alleen de rate limits.

De hele suite wordt geleverd met een licht, donker en systeemthema. Thema's
veranderen alleen wat er op je scherm te zien is: exports, afdrukken en
opgeslagen bestanden behouden altijd de eigen kleuren van het document.

## <a id="skills"></a>Skills

Een skill is een `SKILL.md` die de AI vertelt hoe één taak goed te doen: een weekrapport, een NDA, een lesplan.
GenOffice levert een set mee en accepteert je eigen skills, in hetzelfde formaat dat coding-agents gebruiken.

- **Instellingen → Skills.** **Installeer** een aanbevolen skill, of **Importeer** een map, een zip of één `SKILL.md`. Bij importeren wordt niets uitgevoerd. Het tabblad **Alles** toont de hele aanbevolen catalogus op één plek, met beschrijvingen in de taal van de app.
- **In een chat.** Open het **+**-menu naast het invoerveld van een AI-paneel, kies **Skills**, vink er een aan en verstuur. De skill gaat alleen met dat bericht mee.

---

## <a id="command-line-and-agent-skill"></a>Opdrachtregel en agent-skill

Alles wat de apps met een bestand kunnen, kan de `genoffice`-opdrachtregel
vanuit een terminal: Word, Excel, PowerPoint, PDF, Markdown en HTML
inspecteren, converteren, maken, lezen en bewerken op dezelfde engines,
headless. Hij wordt samen met GenOffice geïnstalleerd, heeft geen eigen
runtime nodig en stuurt nooit een document ergens naartoe. In combinatie met
de meegeleverde **agent-skill** maakt hij van een coding agent een
documentenwerker die echte Office-bestanden oplevert in plaats van
Markdown-benaderingen.

**Werkt met:** Claude Code, Codex, Cursor, Gemini CLI, GitHub Copilot,
OpenCode en Windsurf direct uit de doos, met elke andere agent die skills
leest, en, via de [MCP-server](#mcp-server), Claude Desktop en elke
MCP-client.

### De skill installeren

| Hoe                                       | Wat er gebeurt                                                                                                                                                                                                            |
| ----------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| **Instellingen → Integraties** in de app  | Toont de agents die op deze computer zijn gevonden; met één klik wordt de skill naar elke agent geschreven die je kiest. Er verschijnt een knop **Bijwerken** wanneer een GenOffice-release een nieuwere skill meebrengt. |
| **Downloaden als zip** op dezelfde pagina | De indeling die claude.ai, de Claude-desktop-apps en andere assistenten accepteren als geüploade skill.                                                                                                                   |
| `npx skills add genspark-ai/genoffice`    | Installeert vanuit deze repository in elke agent die skills ondersteunt.                                                                                                                                                  |

Start daarna een nieuwe chat en vraag om een document. De skill leert de
agent wanneer hij naar `genoffice` moet grijpen, hoe hij een bestand leest
voordat hij het bewerkt en hoe hij zijn eigen werk controleert.

### Snelstart vanuit de terminal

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

Elk commando print een samenvatting van één regel, of één JSON-object met
`--json`. Bewerkingen zijn atomair: een afgewezen op laat het bestand
onaangeroerd en komt terug met een begeleide foutmelding. `genoffice help`
toont de huidige set commando's; de volledige referentie staat in
[packages/cli/README.md](../../packages/cli/README.md).

### Wat de agent daadwerkelijk uitvoert

Het zonnestelsel-deck in de [demo](#demo) kostte één prompt in Claude Code.
Daarachter volgde de agent de gefaseerde workflow van de skill en
controleerde de CLI elke fase voordat de volgende begon:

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

Binnen `genoffice` vindt geen enkele modelaanroep plaats: de agent doet het
denkwerk, de CLI het bouwen en controleren, en het resultaat opent in
GenOffice of PowerPoint als een gewone `.pptx`.

### <a id="mcp-server"></a>MCP-server

Dezelfde commando's zijn ook beschikbaar als
[Model Context Protocol](https://modelcontextprotocol.io)-tools, voor
assistenten die geen terminal kunnen draaien of waaraan je liever geen
terminal geeft. Er zijn twee manieren om te verbinden, allebei getoond met
kant-en-klare snippets in **Instellingen → Integraties → MCP**:

| Manier                               | Wat het is                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                  |
| ------------------------------------ | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| **A · `genoffice mcp`** (aanbevolen) | Een stdio-server die de assistent zelf start; GenOffice hoeft niet open te staan. Eén tool per commando (`info`, `convert`, `create_docx`, `create_xlsx`, `create_pptx`, `create_pdf`, `docs_read` / `docs_apply` / `docs_check`, `sheet_*`, `slides_*`, `render`, `guide`, `search`, `image`, `media`, `open`) plus de gefaseerde deck-flow `deck_start` → `deck_page` → `deck_build` → `deck_replace`. Ops, specs en Markdown worden inline doorgegeven, dus werkt ook een client zonder bestandssysteem. |
| **B · Lokale HTTP-server**           | Draait binnen de GenOffice-app op `http://127.0.0.1:3093/mcp` (Streamable HTTP, met legacy SSE). De tools ervan sturen een zichtbaar Word-editortabblad aan: `create_session`, `insert_content`, `replace_blocks`, `apply_ops`, `read_document`, `save_session`, en je ziet het document vorm aannemen. Standaard uit; zet hem aan in hetzelfde instellingenscherm.                                                                                                                                         |
| **C · `genoffice mcp --http`**       | De stdio-toolset als Streamable HTTP-server voor clients op andere machines: een container, een sandbox, een gedeelde machine in je netwerk. Bestanden reizen mee met de aanroepen: `PUT /files/<name>` uploadt er een en geeft een URL terug, elke `file`-parameter accepteert een http(s)-URL, en een tool die een bestand schrijft, geeft het terug als download-URL plus, als het klein is, de bytes als MCP-resource. `--host 0.0.0.0` stelt hem open voor het netwerk, `--token` beveiligt hem.       |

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

Via HTTP krijgt elke sessie een eigen scratchmap, relatieve paden en
deck-mappen worden daarbinnen opgelost, `open` wordt niet aangeboden, en
zolang `GENOFFICE_ALLOWED_ROOTS` niet is ingesteld, kunnen de tools de eigen
bestandsopslag van de server niet verlaten. `render`, `convert` naar PDF en
`create_pdf` starten nog steeds een verborgen GenOffice-proces, dus een
headless host heeft de geïnstalleerde app en een virtueel display
(`xvfb-run`) nodig.

`genoffice` is hier de CLI die met de app wordt meegeleverd (op macOS
`/Applications/GenOffice.app/Contents/Resources/cli/genoffice`; het
instellingenscherm toont het exacte pad voor jouw installatie). De server
draagt zijn eigen workflow-instructies mee en stelt de op-referenties
beschikbaar als `genoffice://guide/*`-resources, dus is er geen skill
nodig; de skill en de MCP-server kunnen naast elkaar bestaan en de
assistent kiest er één. Cloudfuncties (`search`, `image`, `media`) lopen
nog steeds via de provider die in GenOffice is ingesteld; al het andere
draait lokaal, en `GENOFFICE_ALLOWED_ROOTS` beperkt elke tool tot de
mappen die je opgeeft.

Het deck over hernieuwbare energie uit de [demo](#demo) laat zien hoe één
prompt in Claude Code met alleen de `genoffice` MCP-server aangesloten er
aan de protocolkant uitziet:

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

Achtendertig aanroepen, ongeveer dertien minuten, en de assistent heeft
nooit een terminal aangeraakt: de figuren, de foto's, de gidsen, de
controles en de renders reisden allemaal als MCP-tool-resultaten. Alleen
`search` en `media` verlieten de machine, naar de provider die in
GenOffice is geconfigureerd.

## <a id="download"></a>Download

| Platform                             | Vereisten                                               | Download                                                                                    |
| ------------------------------------ | ------------------------------------------------------- | ------------------------------------------------------------------------------------------- |
| **macOS** — Apple Silicon (arm64)    | macOS 11+                                               | [Nieuwste `.dmg` (arm64)](https://github.com/genspark-ai/genoffice/releases/latest)         |
| **macOS** — Intel (x64)              | macOS 11+                                               | [Nieuwste `.dmg` (x64)](https://github.com/genspark-ai/genoffice/releases/latest)           |
| **Windows** (x64, de meeste pc's)    | Windows 10+, Intel/AMD                                  | [Nieuwste `-x64.exe`-installer](https://github.com/genspark-ai/genoffice/releases/latest)   |
| **Windows** op Arm (ARM64)           | Windows 11 op Arm (Snapdragon X en vergelijkbare chips) | [Nieuwste `-arm64.exe`-installer](https://github.com/genspark-ai/genoffice/releases/latest) |
| **Linux** — Debian / Ubuntu          | x86_64, glibc 2.34+ (Ubuntu 22.04 of nieuwer)           | [Nieuwste `.deb`](https://github.com/genspark-ai/genoffice/releases/latest)                 |
| **Linux** — Fedora / RHEL / openSUSE | x86_64, glibc 2.34+ (Fedora 35+, RHEL 9+, Leap 15.6+)   | [Nieuwste `.rpm`](https://github.com/genspark-ai/genoffice/releases/latest)                 |
| **Linux** — overige distributies     | x86_64, glibc 2.34+, FUSE 2                             | [Nieuwste `.AppImage`](https://github.com/genspark-ai/genoffice/releases/latest)            |

Alle builds komen van `main`; de macOS- en Windows-installers zijn gesigneerd.
Oudere versies staan op de pagina [Releases](https://github.com/genspark-ai/genoffice/releases).

<details>
<summary><b>Installeren op Linux</b></summary>

De deb installeer je met apt — dat haalt de afhankelijkheden op en voegt
GenOffice toe aan het toepassingenmenu:

```bash
sudo apt install ./genoffice_<version>_amd64.deb
```

Op Fedora, de RHEL-familie of openSUSE installeer je in plaats daarvan de rpm:

```bash
sudo dnf install ./genoffice-<version>.x86_64.rpm     # Fedora / RHEL family
sudo zypper install ./genoffice-<version>.x86_64.rpm  # openSUSE
```

De deb en rpm voegen ook lege sjablonen toe voor Dolphin van KDE Plasma:
rechtsklik in een map → **Nieuw aanmaken** toont _GenOffice Document_,
_GenOffice Spreadsheet_ en _GenOffice Presentation_. Ze staan in
`/usr/share/templates` en worden samen met het pakket verwijderd.

De AppImage draait direct: installeer de FUSE 2-runtime
(`sudo apt install libfuse2`; op Ubuntu 24.04 heet het pakket `libfuse2t64`),
maak het bestand uitvoerbaar en start het:

```bash
chmod +x GenOffice-<version>.AppImage
./GenOffice-<version>.AppImage
```

Op een Chromebook draaien dezelfde pakketten in de Linux-omgeving (Crostini) — de details staan in [docs/platforms/chromeos.md](../platforms/chromeos.md).

</details>

## Hoe het werkt

Zeven Electron-apps — Docs, Sheets, Slides, PDF, Markdown, HTML en de shell
met tabbladen — delen één engine-laag van pure TypeScript-packages plus een
Rust-sidecar voor `.xlsx`. Het originele bestand is altijd de source of
truth: wijzigingen worden toegepast als gerichte patches, en alles wat de
editor niet heeft aangeraakt, komt ongewijzigd terug uit de rondgang.

```
open docx ─► archive original by hash (never touched)
          ─► parse word/document.xml into a block tree, each block anchored to its original XML
          ─► Tiptap editor (manual + AI editing, dirty tracking)
save      ─► dirty blocks → OOXML fragments (referencing existing styles only)
          ─► splice into the original document.xml; untouched blocks keep their bytes
          ─► repack the zip; every other entry is copied byte-for-byte
```

De pakket-voor-pakket-rondleiding (docx/pptx-engines, `pdf2docx`,
`html2docx`, de agent-core en providers) vind je in
[CONTRIBUTING.md](../../CONTRIBUTING.md#engine-packages).

### <a id="legacy-and-odf-files-open-as-converted-copies"></a>Oude formaten en ODF-bestanden openen als geconverteerde kopieën

Formaten die GenOffice niet kan terugschrijven — oude Word-bestanden
`.doc`/`.dot`, Hancom `.hwp`/`.hwpx`, Excel 97 `.xls`, `.tsv`, oude
PowerPoint-bestanden `.ppt` en de OpenDocument-familie (`.odt`, `.ott`,
`.ods`, `.ots`, `.odp`, `.otp`) — zijn imports, geen native bestanden.
Bij het openen wordt zo'n bestand op je eigen machine geconverteerd naar een
`.docx`-, `.xlsx`- of `.pptx`-kopie en wordt die kopie geopend; het origineel
wordt nooit meer gelezen en nooit beschreven.

- Docs en Slides vragen eerst waar de kopie moet komen (standaard de
  gelijknamige `.docx`/`.pptx` naast het origineel), zodat elke latere
  opslag daar terechtkomt. Een `.ppt` wordt geconverteerd met zijn masters,
  vormgeometrie, opvullingen, afbeeldingen en tekstopmaak, zodat het deck
  eruitziet zoals PowerPoint het toonde; notities, animaties, overgangen en
  hyperlinks worden nog niet meegenomen.
- Sheets opent de geconverteerde werkmap meteen en leidt de eerste keer
  opslaan via Opslaan als naar een nieuwe `.xlsx`. `.csv` is de uitzondering:
  het behoudt zijn identiteit en Opslaan schrijft de waarden terug naar de
  `.csv`, net als Excel.
- De conversie is eenrichtingsverkeer en kan functies laten vallen die het
  bronformaat wel heeft maar OOXML niet. `.doc`, `.ppt`, `.hwp` en de
  ODF-formaten tonen een bevestigingsdialoog die dat meldt; vink "Convert
  without asking next time" aan om die over te slaan, en "Ask before
  converting legacy files" onder Settings → General zet hem weer aan.

## Ontwikkeling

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

De sheets-app heeft daarnaast een Rust-toolchain nodig voor de xlsx-sidecar
(`cargo` op je PATH); `npm run build -w @genoffice/sheets` compileert die
automatisch. Zie [CONTRIBUTING.md](../../CONTRIBUTING.md) voor de checks die
elke wijziging moet doorstaan en hoe pull requests worden gemerged.

## Community

GenOffice wordt actief doorontwikkeld en jouw feedback bepaalt mee de
richting.

- **Meld een bug of vraag een functie aan** via
  [GitHub Issues](https://github.com/genspark-ai/genoffice/issues).
- **Doe mee aan de GenOffice-groepschat** op
  [GenTeam](https://genoffice.ai/join) om met het team en andere gebruikers te
  praten.
- **Volg [@merrickbuilds](https://x.com/merrickbuilds) op X** voor release
  notes, demo's en wat er hierna wordt gebouwd.
- **Geef de repo een ster** als je iets aan GenOffice hebt — dat is de beste
  manier om het project te steunen.

## Veelgestelde vragen

<details>
<summary><b>Is GenOffice gratis?</b></summary>

Ja. GenOffice is gratis en open source onder de Apache-2.0-licentie — geen
proefperiode, geen betaalde laag voor de apps zelf.

</details>

<details>
<summary><b>Kan GenOffice bestanden van Microsoft Word, Excel en PowerPoint openen?</b></summary>

Ja. GenOffice opent en bewaart native `.docx`-, `.xlsx`- en `.pptx`-bestanden.
Opslaan is byte-behoudend: delen van het bestand die je niet hebt aangeraakt,
worden byte-voor-byte terugweggeschreven, zodat documenten gewoon blijven
werken in Microsoft Office.
Oude `.doc`/`.dot`-, `.xls`- en `.ppt`-bestanden gaan ook open, als
geconverteerde `.docx`/`.xlsx`/`.pptx`-kopieën — zie [Oude formaten en
ODF-bestanden openen als geconverteerde
kopieën](#legacy-and-odf-files-open-as-converted-copies).

</details>

<details>
<summary><b>Werkt GenOffice offline?</b></summary>

Documenten bewerken is volledig lokaal — bestanden verlaten je machine nooit
om te worden geopend, bewerkt, opgeslagen of geconverteerd. De AI-functies
(agents, search, beeldtools) hebben een netwerkverbinding nodig, met ofwel
een Genspark-login of je eigen model-API-key.

</details>

<details>
<summary><b>Kan GenOffice PDF-bestanden bewerken?</b></summary>

Ja — echte bewerking van PDF-tekst en -afbeeldingen, waarbij de content
stream van de pagina wordt herschreven met behoud van de originele fonts,
niet met overplaknotities.

</details>

<details>
<summary><b>Kan GenOffice PDF converteren naar Word, Excel of PowerPoint?</b></summary>

Ja — volledig on-device: tekenniveau-extractie met PDFium plus
geometrie-gebaseerde layout-analyse, geen cloudservice, geen upload. Gescande
pagina's worden ook ondersteund: op macOS en Windows leest de systeem-OCR ze,
zodat ze worden omgezet naar bewerkbare tekst in plaats van een
pagina-afbeelding.

</details>

<details>
<summary><b>Kan ik mijn eigen AI-model of API-key gebruiken?</b></summary>

Ja. Naast de keyless Genspark-login ondersteunt GenOffice je eigen key voor
Claude, OpenAI, Gemini, DeepSeek, Kimi, GLM, Qwen, Doubao, MiniMax, Grok,
Mistral, OpenRouter, Requesty, Opper, Cheaper Inference, Atlas Cloud en OpenCode Zen/Go, plus elk OpenAI-compatibel endpoint —
inclusief lokale modelservers. Search, beeldgeneratie en analyse van beeld en
video gebruiken hun eigen keys onder Settings → AI Media & Search.

</details>

<details>
<summary><b>Kan ik het AI-paneel uitzetten?</b></summary>

Ja. Onder Settings → AI staat de schakelaar **Show the AI sidebar**. Zet hem
uit en elke editor verbergt de zijbalk; nieuwe documenten openen hem niet
meer automatisch. Een expliciete AI-actie — een knop in het lint, een
menu-item — opent het paneel nog steeds voor dat document, en na het sluiten
is hij weer verborgen.

</details>

<details>
<summary><b>Kan GenOffice HTML converteren naar Word?</b></summary>

Ja — Export as Word in de HTML-app levert volledig on-device een native,
bewerkbare `.docx` op. De pagina wordt gerenderd in de ingebouwde Chromium en
teruggebracht tot echte Word-structuren: koppen, alinea's, lijsten, tabellen,
kaarten, KPI-rijen, formuliervelden en paginaachtergronden; alleen visuals
zonder Word-equivalent (grafieken, iconen, gestileerde vakken) worden als
afbeelding ingevoegd.

</details>

<details>
<summary><b>Kan ik GenOffice aansturen vanuit Claude Code, Codex, Cursor of een script?</b></summary>

Ja. GenOffice installeert een `genoffice`-opdrachtregel die dezelfde engines
headless draait: documenten inspecteren, converteren, maken, lezen en
bewerken vanuit een terminal of een script, met `--json`-uitvoer voor
programma's. De meegeleverde agent-skill leert Claude Code, Codex, Cursor,
Gemini CLI, GitHub Copilot, OpenCode en Windsurf ermee werken; installeer hem
via **Instellingen → Integraties**. Zie
[Opdrachtregel en agent-skill](#command-line-and-agent-skill).

</details>

<details>
<summary><b>Verzamelt GenOffice gegevens?</b></summary>

De officiële, kant-en-klare builds versturen standaard beperkte
gebruiksanalyse, en je kunt rapportage op elk moment uitschakelen onder
Settings → General. Analytics verstuurt nooit documentinhoud, bestandsnamen,
bestandspaden, accountidentiteit of e-mailadressen. Zie
[GenOffice Privacy](../../PRIVACY.md) voor de volledige lijst van events en
gegevens die worden gedeeld.

</details>

## Beveiliging

Zie [SECURITY.md](../../SECURITY.md) voor de beveiligingsaanpak van de
processen (renderer-sandboxing, IPC-validatie, external-link gating) en de
dreigingsmodellen voor door AI gegenereerde content.

## Met dank aan

GenOffice zou niet mogelijk zijn zonder deze open-source projecten:

- [Electron](https://www.electronjs.org/) — de desktop-runtime voor elke app.
- [Univer](https://github.com/dream-num/univer) (Apache-2.0) — de
  spreadsheet-UI-kern waarop Sheets is gebouwd.
- [PDFium](https://pdfium.googlesource.com/pdfium/) (BSD-3-Clause, gebundeld
  via [@embedpdf/pdfium](https://github.com/embedpdf/embed-pdf-viewer)) — de
  content-stream-engine achter echte bewerking van PDF-tekst en
  -afbeeldingen.
- [pdf.js](https://github.com/mozilla/pdf.js) (Apache-2.0) en
  [pdf-lib](https://github.com/Hopding/pdf-lib) (MIT) — PDF-rendering en het
  samenstellen van documenten.
- [Tiptap](https://tiptap.dev/) / [ProseMirror](https://prosemirror.net/) —
  de blokeditors in Docs en Markdown.
- [CodeMirror](https://codemirror.net/) (MIT) — de broncode-editor in HTML.
- [Konva](https://konvajs.org/) — canvas-rendering voor Slides en
  Sheets-grafieken.
- [HarfBuzz](https://github.com/harfbuzz/harfbuzz) (wasm) —
  text-shaping-metrieken voor complexe schriftsystemen.
- [calamine](https://github.com/tafia/calamine) en
  [IronCalc](https://github.com/ironcalc/IronCalc) — de read- en calc-laag
  van de Rust-xlsx-sidecar.
- [libeot](https://github.com/umanwizard/libeot) (MPL-2.0) — de MicroType
  Express-decoder voor ingesloten PowerPoint-lettertypen, overgezet naar
  TypeScript.
- [rhwp](https://github.com/edwardkim/rhwp) (MIT) — leest binaire
  `.hwp`-documenten in als HWPX voor de Hancom-import; de WebAssembly-build
  bevat de Rust-crates en de Volexity-port van hwp-extract die in de
  kennisgevingen van derden staan. "한글", "한컴", "HWP" en "HWPX" zijn
  geregistreerde handelsmerken van Hancom Inc.; GenOffice is niet gelieerd
  aan Hancom.
- [React](https://react.dev/) (MIT) — de UI-laag van elke app.
- [Mermaid](https://mermaid.js.org/) (MIT) en [KaTeX](https://katex.org/)
  (MIT) — diagrammen en wiskunde in Markdown en Docs.
- [opentype.js](https://opentype.js.org/) (MIT) — lettertype-parsing voor
  metrieken en glyph-opzoeking.
- [JSZip](https://stuk.github.io/jszip/) (MIT) en
  [fast-xml-parser](https://github.com/NaturalIntelligence/fast-xml-parser)
  (MIT) — de OOXML-container- en XML-laag.
- [Fluent UI System Icons](https://github.com/microsoft/fluentui-system-icons)
  (MIT) — de icoonset in de linten.
- [electron-updater](https://www.electron.build/) (MIT) — updates binnen
  de app.
- Liberation, Carlito, Caladea en Noto CJK-fonts (OFL/Apache-2.0) —
  meegeleverde documentfonts.

`npm run notices` genereert het gebundelde overzicht van licenties van derden
opnieuw (`tools/gen-third-party-notices.mjs`); alle runtime-dependencies zijn
MIT/Apache-2.0/BSD-3-Clause/OFL.

## Licentie

GenOffice wordt uitgebracht onder de [Apache License 2.0](../../LICENSE), met
één uitzondering: de map `ee/` is gereserveerd voor toekomstige
enterprise-modules en valt onder de
[GenOffice Enterprise License](../../ee/LICENSE).

De namen en logo's van GenOffice en Genspark zijn handelsmerken van Mainfunc,
Inc. De Apache-2.0-licentie geeft geen toestemming om deze te gebruiken (zie
sectie 6); forks moeten hun eigen branding gebruiken.
