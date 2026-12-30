<p align="center">
  <a href="https://genoffice.ai/">
    <picture>
      <source srcset="../assets/readme/hero-dark.webp" media="(prefers-color-scheme: dark)">
      <img src="../assets/readme/hero.webp" alt="GenOffice — open-source AI kancelářský balík: Docs, Sheets, Slides, PDF, Markdown a HTML s vestavěným AI panelem" width="100%">
    </picture>
  </a>
</p>

<h1 align="center">GenOffice</h1>

<p align="center"><b>První plnohodnotný open-source AI kancelářský balík na světě.</b><br>
Soubory Word, Excel, PowerPoint a PDF, upravované vámi a vaší AI, ukládané zpět ve skutečných formátech.</p>

<p align="center"><b>Novinka:</b> <a href="#voice-control"><b>hlasové ovládání — jako OpenAI Skydive, ale open source</b></a>.<br>
Vyslovte příkaz a upraví skutečný soubor — na Macu, Windows i Linuxu. Ve výchozím stavu vypnuté.</p>

<p align="center"><b>Novinka:</b> <a href="#narrated-video"><b>snímky, které se prezentují samy — namluvené video a krátký film</b></a>.<br>
Z prezentace se stane video, které jí diváka provede — přednastaveným hlasem, nebo vaším vlastním. Každou větu lze dál upravovat.</p>

<p align="center">
  <a href="../../LICENSE"><img src="https://img.shields.io/github/license/genspark-ai/genoffice" alt="Licence: Apache-2.0"></a>
  <a href="https://github.com/genspark-ai/genoffice/releases/latest"><img src="https://img.shields.io/github/v/release/genspark-ai/genoffice" alt="Nejnovější verze"></a>
  <a href="https://github.com/genspark-ai/genoffice/releases"><img src="https://img.shields.io/github/downloads/genspark-ai/genoffice/total" alt="Stažení"></a>
  <a href="https://github.com/genspark-ai/genoffice/stargazers"><img src="https://img.shields.io/github/stars/genspark-ai/genoffice?style=flat" alt="Hvězdy na GitHubu"></a>
  <a href="https://x.com/merrickbuilds"><img src="https://img.shields.io/badge/follow-%40merrickbuilds-000000?logo=x&logoColor=white" alt="Sledujte @merrickbuilds na X"></a>
</p>

<p align="center"><a href="../../README.md">English</a> · <a href="README.es.md">Español</a> · <a href="README.pt-BR.md">Português</a> · <a href="README.de.md">Deutsch</a> · <a href="README.fr.md">Français</a> · <a href="README.zh-CN.md">简体中文</a> · <a href="README.zh-TW.md">繁體中文</a> · <a href="README.ko.md">한국어</a> · <a href="README.ja.md">日本語</a> · <a href="README.ar.md">العربية</a> · <a href="README.ru.md">Русский</a> · <a href="README.it.md">Italiano</a> · <a href="README.nl.md">Nederlands</a> · <a href="README.pl.md">Polski</a> · <b>Čeština</b> · <a href="README.id.md">Bahasa Indonesia</a> · <a href="README.ms.md">Bahasa Melayu</a> · <a href="README.th.md">ไทย</a> · <a href="README.hi.md">हिन्दी</a> · <a href="README.he.md">עברית</a> · <a href="README.vi.md">Tiếng Việt</a> · <a href="README.tr.md">Türkçe</a> · <a href="README.hu.md">Magyar</a></p>

<p align="center">
  <a href="#download"><b>Stažení</b></a> ·
  <a href="#voice-control"><b>Hlasové ovládání</b></a> ·
  <a href="#narrated-video"><b>Namluvené video</b></a> ·
  <a href="#skills"><b>Skilly</b></a> ·
  <a href="#command-line-and-agent-skill"><b>CLI</b></a> ·
  <a href="#mcp-server"><b>MCP</b></a> ·
  <a href="https://genoffice.ai/"><b>Web</b></a> ·
  <a href="https://genoffice.ai/join"><b>Komunita</b></a> ·
  <a href="https://x.com/merrickbuilds"><b>X</b></a> ·
  <a href="../../PRIVACY.md"><b>Soukromí</b></a>
</p>

GenOffice je bezplatná open-source alternativa k Microsoft Office pro macOS,
Windows a Linux. Otevírá a ukládá nativní soubory `.docx`, `.xlsx` a `.pptx`,
upravuje PDF, Markdown a HTML a ke každému dokumentu přidává AI agenta —
nejde o přilepené chatovací okno, ale o editor, který soubor přečte,
provede požadovanou úpravu a přesně vám ukáže, čeho se dotkl. Soubory ODF
(`.odt`, `.ods`, `.odp` a šablony `.ott`/`.ots`/`.otp`) se otevírají jako
editovatelné kopie OOXML, stejně jako starší soubory Wordu `.doc`/`.dot`,
Excelu 97 `.xls` a PowerPointu 97–2003 `.ppt` a dokumenty Hancom (`.hwp`,
`.hwpx`); import podporuje jen otevírání — ukládání zapisuje výhradně OOXML,
nikdy zdrojový formát.

- **Skutečné formáty, zachování na úrovni bajtů.** Přepíše se jen to, co
  upravíte. Vše ostatní v souboru zůstává bajtově identické, takže dokumenty
  dál bezproblémově fungují ve Wordu, Excelu a PowerPointu.
- **AI, kterou můžete zkontrolovat.** Úpravy přicházejí jako sledované změny
  a rozdíly s možností vrátit je jedním kliknutím. Tabulky získávají živé
  vzorce, ne vložená čísla. Prezentace a stránky se generují přímo na plochu
  a zůstávají plně editovatelné. Skryjete-li před modelem výběr v Docs nebo
  oblast buněk v Sheets, uvidí AI jen pojmenovaný zástupný symbol; původní
  slova zůstávají v souboru a vrací se zpět. Skrývání se týká jen AI této
  aplikace — CLI, MCP nástroje a headless export čtou soubor přímo a tento
  text stále vidí.
- **Lokální už z principu.** Soubory se otevírají, upravují, ukládají
  i převádějí přímo na vašem počítači. PDF → Word / Excel / PowerPoint
  a Markdown → Word i HTML → Word běží celé na zařízení. Zařízení opouštějí
  jen volání AI, a to k poskytovateli, kterého si sami vyberete.
- **Hledejte soubory podle toho, co říkají.** Domovská obrazovka prohledává
  názvy, složky a plný text vašich souborů `.docx`, `.xlsx`, `.pptx`, PDF,
  Markdown a HTML v lokálním indexu SQLite, včetně CJK. Volitelně nejlepší
  výsledky přeřadí **[TypeSafe Jev](https://typesafe.ai/)**, posuzovací model
  System One, takže soubor, který odpovídá na vaši otázku, je první.
- **Ptejte se svých souborů, se zdroji.** Označte sadu dokumentů hvězdičkou
  a **Ask AI** na domovské obrazovce odpovídá na otázky napříč nimi a u každého
  tvrzení cituje soubor, ze kterého vychází, takže jej můžete otevřít
  a ověřit.
- **Vaše klíče, nebo žádné.** Přihlaste se přes Genspark a klíče nepotřebujete,
  nebo použijte vlastní klíč pro Claude, OpenAI, Gemini, DeepSeek, Kimi, GLM,
  Qwen, Doubao, MiniMax, Grok, Mistral, OpenRouter, Requesty, Opper, Cheaper
  Inference, Atlas Cloud nebo jakýkoli OpenAI kompatibilní endpoint, včetně
  lokálních serverů.
- **Mluvte na něj.** Hlasové ovládání v duchu OpenAI Skydive,
  a to open source: řekněte "make a three-slide deck from this" nebo
  "undo that" a GenOffice upraví otevřený soubor. Ve výchozím stavu vypnuté —
  viz [Hlasové ovládání](#voice-control).
- **Pošlete i výklad, nejen snímky.** Slides ke každému snímku napíše scénář,
  namluví ho a vyexportuje video s titulky a ukazatelem na tom, o čem se právě
  mluví — nebo z prezentace složí krátký film. Viz [Snímky, které se prezentují
  samy](#narrated-video).
- **Skriptovatelný a připravený pro agenty.** Aplikace obsahuje příkazový
  řádek `genoffice` a skill pro Claude Code, Codex, Cursor, Gemini CLI,
  GitHub Copilot, OpenCode a Windsurf, takže kódovací agent může na vašem
  počítači vytvářet, převádět, číst a upravovat skutečné soubory Office, aniž
  by otevřel jediné okno.

**Stáhnout:** [macOS](https://github.com/genspark-ai/genoffice/releases/latest) (Apple Silicon a Intel) ·
[Windows](https://github.com/genspark-ai/genoffice/releases/latest) (x64 a Arm) ·
[Linux](https://github.com/genspark-ai/genoffice/releases/latest) (deb, rpm, AppImage) —
podrobnosti a požadavky najdete v sekci [Stažení](#download).

## <a id="voice-control"></a>Hlasové ovládání — jako OpenAI Skydive, ale open source

**Řekněte to a GenOffice to udělá — ve skutečném souboru.** Skydive ukázal,
jaké to může být, mluvit se svým počítačem. GenOffice přináší stejnou myšlenku
do kancelářského balíku, jehož zdrojový kód si můžete přečíst: vyslovte příkaz
a GenOffice upraví otevřený dokument, vytvoří z něj nový a vezme poslední krok
zpět, když řeknete "undo that".

<img src="../assets/readme/voice-control-motion.webp" alt="Video hlasového ovládání GenOffice přehrávané jako němá smyčka: hlasové ovládání se zapne v Nastavení, vyslovený příkaz podbarví zářijové buňky nad 100 000 červeně a další to vrátí zpět, ze sešitu vznikne prezentace a její nadpis se zvětší a zmodrá, na tabuli se nakreslí vývojový diagram a vytvoří se, přejmenuje a přebarví úvodní stránka kavárny" width="100%">

Vše ve videu je záznam aplikace, která provádí příkaz uvedený v titulku;
čekání je zrychlené a příkazy do hlasového okna posílal skript.

- **"Give every September figure above one hundred thousand a red background."**
  Na listu přibude podmíněné formátování. **"Undo that."** — a je pryč.
- **"Make a three-slide deck from this."** Sešit se předá aplikaci Slides
  a vrátí se jako upravitelný `.pptx`. **"Make the title bigger and turn it blue."**
  Nadpis se změní na snímku přímo před vámi.
- **"Open a whiteboard and draw our order approval flow."** Nová tabule
  a na ní diagram s plaveckými dráhami.
- **"Make a landing page for a small neighborhood coffee shop."** Stránka se
  napíše a pak ji dál upravují příkazy **"Change the shop name to Blue Door Coffee."**
  a **"Make the buttons green."**

|               | Hlasové ovládání GenOffice                                                | OpenAI Skydive                 |
| ------------- | ------------------------------------------------------------------------- | ------------------------------ |
| Běží na       | macOS, Windows, Linux                                                     | macOS (Windows se připravuje)  |
| Zdrojový kód  | Otevřený, Apache-2.0                                                      | Uzavřený                       |
| Přístup       | Aplikace zdarma; přihlaste se přes Genspark, nebo použijte vlastní modely | ChatGPT Pro a Business Premium |
| S čím pracuje | Dokument otevřený v GenOffice a další aplikace na macOS a Windows         | Aplikace na vašem Macu         |

**Ve výchozím stavu vypnuté.** Zapněte ho v
**Settings › Voice**; na panelu karet se
objeví tlačítko mikrofonu. Mluvte, nebo stejný příkaz napište do hlasového okna.
Když jste přihlášeni ke Gensparku, vaše řeč a příkaz se posílají do Gensparku,
kde se rozpoznají a provedou; jinak vyplňte vlastní modely v
**Settings › Voice › Voice control models**. O tom, jak každý příkaz
provést, rozhoduje model, takže stejná věta nejde vždy stejnou cestou — když
krok není to, co jste chtěli, řekněte "undo that". Ovládání jiných aplikací
vyžaduje systémová oprávnění pro usnadnění přístupu a nahrávání obrazovky a je
dostupné na macOS a Windows.

## <a id="narrated-video"></a>Snímky, které se prezentují samy — namluvené video a krátký film

**Prezentace, kterou pošlete, dorazí bez vás. Teď si výklad může přinést s
sebou.** Slides napíše, co by přednášející řekl u každého snímku, namluví to
větu po větě a vyexportuje `.mp4`, ve kterém je prezentace odprezentovaná:
titulky pod snímkem a ukazatel na grafu, čísle nebo řádku, o kterém daná věta
mluví. Pošlete ho klientovi před hovorem, kolegovi, který na poradě chyběl,
nebo ho zveřejněte — nikdo si nemusí sedat a nic nahrávat.

<img src="../assets/readme/slides-narrated-video-motion.webp" alt="Němá smyčka, ve které GenOffice Slides vytváří namluvené video z osmisnímkové prezentace k uvedení smyšleného kávovaru na espresso jménem Brio One: v nastavení komentáře se vybere přednastavený hlas, ukazatel v podobě kurzoru a jemná hudba, jedna věta ve scénáři snímku se přepíše a znovu se namluví jen tato věta, video se vyexportuje, hotové video ukazuje kurzor, který se přesouvá k tomu, o čem daná věta mluví, s větou jako titulkem, a krátký film vytvořený ze stejné prezentace ukazuje její hlavní čísla" width="100%">

Vše ve smyčce je záznam aplikace; čekání je zrychlené a smyčka nemá zvuk.

- **Scénář, ne černá skříňka.** Scénář každého snímku je hned vedle něj v
  panelu Script. Přepište větu, přidejte další, nasměrujte ji na jiný prvek
  nebo nechte AI snímek přepsat — znovu se namluví jen věty, které se změnily.
- **Přednastavený hlas, nebo váš vlastní.** Vyberte si některý z
  přednastavených hlasů v několika jazycích, nebo hlas, který jste nahráli v
  **Settings › Voice**. Zvolte rychlost, způsob, jakým video ukazuje —
  kurzor, zvýrazňovací rámeček nebo bodové světlo —, zda se zobrazí titulky, a
  hudbu na pozadí.
- **Dva druhy videa z jedné prezentace.** **Namluvené video** projde snímky
  tak, jak byste je prezentovali vy — pro chvíle, kdy jde o obsah. **Krátký
  film** celou prezentaci přeskládá do 20 až 40 sekund pohybu se zvukovou
  stopou — pro chvíle, kdy si prezentace musí pozornost nejdřív získat.
- **Zůstává to prezentace.** Scénář i komentář se ukládají do `.pptx`, takže
  soubor se dál otevírá, upravuje a prezentuje jako snímky.

Obojí najdete v aplikaci Slides na kartě **Video**: **Create Narrated Video** a
poté **Export Video**; nebo **Generate short film**. Hlasy vyžadují přihlášení
ke Gensparku a krátký film píše model nastavený v AI panelu. Z terminálu nebo z
agenta namluví `genoffice slides narrate deck.pptx` prezentaci stejným
způsobem — viz [Příkazový řádek a agentní
skill](#command-line-and-agent-skill).

## <a id="demo"></a>Ukázka

Sedm aplikací, jeden AI panel, vyhledávání souborů přeřazované modelem
TypeSafe Jev, Ask AI, které odpovídá z vašich souborů s hvězdičkou a uvádí
zdroje, a příkazový řádek pro vašeho kódovacího agenta.
Každý snímek obrazovky je ze skutečné aplikace na macOS, s AI ovládanou
promptem, který si můžete přečíst v panelu.

### 1 · Docs — otevírejte a upravujte `.docx` s AI, kterou lze zkontrolovat

<table>
<tr>
<td width="50%"><img src="../assets/readme/docs-report.webp" alt="GenOffice Docs vykresluje dvoukolonovou stránku výroční zprávy s celostránkovým titulním obrázkem, podbarvenou tabulkou KPI, záhlavím a zápatím, při 80% přiblížení se sbaleným AI panelem"></td>
<td width="50%"><img src="../assets/readme/docs-ai.webp" alt="GenOffice Docs: přehled společnosti s bannerovým obrázkem; AI zestručnila sekci Overview a vložila novou sekci s odrážkami, panel nabízí vrácení jedním kliknutím"></td>
</tr>
<tr>
<td><b>Otevře soubor přesně tak, jak jej rozvrhl Word</b> — dvoukolonové sekce, obrázky přes celou stránku, podbarvené tabulky, záhlaví a zápatí, stránkování podle Wordových metrik řádkování. Styly, komentáře, sledované změny, rovnice, ruční poznámky i ovládací prvky obsahu se zachovají beze změny. Záložka <b>Mailings</b> promění dokument v šablonu hromadné korespondence: vyberte seznam příjemců <code>.xlsx</code> nebo <code>.csv</code>, vložte skutečná pole <code>MERGEFIELD</code>, prohlížejte náhled záznam po záznamu a sloučte vše do jednoho dokumentu, nebo do jednoho <code>.docx</code> na každý záznam.</td>
<td><b>Zadejte úpravu</b> — AI si přečte jen bloky, které potřebuje, přepíše sekci Overview a vloží novou sekci s odrážkami. Každé kolo AI je snímek, který lze vrátit; se zapnutým <b>sledováním změn</b> přicházejí úpravy jako revize ve stylu Wordu. Požádáte-li místo toho o myšlenkovou mapu, odpovědí je interaktivní diagram celého dokumentu: větve lze sbalovat, lze přibližovat a posouvat, kliknutí na uzel položí doplňující otázku a citace skočí zpět na blok, ze kterého pocházejí.</td>
</tr>
</table>

### 2 · Sheets — `.xlsx` s živými vzorci a grafy, ne s vloženými čísly

<table>
<tr>
<td width="50%"><img src="../assets/readme/sheets-ai.webp" alt="GenOffice Sheets: AI přidala list Summary s tržbami podle regionu a kategorie pomocí vzorců SUMIF, plus sloupcový graf, a hlásí 43 provedených změn s tlačítkem Zpět"></td>
<td width="50%"><img src="../assets/readme/sheets-qa.webp" alt="GenOffice Sheets: na dotaz, který region vedl v tržbách za Q2, AI odpovídá Evropa s rozpadem podle kategorií a jako odkazy cituje buňky, které použila, vedle listu Orders"></td>
</tr>
<tr>
<td><b>Vytvořte to</b> — z jedné věty agent přidá list Summary se skutečnými vzorci <code>SUMIF</code> podle regionu a kategorie, vloží sloupcový graf a všech 43 změn provede jako jednu dávku, kterou lze vrátit.</td>
<td><b>Zeptejte se</b> — dotazy k sešitu se vracejí s odůvodněním a konkrétními buňkami použitými jako klikatelné citace. Pod kapotou: vlastní Rust engine `.xlsx`, kontingenční tabulky, filtry, podmíněné formátování, sledování vzorců a obrázky vložené do buněk jako nativní rich values Excelu — Excel je po opětovném otevření najde stále v buňce. Poznámka buňky může obsahovat obrázek, zobrazený pod vyskakovacím okénkem poznámky.</td>
</tr>
</table>

### 3 · Slides — od promptu k prezentaci `.pptx`

<img src="../assets/readme/slides-generate.webp" alt="Časosběrný záznam GenOffice Slides generujícího investorskou prezentaci Aurora Home: AI plánuje osnovu v panelu, snímky se postupně objevují na plátně a hotová prezentace končí závěrečnou výzvou k akci" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/slides-cover.webp" alt="GenOffice Slides: titulní snímek AI vygenerované investorské prezentace Aurora Home na ploše, s původním jednořádkovým promptem a shrnutím AI o tom, co vytvořila, v panelu"></td>
<td width="50%"><img src="../assets/readme/slides-ai.webp" alt="GenOffice Slides: navržený závěrečný snímek téže 11snímkové prezentace, s pruhem miniatur vlevo a AI panelem shrnujícím dějovou linku"></td>
</tr>
<tr>
<td><b>Jeden vstupní řádek</b> — „Vytvoř 10snímkovou investorskou prezentaci pro Aurora Home…“. GenOffice naplánuje dějovou linku, vyhledá čísla a vytvoří každý snímek na ploše jako skutečný soubor `.pptx`.</td>
<td><b>Hotová prezentace na výstupu</b> — jedenáct navržených snímků s konzistentní typografií, obrázky a závěrečnou výzvou k akci; dál upravujte pomocí předloh, rozvržení, chytrých vodicích čar a nedestruktivního oříznutí, nebo požádejte panel o změnu stylu, přepsání a přeuspořádání. Vložíte-li <code>.glb</code>, získáte skutečný 3D model: v editoru jej otočíte tažením, ukládá se tak, jak PowerPoint ukládá 3D, a v PowerPointu zůstává stále 3D.</td>
</tr>
</table>

**Slide Show → Record** umožňuje prezentaci namluvit snímek po snímku,
s možností pauzy a pokračování. Komentář i časy automatického posunu snímků
změřené při nahrávání se uloží do `.pptx` a PowerPoint je přehraje stejným
způsobem. Chcete-li si prezentaci raději nechat namluvit, viz [Snímky, které se
prezentují samy](#narrated-video).

### 4 · PDF — upravujte text v PDF na místě, převádějte PDF do Wordu na zařízení

<table>
<tr>
<td width="50%"><img src="../assets/readme/pdf-edit.webp" alt="GenOffice PDF: režim Upravit text obtahuje na stránce každý textový blok pro úpravu na místě, zatímco AI panel odpovídá na dotaz ke zprávě s citacemi stránek"></td>
<td width="50%"><img src="../assets/readme/pdf-convert.webp" alt="GenOffice Docs zobrazuje dokument Word lokálně převedený z čtvrtletní zprávy Helios v PDF, otevřený na druhé záložce vedle původního PDF"></td>
</tr>
<tr>
<td><b>Upravujte přímo na stránce</b> — režim Upravit text obtahuje každý textový blok pro přepsání na místě; obsahový proud se přepisuje přes PDFium s původními fonty, ne pomocí zakrývací anotace. Zeptejte se AI na dlouhou zprávu a získejte odpovědi s citacemi stránek.</td>
<td><b>Převod na zařízení</b> — <b>PDF Converter → PDF to Word</b> vytvoří editovatelný soubor `.docx`, který se otevře v Docs vedle zdroje se zachovanými nadpisy, řádky statistik a odstavci. Cíle Excel a PowerPoint fungují stejně; skenované stránky procházejí systémovým OCR.</td>
</tr>
</table>

### 5 · HTML — AI tvůrce stránek a rozhraní, nejdřív návrhový brief

Řekněte, k čemu stránka slouží a pro koho je určená. AI nejprve navrhne
**návrhový brief** — hook, paletu, typografii a stylové směry — a teprve
podle těchto tokenů vytvoří jeden samostatný soubor `.html`.

<img src="../assets/readme/html-restyle-motion.webp" alt="Časosběrný záznam GenOffice HTML měnícího styl vstupní stránky Lumen: jeden požadavek Restyle v panelu změní temnou stránku Midnight Studio na teplou verzi Solar Daybreak, zatímco všechny sekce a veškerý obsah zůstávají na místě" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/html-ai.webp" alt="GenOffice HTML: vygenerovaná vstupní stránka pro solární stolní lampu ve tmavém stylu Midnight Studio, zobrazená v živém náhledu s AI panelem shrnujícím právě vytvořenou stránku"></td>
<td width="50%"><img src="../assets/readme/html-restyle.webp" alt="Tatáž vstupní stránka Lumen přestylovaná AI do teplého stylu Solar Daybreak: papírové pozadí, patkové titulky a oranžová akcentní barva, se zachováním všech sekcí a veškerého textu"></td>
</tr>
<tr>
<td><b>Vygenerováno z jednoho promptu</b> — výrazný hero, karty funkcí, ceník a formulář pro waitlist pro Lumen, vytvořené ve stylu Midnight Studio. Kliknutím na jakýkoli prvek jej přestylujete, dvojklikem upravíte text nebo přejdete na zdrojový pohled v CodeMirroru.</td>
<td><b>Stejný design, nový směr</b> — jeden požadavek na <b>Restyle</b> vymění tokeny briefu a stránka se jim přizpůsobí: teplý papír, editoriální patkové písmo, sluncově oranžová akcentní barva, nic se nepřepisuje. Prezentujte na celou obrazovku nebo exportujte jako PDF či nativní editovatelný dokument Word.</td>
</tr>
</table>
<table>
<tr>
<td width="50%"><img src="../assets/readme/html-dashboard.webp" alt="GenOffice HTML: vygenerované rozhraní osobního dashboardu pro nezávislého designéra ve stylu teplého lnu, s levým panelem, patkovým pozdravem a čtyřmi metrickými kartami"></td>
<td width="50%"><img src="../assets/readme/html-report.webp" alt="GenOffice HTML: vygenerovaná datová zpráva o trhu elektromobilů ve stylu novinového listu, s patkovou hlavičkou, hlavním údajem 17,3 milionu a řádkem statistik"></td>
</tr>
<tr>
<td><b>Návrhy rozhraní</b> — startovací šablona „osobní dashboard“ promění personu ve funkční rozvržení: levý panel, pozdrav, sparkline fakturovaných hodin, karty faktur a vytížení — vše skutečné HTML, které lze předat vývojáři.</td>
<td><b>Datové příběhy</b> — startovací šablona „datová zpráva“ vytvoří editoriální noviny: patková hlavička, jedno hlavní číslo, řádek statistik oddělený linkou, vložené SVG grafy a poznámka k metodice.</td>
</tr>
</table>

### 6 · Markdown — blokový editor nad čistým `.md`, s funkcí Ask AI

<table>
<tr>
<td width="50%"><img src="../assets/readme/markdown-ai.webp" alt="GenOffice Markdown: vybraný odstavec zobrazuje vyskakovací okno Ask AI se zadanou instrukcí a návrhovými čipy jako Vylepšit, Zestručnit, Rozšířit a Opravit gramatiku, plus tlačítka Odeslat hned a Přidat do fronty"></td>
<td width="50%"><img src="../assets/readme/markdown-render.webp" alt="GenOffice Markdown vykresluje dokument s poznámkami k vydání obsahující tabulku, vývojový diagram Mermaid a seznam úkolů, s úvodními prompty AI panelu vlevo"></td>
</tr>
<tr>
<td><b>Zeptejte se AI na výběr</b> — vyberte jakoukoli část textu a objeví se čip <b>Ask AI</b>: zadejte instrukci nebo vyberte návrh, odešlete ji hned, nebo zařaďte více zakotvených úprav do fronty a spusťte je najednou. Stejný vstupní bod existuje v každé aplikaci.</td>
<td><b>Vykresleno, uloženo jako čistý Markdown</b> — nadpisy, seznamy, tabulky, obrázky, blok kódu a diagramy Mermaid v blokovém editoru Tiptap, zapsané zpět jako čistý soubor `.md`, s plně lokálním exportem <b>Markdown → Word</b>.</td>
</tr>
</table>

**Prolinkované poznámky, jako to umí Obsidian.** Kliknutí na `[[wiki links]]`
přejde na poznámku, kterou pojmenovávají, po napsání `[[` se nabízí
doplňování názvů poznámek a `![[…]]` vloží poznámku nebo obrázek přímo
do textu. Panel **Backlinks** vypíše každou poznámku, která ukazuje na tu
otevřenou, a pohled **Graph** zmapuje odkazy celého trezoru.

### <a id="7--search--find-the-file-that-answers-the-question-with-typesafe-jev"></a>7 · Vyhledávání — najděte soubor, který odpovídá na otázku, s TypeSafe Jev

Každý soubor ve vaší pracovní složce se indexuje přímo na zařízení: názvy,
složky a extrahovaný text souborů Word, Excel, PowerPoint, PDF, Markdown
a HTML, ve fulltextovém indexu SQLite s tokenizací, která počítá s CJK.
Zapněte **Jev search reranking** a 20 nejlepších lokálních výsledků posoudí
[TypeSafe Jev](https://typesafe.ai/blog/introducing-system-one-models-and-jev),
model System One, který místo generování textu vrátí v jediném volání jedno
kalibrované skóre relevance pro každý dokument. Seznam se podle tohoto skóre
přeřadí; pokud volání selže nebo vyprší jeho časový limit, zůstane lokální
pořadí.

<img src="../assets/readme/search-jev-motion.webp" alt="Záznam obrazovky domovské obrazovky GenOffice: po zadání laptop refresh policy se nejprve vypíší zásady pro mezipaměť prohlížeče, plán obnovy značky a harmonogram obnovování dashboardu, zatímco dokument se standardy vybavení je poslední; stránka Nastavení ukazuje zapnutý přepínač Jev search reranking v části AI Media & Search s endpointem TypeSafe; stejné hledání pak ukazuje dokument se standardy vybavení na prvním místě s odznakem Jev vedle počtu výsledků" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/search-jev-before-after.webp" alt="Dva seznamy výsledků pro dotaz laptop refresh policy vedle sebe: bez Jev vedou harmonogram obnovování dashboardu, plán obnovy značky a zásady obnovování mezipaměti prohlížeče a dokument se standardy firemního vybavení je pátý; s Jev je dokument se standardy vybavení, který uvádí tříletý cyklus výměny notebooků, první"></td>
<td width="50%"><img src="../assets/readme/search-jev-settings.webp" alt="Nastavení GenOffice, stránka AI Media & Search: blok Local file search s přepínačem Jev search reranking, volbou endpointu mezi OpenRouter a TypeSafe a polem pro API klíč"></td>
</tr>
<tr>
<td><b>Stejná slova, jiné odpovědi</b> — „laptop refresh policy“ se slovo od slova shoduje se zásadami obnovování mezipaměti prohlížeče, plánem obnovy značky i harmonogramem obnovování dashboardu, takže fulltextové řazení je dá na první místa. Jev si přečte úryvky a posune nahoru dokument se standardy vybavení — ten, který uvádí tříletý cyklus výměny. Odznak <b>Jev</b> vedle počtu výsledků ukazuje, kdy pořadí určil model.</td>
<td><b>Ve výchozím stavu vypnuto, zapíná se jedním přepínačem</b> — Nastavení → AI Media & Search → Local file search. Zvolte OpenRouter nebo přímo TypeSafe, vložte klíč a klikněte na Test connection. Úryvky nejlepších výsledků opouštějí zařízení jen při zapnutém přepínači; samotný index nikdy.</td>
</tr>
</table>

### 8 · Ask AI — vaše soubory s hvězdičkou, zodpovězené se zdroji

Označte hvězdičkou soubory, se kterými pracujete, a **Ask AI** na domovské
obrazovce s nimi zachází jako se znalostní bází. Položte otázku běžným
jazykem; agent prohledá soubory s hvězdičkou, přečte ty, které potřebuje,
a odpoví s citací za každým tvrzením. Kliknete na citaci a soubor se otevře
ve správné aplikaci. K otázce můžete přiložit soubory přetažením, vložením
nebo z nabídky **+** — obrázky dostane model jako vizuální vstup — a každá
otázka se uchová jako samostatná konverzace: přepínejte mezi nimi, založte
novou, některou smažte; seznam přežije restart.

<img src="../assets/readme/home-ask-ai-motion.webp" alt="Záznam obrazovky GenOffice Ask AI: na domovské obrazovce se zadá otázka quick summary, what drove our Q3 growth and how did Asia-Pacific perform; agent přečte dva soubory s hvězdičkou a odpoví uvedením produktu Aurora X1 a expanzí v asijsko-pacifickém regionu, přičemž za každým tvrzením následuje citační čip s názvem čtvrtletní zprávy nebo regionálního sešitu prodejů; kliknutí na čip sešitu jej otevře v Sheets se zvýrazněným řádkem Asia-Pacific" width="100%">

Ask AI prohledává stejný fulltextový index na zařízení jako
[Vyhledávání](#7--search--find-the-file-that-answers-the-question-with-typesafe-jev)
a čte soubory po stránkách, takže model vidí jen nalezené výsledky a pasáže,
o které si řekl, přes poskytovatele, kterého jste zvolili. Umí také zavolat
vestavěné CLI `genoffice` a soubory rovnou vytvořit; každý se objeví pod
odpovědí jako karta artefaktu a kliknutím se otevře.

### 9 · CLI — váš kódovací agent řídí GenOffice, na vašem počítači

GenOffice obsahuje příkazový řádek `genoffice` a agentní skill. Nainstalujte
skill a Claude Code, Codex, Cursor, Gemini CLI, GitHub Copilot, OpenCode nebo
Windsurf mohou vytvářet, převádět, číst a upravovat skutečné soubory Office
přes stejné enginy jako aplikace, aniž by otevřely jediné okno.

<img src="../assets/readme/cli-deck-in-app.webp" alt="GenOffice Slides zobrazuje osmisnímkovou prezentaci o sluneční soustavě, kterou kódovací agent vytvořil přes příkazový řádek genoffice: titulní snímek na ploše, osm miniatur vlevo a otevřený AI panel" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/cli-slides-grid.webp" alt="Osm vykreslených snímků prezentace o sluneční soustavě vedle sebe: titul, časová osa průzkumu, čtyři klíčová čísla, sloupcový graf průměrů planet, kamenné světy versus obři, 99,8 % Slunce jako hlavní číslo, mřížka čtyř obrů a závěry"></td>
<td width="50%"><img src="../assets/readme/cli-integrations.webp" alt="Nastavení GenOffice, stránka Integrace: skill genoffice nainstalovaný do Claude Code, s tlačítky Instalovat u položek Codex a Cursor"></td>
</tr>
<tr>
<td><b>Jeden prompt vašemu agentovi</b> — „Vytvoř osmisnímkovou prezentaci o sluneční soustavě.“ Agent si přečte skill, napíše stylový list, osnovu a jednu specifikaci stránky na snímek, vygeneruje obě fotografie pomocí <code>genoffice image</code> a nechá <code>genoffice slides check</code> odmítnout vše, co přetéká nebo se překrývá, než <code>genoffice create</code> sestaví soubor <code>.pptx</code> a <code>slides render</code> vrátí ke kontrole jeden PNG na snímek.</td>
<td><b>Nainstalujte jednou, v Nastavení → Integrace</b> — GenOffice vypíše kódovací agenty, které na tomto počítači najde, a zapíše skill do každého, který vyberete. Nebo si skill stáhněte jako zip, případně spusťte <code>npx skills add genspark-ai/genoffice</code>. Příkazy a celý pracovní postup najdete v sekci <a href="#command-line-and-agent-skill">Příkazový řádek a agentní skill</a>.</td>
</tr>
</table>

### 10 · MCP — stejné nástroje přes Model Context Protocol

Každý příkaz `genoffice` je zároveň nástrojem MCP. Claude Code, Claude
Desktop, Cursor a jakýkoli jiný MCP klient si mohou sami spustit `genoffice
mcp` — bez instalace skillu a bez otevřeného okna — a získat 29 nástrojů
plus referenční příručky k operacím jako zdroje (resources). Druhý,
HTTP server uvnitř aplikace umožňuje agentovi sestavit dokument Word přímo
ve viditelné záložce editoru, zatímco se díváte.

<img src="../assets/readme/mcp-deck-motion.webp" alt="Zrychlený záznam toho, jak Claude Code staví osmislajdovou investorskou prezentaci o obnovitelné energii přes MCP server genoffice: hledá čísla a fotografie, kontroluje každou kandidátní fotografii pomocí media, deck_start zapíše stylový list a osnovu, deck_page přidává vždy jednu zkontrolovanou stránku, deck_build sestaví .pptx a slides_render vrátí obrázek každého slajdu; hotová prezentace se pak otevře v GenOffice Slides" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/mcp-deck-in-app.webp" alt="GenOffice Slides zobrazuje osmislajdovou prezentaci Renewable Energy 2026, kterou Claude Code postavil přes MCP server genoffice: titulní slajd s fotografií větrné farmy na ploše a osm miniatur vlevo"></td>
<td width="50%"><img src="../assets/readme/mcp-integrations.webp" alt="Nastavení GenOffice, stránka Integrations, část MCP: jednořádkový příkaz claude mcp add pro Claude Code, blok JSON pro Cursor, Claude Desktop a další MCP klienty, a níže možnost lokálního HTTP serveru"></td>
</tr>
<tr>
<td><b>Jeden prompt, 38 volání nástrojů, žádný shell</b> — „Vytvoř osmislajdovou investorskou prezentaci o obnovitelné energii v roce 2026, se skutečnou fotografií na titulní straně a všude, kde fotografie pomůže.“ Agent stáhne čísla a fotografie pomocí <code>search</code>, zeptá se <code>media</code>, zda je každá kandidátní fotografie skutečnou fotografií, zavolá <code>deck_start</code> se stylovým listem a osnovou, poté <code>deck_page</code> pro každý slajd; každá stránka je zkontrolována proti osnově a paletě, než je přijata, <code>deck_build</code> sestaví <code>.pptx</code>, <code>slides_audit</code> hledá přetečení, <code>slides_render</code> vrátí PNG pro každý slajd jako obrazový obsah, na který se model může podívat, a <code>deck_replace</code> opraví tři stránky, které se mu nelíbily.</td>
<td><b>Připojte se jednou, z Nastavení → Integrace</b> — zkopírujte řádek <code>claude mcp add</code> pro Claude Code, nebo blok JSON do Cursoru, Claude Desktop či jiného MCP klienta. Možnost B zapíná lokální HTTP server pro viditelný editor Word. Obojí je popsáno v sekci <a href="#mcp-server">MCP server</a>.</td>
</tr>
</table>

### 11 · Starší soubory — otevřou se i `.doc`, `.xls` a `.ppt` z nultých let

Soubor `.doc` z Wordu 97–2003, excelový `.xls` nebo powerpointový `.ppt` se otevře jako převedená kopie `.docx`, `.xlsx` nebo `.pptx` vytvořená ve vašem počítači; původní soubor se nikdy nemění. Obrázky, tabulky, vzorce, formáty čísel, výplně a rozvržení se přenesou. Co který formát zachová a co zahodí, popisuje sekce [Starší soubory a soubory ODF se otevírají jako převedené kopie](#legacy-and-odf-files-open-as-converted-copies).

<img src="../assets/readme/legacy-formats-motion.webp" alt="Časosběr: GenOffice otevírá tři soubory fiktivní výroční zprávy za rok 2004: šestisnímkový .ppt prolistovaný ve Slides, .doc s titulním obrázkem a podbarvenou tabulkou posouvaný v Docs a tabulku prodejů .xls se součty v Sheets; poté jeden snímek zobrazený vedle sebe, původní .ppt v PowerPointu vedle převedené prezentace v GenOffice" width="100%">

### 12 · Tabule — z jedné věty diagram, který AI dál upravuje

Popište systém, proces nebo tým a AI ho nakreslí na tabuli jako objekty, které můžete přesouvat a upravovat jejich vzhled: vývojové diagramy, plavecké dráhy, organizační schémata, myšlenkové mapy, vrstvené architektury a sekvenční diagramy. Požádejte znovu a přebarví, přesune, propojí nebo okomentuje to, co už na tabuli je. Výkresy Visio `.vsdx` se otevírají jako upravitelné objekty, soubory Mermaid, draw.io a Excalidraw lze importovat a tabuli lze exportovat do PNG, SVG, PDF nebo Visia — nebo ji vložit rovnou na stránku v Docs či na snímek ve Slides.

<img src="../assets/readme/whiteboard-ai-motion.webp" alt="Časosběr tabule GenOffice: jedna věta v AI panelu se změní ve čtyřvrstvý diagram architektury internetového obchodu; druhý požadavek obarví platební cestu oranžově a přidá lepicí poznámku; panel exportu pak vloží tabuli do nové prezentace ve Slides" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/whiteboard-ai-edit.webp" alt="Tabule GenOffice: diagram architektury s oranžovou platební cestou a lepicí poznámkou vedle AI panelu s použitými změnami"></td>
<td width="50%"><img src="../assets/readme/whiteboard-into-slides.webp" alt="GenOffice Slides: nová prezentace s obrázkem diagramu z tabule na prvním snímku"></td>
</tr>
<tr>
<td><b>Úpravy na požádání</b> — „Obarvi oranžově všechno na platební cestě a přidej vedle diagramu lepicí poznámku.“ Odpověď vypíše, co se změní (<i>Edit 4 · Add 1</i>), a nic se nepohne, dokud změny nepoužijete.</td>
<td><b>Z tabule do prezentace</b> — Export board → Insert into Slides umístí obrázek tabule na snímek. Stejný panel exportuje PNG, SVG, PDF a Visio <code>.vsdx</code>.</td>
</tr>
</table>

## Proč GenOffice

- **Open source**, Apache-2.0, vyvíjený otevřeně na GitHubu.
- **Váš k provozování.** Nativní aplikace pro macOS, Windows a Linux; soubory
  zůstávají na vašem disku a každá úprava, uložení i konverze probíhá na
  vašem počítači.
- **Skutečné soubory Office.** Nativní `.docx`, `.xlsx` a `.pptx` se
  zachováním na úrovni bajtů: nedotčené části souboru se kopírují přesně tak,
  jak byly.
- **AI, která upravuje dokument přímo.** Sledované změny v Docs, živé vzorce
  a grafy v Sheets, prezentace kreslené přímo na plochu, každý krok AI je
  snapshot, ke kterému se lze vrátit.
- **Vlastní model, vlastní klíč.** Přihlaste se přes Genspark, nebo použijte
  klíč pro Claude, OpenAI, Gemini, DeepSeek a další, včetně lokálních serverů
  a jakéhokoli OpenAI kompatibilního endpointu.
- **PDF udělané správně.** Upravujte text přímo na stránce a převádějte PDF
  do Word, Excel nebo PowerPoint na zařízení, se systémovým OCR pro skeny.
- **Také Markdown a HTML**, se stejným panelem AI a místním exportem do Word.
- **Vyhledávání, které najde odpověď, ne klíčové slovo.** Fulltextové
  vyhledávání ve všech dokumentech ve vašich složkách, indexované na
  zařízení, s volitelným přeřazením modelem TypeSafe Jev, posuzovacím modelem
  System One.
- **Ask AI napříč vašimi soubory.** Označte hvězdičkou soubory, na kterých
  záleží, a ptejte se běžným jazykem; každá odpověď cituje soubor, ze kterého
  pochází, a ten je na jedno kliknutí.
- **Skilly.** Hotové skilly nebo vlastní `SKILL.md`, připojené z nabídky **+** v kterémkoli AI panelu.
- **Skriptovatelný.** Příkazový řádek `genoffice`, agentní skill a MCP
  server dávají každý engine do služeb Claude Code, Claude Desktop, Codex,
  Cursor a dalších agentů, stále na zařízení.
- **Zdarma**, pro jednotlivce i týmy.

## AI backendy

**Přihlaste se přes Genspark** a nemusíte nic nastavovat: volání modelů
prochází přes proxy Genspark (rodiny Claude, GPT a Gemini) a agenti získávají
webové a obrázkové vyhledávání, generování obrázků a analýzu
obrázků/zvuku/videa.

**Nebo použijte vlastní klíč.** Nastavení → AI nabízí Claude, OpenAI, Gemini,
DeepSeek, Kimi, GLM, Qwen, Doubao, MiniMax, Grok, Mistral, OpenRouter, Requesty, Opper, Cheaper Inference, Atlas Cloud, SiliconFlow, PPIO, Command Code
a OpenCode Zen/Go, plus vlastní slot pro jakýkoli OpenAI kompatibilní
endpoint (base URL + klíč), včetně lokálních serverů s modely. Vyhledávání
a média mají vlastní poskytovatele pro každou schopnost pod **AI Media
& Search**: Serper, Serply, SearchApi, Tavily, Parallel, Keenable, Exa nebo Firecrawl
pro webové vyhledávání a OpenAI, Gemini, Doubao/Seedream, GLM, Grok, Qwen, MiniMax, Stability, FLUX
nebo jakýkoli OpenAI kompatibilní endpoint pro obrázky, generování obrázků
a analýzu obrázků/videa, plus DeepSeek V4.1 Flash pro analýzu obrázků.

**TypeSafe Jev** přeřazuje výsledky vyhledávání souborů na domovské obrazovce.
Pod **AI Media & Search → Local file search** zapněte Jev search reranking
a zvolte endpoint: [OpenRouter](https://openrouter.ai/typesafe) (model
`typesafe/jev-1.13`) nebo vlastní API TypeSafe. Klíč se ukládá pouze na tomto
zařízení. Ve výchozím stavu je funkce vypnutá; když je zapnutá, odesílají se
k posouzení úryvky 20 nejlepších lokálních výsledků a nic jiného počítač
neopouští.

**Parallel** funguje bez účtu: jeho bezplatné Search MCP (s omezením počtu
požadavků) je výchozím webovým vyhledáváním, kdykoli není nastaveno přihlášení
přes Genspark ani klíč pro vyhledávání, a má přednost před scrapováním
DuckDuckGo. Chcete-li místo toho používat Search API, vyberte Parallel pod
Web search a zadejte klíč [Parallel](https://platform.parallel.ai/). I Keenable
je bez klíče; klíč pouze zvýší limity počtu požadavků.

Celý balík nabízí světlý, tmavý a systémový vzhled. Vzhledy mění pouze to,
co je vidět na obrazovce: exporty, tisky a uložené soubory si vždy zachovávají
vlastní barvy dokumentu.

## <a id="skills"></a>Skilly

Skill je soubor `SKILL.md`, který AI říká, jak dobře zvládnout jeden úkol: týdenní report, NDA, plán hodiny.
GenOffice jich sadu dodává a přijímá i vaše vlastní, ve stejném formátu, jaký používají programovací agenti.

- **Nastavení → Skilly.** **Nainstalujte** doporučený skill nebo **Importujte** složku, zip či jediný `SKILL.md`. Při importu se nic nespouští. Karta **Vše** zobrazí celý doporučený katalog na jednom místě, s popisy v jazyce aplikace.
- **V chatu.** Otevřete nabídku **+** vedle pole pro zprávu v kterémkoli AI panelu, zvolte **Skilly**, jeden zaškrtněte a odešlete. Skill putuje jen s touto zprávou.

---

## <a id="command-line-and-agent-skill"></a>Příkazový řádek a agentní skill

Vše, co aplikace umí se souborem, umí příkazový řádek `genoffice`
z terminálu: prohlížet, převádět, vytvářet, číst a upravovat Word, Excel,
PowerPoint, PDF, Markdown a HTML na stejných enginech, bez grafického
rozhraní. Instaluje se spolu s GenOffice, nepotřebuje vlastní runtime
a nikdy žádný dokument nikam neodesílá. Ve spojení s přibaleným **agentním
skillem** promění kódovacího agenta v dokumentového pracovníka, který
vytváří skutečné soubory Office místo přibližných napodobenin v Markdownu.

**Funguje s:** Claude Code, Codex, Cursor, Gemini CLI, GitHub Copilot,
OpenCode a Windsurf hned po instalaci, s jakýmkoli dalším agentem, který čte
skilly, a díky [MCP serveru](#mcp-server) také s Claude Desktop a jakýmkoli
MCP klientem.

### Instalace skillu

| Jak                                    | Co se stane                                                                                                                                                                                |
| -------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| **Nastavení → Integrace** v aplikaci   | Vypíše agenty nalezené na tomto počítači; jedním kliknutím zapíše skill do každého, který vyberete. Když nové vydání GenOffice přinese novější skill, objeví se tlačítko **Aktualizovat**. |
| **Stáhnout jako zip** na téže stránce  | Rozložení, které claude.ai, desktopové aplikace Claude a další asistenti přijímají jako nahraný skill.                                                                                     |
| `npx skills add genspark-ai/genoffice` | Nainstaluje z tohoto repozitáře do jakéhokoli agenta podporujícího skilly.                                                                                                                 |

Pak začněte nový chat a požádejte o dokument. Skill agenta naučí, kdy sáhnout
po `genoffice`, jak si soubor přečíst před úpravou a jak zkontrolovat vlastní
práci.

### Rychlý start z terminálu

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

Každý příkaz vypíše jednořádkové shrnutí, nebo s `--json` jediný objekt JSON.
Úpravy jsou atomické: odmítnutá operace nechá soubor nedotčený a vrátí se
s návodnou chybovou hláškou. `genoffice help` vypíše aktuální sadu příkazů;
úplná reference je v [packages/cli/README.md](../../packages/cli/README.md).

### Co agent ve skutečnosti spouští

Prezentace o sluneční soustavě v [ukázce](#demo) vznikla z jediného promptu
v Claude Code. Agent za ní postupoval podle fázovaného pracovního postupu ze
skillu a CLI zkontrolovalo každou fázi, než začala další:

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

Uvnitř `genoffice` neprobíhá žádné volání modelu: agent přemýšlí, CLI staví
a kontroluje a výsledek se otevře v GenOffice nebo PowerPointu jako obyčejný
soubor `.pptx`.

### <a id="mcp-server"></a>MCP server

Stejné příkazy jsou dostupné jako nástroje [Model Context Protocol](https://modelcontextprotocol.io)
pro asistenty, kteří neumí spustit terminál nebo kterým byste ho raději
nedávali. Vedou k tomu dvě cesty, obě ukázané s připravenými fragmenty ke
zkopírování v **Nastavení → Integrace → MCP**:

| Cesta                                | Co to je                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                             |
| ------------------------------------ | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| **A · `genoffice mcp`** (doporučeno) | stdio server, který si asistent spustí sám; GenOffice nemusí být otevřené. Jeden nástroj na příkaz (`info`, `convert`, `create_docx`, `create_xlsx`, `create_pptx`, `create_pdf`, `docs_read` / `docs_apply` / `docs_check`, `sheet_*`, `slides_*`, `render`, `guide`, `search`, `image`, `media`, `open`) plus fázovaný postup sestavování prezentace `deck_start` → `deck_page` → `deck_build` → `deck_replace`. Operace, specifikace a Markdown se předávají přímo v argumentech, takže funguje i klient bez souborového systému. |
| **B · Lokální HTTP server**          | Běží uvnitř aplikace GenOffice na `http://127.0.0.1:3093/mcp` (Streamable HTTP, se starším SSE). Jeho nástroje ovládají viditelnou záložku editoru Word: `create_session`, `insert_content`, `replace_blocks`, `apply_ops`, `read_document`, `save_session` — a vy sledujete, jak dokument vzniká. Ve výchozím stavu vypnutý; zapíná se ve stejném panelu nastavení.                                                                                                                                                                 |
| **C · `genoffice mcp --http`**       | Sada stdio nástrojů jako Streamable HTTP server pro klienty na jiných počítačích: kontejner, sandbox, sdílený stroj ve vaší síti. Soubory cestují s voláními: `PUT /files/<name>` jeden nahraje a vrátí URL, každý parametr `file` přijímá http(s) URL a nástroj, který zapisuje soubor, jej vrátí jako URL ke stažení a u malých souborů navíc jako bajty v MCP resource. `--host 0.0.0.0` jej otevře do sítě, `--token` jej chrání.                                                                                                |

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

Přes HTTP dostane každá relace soukromou pracovní složku, relativní cesty
a složky prezentací se vyhodnocují uvnitř ní, `open` se nenabízí a bez
nastaveného `GENOFFICE_ALLOWED_ROOTS` nemohou nástroje opustit vlastní
úložiště souborů serveru. `render`, `convert` do PDF a `create_pdf` stále
spouštějí skrytý proces GenOffice, takže hostitel bez displeje potřebuje
nainstalovanou aplikaci a virtuální displej (`xvfb-run`).

`genoffice` je tady CLI dodávané uvnitř aplikace (na macOS
`/Applications/GenOffice.app/Contents/Resources/cli/genoffice`; panel
nastavení vypíše přesnou cestu pro vaši instalaci). Server nese vlastní
instrukce k pracovnímu postupu a zpřístupňuje referenční příručky k operacím
jako zdroje `genoffice://guide/*`, takže skill není potřeba; skill a MCP
server mohou koexistovat a asistent si jeden z nich vybere. Cloudové funkce
(`search`, `image`, `media`) stále jdou přes poskytovatele nastaveného v
GenOffice; všechno ostatní běží lokálně a `GENOFFICE_ALLOWED_ROOTS` omezuje
každý nástroj na složky, které uvedete.

Prezentace o obnovitelné energii z [ukázky](#demo) je to, jak jeden prompt v
Claude Code s připojeným pouze MCP serverem `genoffice` vypadá ze strany
protokolu:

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

Osmatřicet volání, zhruba třináct minut, a asistent se ani jednou nedotkl
shellu: čísla, fotografie, průvodci, kontroly i rendery cestovaly jako
výsledky volání MCP nástrojů. Pouze `search` a `media` opustily počítač, k
poskytovateli nastavenému v GenOffice.

## <a id="download"></a>Stažení

| Platforma                            | Požadavky                                             | Stažení                                                                                        |
| ------------------------------------ | ----------------------------------------------------- | ---------------------------------------------------------------------------------------------- |
| **macOS** — Apple Silicon (arm64)    | macOS 11+                                             | [Nejnovější `.dmg` (arm64)](https://github.com/genspark-ai/genoffice/releases/latest)          |
| **macOS** — Intel (x64)              | macOS 11+                                             | [Nejnovější `.dmg` (x64)](https://github.com/genspark-ai/genoffice/releases/latest)            |
| **Windows** (x64, většina PC)        | Windows 10+, Intel/AMD                                | [Nejnovější instalátor `-x64.exe`](https://github.com/genspark-ai/genoffice/releases/latest)   |
| **Windows** na Arm (ARM64)           | Windows 11 na Arm (Snapdragon X a podobné)            | [Nejnovější instalátor `-arm64.exe`](https://github.com/genspark-ai/genoffice/releases/latest) |
| **Linux** — Debian / Ubuntu          | x86_64, glibc 2.34+ (Ubuntu 22.04 nebo novější)       | [Nejnovější `.deb`](https://github.com/genspark-ai/genoffice/releases/latest)                  |
| **Linux** — Fedora / RHEL / openSUSE | x86_64, glibc 2.34+ (Fedora 35+, RHEL 9+, Leap 15.6+) | [Nejnovější `.rpm`](https://github.com/genspark-ai/genoffice/releases/latest)                  |
| **Linux** — ostatní distribuce       | x86_64, glibc 2.34+, FUSE 2                           | [Nejnovější `.AppImage`](https://github.com/genspark-ai/genoffice/releases/latest)             |

Všechny sestavení pocházejí z `main`; instalátory pro macOS a Windows jsou
podepsané. Starší verze jsou na stránce [Releases](https://github.com/genspark-ai/genoffice/releases).

<details>
<summary><b>Instalace na Linuxu</b></summary>

Balíček deb se instaluje pomocí apt — stáhne závislosti a přidá GenOffice
do nabídky aplikací:

```bash
sudo apt install ./genoffice_<version>_amd64.deb
```

Na Fedoře / v rodině RHEL / na openSUSE nainstalujte místo toho rpm balíček:

```bash
sudo dnf install ./genoffice-<version>.x86_64.rpm     # Fedora / RHEL family
sudo zypper install ./genoffice-<version>.x86_64.rpm  # openSUSE
```

Balíčky deb a rpm přidávají také prázdné šablony pro Dolphin v KDE Plasma:
kliknutí pravým tlačítkem ve složce → **Create New** nabídne _GenOffice
Document_, _GenOffice Spreadsheet_ a _GenOffice Presentation_. Jsou uložené
v `/usr/share/templates` a odstraní se spolu s balíčkem.

AppImage běží na místě: nainstalujte runtime FUSE 2
(`sudo apt install libfuse2`; na Ubuntu 24.04 se balíček jmenuje `libfuse2t64`),
udělejte soubor spustitelným a spusťte jej:

```bash
chmod +x GenOffice-<version>.AppImage
./GenOffice-<version>.AppImage
```

Na Chromebooku běží stejné balíčky uvnitř linuxového prostředí (Crostini) — podrobnosti v [docs/platforms/chromeos.md](../platforms/chromeos.md).

</details>

## Jak to funguje

Sedm aplikací Electron — Docs, Sheets, Slides, PDF, Markdown, HTML
a záložková shell aplikace — sdílí jednu vrstvu enginu z čistých TypeScript
balíčků plus Rust sidecar pro `.xlsx`. Původní soubor je vždy zdrojem pravdy:
úpravy se aplikují jako úzké patche a vše, čeho se editor nedotkl, přežije
zpětné uložení beze změny.

```
open docx ─► archive original by hash (never touched)
          ─► parse word/document.xml into a block tree, each block anchored to its original XML
          ─► Tiptap editor (manual + AI editing, dirty tracking)
save      ─► dirty blocks → OOXML fragments (referencing existing styles only)
          ─► splice into the original document.xml; untouched blocks keep their bytes
          ─► repack the zip; every other entry is copied byte-for-byte
```

Prohlídka balíčků po balíčcích (enginy docx/pptx, `pdf2docx`, `html2docx`,
jádro agenta a poskytovatelé) je v [CONTRIBUTING.md](../../CONTRIBUTING.md#engine-packages).

### <a id="legacy-and-odf-files-open-as-converted-copies"></a>Starší soubory a soubory ODF se otevírají jako převedené kopie

Formáty, které GenOffice neumí zapsat zpět — starší Word `.doc`/`.dot`, Hancom
`.hwp`/`.hwpx`, Excel 97 `.xls`, `.tsv`, starší PowerPoint `.ppt` a rodina
OpenDocument (`.odt`, `.ott`, `.ods`, `.ots`, `.odp`, `.otp`) — jsou importy,
ne nativní soubory.
Otevřením se takový soubor na vašem počítači převede na kopii `.docx`,
`.xlsx` nebo `.pptx` a otevře se tato kopie; originál se už znovu nečte
a nikdy se do něj nezapisuje.

- Docs a Slides se nejprve zeptají, kam kopii uložit (ve výchozím stavu
  stejnojmenný `.docx`/`.pptx` vedle originálu), takže každé pozdější Uložit
  míří tam. Soubor `.ppt` se převádí včetně předloh, geometrie tvarů, výplní,
  obrázků a formátování textu, takže prezentace vypadá tak, jak ji ukazoval
  PowerPoint; poznámky, animace, přechody a hypertextové odkazy se zatím
  nepřenášejí.
- Sheets otevře převedený sešit rovnou a první Uložit nasměruje přes Uložit
  jako do nového `.xlsx`. Výjimkou je `.csv`: zachovává si svou identitu
  a Uložit zapisuje hodnoty zpět do `.csv`, stejně jako Excel.
- Převod je jednosměrný a může zahodit funkce, které zdrojový formát má, ale
  OOXML ne. U `.doc`, `.ppt`, `.hwp` a formátů ODF na to upozorní potvrzovací
  dialog; zaškrtnutím „Convert without asking next time“ jej příště přeskočíte
  a volba „Ask before converting legacy files“ v Nastavení → Obecné jej znovu
  zapne.

## Vývoj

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

Aplikace sheets navíc potřebuje pro svůj xlsx sidecar Rust toolchain
(`cargo` na PATH); `npm run build -w @genoffice/sheets` jej zkompiluje
automaticky. Kontroly, které musí projít každá změna, a postup přijímání
pull requestů najdete v [CONTRIBUTING.md](../../CONTRIBUTING.md).

## Komunita

GenOffice je v aktivním vývoji a vaše zpětná vazba jej utváří.

- **Nahlaste chybu nebo navrhněte funkci** v
  [GitHub Issues](https://github.com/genspark-ai/genoffice/issues).
- **Připojte se ke skupinovému chatu GenOffice** na
  [GenTeam](https://genoffice.ai/join), kde si můžete promluvit s týmem
  i ostatními uživateli.
- **Sledujte [@merrickbuilds](https://x.com/merrickbuilds) na X** — poznámky
  k vydání, ukázky a to, na čem se právě pracuje.
- **Ohvězdičkujte repozitář**, pokud je pro vás GenOffice užitečný — je to
  nejlepší způsob, jak projekt podpořit.

## Často kladené otázky

<details>
<summary><b>Je GenOffice zdarma?</b></summary>

Ano. GenOffice je bezplatný a open-source pod licencí Apache-2.0 — žádná
zkušební verze, žádný placený tarif pro samotné aplikace.

</details>

<details>
<summary><b>Umí GenOffice otevírat soubory Microsoft Word, Excel a PowerPoint?</b></summary>

Ano. GenOffice otevírá a ukládá nativní soubory `.docx`, `.xlsx` a `.pptx`.
Ukládání zachovává bajty: části souboru, kterých jste se nedotkli, se zapíší
zpět beze změny, takže dokumenty dál fungují v Microsoft Office.
Otevírají se i starší soubory `.doc`/`.dot`, `.xls` a `.ppt`, a to jako
převedené kopie `.docx`/`.xlsx`/`.pptx` — viz [Starší soubory a soubory ODF se
otevírají jako převedené kopie](#legacy-and-odf-files-open-as-converted-copies).

</details>

<details>
<summary><b>Funguje GenOffice offline?</b></summary>

Úprava dokumentů je zcela lokální — soubory neopustí váš počítač při
otevírání, úpravách, ukládání ani konverzi. AI funkce (agenti, vyhledávání,
nástroje pro obrázky) potřebují síťové připojení, buď s přihlášením přes
Genspark, nebo s vlastním API klíčem k modelu.

</details>

<details>
<summary><b>Umí GenOffice upravovat soubory PDF?</b></summary>

Ano — skutečná úprava textu a obrázků v PDF, která přepisuje obsahový proud
stránky se zachováním původních fontů, ne pomocí zakrývacích anotací.

</details>

<details>
<summary><b>Umí GenOffice převádět PDF do Wordu, Excelu nebo PowerPointu?</b></summary>

Ano — zcela na zařízení: extrakce na úrovni znaků přes PDFium plus analýza
rozvržení na základě geometrie, žádná cloudová služba, žádné nahrávání.
Skenované stránky jsou také podporovány: na macOS a Windows je čte systémové
OCR, takže se převedou na editovatelný text, ne na obrázek stránky.

</details>

<details>
<summary><b>Můžu použít vlastní AI model nebo API klíč?</b></summary>

Ano. Kromě bezklíčového přihlášení Genspark GenOffice podporuje vlastní klíč
pro Claude, OpenAI, Gemini, DeepSeek, Kimi, GLM, Qwen, Doubao, MiniMax, Grok,
Mistral, OpenRouter, Requesty, Opper, Cheaper Inference, Atlas Cloud a OpenCode Zen/Go, plus jakýkoli OpenAI kompatibilní
endpoint — včetně lokálních serverů s modely. Vyhledávání, generování obrázků
a analýza obrázků/videa mají vlastní klíče pod Nastavení → AI Media & Search.

</details>

<details>
<summary><b>Lze AI panel vypnout?</b></summary>

Ano. V Nastavení → AI je přepínač **Show the AI sidebar**. Když jej vypnete,
každý editor panel skryje a nové dokumenty jej přestanou otevírat samy od
sebe. Explicitní AI akce — tlačítko na pásu nástrojů, položka v nabídce —
panel pro daný dokument stále otevře, a po zavření se vrátí do skrytého
stavu.

</details>

<details>
<summary><b>Umí GenOffice převádět HTML do Wordu?</b></summary>

Ano — Export as Word v aplikaci HTML vytvoří nativní, editovatelný soubor
`.docx` zcela na zařízení. Stránka se vykreslí ve vestavěném Chromiu
a zredukuje na skutečné struktury Wordu: nadpisy, odstavce, seznamy, tabulky,
karty, řádky KPI, pole formulářů a pozadí stránky; pouze vizuály bez
odpovídajícího prvku ve Wordu (grafy, ikony, ozdobné rámečky) se vloží jako
obrázky.

</details>

<details>
<summary><b>Můžu GenOffice ovládat z nástrojů Claude Code, Codex, Cursor nebo ze skriptu?</b></summary>

Ano. GenOffice nainstaluje příkazový řádek `genoffice`, který spouští stejné
enginy bez grafického rozhraní: prohlížejte, převádějte, vytvářejte, čtěte
a upravujte dokumenty z terminálu nebo ze skriptu, s výstupem `--json` pro
programy. Přibalený agentní skill naučí Claude Code, Codex, Cursor, Gemini
CLI, GitHub Copilot, OpenCode a Windsurf, jak ho používat; nainstalujte ho
v **Nastavení → Integrace**. Viz
[Příkazový řádek a agentní skill](#command-line-and-agent-skill).

</details>

<details>
<summary><b>Sbírá GenOffice nějaká data?</b></summary>

Oficiální balíčkované verze standardně odesílají omezenou analytiku
používání a hlášení lze kdykoli vypnout v Nastavení → Obecné. Analytika
nikdy neodesílá obsah dokumentu, názvy souborů, cesty k souborům, identitu
účtu ani e-mailové adresy. Úplný výčet událostí a zveřejnění dat najdete
v dokumentu [GenOffice Privacy](../../PRIVACY.md).

</details>

## Zabezpečení

Postoj k zabezpečení procesů (sandboxing rendereru, validace IPC, filtrování
externích odkazů) a modely hrozeb pro obsah generovaný AI najdete v
[SECURITY.md](../../SECURITY.md).

## Poděkování

GenOffice by nebyl možný bez těchto open-source projektů:

- [Electron](https://www.electronjs.org/) — desktopový runtime pro každou aplikaci.
- [Univer](https://github.com/dream-num/univer) (Apache-2.0) — jádro
  uživatelského rozhraní tabulek, které Sheets rozšiřuje.
- [PDFium](https://pdfium.googlesource.com/pdfium/) (BSD-3-Clause, součástí
  balíčku přes [@embedpdf/pdfium](https://github.com/embedpdf/embed-pdf-viewer)) —
  engine obsahového proudu za skutečnou úpravou textu a obrázků v PDF.
- [pdf.js](https://github.com/mozilla/pdf.js) (Apache-2.0) a
  [pdf-lib](https://github.com/Hopding/pdf-lib) (MIT) — vykreslování PDF
  a sestavování dokumentů.
- [Tiptap](https://tiptap.dev/) / [ProseMirror](https://prosemirror.net/) —
  blokové editory v Docs a Markdown.
- [CodeMirror](https://codemirror.net/) (MIT) — zdrojový editor v HTML.
- [Konva](https://konvajs.org/) — vykreslování plátna pro Slides a grafy v Sheets.
- [HarfBuzz](https://github.com/harfbuzz/harfbuzz) (wasm) — metriky
  text-shapingu pro složitá písma.
- [calamine](https://github.com/tafia/calamine) a
  [IronCalc](https://github.com/ironcalc/IronCalc) — vrstvy pro čtení a výpočty
  v Rust xlsx sidecaru.
- [libeot](https://github.com/umanwizard/libeot) (MPL-2.0) — dekodér
  MicroType Express pro vložená písma PowerPointu, přenesený do
  TypeScriptu.
- [rhwp](https://github.com/edwardkim/rhwp) (MIT) — čte binární dokumenty
  `.hwp` do HWPX pro import z Hancomu; jeho sestavení pro WebAssembly obsahuje
  crates v Rustu a port Volexity hwp-extract uvedené v přehledu licencí
  třetích stran. „한글“, „한컴“, „HWP“ a „HWPX“ jsou registrované ochranné
  známky společnosti Hancom Inc.; GenOffice není se společností Hancom nijak
  spojen.
- [React](https://react.dev/) (MIT) — vrstva uživatelského rozhraní každé
  aplikace.
- [Mermaid](https://mermaid.js.org/) (MIT) a [KaTeX](https://katex.org/)
  (MIT) — diagramy a matematika v Markdownu a Docs.
- [opentype.js](https://opentype.js.org/) (MIT) — parsování písem pro
  metriky a vyhledávání glyfů.
- [JSZip](https://stuk.github.io/jszip/) (MIT) a
  [fast-xml-parser](https://github.com/NaturalIntelligence/fast-xml-parser)
  (MIT) — vrstvy kontejneru OOXML a XML.
- [Fluent UI System Icons](https://github.com/microsoft/fluentui-system-icons)
  (MIT) — sada ikon použitá na pásech nástrojů.
- [electron-updater](https://www.electron.build/) (MIT) — aktualizace v
  rámci aplikace.
- Fonty Liberation, Carlito, Caladea a Noto CJK (OFL/Apache-2.0) — dodávané
  fonty dokumentů.

`npm run notices` znovu vygeneruje souhrn licencí dodávaných třetích stran
(`tools/gen-third-party-notices.mjs`); všechny runtime závislosti jsou
MIT/Apache-2.0/BSD-3-Clause/OFL.

## Licence

GenOffice je licencován pod [Apache License 2.0](../../LICENSE), s jednou
výjimkou: adresář `ee/` je vyhrazen pro budoucí podnikové moduly a je kryt
[GenOffice Enterprise License](../../ee/LICENSE).

Názvy a loga GenOffice a Genspark jsou ochranné známky společnosti Mainfunc,
Inc. Licence Apache-2.0 neuděluje oprávnění je používat (viz oddíl 6); forky
by měly používat vlastní branding.
