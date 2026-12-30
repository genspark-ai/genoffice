<p align="center">
  <a href="https://genoffice.ai/">
    <picture>
      <source srcset="../assets/readme/hero-dark.webp" media="(prefers-color-scheme: dark)">
      <img src="../assets/readme/hero.webp" alt="GenOffice — otwarty pakiet biurowy AI: Docs, Sheets, Slides, PDF, Markdown i HTML z wbudowanym panelem AI" width="100%">
    </picture>
  </a>
</p>

<h1 align="center">GenOffice</h1>

<p align="center"><b>Pierwszy na świecie w pełni funkcjonalny otwarty pakiet biurowy z AI.</b><br>
Pliki Word, Excel, PowerPoint i PDF, edytowane przez Ciebie i Twoją AI, zapisywane z powrotem w prawdziwych formatach.</p>

<p align="center"><b>Nowość:</b> <a href="#voice-control"><b>sterowanie głosem — jak OpenAI Skydive, ale z otwartym kodem źródłowym</b></a>.<br>
Wypowiedz polecenie, a GenOffice edytuje prawdziwy plik — na Macu, Windows i Linux. Domyślnie wyłączone.</p>

<p align="center"><b>Nowość:</b> <a href="#narrated-video"><b>slajdy, które prezentują się same — wideo z narracją i krótki film</b></a>.<br>
Prezentacja zamienia się w wideo, które przeprowadza przez nią widza — gotowym głosem albo Twoim własnym. Każde zdanie można nadal edytować.</p>

<p align="center">
  <a href="../../LICENSE"><img src="https://img.shields.io/github/license/genspark-ai/genoffice" alt="Licencja: Apache-2.0"></a>
  <a href="https://github.com/genspark-ai/genoffice/releases/latest"><img src="https://img.shields.io/github/v/release/genspark-ai/genoffice" alt="Najnowsze wydanie"></a>
  <a href="https://github.com/genspark-ai/genoffice/releases"><img src="https://img.shields.io/github/downloads/genspark-ai/genoffice/total" alt="Liczba pobrań"></a>
  <a href="https://github.com/genspark-ai/genoffice/stargazers"><img src="https://img.shields.io/github/stars/genspark-ai/genoffice?style=flat" alt="Gwiazdki na GitHubie"></a>
  <a href="https://x.com/merrickbuilds"><img src="https://img.shields.io/badge/follow-%40merrickbuilds-000000?logo=x&logoColor=white" alt="Obserwuj @merrickbuilds na X"></a>
</p>

<p align="center"><a href="../../README.md">English</a> · <a href="README.es.md">Español</a> · <a href="README.pt-BR.md">Português</a> · <a href="README.de.md">Deutsch</a> · <a href="README.fr.md">Français</a> · <a href="README.zh-CN.md">简体中文</a> · <a href="README.zh-TW.md">繁體中文</a> · <a href="README.ko.md">한국어</a> · <a href="README.ja.md">日本語</a> · <a href="README.ar.md">العربية</a> · <a href="README.ru.md">Русский</a> · <a href="README.it.md">Italiano</a> · <a href="README.nl.md">Nederlands</a> · <b>Polski</b> · <a href="README.cs.md">Čeština</a> · <a href="README.id.md">Bahasa Indonesia</a> · <a href="README.ms.md">Bahasa Melayu</a> · <a href="README.th.md">ไทย</a> · <a href="README.hi.md">हिन्दी</a> · <a href="README.he.md">עברית</a> · <a href="README.vi.md">Tiếng Việt</a> · <a href="README.tr.md">Türkçe</a> · <a href="README.hu.md">Magyar</a></p>

<p align="center">
  <a href="#download"><b>Pobierz</b></a> ·
  <a href="#voice-control"><b>Sterowanie głosem</b></a> ·
  <a href="#narrated-video"><b>Wideo z narracją</b></a> ·
  <a href="#skills"><b>Skille</b></a> ·
  <a href="#command-line-and-agent-skill"><b>CLI</b></a> ·
  <a href="#mcp-server"><b>MCP</b></a> ·
  <a href="https://genoffice.ai/"><b>Strona internetowa</b></a> ·
  <a href="https://genoffice.ai/join"><b>Społeczność</b></a> ·
  <a href="https://x.com/merrickbuilds"><b>X</b></a> ·
  <a href="../../PRIVACY.md"><b>Prywatność</b></a>
</p>

GenOffice to darmowa, otwarta alternatywa dla Microsoft Office na macOS,
Windows i Linux. Otwiera i zapisuje natywne pliki `.docx`, `.xlsx` i `.pptx`,
edytuje PDF, Markdown i HTML, a przy każdym dokumencie stawia agenta AI — nie
jest to czat dopięty z boku, lecz edytor, który czyta plik, wprowadza zmianę
i pokazuje precyzyjnie, czego dotknął. Pliki ODF (`.odt`, `.ods`, `.odp` oraz
szablony `.ott`/`.ots`/`.otp`) otwierają się jako edytowalne kopie OOXML,
podobnie jak starsze pliki Word `.doc`/`.dot`, Excel 97 `.xls`
i PowerPoint 97–2003 `.ppt` oraz dokumenty Hancom (`.hwp`, `.hwpx`);
import obsługuje tylko otwieranie — zapis zawsze odbywa się w OOXML, nigdy
w formacie źródłowym.

- **Prawdziwe formaty, zachowane bit po bicie.** Przepisywane jest tylko to,
  co edytujesz. Cała pozostała treść pliku pozostaje nienaruszona bit po
  bicie, dzięki czemu dokumenty wciąż działają w Word, Excel i PowerPoint.
- **AI, którą możesz zweryfikować.** Zmiany trafiają jako śledzone zmiany
  i różnice z jednokrotnym przywróceniem. Arkusze kalkulacyjne dostają żywe
  formuły, a nie wklejone liczby. Prezentacje i strony są generowane na
  płótnie i pozostają w pełni edytowalne. Ukryj przed modelem zaznaczenie
  w Docs albo zakres komórek w Sheets, a AI zobaczy tylko nazwany
  placeholder; oryginalne słowa pozostają w pliku i wracają. Ukrywanie
  obejmuje AI tej aplikacji — CLI, narzędzia MCP i eksport headless czytają
  plik bezpośrednio i nadal widzą te słowa.
- **Lokalność jako zasada projektowa.** Pliki są otwierane, edytowane,
  zapisywane i konwertowane na Twoim urządzeniu. Konwersje PDF → Word / Excel
  / PowerPoint, Markdown → Word i HTML → Word działają lokalnie. Jedynie
  zapytania do AI opuszczają maszynę — i trafiają do dostawcy, którego sam
  wybierzesz.
- **Znajduj pliki po tym, co mówią.** Ekran główny przeszukuje nazwy, foldery
  i pełny tekst Twoich plików `.docx`, `.xlsx`, `.pptx`, PDF, Markdown i HTML
  w lokalnym indeksie SQLite, także w językach CJK. Opcjonalnie najlepsze
  trafienia są ponownie szeregowane przez
  **[TypeSafe Jev](https://typesafe.ai/)**, model oceniający klasy System One,
  dzięki czemu plik, który odpowiada na Twoje pytanie, jest na pierwszym
  miejscu.
- **Pytaj swoje pliki — i dostawaj źródła.** Oznacz gwiazdką zestaw
  dokumentów, a **Ask AI** na ekranie głównym odpowie na pytania dotyczące
  ich wszystkich, przy każdym stwierdzeniu wskazując plik, z którego ono
  pochodzi, żebyś mógł go otworzyć i sprawdzić.
- **Twoje klucze albo żadne.** Zaloguj się przez Genspark i pomiń klucze, albo
  użyj własnego klucza dla Claude, OpenAI, Gemini, DeepSeek, Kimi, GLM, Qwen,
  Doubao, MiniMax, Grok, Mistral, OpenRouter, Requesty, Opper, Cheaper
  Inference, Atlas Cloud lub dowolnego endpointu zgodnego z OpenAI, w tym
  lokalnych serwerów.
- **Mów do niego.** Sterowanie głosem, w duchu OpenAI Skydive
  i z otwartym kodem źródłowym: powiedz „make a three-slide deck from this”
  albo „undo that”, a GenOffice edytuje otwarty plik. Domyślnie wyłączone —
  zobacz [Sterowanie głosem](#voice-control).
- **Wyślij wystąpienie, nie tylko slajdy.** Slides pisze skrypt do każdego
  slajdu, podkłada do niego głos i eksportuje wideo z napisami oraz wskaźnikiem
  na tym, o czym właśnie mowa — albo przekomponowuje prezentację w krótki film.
  Zobacz [Slajdy, które prezentują się same](#narrated-video).
- **Skryptowalne i gotowe na agentów.** Aplikacja dostarcza wiersz poleceń
  `genoffice` oraz skill dla agentów Claude Code, Codex, Cursor, Gemini CLI,
  GitHub Copilot, OpenCode i Windsurf, dzięki czemu agent kodujący może
  tworzyć, konwertować, czytać i edytować prawdziwe pliki Office na Twoim
  komputerze bez otwierania okna.

**Pobierz:** [macOS](https://github.com/genspark-ai/genoffice/releases/latest) (Apple Silicon i Intel) ·
[Windows](https://github.com/genspark-ai/genoffice/releases/latest) (x64 i Arm) ·
[Linux](https://github.com/genspark-ai/genoffice/releases/latest) (deb, rpm, AppImage) —
szczegóły i wymagania w sekcji [Pobierz](#download).

## <a id="voice-control"></a>Sterowanie głosem — jak OpenAI Skydive, ale z otwartym kodem źródłowym

**Powiedz, a GenOffice to zrobi — w prawdziwym pliku.** Skydive pokazał, jak
może wyglądać rozmowa z własnym komputerem. GenOffice przenosi ten sam pomysł
do pakietu biurowego, którego kod źródłowy możesz przeczytać: wypowiedz
polecenie, a aplikacja edytuje otwarty dokument, tworzy na jego podstawie nowy
i cofa ostatni krok, gdy powiesz „undo that”.

<img src="../assets/readme/voice-control-motion.webp" alt="Film o sterowaniu głosem w GenOffice odtwarzany jako niema pętla: sterowanie głosem zostaje włączone w Settings, wypowiedziane polecenie wypełnia na czerwono wrześniowe komórki powyżej 100 000, a kolejne to cofa, ze skoroszytu powstaje prezentacja, której tytuł zostaje powiększony i zmieniony na niebieski, na tablicy rysowany jest schemat blokowy, a strona docelowa kawiarni zostaje zbudowana, przemianowana i przekolorowana" width="100%">

Wszystko w filmie to nagranie aplikacji wykonującej polecenie widoczne w
napisie; czas oczekiwania został przyspieszony, a polecenia wysłał do okna
głosowego skrypt.

- **"Give every September figure above one hundred thousand a red
  background."** Na arkuszu pojawia się formatowanie warunkowe. **"Undo
  that."** — i już go nie ma.
- **"Make a three-slide deck from this."** Skoroszyt trafia do Slides i wraca
  jako edytowalny plik `.pptx`. **"Make the title bigger and turn it blue."**
  Tytuł zmienia się na slajdzie, który masz przed sobą.
- **"Open a whiteboard and draw our order approval flow."** Nowa tablica, a na
  niej diagram swimlane.
- **"Make a landing page for a small neighborhood coffee shop."** Powstaje
  strona, a potem **"Change the shop name to Blue Door Coffee."** i **"Make
  the buttons green."** edytują ją dalej.

|                | Sterowanie głosem GenOffice                                             | OpenAI Skydive                  |
| -------------- | ----------------------------------------------------------------------- | ------------------------------- |
| Działa na      | macOS, Windows, Linux                                                   | macOS (Windows w przygotowaniu) |
| Kod źródłowy   | Otwarty, Apache-2.0                                                     | Zamknięty                       |
| Dostęp         | Darmowa aplikacja; zaloguj się przez Genspark albo użyj własnych modeli | ChatGPT Pro i Business Premium  |
| Na czym działa | Dokument otwarty w GenOffice oraz inne aplikacje na macOS i Windows     | Aplikacje na Twoim Macu         |

**Domyślnie wyłączone.** Włącz je w **Settings › Voice**; na pasku kart pojawi się przycisk
mikrofonu. Mów albo wpisz to samo polecenie w oknie głosowym. Po zalogowaniu
się do Genspark Twoja mowa i polecenie trafiają do Genspark, gdzie są
rozpoznawane i wykonywane; w przeciwnym razie podaj własne modele w **Settings
› Voice › Voice control models**. O tym, jak wykonać każde polecenie,
decyduje model, więc to samo zdanie nie zawsze idzie tą samą drogą — powiedz
„undo that”, gdy któryś krok nie jest tym, o co Ci chodziło. Obsługa innych
aplikacji wymaga systemowych uprawnień do ułatwień dostępu i nagrywania ekranu
i jest dostępna na macOS i Windows.

## <a id="narrated-video"></a>Slajdy, które prezentują się same — wideo z narracją i krótki film

**Prezentacja, którą wysyłasz, dociera bez Ciebie. Teraz może zabrać ze sobą
wystąpienie.** Slides pisze to, co prelegent powiedziałby przy każdym slajdzie,
podkłada głos zdanie po zdaniu i eksportuje plik `.mp4`, w którym prezentacja
jest zaprezentowana: napisy pod slajdem i wskaźnik na wykresie, liczbie lub
wierszu, o których mówi dane zdanie. Wyślij go klientowi przed rozmową,
współpracownikowi, którego nie było na spotkaniu, albo opublikuj — nikt nie
musi siadać i niczego nagrywać.

<img src="../assets/readme/slides-narrated-video-motion.webp" alt="Niema pętla, w której GenOffice Slides tworzy wideo z narracją z ośmioslajdowej prezentacji premierowej zmyślonego ekspresu do kawy o nazwie Brio One: w ustawieniach narracji wybierane są gotowy głos, wskaźnik w postaci kursora i spokojna muzyka, jedno zdanie skryptu slajdu zostaje wpisane od nowa i tylko do niego ponownie podkładany jest głos, wideo zostaje wyeksportowane, gotowe wideo pokazuje kursor przesuwający się do tego, o czym mówi dane zdanie, ze zdaniem jako napisem, a krótki film zrobiony z tej samej prezentacji pokazuje jej najważniejsze liczby" width="100%">

Wszystko w pętli to nagranie aplikacji; czas oczekiwania został przyspieszony,
a pętla nie ma dźwięku.

- **Skrypt, a nie czarna skrzynka.** Skrypt każdego slajdu znajduje się obok
  niego, w panelu Script. Wpisz zdanie od nowa, dodaj kolejne, skieruj je na
  inny element albo poproś AI o przepisanie slajdu — głos jest podkładany
  ponownie tylko do zdań, które się zmieniły.
- **Gotowy głos albo Twój własny.** Wybierz jeden z gotowych głosów w kilku
  językach albo głos nagrany przez Ciebie w **Settings › Voice**. Wybierz
  tempo, sposób wskazywania w wideo — kursor, ramka wyróżnienia lub reflektor —
  to, czy widać napisy, oraz muzykę w tle.
- **Dwa rodzaje wideo z jednej prezentacji.** **Wideo z narracją** przechodzi
  przez slajdy tak, jak Ty prowadzisz prezentację — na sytuacje, gdy liczy się
  treść. **Krótki film** przekomponowuje całą prezentację w 20–40 sekund ruchu
  ze ścieżką dźwiękową — na sytuacje, gdy prezentacja musi najpierw zdobyć
  uwagę.
- **To wciąż prezentacja.** Skrypt i narracja są zapisywane w pliku `.pptx`,
  więc plik nadal otwiera się, edytuje i prezentuje jako slajdy.

Obie funkcje są na karcie **Video** w Slides: **Create Narrated Video**, a
potem **Export Video**; albo **Generate short film**. Głosy wymagają
zalogowania się do Genspark, a krótki film pisze model ustawiony w panelu AI. Z
terminala lub z poziomu agenta polecenie `genoffice slides narrate deck.pptx`
podkłada głos do prezentacji w ten sam sposób — zobacz [Wiersz poleceń i skill
dla agentów](#command-line-and-agent-skill).

## Demo

Siedem aplikacji, jeden panel AI, wyszukiwanie plików z ponownym
szeregowaniem przez TypeSafe Jev, Ask AI, które odpowiada na podstawie
plików oznaczonych gwiazdką i podaje źródła, oraz wiersz poleceń dla Twojego
agenta kodującego. Każdy zrzut ekranu pochodzi z prawdziwej aplikacji na
macOS, a AI jest prowadzona promptem widocznym w panelu.

### 1 · Docs — otwieraj i edytuj pliki `.docx` z AI, którą możesz zweryfikować

<table>
<tr>
<td width="50%"><img src="../assets/readme/docs-report.webp" alt="GenOffice Docs renderuje dwukolumnową stronę raportu rocznego z pełnowymiarowym zdjęciem na okładce, zacienioną tabelą KPI, nagłówkiem i stopką, przy powiększeniu 80% ze zwiniętym panelem AI"></td>
<td width="50%"><img src="../assets/readme/docs-ai.webp" alt="GenOffice Docs: przegląd firmy z obrazem w formie banera; AI skróciła sekcję Overview i wstawiła nową sekcję z punktami, a panel proponuje jednokrotne przywrócenie"></td>
</tr>
<tr>
<td><b>Otwiera plik tak, jak układa go Word</b> — dwukolumnowe sekcje, obrazy na całą szerokość, zacienione tabele, nagłówki i stopki, paginacja według metryk linii Worda. Style, komentarze, śledzone zmiany, równania, pismo odręczne i formanty zawartości wracają bez zmian. Karta <b>Mailings</b> zamienia dokument w szablon korespondencji seryjnej: wybierz listę odbiorców w formacie <code>.xlsx</code> lub <code>.csv</code>, wstaw prawdziwe pola <code>MERGEFIELD</code>, przejrzyj podgląd rekord po rekordzie i scal wszystko do jednego dokumentu albo po jednym pliku <code>.docx</code> na rekord.</td>
<td><b>Poproś o zmianę</b> — AI czyta potrzebne fragmenty, przepisuje sekcję Overview i wstawia nową sekcję z punktami. Każdy krok AI to zrzut, który można przywrócić; przy włączonym <b>śledzeniu zmian</b> edycje trafiają jako rewizje w stylu Worda. Poproś zamiast tego o mapę myśli, a odpowiedzią będzie interaktywny diagram całego dokumentu: zwijane gałęzie, zoom i przesuwanie, kliknięcie węzła zadaje pytanie uzupełniające, a cytowania przenoszą z powrotem do bloku, z którego pochodzą.</td>
</tr>
</table>

### 2 · Sheets — `.xlsx` z żywymi formułami i wykresami, a nie wklejonymi liczbami

<table>
<tr>
<td width="50%"><img src="../assets/readme/sheets-ai.webp" alt="GenOffice Sheets: AI dodała arkusz Summary z przychodami według regionu i kategorii przy użyciu formuł SUMIF, plus wykres kolumnowy, i zgłasza 43 zastosowane zmiany z przyciskiem Undo"></td>
<td width="50%"><img src="../assets/readme/sheets-qa.webp" alt="GenOffice Sheets: na pytanie, który region przewodził w przychodach za Q2, AI odpowiada Europa z podziałem na kategorie i podaje jako klikalne odnośniki komórki, z których skorzystała, obok arkusza Orders"></td>
</tr>
<tr>
<td><b>Zbuduj to</b> — z jednego zdania agent dodaje arkusz Summary z prawdziwymi formułami <code>SUMIF</code> według regionu i kategorii, wstawia wykres kolumnowy i stosuje 43 zmiany jako jedną grupę do wycofania.</td>
<td><b>Zapytaj</b> — pytania o skoroszyt wracają z uzasadnieniem i konkretnymi komórkami użytymi jako klikalne cytowania. Pod maską: własny silnik <code>.xlsx</code> w Rust, tabele przestawne, filtry, formatowanie warunkowe, śledzenie formuł oraz obrazy osadzone w komórkach jako natywne rozbudowane wartości Excela (rich values) — Excel po ponownym otwarciu znajduje je nadal w komórce. Notatka komórki może zawierać obraz, wyświetlany pod dymkiem notatki.</td>
</tr>
</table>

### 3 · Slides — od promptu do prezentacji `.pptx`

<img src="../assets/readme/slides-generate.webp" alt="Timelapse GenOffice Slides generującego prezentację inwestorską Aurora Home: AI planuje fabułę w panelu, slajdy pojawiają się na płótnie jeden po drugim, a gotowa prezentacja kończy się finałowym wezwaniem do działania" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/slides-cover.webp" alt="GenOffice Slides: slajd tytułowy wygenerowanej przez AI prezentacji inwestorskiej Aurora Home na płótnie, z oryginalnym jednowierszowym promptem i podsumowaniem AI tego, co zbudowała, w panelu"></td>
<td width="50%"><img src="../assets/readme/slides-ai.webp" alt="GenOffice Slides: zaprojektowany slajd końcowy tej samej 11-slajdowej prezentacji, z paskiem miniatur po lewej i panelem AI podsumowującym fabułę"></td>
</tr>
<tr>
<td><b>Jedna linijka na wejściu</b> — „Stwórz 10-slajdową prezentację inwestorską dla Aurora Home…”. GenOffice planuje fabułę, sprawdza dane liczbowe i tworzy każdy slajd na płótnie jako prawdziwy plik <code>.pptx</code>.</td>
<td><b>Gotowa prezentacja na wyjściu</b> — jedenaście zaprojektowanych slajdów o spójnej typografii, grafice i zamykającym wezwaniu do działania; edytuj dalej za pomocą wzorców, układów, inteligentnych linii pomocniczych i nieinwazyjnego kadrowania, albo poproś panel o zmianę stylu, przepisanie i przełożenie kolejności. Wstaw plik <code>.glb</code>, a otrzymasz prawdziwy model 3D: obracaj go przeciąganiem w edytorze; jest zapisany tak, jak PowerPoint zapisuje obiekty 3D, i w PowerPoint wciąż pozostaje modelem 3D.</td>
</tr>
</table>

**Slide Show → Record** narruje prezentację slajd po slajdzie, z możliwością
pauzy i wznowienia. Narracja oraz mierzone przy tym czasy automatycznego
przejścia między slajdami są zapisywane w pliku `.pptx`, a PowerPoint
odtwarza je tak samo. Jeśli wolisz, żeby narracja do prezentacji powstała za
Ciebie, zobacz [Slajdy, które prezentują się same](#narrated-video).

### 4 · PDF — edytuj tekst PDF w miejscu, konwertuj PDF do Worda lokalnie

<table>
<tr>
<td width="50%"><img src="../assets/readme/pdf-edit.webp" alt="GenOffice PDF: tryb Edit text zaznacza każdy blok tekstu na stronie do edycji w miejscu, a panel AI odpowiada na pytanie o raport z cytowaniem stron"></td>
<td width="50%"><img src="../assets/readme/pdf-convert.webp" alt="GenOffice Docs wyświetla dokument Word przekonwertowany lokalnie z kwartalnego raportu Helios w formacie PDF, otwarty w drugiej karcie obok oryginalnego PDF"></td>
</tr>
<tr>
<td><b>Edytuj wewnątrz strony</b> — tryb Edit text zaznacza każdy blok tekstu do ponownego wpisania w miejscu; strumień treści jest przepisywany przez PDFium z zachowaniem oryginalnych czcionek, a nie zasłaniany anotacją. Zadaj AI pytanie o długi raport i otrzymaj odpowiedzi z cytowaniem stron.</td>
<td><b>Konwertuj lokalnie</b> — <b>PDF Converter → PDF to Word</b> tworzy edytowalny plik <code>.docx</code>, który otwiera się w Docs obok źródła, z zachowanymi nagłówkami, wierszami statystyk i akapitami. Konwersje do Excel i PowerPoint działają analogicznie; zeskanowane strony przechodzą przez systemowe OCR.</td>
</tr>
</table>

### 5 · HTML — konstruktor stron i interfejsów AI, zaczynający od briefu projektowego

Powiedz, do czego służy strona i dla kogo jest przeznaczona. AI najpierw
proponuje **brief projektowy** — hasło, paletę kolorów, typografię i kierunki
stylistyczne — a potem buduje jeden samodzielny plik `.html` zgodny z tymi
wytycznymi.

<img src="../assets/readme/html-restyle-motion.webp" alt="Timelapse GenOffice HTML zmieniającego styl strony docelowej Lumen: jedno żądanie Restyle w panelu zmienia ciemną stronę Midnight Studio w ciepłą wersję Solar Daybreak, podczas gdy każda sekcja i cała treść pozostają na miejscu" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/html-ai.webp" alt="GenOffice HTML: wygenerowana strona docelowa dla solarnej lampki biurkowej w ciemnym kierunku Midnight Studio, wyświetlana w podglądzie na żywo z panelem AI podsumowującym właśnie zbudowaną stronę"></td>
<td width="50%"><img src="../assets/readme/html-restyle.webp" alt="Ta sama strona docelowa Lumen przestylizowana przez AI na ciepły kierunek Solar Daybreak: papierowe tło, szeryfowe nagłówki i pomarańczowy akcent, z zachowaniem wszystkich sekcji i całej treści"></td>
</tr>
<tr>
<td><b>Wygenerowana z jednego promptu</b> — odważny hero, karty funkcji, cennik i formularz listy oczekujących dla Lumen, zbudowane w kierunku Midnight Studio. Kliknij dowolny element, aby zmienić jego styl, kliknij dwukrotnie, aby edytować tekst, albo przełącz się na widok źródła w CodeMirror.</td>
<td><b>Ten sam projekt, nowy kierunek</b> — jedno żądanie <b>Restyle</b> zamienia wytyczne briefu i strona się dostosowuje: ciepły papier, edytorski szeryf, słoneczno-pomarańczowy akcent, bez przepisywania niczego od nowa. Prezentuj na pełnym ekranie albo eksportuj jako PDF lub natywny, edytowalny dokument Word.</td>
</tr>
</table>
<table>
<tr>
<td width="50%"><img src="../assets/readme/html-dashboard.webp" alt="GenOffice HTML: wygenerowany interfejs osobistego panelu dla projektanta freelancera w ciepłym, lnianym stylu, z lewym panelem bocznym, szeryfowym powitaniem i czterema kartami metryk"></td>
<td width="50%"><img src="../assets/readme/html-report.webp" alt="GenOffice HTML: wygenerowany raport danych o rynku pojazdów elektrycznych w stylu gazetowym, z szeryfową winietą tytułową, nagłówkową liczbą 17,3 miliona i wierszem statystyk"></td>
</tr>
<tr>
<td><b>Makiety interfejsów</b> — starter „personal dashboard” zamienia persona w działający układ: lewy panel boczny, powitanie, wykres iskrowy godzin rozliczeniowych, karty faktur i wykorzystania — wszystko jako prawdziwy HTML, który można przekazać programiście.</td>
<td><b>Historie danych</b> — starter „data report” tworzy edytorski raport gazetowy: szeryfową winietę tytułową, jedną liczbę nagłówkową, wiersz statystyk oddzielony linią, wbudowane wykresy SVG i notę metodologiczną.</td>
</tr>
</table>

### 6 · Markdown — edytor blokowy nad zwykłym plikiem `.md`, z funkcją Ask AI

<table>
<tr>
<td width="50%"><img src="../assets/readme/markdown-ai.webp" alt="GenOffice Markdown: zaznaczony akapit pokazuje wyskakujące okno Ask AI z wpisaną instrukcją i chipami z podpowiedziami, takimi jak Polish, Make more concise, Expand i Fix grammar, a także przyciskami Send now i Add to queue"></td>
<td width="50%"><img src="../assets/readme/markdown-render.webp" alt="GenOffice Markdown renderuje dokument z notatkami o wydaniu z tabelą, diagramem przepływu Mermaid i listą zadań, z podpowiedziami startowymi panelu AI po lewej stronie"></td>
</tr>
<tr>
<td><b>Zapytaj AI o zaznaczenie</b> — zaznacz dowolny fragment i pojawi się chip <b>Ask AI</b>: wpisz instrukcję lub wybierz podpowiedź, wyślij ją natychmiast albo umieść w kolejce kilka przypisanych do miejsc edycji i wykonaj je za jednym razem. Ta sama funkcja jest dostępna w każdej aplikacji.</td>
<td><b>Renderowane, zapisywane jako zwykły Markdown</b> — nagłówki, listy, tabele, obrazy, blok kodu i diagramy Mermaid w blokowym edytorze Tiptap, zapisywane z powrotem jako zwykły plik <code>.md</code>, z w pełni lokalnym eksportem <b>Markdown → Word</b>.</td>
</tr>
</table>

**Połączone notatki, tak jak w Obsidian.** `[[wiki links]]` po kliknięciu
przenoszą do wskazanej notatki, wpisanie `[[` podpowiada nazwy notatek,
a `![[…]]` osadza notatkę albo obraz w treści. Panel **Backlinks** wypisuje
wszystkie notatki wskazujące na otwartą, a widok **Graph** mapuje łącza
całego sejfu.

### <a id="7--search--find-the-file-that-answers-the-question-with-typesafe-jev"></a>7 · Wyszukiwanie — znajdź plik, który odpowiada na pytanie, z TypeSafe Jev

Każdy plik w Twoim folderze roboczym jest indeksowany na urządzeniu: nazwy,
foldery i wyodrębniony tekst plików Word, Excel, PowerPoint, PDF, Markdown
i HTML, w pełnotekstowym indeksie SQLite z tokenizacją uwzględniającą języki
CJK. Włącz **Jev search reranking**, a 20 najlepszych lokalnych trafień oceni
[TypeSafe Jev](https://typesafe.ai/blog/introducing-system-one-models-and-jev),
model klasy System One, który zamiast generować tekst, w jednym wywołaniu
zwraca po jednej skalibrowanej ocenie trafności na dokument. Lista jest
porządkowana na nowo według tej oceny; jeśli wywołanie się nie powiedzie albo
przekroczy limit czasu, zostaje kolejność lokalna.

<img src="../assets/readme/search-jev-motion.webp" alt="Nagranie ekranu głównego GenOffice: po wpisaniu laptop refresh policy na początku listy pojawiają się zasady odświeżania pamięci podręcznej przeglądarki, plan odświeżenia marki i harmonogram odświeżania pulpitu nawigacyjnego, a dokument ze standardami sprzętu jest ostatni; strona Ustawień pokazuje włączony przełącznik Jev search reranking w sekcji AI Media & Search z endpointem TypeSafe; to samo wyszukiwanie pokazuje potem dokument ze standardami sprzętu na pierwszym miejscu, ze znaczkiem Jev obok liczby wyników" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/search-jev-before-after.webp" alt="Dwie listy wyników dla zapytania laptop refresh policy obok siebie: bez Jev prowadzą harmonogram odświeżania pulpitu nawigacyjnego, plan odświeżenia marki i zasady odświeżania pamięci podręcznej przeglądarki, a firmowy dokument ze standardami sprzętu jest piąty; z Jev dokument ze standardami sprzętu, który określa trzyletni cykl wymiany laptopów, jest pierwszy"></td>
<td width="50%"><img src="../assets/readme/search-jev-settings.webp" alt="Ustawienia GenOffice, strona AI Media & Search: blok Local file search z przełącznikiem Jev search reranking, wyborem endpointu między OpenRouter a TypeSafe i polem klucza API"></td>
</tr>
<tr>
<td><b>Te same słowa, inne odpowiedzi</b> — „laptop refresh policy” pasuje słowo w słowo do zasad odświeżania pamięci podręcznej przeglądarki, planu odświeżenia marki i harmonogramu odświeżania pulpitu nawigacyjnego, więc ranking pełnotekstowy stawia je na początku. Jev czyta fragmenty i przenosi na szczyt dokument ze standardami sprzętu — ten, który określa trzyletni cykl wymiany. Znaczek <b>Jev</b> obok liczby wyników pokazuje, kiedy kolejność pochodzi od modelu.</td>
<td><b>Domyślnie wyłączone, włączane jednym przełącznikiem</b> — Ustawienia → AI Media & Search → Local file search. Wybierz OpenRouter albo bezpośrednio TypeSafe, wklej klucz i kliknij Test connection. Fragmenty najlepszych trafień opuszczają urządzenie tylko wtedy, gdy przełącznik jest włączony; sam indeks nie opuszcza go nigdy.</td>
</tr>
</table>

### 8 · Ask AI — Twoje pliki oznaczone gwiazdką, odpowiedzi ze źródłami

Oznacz gwiazdką pliki, z którymi pracujesz, a **Ask AI** na ekranie głównym
potraktuje je jak bazę wiedzy. Zadaj pytanie zwykłym językiem; agent
przeszukuje pliki oznaczone gwiazdką, czyta te, których potrzebuje,
i odpowiada, podając cytowanie po każdym stwierdzeniu. Kliknij cytowanie,
a plik otworzy się we właściwej aplikacji. Dołącz pliki do pytania,
przeciągając je, wklejając albo wybierając z menu **+** — obrazy trafiają do
modelu jako wejście wizualne — a każde pytanie jest przechowywane jako osobna
rozmowa: przełączaj się między nimi, zacznij nową, usuń którąś; lista
przetrwa ponowne uruchomienie.

<img src="../assets/readme/home-ask-ai-motion.webp" alt="Nagranie ekranu funkcji Ask AI w GenOffice: na ekranie głównym wpisywane jest pytanie quick summary, what drove our Q3 growth and how did Asia-Pacific perform; agent czyta dwa pliki oznaczone gwiazdką i odpowiada, wskazując premierę Aurora X1 i ekspansję w regionie Azji i Pacyfiku, a po każdym stwierdzeniu pojawia się chip cytowania z nazwą raportu kwartalnego albo skoroszytu sprzedaży regionalnej; kliknięcie chipa skoroszytu otwiera go w Sheets z podświetlonym wierszem Asia-Pacific" width="100%">

Ask AI przeszukuje ten sam lokalny indeks pełnotekstowy co
[Wyszukiwanie](#7--search--find-the-file-that-answers-the-question-with-typesafe-jev)
i czyta pliki stronami, więc model widzi tylko trafienia i fragmenty,
o które poprosił, za pośrednictwem wybranego przez Ciebie dostawcy. Może też
wywołać wbudowane CLI `genoffice`, żeby od razu tworzyć pliki; każdy z nich
pojawia się pod odpowiedzią jako karta artefaktu i otwiera się kliknięciem.

### 9 · CLI — Twój agent kodujący steruje GenOffice, na Twoim komputerze

GenOffice dostarcza wiersz poleceń `genoffice` oraz skill dla agentów.
Zainstaluj skill, a Claude Code, Codex, Cursor, Gemini CLI, GitHub Copilot,
OpenCode lub Windsurf będą mogły tworzyć, konwertować, czytać i edytować
prawdziwe pliki Office przez te same silniki, co aplikacje, bez otwierania
okna.

<img src="../assets/readme/cli-deck-in-app.webp" alt="GenOffice Slides pokazuje ośmioslajdową prezentację o Układzie Słonecznym, którą agent kodujący zbudował przez wiersz poleceń genoffice: slajd tytułowy na płótnie, osiem miniatur po lewej i otwarty panel AI" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/cli-slides-grid.webp" alt="Osiem wyrenderowanych slajdów prezentacji o Układzie Słonecznym obok siebie: okładka, oś czasu eksploracji, cztery kluczowe liczby, wykres słupkowy średnic planet, planety skaliste kontra olbrzymy, 99,8% Słońca jako liczba nagłówkowa, siatka czterech olbrzymów i wnioski"></td>
<td width="50%"><img src="../assets/readme/cli-integrations.webp" alt="Ustawienia GenOffice, strona Integracje: skill genoffice zainstalowany w Claude Code, z przyciskami Zainstaluj przy pozycjach Codex i Cursor"></td>
</tr>
<tr>
<td><b>Jeden prompt do Twojego agenta</b> — „Zbuduj ośmioslajdową prezentację o Układzie Słonecznym”. Agent czyta skill, pisze arkusz stylów, konspekt i jedną specyfikację strony na slajd, generuje dwa zdjęcia za pomocą <code>genoffice image</code> i pozwala, by <code>genoffice slides check</code> odrzuciło wszystko, co wychodzi poza obszar lub nachodzi na siebie, zanim <code>genoffice create</code> złoży plik <code>.pptx</code>, a <code>slides render</code> odda po jednym PNG na slajd do obejrzenia.</td>
<td><b>Zainstaluj raz, w Ustawienia → Integracje</b> — GenOffice wyświetla agentów kodujących, których znajdzie na tym komputerze, i zapisuje skill w każdym, którego wybierzesz. Możesz też pobrać skill jako zip albo uruchomić <code>npx skills add genspark-ai/genoffice</code>. Polecenia i pełny przepływ pracy znajdziesz w sekcji <a href="#command-line-and-agent-skill">Wiersz poleceń i skill dla agentów</a>.</td>
</tr>
</table>

### 10 · MCP — te same narzędzia przez Model Context Protocol

Każde polecenie `genoffice` jest też narzędziem MCP. Claude Code, Claude
Desktop, Cursor i każdy inny klient MCP mogą samodzielnie uruchomić
`genoffice mcp`, bez instalowania jakiegokolwiek skilla i bez otwierania
okna, i otrzymują 29 narzędzi oraz odniesienia do operacji jako zasoby.
Drugi, serwer HTTP wewnątrz aplikacji pozwala agentowi budować dokument
Word w widocznej karcie edytora, podczas gdy Ty patrzysz.

<img src="../assets/readme/mcp-deck-motion.webp" alt="Poklatkowe nagranie Claude Code budującego ośmioslajdową prezentację inwestorską o energii odnawialnej przez serwer MCP genoffice: szuka danych liczbowych i zdjęć, sprawdza każde kandydujące zdjęcie za pomocą media, deck_start zapisuje arkusz stylów i konspekt, deck_page dodaje po jednej sprawdzonej stronie naraz, deck_build składa plik .pptx, a slides_render zwraca obraz każdego slajdu; gotowa prezentacja otwiera się potem w GenOffice Slides" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/mcp-deck-in-app.webp" alt="GenOffice Slides pokazuje ośmioslajdową prezentację Renewable Energy 2026, którą Claude Code zbudował przez serwer MCP genoffice: slajd tytułowy ze zdjęciem farmy wiatrowej na płótnie i osiem miniatur po lewej"></td>
<td width="50%"><img src="../assets/readme/mcp-integrations.webp" alt="Ustawienia GenOffice, strona Integracje, część MCP: jednowierszowe polecenie claude mcp add dla Claude Code, blok JSON dla Cursor, Claude Desktop i innych klientów MCP oraz opcja lokalnego serwera HTTP poniżej"></td>
</tr>
<tr>
<td><b>Jeden prompt, 38 wywołań narzędzi, bez terminala</b> — „Zbuduj ośmioslajdową prezentację inwestorską o energii odnawialnej w 2026 roku, z prawdziwym zdjęciem na okładce i wszędzie tam, gdzie zdjęcie się przyda”. Agent pobiera dane liczbowe i zdjęcia za pomocą <code>search</code>, pyta <code>media</code>, czy każde kandydujące zdjęcie jest prawdziwą fotografią, wywołuje <code>deck_start</code> z arkuszem stylów i konspektem, potem <code>deck_page</code> raz na slajd; każda strona jest sprawdzana względem konspektu i palety, zanim zostanie zachowana, <code>deck_build</code> składa plik <code>.pptx</code>, <code>slides_audit</code> szuka przepełnień, <code>slides_render</code> oddaje po jednym PNG na slajd jako treść obrazu, którą model może obejrzeć, a <code>deck_replace</code> poprawia trzy strony, które mu się nie spodobały.</td>
<td><b>Połącz się raz, z Ustawienia → Integracje</b> — skopiuj linię <code>claude mcp add</code> dla Claude Code albo blok JSON do Cursor, Claude Desktop lub innego klienta MCP. Opcja B włącza lokalny serwer HTTP dla widocznego edytora Word. Obie opisano w <a href="#mcp-server">Serwer MCP</a>.</td>
</tr>
</table>

### 11 · Starsze pliki — otwierają się także `.doc`, `.xls` i `.ppt` z lat 2000

Plik `.doc` programu Word 97–2003, `.xls` programu Excel lub `.ppt` programu PowerPoint otwiera się jako przekonwertowana kopia `.docx`, `.xlsx` lub `.pptx` utworzona na Twoim komputerze; oryginalny plik nigdy nie jest zmieniany. Obrazy, tabele, formuły, formaty liczb, wypełnienia i układ są zachowane. Co każdy format zachowuje, a co pomija, opisuje sekcja [Starsze pliki i pliki ODF otwierają się jako przekonwertowane kopie](#legacy-and-odf-files-open-as-converted-copies).

<img src="../assets/readme/legacy-formats-motion.webp" alt="Film poklatkowy: GenOffice otwiera trzy pliki fikcyjnego raportu rocznego za 2004 rok: sześcioslajdowy plik .ppt przeglądany w Slides, plik .doc ze zdjęciem na okładce i zacienioną tabelą przewijany w Docs oraz tabelę sprzedaży .xls z sumami w Sheets; następnie jeden slajd pokazany obok siebie — oryginalny .ppt w PowerPoincie i przekonwertowana prezentacja w GenOffice" width="100%">

### 12 · Tablica — od jednego zdania do diagramu, który AI dalej edytuje

Opisz system, proces lub zespół, a AI narysuje go na tablicy jako obiekty, które można przesuwać i formatować: schematy blokowe, tory, schematy organizacyjne, mapy myśli, architektury warstwowe i diagramy sekwencji. Poproś ponownie, a zmieni kolory, przesunie, połączy lub opisze to, co już jest. Rysunki Visio `.vsdx` otwierają się jako edytowalne obiekty, pliki Mermaid, draw.io i Excalidraw można importować, a tablicę eksportuje się do PNG, SVG, PDF lub Visio — albo wstawia prosto na stronę Docs lub slajd Slides.

<img src="../assets/readme/whiteboard-ai-motion.webp" alt="Poklatkowe nagranie tablicy GenOffice: jedno zdanie w panelu AI zamienia się w czterowarstwowy diagram architektury sklepu internetowego; druga prośba koloruje ścieżkę płatności na pomarańczowo i dodaje karteczkę; następnie panel eksportu wstawia tablicę do nowej prezentacji Slides" width="100%">

<table>
<tr>
<td width="50%"><img src="../assets/readme/whiteboard-ai-edit.webp" alt="Tablica GenOffice: diagram architektury ze ścieżką płatności na pomarańczowo i karteczką, obok panel AI z zastosowanymi zmianami"></td>
<td width="50%"><img src="../assets/readme/whiteboard-into-slides.webp" alt="GenOffice Slides: nowa prezentacja z obrazem diagramu z tablicy na pierwszym slajdzie"></td>
</tr>
<tr>
<td><b>Edycja na prośbę</b> — „Zmień na pomarańczowo wszystko na ścieżce płatności i dodaj karteczkę obok diagramu”. Odpowiedź wymienia, co się zmieni (<i>Edit 4 · Add 1</i>), i nic się nie rusza, dopóki tego nie zastosujesz.</td>
<td><b>Z tablicy do prezentacji</b> — Export board → Insert into Slides umieszcza obraz tablicy na slajdzie. Ten sam panel eksportuje PNG, SVG, PDF i Visio <code>.vsdx</code>.</td>
</tr>
</table>

## Dlaczego GenOffice

- **Otwarty kod źródłowy**, Apache-2.0, tworzony w pełni otwarcie na GitHubie.
- **Twój do uruchomienia.** Natywne aplikacje na macOS, Windows i Linux; pliki
  zostają na Twoim dysku, a każda edycja, zapis i konwersja odbywają się na
  Twoim urządzeniu.
- **Prawdziwe pliki Office.** Natywne `.docx`, `.xlsx` i `.pptx`, z
  zachowaniem bit po bicie: nietknięte części pliku są kopiowane w
  niezmienionej formie.
- **AI, która edytuje sam dokument.** Śledzone zmiany w Docs, żywe formuły i
  wykresy w Sheets, prezentacje rysowane bezpośrednio na płótnie, każda tura
  AI to zapis, do którego można wrócić.
- **Twój model, Twój klucz.** Zaloguj się przez Genspark albo użyj własnego
  klucza do Claude, OpenAI, Gemini, DeepSeek i innych, z lokalnymi serwerami i
  każdym endpointem zgodnym z OpenAI włącznie.
- **PDF zrobiony właściwie.** Edytuj tekst wewnątrz strony i konwertuj PDF do
  Word, Excel lub PowerPoint lokalnie, z systemowym OCR dla skanów.
- **Także Markdown i HTML**, z tym samym panelem AI i lokalnym eksportem do
  Word.
- **Wyszukiwanie, które znajduje odpowiedź, a nie słowo kluczowe.**
  Wyszukiwanie pełnotekstowe we wszystkich dokumentach w Twoich folderach,
  indeksowane na urządzeniu, z opcjonalnym ponownym szeregowaniem przez
  TypeSafe Jev, model oceniający klasy System One.
- **Ask AI dla wszystkich Twoich plików.** Oznacz gwiazdką pliki, które są
  ważne, i zadawaj pytania zwykłym językiem; każda odpowiedź wskazuje plik,
  z którego pochodzi — wystarczy jedno kliknięcie, by go otworzyć.
- **Skille.** Gotowe skille albo własny `SKILL.md`, dołączane z menu **+** dowolnego panelu AI.
- **Skryptowalne.** Wiersz poleceń `genoffice`, skill dla agentów i serwer
  MCP oddają każdy silnik do dyspozycji Claude Code, Claude Desktop, Codex,
  Cursor i innych agentów — nadal lokalnie na urządzeniu.
- **Bezpłatne**, dla pojedynczych osób i zespołów.

## Silniki AI

**Zaloguj się przez Genspark** i nie musisz niczego konfigurować: wywołania
modeli trafiają przez proxy Genspark (rodziny Claude, GPT i Gemini), a
agenci dostają wyszukiwanie w internecie i obrazów, generowanie obrazów oraz
analizę obrazu, audio i wideo.

**Albo użyj własnego klucza.** Ustawienia → AI zawierają Claude, OpenAI,
Gemini, DeepSeek, Kimi, GLM, Qwen, Doubao, MiniMax, Grok, Mistral,
OpenRouter, Requesty,
Opper,
Cheaper Inference,
Atlas Cloud,
SiliconFlow,
PPIO,
Command Code oraz OpenCode Zen/Go, a także dowolny slot dla endpointu zgodnego
z OpenAI (adres bazowy + klucz), w tym lokalnych serwerów modeli.
Wyszukiwanie i media mają własnych dostawców przypisanych do konkretnej
funkcji w sekcji **AI Media & Search**: Serper, Serply, SearchApi, Tavily, Parallel,
Keenable, Exa lub Firecrawl do wyszukiwania w internecie oraz OpenAI,
Gemini, Doubao/Seedream, GLM, Grok, Qwen, MiniMax, Stability, FLUX lub dowolny endpoint
obrazów zgodny z OpenAI do generowania obrazów oraz analizy obrazu i wideo,
a także DeepSeek V4.1 Flash do analizy obrazu.

**TypeSafe Jev** ponownie szereguje wyniki wyszukiwania plików na ekranie
głównym. W sekcji **AI Media & Search → Local file search** włącz Jev search
reranking i wybierz endpoint:
[OpenRouter](https://openrouter.ai/typesafe) (model `typesafe/jev-1.13`) albo
własne API TypeSafe. Klucz jest przechowywany wyłącznie na tym urządzeniu.
Funkcja jest domyślnie wyłączona; gdy jest włączona, do oceny wysyłane są
fragmenty 20 najlepszych lokalnych trafień i nic poza tym nie opuszcza
maszyny.

**Parallel** działa bez konta: jego bezpłatne Search MCP (z limitem zapytań)
jest domyślnym wyszukiwaniem w internecie zawsze wtedy, gdy nie skonfigurowano
logowania Genspark ani klucza wyszukiwania, i działa przed scrapowaniem
DuckDuckGo. Wybierz Parallel w sekcji Web search i wpisz klucz
[Parallel](https://platform.parallel.ai/), aby zamiast tego korzystać z Search
API. Keenable również nie wymaga klucza; klucz jedynie podnosi limity zapytań.

Cały pakiet obsługuje motywy jasny, ciemny i systemowy. Motywy zmieniają
tylko to, co widać na ekranie: eksporty, wydruki i zapisane pliki zawsze
zachowują oryginalne kolory dokumentu.

## <a id="skills"></a>Skille

Skill to plik `SKILL.md`, który mówi AI, jak dobrze wykonać jedno zadanie: raport tygodniowy, NDA, plan lekcji.
GenOffice dostarcza ich zestaw i przyjmuje własne, w tym samym formacie, którego używają agenty programistyczne.

- **Ustawienia → Skille.** **Zainstaluj** polecany skill albo **Importuj** folder, zip lub pojedynczy `SKILL.md`. Import niczego nie uruchamia. Zakładka **Wszystko** pokazuje cały zalecany katalog w jednym miejscu, z opisami w języku aplikacji.
- **W czacie.** Otwórz menu **+** obok pola wpisywania w dowolnym panelu AI, wybierz **Skille**, zaznacz jeden i wyślij. Skill trafia tylko z tą wiadomością.

---

## <a id="command-line-and-agent-skill"></a>Wiersz poleceń i skill dla agentów

Wszystko, co aplikacje potrafią zrobić z plikiem, wiersz poleceń `genoffice`
potrafi zrobić z terminala: sprawdzać, konwertować, tworzyć, czytać i
edytować pliki Word, Excel, PowerPoint, PDF, Markdown i HTML na tych samych
silnikach, bez interfejsu graficznego. Instaluje się razem z GenOffice, nie
potrzebuje własnego środowiska uruchomieniowego i nigdy nie wysyła dokumentu
poza komputer. W połączeniu z dołączonym **skillem dla agentów** zamienia
agenta kodującego w pracownika biurowego, który tworzy prawdziwe pliki Office
zamiast markdownowych przybliżeń.

**Działa z:** Claude Code, Codex, Cursor, Gemini CLI, GitHub Copilot,
OpenCode i Windsurf od razu po instalacji, z każdym innym agentem, który
czyta skille, a także, przez [serwer MCP](#mcp-server), z Claude Desktop i
każdym klientem MCP.

### Instalacja skilla

| Jak                                       | Co się dzieje                                                                                                                                                                                          |
| ----------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| **Ustawienia → Integracje** w aplikacji   | Wyświetla agentów znalezionych na tym komputerze; jedno kliknięcie zapisuje skill w każdym, którego wybierzesz. Gdy nowe wydanie GenOffice przynosi nowszy skill, pojawia się przycisk **Aktualizuj**. |
| **Pobierz jako zip** na tej samej stronie | Układ, który claude.ai, aplikacje desktopowe Claude i inni asystenci przyjmują jako przesłany skill.                                                                                                   |
| `npx skills add genspark-ai/genoffice`    | Instaluje z tego repozytorium w dowolnym agencie obsługującym skille.                                                                                                                                  |

Następnie zacznij nowy czat i poproś o dokument. Skill uczy agenta, kiedy
sięgać po `genoffice`, jak przeczytać plik przed jego edycją i jak sprawdzać
własną pracę.

### Szybki start z terminala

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

Każde polecenie wypisuje jednowierszowe podsumowanie albo — z `--json` —
pojedynczy obiekt JSON. Edycje są atomowe: odrzucona operacja pozostawia plik
nietknięty i wraca z pomocnym komunikatem błędu. `genoffice help` wypisuje
aktualny zestaw poleceń; pełna dokumentacja znajduje się w
[packages/cli/README.md](../../packages/cli/README.md).

### Co agent faktycznie uruchamia

Prezentacja o Układzie Słonecznym z [dema](#demo) wymagała jednego promptu w
Claude Code. W tle agent podążał za etapowym przepływem pracy ze skilla, a
CLI sprawdzało każdy etap, zanim zaczął się następny:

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

Wewnątrz `genoffice` nie dochodzi do żadnego wywołania modelu: agent myśli,
CLI buduje i sprawdza, a wynik otwiera się w GenOffice lub PowerPoint jako
zwyczajny plik `.pptx`.

### <a id="mcp-server"></a>Serwer MCP

Te same polecenia są dostępne jako narzędzia
[Model Context Protocol](https://modelcontextprotocol.io), dla asystentów,
które nie mogą uruchomić terminala albo którym wolisz go nie dawać. Są dwa
sposoby połączenia, oba pokazane z gotowymi do skopiowania fragmentami w
**Ustawienia → Integracje → MCP**:

| Sposób                             | Co to jest                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                          |
| ---------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| **A · `genoffice mcp`** (zalecane) | Serwer stdio, który asystent uruchamia sam; GenOffice nie musi być otwarte. Jedno narzędzie na polecenie (`info`, `convert`, `create_docx`, `create_xlsx`, `create_pptx`, `create_pdf`, `docs_read` / `docs_apply` / `docs_check`, `sheet_*`, `slides_*`, `render`, `guide`, `search`, `image`, `media`, `open`) oraz etapowy przepływ prezentacji `deck_start` → `deck_page` → `deck_build` → `deck_replace`. Operacje, specyfikacje i Markdown są przekazywane inline, więc działa też klient bez systemu plików. |
| **B · Lokalny serwer HTTP**        | Działa wewnątrz aplikacji GenOffice pod adresem `http://127.0.0.1:3093/mcp` (Streamable HTTP, z przestarzałym SSE). Jego narzędzia sterują widoczną kartą edytora Word: `create_session`, `insert_content`, `replace_blocks`, `apply_ops`, `read_document`, `save_session`, a Ty obserwujesz, jak dokument nabiera kształtu. Domyślnie wyłączony; włącz go w tym samym panelu ustawień.                                                                                                                             |
| **C · `genoffice mcp --http`**     | Zestaw narzędzi stdio jako serwer Streamable HTTP dla klientów na innych maszynach: w kontenerze, w sandboksie, na współdzielonym komputerze w Twojej sieci. Pliki podróżują razem z wywołaniami: `PUT /files/<name>` przesyła plik i zwraca URL, każdy parametr `file` przyjmuje URL http(s), a narzędzie, które zapisuje plik, oddaje go jako URL do pobrania oraz — gdy plik jest mały — jako bajty w zasobie MCP. `--host 0.0.0.0` otwiera serwer na sieć, `--token` go chroni.                                 |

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

Przez HTTP każda sesja dostaje prywatny folder roboczy, ścieżki względne
i foldery prezentacji są rozwiązywane wewnątrz niego, `open` nie jest
oferowane, a gdy `GENOFFICE_ALLOWED_ROOTS` nie jest ustawione, narzędzia nie
mogą wyjść poza własny magazyn plików serwera. `render`, `convert` do PDF
i `create_pdf` nadal uruchamiają ukryty proces GenOffice, więc host bez
ekranu potrzebuje zainstalowanej aplikacji i wirtualnego wyświetlacza
(`xvfb-run`).

`genoffice` oznacza tu CLI dostarczane wewnątrz aplikacji (na macOS
`/Applications/GenOffice.app/Contents/Resources/cli/genoffice`; panel
ustawień wyświetla dokładną ścieżkę dla Twojej instalacji). Serwer niesie
własne instrukcje przepływu pracy i udostępnia odniesienia do operacji
jako zasoby `genoffice://guide/*`, więc żaden skill nie jest potrzebny;
skill i serwer MCP mogą współistnieć, a asystent wybiera jeden z nich.
Funkcje w chmurze (`search`, `image`, `media`) nadal przechodzą przez
dostawcę skonfigurowanego w GenOffice; wszystko inne działa lokalnie, a
`GENOFFICE_ALLOWED_ROOTS` ogranicza każde narzędzie do folderów, które
wskażesz.

Prezentacja o energii odnawialnej z [dema](#demo) pokazuje, jak od strony
protokołu wygląda jeden prompt w Claude Code z podłączonym tylko serwerem
MCP `genoffice`:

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

Trzydzieści osiem wywołań, około trzynastu minut, i asystent ani razu nie
dotknął terminala: dane liczbowe, zdjęcia, przewodniki, sprawdzenia i
renderowania podróżowały jako wyniki narzędzi MCP. Tylko `search` i
`media` opuściły maszynę, trafiając do dostawcy skonfigurowanego w
GenOffice.

## <a id="download"></a>Pobierz

| Platforma                               | Wymagania                                             | Pobierz                                                                                       |
| --------------------------------------- | ----------------------------------------------------- | --------------------------------------------------------------------------------------------- |
| **macOS** — Apple Silicon (arm64)       | macOS 11+                                             | [Najnowszy plik `.dmg` (arm64)](https://github.com/genspark-ai/genoffice/releases/latest)     |
| **macOS** — Intel (x64)                 | macOS 11+                                             | [Najnowszy plik `.dmg` (x64)](https://github.com/genspark-ai/genoffice/releases/latest)       |
| **Windows** (x64, większość komputerów) | Windows 10+, Intel/AMD                                | [Najnowszy instalator `-x64.exe`](https://github.com/genspark-ai/genoffice/releases/latest)   |
| **Windows** na Arm (ARM64)              | Windows 11 na Arm (Snapdragon X i podobne)            | [Najnowszy instalator `-arm64.exe`](https://github.com/genspark-ai/genoffice/releases/latest) |
| **Linux** — Debian / Ubuntu             | x86_64, glibc 2.34+ (Ubuntu 22.04 lub nowszy)         | [Najnowszy plik `.deb`](https://github.com/genspark-ai/genoffice/releases/latest)             |
| **Linux** — Fedora / RHEL / openSUSE    | x86_64, glibc 2.34+ (Fedora 35+, RHEL 9+, Leap 15.6+) | [Najnowszy plik `.rpm`](https://github.com/genspark-ai/genoffice/releases/latest)             |
| **Linux** — inne dystrybucje            | x86_64, glibc 2.34+, FUSE 2                           | [Najnowszy plik `.AppImage`](https://github.com/genspark-ai/genoffice/releases/latest)        |

Wszystkie kompilacje pochodzą z `main`; instalatory na macOS i Windows są
podpisane. Starsze wersje znajdują się na stronie
[Releases](https://github.com/genspark-ai/genoffice/releases).

<details>
<summary><b>Instalacja na Linuksie</b></summary>

Plik deb instaluje się przez apt — ściąga zależności i dodaje GenOffice do
menu aplikacji:

```bash
sudo apt install ./genoffice_<version>_amd64.deb
```

Na Fedorze / rodzinie RHEL / openSUSE zainstaluj pakiet rpm:

```bash
sudo dnf install ./genoffice-<version>.x86_64.rpm     # Fedora / RHEL family
sudo zypper install ./genoffice-<version>.x86_64.rpm  # openSUSE
```

Pakiety deb i rpm dodają też puste szablony dla menedżera plików Dolphin
w KDE Plasma: kliknięcie prawym przyciskiem w folderze → **Create New**
pokazuje pozycje _GenOffice Document_, _GenOffice Spreadsheet_
i _GenOffice Presentation_. Znajdują się w `/usr/share/templates` i są
usuwane razem z pakietem.

AppImage działa bez instalacji: zainstaluj środowisko FUSE 2
(`sudo apt install libfuse2`; na Ubuntu 24.04 pakiet nazywa się
`libfuse2t64`), nadaj plikowi prawo wykonywania, a potem go uruchom:

```bash
chmod +x GenOffice-<version>.AppImage
./GenOffice-<version>.AppImage
```

Na Chromebooku te same pakiety działają w środowisku Linux (Crostini) — szczegóły w [docs/platforms/chromeos.md](../platforms/chromeos.md).

</details>

## Jak to działa

Siedem aplikacji Electron — Docs, Sheets, Slides, PDF, Markdown, HTML i
powłoka z kartami — współdzieli jedną warstwę silnika złożoną z czystych
pakietów TypeScript oraz sidecara w Rust dla `.xlsx`. Oryginalny plik jest
zawsze jedynym źródłem prawdy: zmiany są nakładane jako wąskie łatki, a
wszystko, czego edytor nie dotknął, wraca bez zmian.

```
open docx ─► archive original by hash (never touched)
          ─► parse word/document.xml into a block tree, each block anchored to its original XML
          ─► Tiptap editor (manual + AI editing, dirty tracking)
save      ─► dirty blocks → OOXML fragments (referencing existing styles only)
          ─► splice into the original document.xml; untouched blocks keep their bytes
          ─► repack the zip; every other entry is copied byte-for-byte
```

Przegląd poszczególnych pakietów (silniki docx/pptx, `pdf2docx`, `html2docx`,
jądro agenta i dostawcy) znajduje się w
[CONTRIBUTING.md](../../CONTRIBUTING.md#engine-packages).

### <a id="legacy-and-odf-files-open-as-converted-copies"></a>Starsze pliki i pliki ODF otwierają się jako przekonwertowane kopie

Formaty, których GenOffice nie potrafi zapisać z powrotem — starsze pliki
Word `.doc`/`.dot`, Hancom `.hwp`/`.hwpx`, Excel 97 `.xls`, `.tsv`, starsze
pliki PowerPoint `.ppt` oraz rodzina OpenDocument (`.odt`, `.ott`, `.ods`,
`.ots`, `.odp`, `.otp`) — to importy, a nie pliki natywne.
Otwarcie takiego pliku konwertuje go na Twoim komputerze do kopii `.docx`,
`.xlsx` lub `.pptx` i otwiera tę kopię; oryginał nie jest już więcej czytany
i nigdy nie jest zapisywany.

- Docs i Slides najpierw pytają, gdzie umieścić kopię (domyślnie plik
  `.docx`/`.pptx` obok oryginału), więc każdy późniejszy zapis trafia właśnie
  tam. Plik `.ppt` jest konwertowany razem ze wzorcami, geometrią kształtów,
  wypełnieniami, obrazami i formatowaniem tekstu, więc prezentacja wygląda
  tak, jak pokazywał ją PowerPoint; notatki, animacje, przejścia
  i hiperłącza nie są jeszcze przenoszone.
- Sheets od razu otwiera przekonwertowany skoroszyt, a pierwszy zapis kieruje
  przez Save As do nowego pliku `.xlsx`. Wyjątkiem jest `.csv`: zachowuje
  swoją tożsamość, a zapis wpisuje wartości z powrotem do pliku `.csv`, tak
  jak robi to Excel.
- Konwersja jest jednokierunkowa i może pominąć funkcje, które format
  źródłowy ma, a OOXML nie. Dla `.doc`, `.ppt`, `.hwp` i formatów ODF
  pojawia się okno potwierdzenia, które o tym informuje; zaznacz „Convert
  without asking next time”, aby je pomijać, a opcja „Ask before converting
  legacy files” w Ustawienia → Ogólne włącza je z powrotem.

## Rozwój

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

Aplikacja sheets dodatkowo wymaga zestawu narzędzi Rust dla swojego
sidecara xlsx (`cargo` w PATH); `npm run build -w @genoffice/sheets`
kompiluje go automatycznie. Zobacz [CONTRIBUTING.md](../../CONTRIBUTING.md),
aby poznać kontrole, które musi przejść każda zmiana, oraz sposób
scalania pull requestów.

## Społeczność

GenOffice jest w aktywnym rozwoju, a Twoja opinia go kształtuje.

- **Zgłoś błąd lub poproś o funkcję** w
  [GitHub Issues](https://github.com/genspark-ai/genoffice/issues).
- **Przyłącz się do czatu grupowego GenOffice** na
  [GenTeam](https://genoffice.ai/join), aby rozmawiać z zespołem i innymi
  użytkownikami.
- **Obserwuj [@merrickbuilds](https://x.com/merrickbuilds) na X**, aby
  śledzić informacje o wydaniach, dema i to, co powstaje w następnej
  kolejności.
- **Oznacz repozytorium gwiazdką**, jeśli GenOffice jest dla Ciebie
  przydatne — to najlepszy sposób wsparcia projektu.

## FAQ

<details>
<summary><b>Czy GenOffice jest darmowe?</b></summary>

Tak. GenOffice jest darmowe i otwarte na licencji Apache-2.0 — bez okresu
próbnego, bez płatnego poziomu dla samych aplikacji.

</details>

<details>
<summary><b>Czy GenOffice może otwierać pliki Microsoft Word, Excel i PowerPoint?</b></summary>

Tak. GenOffice otwiera i zapisuje natywne pliki `.docx`, `.xlsx` i `.pptx`.
Zapis zachowuje treść bit po bicie: części pliku, których nie dotknięto, są
zapisywane z powrotem bez zmian, dzięki czemu dokumenty wciąż działają w
Microsoft Office.
Starsze pliki `.doc`/`.dot`, `.xls` i `.ppt` też się otwierają — jako
przekonwertowane kopie `.docx`/`.xlsx`/`.pptx`; zobacz [Starsze pliki i pliki
ODF otwierają się jako przekonwertowane
kopie](#legacy-and-odf-files-open-as-converted-copies).

</details>

<details>
<summary><b>Czy GenOffice działa offline?</b></summary>

Edycja dokumentów jest w pełni lokalna — pliki nigdy nie opuszczają Twojego
urządzenia, aby zostać otwarte, edytowane, zapisane lub przekonwertowane.
Funkcje AI (agenci, wyszukiwanie, narzędzia obrazu) wymagają połączenia
sieciowego, wraz z logowaniem przez Genspark albo własnym kluczem API
modelu.

</details>

<details>
<summary><b>Czy GenOffice może edytować pliki PDF?</b></summary>

Tak — to prawdziwa edycja tekstu i obrazów w PDF, która przepisuje strumień
treści strony z zachowaniem oryginalnych czcionek, a nie zasłania go
anotacjami.

</details>

<details>
<summary><b>Czy GenOffice może konwertować PDF do Word, Excel lub PowerPoint?</b></summary>

Tak — całkowicie lokalnie: ekstrakcja znaków na poziomie PDFium wraz z
analizą układu opartą na geometrii, bez usługi w chmurze, bez wysyłania
plików. Zeskanowane strony są również obsługiwane: na macOS i Windows
odczytuje je systemowe OCR, dzięki czemu są konwertowane do edytowalnego
tekstu, a nie obrazu strony.

</details>

<details>
<summary><b>Czy mogę użyć własnego modelu AI lub klucza API?</b></summary>

Tak. Oprócz bezkluczowego logowania przez Genspark, GenOffice wspiera
użycie własnego klucza dla Claude, OpenAI, Gemini, DeepSeek, Kimi, GLM,
Qwen, Doubao, MiniMax, Grok, Mistral, OpenRouter, Requesty, Opper, Cheaper
Inference, Atlas Cloud i OpenCode Zen/Go, a także
dowolnego endpointu zgodnego z OpenAI — w tym lokalnych serwerów modeli.
Wyszukiwanie, generowanie obrazów oraz analiza obrazu i wideo mają własne
klucze w Ustawienia → AI Media & Search.

</details>

<details>
<summary><b>Czy mogę wyłączyć panel AI?</b></summary>

Tak. Ustawienia → AI zawierają przełącznik **Show the AI sidebar**. Po jego
wyłączeniu każdy edytor ukrywa panel boczny, a nowe dokumenty przestają
otwierać go same z siebie. Jawne działanie AI — przycisk wstążki albo pozycja
w menu — nadal otwiera panel dla tego dokumentu, a po jego zamknięciu panel
wraca do stanu ukrycia.

</details>

<details>
<summary><b>Czy GenOffice może konwertować HTML do Worda?</b></summary>

Tak — opcja Export as Word w aplikacji HTML tworzy natywny, edytowalny plik
`.docx` całkowicie lokalnie. Strona jest renderowana we wbudowanym Chromium
i redukowana do prawdziwych struktur Worda: nagłówków, akapitów, list,
tabel, kart, wierszy KPI, pól formularzy i tła stron; jedynie elementy
wizualne bez odpowiednika w Wordzie (wykresy, ikony, ozdobne pola) są
osadzane jako obrazy.

</details>

<details>
<summary><b>Czy mogę sterować GenOffice z narzędzi Claude Code, Codex, Cursor albo ze skryptu?</b></summary>

Tak. GenOffice instaluje wiersz poleceń `genoffice`, który uruchamia te same
silniki bez interfejsu graficznego: sprawdzaj, konwertuj, twórz, czytaj i
edytuj dokumenty z terminala lub skryptu, z wyjściem `--json` dla programów.
Dołączony skill dla agentów uczy Claude Code, Codex, Cursor, Gemini CLI,
GitHub Copilot, OpenCode i Windsurf, jak z niego korzystać; zainstaluj go w
**Ustawienia → Integracje**. Zobacz
[Wiersz poleceń i skill dla agentów](#command-line-and-agent-skill).

</details>

<details>
<summary><b>Czy GenOffice zbiera jakieś dane?</b></summary>

Oficjalne pakowane wersje domyślnie wysyłają ograniczoną telemetrię
użytkowania, a raportowanie można wyłączyć w każdej chwili w Ustawienia →
Ogólne. Telemetria nigdy nie wysyła treści dokumentów, nazw plików, ścieżek
plików, tożsamości konta ani adresów e-mail. Zobacz
[GenOffice Privacy](../../PRIVACY.md), aby poznać pełny wykaz zdarzeń i
ujawnianych danych.

</details>

## Bezpieczeństwo

Zobacz [SECURITY.md](../../SECURITY.md), aby poznać podejście do
bezpieczeństwa procesu (sandboxing renderera, walidacja IPC, ograniczanie
linków zewnętrznych) oraz modele zagrożeń dla treści generowanych przez AI.

## Podziękowania

GenOffice nie byłoby możliwe bez tych projektów open source:

- [Electron](https://www.electronjs.org/) — środowisko desktopowe dla każdej
  aplikacji.
- [Univer](https://github.com/dream-num/univer) (Apache-2.0) — jądro
  interfejsu arkusza kalkulacyjnego, które rozwija Sheets.
- [PDFium](https://pdfium.googlesource.com/pdfium/) (BSD-3-Clause,
  dołączane przez
  [@embedpdf/pdfium](https://github.com/embedpdf/embed-pdf-viewer)) —
  silnik strumienia treści stojący za prawdziwą edycją tekstu i obrazów w
  PDF.
- [pdf.js](https://github.com/mozilla/pdf.js) (Apache-2.0) i
  [pdf-lib](https://github.com/Hopding/pdf-lib) (MIT) — renderowanie PDF i
  składanie dokumentów.
- [Tiptap](https://tiptap.dev/) / [ProseMirror](https://prosemirror.net/) —
  edytory blokowe w Docs i Markdown.
- [CodeMirror](https://codemirror.net/) (MIT) — edytor źródła w HTML.
- [Konva](https://konvajs.org/) — renderowanie canvas dla Slides i wykresów
  Sheets.
- [HarfBuzz](https://github.com/harfbuzz/harfbuzz) (wasm) — metryki
  składu tekstu dla złożonych systemów pisma.
- [calamine](https://github.com/tafia/calamine) i
  [IronCalc](https://github.com/ironcalc/IronCalc) — warstwy odczytu i
  obliczeń sidecara xlsx w Rust.
- [libeot](https://github.com/umanwizard/libeot) (MPL-2.0) — dekoder
  MicroType Express dla osadzonych czcionek PowerPoint, przeniesiony na
  TypeScript.
- [rhwp](https://github.com/edwardkim/rhwp) (MIT) — wczytuje binarne
  dokumenty `.hwp` do formatu HWPX na potrzeby importu Hancom; jego kompilacja
  WebAssembly zawiera crate'y Rust oraz port hwp-extract firmy Volexity
  wymienione w informacjach o licencjach stron trzecich. „한글”, „한컴”,
  „HWP” i „HWPX” są zastrzeżonymi znakami towarowymi Hancom Inc.; GenOffice
  nie jest powiązane z Hancom.
- [React](https://react.dev/) (MIT) — warstwa interfejsu użytkownika
  każdej aplikacji.
- [Mermaid](https://mermaid.js.org/) (MIT) i [KaTeX](https://katex.org/)
  (MIT) — diagramy i matematyka w Markdown i Docs.
- [opentype.js](https://opentype.js.org/) (MIT) — parsowanie czcionek do
  metryk i wyszukiwania glifów.
- [JSZip](https://stuk.github.io/jszip/) (MIT) i
  [fast-xml-parser](https://github.com/NaturalIntelligence/fast-xml-parser)
  (MIT) — warstwy kontenera OOXML i XML.
- [Fluent UI System Icons](https://github.com/microsoft/fluentui-system-icons)
  (MIT) — zestaw ikon używany na wstążkach.
- [electron-updater](https://www.electron.build/) (MIT) — aktualizacje w
  aplikacji.
- Czcionki Liberation, Carlito, Caladea i Noto CJK (OFL/Apache-2.0) —
  dołączone czcionki dokumentów.

`npm run notices` regeneruje dołączone podsumowanie licencji stron trzecich
(`tools/gen-third-party-notices.mjs`); wszystkie zależności środowiska
wykonawczego są na licencjach MIT/Apache-2.0/BSD-3-Clause/OFL.

## Licencja

GenOffice jest licencjonowane na warunkach [Apache License 2.0](../../LICENSE), z
jednym wyjątkiem: katalog `ee/` jest zarezerwowany dla przyszłych modułów
enterprise i jest objęty [GenOffice Enterprise License](../../ee/LICENSE).

Nazwy i logo GenOffice oraz Genspark są znakami towarowymi Mainfunc, Inc.
Licencja Apache-2.0 nie daje prawa do ich używania (patrz sekcja 6); forki
powinny korzystać z własnej marki.
