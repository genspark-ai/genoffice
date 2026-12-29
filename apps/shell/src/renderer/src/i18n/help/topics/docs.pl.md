# Docs: edytor tekstu

Docs to edytor tekstu podobny do Worda: otwiera i zapisuje prawdziwe pliki .docx z wiernym podziałem na strony (WYSIWYG).

## Wstążka

Karty: **Narzędzia główne / Wstawianie / Rysowanie / Układ / Projektowanie / Odwołania / Recenzja / Widok**, a także karty kontekstowe pojawiające się dla zaznaczonego obiektu (Projekt i układ tabeli, Formatowanie obrazu, nagłówek i stopka). Taśma poleceń ma w Docs własną gęstość: **kompaktową** (⌥⌘K / Ctrl+Alt+K) — zostają ikony, znikają podpisy, a wybór jest pamiętany.

- **Narzędzia główne**: schowek; czcionka (w tym rozmiary CJK i znaki wyróżnienia) z **Wyczyść całe formatowanie** i przełącznikiem **Pokaż/ukryj znaki formatowania**; akapit (wyrównanie/wcięcie/odstępy/wykazy) plus **Zdefiniuj nowy punktor / Zdefiniuj nowy format numeracji / Lista wielopoziomowa**, które zapisują własne style wykazów w dokumencie; style (Nagłówek 1-6/Normalny/Cytat, edytowalne); **Okienko stylów** pokazuje pełną listę. Styl może ustawić osobno czcionkę wschodnioazjatycką i łacińską (np. czcionka CJK plus Times New Roman); para przeżywa zapis i odczyt .docx.
- **Wstawianie**: podziały strony i sekcji; tabele (siatka wierszy × kolumn albo **Wstaw tabelę…** dla dokładnego rozmiaru); obrazy, kształty, ramki tekstowe; **Strona tytułowa** i **Pusta strona** z galerii gotowych wzorów; **Wykres**; **Inicjał**; **WordArt**; pola (data, godzina, numer strony, łączna liczba stron, nazwa pliku); hiperłącza, **Zakładka** i odsyłacze; komentarze; nagłówek i stopka oraz numery stron; symbole i równania.
  - **Wykres** wstawia prawdziwy obiekt wykresu z własnymi danymi — słupkowym, liniowym lub kołowym — a nie obraz. _Edytuj dane_ w programie Word otwiera liczby, które są pod nim.
- **Rysowanie**: tusz na stronie, w grupie **Narzędzia do rysowania** — **Zaznacz** wraca do edycji tekstu, a następnie **Pióro**, **Zakreślacz** i **Gumka** (jedno kliknięcie albo przesunięcie usuwa cały ślad). Obok nich **Styl pióra** / **Styl zakreślacza** to jeden element sterujący, który zawiera próbki kolorów i rząd grubości; jego etykieta podąża za aktywnym narzędziem. Tusz jest zapisywany w dokumencie jako adnotacja unosząca się nad tekstem, więc przetrwa zapisanie i ponowne otwarcie, a **Wyczyść wszystko** w następnej grupie usuwa go w całości.
- **Układ**: marginesy, orientacja i rozmiar papieru, kolumny, wcięcia i odstępy akapitów.
- **Projektowanie**: motywy, zestawy kolorów, znak wodny, obramowanie strony.
- **Odwołania**: spis treści (z możliwością aktualizacji), przypisy dolne i końcowe, podpisy, odsyłacze.

  ![Karta Odwołania](img/docs-references.png)

- **Korespondencja seryjna**: scalanie lokalnego źródła danych z listami, arkuszami etykiet i kopertami; **Zotero Quick Cite** w kartach Odwołania wstawia cytowania z biblioteki Zotero, z okienkiem biblioteki i odświeżaniem przy otwarciu.
- **Recenzja**: **Edytor** sprawdza cały dokument pod kątem pisowni, gramatyki i interpunkcji; **Przetłumacz**; sprawdzanie pisowni; komentarze (**Komentarze z AI** opracowuje nierozwiązane); śledzenie zmian z widokami Cała adiustacja / Prosta adiustacja, akceptowanie/odrzucanie oraz **Podsumowanie zmian AI**; licznik słów; **Porównaj** z innym plikiem; **Chroń dokument**.
- **Widok**: pięć sposobów patrzenia na plik — **Układ wydruku**, **Układ sieci Web**, **Konspekt**, **Tryb czytania** i **Podgląd stron**; pomniejsz/powiększ/100 %/szerokość strony/jedna strona; **Panel AI**; **Tryb ciemny**; linijka, linie siatki i okienko nawigacji; **Nowa karta**, **Podziel** i **Przełącz karty**; wyszukiwalne okno **skrótów klawiaturowych**.
  - **Tryb ciemny** przyciemnia stronę i płótno wokół niej, nigdy wstążkę — podział programu Word między ciemną powierzchnią edycji a ciemnym oknem. Wybór jest zapamiętywany i w każdym przypadku ma pierwszeństwo przed motywem aplikacji.
  - **Podziel** otwiera poniżej drugie okienko, które przewija się niezależnie i odwzorowuje pierwsze; zamknij je krzyżykiem × na jego krawędzi.
  - **Story** na karcie Widok to jednokolumnowa powierzchnia do pisania, bez ozdobników strony — do pisania bez formatowania dokumentu; dolny pasek daje **Lista / Fokus / Opuść Story**, a Fokus trzyma wiersz, w którym piszesz, na środku okna, podczas gdy reszta przyciemnia się.
- **Konspekt wnioskowany**: akapity przypominające nagłówki, ale bez stylu nagłówka, pojawiają się z oznaczeniem wnioskowania w widoku **Konspekt** i w widoku **Story** — ale tylko dopóki dokument nie zawiera żadnych prawdziwych stylów nagłówków; zastosowanie stylu nagłówka czyni je prawdziwymi nagłówkami.

## Okno nawigacji

**Widok ▸ Okienko nawigacji** otwiera panel boczny z konspektem nagłówków dokumentu,
polem wyszukiwania w całym dokumencie i miniaturą każdej strony. Czy jest otwarty,
zapamiętywane jest między uruchomieniami, więc dokument, w którym nawigujesz po
konspekcie, pozostaje nawigowalny.

**Konspekt** to drzewo nagłówków. Kliknij prawym przyciskiem nagłówek w konspekcie, aby
zwinąć go lub zmienić jego strukturę, a nie tylko nawigować:

- **Zwiń / Rozwiń** przy nagłówku zwijają całe jego poddrzewo: rozdział znika, jego
  tekst zostaje w dokumencie.
- **Zwiń wszystko / Rozwiń wszystko** zwijają lub rozwijają wszystko
  naraz. W długim raporcie to różnica między czytelnym konspektem a ścianą tekstu.
- **Pokaż poziomy nagłówków** filtruje drzewo do poziomów, które Cię interesują, więc
  _Pokaż nagłówek 1_ zostawia Ci spis treści, który faktycznie da się przejrzeć.
- **Podnieś poziom / Obniż poziom** zmieniają poziom nagłówka, a wraz z nim poziom,
  który dziedziczy każdy nagłówek poniżej: tak rozdział staje się sekcją.
- **Nowy nagłówek przed / po** wstawia nowy nagłówek w miejscu kursora, bez opuszczania
  panelu.
- **Usuń** kasuje nagłówek _wraz ze wszystkim, co jest pod nim_ — i to jest ta operacja,
  na którą trzeba uważać: usuwa poddrzewo, a nie wiersz.
- **Zaznacz nagłówek i zawartość** zaznacza od nagłówka do końca jego poddrzewa,
  gotowe do edycji całej sekcji.

## Menu kontekstowe

Kliknij prawym przyciskiem w dowolnym miejscu tekstu — menu dostosowuje się do elementu, który wskazałeś. Główne grupy:

- **Schowek**: wytnij / kopiuj / wklej / **wklej jako czysty tekst**. **Wklej i dopasuj formatowanie** w menu Edycja wkleja czysty tekst bez analizy Markdowna.
- **Czcionka, akapit**: zmiana kroju i rozmiaru, pogrubienie/pochylenie/podkreślenie, wyrównanie/wcięcie/odstępy bez przechodzenia na wstążkę.
- **Synonimy**: wymienia synonimy zaznaczonego słowa; kliknij jeden, aby je zastąpić.
- **Tłumacz** (AI): tłumaczy zaznaczenie na język docelowy (angielski, uproszczony chiński, japoński, koreański, francuski, niemiecki, hiszpański, ...) za pośrednictwem panelu AI.
- **Nowy komentarz**: dodaje komentarz do zaznaczenia.
- **Pisownia** (przy błędnie napisanym słowie): proponowane zamiany, zignoruj wszystko, dodaj do słownika, ustaw język sprawdzania.
- **Hiperłącze**: otwórz / edytuj / kopiuj łącze / usuń hiperłącze.
- **Obraz**: wyświetl obraz, zapisz obraz jako, **zawijanie tekstu** (w tekście / dookoła — lewo i prawo / góra i dół / pod tekstem / przed tekstem), kolejność uporządkowania.
- **Pola** (spis treści, numery stron): zaktualizuj pole / przełącz kody pól / edytuj pole.
- **Numeracja wykazu** (wewnątrz wykazu): rozpocznij numerowanie od nowa / kontynuuj numerowanie / zmień poziom wykazu / ustaw wartość początkową numerowania.
- **Tabela** (kursor w tabeli): wstaw wiersze/kolumny, scal / podziel komórki, podziel tabelę, dopasuj automatycznie, wyrównanie komórek, rozkład wierszy/kolumn, właściwości tabeli, menu usuwania, zaznacz.

## Edycja

- Znajdź i zamień (ctrl+F / ctrl+H): rozróżnianie wielkości liter, dopasowanie całego słowa, wyrażenia regularne.
- Malarz formatów; głębokie cofanie i ponawianie; opcje wklejania.
- Tabele: scalanie i dzielenie komórek, operacje na wierszach i kolumnach, obramowania i cieniowanie, sortowanie, formuły. Wiersze łamią się między stronami tam, gdzie trzeba, a Ctrl+Enter w komórce przewraca stronę dokładnie w tym miejscu — druk i PDF tak samo.
- Obrazy: zawijanie tekstu, kadrowanie, kompresja; obszar rysowania.

## Typografia CJK

- Kompresja interpunkcji i zasady łamania wierszy (kinsoku) są zgodne z Wordem; konwersja pełnej i połowy szerokości.
- Lista czcionek obejmuje najczęstsze nazwy rodzin CJK w Windows i macOS.

## AI

- Przycisk AI na wstążce i panel boczny: przepisanie, rozwinięcie, tłumaczenie, streszczenie, wstawianie tabel z gotowych wzorców oraz dowolne polecenia.
- Każda tura AI najpierw tworzy migawkę; możesz cofnąć się do dowolnej z listy wersji, a samo cofnięcie można jeszcze cofnąć.

## Zapisywanie i eksport

- Zapis .docx przepisuje tylko zmienione akapity — nietknięta treść pozostaje identyczna bajt w bajt.
- Eksport do PDF (z podziałem na strony) i obrazów każdej strony.

## Drukowanie

ctrl+P przez okno systemowe, strony WYSIWYG.

- **Podgląd wydruku od kursora**: otwarcie okna Drukowanie przechodzi od razu do strony kursora, a nie do strony 1.
