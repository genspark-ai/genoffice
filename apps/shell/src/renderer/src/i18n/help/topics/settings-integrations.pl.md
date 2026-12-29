# Ustawienia, język, motyw i integracje MCP

## Otwieranie ustawień

Wiersz konta w lewym dolnym rogu strony głównej otwiera panel ustawień (gdy nie jesteś zalogowany, pokazuje Zaloguj się). Ma sześć sekcji: Konto, Model AI, Media i wyszukiwanie AI, Ogólne, Integracje i O aplikacji.

![Ustawienia ▸ Ogólne, gdzie znajdują się język, motyw, automatyczny zapis i przełącznik statystyk użycia](img/settings-general.png)

Konfiguracja modeli ma własny artykuł; w sekcji **Media i wyszukiwanie AI** włączasz dla każdego dostawcy generowanie obrazów, analizę obrazów, analizę wideo, wyszukiwanie w sieci i wyszukiwanie plików lokalnych.

## Język

- Ustawienia oferują **23 języki interfejsu**: angielski, uproszczony chiński, japoński, koreański, francuski, niemiecki, hiszpański, tajski, indonejski, rosyjski, arabski, portugalski, włoski, polski, czeski, niderlandzki, malajski, hebrajski, hindi, tradycyjny chiński, wietnamski, turecki, węgierski.
- Zmiana działa natychmiast i zostaje zapamiętana; natywny pasek menu jest odbudowywany w nowym języku.

## Motyw

Jasny / Ciemny / Zgodnie z systemem. Opcja Zgodnie z systemem podąża za wyglądem systemu operacyjnego, a edytory zmieniają wygląd synchronicznie, bez migotania.

## Ogólne

- **Wysyłaj anonimowe statystyki użytkowania** — domyślnie włączone. Korzysta z Google Analytics 4 i wysyła publiczny adres IP i metadane transportowe; treść dokumentów ani nazwy plików nigdy nie są zbierane, a każde zdarzenie niesie tylko typ, na przykład „otwarto .docx”. W każdej chwili można je tu wyłączyć.
- **Położenie panelu bocznego AI** (po lewej lub po prawej), **Rozmiar tekstu panelu AI** i **Sprawdzanie pisowni w czacie AI**.
- **Otwieraj panel AI w nowych dokumentach** — wyłączone, nowy dokument zaczyna się ze zwiniętym panelem, jedno kliknięcie stąd.
- **Automatycznie zapisuj wszystkie dokumenty** włącza AutoSave domyślnie w każdym edytorze; nadal można je wyłączyć dla jednego okna.
- **Wykluczone foldery** — pliki w tych folderach nie trafiają do ostatnich, wyszukiwania i przywracania sesji.
- **Jednostka miary** ustawiana jest raz dla całej aplikacji i obowiązuje w każdym edytorze; pływająca etykieta edycji AI przy zaznaczeniu może być ukryta, a dokumenty i położenie okna z ostatniej sesji są przywracane przy uruchomieniu.
- **Lokalizacja zapisu** z przyciskiem **Zmień** oraz **Domyślna aplikacja dla dokumentów Office**, aby przejąć .docx / .xlsx / .pptx dla GenOffice.

## Media i wyszukiwanie AI

To nie są przełączniki — każda możliwość wybiera dostawcę, który ją obsługuje, a klucz i bazowy adres URL dostawcy wpisuje się raz i są wspólne:

- **Wyszukiwanie w sieci**, **Generowanie obrazów**, **Analiza obrazów** i **Analiza wideo**, każda z dostawcą, modelem, kluczem i bazowym adresem URL.
- **Lokalne wyszukiwanie plików** działa na tej maszynie. Pod nim **przerankowanie wyszukiwania Jev** jest **domyślnie wyłączone**. Po włączeniu fragmenty top 20 lokalnych trafień — do 1 200 znaków na dokument plus nazwy plików i folderów — idą do wybranego punktu decyzyjnego (Jev przez OpenRouter lub TypeSafe, Perplexity, Liquid AI d1, Cloudflare, lokalny silnik lub własny URL) i są porządkowane według trafności. Wyłączone — nic nie opuszcza urządzenia.

## O aplikacji

- **Wersja**, link do projektu na GitHubie i przycisk **Gwiazdka na GitHubie**.
- **Kanał aktualizacji**: Stabilny lub Beta. Zmiana działa natychmiast i sprawdza, czy jest aktualizacja; nie cofnie instalacji Beta do kanału Stabilnego.

## Powiązanie z aplikacją domyślną

Ustawienia mogą zarejestrować GenOffice jako obsługę plików .docx / .xlsx / .pptx / .pdf i podobnych (rejestracja aplikacji domyślnej na poziomie systemu; potwierdzenie, gdy aplikacja o to poprosi).

## Informacje o oprogramowaniu innych firm i aktualizacje

- Pomoc ▸ Informacje o oprogramowaniu innych firm: pełny wykaz licencji open source dołączony do aplikacji.
- Pomoc ▸ Sprawdź aktualizacje…: uruchamia ręczne sprawdzenie; nowsza wersja wyświetla monit o instalacji.
- **Ciche aktualizacje**: aktualizacje mogą pobierać się w tle i instalować przy zamknięciu, a automatyczne sprawdzanie aktualizacji można całkowicie wyłączyć.

## Logowanie do Genspark

- Punkt logowania (w ustawieniach lub na liście projektów w chmurze) korzysta z przepływu z **kodem urządzenia**: GenOffice pokazuje kod i otwiera stronę logowania w przeglądarce; po zakończeniu proces przebiega dalej automatycznie.
- Logowanie służy wyłącznie do: listy projektów w chmurze i modeli hostowanych przez Genspark. Bez niego wszystkie funkcje lokalne i modele niestandardowe działają dalej.
- Wylogowanie najpierw prosi o potwierdzenie, a następnie wylogowuje wszystkie funkcje AI powiązane z kontem Genspark (projekty w chmurze i modele hostowane); funkcje lokalne nadal działają.

## Integracja MCP (dla zaawansowanych użytkowników i klientów AI)

Do **Integracji** łączy GenOffice z agentem programistycznym i ma własny artykuł: Podłączenie z agentem programistycznym. Wersja skrócona — wybierz drogę (wiersz poleceń albo MCP), przejdź tę część, a potem rozpocznij nową rozmowę i zapytaj.

![Ustawienia ▸ Integracje: trzy kroki, potem wiersze umiejętności i opcje MCP](img/settings-integrations.png)

W sekcji **Lokalny serwer HTTP** aplikacja może też sama uruchomić ten serwer — przełącznik włączania i port —, a **Zaawansowane** dodaje adres sprawdzenia stanu i plik dziennika, zamiast zostawiać serwer asystentowi. Nasłuchuje wyłącznie na localhost.

## Ściągawka z poleceń

| Polecenie          | Co robi                      |
| ------------------ | ---------------------------- |
| `genoffice <plik>` | otwiera plik                 |
| `genoffice mcp`    | uruchamia lokalny serwer MCP |
| `genoffice --help` | wszystkie polecenia i opcje  |
