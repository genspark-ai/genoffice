# Modele AI i ustawienia

## Dostawcy i modele

Modele i klucze konfiguruje się w ustawieniach (wiersz konta w lewym dolnym rogu strony głównej):

![Okno Ustawień](img/settings-general.png)

- **Genspark w chmurze**: zaloguj się (przepływ z kodem urządzenia) i korzystaj — bez żadnej konfiguracji.
- **Własne punkty końcowe (BYOK)**: Ustawienia ▸ Model AI przyjmuje adres bazowy i klucz API dla każdego protokołu — zgodny z OpenAI, Anthropic, Gemini, DeepSeek, DashScope (qwen) i inne. Klucze są przechowywane w pliku ustawień aplikacji na tym komputerze i wysyłane wyłącznie w nagłówkach żądań. Atlas Cloud należy do wbudowanych protokołów.
- Dla każdej funkcji można wybrać inny model: czat/generowanie, generowanie obrazów, analiza obrazów.
- Do generowania obrazów dostępne są **MiniMax H3-Image** i **MiniMax H3-Image Highspeed** obok image-01 (do 16 obrazów referencyjnych przy edycji).
- **Nakład rozumowania i nowe modele**: nakład rozumowania dla każdego modelu (w tym DeepSeek) oraz protokół OpenAI Responses dla własnych punktów końcowych; dostawcy tacy jak MiniMax, SiliconFlow, PPIO, Stability AI, FLUX i SearchApi, a także modele Hy4, Ling 3.x i Kimi K3.1 Pro.
- **Testuj połączenie**: sprawdza osiągalność punktu końcowego i widoczność modelu przed zapisaniem.
- Adresy bazowe mogą zawierać ścieżkę i ciąg zapytania (w stylu bramy); ścieżki punktów końcowych są dokładnie doklejane.

## Integracja z wierszem poleceń (klasy Codex)

- Ustawienia przyjmują ścieżkę lokalnego programu CLI (katalogi domowe o znakach spoza ASCII i prefiks ~ działają; ~ jest rozwijany automatycznie); Wykryj modele odpytuje CLI o dostępne modele.
- Walidacja sprawdza wyłącznie istnienie — bez ograniczeń dla zestawu znaków.

## Kiedy zmiany zaczynają obowiązywać

- Zmiany modelu i punktu końcowego działają natychmiast; trwająca rozmowa zachowuje poprzednią konfigurację do swojej następnej tury.
