# AI-modellen en instellingen

## Providers en modellen

Modellen en sleutels stel je in Instellingen in (de accountregel linksonder op Start):

![Het venster Instellingen](img/settings-general.png)

- **Genspark gehost**: meld je aan (flow met apparaatcode) en je kunt ermee aan de slag — nul configuratie.
- **Eigen eindpunten (BYOK)**: Instellingen ▸ AI-model vraagt een basis-URL en een API-sleutel per protocol — OpenAI-compatibel, Anthropic, Gemini, DeepSeek, DashScope (qwen) en meer. Sleutels worden opgeslagen in het instellingenbestand van de app op deze machine en alleen in aanvraagheaders verzonden. Atlas Cloud behoort tot de ingebouwde protocollen.
- Per functie kun je een ander model kiezen: chat/genereren, afbeeldingen genereren, afbeeldingsanalyse.
- **MiniMax H3-Image** en **MiniMax H3-Image Highspeed** zijn beschikbaar voor het genereren van afbeeldingen naast image-01 (tot 16 referentieafbeeldingen per bewerking).
- **Denkinspanning & nieuwe modellen**: denkinspanning per model (inclusief DeepSeek) en het OpenAI Responses-protocol voor eigen eindpunten; providers zoals MiniMax, SiliconFlow, PPIO, Stability AI, FLUX en SearchApi, met modellen waaronder Hy4, Ling 3.x en Kimi K3.1 Pro.
- **Verbinding testen**: controleert vóór het opslaan of het eindpunt bereikbaar is en het model zichtbaar is.
- Basis-URL's mogen een pad en een querystring bevatten (gateway-stijl); eindpuntpaden worden correct toegevoegd.

## Integratie met de opdrachtregel (Codex-klasse)

- Instellingen accepteren het pad naar een lokaal CLI-programma (niet-ASCII-thuismappen en een ~-voorvoegsel werken; ~ wordt automatisch uitgebreid); Detecteer modellen vraagt de CLI welke modellen beschikbaar zijn.
- De validatie controleert alleen of het pad bestaat — geen beperkingen op de tekenset.

## Wanneer wijzigingen ingaan

- Wijzigingen aan model en eindpunt gaan meteen in; een lopend gesprek houdt de oude configuratie aan tot de volgende beurt.
