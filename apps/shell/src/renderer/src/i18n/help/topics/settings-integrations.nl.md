# Instellingen, taal, thema en MCP-integraties

## Instellingen openen

De accountregel linksonder op Start opent het instellingenpaneel (als je niet bent aangemeld staat er Inloggen). Het paneel heeft zes secties: Account, AI-model, AI-media en zoeken, Algemeen, Integraties en Over.

![Instellingen ▸ Algemeen, waar taal, thema, automatisch opslaan en de schakelaar voor gebruiksstatistieken staan](img/settings-general.png)

Modelconfiguratie heeft een eigen artikel; onder **AI-media en zoeken** zet je per provider beeldgeneratie, afbeeldingsanalyse, video-analyse, zoeken op het web en lokale bestanden zoeken aan.

## Taal

- De instellingen bieden **23 interfacetalen**: Engels, vereenvoudigd Chinees, Japans, Koreaans, Frans, Duits, Spaans, Thais, Indonesisch, Russisch, Arabisch, Portugees, Italiaans, Pools, Tsjechisch, Nederlands, Maleis, Hebreeuws, Hindi, traditioneel Chinees, Vietnamees, Turks, Hongaars.
- Wisselen gaat meteen in en blijft behouden; de systeemenubalk wordt in de nieuwe taal opgebouwd.

## Thema

Licht / Donker / Systeem volgen. Systeem volgen volgt het uiterlijk van het besturingssysteem en de editors veranderen mee zonder te flikkeren.

## Algemeen

- **Anonieme gebruiksstatistieken verzenden** — standaard ingeschakeld. Gebruikt Google Analytics 4 en stuurt uw openbare IP en transportmetadata; documentinhoud en bestandsnamen worden nooit verzameld, en elke gebeurtenis draagt slechts een type zoals "een .docx geopend". U kunt dit hier op elk moment uitschakelen.
- **Positie AI-zijbalk** (links of rechts), **Tekstgrootte AI-paneel** en **Spellingcontrole in AI-chat**.
- **AI-paneel openen in nieuwe documenten** — uit, een nieuw document begint met het paneel ingeklapt, één klik verderop.
- **Alle documenten automatisch opslaan** zet AutoSave standaard aan in elke editor; u kunt het voor één venster nog steeds uitschakelen.
- **Uitgesloten mappen** — bestanden in deze mappen blijven buiten Recent, zoeken en sessieherstel.
- **Meeteenheid** wordt één keer voor de hele app ingesteld en door elke editor gevolgd; het zwevende AI-bewerkingschip bij een selectie kan worden verborgen, en de documenten en vensterpositie van de laatste sessie worden bij het starten hersteld.
- **Opslaglocatie** met de knop **Wijzigen** en **Standaardapp voor Office-documenten** om .docx / .xlsx / .pptx aan GenOffice toe te kennen.

## AI-media en zoeken

Geen schakelaars — elke functie kiest de leverancier die haar bedient, en de sleutel en basis-URL van een leverancier worden eenmaal ingevuld en gedeeld:

- **Zoeken op het web**, **Afbeeldingen genereren**, **Afbeeldingsanalyse** en **Video-analyse**, elk met een provider, een model, een sleutel en een basis-URL.
- **Lokaal bestanden zoeken** draait op deze machine. Daaronder staat **Jev-herordenen van zoekresultaten** **standaard uit**. Zet u het aan, dan gaan de uittreksels van de top 20 lokale treffers — tot 1.200 tekens per document, plus bestands- en mapnamen — naar het beslis-eindpunt dat u kiest (Jev via OpenRouter of TypeSafe, Perplexity, Liquid AI d1, Cloudflare, een lokale motor of een eigen URL) om op relevantie te herordenen. Uit staat blijft niets het apparaat verlaten.

## Over

- **Versie**, de GitHub-link van het project en een knop **Geef een ster op GitHub**.
- **Updatekanaal**: Stabiel of Bèta. Wijzigen gaat meteen in en controleert op een update; een Bèta-installatie wordt niet teruggezet naar Stabiel.

## Standaardapp-koppelingen

Met de instellingen kun je GenOffice registreren als verwerker van .docx / .xlsx / .pptx / .pdf en vergelijkbare bestanden (registratie van de standaardapp op systeemniveau; bevestiging wanneer daarom wordt gevraagd).

## Mededelingen over software van derden en updates

- Help ▸ Kennisgevingen over software van derden: het volledige overzicht van opensourcelicenties dat met de app is meegeleverd.
- Help ▸ Controleren op updates…: start een handmatige controle; bij een nieuwere versie wordt je gevraagd die te installeren.

- **Stille updates**: updates kunnen op de achtergrond worden gedownload en bij het afsluiten worden geïnstalleerd, of automatische updatecontroles kunnen helemaal worden uitgeschakeld.

## Aanmelden bij Genspark

- Het aanmeldpunt (in de instellingen of in de lijst met cloudprojecten) gebruikt een flow met **apparaatcode**: GenOffice toont een code en opent de aanmeldpagina in de browser; daarna gaat het automatisch verder.
- Aanmelden wordt alleen gebruikt voor: de lijst met cloudprojecten en de modellen die Genspark host. Zonder aanmelden blijven alle lokale functies en eigen modellen werken.
- Uitloggen vraagt eerst om bevestiging en logt daarna alle AI-functies die aan het Genspark-account hangen uit (cloudprojecten en gehoste modellen); lokale functies blijven werken.

## MCP-integratie (voor gevorderde gebruikers / AI-clients)

**Integraties** is het paneel dat GenOffice met een coding agent verbindt, en daarvoor is er een eigen artikel: Verbinden met een coding agent. De korte versie — kies een route (de opdrachtregel, of MCP), volg dat onderdeel en start daarna een nieuw gesprek en stel je vraag.

![Instellingen ▸ Integraties: de drie stappen, daarna de skill-rijen en de MCP-opties](img/settings-integrations.png)

Onder **Lokale HTTP-server** kan de app de server ook zelf draaien — een inschakelschakelaar en een poort —, terwijl **Geavanceerd** de URL voor de statuscontrole en het logbestand toevoegt, in plaats van hem over te laten aan de assistent. Hij luistert alleen op localhost.

## Commandoregel in één oogopslag

| Opdracht              | Wat het doet               |
| --------------------- | -------------------------- |
| `genoffice <bestand>` | opent een bestand          |
| `genoffice mcp`       | start de lokale MCP-server |
| `genoffice --help`    | alle opdrachten en opties  |
