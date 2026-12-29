# De Markdown-editor

De Markdown-editor opent .md / .markdown — en .txt / .json, rechtstreeks in de bronweergave — met bron plus gerenderde voorbeeld.

- **Openen**: vanaf Start of Bestand ▸ Openen…; de opdrachtregel werkt ook.
- **Bewerken**: bewerken in platte tekst; GFM-uitbreidingen (tabellen, takenlijsten, doorhaling, automatische koppelingen) worden in het voorbeeld weergegeven.
- **Voorbeeld**: live; relatieve bronnen zoals afbeeldingen worden naast het document opgezocht.
- **Opslaan**: bytegetrouw — BOM, CRLF en de aanwezigheid van een afsluitende lege regel blijven behouden; opslaan zonder wijzigingen schrijft het bestand niet opnieuw.
- **Zoeken en vervangen**: ctrl+F zoekt in de bron; Alles vervangen schrijft het resultaat terug.
- **AI**: voorinstellingsknoppen laten de assistent het document herschrijven, uitbreiden of vertalen. Een selectie kan voor de AI verborgen worden (zie het hoofdstuk over het AI-paneel).

- **Kluisnavigatie**: `[[wiki links]]` worden opgelost en geopend zoals in Obsidian, met notenaanvulling na `[[` en `![[embeds]]`; gelinkte aliassen tonen alleen hun alias, en het **Backlinks**-paneel samen met een grafiekweergave brengt de onderling gelinkte notities in kaart.
- **Notities & inline-markeringen**: een zijbalk **Tags** verzamelt elke `#tag` in de kluis, blok-ID's geven een kopieerbare link naar elk blok, en voetnoten (`[^label]`-verwijzingen met `[^label]:`-definities) en `==highlight==` vormen de inline-markeringen.

## De werkbalk

Eén rij knoppen boven de editor (zweef voor tooltips):

![De Markdown-werkbalk](img/md-toolbar.png)

- **Bestand en geschiedenis**: Opslaan, Opslaan als…, Ongedaan maken, Opnieuw, Zoeken; de schakelaar **Automatisch opslaan** rechts schrijft wijzigingen op een timer naar schijf.
- **AI-knop**: opent het AI-paneel; ernaast staan de voorinstellingen herschrijven / uitbreiden / vertalen.
- **Alineastijl** (keuzelijst): wisselen tussen bodytekst en de verschillende kopniveaus.
- **Tekstopmaak**: **vet**, _cursief_, ~~doorhaling~~, `inline code`, koppeling.
- **Lijsten**: opsomming, genummerd, takenlijst.
- **Invoegen**: tabel, afbeelding, horizontale lijn.
- **Eigenschappen**: voegt het YAML front matter-blok bovenaan het bestand in of springt erheen.
- **Overzicht**: springen op basis van de kopniveaus.
- **Spellingcontrole**: de spellingcontrole voor dit document aan- of uitzetten.
- **Afbeeldingshost-instellingen**: geplakte en gesleepte afbeeldingen gaan eerst naar uw eigen opslag — S3-compatibel (R2/OSS/COS/MinIO), SM.MS of GitHub — met de lokale assets-kopie als terugval.

- **Papierthema's & paginaformaat**: kies een ingebouwd documentthema (Notion, Drake, Blubook, Nord, Newsprint) of voeg eigen CSS-bestanden toe in de themamap, en bepaal het papierformaat dat voor afdrukken wordt gebruikt.

Drie snelle voorbeelden:

- **Kop**: zet de cursor op de regel ▸ keuzelijst met alineastijl ▸ "Kop 1".
- **Tabel**: klik op **Tabel invoegen** ▸ sleep het aantal rijen en kolommen ▸ typ in de cellen; het voorbeeld geeft het meteen weer.
- **Takenlijst**: selecteer een paar regels ▸ klik op **Takenlijst** ▸ elke regel wordt `- [ ]`, in het voorbeeld weergegeven als selectievakjes.

## Exporteren

Menu Bestand, alles lokaal en alles vraagt waar het resultaat heen moet:

- **Exporteren als Word…** en **Exporteren als PDF…** schrijven een echte .docx of .pdf.
- **Exporteren als afbeeldingen…** schrijft één PNG per pagina naar een map die u kiest.
- **Converteren en openen in Docs** zet om naar .docx en opent het in het ingebouwde Docs-tabblad hier in de app — het is geen overdracht naar iets in de cloud, en de omgezette kopie staat in een cachemap die na ongeveer een week wordt opgeschoond.

## Bronweergave

Het lint bevat een schakelaar **Bron** (vertalen mee met de app). Zet hem aan en de editor wordt vervangen door de ruwe Markdown: precies de tekst die een opslaactie wegschrijft, niets is opgeschoond, niets wordt eronder genormaliseerd.

- **Bewerken is bytegetrouw.** Een opslaactie vanuit de bronweergave levert dezelfde bytes als een opslaactie vanuit de editor — BOM, CRLF en de aanwezigheid van een afsluitende newline blijven allemaal behouden.
- **Het is hetzelfde document.** Schakel rustig heen en weer; de bron is de eigen tekst van de editor, geen kopie die je zou moeten samenvoegen.
- **De opmaakwerkbalk is niet beschikbaar** zolang de weergave open is, omdat de meeste van die knoppen editorconstructies invoegen die alleen aan de weergegeven kant betekenis hebben. Hij komt terug zodra je de weergave sluit.
- **.txt en .json** openen hier direct in bronweergave: er is niets te renderen, dus de bron _is_ het document.
- **Regels afbreken**: de kop van de bronweergave heeft een schakelaar **Regels afbreken** om lange regels binnen het paneel af te breken in plaats van zijwaarts te scrollen. Hij staat standaard uit zodat handmatig afgebroken Markdown, tabellen en code hun indeling houden; de keuze wordt onthouden in `markdown-settings.json`, en inschakelen verandert alleen de weergave van de tekst — bij opslaan worden de eigen regelafbrekingen van het bestand geschreven.
