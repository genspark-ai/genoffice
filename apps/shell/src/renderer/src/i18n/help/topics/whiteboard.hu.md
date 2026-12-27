# Whiteboard: diagramok és szabadalapú táblák

A Whiteboard a hetedik szerkesztő, amely ötletelésre és diagramok készítésére szolgál egy végtelen vásznon. `.whiteboard` fájlokat nyit meg és ment; egy tábla legfeljebb 200 oldalt tartalmazhat, amelyeket az alul lévő oldalfülökkel válthatunk.

## Eszközök

- **Kijelölés / Mozgatás**: kijelölheti, mozgathatja, átméretezheti és forgathatja az objektumokat, vagy húzhatja a vásznat; a visszavonás és az újra minden szerkesztésre működik.
- **Ragadós lap / Szöveg**: ötleteket hagyhat színes cetliken, vagy szabad szöveget adhat hozzá; a cetlik az AI panelen témánként csoportosíthatók.
- **Alakzatok és csatlakozók**: téglalap, ellipszis és nyíl, olyan csatlakozókkal, amelyek megőrzik a töréseket és a csatlakozási pontokat, visszahajolnak, elágaznak és feliratot hordoznak; a **vonalugrások** egyszer állíthatók be az egész táblára, akárcsak egy Visio-oldalon.
- **Rajzolás / Radír**: szabad kézzel rajzolás és vonaltörlő.
- **Keret / Megjegyzés**: a tábla egy részét keretbe foglalhatja, és megjegyzéseket hagyhat az objektumokon.

## Diagramok és importálás

- A **Visio `.vsdx`** rajzok szerkeszthető objektumként nyílnak meg, nem lapos képként.
- A **Diagram importálása…** Mermaid, draw.io és Excalidraw fájlokat olvas be (legfeljebb 16 MB), a **Táblázatadatok importálása (CSV)…** pedig sorokat alakít táblázattá a táblán.
- A **gondolattérképek** elrendezhetők felülről lefelé vagy balról jobbra.

## AI a táblán

A Whiteboard a Docs-szal közös Genspark csevegőpanelt használja: írja le egy rendszer, folyamat vagy csapat működését, és az asszisztens folyamatábrákat, úszósáv-diagramokat, szervezeti ábrákat, gondolattérképeket, rétegzett architektúrát vagy szekvenciadiagramokat rajzol áthelyezhető és átstílusozható objektumokként.

- Kérje újra a meglévő elemek átszínezését, áthelyezését, összekötését vagy feliratozását — a panel felsorolja a tervezett módosításokat, és semmi nem változik, amíg alkalmazza azokat.
- Az olyan előbeállítások, mint a **Ragadós lapok csoportosítása témánként**, a táblán már lévő cetlikből indulnak ki.

## Exportálás

- Az exportpanel **PNG**, **SVG**, **PDF** vagy **Visio (`.vsdx`)** formátumba ment, a **Csak a kijelölt objektumok** lehetőséggel.
- A **Beszúrás a Docs-ba** / **Beszúrás a Slides-ba** a tábla képét közvetlenül egy új dokumentum oldalára vagy diájára teszi.

## Mentés

A táblák helyi `.whiteboard` fájlként mentődnek; nem mentett munka esetén a tábla bezárása előtt a program rákérdez, hogy eldobja-e a változásokat.
