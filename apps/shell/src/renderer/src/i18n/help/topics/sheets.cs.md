# Sheets: tabulky

Sheets je editor podobný Excelu; výpočty zajišťuje samostatný proces s enginem napsaným v Rustu (jeho pád nikdy neukončí aplikaci). Otevírá a ukládá skutečné soubory .xlsx; soubory .csv a .tsv se otevírají jako tabulky.

## Rozhraní

- **Pásek**: osm karet, postupně popsaných níže.
- **Řádek vzorců**: zobrazuje a upravuje vzorec aktivní buňky; podporovány jsou běžné funkce.
- **Karty listů** (dole): přidat / přejmenovat / odstranit / přesunout list.
- **Úprava buňky**: dvojklikem nebo rovnou psáním; Enter potvrdí a posune dolů, Tab doprava, Esc zruší (zvyky z Excelu).
- **Zkratky**: ve stylu řady Excelu (ctrl+C/V/X, ctrl+Z/Y, ctrl+F, ...).

## Karty pásku

- **Domů**: písmo, výplň, rámečky, číselné formáty (měna/procenta/tisíce, zvýšení a snížení desetinných míst), zarovnání, sloučení, vkládání a velikost řádků a sloupců, podmíněné formátování, formátovat jako tabulka, styly buněk, schránka a formátovací štětec, řazení a filtrování.
- **Vložení**: obrázky, tvary, textová pole, odkazy, komentáře, zaškrtávací pole, záhlaví a zápatí, symboly, rovnice; **devět typů grafů** (sloupcový, pruhový, spojnicový, plošný, výsečový, bodový, paprskový, prstencový a kombinovaný sloupcový + spojnicový) plus **Doporučené grafy**, které typy pro výběr seřadí a zobrazí v náhledu; **Kontingenční graf** z buňky, ve které právě stojíte; **Minigrafy** (spojnicový, sloupcový, vítěz/prohra); **Průřez** a **Časová osa** pro filtrování kontingenční tabulky.
  - Grafy, kontingenční grafy a minigrafy jsou skutečné objekty v uloženém sešitě.
  - **Průřez** a **Časová osa** jsou ovládací prvky platné pro danou relaci: filtrování, které provedou, se uloží a Excel zobrazí stejně filtrovanou kontingenční tabulku, ale samotné tlačítko průřezu není součástí souboru.
- **Rozložení stránky**: barvy a písma motivu, přepínače tisku mřížky a záhlaví, náhled zalomení stránek.
- **Vzorce**: automatický součet a vkládání funkcí, definice názvů (také z výběru), sledování předchůzců a závislostí, sledovací okno, přepočítání listu nebo sešitu.
- **Data**: řazení a filtrování (včetně pokročilého filtru a zrušení filtru), text do sloupců, sloučení sešitů, aktualizovat vše.
- **Revize**: procházení komentářů (zobrazit, předchozí/ další), přeložit a skupina **Zámek** — **Zamknout list**, **Zamknout sešit** a **Povolit úpravy oblastí**.
  - Ochrana se zapisuje do souboru .xlsx a na to, co tato aplikace použije, není žádné heslo, takže se stejné tlačítko změní na **Odemknout…** a ochranu zruší. Ochranu z jiného programu, která _skutečně_ heslo má, tu odstranit nelze.
  - Obě tlačítka pro zamčení se provedou ihned — není tu žádný dialog, který byste mohli zrušit, jen poznámka ve stavovém řádku, že se to zapíše při uložení.
  - **Povolit úpravy oblastí** označuje buňky, které zůstanou upravitelné, zatímco zbytek listu je zamčený.
- **Zobrazení**: přepínače mřížky, **řádku vzorců**, záhlaví a zvýraznění aktivního řádku a sloupce; přiblížení; **Normálně** a **Zobrazit konce stránek**. Mřížka a záhlaví se ukládají s listem; zvýraznění je vaše vlastní předvolba.
- **Návrh grafu**: zobrazí se po výběru grafu — typ grafu, styly a barvy, úprava rozsahu dat.

Karta Data, tlačítko po tlačítku (zleva doprava na obrázku):

![Karta Data](img/sheets-data.png)

- **Kontingenční tabulka**: sestaví kontingenční tabulku z aktuální oblasti; přetažením polí vytvoříte agregaci.
- **Aktualizovat**: přepočítá data aktuální kontingenční tabulky.
- **Z textu/CSV**: importuje soubor .csv/.txt jako nový list, rozdělený podle oddělovače.
- **Sloučit sešity**: přenese listy z jiných souborů .xlsx do tohoto souboru.
- **Aktualizovat vše**: přepočítá všechny kontingenční tabulky i externí zdroje dat.
- **Dotazy a připojení / Externí odkazy**: vypíší a aktualizují webové a textové dotazy sešitu a vypíší, aktualizují hodnoty nebo zruší odkazy na jiné sešity (včetně výběru oblasti z jiného sešitu).
- **Seřadit** (rozbalovací seznam): vzestupně / sestupně / vlastní řazení (pravidla pro více sloupců).
- **Filtrovat**: přidá rozbalovací seznamy ▼ do řádku záhlaví; zaškrtněte hodnoty, které chcete ponechat.
- Malá tlačítka nad sebou vedle něj: **Vymazat** (vrátí všechny řádky), **Použít znovu** (spustí aktuální filtr znovu), **Pokročilé** (filtruje pomocí oblasti kritérií).
- **Text do sloupců** (rozbalovací seznam): rozdělí jeden sloupec na několik podle oddělovače nebo pevné šířky.
- **Rychlé vyplnění**: zadejte jeden příklad a zbytek sloupce se podle něj doplní (ctrl+E).
- **Odebrat duplicity**: odstraní duplicitní řádky podle vybraných sloupců.
- **Ověření dat** (rozbalovací seznam): pravidla zadávání pro výběr (rozbalovací seznamy, číselné rozsahy...).
- **Konsolidovat**: sloučí několik oblastí na jednom místě podle kategorie.
- **Analýza hypotéz** (rozbalovací seznam): hledání řešení — vyřeší jednu vstupní buňku tak, aby buňka se vzorcem dosáhla cílové hodnoty.
- **Skupit / Zrušit seskupení** (rozbalovací seznam): skupiny řádků nebo sloupců se sbalením a rozbalením.
- **Součet**: vloží dílčí součty pro jednotlivé kategorie.

Karta Vzorce, tlačítko po tlačítku:

![Karta Vzorce](img/sheets-formulas.png)

- **Vložit funkci** (fx): vyhledá funkce s průvodcem po argumentech.
- **Funkce Excel 365**: REGEXTEST, REGEXEXTRACT, REGEXREPLACE a PERCENTOF jsou dostupné ve vzorcovém řádku (signatury Excelu; nebezpečné regex vzory jsou odmítnuty); GROUPBY a PIVOTBY navíc berou argumenty ve stejné přímé formě jako Excel, s funkcí předávanou přímo.
- **Automatický součet** (rozbalovací seznam): SUMA jedním kliknutím, dále průměr/počet/maximum/minimum.
- **Nedávno použité / Finanční / Logické / Textové / Datum a čas / Vyhledávání a reference / Matematické a trigonometrické / Další**: procházejte a vkládejte funkce podle kategorie.
- **Správce názvů**: zobrazit, vytvořit a odstranit pojmenované oblasti.
- **Definovat název** (rozbalovací seznam): pojmenuje výběr; **Použít ve vzorci** vloží existující název; **Vytvořit z výběru** pojmenuje oblasti podle jejich řádku či sloupce záhlaví.
- **Sledovat předchůzce / Sledovat závislosti**: modré šipky ukazují, odkud data vzorce pocházejí a kam směřují; **Odebrat šipky** je vymaže.
- **Zobrazit vzorce**: buňky zobrazují samotný vzorec místo výsledku.
- **Kontrola chyb**: vyhledá a vysvětlí chyby ve vzorcích.
- **Sledovací okno**: připne buňky, o kterých chcete vědět, a sleduje jejich živé hodnoty.
- **Možnosti výpočtu** (rozbalovací seznam): automatický nebo ruční přepočet; v ručním režimu je spustí **Přepočítat nyní / Přepočítat list**.

## Čísla a formátování

- Číselné formáty: obecný, číslo, měna, procento, datum/čas, zlomek, vědecký a další.
- Zarovnání, zvětšení řádku, sloučené buňky, rámečky a výplně.
- Výšky řádků a šířky sloupců tažením; dvojklikem na hranici se velikost přizpůsobí automaticky.

## Data

**Řazení a filtrování** (například sestupně podle jednoho sloupce):

1. Klikněte na **libovolnou buňku v tomto sloupci** (není potřeba vybrat celý sloupec).
2. Karta Domů ▸ **Seřadit a filtrovat** ▸ **Sestupně**; celé řádky se přesunou společně (oblast se řadí jako jeden celek).
3. Pro vlastní pravidla (více sloupců, podle barvy): stejná cesta, **Vlastní řazení**.
4. Filtr: vyberte řádek záhlaví a klikněte na **Seřadit a filtrovat ▸ Filtrovat** — každé záhlaví získá rozbalovací seznam ▼, kde zaškrtáte hodnoty, které chcete ponechat; zrušením filtru se vše vrátí.

- **Tabulky hypotéz** (pro jednu nebo dvě proměnné) jsou vedle hledání řešení a sešity mají **kontrolu pravopisu** a přepínač na kartě Zobrazení pro mřížku zprava doleva.
- Řazení a filtrování.
- Ukotvení oblastí.
- .csv / .tsv: otevírají se přímo jako tabulka (tsv s oddělovačem tabulátorem se zpracuje jako jeden); uložením se zapíše původní formát.

## Kontextové nabídky

- **V mřížce**: vlastní nabídka editoru (Univer) — vystřihnout/kopírovat/vložit, vkládání a mazání řádků a sloupců, skrytí, sloučení buněk, ukotvení oblastí a další běžné položky.
- **Na dolním stavovém pruhu**: vyberte, které statistiky má stavový pruh zobrazovat (průměr / počet / součet, ...); volba se zapamatuje.
- **Na kartě listu dole**: přidat / přejmenovat / odstranit / obarvit / skrýt listy (nabídka karet Univer).
- Kontextová nabídka horního pruhu karet je popsána v [Karty a správa oken](help://tabs-and-windows).

## AI

- Postranní panel AI: vyberte oblast a zadejte pokud v přirozeném jazyce (přeformátovat, vygenerovat data, napsat vzorce).
- K dotazu přiložil soubory pomocí tlačítka 📎 nebo je přetáhněte na panel; putují s dotazem a obrázky se vrátí jako náhledy.
- Odpověď může odkázat na buňku — kliknutím na odkaz se mřížka přesune na ni.
- Změny provedené AI lze z panelu vrátit zpět.

## Ukládání a export

- Ukládání .xlsx (vzorce a formáty se zachovávají); Uložit jako…; export do PDF používá stránkování pro tisk.
- Automatické ukládání se řídí globálním pravidlem (zapne se po prvním ručním uložení).

## Stabilita

- Výpočtový proces v Rustu je oddělen od uživatelského rozhraní: pokud ho zabijí extrémní data, uvidíte zprávu a pokus o obnovení relace — nikoli pád aplikace.
