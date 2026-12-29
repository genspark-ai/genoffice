# L'editor Markdown

L'editor Markdown apre .md / .markdown — e .txt / .json, dritti nella vista sorgente — con sorgente più anteprima renderizzata.

- **Apri**: da Home oppure File ▸ Apri…; funziona anche dalla riga di comando.
- **Modifica**: editing in testo semplice; le estensioni GFM (tabelle, elenchi di attività, barratura, collegamenti automatici) vengono renderizzate nell'anteprima.
- **Anteprima**: in tempo reale; le risorse relative come le immagini si risolvono accanto al documento.
- **Salvataggio**: fedele byte per byte — il BOM, i CRLF e la presenza di una riga finale vuota vengono preservati; un salvataggio senza modifiche non riscrive il file.
- **Trova e sostituisci**: ctrl+F cerca nel sorgente; Sostituisci tutto scrive il risultato.
- **IA**: i pulsanti predefiniti permettono all'assistente di riscrivere, estendere o tradurre il documento. Una selezione può essere nascosta all'IA (vedi il capitolo del pannello IA).

- **Navigazione nel vault**: i `[[wiki links]]` si risolvono e si aprono come in Obsidian, con completamento delle note dopo `[[` e `![[embeds]]`; i collegamenti con alias mostrano solo l'alias, e il pannello **Backlinks** insieme a una vista a grafo mappa le note collegate tra loro.
- **Note e segni in linea**: una barra laterale **Tags** raccoglie ogni `#tag` nel vault, gli ID di blocco offrono un collegamento copiabile a qualsiasi blocco, e le note a piè di pagina (`[^label]` con definizioni `[^label]:`) e `==highlight==` completano i segni in linea.

## La barra degli strumenti

Una riga di pulsanti sopra l'editor (passa il puntatore per le descrizioni):

![La barra degli strumenti Markdown](img/md-toolbar.png)

- **File e cronologia**: Salva, Salva con nome…, Annulla, Ripeti, Trova; a destra l'interruttore **Salvataggio automatico** scrive le modifiche su disco a intervalli regolari.
- **Pulsante AI**: apre il pannello IA; accanto trovi le impostazioni predefinite riscrivi / estendi / traduci.
- **Stile paragrafo** (menu a tendina): passa dal testo del corpo ai vari livelli di titolo.
- **Formattazione in linea**: **grassetto**, _corsivo_, ~~barratura~~, `codice in linea`, collegamento.
- **Elenchi**: puntato, numerato, elenco di attività.
- **Inserisci**: tabella, immagine, linea orizzontale.
- **Proprietà**: inserisce o salta al blocco YAML front matter in cima al file.
- **Struttura**: salta in base alla gerarchia dei titoli.
- **Controllo ortografico**: attiva o disattiva il controllo ortografico per questo documento.
- **Impostazioni host immagini**: le immagini incollate o trascinate vanno prima nel tuo archivio — compatibile S3 (R2/OSS/COS/MinIO), SM.MS o GitHub — con la copia locale in assets come riserva.

- **Temi carta e formato pagina**: scegli un tema documento integrato (Notion, Drake, Blubook, Nord, Newsprint) oppure aggiungi i tuoi file CSS nella cartella dei temi, e seleziona il formato della carta usato per la stampa.

Tre esempi rapidi:

- **Titolo**: metti il cursore sulla riga ▸ menu a tendina dello stile paragrafo ▸ «Titolo 1».
- **Tabella**: fai clic su **Inserisci tabella** ▸ trascina per scegliere il numero di righe e colonne ▸ digita nelle celle; l'anteprima la renderizza subito.
- **Elenco di attività**: seleziona qualche riga ▸ fai clic su **Elenco di attività** ▸ ogni riga diventa `- [ ]`, resa come caselle di spunta nell'anteprima.

## Esportazione

Menu File, tutto locale e tutto chiede dove mettere il risultato:

- **Esporta come Word…** e **Esporta come PDF…** scrivono un vero .docx o .pdf.
- **Esporta come immagini…** scrive un PNG per pagina in una cartella che scegliete.
- **Converti e apri in Docs** converte in .docx e lo apre nella scheda Docs integrata qui nell’app: non è un passaggio a qualcosa nel cloud, e la copia convertita resta in una cartella di cache che viene ripulita dopo circa una settimana.

## Vista sorgente

La barra multifunzione contiene un interruttore **Sorgente** (localizzato con l'app). Attivalo e l'editor viene sostituito dal Markdown grezzo: esattamente il testo che un salvataggio scrive, niente abbellito, niente normalizzato sotto sotto.

- **La modifica è fedele ai byte.** Un salvataggio dalla vista sorgente produce gli stessi byte di un salvataggio dall'editor — BOM, CRLF e la presenza di un a capo finale sopravvivono tutti.
- **È lo stesso documento.** Passa e ripassa liberamente; il sorgente è il testo stesso dell'editor, non una copia da dover unire.
- **La barra degli strumenti di formattazione non è disponibile** mentre è aperta, perché la maggior parte di quei pulsanti inserisce costrutti dell'editor che hanno senso solo sul lato renderizzato. Torna quando chiudi la vista.
- **.txt e .json** si aprono qui direttamente in vista sorgente: non c'è niente da renderizzare, quindi la sorgente _è_ il documento.
- **A capo automatico**: l'intestazione della vista sorgente ha un interruttore **A capo automatico** per far rientrare le righe lunghe nel riquadro invece di scorrere in orizzontale. È disattivato di default affinché il Markdown con interruzioni manuali, le tabelle e il codice mantengano il proprio layout; la scelta viene ricordata in `markdown-settings.json` e attivarlo cambia solo la visualizzazione del testo — il salvataggio scrive comunque le interruzioni di riga proprie del file.
