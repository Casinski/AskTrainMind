# DB Flotte ETR1000 — le tre fasi: AGGIORNAMENTO, PRIMO UTILIZZO, Excel già completo

Guida per chi mantiene il **DB Flotte ETR1000** e la pagina web **`DBFlotte1000.html`** nella cartella
SharePoint sincronizzata con OneDrive (**`DB_ETR1000`**).

> 📘 **Guida visiva: [GUIDA_AGGIORNAMENTO.html](GUIDA_AGGIORNAMENTO.html)** (dal menu: voce **G**).
> Come si usa la pagina: [guide/PAGINA_WEB.md](guide/PAGINA_WEB.md).

Le voci si scelgono in **`AVVIA_DEVELOPER.bat`**, sezione «AGGIORNAMENTO DB FLOTTE — scegli la tua situazione».

| Voce | La tua situazione | Che cosa fa |
|---|---|---|
| **A** AGGIORNA | Foglio CONFIG aggiornato, Funzioni AI e Requisiti ancora dei documenti **precedenti**, hai `MemoryDBFlotte1000.html` (o il file Excel) precedente | Rielabora **solo gli FRS cambiati** (Codice e/o Rev), scrive il nuovo `MemoryDBFlotte1000.html`; la pagina solo se la chiedi |
| **P** PRIMO UTILIZZO | Foglio CONFIG aggiornato, **mancano** `MemoryDBFlotte1000.html` e `DBFlotte1000.html` | Compilazione completa con il tuo controllo dei Rif. Pagina, poi crea **sempre** memoria e pagina |
| **C** EXCEL COMPLETO | File Excel già completo (CONFIG, Funzioni AI e Requisiti), **mancano** memoria e pagina | Crea `MemoryDBFlotte1000.html`, i dati della pagina e `DBFlotte1000.html` se manca |
| **D** DATI PAGINA | Hai corretto a mano Funzioni o Requisiti, o il file Excel era aperto a fine voce | Riscrive solo i dati della pagina nel file Excel |
| **W** PAGINA WEB | Hai perso `DBFlotte1000.html` | La ricrea in DB_ETR1000 (non contiene dati) |

Voci avanzate (non servono nell'uso normale): **1** analisi completa, **0C** salva il foglio CONFIG attuale come
memoria senza ricalcolare, **0M** ricrea solo `MemoryDBFlotte1000.html`.

## La cartella sincronizzata DB_ETR1000

```
DB_ETR1000/                                   (SharePoint, sincronizzata con OneDrive su Windows)
├── DB Flotte ETR1000 Ver_x.y.xlsx            ← il file Excel completamente aggiornato (uno solo)
├── MemoryDBFlotte1000.html                   ← stato della documentazione del file Excel (voci A, P, C)
├── DBFlotte1000.html                         ← la pagina: sempre la stessa, creata al PRIMO UTILIZZO
└── DOC_FLOTTE/
    └── <configurazione>/CONFIG/<FRS|FS|FPD|…>/<Codice>.pdf
```

- A ogni aggiornamento metti in DB_ETR1000 il **file Excel aggiornato** e il suo **`MemoryDBFlotte1000.html`**
  (il programma lo scrive già lì) e aggiorna i PDF di `DOC_FLOTTE`.
- **`DBFlotte1000.html` resta sempre quella**: non contiene dati, a ogni apertura legge il file Excel della sua
  cartella e mostra i PDF di `DOC_FLOTTE` **affiancati** ai dati, sia aperta dalla cartella sincronizzata su
  Windows sia da SharePoint. Non va copiata né rigenerata a ogni aggiornamento.
- **`MemoryDBFlotte1000.html`** è la copia del foglio CONFIG (DOC ID, tipo, Codice e Rev per configurazione)
  con cui sono stati generati Funzioni AI e Requisiti: è lo «stato precedente» del prossimo aggiornamento.
- La cartella è `DB_ETR1000_DIR` in `config.py` (di default quella che contiene `ONEDRIVE_DOCS_ROOT`, cioè
  `DOC_FLOTTE`). Se su questo computer non esiste, memoria e pagina vengono scritte in `dist/<data>/`: copiale a mano.

---

## 1. FASE DI AGGIORNAMENTO (voce A)

Hai aggiornato Codice/Rev nel foglio CONFIG e i PDF, ma Funzioni AI e Requisiti sono ancora quelli dei
documenti precedenti. Chiudi il file Excel, accendi Ollama ed esegui la **voce A**:

1. **Stato precedente** — il programma propone l'ultimo `MemoryDBFlotte1000.html` trovato (DB_ETR1000,
   cartella del file Excel, `db_config/`). **S** lo usa, **E** ti fa scegliere un altro
   `MemoryDBFlotte1000.html` o il **file Excel precedente** (ne legge il foglio CONFIG).
2. **File Excel aggiornato** — scegli il file con il foglio CONFIG aggiornato. ⚠ Il foglio CONFIG aggiornato
   deve essere associato ai **PDF aggiornati** in `DB_ETR1000/DOC_FLOTTE`.
3. **FRS aggiornati** — elenco dei documenti con Codice e/o Rev cambiati e dei PDF mancanti (**R** ricontrolla
   dopo averli copiati, **E** cambia stato precedente, **S** procede).
4. **Funzioni nell'indice** — per ogni FRS aggiornato il programma legge l'indice del PDF e mostra le funzioni:
   ✔ già nel foglio Funzioni, ✚ nuove (si aggiungono con la voce 2), ✖ del foglio ma non trovate nell'indice.
5. **Funzioni presenti nel foglio**, per la configurazione del documento (es. `VZI_Base`):
   - 5.1 vengono eliminati Rif. Pagina, «Funzioni AI» e le righe dei Requisiti del documento precedente;
   - 5.2 viene calcolato il **nuovo Rif. Pagina**, scritto nel file e mostrato. **Pausa: hai il pieno
     controllo del file Excel** e il programma non sovrascrive quello che scrivi. Puoi correggere un Rif. Pagina,
     scrivere tu «Funzioni AI» (es. *Funzione non presente*, *Documento illeggibile*: la funzione non viene
     analizzata), lasciare vuoto il Rif. Pagina (→ FUNZIONE NON PRESENTE), togliere il link (→ LINK DOCUMENTALE
     NON INSERITO). Quando hai finito salva, chiudi e rispondi **S**;
   - 5.3 il programma legge le tue variazioni e mostra cosa analizzerà: solo le funzioni con link, Rif. Pagina
     numerico e «Funzioni AI» **vuoto**;
   - 5.4 per queste viene compilato «Funzioni AI» e vengono estratti i requisiti del documento nuovo e confrontati con
     le altre configurazioni: **nuovo requisito** → scritto e confrontato; **requisito sparito** → eliminato;
     **requisito ancora presente** → Description aggiornata e match ricalcolato. Nel foglio Requisiti restano
     solo righe del documento nuovo. La console mostra il confronto prima → ora.
6. **Memoria** — viene scritto il nuovo `MemoryDBFlotte1000.html` in DB_ETR1000 e i dati della pagina nel file Excel.
7. **Pagina** — `DBFlotte1000.html` viene ricreata **solo se lo chiedi** (di solito non serve).

Alla fine nella cartella DB_ETR1000 deve restare un solo file Excel (quello aggiornato).

## 2. FASE DI PRIMO UTILIZZO (voce P)

Foglio CONFIG aggiornato, ma non hai `MemoryDBFlotte1000.html` né `DBFlotte1000.html`: non c'è uno stato
precedente e tutto viene compilato con la logica standard.

1. Scegli il file Excel (i PDF devono essere già in `DOC_FLOTTE`).
2. Il programma calcola il Rif. Pagina di tutte le funzioni (come la voce 3).
3. **Controlla sempre i riferimenti di pagina**: il programma elenca quelli vuoti o non numerici; correggi
   nel file Excel anche quelli sbagliati. Puoi anche scrivere tu «Funzioni AI» (es. *Funzione non presente*)
   o togliere link: quando hai finito salva, chiudi e rispondi **S**.
4. Compilazione di «Funzioni AI» e del foglio «Requisiti» (come la voce 1; Invio = parametri proposti). Alla
   domanda sulle celle già compilate il valore proposto è **N**: le celle che hai scritto non vengono toccate.
5. Vengono creati **sempre** `MemoryDBFlotte1000.html`, i dati della pagina e **`DBFlotte1000.html`** in DB_ETR1000.

La prima volta che apri `DBFlotte1000.html` con un doppio clic scegli la cartella **`DB_ETR1000`** e conferma
con *Visualizza file* (Edge e Chrome se la ricordano).

## 3. FILE EXCEL GIÀ COMPLETO, senza memoria e pagina (voce C)

CONFIG, Funzioni AI e Requisiti sono già aggiornati ma mancano `MemoryDBFlotte1000.html` e `DBFlotte1000.html`:
la **voce C** chiede il file Excel, crea la memoria per i prossimi aggiornamenti e i dati della pagina, e crea
`DBFlotte1000.html` se non c'è. Funzioni e Requisiti non vengono modificati.

## Interruzioni: riprendere da dove ti eri fermato

Se interrompi la voce **A** o **P** (q, Ctrl+C, finestra chiusa, Ollama spento) i passi completati restano
salvati nel punto di ripresa (`db_config/aggiorna_state.json`). Rilancia la **stessa voce** indicando gli
**stessi file** (stesso stato precedente e stesso file Excel): il programma chiede se riprendere e salta gli
step già fatti — pulizia, Rif. Pagina già calcolati e controllati (le tue correzioni restano), Funzioni AI già
compilate. `MemoryDBFlotte1000.html` viene scritto solo alla fine, quindi lo stato precedente non cambia finché
la voce non è completata. `DBFlotte1000.html` non viene rigenerata: la creazione è forzata solo dalla voce **P**.

Se si interrompe solo la scrittura dei dati della pagina, esegui la **voce D**.

## Problemi

| Messaggio | Cosa fare |
|---|---|
| Voce A: «Nessun documento cambiato» ma hai modificato il foglio CONFIG | Allo step 3 rispondi **E** e scegli il `MemoryDBFlotte1000.html` o il file Excel precedente giusto |
| Voce A: «FRS aggiornati non hanno ancora il PDF» | Copia i PDF in `DOC_FLOTTE/<configurazione>/CONFIG/<tipo>/` e rispondi **R** |
| «Dati della pagina web NON scritti nel file Excel» | Chiudi il file in Excel ed esegui la voce **D** |
| «Il file … non contiene ancora i dati della pagina web» | Esegui la voce **C** (o **P** se Funzioni e Requisiti sono vuoti) |
| Avviso giallo «il file … è stato modificato dopo l'ultimo aggiornamento dei dati» | Voce **A** se hai cambiato il foglio CONFIG, altrimenti voce **D** |
| «Analisi AI non avviabile: Ollama non raggiungibile» | Avvia Ollama e rilancia la stessa voce con gli stessi file: riprende dallo step interrotto |
| «Il PDF non è nella cartella DOC_FLOTTE» | Carica il PDF nel percorso indicato dalla pagina (`DOC_FLOTTE/<configurazione>/CONFIG/<tipo>/<Codice>.pdf`) |
| Il PDF resta grigio (anteprima di SharePoint nel browser) | Premi il pulsante **📄 PDF** in alto per cambiare visualizzatore (integrato ↔ browser), oppure apri la pagina con un doppio clic dalla cartella sincronizzata |

## Velocità

- **Spiegazioni delle differenze fra requisiti.** Sono l'unica parte dei dati della pagina che usa l'AI. Il
  programma prima individua quelle mancanti, poi le calcola **in parallelo** (`LLM_PARALLEL_WORKERS` in
  `config.py`) salvandole man mano; quelle già scritte nel foglio Requisiti e quelle calcolate per altre
  configurazioni con gli stessi testi vengono riusate. Il resto (Esplora, indice dei PDF) richiede pochi minuti.

- **Risposte dell'AI.** Le risposte del modello (richieste POST a Ollama) vengono salvate in
  `%LOCALAPPDATA%\FunzioniAI\llm_prompt_cache.json`. Un documento invariato non viene richiesto di nuovo al
  modello. Un documento aggiornato cambia il testo e viene rianalizzato.
- **Testo dei PDF.** Il testo dei PDF letto per i dati della pagina viene salvato in
  `%LOCALAPPDATA%\FunzioniAI\pdf_text_cache\`. Un PDF viene riletto solo se cambiano la sua dimensione o la
  sua data di modifica.
- **Ripartire da zero.** Cancella questi file. Per disattivare la cache delle risposte metti
  `LLM_DISK_CACHE = False` in `config.py`.
