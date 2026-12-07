# DB Flotte ETR1000 — PRIMO UTILIZZO e AGGIORNAMENTO

Guida per chi mantiene il **DB Flotte ETR1000** e la pagina web **`DBFlotte1000.html`** nella cartella
SharePoint sincronizzata con OneDrive (`DB_ETR1000`).

Le voci del menu (0, 0C, 0W, 0M, 0D, 1) si scelgono in **`AVVIA_DEVELOPER.bat`**, sezione
«AGGIORNAMENTO DB FLOTTE». Si eseguono **in locale**, sulla copia del file Excel indicata in `config.py`
(`EXCEL_PATH`).

## La cartella sincronizzata

```
DB_ETR1000/                                   (SharePoint, sincronizzata con OneDrive)
├── DBFlotte1000.html                         ← la pagina: si crea UNA SOLA VOLTA (voce 0W)
├── MemoryDBFlotte1000.html                   ← memoria del foglio CONFIG, solo testo (voce 0C, 0M, fine voce 0)
├── DB Flotte ETR1000 Ver_x.y.xlsx            ← il file Excel (fogli CONFIG, Funzioni, Requisiti)
└── DOC_FLOTTE/
    └── <configurazione>/CONFIG/<tipo>/<Codice>.pdf
```

**Non serve nessun'altra cartella.**

La pagina **non contiene dati**: a ogni apertura legge il **file Excel della sua cartella** e i **PDF di
`DOC_FLOTTE`**. Se ci sono più file Excel, chiede quale aprire. Per questo **non va rigenerata** quando:

- un PDF viene **aggiornato**: stesso nome, contenuto nuovo, visibile subito;
- un PDF viene **eliminato**: la pagina indica che manca e offre il link 🌐 SharePoint;
- un PDF viene **aggiunto** e richiamato nel file Excel.

I dati calcolati dal programma (Esplora, Chiedi, indice dei PDF, conoscenza dell'AI) vengono scritti nel
foglio nascosto `_ATM_WEB` del file Excel dalla voce **0C** (o **0D**). Non eliminare questo foglio.

**`MemoryDBFlotte1000.html`** è solo testo: è la copia del foglio **CONFIG** (DOC ID, tipo, descrizione e,
per ogni configurazione, Codice e Rev) all'ultimo aggiornamento completato di Funzioni e Requisiti. Non
contiene riferimenti ai PDF. La voce **0** confronta il foglio CONFIG aggiornato con questa memoria: solo i
documenti con Codice o Rev diversi vengono rielaborati.

## Le voci del menu

| Voce | Che cosa fa | Modifica il file Excel? |
|---|---|---|
| **1** | Analisi completa: compila i fogli «Funzioni AI» e «Requisiti» | sì |
| **0** | OPZIONE 0 TOTAL: confronta il foglio CONFIG con `MemoryDBFlotte1000.html`, aggiorna Funzioni e Requisiti **solo dei documenti cambiati** e riscrive la memoria | sì |
| **0C** | Salva la memoria del foglio CONFIG, crea **`MemoryDBFlotte1000.html`** e scrive i **dati della pagina** nel file Excel | solo il foglio nascosto `_ATM_WEB` |
| **0W** | Crea **solo `DBFlotte1000.html`** (pochi secondi), **una sola volta** | no |
| **0M** | Crea **solo `MemoryDBFlotte1000.html`** dalla memoria salvata | no |
| **0D** | Scrive **solo i dati della pagina** nel file Excel (dopo la voce 0, se alla fine della voce 0C il file era aperto in Excel, o per riprendere un calcolo interrotto) | solo il foglio nascosto `_ATM_WEB` |

I file creati sono in `dist/<AAAA-MM-GG>/`. Una copia di `MemoryDBFlotte1000.html` è anche in `db_config/`.
Ogni voce mostra la **percentuale di avanzamento** e il tempo stimato al termine (`[ 37%] … restano ~12 min`).
Alla fine delle voci 0C e 0D, se la cartella sincronizzata è presente sul computer, il programma propone di
copiarvi il file Excel e `MemoryDBFlotte1000.html` (risposta **S**).

---

## 1. PRIMO UTILIZZO

Si parte da un file Excel nuovo, con i fogli «Funzioni AI» e «Requisiti» mai compilati.

1. **Copia in locale** il file Excel (il percorso di `EXCEL_PATH` in `config.py`) e compila il foglio
   **CONFIG**: Codice e Rev dei documenti di ogni configurazione.
2. **Voce 1**: compila i fogli «Funzioni AI» e «Requisiti».
3. **Voce 0C**: salva la memoria del foglio CONFIG (il riferimento per i prossimi aggiornamenti), crea
   `MemoryDBFlotte1000.html` e scrive nel file Excel i dati della pagina.
   - Se il file Excel era aperto in Excel, chiudilo ed esegui la **voce 0D**.
4. **Voce 0W**: crea `DBFlotte1000.html`. Si esegue **una sola volta**.
5. Copia nella cartella sincronizzata `DB_ETR1000`:
   - il file Excel;
   - `dist/<data>/MemoryDBFlotte1000.html`;
   - `dist/<data>/DBFlotte1000.html`;
   - i PDF in `DOC_FLOTTE/<configurazione>/CONFIG/<tipo>/<Codice>.pdf`.
6. Apri `DBFlotte1000.html` con un doppio clic. La prima volta scegli la cartella **`DB_ETR1000`** e conferma
   con *Visualizza file*. Edge e Chrome se la ricordano. La pagina elenca i PDF indicati nel file Excel che
   non trovano posto in `DOC_FLOTTE`.

## 2. AGGIORNAMENTO

Ogni volta che cambiano dei documenti (nuovo Codice o nuova Rev nel foglio CONFIG). La pagina
`DBFlotte1000.html` **non si rigenera** (niente voce 0W).

1. **Copia in locale** il file Excel dalla cartella sincronizzata (sul percorso di `EXCEL_PATH`).
2. Aggiorna il foglio **CONFIG**: Codice e Rev dei documenti cambiati.
3. Aggiorna i documenti nella cartella sincronizzata, in `DOC_FLOTTE/<configurazione>/CONFIG/<tipo>/`:
   - carica i PDF nuovi o aggiornati;
   - elimina quelli tolti.
4. **Voce 0** (OPZIONE 0 TOTAL): confronta il foglio CONFIG con `MemoryDBFlotte1000.html` (l'ultimo
   aggiornamento) e ricalcola Funzioni e Requisiti **solo dei documenti cambiati**. Segui le istruzioni in
   **giallo**. Se termina con successo, riscrive la memoria e `MemoryDBFlotte1000.html` con il nuovo foglio
   CONFIG; se viene interrotta la memoria resta quella di prima e si riparte con la voce 0.
5. **Voce 0D**: scrive nel file Excel i dati aggiornati della pagina. L'AI calcola solo le spiegazioni nuove
   (quelle dei documenti non cambiati sono in cache).
6. Copia nella cartella sincronizzata `DB_ETR1000`:
   - il **file Excel**, anche con un nome nuovo (es. `Ver_2.3`). Se lasci anche il vecchio, la pagina chiede
     quale aprire: conviene spostare il vecchio altrove;
   - `dist/<data>/MemoryDBFlotte1000.html`, sostituendo il precedente.
7. Apri `DBFlotte1000.html`: mostra i dati del nuovo file Excel e i PDF aggiornati.

## Caso: file Excel già aggiornato (CONFIG, Funzioni e Requisiti) ma senza memoria né pagina

1. **Voce 0C**: salva come memoria il foglio CONFIG attuale, crea `MemoryDBFlotte1000.html` e scrive nel file
   Excel i dati della pagina. Le spiegazioni AI delle differenze fra requisiti già scritte nel foglio
   Requisiti dalla voce 1 / 0 vengono riusate.
2. **Voce 0W**: crea `DBFlotte1000.html` (una sola volta, pochi secondi).
3. Copia il file Excel, `MemoryDBFlotte1000.html` e `DBFlotte1000.html` nella cartella sincronizzata.

## Riprendere un calcolo interrotto

Se il prompt si chiude durante la voce **0C** o **0D**, **rilancia la stessa voce** (0D se la memoria era già
stata salvata): le spiegazioni dell'AI già calcolate sono salvate man mano in
`%LOCALAPPDATA%\FunzioniAI\req_concept_cache.json` e il calcolo riparte dalle mancanti. La voce **0W** dura
pochi secondi: basta rilanciarla.

## Problemi

| Messaggio | Cosa fare |
|---|---|
| «Il file … non contiene ancora i dati della pagina web» | Esegui la voce **0C** (oppure **0D**) e ricopia il file Excel |
| Avviso giallo «il file … è stato modificato dopo l'ultimo aggiornamento dei dati» | Il file Excel è stato cambiato a mano: esegui la voce **0C** (oppure **0D**) e ricopialo |
| «Il PDF non è nella cartella DOC_FLOTTE» | Carica il PDF nel percorso indicato dalla pagina (`DOC_FLOTTE/<configurazione>/CONFIG/<tipo>/<Codice>.pdf`) |
| Il PDF resta grigio (anteprima di SharePoint nel browser) | Premi **📄 PDF: browser** per passare al visualizzatore integrato, oppure apri la pagina con un doppio clic dalla cartella sincronizzata |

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
