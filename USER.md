# DB Flotte ETR1000 — PRIMO UTILIZZO e AGGIORNAMENTO

Guida per chi mantiene il **DB Flotte ETR1000** e la pagina web **`DBFlotte1000.html`** nella cartella
SharePoint sincronizzata con OneDrive (`DB_ETR1000`).

> 📘 **Guida visiva: [GUIDA_AGGIORNAMENTO.html](GUIDA_AGGIORNAMENTO.html)** (anche in PDF:
> [GUIDA_AGGIORNAMENTO.pdf](GUIDA_AGGIORNAMENTO.pdf); dal menu: voce **G**). Mostra con un diagramma quale
> voce usare in ogni situazione.

Le voci si scelgono in **`AVVIA_DEVELOPER.bat`**, sezione «AGGIORNAMENTO DB FLOTTE — scegli la tua
situazione». Ti servono **solo quattro voci**:

| Voce | Quando | Che cosa fa |
|---|---|---|
| **A** AGGIORNA | Hai cambiato **Codice o Rev** nel foglio CONFIG e i PDF in `DOC_FLOTTE` | Aggiorna Funzioni AI e Requisiti **solo dei documenti cambiati**, salva la memoria (`MemoryDBFlotte1000.html`), scrive i dati della pagina nel file Excel e propone di copiare i file nella cartella sincronizzata |
| **P** PRIMO UTILIZZO | File Excel nuovo, Funzioni AI e Requisiti mai compilati | Analisi completa (ex voce 1) + memoria + dati della pagina + `DBFlotte1000.html` |
| **D** DATI PAGINA | Hai modificato a mano Funzioni o Requisiti, il file Excel era aperto alla fine della voce A, o il calcolo dei dati si è interrotto | Riscrive solo i dati della pagina nel foglio nascosto `_ATM_WEB` |
| **W** PAGINA WEB | Hai perso `DBFlotte1000.html` | La ricrea (pochi secondi). Non contiene dati: **non si rigenera** per un aggiornamento |

Voci avanzate (singoli passi, non servono nell'uso normale): **1** analisi completa, **0C** salva il foglio
CONFIG attuale come memoria senza ricalcolare, **0M** ricrea solo `MemoryDBFlotte1000.html`. Le vecchie voci
**0**, **0D** e **0W** funzionano ancora e corrispondono ad **A**, **D** e **W**.

Il programma lavora **in locale**. All'inizio delle voci A, P e D chiede quale file Excel aggiornare (se nella
cartella ce n'è più d'uno) e ricorda la scelta (`EXCEL_PATH`).

## La cartella sincronizzata

```
DB_ETR1000/                                   (SharePoint, sincronizzata con OneDrive)
├── DBFlotte1000.html                         ← la pagina: si crea UNA SOLA VOLTA (voce P o W)
├── MemoryDBFlotte1000.html                   ← memoria del foglio CONFIG, solo testo (voce A, P)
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

I dati calcolati dal programma (Esplora, Chiedi, indice dei PDF, conoscenza dell'AI) sono scritti nel foglio
nascosto `_ATM_WEB` del file Excel dalle voci **A**, **P** e **D**. Non eliminare questo foglio.

**`MemoryDBFlotte1000.html`** è solo testo: è la copia del foglio **CONFIG** (DOC ID, tipo, descrizione e,
per ogni configurazione, Codice e Rev) all'ultimo aggiornamento completato di Funzioni e Requisiti. È il
«prima» con cui la voce **A** confronta il foglio CONFIG: solo i documenti con Codice o Rev diversi vengono
rielaborati.

---

## 1. AGGIORNAMENTO (voce A)

Ogni volta che cambiano dei documenti (nuovo Codice o nuova Rev nel foglio CONFIG). La pagina
`DBFlotte1000.html` **non si rigenera**.

1. **Copia in locale** il file Excel dalla cartella sincronizzata (anche con un nome nuovo, es. `Ver_2.3`).
2. Aggiorna il foglio **CONFIG**: Codice e Rev dei documenti cambiati. **Chiudi** il file Excel.
3. Aggiorna i PDF nella cartella sincronizzata, in `DOC_FLOTTE/<configurazione>/CONFIG/<tipo>/`.
4. Con Ollama acceso esegui la **voce A**:
   - scegli il file Excel da aggiornare;
   - controlla il **riferimento** mostrato (data dell'ultimo aggiornamento) e l'**elenco dei documenti
     cambiati**: **S** per procedere, **E** per scegliere un altro riferimento (un file Excel precedente,
     es. in `DB_FLOTTE HISTORY OPZ. 0/` o `_OLD/`), **q** per uscire;
   - segui le istruzioni in **giallo** (pagine da inserire nel file Excel, anomalie);
   - alla domanda «Copio questi file nella cartella sincronizzata?» rispondi **S**.
5. Nella cartella sincronizzata sposta altrove il file Excel **vecchio** (con due file la pagina chiede quale
   aprire).
6. Apri `DBFlotte1000.html`: mostra i dati del nuovo file Excel e i PDF aggiornati.

Se la voce A si interrompe prima della fine la memoria resta quella di prima: **rilancia la voce A** e gli
stessi documenti vengono rielaborati. Se si interrompe solo durante i dati della pagina, esegui la **voce D**.

> ⚠️ Non usare la voce avanzata **0C** dopo aver modificato il foglio CONFIG e prima della voce A: la memoria
> diventerebbe il CONFIG nuovo e la voce A non troverebbe più i documenti cambiati (il programma avvisa). Se
> è già successo, nella voce A rispondi **E** e scegli il file Excel precedente.

## 2. PRIMO UTILIZZO (voce P)

Si parte da un file Excel nuovo, con i fogli «Funzioni AI» e «Requisiti» mai compilati.

1. **Copia in locale** il file Excel e compila il foglio **CONFIG**: Codice e Rev dei documenti di ogni
   configurazione.
2. **Voce P**: scegli il file Excel; il programma compila Funzioni AI e Requisiti, salva la memoria, scrive i
   dati della pagina e crea `DBFlotte1000.html`. Alla fine propone di copiare file Excel,
   `MemoryDBFlotte1000.html` e `DBFlotte1000.html` nella cartella sincronizzata (**S**).
3. Carica i PDF in `DOC_FLOTTE/<configurazione>/CONFIG/<tipo>/<Codice>.pdf`.
4. Apri `DBFlotte1000.html` con un doppio clic. La prima volta scegli la cartella **`DB_ETR1000`** e conferma
   con *Visualizza file*. Edge e Chrome se la ricordano. La pagina elenca i PDF indicati nel file Excel che
   non trovano posto in `DOC_FLOTTE`.

## Caso: file Excel già aggiornato (CONFIG, Funzioni e Requisiti) ma senza memoria

Esegui la **voce A**: se non trova la memoria chiede **E** (indica il file Excel precedente) o **G** (Funzioni
e Requisiti sono già aggiornati: salva solo la memoria e i dati della pagina). Se manca anche la pagina,
la voce **W** la ricrea.

## Riprendere un calcolo interrotto

Rilancia la stessa voce (**A**, oppure **D** se la memoria era già stata salvata): le spiegazioni dell'AI già
calcolate sono salvate man mano in `%LOCALAPPDATA%\FunzioniAI\req_concept_cache.json` e il calcolo riparte
dalle mancanti.

## Problemi

| Messaggio | Cosa fare |
|---|---|
| Voce A: «Nessun documento cambiato» ma hai modificato il foglio CONFIG | Rispondi **E** e scegli il file Excel precedente (in `DB_FLOTTE HISTORY OPZ. 0/` o `_OLD/`) |
| «Dati della pagina web NON scritti nel file Excel» | Chiudi il file in Excel ed esegui la voce **D** |
| «Il file … non contiene ancora i dati della pagina web» | Esegui la voce **D** (o **P** se Funzioni e Requisiti sono vuoti) e ricopia il file Excel |
| Avviso giallo «il file … è stato modificato dopo l'ultimo aggiornamento dei dati» | Voce **A** se hai cambiato il foglio CONFIG, altrimenti voce **D**; poi ricopia il file Excel |
| «Analisi AI non avviabile: Ollama non raggiungibile» | Avvia Ollama e rilancia la voce **A** |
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
