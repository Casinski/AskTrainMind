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
├── MemoryDBFlotte1000.html                   ← memoria del foglio CONFIG e PDF attesi (voce 0C o 0M)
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
foglio nascosto `_ATM_WEB` del file Excel dalla voce **0C**. Non eliminare questo foglio.

## Le voci del menu

| Voce | Che cosa fa | Modifica il file Excel? |
|---|---|---|
| **1** | Analisi completa: compila i fogli «Funzioni AI» e «Requisiti» | sì |
| **0** | OPZIONE 0 TOTAL: aggiorna il file Excel con le differenze fra il foglio CONFIG e la memoria salvata | sì |
| **0C** | Salva la memoria del foglio CONFIG, crea **`MemoryDBFlotte1000.html`** e scrive i **dati della pagina** nel file Excel | solo il foglio nascosto `_ATM_WEB` |
| **0W** | Crea **solo `DBFlotte1000.html`** (pochi secondi), **una sola volta** | no |
| **0M** | Crea **solo `MemoryDBFlotte1000.html`** dalla memoria salvata | no |
| **0D** | Scrive **solo i dati della pagina** nel file Excel (se alla fine della voce 0C il file era aperto in Excel) | solo il foglio nascosto `_ATM_WEB` |

I file creati sono in `dist/<AAAA-MM-GG>/`. Una copia di `MemoryDBFlotte1000.html` è anche in `db_config/`.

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
   - i PDF in `DOC_FLOTTE/<configurazione>/CONFIG/<tipo>/`. Il percorso esatto di ogni PDF è indicato in
     `MemoryDBFlotte1000.html`.
6. Apri `DBFlotte1000.html` con un doppio clic. La prima volta scegli la cartella **`DB_ETR1000`** e conferma
   con *Visualizza file*. Edge e Chrome se la ricordano.
7. Apri `MemoryDBFlotte1000.html` e premi **🔍 Verifica la cartella**: controlla che tutti i PDF attesi siano
   presenti in `DOC_FLOTTE`.

## 2. AGGIORNAMENTO

Ogni volta che cambiano dei documenti (nuovo Codice o nuova Rev nel foglio CONFIG). La pagina
`DBFlotte1000.html` **non si rigenera** (niente voce 0W).

1. **Copia in locale** il file Excel dalla cartella sincronizzata (sul percorso di `EXCEL_PATH`).
2. Aggiorna il foglio **CONFIG**: Codice e Rev dei documenti cambiati.
3. Aggiorna i documenti nella cartella sincronizzata, in `DOC_FLOTTE/<configurazione>/CONFIG/<tipo>/`:
   - carica i PDF nuovi o aggiornati;
   - elimina quelli tolti.
4. **Voce 0** (OPZIONE 0 TOTAL): confronta il foglio CONFIG con la memoria salvata e aggiorna il file Excel
   solo per i documenti cambiati. Segui le istruzioni in **giallo**.
5. **Voce 0C**: salva la nuova memoria, crea il nuovo `MemoryDBFlotte1000.html` e scrive nel file Excel i
   dati aggiornati della pagina.
   - Se il file Excel era aperto in Excel, chiudilo ed esegui la **voce 0D**.
6. Copia nella cartella sincronizzata `DB_ETR1000`:
   - il **file Excel**, anche con un nome nuovo (es. `Ver_2.3`). Se lasci anche il vecchio, la pagina chiede
     quale aprire: conviene spostare il vecchio altrove;
   - `dist/<data>/MemoryDBFlotte1000.html`, sostituendo il precedente.
7. Apri `DBFlotte1000.html`: mostra i dati del nuovo file Excel e i PDF aggiornati.

## Problemi

| Messaggio | Cosa fare |
|---|---|
| «Il file … non contiene ancora i dati della pagina web» | Esegui la voce **0C** (oppure **0D**) e ricopia il file Excel |
| Avviso giallo «il file … è stato modificato dopo l'ultimo aggiornamento dei dati» | Il file Excel è stato cambiato a mano: esegui la voce **0C** (oppure **0D**) e ricopialo |
| «Il PDF non è nella cartella DOC_FLOTTE» | Carica il PDF nel percorso indicato (vedi `MemoryDBFlotte1000.html` → 🔍 *Verifica la cartella*) |
| Il PDF resta grigio (anteprima di SharePoint nel browser) | Premi **📄 PDF: browser** per passare al visualizzatore integrato, oppure apri la pagina con un doppio clic dalla cartella sincronizzata |

## Velocità

- **Risposte dell'AI.** Le risposte del modello (richieste POST a Ollama) vengono salvate in
  `%LOCALAPPDATA%\FunzioniAI\llm_prompt_cache.json`. Un documento invariato non viene richiesto di nuovo al
  modello. Un documento aggiornato cambia il testo e viene rianalizzato.
- **Testo dei PDF.** Il testo dei PDF letto per i dati della pagina viene salvato in
  `%LOCALAPPDATA%\FunzioniAI\pdf_text_cache\`. Un PDF viene riletto solo se cambiano la sua dimensione o la
  sua data di modifica.
- **Ripartire da zero.** Cancella questi file. Per disattivare la cache delle risposte metti
  `LLM_DISK_CACHE = False` in `config.py`.
