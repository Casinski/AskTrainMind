# AskTrainMind — DB Flotte ETR1000

AskTrainMind tiene allineati il **DB Flotte ETR1000** (file Excel), i **documenti FRS** (PDF) di ogni configurazione
del treno e la pagina web **`DBFlotte1000.html`**, con un'**AI** locale che compila «Funzioni AI», confronta i
requisiti fra configurazioni e risponde alle domande tecniche.

## Quale documento leggere

| Sei… | Vuoi… | Leggi |
|---|---|---|
| chi aggiorna il DB Flotte | sapere quale voce usare (AGGIORNAMENTO, PRIMO UTILIZZO, Excel già completo) e cosa succede in ogni step | **[USER.md](USER.md)** · guida visiva **[GUIDA_AGGIORNAMENTO.html](GUIDA_AGGIORNAMENTO.html)** |
| chi consulta la pagina | aprire `DBFlotte1000.html` dalla cartella sincronizzata o da SharePoint, usare Esplora, i PDF affiancati e Chiedi | **[guide/PAGINA_WEB.md](guide/PAGINA_WEB.md)** |
| developer | installare, usare il menu e le opzioni 1-18, configurare `config.py` | **[guide/DEVELOPER.md](guide/DEVELOPER.md)** |
| curioso dell'AI | capire come ragiona e si addestra l'AI e come si calcolano MATCHED e % SIMILARITY | **[guide/AI_E_MATCH.md](guide/AI_E_MATCH.md)** |

## La cartella sincronizzata DB_ETR1000

```
DB_ETR1000/                                   (SharePoint, sincronizzata con OneDrive su Windows)
├── DB Flotte ETR1000 Ver_x.y.xlsx            ← il file Excel completamente aggiornato
├── MemoryDBFlotte1000.html                   ← stato della documentazione di quel file Excel
├── DBFlotte1000.html                         ← la pagina: sempre la stessa, non va ricopiata
└── DOC_FLOTTE/<configurazione>/CONFIG/<FRS|FS|FPD|…>/<Codice>.pdf
```

A ogni aggiornamento in `DB_ETR1000` cambiano solo il file Excel, `MemoryDBFlotte1000.html` (scritto lì dal
programma) e i PDF di `DOC_FLOTTE`. La pagina legge a ogni apertura il file Excel della sua cartella e mostra i
PDF affiancati, sia dalla cartella sincronizzata su Windows sia da SharePoint.

## Avvio rapido

1. Installa Python 3.10+ e i pacchetti: `python -m pip install -r requirements.txt`; per l'AI avvia
   [Ollama](https://ollama.com) con il modello indicato in `config.py`.
2. In `config.py` imposta `ONEDRIVE_DOCS_ROOT` (cartella `DOC_FLOTTE`) e, se diversa dalla cartella che la
   contiene, `DB_ETR1000_DIR`.
3. Apri **`AVVIA_DEVELOPER.bat`** e scegli la tua situazione:
   - **A** AGGIORNA — CONFIG aggiornato, Funzioni AI e Requisiti dei documenti precedenti, c'è la memoria precedente;
   - **P** PRIMO UTILIZZO — nessuna memoria né pagina: compilazione completa, memoria e pagina;
   - **C** Excel già completo — crea solo memoria e pagina.

   Se una voce si interrompe, rilanciala con gli stessi file: riprende da dove si era fermata.

## Struttura della repo

| Percorso | Contenuto |
|---|---|
| `asktrainmind_dev.py`, `AVVIA_DEVELOPER.bat` | menu del developer |
| `opzione0.py`, `aggiorna_state.py` | voci A / P / C / D / W e punto di ripresa |
| `funzioni_ai_filter.py` e moduli collegati | opzioni 1-5 (Funzioni AI, indice, Rif. Pagina, requisiti) |
| `config_db.py`, `memory_page.py`, `web_data.py` | memoria del foglio CONFIG, `MemoryDBFlotte1000.html`, dati della pagina |
| `webapp/` | pagina web (`DBFlotte1000.html`) e anteprima developer |
| `knowledge/` | conoscenza appresa dall'AI |
| `tools/` | script diagnostici (indici PDF, requisiti, Rif. Pagina) |
| `guide/` | guide per tipo di lettore |

Le cartelle generate dai programmi (`db_config/`, `dist/`, `User/`, `RESULTS/`, `_OLD/`, `DB_FLOTTE HISTORY OPZ. 0/`)
non fanno parte della repo.
