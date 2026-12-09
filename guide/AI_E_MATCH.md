# AI e confronto dei requisiti

> Per chi vuole capire come ragiona l'AI, come si addestra e come vengono calcolati MATCHED e % SIMILARITY.
> Torna al [README](../README.md).

## L'AI: come ragiona e come si addestra

Questa guida è per il **developer**. Spiega come l'AI di AskTrainMind acquisisce conoscenza tecnica ferroviaria, come le si risponde, come si corregge ciò che ha imparato e come la conoscenza arriva agli utenti.

> In breve: **AVVIA_DEVELOPER.bat** → **6** (leggi i documenti) → **7** (rispondi alle sue domande) oppure **15 → 16** (rispondi in blocco nel foglio Excel «questionAI») → **8** (insegna o correggi) → **10** (prova «Chiedi») → **13** (pubblica per gli utenti).

---

### 1. Come ragiona l'AI

L'AI non si limita a cercare la parola «DNRA» nel foglio Excel. Costruisce un **glossario tecnico di concetti**. Ogni concetto è una *scheda* con:

| Campo | Esempio per DNRA |
|---|---|
| **termine** e **alias** | DNRA · *Detection of Non-Rotating Axle*, asse bloccato |
| **categoria** | sottosistema, **loop**, funzione, sensore, centralina, relè, attuatore, componente, segnale, **configurazione**, concetto, sigla |
| **significato** | «Rilevamento degli assi non rotanti (asse bloccato) …» |
| **come funziona** (dettagli) | testo libero |
| **relazioni** | elementi del treno coinvolti, sensori, centraline, **valori di taratura / soglie**, **eventi TCMS**, concetti correlati |
| **fatti** (dipendono dalla categoria) | per una configurazione: costruttore, anno, treni, linee, baseline… |
| **per configurazione** | differenze per VZI_Base, VZ_FR, VZ_ES… |
| **stato** | `proposto` (ricavato dai documenti, da verificare) oppure `confermato` (validato da te) |
| **fonti** | documento e pagina da cui l'ha imparato |

Oltre al glossario l'AI conserva i **passaggi** dei documenti, cioè le frasi tecniche in cui compare un concetto, e li cita nelle risposte.

Quando non capisce qualcosa, **genera domande** per te, per esempio:

- *«Ho capito che «TCMS» significa: «Train Control and Management System». È corretto?»*
- *«Cos'è un «loop»?»* · *«Quali sensori sono coinvolti in DNRA?»* · *«Ci sono valori di taratura?»* · *«Il TCMS ha eventi per DNRA?»*
- *«VZI_Base: chi è il costruttore? Quando è stato costruito? Dove viaggiano i treni?»*
- *«Cos'è un pantografo?»*

Ogni risposta migliora la scheda e può generare nuove domande di approfondimento. L'apprendimento è **continuo**: puoi fermarlo e riprenderlo quando vuoi, e anche ciò che è già consolidato resta sempre modificabile.

---

### 2. Dove si trova la conoscenza (file modificabili)

Tutta la conoscenza è nella cartella **`knowledge/`**, in file JSON leggibili e modificabili anche a mano:

| File | Contenuto |
|---|---|
| `glossario.json` | le **schede dei concetti** (`terms`: chiave = termine in maiuscolo) — **il cuore dell'apprendimento** |
| `domande.json` | `pending` = domande in attesa · `ignored` = domande scartate · `ignored_terms` = termini da non considerare |
| `passaggi.json` | frasi dei documenti per ogni concetto (testo, documento, pagina) |
| `fonti.json` | documenti già letti (firma del file, ultima pagina letta, completato sì/no) |
| `questionari.json` | questionari «questionAI» caricati (stato, ID di ripresa, risposte già acquisite) |

Esempio di scheda in `glossario.json`:

```json
"DNRA": {
  "term": "DNRA",
  "aliases": ["Detection of Non-Rotating Axle", "asse bloccato"],
  "category": "funzione",
  "meaning": "Rilevamento degli assi non rotanti: …",
  "details": "Il loop DNRA confronta le velocità degli assi …",
  "relations": {
    "componenti": ["carrello", "assi"], "sensori": ["sensori di velocità asse"],
    "centraline": ["BCU"], "tarature": ["soglia di differenza di velocità …"],
    "eventi_tcms": ["CON_DNRA_Alarm"], "correlati": ["LOOP", "WSP"]
  },
  "facts": {}, "configs": {"VZ_FR": "…"},
  "answers": [{"q": "Come funziona il DNRA?", "a": "Confronta la velocità di ogni asse …", "field": "details", "source": "questionAI", "date": "…"}],
  "status": "confermato", "sources": ["sviluppatore", "3ECP….pdf p.12"]
}
```

**Regole per le modifiche a mano**

- Chiudi prima il terminale developer e il server web, poi modifica il file con un editor UTF-8 (VS Code, Notepad++).
- `status: "confermato"` indica una scheda validata. Solo le schede confermate entrano nei prompt delle analisi AI.
- Prima di ogni salvataggio il programma crea una copia `*.json.bak`. Se un file si rovina, rinomina la copia `.bak` in `.json`.
- Per controllare i file: voce **9**, che segnala eventuali errori di formato.
- Per **ricominciare da zero**: cancella la cartella `knowledge/` e rilancia la voce **6**.

---

### 3. Il ciclo di addestramento (terminale developer)

Avvia **`AVVIA_DEVELOPER.bat`**, oppure `python asktrainmind_dev.py`. Scrivi `h N` per leggere la descrizione della voce N. Per eseguire direttamente una voce: `python asktrainmind_dev.py --run 6`.

#### Voce 6 — Leggi i documenti tecnici

```
6) Addestra l'AI: leggi i documenti tecnici (PDF/DOCX/TXT) e impara sigle e concetti
```

- Legge le cartelle in `KNOWLEDGE_TRAIN_DIRS` (di default la cartella **DOC_FLOTTE**, `ONEDRIVE_DOCS_ROOT`). Al prompt puoi aggiungere **altri percorsi**, file o cartelle separati da `;`, per esempio `D:\Manuali\Freno;D:\Note\loop.txt`.
- Da ogni documento estrae sigle con definizione («DNRA – Detection of Non-Rotating Axle»), glossari, termini ricorrenti e frasi tecniche. Crea schede **proposte** e accoda le domande.
- Crea anche una scheda **confermata** per ogni configurazione del DB Flotte (nome della flotta, baseline, treni) e le domande per completarla (costruttore, anno, linee…).
- **Interruzione**: premi **Ctrl+C** in qualsiasi momento. Lo stato viene salvato pagina per pagina. Rilanciando la voce 6 riprende dal punto in cui si era fermata e salta i documenti già letti e non modificati.
- **File o cartelle non accessibili** vengono saltati con un avviso `⚠` e la lettura prosegue con gli altri documenti. Succede con percorsi mancanti, file OneDrive non sincronizzati, PDF corrotti o protetti. I percorsi più lunghi di 260 caratteri su Windows sono supportati. A fine lettura il riepilogo indica quanti documenti sono stati saltati. Al prossimo avvio la voce 6 li riprova.
- **File della conoscenza bloccati** (`Accesso negato` su `knowledge/*.json`, causato da antivirus, OneDrive, un editor aperto o la pagina web del developer): il salvataggio viene ritentato più volte. Se il blocco continua, i dati restano in memoria e vengono salvati al documento successivo, senza interrompere la lettura. Conviene comunque tenere la cartella del progetto **fuori da OneDrive** o mettere in pausa la sincronizzazione durante l'addestramento.
- Per far rileggere un documento modificato non serve fare nulla: la firma cambia e viene riletto.
- Con `KNOWLEDGE_USE_OLLAMA = True` (voce 11) l'AI locale propone anche i significati che i documenti non spiegano. È più lento.

#### Voce 7 — Rispondi alle domande dell'AI

Le domande sono ordinate per priorità. Prima vengono quelle sui concetti più citati e quelle aperte dalle tue risposte. Puoi filtrarle per termine: scrivendo `DNRA` vedi solo le domande su DNRA.

```
  [12/674] DNRA · SIGNIFICATO   (fonte: 3ECP413176-0001.pdf p.7)
  Ho capito che «DNRA» significa: «Detection of Non-Rotating Axle». È corretto?
  …contesto dal documento…
  💡 Proposta: Detection of Non-Rotating Axle
  > _
```

| Scrivi | Effetto |
|---|---|
| un testo | è la tua risposta: corregge o completa la scheda |
| `s` / `ok` | conferma la proposta dell'AI |
| INVIO | salta: la domanda torna in fondo alla coda |
| `x` | non fare più questa domanda |
| `xx` | ignora del tutto questo termine (rumore, per esempio «OUT», «PB») |
| `ai` | chiedi un suggerimento all'AI locale (Ollama), che poi puoi confermare |
| `q` | **basta domande per ora**: tutto è già salvato, riprendi quando vuoi |

Quando confermi un significato ti viene chiesta la **categoria**: sigla, loop, sensore, configurazione… La categoria decide le domande successive. Per un *loop* chiederà gli elementi coinvolti, i sensori, le tarature e gli eventi TCMS; per una *configurazione*, il costruttore, l'anno e le linee.

Nelle risposte con un elenco (sensori, componenti…) separa gli elementi con virgola o `;`.

#### Voci 15 e 16 — Questionario Excel «questionAI» (il modo più veloce)

Invece di rispondere una domanda alla volta nel terminale (voce 7), puoi farti dare **tutte le domande in un foglio Excel**, compilarlo con calma e caricarlo in un colpo solo.

**1. Crea il foglio (voce 15)**

```
15) Genera il foglio Excel «questionAI» con le domande dell'AI (da compilare con calma)
  2974 domande in attesa.
  Percorso del file [INVIO = …\questionAI.xlsx]:
  Filtra per termine (INVIO = tutte, nell'ordine di priorità): DNRA
  Numero massimo di domande [INVIO = 200]:
  ✔ Creato …\questionAI.xlsx con 37 domande.
```

Da riga di comando: `python asktrainmind_dev.py --questionai-export` (percorso di default) oppure `--questionai-export D:\Note\questionAI.xlsx`.

Il file contiene il foglio **questionAI** e il foglio **Istruzioni**:

| Colonna | Contenuto |
|---|---|
| ID | numero progressivo della domanda (serve per riprendere un caricamento) |
| Termine / concetto · Tipo di domanda | di cosa parla la domanda (significato, verifica della proposta, approfondimento, categoria…) |
| Domanda dell'AI · Proposta dell'AI · Dove l'ho trovato | la domanda, l'eventuale proposta e la frase del documento da cui nasce |
| **LA TUA RISPOSTA** (gialla) | **l'unica colonna da compilare** |
| Note | facoltative, vengono lette insieme alla risposta |

**2. Compila la colonna gialla** come risponderesti a una persona, **senza schema fisso**. L'AI cataloga da sola la risposta:

| Scrivi, per esempio | L'AI capisce |
|---|---|
| `sì` · `ok` · `esatto` · `corretto` | conferma la proposta |
| `Sì, ed è installata sotto cassa nella M2` | conferma e aggiunge il dettaglio alla scheda |
| `no` | la proposta è sbagliata: la domanda tornerà senza proposta |
| `No, è la Brake Control Unit` · `In realtà significa …` | correzione: il significato giusto è quello che hai scritto |
| una o più frasi libere | spiegazione discorsiva: viene salvata come «💬 Spiegazione dell'esperto», usata da **Chiedi**, e ne vengono estratti sigle con significato («la BCU (Brake Control Unit)»), valori con unità (`8,5 bar`, `110 V`), configurazioni citate (`sul VZ_FR …`) |
| righe `Sensori: …`, `Centraline: …`, `Tarature: …`, `Eventi TCMS: …`, `VZ_FR: …` | facoltative: riempiono direttamente i campi della scheda |
| `non so` · `?` | la domanda resta in attesa |
| `x` | non chiedere più questa domanda |
| `xx` · `ignora` | il termine non interessa (nessuna altra domanda) |
| vuoto | riga saltata: puoi compilare il foglio a più riprese |

Non modificare le colonne ID, _qid e _campo (nascoste). Puoi riordinare o filtrare le righe e salvare con un altro nome. Con `QUESTION_SHEET_USE_AI = True` e Ollama attivo, le risposte discorsive lunghe vengono anche strutturate dall'AI locale (componenti, sensori, tarature…); senza Ollama la catalogazione funziona lo stesso.

**3. Carica il foglio compilato (voce 16)**

```
16) Carica il foglio «questionAI» compilato: l'AI legge, cataloga e impara le tue risposte
  Percorso del questionAI compilato [INVIO = …\questionAI.xlsx]: D:\Note\questionAI.xlsx
  Da quale ID partire? [INVIO = dall'inizio]:
  ⏳ Caricamento in corso — Ctrl+C per fermare (quanto appreso resta salvato)…
```

Da riga di comando: `python asktrainmind_dev.py --questionai-import "D:\Note\questionAI.xlsx"` (con `--from-id N` per partire dall'ID N). Alla fine il riepilogo indica le risposte imparate, le conferme, le correzioni, le spiegazioni, le domande nuove nate dalle tue risposte e le righe saltate. Se ci sono domande nuove, il programma propone di creare subito un nuovo questionAI.

**Prestazioni.** Il caricamento è incrementale: la conoscenza viene ricompletata solo per i concetti modificati e il file viene salvato ogni `QUESTION_SHEET_SAVE_EVERY` righe ma non più spesso di `QUESTION_SHEET_SAVE_SECONDS` secondi (20). Un questionario di ~3000 risposte si carica in meno di un minuto senza Ollama (prima rallentava riga dopo riga).

**Se il caricamento si interrompe** (Ctrl+C, finestra chiusa, errore): tutto ciò che l'AI ha imparato **fino a quel momento resta salvato** (salvataggio ogni `QUESTION_SHEET_SAVE_EVERY` righe e all'interruzione). Il programma indica da quale ID ricaricare:

```
  ⏸ Caricamento interrotto all'ID 62. La conoscenza appresa fino a qui è salvata: ricarica il file
    questionAI.xlsx dall'ID 62 in poi (al prossimo caricamento dello stesso file riparto da lì in automatico).
  ▶ Per completare: voce 16 con lo stesso file (riparte dall'ID 62) oppure
    python asktrainmind_dev.py --questionai-import "D:\Note\questionAI.xlsx" --from-id 62
```

Ricaricando lo stesso file con la voce 16 il programma propone in automatico l'ID di ripresa (`1` = dall'inizio). Le righe già caricate non vengono applicate due volte.

**Ricaricare un file già caricato** serve ad **approfondire**: le risposte già imparate non vengono duplicate, ma per ogni concetto di cui hai parlato l'AI prepara nuove domande di approfondimento basate su quello che le avevi spiegato. Esportale con la voce 15. Se nel frattempo hai **modificato una risposta**, la nuova versione viene letta e applicata.

I questionari caricati sono registrati in `knowledge/questionari.json` (stato, ultimo ID, interruzioni).

#### Voce 8 — Insegna o correggi un concetto

Serve per insegnare qualcosa che non è nei documenti o per correggere una scheda, anche se già confermata.

```
  Termine (es. DNRA, loop, pantografo, VZI_Base): loop
  Termine nuovo.
  Categoria: concetto
  Significato: circuito di sicurezza in serie che attraversa il treno; se si apre un contatto …
  ✔ Imparato. 5 domande di approfondimento accodate (voce 7).
   1) Significato  2) Come funziona  3) Alias  4) Categoria  5) Elementi coinvolti  …
  Numero del campo da scrivere (c = conferma la scheda, d = elimina, INVIO = fine):
```

- Scrivi il **numero** del campo per modificarlo: dettagli, alias, relazioni, tarature, eventi TCMS, fatti, note per configurazione.
- `c` conferma la scheda. `d` la elimina.
- Le schede insegnate da te sono subito **confermate**, con fonte «sviluppatore».

#### Voce 9 — Consulta la conoscenza

- Mostra lo stato (concetti confermati e proposti, domande, documenti letti) e **controlla i file**.
- Scrivi un testo per **cercare** fra le schede e vederne il contenuto completo.
- `p` elenca le **proposte** da confermare in blocco: `1,4,7-12`, oppure `tutti`.
- `cats` mostra il numero di concetti per categoria.

#### Voce 10 — Prova «Chiedi»

Fai una domanda come la farebbe l'utente e vedi la risposta con la conoscenza **aggiornata**, prima di pubblicarla.

```
  Domanda: come funziona il loop DNRA sul VZI_Base?
  🧠 Cosa so di «LOOP» …   🧠 Cosa so di «DNRA» …
  ⚙️ Funzioni collegate: BRK_Detection_of_Non-Rotating_Axle_(DNRA), CON_DNRA_Alarm …
```

Le parole che restano in **«🤔 Non conosco ancora…»** sono le prossime da insegnare con la voce 8.

Alla prima domanda la voce 10 prepara l'indice del testo dei documenti (circa un minuto): le risposte includono anche **«📄 Dai documenti»**, cioè il requisito o il paragrafo del PDF che risponde alla domanda.

#### Voce 17 — Verifica l'AI

Controllo automatico, da eseguire prima di consegnare la cartella User:

```
CONOSCENZA: 485 concetti, 63 con risposte/conferme del developer (caricamento 0.02 s, ricarica 0 ms)
  40/40 concetti appresi mostrati da Chiedi (server e pagina offline)
DOCUMENTI: indice pronto in 26 s: 20764 passaggi, 66 documenti
  ✔ nel documento FRS Air Supply … nel VZI_New14 a che valore di pressione devono attivarsi i compressori?
      Nel documento FRS_Air Supply (3ECP413719-0603), pag. 7 — … il requisito 2F_06.03.Zefiro-Europe.CONCEPT.46 stabilisce che: …
```

- **Conoscenza**: per un campione di concetti a cui hai risposto (voci 7/16) o confermati, chiede «cos'è X?» e verifica che la scheda 🧠 mostri ciò che hai insegnato, sia nell'anteprima sia nella pagina offline.
- **Documenti**: pone le domande di `DOC_CASES` (in `verify_ai.py`, aggiungine di tue) e verifica che la risposta citi il requisito atteso e il PDF della configurazione chiesta.
- Rapporto in `RESULTS/verify_ai.txt`. Da riga di comando: `python verify_ai.py --sample 40`. La verifica non accoda domande all'addestramento.

---

### 4. Esempio completo: «come funziona il loop DNRA sul VZI_Base?»

1. **Voce 6**: l'AI legge i FRS in DOC_FLOTTE, trova «DNRA» con la definizione e crea la scheda *proposta*. Crea anche la scheda *VZI_Base* dal DB Flotte.
2. **Voce 10**: provi la domanda. L'AI riconosce DNRA e VZI_Base, ma segnala *«Non conosco ancora: loop»*.
3. **Voce 8 → `loop`**: insegni che cos'è un loop. In alternativa, con la **voce 6** le dai un documento che ne parla, come un manuale o un `.txt` con la tua spiegazione.
4. **Voce 7, filtro `DNRA`**: confermi il significato (`s`), scegli la categoria *funzione* o *loop* e rispondi alle domande successive (sensori coinvolti, centralina che lo gestisce, soglie di taratura, eventi TCMS).
5. **Voce 7, filtro `VZI_BASE`**: rispondi su costruttore, anno, treni e linee.
6. **Voce 10**: ora la risposta contiene le schede *loop*, *DNRA* e *VZI_Base* con relazioni e fonti, oltre alle funzioni del DB Flotte.
7. **Voce 13**: pubblichi la conoscenza per gli utenti.

Lo stesso vale per *«Cos'è un pantografo?»*, *«Cos'è una configurazione dell'ETR1000?»* e simili.

---

### 5. Dove viene usata la conoscenza

| Dove | Come |
|---|---|
| **💬 Chiedi** (web) | schede «🧠 Cosa so di…» con relazioni, fonti e funzioni collegate; elenco delle parole sconosciute. Le sigle apprese e i loro alias (es. *MR = main reservoir*) ampliano anche la **lettura dei documenti** («📄 Dai documenti») |
| **🧭 Esplora** (web) | nel dettaglio funzione, barra **🧠 Concetti**; nei testi i termini noti sono sottolineati e cliccabili |
| **Analisi da terminale** (voci 1-5) | le schede **confermate** che riguardano la funzione analizzata vengono aggiunte al prompt dell'AI locale (`KNOWLEDGE_USE_IN_ANALYSIS`, max `KNOWLEDGE_MAX_TERMS_IN_PROMPT`). Le sintesi diventano così tecniche e non solo letterali |

---

### 5b. Come l'AI legge i documenti (`docsearch.py`)

Oltre alla conoscenza, Chiedi **legge il testo dei documenti**:

1. **Indice** (alla voce 13 per la pagina offline; in background al primo uso nell'anteprima): per ogni funzione del DB Flotte vengono raccolti i **requisiti** (Description per ogni variante di testo, con le configurazioni, il documento e la pagina di ciascuna) e i **paragrafi** delle pagine della funzione nei PDF. Intestazioni e piè di pagina ripetuti vengono scartati. Circa 20.000 passaggi da 66 documenti.
2. **Domanda → concetti**: le parole italiane vengono tradotte nei termini inglesi dei documenti con il dizionario `SYN` di `docsearch.py` (es. *pressione → pressure*, *attivarsi → run/start/activate*, *compressore → compressor*), estendibile a mano, e ridotte alla radice. Le sigle apprese aggiungono i loro alias.
3. **Contesto e contenuto**: le parole che nominano il documento (*FRS Air Supply*) o la funzione (*Controllo del compressore principale*) servono a scegliere **dove** cercare; le altre (*pressione*, *attivarsi*) sono **cosa** cercare. Le configurazioni citate (*VZI_New14*) filtrano i passaggi e scelgono il PDF da citare.
4. **Punteggio** BM25 con bonus per la funzione o il documento citati, per la configurazione e, se la domanda chiede un valore, per i passaggi con numeri e unità (*kPa*, *s*, *km/h*…).
5. **Risposta**: il passaggio migliore viene citato («il requisito … stabilisce che …») e, nell'anteprima con Ollama, i passaggi vengono passati anche all'AI per la spiegazione.

La stessa ricerca è replicata in JavaScript nella pagina offline (`offline.js → DocSearch`), con risultati identici.

### 5c. Come Chiedi capisce la domanda e compone le due sezioni (`understand.py`)

Chiedi non risponde per parole chiave: prima **capisce la domanda in italiano**, poi legge conoscenza e documenti
**nello stesso passaggio**, guidato da ciò che ha capito.

1. **Cosa chiede** (`ask_type`): un valore (*che valori…, a che pressione…, quanto…*), una condizione (*quando…*),
   un significato (*cos'è…*), il funzionamento, le differenze, i requisiti, i documenti.
2. **Di quale grandezza** (`QTY`): pressione (kPa, bar), temperatura (°C), tempo (s, min), velocità (km/h), tensione,
   corrente, frequenza, potenza, percentuale; *massima/minima* sceglie il valore estremo.
3. **Dove** (perimetro): il documento nominato (*FRS Air Supply* → `FRS_Air Supply`, con le sue funzioni e i codici per
   configurazione), la funzione (FUNC ID o descrizione), le configurazioni (*VZI_Base*). Le parole che indicano il
   perimetro o la forma della domanda (*all'interno di, ci sono, per il…*) non vengono cercate nel testo.
4. **Argomento**: le parole restanti, tradotte nei termini inglesi dei documenti (`docsearch.SYN`) e unite alle sigle
   apprese (glossario).
5. **Lettura**: per *«che valori di X ci sono in …»* vengono letti **tutti** i passaggi del perimetro che contengono la
   grandezza; per le domande precise, i passaggi più pertinenti (BM25). Da ogni passaggio si estraggono i **valori**
   (con intervalli, unità e confronti ≥ < …), la **condizione** (es. *serbatoio principale (MR) ≥ 1000 kPa*) e
   **cosa avviene**, tradotto in italiano (*shall stop → arresto*, *ordered to run → avvio*, eventi diagnostici…).
6. **🎓 Risposta AI**: *«Ho capito che chiedi…»*, poi il dato (**Risposta: 1000 kPa** con significato e requisito)
   o l'elenco ragionato per funzione con tabella riepilogativa, oppure la scheda del concetto o la sintesi della
   funzione (sezione Funzioni AI del DB Flotte).
7. **📄 Sezione documentale**: passaggi citati (clic = PDF alla pagina), schede 🧠, dati della funzione, funzioni citate.

La logica è identica nel server (`understand.py` + `webapp/qa.py`) e nella pagina offline (`offline.js`, modulo `U`).
La voce **17** (`verify_ai.py`) controlla anche la 🎓 Risposta AI su domande di esempio (`AI_CASES`). Per far capire
parole nuove basta aggiungerle a `SYN` in `docsearch.py` (o insegnarle come concetti) e rigenerare `User/`.

### 5d. Spiegazione con Ollama (anteprima web del developer)

Con la voce **14** (`python asktrainmind_web.py --port 8765`) la pagina viene servita dal server locale: oltre alle due
sezioni, il pulsante di spiegazione passa all'AI locale **Ollama** la domanda, la 🎓 Risposta AI e i passaggi dei
documenti, per una spiegazione discorsiva. Serve Ollama in esecuzione con il modello configurato (voce 11, sezione
*Modello AI*). La pagina offline degli utenti non usa Ollama.

### 6. Pubblicare per gli utenti

Gli utenti **non** hanno l'AI in addestramento: vedono una **fotografia** della conoscenza, inclusa nei dati della pagina `DBFlotte1000.html` (foglio nascosto `_ATM_WEB`, scritto dalle voci A, P, C e D) e, nella pagina offline storica, in `User/AskTrainMind.html`.

- **Voce 13** rigenera la cartella `User/`: pagina web offline con dati, conoscenza e guida, più una copia dell'Excel.
- Con `USER_AUTO_EXPORT = True` (default `False`) la cartella User viene aggiornata automaticamente dopo ogni voce che modifica i dati o la conoscenza (1-9).
- Con `USER_EXPORT_PROPOSED = True` anche le schede *proposte* vengono pubblicate, con l'avviso «non ancora confermato». Imposta `False` per pubblicare solo quelle confermate.
- In alto a destra nella pagina utente compare la data della fotografia.

---

### 7. Parametri (voce 11 → sezione Conoscenza / Utente)

| Parametro | Default | Significato |
|---|---|---|
| `KNOWLEDGE_DIR` | `knowledge/` | cartella dei file della conoscenza |
| `KNOWLEDGE_TRAIN_DIRS` | `[ONEDRIVE_DOCS_ROOT]` | cartelle e file letti dalla voce 6 |
| `KNOWLEDGE_MAX_PAGES` | `0` | massimo di pagine per documento (0 = tutte) |
| `KNOWLEDGE_MAX_QUESTIONS` | `40` | massimo di domande nuove accodate per ogni documento letto |
| `KNOWLEDGE_MAX_PASSAGES` | `8` | frasi conservate per concetto |
| `KNOWLEDGE_USE_OLLAMA` | `False` | usa l'AI locale durante l'addestramento |
| `KNOWLEDGE_USE_IN_ANALYSIS` | `True` | inserisce i concetti confermati nei prompt delle analisi |
| `KNOWLEDGE_MAX_TERMS_IN_PROMPT` | `25` | massimo di concetti per prompt |
| `KNOWLEDGE_MAX_ANSWERS_PER_TERM` | `30` | spiegazioni dell'esperto (risposte libere) conservate per concetto |
| `QUESTION_SHEET_DIR` | cartella del programma | dove la voce 15 crea `questionAI.xlsx` |
| `QUESTION_SHEET_MAX` | `200` | domande per questionario (0 = tutte) |
| `QUESTION_SHEET_USE_AI` | `True` | con Ollama attivo, struttura le risposte discorsive lunghe |
| `QUESTION_SHEET_SAVE_EVERY` | `10` | righe caricate fra un salvataggio e l'altro (resilienza alle interruzioni) |
| `QUESTION_SHEET_SAVE_SECONDS` | `20` | intervallo minimo fra due salvataggi durante il caricamento (velocità con migliaia di risposte) |
| `USER_DIR` | `User/` | cartella per gli utenti |
| `USER_AUTO_EXPORT` | `False` | aggiorna User automaticamente (pagina offline storica) |
| `USER_PDF_SOURCE` | `"relative"` | `"relative"`: PDF letti da `DOC_FLOTTE/…` accanto alla pagina (pagina nella cartella SharePoint che contiene `DOC_FLOTTE`); `"local"`: copia i PDF in `docs/` accanto alla pagina; `"sharepoint"`: solo link SharePoint in una nuova scheda |
| `USER_DOCS_FOLDER` | `"DOC_FLOTTE"` | cartella dei documenti accanto alla pagina (modalità `"relative"`) |
| `USER_EXPORT_PROPOSED` | `True` | pubblica anche le schede proposte |

Le modifiche fatte dalla voce 11 vengono salvate in `config_overrides.json` e non toccano `config.py`. Con `-` ripristini un parametro, con `r` li ripristini tutti.

---

## Come vengono calcolati MATCHED e % SIMILARITY

*(MATCHED per i Requisiti, % SIMILARITY per le Funzioni)*

Pipeline per ogni funzione (orchestrata da `funzioni_ai_filter.py`).
**Ordine obbligatorio: prima i Requisiti, poi le Funzioni.**

---

### 1. Estrazione del testo della sezione (`document_handler._extract_pdf`)

1. Si apre il PDF alla pagina indicata nel foglio Excel (`Rif. Pagina`).
2. Si cerca l'**indice di sezione** della funzione (es. `3.2.1`) confrontandolo con `FUNC ID` / descrizione.
   - **Strategia A** (indice trovato): il testo prima dell'indice viene scartato; si leggono le pagine
     successive finché compare un indice fratello o superiore (es. `3.2.2`), poi STOP. Le pagine senza
     indice sono continuazioni della sezione. L'ultima pagina viene troncata all'inizio della nuova sezione.
   - **Strategia B** (indice non trovato): si prosegue finché la sovrapposizione di parole chiave con la
     pagina iniziale resta ≥ `SIMILARITY_THRESHOLD` (0.26).
3. Massimo `MAX_SECTION_PAGES` (25) pagine aggiuntive. Il risultato è il testo della sezione con i marker
   `[Pagina N]`.

### 2. Estrazione dei requisiti (`requirements_extractor.py`)

Due strategie **fuse** (non alternative):

1. **Matrice di celle** (`extract_from_tables`, PyMuPDF `find_tables()`), con ritaglio verticale sulla
   sezione per non prendere requisiti della funzione successiva:
   - **Orizzontale**: testata `Nr | Description | Type/ApplicabilityDetails | Derived to | User Interface | SIL`,
     una riga per requisito.
   - **Verticale**: blocchi `ID / Description / Safety level`.
2. **Testo lineare** (`extract`): recupera i requisiti non rilevati da `find_tables()` (blocchi senza cornice).
3. Classificazione: **accettati** gli ID della colonna `Nr`/`ID` (contenenti `Zefiro`); **scartati** gli ID
   della colonna `Derived to` (sono la provenienza, non requisiti).
4. Deduplica per ID → lista di `Requirement` per configurazione.

**Casi particolari gestiti** (necessari perché un requisito presente in due configurazioni non risulti
«solo in una» nel foglio *Reqs not matched*):

- **Sezione che continua su più pagine**: il ritaglio verticale usa il titolo della funzione come bordo
  superiore **solo sulla pagina in cui la sezione inizia**. Sulle pagine successive un titolo discendente
  (es. `3.1.2.1` dentro `3.1`) è un sotto-paragrafo: le tabelle sopra di esso appartengono ancora alla funzione.
  Prima venivano perse, per esempio `2F_06.03.Zefiro-Europe.CONCEPT.165` (pag. 9 di `3EST000225-7915`,
  AIR_Control_of_Main_Compressor, VZI_Base) e `2F_03.Zefiro-Europe.CONCEPT.213` / `CONCEPT.80`
  (pag. 25-26 di `3EST000225-7906`, VZI_Base).
- **ID spezzato su più righe della tabella** (`2F_03.Zefiro-` / `Europe.CONCEPT.` / `80`): le righe vengono
  ricomposte in un unico ID. Un ID troncato (`2F_06.03.Zefiro`) non viene mai accettato come requisito.
- **Blocco verticale `ID | 2F_…` dentro una tabella orizzontale**: riconosciuto come inizio di un nuovo requisito.
- **Parole incollate** nel testo delle celle (`Ifthepressuredecreasesbelowlimit4`): il testo viene riletto dal
  livello di testo della pagina, che conserva gli spazi.

### 3. Requisiti → MATCHED (`requisiti_writer.py` + `req_ai_comparator.py`)

1. I requisiti di tutte le configurazioni vengono uniti per ID (una riga per requisito nel foglio `Requisiti`).
2. Si confronta **solo la Description** (gli altri campi sono contesto e non generano mai differenze).
   Normalizzazione: minuscole, spazi compattati, punteggiatura rimossa (cifre, `% . / -` conservati).
3. Confronto base (`VZI_Base`) vs ciascuna altra configurazione:

   | Condizione | Esito | LLM |
   |---|---|---|
   | Description identica dopo normalizzazione | **MATCHED** | no |
   | Similarità (`SequenceMatcher`) ≥ `REQ_DESC_SIMILARITY_MATCH` (0.94) | **MATCHED** | no |
   | Description assente in una sola config | DIFF "verifica manuale" | no |
   | Similarità < `REQ_DESC_SIMILARITY_DIFF` (0.55) | DIFF + frammenti divergenti | no |
   | 0.55 ≤ sim < 0.94 | il modello restituisce `score` + `differenze` | sì |

4. Con LLM: **MATCHED** se `differenze` è vuoto (o contiene solo frasi "identico/uguale…", post-filtro)
   **e** `score ≥ REQ_LLM_SCORE_MATCH` (80). Altrimenti DIFF con paragrafo + confronto testuale.
5. Scrittura cella:
   - `VZI_Base` → dump dei campi in nero; altre config → `MATCHED` verde grassetto o differenze in rosso.
   - Base assente, più config: tutte simili → `MISS VZI_BASE REQ, MATCHED`, altrimenti `MISS VZI_BASE REQ, FOUND DIFF`.
   - Base assente, una sola config → `MISS VZI_BASE REQ` + Description.
   - In **ogni** cella, dopo l'esito (MATCHED, differenze o MISS…), segue sempre il separatore e il
     dump della configurazione con la **Description**: così Esplora mostra il testo di ogni configurazione.
     Per i file scritti prima di questa regola: `python req_desc_backfill.py` (voce 18 del terminale).
6. L'esito (`last_verdict`: n. requisiti, n. divergenti, config divergenti) viene passato alle Funzioni.

### 3b. Esito dei requisiti in Esplora (`reqs_not_matched.row_view` + `explore.js → reqStatus`)

La pagina web ricalcola l'esito **fra le configurazioni scelte dall'utente** (non solo base vs altre):

1. Per ogni configurazione si ricava la Description dalla cella (`description_from_cell`) e si raggruppano
   le configurazioni con **lo stesso testo** (gruppi A, B, C…; il gruppo 0 è quello di VZI_Base, se presente).
   Le celle MATCHED senza testo ereditano il testo della base; le celle senza testo ricavabile sono `?`.
2. Riferimento: **VZI_Base** (★) se mostrata e presente; altrimenti la prima configurazione che contiene il
   requisito (☆, riferimento sostitutivo).
3. Esito:

   | Esito | Condizione |
   |---|---|
   | ✔ MATCHED | presente in tutte le configurazioni mostrate, un solo testo |
   | ✖ NOT MATCHED · solo in una | presente in una sola configurazione (con ≥ 2 mostrate) |
   | ✖ NOT MATCHED · manca in alcune | presente in più di una ma non in tutte (anche se nella maggioranza) |
   | ✖ NOT MATCHED · testo diverso | presente in tutte, più di un testo |
   | ? DA VERIFICARE | presente in tutte, un solo testo noto ma qualche testo non ricavabile |

### 4. Funzioni → % SIMILARITY (`funzioni_ai_filter.py` + `func_ai_comparator.functional_similarity`)

Due funzioni sono **analoghe se il loro significato è analogo**. Impaginazione, intestazioni e piè di pagina
del PDF, righe spezzate e tabelle riformattate non sono differenze. Le **grandi differenze funzionali o
d'impianto**, invece, abbassano la percentuale e vengono **marcate** in cella. Il calcolo è deterministico e
**non richiede chiamate LLM**.

1. **Pulizia**: vengono rimossi `[Pagina N]`, codici documento, intestazioni e piè di pagina ripetuti
   (`Document state`, `Revision`, copyright, intestazioni VSI «Progetto / Titolo / Codice documento / Pagina
   N di M»).
2. **Similarità di significato** (0-100), media pesata (`FUNC_SIM_WEIGHTS`, default 0.45 / 0.25 / 0.30) di:
   - **sequenza** delle parole di contenuto (stesso discorso nello stesso ordine; stopword e suffissi
     rimossi);
   - **lessico** di contenuto (stessi concetti, anche se riordinati; coseno sulle frequenze);
   - **requisiti in comune** (Jaccard sugli ID `2F_…`; ignorato se nessuna delle due sezioni ha requisiti).
3. **Penalità per differenze funzionali/d'impianto** (massimo `FUNC_SIM_PENALTY_MAX` = 30 punti):

   | Differenza | Penalità | Marcata come rilevante |
   |---|---|---|
   | valore/soglia con unità diverso (`18.5 kV` → `30 kV`, `2 s` → `500 ms`) | 3 punti ciascuno (max 6) | sempre |
   | requisito presente in una sola configurazione | 1 punto ciascuno (max 10) | da `FUNC_SIM_MAJOR_MIN_REQS` (2) |
   | contenuto molto diverso (rapporto di lunghezza < 0.7 / < 0.5) | 5 / 10 punti | sempre |
   | sigla d'impianto (centralina, apparecchiatura) presente in una sola configurazione | 0.5 punti ciascuna (max 10) | da `FUNC_SIM_MAJOR_MIN_COMPONENTS` (3) |

   I rimandi agli hazard (`HRnn`), i nomi delle carrozze (`DM1`, `M3`), i connettivi (`AND`/`OR`) e i nomi delle
   configurazioni non contano come sigle d'impianto. Con almeno una **differenza rilevante** la percentuale
   resta sotto `FUNC_SIMILARITY_GREEN`: la funzione non risulta mai verde grassetto.
4. Scrittura cella `Funzioni AI` (colori del foglio, `FONT_*` in `funzioni_ai_filter.py`):
   - `VZI_Base` → riassunto LLM della funzione, in nero.
   - Altre config → `RIFERIMENTO VZI_BASE, % SIMILARITY = X, X>90%` oppure `... X<90%`:

     | X | Colore |
     |---|---|
     | ≥ `FUNC_SIMILARITY_GREEN` (90) | **verde grassetto** (funzione analoga) |
     | ≥ `FUNC_SIMILARITY_HIGH` (80) | verde |
     | ≥ `FUNC_SIMILARITY_MEDIUM` (50) | arancione |
     | ≥ `FUNC_SIMILARITY_DIFF` (25) | rosso |
     | < 25 | **rosso grassetto** |

     Se ci sono differenze rilevanti e `FUNC_APPEND_DIFF_DETAIL = True`, sotto la sigla compare
     `DIFFERENZE RILEVANTI:` con l'elenco puntato, per esempio:

     ```
     RIFERIMENTO VZI_BASE, % SIMILARITY = 54.2%, X<90%
     DIFFERENZE RILEVANTI:
     • Valori/soglie diversi: VZI_Base 18.5 kV → VZ_FR 2.05 kV, 30 kV, 34 kV, 4.5 kV
     • Requisiti diversi: 2 solo in VZI_Base, 9 solo in VZ_FR
     ```
   - Base assente → `MISS VZI_BASE` + riassunto di ogni configurazione.
   - **Link o Rif. Pagina mancante** (anche link `#N/A` o URL non costruibile) → cella lasciata **vuota**,
     requisiti del documento non popolati. **PDF non trovato** con link e Rif. Pagina → in **nero grassetto**
     `RICHIESTO CHECK LINK, DOCUMENTO NON TROVATO`. La configurazione è **esclusa dal confronto**:
     nessuna similarità, nessun requisito confrontato (`FUNC_MARK_LINK_ISSUES`).

L'interfaccia web usa gli stessi colori: ✔ verde (≥ 80), ≈ arancione (50-80), ≠ rosso (< 50), ⚠ documento non
disponibile. Mostra inoltre le differenze rilevanti nella scheda della configurazione.

Tutte le soglie sono in `config.py`.

---

### Debug delle tabelle requisito

Script: **`tools/debug_requisiti.py`** (stessa logica di `requirements_extractor.py`, output su console e in
nel log unico `asktrainmind.log`). Dalla root del progetto:

```bash
# Scansione completa: elenca le pagine che contengono requisiti
python tools/debug_requisiti.py "<cartella DOC_FLOTTE>/VZI_Base/CONFIG/FRS/3EGH489028-2358.pdf"

# Analisi dettagliata delle pagine 7–8 (tabelle, campi, accettati/scartati)
python tools/debug_requisiti.py "<cartella DOC_FLOTTE>/VZI_Base/CONFIG/FRS/3EGH489028-2358.pdf" 7 8

# Come sopra + dump delle celle grezze di find_tables()
python tools/debug_requisiti.py "<cartella DOC_FLOTTE>/VZI_Base/CONFIG/FRS/3EGH489028-2358.pdf" 7 8 -raw
```

Requisito: `pip install pymupdf`.
