# Pagina web DBFlotte1000.html — guida per chi la usa

> Per chi apre la pagina dalla cartella sincronizzata DB_ETR1000 (Windows/OneDrive) o da SharePoint: come aprirla, cosa mostra, i PDF affiancati.
> Torna al [README](../README.md).

## Nuovo utente: ricevere, aprire e usare la pagina

> **Non devi installare niente.** Ti serve solo un browser (Microsoft Edge, già presente su Windows, oppure Chrome o Firefox). Non servono Python, programmi aggiuntivi, diritti di amministratore né Internet.
>
> **Accesso in sola consultazione.** Puoi consultare tutto e fare domande all'AI. I dati, l'addestramento dell'AI e gli aggiornamenti sono gestiti dal **developer**: la pagina non modifica nessun file e il file Excel è in sola lettura.

### 1.1 Dove si trovano la pagina e i documenti

La pagina e il file Excel stanno nella **cartella SharePoint del DB Flotte** (es. `DB_ETR1000`), **accanto alla cartella `DOC_FLOTTE`** che contiene i documenti di ogni configurazione:

```
DB_ETR1000/
├── DBFlotte1000.html                         ← la pagina da aprire: legge il file Excel e i PDF della sua cartella
├── MemoryDBFlotte1000.html                   ← stato della documentazione del file Excel (scritto dalle voci A, P, C)
├── DB Flotte ETR1000 Ver_2.2.xlsx            ← il file Excel (fogli CONFIG, Funzioni, Requisiti + dati della pagina)
└── DOC_FLOTTE/                               ← i documenti mostrati dalla pagina
    ├── VZI_Base/CONFIG/  FRS · FS · FPD · WT · EPL · ICD · GVD
    ├── VZI_New14/CONFIG/ …
    └── VZ_ES/ · VZ_FR/ · VZI-4_R1/ · VZI-6_R1/ …
```

`DBFlotte1000.html` **non contiene i dati**: a ogni apertura legge il **file Excel della sua cartella** (se ce n'è più d'uno chiede quale aprire, proponendo l'ultimo usato) e i PDF di `DOC_FLOTTE/<configurazione>/CONFIG/<tipo>/<file>`. **Non serve nessun'altra cartella** (né `docs` né altre).

Per il **developer**:

- **AGGIORNAMENTO** (voce **A**, la pagina non va rigenerata): Funzioni AI e Requisiti dei soli FRS cambiati, nuovo `MemoryDBFlotte1000.html` in `DB_ETR1000`;
- **PRIMO UTILIZZO** (voce **P**): compilazione completa, memoria e creazione di `DBFlotte1000.html` in `DB_ETR1000`;
- **Excel già completo** (voce **C**): solo memoria, dati della pagina e pagina se manca.

**Quale voce usare in ogni situazione: [GUIDA_AGGIORNAMENTO.html](../GUIDA_AGGIORNAMENTO.html)** (guida visiva; dal menu developer: voce **G**).
La procedura passo per passo è in **[USER.md](../USER.md)**. Se il file Excel viene modificato a mano dopo l'ultimo calcolo dei dati, la pagina lo segnala con un avviso giallo (*esegui la voce A o D*).

### 1.2 Primo avvio

1. **Sincronizza la cartella SharePoint** del DB Flotte con OneDrive (**Sincronizza** oppure **Aggiungi collegamento a I miei file**) e aprila da *Esplora file*. Non servono diritti di amministratore.
2. Fai **doppio clic su `DBFlotte1000.html`**. La prima volta la pagina chiede di **scegliere la cartella `DB_ETR1000`** (quella che contiene la pagina, il file Excel e `DOC_FLOTTE`): conferma con *Visualizza file*. Edge e Chrome la ricordano: le volte successive la pagina si apre da sola (o basta **↻ Riapri**). Con il pulsante **📂** in alto si sceglie un'altra cartella o un altro file Excel.
   - Puoi anche creare un **collegamento** al file e metterlo dove preferisci: la pagina legge sempre la cartella scelta.
3. Se si apre con un programma sbagliato: clic destro → **Apri con** → **Microsoft Edge** (o Chrome/Firefox).
   - La barra degli indirizzi deve iniziare con **`file:///C:/…`**. Se inizia con `https://…sharepoint.com` o `blob:` stai guardando un'anteprima web (vedi 1.3).
4. In alto a destra controlla la **data dei dati** (*«Dati del … · aggiornati il … · AI: N concetti»*).
5. Se il browser mostra un avviso sui **contenuti locali**, consentili: la pagina funziona **offline** e **non invia dati**.

Il file Excel si apre con doppio clic, in **sola lettura** o *Visualizzazione protetta*: non serve abilitare la modifica.

**Pagina autonoma (senza cartella).** Se il developer ha pubblicato la versione **autonoma** di `DBFlotte1000.html` (voce W1: in alto compare **📦 Documenti incorporati**), la pagina contiene già il file Excel e i PDF: basta aprirla (da SharePoint o scaricata) e **non serve sincronizzare né scegliere la cartella `DB_ETR1000`**. Essendo un file grande, l'apertura può richiedere qualche minuto; i PDF richiamati ma assenti alla creazione della pagina sono elencati in alto.

### 1.3 Pagina aperta da SharePoint nel browser: PDF affiancati anche lì

Aprendo `DBFlotte1000.html` da SharePoint / OneDrive / Teams nel browser la pagina si avvia in un'**anteprima protetta** che non può leggere da sola i file di SharePoint né mostrare i PDF con il visualizzatore del browser (riquadro grigio). La pagina lo riconosce e:

- chiede di scegliere la cartella **`DB_ETR1000` sincronizzata sul PC** (oppure il solo file Excel: i PDF si aprono allora su SharePoint con 🌐);
- mostra i PDF con il **visualizzatore integrato** (📄 *PDF: integrato*), che funziona anche nell'anteprima.

Se la pagina è aperta direttamente dal sito SharePoint (stessa origine), legge da sola il file Excel e i PDF della sua cartella. Per l'uso quotidiano resta consigliato il **doppio clic** dalla cartella sincronizzata.

Con le versioni precedenti della pagina poteva comparire un errore simile a:

```
Errore: Failed to execute 'replaceState' on 'History': A history state object with URL
'blob:https://….sharepoint.com/…#explore' cannot be created in a document with origin 'null'
and URL 'about:srcdoc'.
```

significa che la pagina è stata aperta **dentro l'anteprima web** di SharePoint, OneDrive, Teams o Outlook. L'anteprima esegue la pagina in un riquadro protetto, senza indirizzo proprio e senza accesso alla cartella `DOC_FLOTTE`: la pagina non può funzionare correttamente e i PDF non si aprono.

**Soluzione:**

1. chiudi l'anteprima;
2. **sincronizza la cartella SharePoint** del DB Flotte con OneDrive, come descritto in 1.2;
3. apri `DBFlotte1000.html` con **doppio clic** da *Esplora file* (indirizzo `file:///…`).

La pagina attuale non dà più questo errore: nell'anteprima chiede la cartella sincronizzata (vedi sopra).

### 1.4 Usare l'AI di Chiedi

Apri **💬 Chiedi**, scrivi la domanda in italiano e premi **Invio**. L'AI **capisce il significato della domanda** (che cosa chiedi, di quale grandezza, in quale documento, funzione e configurazione) e risponde in **due sezioni**:

| Sezione | Cosa contiene |
|---|---|
| **🎓 Risposta AI** | la risposta che darebbe un ingegnere ferroviario che conosce tutte le configurazioni del treno: il dato richiesto con il significato in italiano (*Risposta: 1000 kPa — arresto compressori principali quando MR ≥ 1000 kPa*), oppure l'elenco ragionato di tutti i valori del perimetro chiesto, la spiegazione di un concetto o la sintesi di una funzione, sempre con il riferimento al requisito |
| **📄 Sezione documentale** | cosa dicono i documenti: i requisiti e i paragrafi citati con documento, codice, pagina e configurazioni (clic = apre il PDF alla pagina), le schede 🧠 dei concetti, i dati del DB Flotte e le funzioni collegate |

Esempi di domande:

- *Che valori di pressione ci sono all'interno di FRS Air Supply per il VZI_Base?*
- *A che pressione si fermano i compressori?* · *Dopo quanto tempo si chiudono le porte?*
- *Che temperatura massima possono raggiungere le boccole?*
- *Cos'è il DNRA?* · *Come funziona BOG_Hotbox_Detection?*
- *Quali sono le differenze di BOG_Hotbox_Detection tra VZI_Base e VZ_FR?*

Consigli: nomina la **configurazione** (*VZI_New14*, *VZ_FR*…) e, se lo conosci, il **documento** (*FRS Air Supply*) o la **funzione**; controlla la riga **🔍 Ho capito che chiedi** e, se non corrisponde, riformula. Verifica sempre il dato nel PDF. Se l'AI risponde **🤔 Non conosco ancora…**, usa **⧉ Copia la domanda** e inviala al developer.

La pagina offline contiene tutta l'AI (comprensione della domanda, conoscenza appresa e testo dei documenti) e **non usa Internet**. La spiegazione aggiuntiva con il modello **Ollama** è disponibile solo nell'anteprima web del developer (vedi [AI](AI_E_MATCH.md)).

### 1.5 Problemi frequenti

| Problema | Soluzione |
|---|---|
| Errore *replaceState… origin 'null'* o banner *«Stai guardando un'anteprima»* | Vedi 1.3: apri la pagina dalla cartella sincronizzata sul PC |
| La pagina si apre in Blocco note o in un altro programma | Clic destro su `DBFlotte1000.html` → **Apri con** → **Microsoft Edge** |
| Un PDF dice «Il PDF non è nella cartella DOC_FLOTTE» | Il file indicato nel file Excel non è (ancora) in `DOC_FLOTTE`: caricalo nel percorso mostrato (`DOC_FLOTTE/<configurazione>/CONFIG/<tipo>/<Codice>.pdf`). Con 🌐 lo apri su SharePoint |
| Il PDF resta grigio o bianco | Premi il pulsante **📄 PDF** in alto per cambiare visualizzatore (integrato ↔ browser) |
| «Il file … non contiene ancora i dati della pagina web» | Il file Excel non è stato aggiornato con il programma: il developer esegue la voce **C** (o **P** se Funzioni e Requisiti sono vuoti) |
| Pagina bianca o pulsanti che non rispondono | Usa una versione recente di Edge, Chrome o Firefox (non Internet Explorer); ricarica con **F5** |
| `AVVIA_WEB.bat` è bloccato dai criteri aziendali o Python non è installato | Apri direttamente `DBFlotte1000.html` nella cartella `DB_ETR1000` con doppio clic |
| La pagina è lenta ad aprirsi la prima volta | È normale (circa 10 MB con dati e testo dei documenti): attendi qualche secondo |
| Excel chiede di «Abilitare la modifica» | Non serve: il file è in sola consultazione |
| I dati sembrano vecchi | Guarda la data in alto a destra: il developer deve mettere in `DB_ETR1000` il file Excel aggiornato |

**Cosa non fare:** non usare `AVVIA_DEVELOPER.bat` né i file `.py` (sono strumenti del developer); non spostare `DBFlotte1000.html` fuori da `DB_ETR1000`; non eliminare il foglio nascosto `_ATM_WEB` del file Excel (contiene i dati della pagina).

---

## Guida della pagina web

Questa parte è la guida che si apre con il pulsante **❔ Guida** della pagina (viene incorporata nella pagina da `export_user.py`: rigenerando `DBFlotte1000.html` con la voce **W** o **W1** la pagina mostra sempre questa versione della guida).

<!-- GUIDA:INIZIO -->
### 📘 Guida di AskTrainMind

AskTrainMind mostra il **DB Flotte ETR1000** (funzioni, requisiti e documenti FRS di ogni configurazione del treno) e risponde a domande tecniche usando ciò che l'AI ha imparato dai documenti ferroviari.

| Voglio… | Pulsante |
|---|---|
| sfogliare configurazioni, FRS e funzioni, leggere i PDF affiancati e confrontare i requisiti | **🧭 Esplora** |
| fare una domanda in italiano su una funzione o su un concetto tecnico | **💬 Chiedi** |
| leggere questa guida | **❔ Guida** |

#### 0. ⚡ Guida rapida (in 2 minuti)

**Cosa vedi.** In alto ci sono tre pulsanti: **🧭 Esplora** (navighi nel DB e leggi i PDF), **💬 Chiedi** (fai una domanda in italiano), **❔ Guida** (questa pagina). A destra trovi la data dei dati: se ti sembra vecchia avvisa il developer. La pagina **legge soltanto**: non puoi rompere nulla, né nel file Excel né su SharePoint.

**Esempio 1 — leggere una funzione in due configurazioni**
1. In **🧭 Esplora** clicca **VZI_Base** e poi **VZI-6_R1** (si colorano: sono selezionate).
2. Sotto compaiono gli FRS: clicca **FRS_Line Voltage**.
3. Sotto compaiono le funzioni: clicca quella che ti interessa.
4. Si apre il pannello della funzione: apri la scheda **📄 PDF affiancati**. I due PDF sono uno accanto all'altro, già alla pagina dove inizia la funzione (*«Funzione a pagg. 11–12»*).

**Esempio 2 — cercare una parola dentro un PDF**
1. Sul riquadro del PDF clicca la **lente 🔍** (in alto a destra dentro il PDF, oppure accanto a ◀ ▶ nell'intestazione). In alternativa porta il mouse sul PDF e premi **Ctrl+F**.
2. Si apre una piccola barra **dentro quel PDF**: scrivi per esempio `country code` e premi **Invio**.
3. Le parole trovate si colorano di **giallo**; quella attuale è **arancione** e il PDF ci va da solo. La barra dice per esempio *«1 di 6 · pag. 11»*: 6 risultati, sei al primo, che è a pagina 11.
4. **Invio** (o ▼) = risultato successivo · **Maiusc+Invio** (o ▲) = precedente · **Esc** (o ✕) = chiudi e togli i colori.

| Vuoi… | Fai così | Esempio |
|---|---|---|
| cercare una parola in **un** PDF | 🔍 su quel PDF (o mouse sul PDF + **Ctrl+F**) | `pantograph` → *«3 di 9 · pag. 14»* |
| cercare una frase | scrivi più parole: devono essere vicine e nell'ordine | `line voltage` trova *«Line Voltage»* ma non *«voltage of the line»* |
| non preoccuparti di maiuscole e accenti | sono ignorati | `PERCHE` trova *«perché»* |
| confrontare lo stesso termine in due configurazioni | 🔍 nel PDF di sinistra e 🔍 in quello di destra: ogni PDF ha la **sua** ricerca | `country code` in VZI_Base e in VZI-6_R1 |
| ingrandire o rimpicciolire il PDF | **−** / **+** in alto a destra nel PDF | 100 % → 125 % → 150 % |
| andare a una pagina | ◀ ▶ o scrivi il numero nella casella dell'intestazione | `7` + Invio |
| cercare nel resto della pagina web (non nel PDF) | premi **Ctrl+F** una seconda volta, mentre sei nella barra di ricerca del PDF | |
| vedere il PDF a tutto schermo o in una nuova scheda | **⛶ Schermo intero** oppure **↗** | |

**Esempio 3 — fare una domanda.** In **💬 Chiedi** scrivi *«Come funziona il loop DNRA sul VZI_Base?»* e premi **Invio**: in alto c'è la 🎓 risposta, sotto i 📄 passaggi dei documenti (cliccali per aprire il PDF alla pagina giusta).

> Ricorda: la 🔍 cerca **nel PDF in cui la apri**. La barra di ricerca del browser (quella di Edge/Chrome che compare in alto a destra della finestra) cerca invece solo nel testo della pagina web, non dentro i PDF.

#### 1. 🚀 Come si apre

- **DBFlotte1000.html** (cartella `DB_ETR1000` sincronizzata con OneDrive): fai **doppio clic**; la prima volta scegli la cartella **DB_ETR1000** (quella con il file Excel e **DOC_FLOTTE**) e conferma *Visualizza file*. Edge e Chrome la ricordano. La pagina legge il file Excel della cartella (se sono più d'uno chiede quale) e i PDF di DOC_FLOTTE; **📂** in alto cambia cartella o file. Aperta da **SharePoint nel browser** chiede la cartella sincronizzata e mostra i PDF con il visualizzatore integrato. **Non serve installare nulla e non serve Internet.**
- Nella stessa cartella trovi il **file Excel** DB Flotte all'ultimo aggiornamento e `MemoryDBFlotte1000.html`.
- In alto a destra c'è la data dei dati, per esempio *«Dati del 18/11/2026 · aggiornati il 18/11/2026 · AI: 206 concetti»*. La pagina non va rigenerata: mostra sempre il file Excel della sua cartella.
- I PDF si vedono dentro la pagina, letti dalla cartella **`DOC_FLOTTE`** accanto alla pagina (cartella SharePoint sincronizzata): apri la pagina da lì o da un collegamento ad essa.
- Aperta da **SharePoint** la pagina mostra comunque i PDF affiancati con il visualizzatore integrato; per l'uso quotidiano è consigliato il doppio clic dalla cartella sincronizzata.

##### Colori e simboli

| Simbolo | Significato (funzioni) | | Simbolo | Significato (requisiti, vedi *📋 Requisiti*) |
|---|---|---|---|---|
| ★ | configurazione di riferimento (base) | | ★ / ☆ | riferimento VZI_Base / riferimento sostitutivo se VZI_Base manca |
| ✔ | simile alla base: verde (≥ 80 %, verde grassetto nel DB se ≥ 90 %) | | = | stesso testo del riferimento |
| ≈ | differenze moderate: arancione (50–80 %) | | ≠B | testo diverso (stessa lettera = stesso testo) |
| ≠ | differenze rilevanti: rosso (< 50 %) | | ✖ | requisito assente |
| ○ | collegata, non ancora analizzata | | ✔ MATCHED | presente in tutte con lo stesso testo |
| ⚠ | documento non disponibile: link mancante o da verificare | | ✖ NOT MATCHED | solo in una, manca in alcune o testo diverso |

Le parole sottolineate a puntini sono **concetti che l'AI conosce**. Cliccale per aprire la scheda: significato, come funziona, elementi del treno coinvolti, sensori, centraline, tarature, eventi TCMS, frasi tratte dai documenti e funzioni collegate. Una sottolineatura più chiara indica un significato ricavato dai documenti e non ancora confermato dal developer.

#### 2. 🧭 Esplora

Esplora mostra il DB come una **mappa a blocchi che si apre verso il basso**, livello dopo livello:

```
① 🚆 Configurazioni   VZI_Base · VZ_FR · VZ_ES …        (clic = seleziona, anche più di una)
        ▼
② 📘 FRS / DOC ID     FRS_Brake Control · FRS_Air Supply …
        ▼
③ ⚙️ Funzioni         BRK_Detection_of_Non-Rotating_Axle_(DNRA) …
        ▼
④ 🗂 Dettaglio funzioni   🧠 Funzioni AI · 📄 PDF affiancati · 📋 Requisiti

⑤ 📂 Altri documenti della configurazione   FPD · FS · WT · EPL · ICD · GVD
        ▼ (sotto la sezione del tipo scelto)
   📄 PDF affiancati dei documenti selezionati, una colonna per configurazione
```

Ogni volta che apri la pagina riparti da **①**: tutti i riquadri sono chiusi e la pagina ti chiede di scegliere una configurazione. Le selezioni non vengono salvate. Restano nella scheda del browser finché è aperta.

Più persone possono aprire contemporaneamente la stessa pagina dalla cartella SharePoint senza vedersi a vicenda. Ognuna lavora nel proprio browser, e anche due schede dello stesso utente sono indipendenti. La pagina legge soltanto: non scrive nulla su SharePoint né nel file Excel.

1. **① Configurazioni**: ogni blocco mostra il treno, la baseline, il numero di FRS 📚, di funzioni ⚙️ e di veicoli 🚆. Puoi cliccare **più configurazioni**, per esempio VZI_Base, VZ_FR e VZ_ES: tutto il resto verrà mostrato **affiancato** per quelle configurazioni. **☑ Tutte** le seleziona tutte.
2. **② FRS**: i documenti FRS delle configurazioni scelte. I pallini colorati indicano in quali configurazioni ogni documento è collegato. Quando clicchi un FRS, le sue funzioni ③ compaiono **subito sotto** gli FRS.
3. **③ Funzioni**: le funzioni dei documenti scelti, con l'esito per configurazione (★ ✔ ≈ ≠ ○ ⚠) e il numero di requisiti 📋.
4. **④ Dettaglio funzioni**: per ogni funzione selezionata si apre un pannello. In alto trovi:
   - **Selezionate / Tutte**: mostra solo le configurazioni scelte al punto ① oppure tutte quelle che trattano la funzione;
   - i badge colorati delle configurazioni mostrate;
   - **💬 Chiedi**: apre Chiedi con una domanda già pronta;
   - **✕**: chiude il pannello.

   Il pannello ha tre schede. Finché la scheda del browser resta aperta, la pagina ricorda l'ultima scheda del pannello che hai usato.

##### 🧠 Funzioni AI
Le schede, una per configurazione, sono **centrate nel pannello** e affiancate. Ogni scheda contiene la sintesi AI della funzione, la somiglianza con la base e il documento di riferimento (📄 apre il PDF alla pagina della funzione).

- **★ Riferimento** (configurazione base): la sintesi della funzione.
- **Varianti**: la **similarità funzionale** con la base (barra e percentuale con il colore dell'esito ✔ ≈ ≠). La similarità misura quanto le due funzioni **hanno lo stesso significato**: non conta l'impaginazione del PDF. Quando ci sono **differenze funzionali o d'impianto grandi**, la scheda le elenca nel riquadro rosso **«Differenze rilevanti rispetto a …»**:
  - *Valori/soglie diversi*: tensioni, tempi, correnti… che cambiano (per esempio `VZI_Base 18.5 kV → VZ_FR 30 kV`);
  - *Requisiti diversi*: requisiti presenti in una sola delle due configurazioni;
  - *Contenuto molto diverso*: una configurazione descrive la funzione con molto più testo;
  - *Componenti/sigle d'impianto diversi*: centraline, apparecchiature o segnali citati solo da una configurazione.

  Con differenze rilevanti la funzione non risulta mai «uguale» alla base (niente verde grassetto).

**Documento non disponibile (⚠).** Se per una configurazione manca il documento, la scheda mostra in **nero grassetto**:

| Messaggio | Cosa significa | Cosa fare |
|---|---|---|
| **LINK DOCUMENTALE NON INSERITO** | nel foglio *Funzioni* non c'è il link al documento per quella configurazione | chiedi al developer di inserire il link |
| **RICHIESTO CHECK LINK, DOCUMENTO NON TROVATO** | il link c'è ma non porta a nessun documento (link errato, `#N/A`, PDF assente) | segnala il link al developer perché lo verifichi |

In questi casi la configurazione è **esclusa dal confronto** con le altre: non ha percentuale di similarità e i suoi requisiti non vengono confrontati.

**Approfondimenti e altri documenti della funzione.** Sotto *Funzioni AI* il developer può aggiungere nel foglio *Funzioni* altre righe con un titolo a scelta (per esempio *Approfondimenti (data 01/07/2026)*, *Componenti circuito elettrico (da 01/07/2026)*, *Descrizione circuitale (da 01/07/2026)*) e altri link a documenti (per esempio uno *Functional schematic* FS). Nella scheda della configurazione tutto compare **nello stesso ordine del foglio *Funzioni***: ogni link (pulsante 🌐 rosso) è seguito dai campi che gli stanno sotto nel file Excel. Per esempio: link FRS → *Funzioni AI* → *Approfondimenti*, poi link FS → *Componenti circuito elettrico* → *Descrizione circuitale*. In dettaglio compaiono:

- ogni riga aggiunta che contiene testo, con il suo titolo;
- ogni link aggiunto (📎 documento, codice e pagine): 🌐 lo apre su SharePoint alla pagina indicata e il PDF è disponibile anche in *📄 PDF affiancati*;
- **✖ «documento aggiornato, riferimento di pagina da verificare — PDF non mostrato»**: il documento è stato aggiornato (nuovo Codice o Rev nel foglio CONFIG) e la pagina non è ancora stata ricontrollata dal developer, perciò il PDF non viene mostrato.

##### 📄 PDF affiancati
I PDF delle configurazioni scelte si vedono **subito dentro la pagina**, ognuno già alla **pagina in cui inizia la funzione**, disposti come nel foglio *Funzioni*:

- **una riga per documento**, nell'ordine dei link (prima l'FRS, sotto per esempio l'FS);
- **una colonna per configurazione**: i PDF dello stesso tipo di documento (per esempio l'FRS di VZI_Base e quello di VZI_New14) stanno affiancati.

I PDF vengono letti dalla cartella **`DOC_FLOTTE`** che sta accanto alla pagina nella cartella SharePoint sincronizzata (`DOC_FLOTTE/<configurazione>/CONFIG/FRS/…`): non serve nessuna cartella `docs`. Se un riquadro dice *«file non trovato»* la pagina è stata aperta da una copia: aprila dalla cartella SharePoint (o da un collegamento) oppure usa **🌐**, che apre il PDF su SharePoint in una nuova scheda alla pagina mostrata. ↗ apre il PDF del riquadro in una nuova scheda.

| Comando | Effetto |
|---|---|
| chip delle configurazioni (barra *Documenti*) | mostra o nasconde il PDF di quella configurazione |
| **Auto · 1 · 2 · 3 · 4** | *Auto*: disposizione del foglio *Funzioni* (righe = documenti, colonne = configurazioni); 1-4: tutti i PDF in quel numero di colonne |
| **⟲ Pagina funzione** | riporta tutti i PDF alla pagina della funzione |
| **⛶ Schermo intero** | i PDF affiancati occupano tutto lo schermo (Esc per uscire) |
| ◀ ▶ e casella numero (su ogni PDF) | pagina precedente o successiva, oppure vai alla pagina indicata |
| **🔍** (su ogni PDF) o **Ctrl+F** con il mouse sul PDF | cerca una parola dentro quel PDF (vedi sotto) |
| **− / +** (in alto a destra nel PDF) | zoom del PDF |
| ↗ | apre il PDF in una nuova scheda del browser |
| **📎 colonne aggiuntive** | i documenti collegati alla funzione con i link aggiunti nel foglio *Funzioni* (FS, FPD…) si aprono accanto all'FRS, alla pagina indicata |
| **➕ Affianca documento CONFIG…** (menu a tendina) | aggiunge accanto agli FRS un altro documento della configurazione (FRS, Functional principle diagrams, Functional schematics, Wiring tables, Electrical part lists, General Vehicle Documents, Interface control documents); **✕** sull'intestazione lo toglie |

**🔍 Cercare dentro un PDF.** Ogni PDF ha in alto a destra una piccola barra scura con **− 100 % +** (zoom) e la **lente 🔍**; la stessa lente c'è anche nell'intestazione del riquadro, accanto a ◀ ▶. Clicca 🔍 (oppure porta il mouse sul PDF e premi **Ctrl+F**), scrivi la parola e premi **Invio**:

- tutte le occorrenze nel PDF si colorano di **giallo**, quella attuale di **arancione**, e il PDF scorre fino a lei;
- il contatore dice dove sei, per esempio *«2 di 6 · pag. 11»*; la ricerca parte dalla pagina che stai guardando;
- **Invio** / ▼ = successivo, **Maiusc+Invio** / ▲ = precedente, **Esc** / ✕ = chiudi;
- maiuscole e accenti non contano (`perche` trova *perché*); più parole cercano la frase (`line voltage`);
- ogni PDF affiancato ha la **sua** ricerca: puoi cercare `country code` a sinistra in VZI_Base e a destra in VZI-6_R1 e confrontare i due risultati;
- *«nessun risultato»*: la parola non c'è, oppure il PDF è una scansione (immagine senza testo).

**Visualizzatore dei PDF.** Di norma i PDF si vedono con il visualizzatore **integrato** nella pagina (pulsante in alto **📄 PDF: integrato**), l'unico che sa cercare dentro il singolo PDF. Lo stesso pulsante passa al visualizzatore **del browser** (**📄 PDF: browser**), utile per esempio per selezionare e copiare il testo: in quel caso la lente e il Ctrl+F del browser cercano nella pagina web e non nel PDF; la 🔍 dell'intestazione riporta quel PDF al visualizzatore integrato e apre la ricerca.

##### 📋 Requisiti
È una tabella **requisito × configurazione** per le configurazioni scelte al punto ①. Ogni riga mostra **sempre l'ID e la Description del requisito**: si capisce subito cosa dice il requisito, senza aprirlo.

**In alto** trovi:
- il **riepilogo**: per ogni configurazione, quanti requisiti contiene e quanti ne ha *solo lei* (*«3 solo qui»*);
- il **riferimento**: ★ **VZI_Base** (configurazione base). Se VZI_Base **non è fra le configurazioni scelte**, o non contiene quel requisito, il riferimento diventa la **prima configurazione che lo contiene (☆)**: l'esito resta comunque chiaro per le configurazioni scelte;
- i **filtri**: **Tutti · ✔ MATCHED · ✖ NOT MATCHED**, il dettaglio dei NOT MATCHED (**① solo in una · ◐ manca in alcune · ≠ testo diverso · ? da verificare**), la casella *Filtra requisiti (ID o testo)…* e **▾ Espandi tutti / ▴ Comprimi tutti**;
- la **legenda** *«Come leggere la tabella»* (si apre e chiude con un clic; la pagina ricorda la scelta).

**Colonna «Esito»** — vale fra le configurazioni **mostrate**:

| Esito | Quando | Esempio con VZI_Base, VZ_FR, VZ_ES |
|---|---|---|
| **✔ MATCHED** (verde) | il requisito c'è in **tutte** le configurazioni, con lo **stesso testo** | ★ = = |
| **✖ NOT MATCHED** · *solo in una* | c'è in **una sola** configurazione | ✖ ☆ ✖ → *presente solo in VZ_FR* |
| **✖ NOT MATCHED** · *manca in alcune* | è condiviso da una parte delle configurazioni, **anche se è la maggioranza** | ★ = ✖ → *presente in 2 di 3 · manca in VZ_ES* |
| **✖ NOT MATCHED** · *testo diverso* | c'è in tutte, ma **alcune hanno un testo diverso** | ★A =A ≠B → *testo A: VZI_Base, VZ_FR · testo B: VZ_ES* |
| **? DA VERIFICARE** | c'è in tutte, ma per qualche configurazione il file Excel non riporta il testo | ★ = ? |
| **• PRESENTE** | è mostrata una sola configurazione: scegline altre per il confronto | |

Sotto l'esito una riga spiega il motivo (*«manca in VZ_ES»*, *«testo A: …, testo B: …»*). Se un requisito è condiviso solo da alcune configurazioni **e** ha testi diversi, l'esito li riporta entrambi.

**Simboli nelle celle delle configurazioni:**

| Simbolo | Significato |
|---|---|
| ★ | riferimento: VZI_Base |
| ☆ | riferimento sostitutivo: VZI_Base non c'è (o non è mostrata), si confronta con questa configurazione |
| = | stesso testo del riferimento |
| ≠B | testo diverso dal riferimento. **Le configurazioni con la stessa lettera (A, B, C…) hanno lo stesso testo**: così vedi quali sotto-configurazioni condividono la stessa variante |
| ✖ | requisito assente in questa configurazione |
| ? | requisito presente, testo non verificabile |

**Clicca su un requisito** per aprire sotto la riga i **testi completi raggruppati per variante**: un riquadro per ogni testo diverso, con le configurazioni che lo usano; le parole aggiunte rispetto al riferimento sono **evidenziate in verde** e quelle tolte **barrate in rosso**. Un riquadro elenca anche le configurazioni in cui il requisito **manca**. **I requisiti restano sempre al loro posto**: il dettaglio si apre solo sotto la riga cliccata, senza far scorrere la tabella. Clicca di nuovo sul requisito per richiuderlo; puoi tenere aperti più requisiti insieme.

##### 📂 ⑤ Altri documenti della configurazione

La sezione ⑤ mostra in **riquadri**, come gli FRS, i documenti del foglio CONFIG delle configurazioni scelte, presenti nelle cartelle SharePoint `CONFIG/FPD` (Functional principle diagrams), `CONFIG/FS` (Functional schematics), `CONFIG/WT` (Wiring tables), `CONFIG/EPL` (Electrical part lists), `CONFIG/GVD` (General Vehicle Documents) e `CONFIG/ICD` (Interface control documents). Ogni tipo ha un colore e un'icona propri (bordo superiore colorato, etichetta FPD/FS/…). Compaiono solo le categorie che hanno documenti.

Clicca uno o più riquadri, anche di configurazioni diverse. **Subito sotto la sezione di quel tipo** (per esempio sotto gli FPD) si aprono i **📄 PDF affiancati**: una riga per documento e una colonna per configurazione, come nella scheda PDF affiancati delle funzioni. Hai gli stessi comandi: ◀ ▶ per le pagine, **↗** per aprire in una nuova scheda, **🌐** per SharePoint, numero di colonne, schermo intero, nascondi o mostra un PDF. **✕** chiude i PDF della sezione. Clicca di nuovo un riquadro per toglierlo.

##### Filtri di Esplora (barra in alto)

| Comando | Effetto |
|---|---|
| 🔎 *Cerca funzione, descrizione o FRS…* | filtra i blocchi mentre scrivi; anche senza selezionare nulla mostra subito le funzioni che corrispondono |
| ✔ ≈ ≠ ○ ⚠ (chip *Esito*) | mostra solo le funzioni con quell'esito in almeno una configurazione selezionata |
| 📋 Con requisiti | mostra solo le funzioni che hanno requisiti |
| ✖ Azzera | toglie selezioni e filtri |

La barra di navigazione (🧭 Esplora › configurazioni › FRS › funzioni › documenti CONFIG) ti riporta a un livello con un clic. Quando riapri la pagina, riparti da ①.

#### 3. 💬 Chiedi

Scrivi una domanda in italiano e premi **Invio**. Alcuni esempi:

- *Come funziona il loop DNRA sul VZI_Base?*
- *Cos'è il TCMS?* · *Cos'è una configurazione dell'ETR1000?* · *Cos'è un pantografo?*
- *Quali sono le differenze di BOG_Hotbox_Detection tra VZI_Base e VZ_FR?*
- *Quali requisiti di AIR_Control_of_Main_Compressor sono diversi?*
- *In quali documenti è descritta CON_DNRA_Alarm?*
- *Nel documento FRS Air Supply, nel VZI_New14, a che valore di pressione devono attivarsi i compressori?*

Chiedi **capisce prima il significato della domanda** (cosa chiedi: un valore, una condizione, un significato, un confronto, i requisiti, i documenti…; di quale grandezza: pressione, temperatura, tempo…; in quale documento, funzione e configurazione) e poi legge, **insieme**, la conoscenza ferroviaria appresa e il testo dei documenti. In cima alla risposta trovi **🔍 Ho capito che chiedi: …**: se non è quello che intendevi, riformula la domanda.

La risposta ha **due sezioni**:

**🎓 Risposta AI** — come risponderebbe un ingegnere ferroviario che conosce tutte le configurazioni del treno:

- per le domande precise dà subito il dato, con il significato in italiano e il riferimento: *a che pressione si fermano i compressori?* → **Risposta: 1000 kPa** — arresto compressori principali quando serbatoio principale (MR) ≥ 1000 kPa (FRS_Air Supply, CONCEPT.93, pag. 8);
- per le domande aperte (*che valori di pressione ci sono in FRS Air Supply per il VZI_Base?*) elenca **tutti i valori del perimetro richiesto**, raggruppati per funzione e spiegati (*avvio compressori principali*, *arresto*, *segnalazione «Low main reservoir pressure»*…), con una **tabella riepilogativa** ordinabile;
- per *cos'è…?* spiega il concetto; per *come funziona…?*, *differenze…*, *requisiti…* riassume la funzione partendo dalle schede del DB Flotte.

**📄 Sezione documentale** — cosa dicono i documenti:

- **📄 Dai documenti**: il requisito o il paragrafo che risponde, con documento, codice, pagina e configurazioni, per esempio *nel documento FRS_Air Supply (3ECP413719-0603), pag. 7 — il requisito 2F_06.03.Zefiro-Europe.CONCEPT.46 stabilisce che «All main compressors shall be ordered to run … when MR pressure is less than 800 kPa…»*. Se nomini una configurazione viene citato il **PDF di quella configurazione**. Sotto trovi gli altri passaggi pertinenti: **cliccali per aprire il PDF alla pagina**. Le parole italiane della domanda sono tradotte nei termini inglesi dei documenti (es. *pressione → pressure*, *fermarsi → stop*, *boccole → axle box*);
- **🧠 Cosa so di «…»**: la scheda di ogni concetto citato (significato, funzionamento, elementi del treno, sensori, centraline, tarature, eventi TCMS, frasi dei documenti con pagina) e le **💬 spiegazioni dell'esperto** date dal developer;
- **i dati del DB Flotte**: sintesi per configurazione, differenze, requisiti e documenti, quando la domanda riguarda una funzione;
- **Funzioni citate nei passaggi**: cliccale per aprirle subito in 🧭 Esplora, con PDF affiancati e requisiti;
- **🤔 Non conosco ancora…**: le parole che l'AI non ha ancora imparato. Con **⧉ Copia la domanda** puoi inviarla al developer, che la insegnerà all'AI e aggiornerà la pagina.

La 🎓 Risposta AI è composta leggendo i documenti: **verifica sempre** il dato nella 📄 Sezione documentale e nel PDF.

A sinistra trovi le **domande suggerite** e la **cronologia** delle tue domande (🗑 per cancellarla).

#### 4. ❓ Problemi frequenti

| Problema | Soluzione |
|---|---|
| Errore *«Failed to execute 'replaceState'…»* o PDF grigi nell'**anteprima di SharePoint / OneDrive / Teams** | Usa la versione attuale di `DBFlotte1000.html`: nell'anteprima chiede la cartella **DB_ETR1000** sincronizzata e mostra i PDF con il visualizzatore integrato. Per l'uso quotidiano aprila con **doppio clic** da *Esplora file*. |
| Un PDF dice «Il PDF non è nella cartella DOC_FLOTTE» | Il file non è ancora stato caricato nel percorso indicato (elenco in **MemoryDBFlotte1000.html**): segnalalo al developer. Con 🌐 apri il PDF su SharePoint. |
| Un PDF resta grigio o bianco | Premi il pulsante **📄 PDF** in alto per cambiare visualizzatore (integrato ↔ browser) |
| Avviso giallo «il file … è stato modificato dopo l'ultimo aggiornamento dei dati» | Il file Excel è stato modificato a mano: il developer esegue la voce A (se ha cambiato il foglio CONFIG) o D e ricopia il file |
| Premo la lente o Ctrl+F e si apre la barra del browser in alto a destra, che non trova nulla nel PDF | Stai usando il visualizzatore del browser (**📄 PDF: browser**): clicca la **🔍 dell'intestazione** del riquadro, oppure premi il pulsante in alto per tornare a **📄 PDF: integrato**. Con Ctrl+F tieni il mouse sopra il PDF |
| La 🔍 dice «nessun risultato» ma la parola si vede | Il PDF è una scansione (solo immagine, senza testo): la ricerca non può trovarla |
| I PDF non si vedono affiancati | Allarga la finestra oppure scegli 1 o 2 colonne; con ↗ apri il PDF in una nuova scheda |
| Il browser mostra un avviso sui contenuti locali | Consenti il contenuto: la pagina funziona senza Internet e non invia dati |
| I dati sembrano vecchi | Controlla la data in alto a destra: il developer deve mettere in `DB_ETR1000` il file Excel aggiornato |
| L'AI non conosce un termine | Usa **⧉ Copia la domanda** e invia il testo al developer |
| Una scheda dice «LINK DOCUMENTALE NON INSERITO» o «RICHIESTO CHECK LINK, DOCUMENTO NON TROVATO» | Il documento di quella configurazione manca o il link è errato: segnalalo al developer (vedi *🧠 Funzioni AI*) |

---

*Primo utilizzo, developer e addestramento dell'AI: vedi **README.md** (un unico file con tutte le istruzioni). Le analisi, l'addestramento dell'AI e la CONFIG si gestiscono da **AVVIA_DEVELOPER.bat**.*
<!-- GUIDA:FINE -->

---
