"""
ai_synthesizer.py
-----------------
Pipeline di valutazione semantica — versione semplificata.

LOGICA:
  1. UNA sola chiamata Ollama per gruppo di configurazioni.
  2. Il LLM produce:
       - descrizione: cosa fa la funzione (2-3 frasi, italiano)
       - differenze:  lista di differenze reali tra configurazioni (vuota se nessuna)
       - score:       0-100 (equivalenza funzionale)
  3. Decisione colore basata solo sullo score:
       score >= 80  → VERDE  (equivalenti)
       score <  60  → ROSSO  (differenze funzionali reali)
       60 <= score < 80 → NERO (incerto, revisione manuale)

TESTO CELLA (diretto e leggibile):
  [Descrizione funzione]
  [Se ci sono differenze: elenco puntato delle differenze]
  [Se nessuna differenza: riga verde di conferma]
  [Pagine di riferimento]
"""
from __future__ import annotations

import logging
import re
from dataclasses import dataclass, field

import config as cfg
from function_parser import ParsedFunction
from llm_json import parse_json_relaxed

log = logging.getLogger(__name__)


# ---------------------------------------------------------------------------
# Budget di token e pulizia delle risposte troncate
# ---------------------------------------------------------------------------

# Un token di italiano tecnico vale circa 3 caratteri: per non far
# troncare la risposta serve almeno max_chars/3 token, piu' il margine
# della cornice JSON e degli escape.
_CHARS_PER_TOKEN = 3.0
_JSON_OVERHEAD_TOKENS = 80


def _token_budget(max_chars: int) -> int:
    """Token in uscita necessari per una risposta lunga `max_chars`."""
    minimo = int(getattr(cfg, "OLLAMA_NUM_PREDICT", 300))
    serve = int(max_chars / _CHARS_PER_TOKEN) + _JSON_OVERHEAD_TOKENS
    tetto = int(getattr(cfg, "OLLAMA_NUM_PREDICT_MAX", 1536))
    return max(minimo, min(serve, tetto))


def _chiudi_frase(testo: str) -> str:
    """
    Tronca una risposta interrotta a meta' sull'ultima frase completa.

    Evita che la cella finisca con una parola spezzata quando il modello
    ha esaurito i token disponibili.
    """
    testo = (testo or "").strip()
    if not testo or testo[-1] in ".!?":
        return testo
    taglio = max(testo.rfind(". "), testo.rfind("! "), testo.rfind("? "))
    if taglio > len(testo) * 0.4:
        return testo[: taglio + 1]
    return testo.rsplit(" ", 1)[0].rstrip(",;:") + " […]"


def _e_errore_ai(raw: str) -> bool:
    """True se la risposta e' il segnaposto prodotto da un errore Ollama."""
    return str(raw or "").startswith("[Errore AI:")


# ---------------------------------------------------------------------------
# Strutture dati
# ---------------------------------------------------------------------------

@dataclass
class ConfigText:
    config_name: str
    page_number: int
    text: str
    page_number_end: int = 0


@dataclass
class SynthesisResult:
    """
    has_differences:
        None  → unica config o incerto → NERO
        False → equivalenti            → VERDE
        True  → differenze funzionali  → ROSSO
    """
    text: str
    has_differences: bool | None
    uncertain: bool = False
    checklist: dict | None = None
    score: int | None = None
    technical_differences: list = field(default_factory=list)
    editorial_differences: list = field(default_factory=list)
    det_summary: list[str] = field(default_factory=list)


# ---------------------------------------------------------------------------
# Prerequisiti Ollama
# ---------------------------------------------------------------------------
def check_ollama() -> bool:
    try:
        import ollama
        models = ollama.list()
        available = [m.model for m in models.models]

        # Confronto sul nome COMPLETO: 'qwen2.5' combaciava anche con
        # 'qwen2.5:0.5b', facendo passare per buono un modello inadatto.
        target = cfg.OLLAMA_MODEL
        if target not in available and f"{target}:latest" not in available:
            log.error(
                f"Modello '{target}' non installato.\n"
                f"  Installalo con:  ollama pull {target}\n"
                f"  Disponibili: {available}"
            )
            return False

        # Avviso sui modelli troppo piccoli per il confronto semantico
        m_size = re.search(r"(\d+(?:\.\d+)?)b", target.lower())
        if m_size and float(m_size.group(1)) < 7:
            log.warning(
                f"⚠ '{target}' ha meno di 7B parametri: tende a ignorare "
                f"le istruzioni negative del prompt e a produrre falsi "
                f"'differenze'. Consigliato qwen2.5:14b-instruct."
            )

        log.info(f"✅ Ollama OK — modello '{target}' disponibile.")
        return True
    except Exception as exc:
        log.error(f"Ollama non raggiungibile: {exc}")
        return False

# Cache delle risposte LLM per hash del prompt: lo stesso prompt non
# viene mai inviato due volte nella stessa esecuzione.
_prompt_cache: dict[str, str] = {}          # ← NUOVO


class _DiskCache:
    """
    Risposte del modello salvate su disco (HISTORY_DIR/llm_prompt_cache.json)
    fra un'esecuzione e l'altra: la chiave è l'impronta di modello, finestra di
    contesto, budget e TESTO COMPLETO del prompt. Con temperature=0 la risposta
    a uno stesso prompt è la stessa, quindi rielaborare un documento invariato
    non richiede nessuna richiesta POST a Ollama; un documento aggiornato cambia
    il prompt e viene rianalizzato. Disattivabile con LLM_DISK_CACHE = False;
    per ripartire da zero basta cancellare il file.
    """

    def __init__(self):
        import threading
        from pathlib import Path
        self.file = Path(getattr(cfg, "HISTORY_DIR", Path.home() / "AppData" / "Local" / "FunzioniAI")) \
            / "llm_prompt_cache.json"
        self.lock = threading.Lock()
        self.data: dict | None = None
        self.new = 0

    def _load(self) -> dict:
        if self.data is None:
            import json
            try:
                self.data = json.loads(self.file.read_text(encoding="utf-8"))
                if not isinstance(self.data, dict):
                    self.data = {}
            except Exception:
                self.data = {}
            import atexit
            atexit.register(self.save)
        return self.data

    def get(self, key: str) -> str | None:
        if not getattr(cfg, "LLM_DISK_CACHE", True):
            return None
        with self.lock:
            v = self._load().get(key)
        return v[1] if isinstance(v, list) and len(v) == 2 else None

    def put(self, key: str, out: str) -> None:
        if not getattr(cfg, "LLM_DISK_CACHE", True):
            return
        import time
        with self.lock:
            self._load()[key] = [int(time.time()), out]
            self.new += 1
            flush = self.new >= 20          # salvataggio progressivo: un'interruzione non perde le risposte
        if flush:
            self.save()

    def save(self) -> None:
        import json
        import os
        with self.lock:
            if not self.data or not self.new:
                return
            keep = int(getattr(cfg, "LLM_DISK_CACHE_MAX", 30000))
            if len(self.data) > keep:      # si tengono le risposte più recenti
                for k, _v in sorted(self.data.items(), key=lambda kv: kv[1][0])[:len(self.data) - keep]:
                    del self.data[k]
            try:
                self.file.parent.mkdir(parents=True, exist_ok=True)
                tmp = self.file.with_name(self.file.name + ".tmp")
                tmp.write_text(json.dumps(self.data, ensure_ascii=False), encoding="utf-8")
                os.replace(tmp, self.file)
                self.new = 0
            except Exception as exc:
                log.warning(f"  Cache delle risposte AI non salvata: {exc}")


_disk_cache = _DiskCache()


def save_prompt_cache() -> None:
    """Salva su disco le risposte del modello ottenute in questa esecuzione."""
    _disk_cache.save()


def _call_ollama(prompt: str, as_json: bool = True,
                 num_predict: int | None = None) -> str:
    """
    Chiamata al modello locale. (docstring originale invariata)

    num_predict
      Budget di token in uscita per QUESTA chiamata. Il default globale
      (OLLAMA_NUM_PREDICT) e' tarato sui JSON brevi di confronto: una
      risposta piu' lunga, come il riassunto di funzione, veniva troncata
      a meta' stringa e il JSON risultava illeggibile. Chi sa di attendersi
      una risposta lunga passa qui il budget necessario.

    RIPROVA ANTI-LOOP
      Ollama interrompe la generazione con HTTP 500 "token repeat limit
      reached" quando il modello entra in ripetizione. Con temperature=0 e
      repeat_penalty=1.05 l'uscita e' deterministica, quindi ritentare
      alle stesse condizioni e' inutile: la riprova usa una penalita' di
      ripetizione piu' alta, cosi' il ciclo si rompe.
    """
    import hashlib                                                 # ← NUOVO
    try:
        import knowledge
        prompt = knowledge.augment(prompt)   # glossario appreso dall'utente
    except Exception:
        pass
    ck = hashlib.sha1(
        f"{cfg.OLLAMA_MODEL}|{getattr(cfg, 'OLLAMA_NUM_CTX', 8192)}|"
        f"{num_predict}|{as_json}|{prompt}".encode("utf-8")
    ).hexdigest()                                                  # ← NUOVO
    if ck in _prompt_cache:                                        # ← NUOVO
        return _prompt_cache[ck]                                   # ← NUOVO
    saved = _disk_cache.get(ck)
    if saved is not None:                  # stesso prompt in un'esecuzione precedente: nessuna POST
        _prompt_cache[ck] = saved
        return saved

    n_pred = int(num_predict or getattr(cfg, "OLLAMA_NUM_PREDICT", 512))

    tentativi = (
        {"temperature": 0.0, "repeat_penalty": 1.05, "num_predict": n_pred},
        {"temperature": 0.2, "repeat_penalty": 1.25, "num_predict": n_pred},
        {"temperature": 0.4, "repeat_penalty": 1.4,
         "num_predict": max(192, n_pred // 2)},
    )

    ultimo_errore = None
    for i, extra in enumerate(tentativi, 1):
        try:
            import ollama
            options = {
                "top_p": 0.9,
                "top_k": 20,
                "num_ctx": getattr(cfg, "OLLAMA_NUM_CTX", 8192),
            }
            options.update(extra)
            kwargs = {
                "model": cfg.OLLAMA_MODEL,
                "messages": [{"role": "user", "content": prompt}],
                "options": options,
                "keep_alive": getattr(cfg, "OLLAMA_KEEP_ALIVE", "30m"),
            }
            if as_json:
                kwargs["format"] = "json"

            response = ollama.chat(**kwargs)
            out = (response["message"]["content"] or "").strip()
            if not out:
                raise ValueError("risposta vuota dal modello")
            if i > 1:
                log.info(
                    f"  Ollama: risposta ottenuta al tentativo {i} "
                    f"(repeat_penalty={extra['repeat_penalty']})"
                )
            _prompt_cache[ck] = out                                # ← NUOVO
            _disk_cache.put(ck, out)
            return out
        except Exception as exc:
            ultimo_errore = exc
            if i < len(tentativi) and _is_retryable(exc):
                log.info(
                    f"  Ollama: generazione interrotta ({exc}) — "
                    f"riprovo con penalita' di ripetizione piu' alta "
                    f"({i + 1}/{len(tentativi)})"
                )
                continue
            break

    log.error(f"  Errore Ollama: {ultimo_errore}")
    return f"[Errore AI: {ultimo_errore}]"


_RETRY_HINTS = (
    "repeat limit",
    "prediction aborted",
    "risposta vuota",
    "timeout",
    "timed out",
    "connection",
    "500",
    "502",
    "503",
)


def _is_retryable(exc: Exception) -> bool:
    """True se vale la pena ritentare la generazione con altre opzioni."""
    msg = str(exc).lower()
    return any(h in msg for h in _RETRY_HINTS)


# ---------------------------------------------------------------------------
# Soglie (modificabili in config.py)
# ---------------------------------------------------------------------------

_SCORE_GREEN:  int = getattr(cfg, "LLM_SCORE_GREEN",  80)   # >= verde
_SCORE_RED:    int = getattr(cfg, "LLM_SCORE_RED",    60)   # <  rosso


# ---------------------------------------------------------------------------
# Prompt unico per gruppo
# ---------------------------------------------------------------------------

def _ask_ollama_group(
    func_id: str,
    func_desc: str,
    valid_texts: list[ConfigText],
    det_hints: list[str],
) -> dict:
    """
    Chiama Ollama UNA SOLA VOLTA per tutto il gruppo.

    Produce:
      - descrizione: cosa fa la funzione (2-3 frasi, valida per tutte le config)
      - differenze:  lista di differenze funzionali/prestazionali reali
                     tra le configurazioni (vuota se equivalenti)
      - score:       0-100
      - config_note: dict {config_name: nota specifica se diversa dalle altre}
    """
    all_names = [ct.config_name for ct in valid_texts]

    # Sezione testi
    testi = ""
    for ct in valid_texts:
        # Tronca il testo a 3000 caratteri per non saturare il context window
        testo = ct.text[:3000]
        testi += f"\n--- [{ct.config_name}] ---\n{testo}\n"

    # Hint deterministici (valori numerici diversi già trovati)
    hint_str = ""
    if det_hints:
        hint_str = (
            "\nVALORI NUMERICI POTENZIALMENTE DIVERSI (verifica se funzionalmente rilevanti):\n"
            + "\n".join(f"  • {h}" for h in det_hints[:6])
            + "\n"
        )

    config_note_template = "\n".join(
        f'    "{n}": "nota specifica su questa config, oppure stringa vuota se identica alle altre"'
        for n in all_names
    )

    prompt = (
        f"Sei un tecnico ferroviario esperto di sistemi ETR1000.\n"
        f"Analizza la funzione '{func_id}' ({func_desc}) nelle seguenti configurazioni di treno.\n\n"
        f"CONFIGURAZIONI: {all_names}\n"
        f"{hint_str}\n"
        f"TESTI TECNICI:\n{testi}\n\n"
        "ISTRUZIONI:\n"
        "1. Scrivi una DESCRIZIONE della funzione in italiano (2-3 frasi), valida per tutte le config.\n"
        "   Spiega cosa fa la funzione a livello di macrofunzione (logica, condizioni, comportamento in guasto).\n"
        "2. Elenca le DIFFERENZE funzionali e prestazionali REALI tra le configurazioni.\n"
        "   Una differenza è reale se cambia soprattutto la logica operativa, ma anche le soglie numeriche,\n"
        "   oppure il comportamento in guasto o eventualmente la diagnostica associata ai segnali.\n"
        "   NON sono differenze reali: codici documento diversi, nomi requisiti diversi,\n"
        "   stessa funzione descritta con parole diverse.\n"
        "3. Assegna uno score 0-100: 100=identiche, 0=completamente diverse.\n"
        "   Usa score >= 80 se le differenze sono solo formali o assenti.\n"
        "   Usa score < 60 solo per differenze funzionali/prestazionali concrete.\n"
        "4. Per ogni config indica una nota specifica se si comporta diversamente dalle altre.\n\n"
        "Rispondi SOLO con questo JSON (nessun testo prima o dopo):\n"
        "{\n"
        '  "descrizione": "Descrizione funzionale valida per tutte le configurazioni...",\n'
        '  "differenze": [\n'
        '    "VZI_Base ha soglia 750 kPa, VZ_FR ha soglia 800 kPa",\n'
        '    "VZI_ES non implementa il timeout di 35s presente nelle altre config"\n'
        "  ],\n"
        '  "score": 85,\n'
        '  "config_note": {\n'
        f"{config_note_template}\n"
        "  }\n"
        "}"
    )

    raw = _call_ollama(prompt, num_predict=_token_budget(1400))
    log.debug(f"  [LLM raw] {raw[:400]}")

    rec = parse_json_relaxed(
        raw, campi_testo=("descrizione", "score", "differenze")
    )
    if rec:
        data = dict(rec.data)
        # Sanity
        data.setdefault("descrizione", "")
        data.setdefault("differenze", [])
        data.setdefault("score", 50)
        data.setdefault("config_note", {})

        if isinstance(data["differenze"], str):
            # Risposta troncata o fuori formato: una sola differenza
            data["differenze"] = (
                [data["differenze"].strip()] if data["differenze"].strip()
                else []
            )
        if not isinstance(data["config_note"], dict):
            data["config_note"] = {}

        score = data["score"]
        try:
            score = int(float(score))
        except (TypeError, ValueError):
            score = 50
        data["score"] = score if 0 <= score <= 100 else 50

        # Normalizza config_note
        for n in all_names:
            data["config_note"].setdefault(n, "")

        if rec.truncated:
            data["descrizione"] = _chiudi_frase(str(data["descrizione"]))
            log.info(
                f"  [LLM] {func_id}: risposta troncata dal limite di token "
                f"— contenuto recuperato ({rec.method})"
            )
        return data

    if not _e_errore_ai(raw):
        log.warning(f"  Parsing LLM fallito — raw: {raw[:200]!r}")

    # Fallback incerto
    return {
        "descrizione": "Analisi non disponibile.",
        "differenze": [],
        "score": 50,
        "config_note": {n: "" for n in all_names},
    }


# ---------------------------------------------------------------------------
# Decisione colore
# ---------------------------------------------------------------------------

def _decide(score: int, n_configs: int) -> bool | None:
    """
    Regola semplice basata solo sullo score LLM:
      score >= SCORE_GREEN (80) → False  = VERDE
      score <  SCORE_RED   (60) → True   = ROSSO
      altrimenti               → None   = NERO
    Unica configurazione → sempre NERO (nessun confronto possibile).
    """
    if n_configs <= 1:
        return None
    if score >= _SCORE_GREEN:
        return False
    if score < _SCORE_RED:
        return True
    return None


# ---------------------------------------------------------------------------
# Formattazione testo cella
# ---------------------------------------------------------------------------

def _format_cell(
    config_name: str,
    llm: dict,
    decision: bool | None,
    n_configs: int,
    det_hints: list[str],
) -> str:
    """
    Testo cella diretto e leggibile:

      [Descrizione funzionale — 2-3 frasi]

      [Se differenze:]
      Differenze rilevate:
        • ...
        • ...
      Questa configurazione: [nota specifica se presente]

      [Se nessuna differenza:]
      Tutte le configurazioni implementano questa funzione in modo equivalente.

      [Nota parametrica se ci sono hint deterministici rilevanti]

      Score equivalenza: XX/100
    """
    parts = []

    descrizione = llm.get("descrizione", "").strip()
    if descrizione:
        parts.append(descrizione)

    differenze  = llm.get("differenze", [])
    config_note = llm.get("config_note", {})
    nota        = config_note.get(config_name, "").strip()
    score       = llm.get("score", 50)

    if n_configs <= 1:
        parts.append("\nUnica configurazione disponibile.")
    elif differenze:
        parts.append("\nDifferenze tra configurazioni:")
        for d in differenze:
            parts.append(f"  • {d}")
        if nota:
            parts.append(f"\nQuesta configurazione ({config_name}): {nota}")
    else:
        parts.append(
            "\nTutte le configurazioni implementano questa funzione "
            "in modo equivalente."
        )
        if nota:
            parts.append(f"Nota ({config_name}): {nota}")

    # Hint deterministici solo se ci sono differenze reali (non inquinare celle verdi)
    if det_hints and decision is True:
        rilevanti = [h for h in det_hints if any(
            kw in h.lower() for kw in ["kpa", "km/h", "kv", "ms", "timeout", "timer"]
        )]
        if rilevanti:
            parts.append("\nValori parametrici diversi rilevati:")
            for h in rilevanti[:3]:
                parts.append(f"  • {h}")

    if decision is None and n_configs > 1:
        parts.append("\n⚪ Caso borderline — revisione manuale raccomandata.")

    if n_configs > 1:
        parts.append(f"\nScore equivalenza: {score}/100")

    return "\n".join(parts)


# ---------------------------------------------------------------------------
# Logging
# ---------------------------------------------------------------------------

def _log_result(
    config_name: str,
    score: int,
    decision: bool | None,
    differenze: list,
) -> None:
    label = (
        "🟢 VERDE"  if decision is False else
        "🔴 ROSSO"  if decision is True  else
        "⚫ NERO"
    )
    log.info(f"  [{config_name}] {label} | score={score} | diff={len(differenze)}")


# ---------------------------------------------------------------------------
# Cache e API pubblica
# ---------------------------------------------------------------------------

_group_cache: dict[tuple[str, str], dict] = {}


def synthesize_with_comparison(
    func_id: str,
    func_desc: str,
    doc_id: str,
    config_name: str,
    page_number: int,
    page_text: str,
    all_config_texts: list[ConfigText],
    parsed_list: list[ParsedFunction] | None = None,
    det_report: dict | None = None,
) -> SynthesisResult:
    """
    Punto di ingresso principale.
    Una sola chiamata Ollama per gruppo; cache per le config successive.
    """
    if not page_text.strip():
        return SynthesisResult(
            text="[Testo non disponibile per questa pagina]",
            has_differences=None,
        )

    if det_report is None:
        det_report = {"any_objective_differences": False, "all_differences_summary": []}

    # De-duplica hints deterministici (le coppie pairwise duplicano le voci)
    seen: set[str] = set()
    det_hints: list[str] = []
    for item in det_report.get("all_differences_summary", []):
        if item not in seen:
            seen.add(item)
            det_hints.append(item)

    valid_texts = [ct for ct in all_config_texts if ct.text.strip()]
    n_configs   = len(valid_texts)

    # ── Unica configurazione ──────────────────────────────────────────────
    if n_configs <= 1:
        log.info(f"  [{config_name}] Unica configurazione")
        # Usa il LLM solo per la descrizione, nessun confronto
        llm = _ask_ollama_group(func_id, func_desc, valid_texts, [])
        cell = _format_cell(config_name, llm, None, 1, [])
        return SynthesisResult(text=cell, has_differences=None, score=llm.get("score"))

    # ── Cache / chiamata Ollama ───────────────────────────────────────────
    cache_key = (func_id, doc_id)
    if cache_key not in _group_cache:
        log.info(f"  Ollama: analisi '{func_id}' ({n_configs} config)...")
        llm = _ask_ollama_group(func_id, func_desc, valid_texts, det_hints)
        _group_cache[cache_key] = llm
        log.info(
            f"  ✅ Cache — score={llm.get('score')} "
            f"diff={len(llm.get('differenze', []))}"
        )
    else:
        llm = _group_cache[cache_key]
        log.info(f"  [{config_name}] Da cache (score={llm.get('score')})")

    score    = llm.get("score", 50)
    decision = _decide(score, n_configs)
    cell     = _format_cell(config_name, llm, decision, n_configs, det_hints)

    _log_result(config_name, score, decision, llm.get("differenze", []))

    return SynthesisResult(
        text=cell,
        has_differences=decision,
        uncertain=(decision is None),
        score=score,
        technical_differences=llm.get("differenze", []),
        det_summary=det_hints,
    )

# ---------------------------------------------------------------------------
# RIASSUNTO DELLA FUNZIONE — usato per la cella VZI_Base
# ---------------------------------------------------------------------------

# Cache dei riassunti: {(func_id, doc_id, config_name): testo}
_summary_cache: dict[tuple[str, str, str], str] = {}


def summarize_function(
    func_id: str,
    func_desc: str,
    doc_id: str,
    config_name: str,
    text: str,
) -> str:
    """
    Riassunto in italiano della funzione per UNA configurazione.

    Sostituisce il dump integrale del testo di sezione nella cella
    VZI_Base: la cella diventa leggibile senza aprire il PDF.

    UNA sola chiamata LLM per (func_id, doc_id, config). Nel caso
    normale — base presente — e' una chiamata per gruppo, perche' le
    altre configurazioni non vengono piu' riassunte ma solo confrontate
    in modo deterministico.
    """
    if not (text or "").strip():
        return "[Testo della sezione non disponibile]"

    key = (func_id.lower(), doc_id.lower(), config_name)
    if key in _summary_cache:
        return _summary_cache[key]

    n_frasi   = getattr(cfg, "FUNC_SUMMARY_SENTENCES", 5)
    in_chars  = getattr(cfg, "FUNC_SUMMARY_INPUT_CHARS", 6000)
    max_chars = getattr(cfg, "FUNC_SUMMARY_MAX_CHARS", 1200)

    prompt = (
        "Sei un tecnico ferroviario esperto di sistemi ETR1000.\n"
        f"Riassumi la funzione '{func_id}' ({func_desc}) come e' descritta "
        f"nel documento della configurazione {config_name}.\n\n"
        f"--- TESTO DELLA SEZIONE ---\n{text[:in_chars]}\n\n"
        "REGOLE DEL RIASSUNTO\n"
        f"1. Scrivi {n_frasi} frasi al massimo, in italiano tecnico, "
        "in un unico paragrafo discorsivo. Niente elenchi puntati.\n"
        "2. Riporta, nell'ordine: a) lo SCOPO della funzione; "
        "b) la LOGICA operativa e le condizioni di attivazione; "
        "c) le SOGLIE e i TEMPI con i loro valori numerici; "
        "d) il COMPORTAMENTO IN GUASTO e la diagnostica associata.\n"
        "3. Cita i valori numerici ESATTI che trovi nel testo "
        "(soglie, timer, tensioni, velocita'). Non arrotondare, "
        "non inventare valori che non compaiono nel testo.\n"
        "4. NON citare codici di documento, numeri di revisione, "
        "numeri di pagina, identificativi dei requisiti.\n"
        "5. NON premettere frasi come 'Il testo descrive...'. "
        "Vai diretto al contenuto tecnico.\n\n"
        'Rispondi SOLO con questo JSON:\n{"riassunto": "..."}'
    )

    raw = _call_ollama(prompt, num_predict=_token_budget(max_chars))
    out = ""
    rec = parse_json_relaxed(raw, campi_testo=("riassunto",))
    if rec:
        out = str(rec.data.get("riassunto") or "").strip()
        if rec.truncated and out:
            # Il modello e' stato interrotto dal limite di token: il testo
            # prodotto fino a quel punto e' valido e viene conservato,
            # chiuso sull'ultima frase completa.
            out = _chiudi_frase(out)
            log.info(
                f"  [Summary] {func_id} / {config_name}: risposta troncata "
                f"dal limite di token — riassunto recuperato "
                f"({rec.method})"
            )
    elif not _e_errore_ai(raw):
        log.warning(
            f"  [Summary] {func_id} / {config_name}: risposta del modello "
            f"non interpretabile — raw: {raw[:200]!r}"
        )

    if not out:
        # Fallback deterministico: prime righe significative della sezione
        out = " ".join(
            l.strip() for l in text.splitlines() if len(l.strip()) > 25
        )[:max_chars]
        log.info(
            f"  [Summary] {func_id} / {config_name}: riassunto LLM non "
            f"disponibile, usato estratto testuale"
        )

    if len(out) > max_chars:
        out = out[:max_chars].rsplit(" ", 1)[0] + " […]"

    _summary_cache[key] = out
    log.info(f"  [Summary] {func_id} / {config_name}: {len(out)} caratteri")
    return out


def clear_summary_cache() -> None:
    _summary_cache.clear()


def synthesize(
    func_id: str,
    func_desc: str,
    doc_id: str,
    config_name: str,
    page_number: int,
    page_text: str,
) -> str:
    """Versione semplificata senza confronto (compatibilità)."""
    first_lines = " ".join(
        line.strip() for line in page_text.splitlines()
        if len(line.strip()) > 20
    )[:400]
    return first_lines or "[Testo disponibile nel documento]"