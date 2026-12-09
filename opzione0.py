"""
opzione0.py — voci del terminale developer per l'aggiornamento del DB Flotte.

Percorsi guidati (guida visiva: GUIDA_AGGIORNAMENTO.html, procedura: USER.md):
    A  AGGIORNAMENTO   python opzione0.py               (= --aggiorna)
    P  PRIMO UTILIZZO  python opzione0.py --primo-utilizzo
    C  EXCEL COMPLETO  python opzione0.py --completo
    D  DATI PAGINA     python opzione0.py --web-data
    W  PAGINA WEB      python opzione0.py --web         (AVVIA_WEB.bat)
Voci avanzate: 0C (--crea-db-config), 0M (--memory), solo TOTAL (--total),
solo chiusura della voce P (--primo).

VOCE A — AGGIORNAMENTO (CONFIG aggiornato, Funzioni AI e Requisiti precedenti)
    STEP 1  stato precedente: MemoryDBFlotte1000.html o file Excel precedente
            (foglio CONFIG).
    STEP 2  file Excel con il foglio CONFIG aggiornato (i PDF aggiornati vanno
            in DB_ETR1000/DOC_FLOTTE).
    STEP 3  FRS cambiati (Codice e/o Rev).
    STEP 4  funzioni dell'indice di ogni FRS cambiato, confrontate con il
            foglio Funzioni (presenti / nuove).
    STEP 5  5.1 Rif. Pagina e Funzioni AI svuotati per le configurazioni del
                documento cambiato, Requisiti del documento precedente
                eliminati;
            5.2 nuovo Rif. Pagina calcolato e scritto;
            5.3 PAUSA: l'utente controlla/corregge i riferimenti nel file;
            5.4 Funzioni AI e Requisiti del nuovo documento, con il match
                ricalcolato (requisiti nuovi, eliminati, Description cambiata).
    STEP 6  nuovo MemoryDBFlotte1000.html in DB_ETR1000.
    STEP 7  (su richiesta) DBFlotte1000.html ricreata.

VOCE P — PRIMO UTILIZZO: Rif. Pagina (con controllo obbligatorio
dell'utente), Funzioni AI e Requisiti con la logica standard, poi memoria e
creazione forzata di DBFlotte1000.html.

VOCE C — file Excel già completo: solo memoria e pagina (se manca).

Le voci A e P salvano il punto raggiunto in db_config/aggiorna_state.json
(aggiorna_state.py): rilanciate con gli stessi file riprendono da li'.

All'avvio il file Excel viene copiato in "DB_FLOTTE HISTORY OPZ. 0/<data>/":
la copia resta solo se la voce termina con successo.
"""
from __future__ import annotations

import logging
import os
import re
import shutil
import sys
import textwrap
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Color, Font, PatternFill

import config as cfg
import config_db

log = logging.getLogger("opzione0")

YELLOW, RESET = "\033[93m", "\033[0m"
QUESTION_RIF = ("Posso controllare il file excel per valutare se tutte le funzioni "
                "con link hanno un riferimento di pagina?")
QUESTION_CHECK = ("Posso ricontrollare il file excel per valutare se le anomalie "
                  "sono state sanate?")

FONT_STATUS = Font(color="FF000000", bold=True)
FONT_X = Font(color="FFFF0000", bold=True)
FILL_WHITE = PatternFill(fill_type="solid", fgColor="FFFFFFFF")


class Aborted(Exception):
    """L'utente ha interrotto l'opzione (risposta «q»)."""


class Failed(Exception):
    """Una funzione dell'OPZIONE 0 TOTAL non è terminata con esito positivo."""


# ---------------------------------------------------------------------------
# Console
# ---------------------------------------------------------------------------

def say(msg: str = "") -> None:
    print(msg, flush=True)


W = 100   # larghezza dei riquadri in console


def banner(title: str, subtitle: str = "") -> None:
    """Titolo dell'opzione, in un riquadro doppio."""
    say("\n" + "═" * W)
    say(f"  {title}")
    if subtitle:
        for line in textwrap.wrap(subtitle, W - 4):
            say(f"  {line}")
    say("═" * W)


# Avanzamento complessivo dell'OPZIONE 0 TOTAL all'inizio di ogni STEP (lo STEP 4,
# il più lungo, mostra anche la propria percentuale per funzione)
# Step delle voci A e P: 1 stato precedente · 2 file Excel aggiornato · 3 FRS
# aggiornati · 4 funzioni nell'indice · 5.1-5.4 Rif. Pagina, Funzioni AI e
# Requisiti · 6 memoria · 7 pagina web (facoltativa)
STEP_PCT = {1: 0, 2: 2, 3: 4, 4: 6, "5.1": 10, "5.2": 14, "5.3": 22, "5.4": 30, 6: 96, 7: 99}


def step_header(n: int | str, title: str, what: list[str] = (), total: int = 7) -> None:
    """Intestazione di uno STEP con l'elenco di cosa succede."""
    pct = STEP_PCT.get(n) if total == 7 else int((int(n) - 1) * 100 / total)
    tag = f"[{pct:3d}%] " if pct is not None else ""
    say("\n" + f"┌─ {tag}STEP {n}/{total} · {title} ".ljust(W, "─"))
    if what:
        say("│  Cosa succede in questo step:")
        for w in what:
            lines = textwrap.wrap(w, W - 8) or [""]
            say(f"│    • {lines[0]}")
            for line in lines[1:]:
                say(f"│      {line}")
    say("└" + "─" * (W - 1))


def info(msg: str, level: int = 1) -> None:
    """Riga di avanzamento rientrata (level 1 = sotto lo step, 2 = elenco)."""
    say("  " * level + msg)


def item(msg: str, level: int = 2) -> None:
    say("  " * level + "• " + msg)


def done(msg: str) -> None:
    say(f"  ✔ {msg}")


# Riepilogo mostrato al termine dell'OPZIONE 0 TOTAL
REPORT: dict[str, object] = {}


# ---------------------------------------------------------------------------
# Storico del DB Flotte (cartella DB_FLOTTE HISTORY OPZ. 0)
# ---------------------------------------------------------------------------

class History:
    """
    All'avvio copia il file Excel del DB Flotte in
    <OPZ0_HISTORY_DIR>/<AAAA-MM-GG_hh-mm-ss>/. Se l'opzione non termina con
    successo (errore, interruzione, codice diverso da 0) la cartella con la
    copia viene cancellata.
    """

    def __init__(self, label: str):
        self.label = label
        self.folder: Path | None = None
        self.ok = False

    def __enter__(self) -> "History":
        src = Path(cfg.EXCEL_PATH)
        base = Path(getattr(cfg, "OPZ0_HISTORY_DIR", Path(__file__).with_name("DB_FLOTTE HISTORY OPZ. 0")))
        stamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
        folder = base / stamp
        n = 1
        while folder.exists():
            n += 1
            folder = base / f"{stamp}_{n}"
        try:
            folder.mkdir(parents=True)
            shutil.copy2(src, folder / src.name)
            self.folder = folder
            info(f"🗂  Copia del DB Flotte salvata nello storico: {folder / src.name}")
            info("   (resta solo se l'opzione termina con successo)")
        except OSError as exc:
            shutil.rmtree(folder, ignore_errors=True)
            log.warning(f"Copia del DB Flotte nello storico non riuscita: {exc}")
            yellow(f"  ⚠ Copia del DB Flotte in «{base.name}» non riuscita ({exc}): proseguo senza storico.")
        return self

    def __exit__(self, exc_type, exc, tb) -> bool:
        if self.folder is None:
            return False
        if self.ok and exc_type is None:
            info(f"🗂  Storico DB Flotte conservato: {self.folder}")
        else:
            shutil.rmtree(self.folder, ignore_errors=True)
            info(f"🗑  {self.label} non completata: copia nello storico eliminata ({self.folder.name}).")
        return False


def yellow(msg: str) -> None:
    """Istruzioni per l'utente: in giallo."""
    for line in str(msg).splitlines() or [""]:
        print(f"{YELLOW}{line}{RESET}", flush=True)


def ask_go(question: str, extra: dict[str, str] | None = None) -> str:
    """
    Attende la conferma dell'utente: «S» per continuare, «q» per
    interrompere, oppure una delle chiavi di 'extra' (es. C = correggi).
    """
    keys = {"s": "S"} | {k.lower(): k for k in (extra or {})}
    hint = "S = sì" + "".join(f", {k} = {v}" for k, v in (extra or {}).items()) + ", q = interrompi"
    while True:
        try:
            v = input(f"{YELLOW}  ➜ {question} [{hint}]: {RESET}").strip().lower()
        except EOFError:
            raise Aborted()
        if v in ("s", "si", "sì", "y", "yes"):
            return "S"
        if v in ("q", "esci", "exit"):
            raise Aborted()
        if v in keys:
            return keys[v]
        yellow("    Risposta non valida: scrivi S quando hai finito di modificare il file Excel.")


# ---------------------------------------------------------------------------
# Stili delle celle "Funzioni AI"
# ---------------------------------------------------------------------------

def fill_link_missing() -> PatternFill:
    theme = getattr(cfg, "FILL_LINK_MISSING_THEME", None)
    if theme:
        return PatternFill(fill_type="solid", fgColor=Color(theme=theme[0], tint=theme[1]))
    return PatternFill(fill_type="solid", fgColor="FF" + cfg.FILL_LINK_MISSING_RGB)


def fill_not_present() -> PatternFill:
    return PatternFill(fill_type="solid", fgColor="FF" + getattr(cfg, "FILL_NOT_PRESENT_RGB", "FFFF00"))


def txt_link_missing() -> str:
    return getattr(cfg, "FUNC_TXT_LINK_MISSING", "LINK DOCUMENTALE NON INSERITO")


def txt_not_present() -> str:
    return getattr(cfg, "FUNC_TXT_NOT_PRESENT", "FUNZIONE NON PRESENTE")


def txt_invalid() -> str:
    return getattr(cfg, "RIF_PAGINA_INVALID_TXT", "X")


def _status(cell, text: str, fill: PatternFill) -> None:
    cell.value = text
    cell.font = FONT_STATUS
    cell.fill = fill
    cell.alignment = Alignment(wrap_text=True, vertical="top")


def set_link_missing(cell) -> None:
    _status(cell, txt_link_missing(), fill_link_missing())


def set_not_present(cell) -> None:
    _status(cell, txt_not_present(), fill_not_present())


def set_empty_white(cell) -> None:
    cell.value = None
    cell.fill = FILL_WHITE


def set_invalid_x(cell) -> None:
    cell.value = txt_invalid()
    cell.font = FONT_X
    cell.alignment = Alignment(horizontal="center", vertical="top")


def is_white(cell) -> bool:
    f = cell.fill
    if f is None or f.fill_type in (None, "none"):
        return True
    c = f.fgColor
    if c is None:
        return True
    if c.type == "rgb":
        return str(c.rgb).upper()[-6:] == "FFFFFF" or str(c.rgb) == "00000000"
    if c.type == "theme":
        return c.theme == 0 and not (c.tint or 0)
    return False


# ---------------------------------------------------------------------------
# Foglio Funzioni: blocchi funzione → documento
# ---------------------------------------------------------------------------

def _str(v) -> str:
    if v is None:
        return ""
    if "formula" in type(v).__name__.lower():
        return ""
    return str(v).strip()


def norm(text: str) -> str:
    return re.sub(r"\s+", " ", str(text or "")).strip().lower()


def _is_rif(label: str) -> bool:
    low = norm(label)
    return low.startswith("rif") or low == "pagina"


def _is_ai(label: str) -> bool:
    return norm(label) == "funzioni ai"


def has_link(ws, row: int, col: int) -> bool:
    """La cella Link contiene una formula o un testo (anche non valido)."""
    if not row:
        return False
    v = ws.cell(row, col).value
    if v is None:
        return False
    s = str(v).strip()
    return bool(s) and s not in ("\\", "/")


def page_number(value) -> int | None:
    """Numero di pagina se la cella contiene solo un numero, altrimenti None."""
    if value is None:
        return None
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return int(value) if value > 0 and float(value).is_integer() else None
    s = str(value).strip()
    return int(s) if re.fullmatch(r"\d+", s) and int(s) > 0 else None


@dataclass
class Block:
    func_id: str
    func_desc: str
    func_row: int
    doc_id: str
    cart: str
    link_row: int
    rif_row: int = 0
    ai_row: int = 0
    extra_rows: list[int] = field(default_factory=list)


@dataclass
class Sheet:
    blocks: list[Block]
    config_cols: dict[str, int]          # {nome configurazione: colonna}

    def col(self, config: str) -> int:
        n = norm(config)
        return next((c for k, c in self.config_cols.items() if norm(k) == n), 0)

    def find(self, func_id: str, doc_id: str) -> Block | None:
        f, d = norm(func_id), norm(doc_id)
        return next((b for b in self.blocks if norm(b.func_id) == f and norm(b.doc_id) == d), None)

    def with_doc(self, doc_id: str) -> list[Block]:
        d = norm(doc_id)
        return [b for b in self.blocks if norm(b.doc_id) == d]


def parse_funzioni(ws) -> Sheet:
    from excel_scanner import _build_header_map
    hm = _build_header_map(ws)
    id_col, desc_col, cart_col = hm["id"], hm["funzione"], hm["doc_cartella"]
    doc_col, info_col = hm["doc_id"], hm["info_doc"]
    config_cols = {}
    for c in range(info_col + 1, ws.max_column + 1):
        name = _str(ws.cell(1, c).value)
        if name:
            config_cols[name.replace("\n", " / ")] = c
    blocks: list[Block] = []
    func_id = func_desc = ""
    func_row = 0
    cur: Block | None = None
    invalid = {"", "\\", "/", "tbd"}
    for row in range(2, ws.max_row + 1):
        v_id = _str(ws.cell(row, id_col).value)
        if v_id:
            func_id, func_desc, func_row, cur = v_id, _str(ws.cell(row, desc_col).value), row, None
            continue
        if not func_id:
            continue
        v_cart = _str(ws.cell(row, cart_col).value)
        v_doc = _str(ws.cell(row, doc_col).value)
        if v_cart and v_doc:
            cur = None
            if v_doc.lower() not in invalid:
                cur = Block(func_id, func_desc, func_row, v_doc, v_cart, row)
                blocks.append(cur)
            continue
        if cur is None:
            continue
        label = _str(ws.cell(row, info_col).value)
        if not label:
            continue
        if _is_rif(label) and not cur.rif_row:
            cur.rif_row = row
        elif _is_ai(label) and not cur.ai_row:
            cur.ai_row = row
        else:
            cur.extra_rows.append(row)
    return Sheet(blocks, config_cols)


# ---------------------------------------------------------------------------
# Foglio Requisiti
# ---------------------------------------------------------------------------

def clear_requisiti(ws_req, items: set[tuple[str, str, str]]) -> tuple[int, int]:
    """
    Svuota, nel foglio Requisiti, le celle della configurazione dei requisiti
    estratti dal documento (col C = DOC ID) sotto la funzione, e toglie la
    configurazione dall'elenco di col E. Se la riga non ha piu' celle di
    configurazione compilate viene eliminata. items = {(func, doc, config)}.
    Ritorna (celle svuotate, righe eliminate).
    """
    if ws_req is None or not items:
        return 0, 0
    import requisiti_writer as RW
    writer = RW.RequisitiWriter(ws_req)
    by_func: dict[str, dict[str, set[str]]] = {}
    for f, d, c in items:
        by_func.setdefault(f, {}).setdefault(norm(d), set()).add(norm(c))
    cleared = deleted = 0
    for func, docs in by_func.items():
        func_row = writer.func_rows.get(RW._norm(func))
        if not func_row:
            continue
        func_docs = {norm(x) for x in writer.func_docs.get(RW._norm(func), [])}
        end = writer._block_end(func_row)
        to_delete = []
        for row in range(func_row + 1, end + 1):
            if _str(ws_req.cell(row, cfg.REQ_FUNC_ID_COL).value):
                break
            frs = norm(_str(ws_req.cell(row, cfg.REQ_FRS_COL).value))
            if frs:
                configs = docs.get(frs)
            elif len(func_docs) == 1 and next(iter(func_docs)) in docs:
                configs = docs[next(iter(func_docs))]
            else:
                configs = None
            if not configs:
                continue
            touched = False
            for name_n, col in writer.config_cols.items():
                if norm(name_n) in configs and ws_req.cell(row, col).value not in (None, ""):
                    ws_req.cell(row, col).value = None
                    cleared += 1
                    touched = True
            listed = [x.strip() for x in str(ws_req.cell(row, cfg.REQ_CONFIG_COL).value or "").split(",") if x.strip()]
            keep = [x for x in listed if norm(x) not in configs]
            if len(keep) != len(listed):
                _write_config_list(ws_req.cell(row, cfg.REQ_CONFIG_COL), keep)
                touched = True
            if touched and not any(_str(ws_req.cell(row, col).value) for col in writer.config_cols.values()):
                to_delete.append(row)
        for row in reversed(to_delete):
            ws_req.delete_rows(row, 1)
            deleted += 1
        if to_delete:
            writer._scan_level1()
    return cleared, deleted


def _write_config_list(cell, configs: list[str]) -> None:
    import config_colors
    import requisiti_writer as RW
    if not configs:
        cell.value = None
        return
    if RW._RICH and len(configs) > 1:
        blocks = []
        for i, c in enumerate(configs):
            if i:
                blocks.append(RW.TextBlock(RW.InlineFont(color="FF000000", b=True), ", "))
            blocks.append(RW.TextBlock(RW.InlineFont(color=config_colors.color_for(c), b=True), c))
        cell.value = RW.CellRichText(*blocks)
    else:
        cell.value = ", ".join(configs)
        cell.font = Font(color=config_colors.color_for(configs[0]), bold=True)


def requisiti_dirty(ws_req, items: set[tuple[str, str, str]]) -> set[tuple[str, str, str]]:
    """Elementi (func, doc, config) che hanno ancora celle nel foglio Requisiti."""
    if ws_req is None or not items:
        return set()
    import requisiti_writer as RW
    writer = RW.RequisitiWriter(ws_req)
    out = set()
    for f, d, c in items:
        func_row = writer.func_rows.get(RW._norm(f))
        col = writer.config_cols.get(RW._norm(c))
        if not func_row:
            continue
        func_docs = {norm(x) for x in writer.func_docs.get(RW._norm(f), [])}
        for row in range(func_row + 1, writer._block_end(func_row) + 1):
            if _str(ws_req.cell(row, cfg.REQ_FUNC_ID_COL).value):
                break
            frs = norm(_str(ws_req.cell(row, cfg.REQ_FRS_COL).value))
            if frs != norm(d) and not (not frs and func_docs == {norm(d)}):
                continue
            listed = {norm(x) for x in str(ws_req.cell(row, cfg.REQ_CONFIG_COL).value or "").split(",")}
            if (col and _str(ws_req.cell(row, col).value)) or norm(c) in listed:
                out.add((f, d, c))
                break
    return out


def _req_status(text: str) -> str:
    """Esito sintetico di una cella di configurazione del foglio Requisiti."""
    t = _str(text)
    if not t:
        return ""
    u = t.upper()
    if u.startswith("MATCHED"):
        return "MATCHED"
    if u.startswith("MISS"):
        return t.splitlines()[0].strip()
    if u.startswith("DESCRIPTION"):
        return "testo"
    return "DIFF"


def snapshot_requisiti(ws_req, groups: set[tuple[str, str]]) -> dict:
    """
    Requisiti attuali dei gruppi (FUNC ID, DOC ID): {"func||doc": {req: {config: testo}}}.
    Fotografia presa prima della pulizia, per il confronto prima → ora della voce A.
    """
    out: dict[str, dict] = {}
    if ws_req is None or not groups:
        return out
    import requisiti_writer as RW
    writer = RW.RequisitiWriter(ws_req)
    for func, doc in groups:
        rows = out.setdefault(f"{func}||{doc}", {})
        func_row = writer.func_rows.get(RW._norm(func))
        if not func_row:
            continue
        func_docs = {norm(x) for x in writer.func_docs.get(RW._norm(func), [])}
        for row in range(func_row + 1, writer._block_end(func_row) + 1):
            if _str(ws_req.cell(row, cfg.REQ_FUNC_ID_COL).value):
                break
            frs = norm(_str(ws_req.cell(row, cfg.REQ_FRS_COL).value))
            if frs != norm(doc) and not (not frs and func_docs == {norm(doc)}):
                continue
            req = _str(ws_req.cell(row, cfg.REQ_NUMBER_COL).value)
            if not req:
                continue
            rows[req] = {name: _str(ws_req.cell(row, col).value)
                         for name, col in writer.config_cols.items()
                         if _str(ws_req.cell(row, col).value)}
    return out


def report_requisiti(before: dict) -> dict:
    """
    Confronto prima → ora dei requisiti dei documenti aggiornati: requisiti nuovi,
    eliminati, con testo cambiato e con esito di match cambiato. Ritorna i totali.
    """
    tot = {"nuovi": 0, "eliminati": 0, "testo": 0, "match": 0}
    if not before:
        return tot
    wb = load()
    ws_req = wb[cfg.SHEET_REQUISITI] if cfg.SHEET_REQUISITI in wb.sheetnames else None
    groups = {tuple(k.split("||", 1)) for k in before}
    after = snapshot_requisiti(ws_req, groups)
    info("📋 Requisiti dei documenti aggiornati (prima → ora):")
    lines = 0
    for key in sorted(before):
        b, a = before.get(key) or {}, after.get(key) or {}
        if not a and not b:
            continue
        new = sorted(set(a) - set(b))
        gone = sorted(set(b) - set(a))
        text, match = [], []
        for r in sorted(set(a) & set(b)):
            for c in sorted(set(a[r]) | set(b[r])):
                tb, ta = b[r].get(c, ""), a[r].get(c, "")
                if tb == ta:
                    continue
                sb, sa = _req_status(tb), _req_status(ta)
                if sb != sa:
                    match.append(f"{r} [{c}] {sb or 'vuoto'} → {sa or 'vuoto'}")
                else:
                    text.append(f"{r} [{c}]")
        tot["nuovi"] += len(new)
        tot["eliminati"] += len(gone)
        tot["testo"] += len(text)
        tot["match"] += len(match)
        func, doc = key.split("||", 1)
        item(f"{func} · {doc}: {len(a)} requisiti — {len(new)} nuovi, {len(gone)} eliminati, "
             f"{len(text)} testi cambiati, {len(match)} esiti di match cambiati")
        for label, vals in (("nuovo", new), ("eliminato", gone), ("testo cambiato", text), ("match", match)):
            for v in vals[:8]:
                if lines < 120:
                    info(f"      {label}: {v}", 2)
                    lines += 1
            if len(vals) > 8 and lines < 120:
                info(f"      … e altri {len(vals) - 8} ({label})", 2)
                lines += 1
    REPORT["req_diff"] = tot
    return tot


# ---------------------------------------------------------------------------
# Workbook
# ---------------------------------------------------------------------------

def load(data_only: bool = False):
    while True:
        try:
            return load_workbook(str(cfg.EXCEL_PATH), data_only=data_only)
        except PermissionError:
            yellow(f"  Il file Excel {cfg.EXCEL_PATH.name} è bloccato: chiudilo in Excel.")
            ask_go("Ho chiuso il file Excel, posso riprovare?")


def save(wb) -> None:
    """Salva il DB Flotte (la prima volta archivia la versione precedente in _OLD)."""
    import interrupt_guard
    import old_archive
    from funzioni_ai_filter import _save_atomic
    old_archive.archive_before_save(Path(cfg.EXCEL_PATH))
    while True:
        try:
            with interrupt_guard.protected():
                _save_atomic(wb, Path(cfg.EXCEL_PATH))
            say(f"  💾 File Excel salvato: {cfg.EXCEL_PATH}")
            return
        except PermissionError:
            yellow(f"  Il file Excel {cfg.EXCEL_PATH.name} è aperto in Excel e non può essere salvato.\n"
                   "  Salva e chiudi il file in Excel, poi conferma.")
            ask_go("Ho chiuso il file Excel, posso salvare?")


# ---------------------------------------------------------------------------
# Elementi impattati
# ---------------------------------------------------------------------------

@dataclass
class Target:
    """Una funzione di un documento FRS cambiato, per una configurazione."""
    func_id: str
    doc_id: str
    config: str
    file: Path | None = None
    state: str = ""          # "missing" (caso 1) | "check" (da Rif. Pagina) | "not_present" (caso 2) | "ok" (caso 3)
    url: str = ""

    @property
    def key(self) -> tuple[str, str, str]:
        return (self.func_id, self.doc_id, self.config)

    def label(self) -> str:
        return f"{self.func_id} · {self.doc_id} · {self.config}"


def _locate_file(ch: config_db.Change, sd) -> Path | None:
    if not ch.new_code:
        return None
    p = config_db.find_file(ch.config, ch.category, ch.new_code, ch.ext)
    if p:
        return p
    if getattr(cfg, "OPZIONE0_DOWNLOAD_CHECK", False) and sd is not None:
        import rif_pagina
        import url_builder
        url = url_builder.build(sd, ch.doc_id, ch.config, 0, doc_cartella="CONFIG")
        return rif_pagina.resolve_pdf(url) if url else None
    return None


def _url(sd, doc_id: str, config: str, cart: str) -> str:
    if sd is None:
        return ""
    try:
        import url_builder
        return url_builder.build(sd, doc_id, config, 0, doc_cartella=cart) or ""
    except Exception:
        return ""


# ---------------------------------------------------------------------------
# Funzioni nell'indice dei documenti FRS aggiornati
# ---------------------------------------------------------------------------

def step_index(changes: list[config_db.Change], sd) -> dict:
    """
    Legge l'indice di ogni FRS aggiornato (come la voce 2) e presenta all'utente,
    documento per documento, le funzioni trovate: quelle già presenti nel foglio
    Funzioni (verranno aggiornate) e quelle dell'indice che il foglio non contiene.
    """
    frs = [c for c in changes if c.is_frs]
    step_header(4, f"Funzioni nell'indice dei documenti aggiornati ({len(frs)} FRS)", [
        "Per ogni FRS aggiornato il programma legge l'indice del PDF e ti mostra le funzioni trovate.",
        f"✔ = funzione già presente nel foglio «{cfg.SHEET_FUNZIONI}»: Rif. Pagina, Funzioni AI e Requisiti "
        "della configurazione vengono ricalcolati negli step successivi.",
        f"✚ = funzione dell'indice non presente nel foglio «{cfg.SHEET_FUNZIONI}» (per aggiungerla: voce 2, "
        "foglio «Index Funzioni»).",
    ])
    out = {"docs": 0, "presenti": 0, "nuove": 0, "assenti": 0}
    if not frs:
        info("Nessun FRS aggiornato.")
        return out
    import index_funzioni
    sh = parse_funzioni(load(data_only=True)[cfg.SHEET_FUNZIONI])
    for ch in frs:
        f = _locate_file(ch, sd)
        info(f"📄 {ch.describe()}")
        if not f:
            yellow(f"      ⚠ PDF non trovato in {cfg.USER_DOCS_FOLDER}/"
                   + config_db.relative_path(ch.config, ch.category, ch.new_code or '?', ch.ext).rsplit('/', 1)[0]
                   + ": copia il PDF aggiornato nella cartella sincronizzata.")
            continue
        try:
            status, funcs = index_funzioni.analyze_document(f)
        except Exception as exc:
            status, funcs = f"errore: {exc}", []
        out["docs"] += 1
        top = [x for x in funcs if x.level == 1] or funcs
        item(f"file {f.name}: {len(top)} funzioni nell'indice" + ("" if funcs else f" ({status})"))
        blocks = sh.with_doc(ch.doc_id)
        used: set[int] = set()
        for b in blocks:
            m = index_funzioni.find_match(b.func_desc, funcs) if b.func_desc else None
            if m is None:
                m = index_funzioni.find_match(b.func_id.replace("_", " "), funcs)
            if m is not None:
                used.add(id(m))
                out["presenti"] += 1
                info(f"      ✔ {b.func_id:<34} → {m.index} {m.title}  (pag. {m.page})", 2)
            else:
                out["assenti"] += 1
                info(f"      ✖ {b.func_id:<34} non trovata nell'indice (Rif. Pagina da verificare)", 2)
        new = [x for x in top if id(x) not in used]
        out["nuove"] += len(new)
        for x in new[:25]:
            info(f"      ✚ {x.index} {x.title}  (pag. {x.page}) — non presente nel foglio {cfg.SHEET_FUNZIONI}", 2)
        if len(new) > 25:
            info(f"      … e altre {len(new) - 25}", 2)
    REPORT["indice"] = out
    done(f"Funzioni dell'indice: {out['presenti']} già presenti nel foglio, {out['nuove']} non presenti, "
         f"{out['assenti']} funzioni del foglio non trovate nell'indice")
    return out


# ---------------------------------------------------------------------------
# STEP 1
# ---------------------------------------------------------------------------

def step1(changes: list[config_db.Change], sd) -> tuple[list[Target], list[dict]]:
    step_header("5.1", "Pulizia delle funzioni dei documenti aggiornati", [
        "FRS con il file nella cartella <configurazione>/CONFIG/FRS: Rif. Pagina e Funzioni AI svuotati "
        "(sfondo bianco), da ricalcolare.",
        f"FRS senza file o senza link: Funzioni AI = «{txt_link_missing()}».",
        "Foglio Requisiti: le righe del documento aggiornato sotto la funzione vengono svuotate per TUTTE le "
        "configurazioni (prima ne viene presa una fotografia): allo step 5.4 i requisiti vengono riestratti dai "
        "documenti attuali e il match ricalcolato, così non restano righe del documento precedente.",
        f"Documenti NON FRS aggiornati: «{txt_invalid()}» rossa in Rif. Pagina, da sostituire a mano.",
    ])
    wb = load()
    ws = wb[cfg.SHEET_FUNZIONI]
    ws_req = wb[cfg.SHEET_REQUISITI] if cfg.SHEET_REQUISITI in wb.sheetnames else None
    sh = parse_funzioni(ws)
    targets: list[Target] = []
    anomalies: list[dict] = []
    req_items: set[tuple[str, str, str]] = set()
    for ch in changes:
        col = sh.col(ch.config)
        blocks = sh.with_doc(ch.doc_id)
        info(f"📄 {ch.describe()}")
        if not blocks or not col:
            item("nessuna funzione collegata nel foglio Funzioni: niente da fare")
            continue
        if ch.is_frs:
            f = _locate_file(ch, sd)
            item(f"file presente: {f.name}" if f else "file NON presente nella cartella "
                 + config_db.relative_path(ch.config, ch.category, ch.new_code or '?', ch.ext).rsplit('/', 1)[0])
            n_check = n_missing = 0
            for b in blocks:
                t = Target(b.func_id, b.doc_id, ch.config, f, url=_url(sd, b.doc_id, ch.config, b.cart))
                link = has_link(ws, b.link_row, col)
                if b.rif_row:
                    ws.cell(b.rif_row, col).value = None
                if f and link:
                    t.state = "check"
                    n_check += 1
                    if b.ai_row:
                        set_empty_white(ws.cell(b.ai_row, col))
                else:
                    t.state = "missing"
                    n_missing += 1
                    if not f and link:
                        ws.cell(b.link_row, col).value = None
                    if b.ai_row:
                        set_link_missing(ws.cell(b.ai_row, col))
                targets.append(t)
                for name in sh.config_cols:
                    req_items.add((b.func_id, b.doc_id, name))
            item(f"{len(blocks)} funzioni: {n_check} da ricalcolare, {n_missing} «{txt_link_missing()}»")
        else:
            n = 0
            for b in blocks:
                if not has_link(ws, b.link_row, col) or not b.rif_row:
                    continue
                set_invalid_x(ws.cell(b.rif_row, col))
                anomalies.append({"func": b.func_id, "doc": b.doc_id, "config": ch.config,
                                  "cell": ws.cell(b.rif_row, col).coordinate, "change": ch.describe()})
                n += 1
            item(f"documento non FRS: {n} riferimenti di pagina invalidati con la {txt_invalid()} rossa")
    REPORT["req_before"] = snapshot_requisiti(ws_req, {(f, d) for f, d, _ in req_items})
    cleared, deleted = clear_requisiti(ws_req, req_items)
    info(f"📋 Foglio Requisiti: {cleared} celle svuotate, {deleted} righe eliminate")
    REPORT["requisiti"] = (cleared, deleted)
    missing = [t for t in targets if t.state == "missing"]
    if missing:
        yellow(f"\n  ℹ {len(missing)} funzioni senza documento o senza link → «{txt_link_missing()}» in Funzioni AI:")
        for t in missing[:30]:
            yellow(f"      • {t.label()}" + ("" if not t.file else "  (file presente: puoi inserire il link nel foglio Funzioni)"))
        if len(missing) > 30:
            yellow(f"      … e altre {len(missing) - 30}")
    if anomalies:
        report_x(anomalies)
    save(wb)
    return targets, anomalies


def report_x(anomalies: list[dict]) -> None:
    yellow(f"\n  ⚠ {len(anomalies)} riferimenti di pagina di documenti NON FRS aggiornati sono stati "
           f"invalidati con una «{txt_invalid()}» rossa\n"
           f"    nel foglio «{cfg.SHEET_FUNZIONI}».\n"
           "  COSA FARE:\n"
           "    1. apri il file Excel e vai alle celle elencate (Rif. Pagina sotto il link del documento);\n"
           "    2. apri il documento aggiornato e trova la pagina della funzione;\n"
           "    3. scrivi il nuovo numero di pagina al posto della X.\n"
           "  Finché la X resta, la pagina web non mostra il documento né il PDF alla pagina associata.")
    for a in anomalies[:40]:
        yellow(f"      • cella {a['cell']}: {a['func']} · {a['doc']} · {a['config']}")
    if len(anomalies) > 40:
        yellow(f"      … e altre {len(anomalies) - 40}")


def pending_x() -> list[dict]:
    """Celle Rif. Pagina con la X rossa ancora presenti nel foglio Funzioni."""
    wb = load()
    ws = wb[cfg.SHEET_FUNZIONI]
    sh = parse_funzioni(ws)
    out = []
    for b in sh.blocks:
        if not b.rif_row:
            continue
        for name, col in sh.config_cols.items():
            if _str(ws.cell(b.rif_row, col).value).upper() == txt_invalid().upper():
                out.append({"func": b.func_id, "doc": b.doc_id, "config": name,
                            "cell": ws.cell(b.rif_row, col).coordinate})
    return out


# ---------------------------------------------------------------------------
# STEP 2
# ---------------------------------------------------------------------------

def review_refs(rows: list[tuple[str, str, str]], what: str) -> None:
    """
    Pausa obbligatoria: l'utente apre il file Excel, controlla i riferimenti di
    pagina calcolati e corregge a mano quelli sbagliati prima della compilazione
    di Funzioni AI e Requisiti. rows = [(cella, funzione, valore)].
    """
    yellow(f"\n  ✋ CONTROLLO DEI RIFERIMENTI DI PAGINA ({what}).\n"
           "  Funzioni AI e Requisiti vengono calcolati dal testo che parte dalla pagina indicata: un riferimento\n"
           "  sbagliato produce una sintesi e dei requisiti sbagliati. COSA FARE:\n"
           f"    1. apri il file {Path(cfg.EXCEL_PATH).name}, foglio «{cfg.SHEET_FUNZIONI}»;\n"
           "    2. per le celle «Rif. Pagina» elencate apri il PDF (link soprastante) e verifica la pagina in cui\n"
           "       inizia la funzione; se è sbagliata scrivi il numero giusto (solo il numero, es. 14);\n"
           "       «N utente - M dinamico» = il numero scritto prima e quello trovato ora sono diversi: lascia un solo numero;\n"
           f"    3. se la funzione non esiste nel documento lascia la cella VUOTA («{txt_not_present()}»);\n"
           "    4. salva e chiudi il file Excel, poi rispondi S per proseguire.\n"
           "  Se interrompi ora (q), al riavvio con gli stessi file il programma riparte da questo controllo\n"
           "  senza ricalcolare né sovrascrivere i riferimenti che hai corretto.")
    for coord, label, v in rows[:80]:
        yellow(f"      • cella {coord}: {label} → " + (f"pag. {v}" if v else "(vuota)"))
    if len(rows) > 80:
        yellow(f"      … e altre {len(rows) - 80}")
    if _tty():
        ask_go("Ho controllato (e se serve corretto) i riferimenti di pagina nel file Excel: posso proseguire?")


def step2(targets: list[Target], sd, st=None) -> None:
    check = [t for t in targets if t.state == "check"]
    step_header("5.2", f"Nuovo Riferimento di pagina ({len(check)} funzioni)", [
        "Il programma cerca nei PDF aggiornati la pagina in cui inizia ogni funzione (come la voce 3), la "
        "scrive nel file Excel e te la presenta.",
        "PAUSA: apri il file Excel e controlla i riferimenti; correggi a mano quelli sbagliati, poi confermi con S.",
        f"Celle lasciate vuote → «{txt_not_present()}» in Funzioni AI (sfondo giallo).",
    ])
    if not check:
        info("Nessuna funzione da controllare: nessun FRS aggiornato ha file e link.")
        if st is not None:
            st.mark("rif_auto")
            st.mark("rif_review")
        return
    import rif_pagina
    from analysis_scope import Scope
    found: dict[tuple[int, int], str] = {}
    if st is not None and st.done("rif_auto"):
        info(f"⏯ Riferimenti di pagina già calcolati il {st.when('rif_auto')}: non vengono ricalcolati "
             "(restano le tue eventuali correzioni).")
    else:
        wb = load()
        ws = wb[cfg.SHEET_FUNZIONI]
        ws_data = load(data_only=True)[cfg.SHEET_FUNZIONI]
        sh = parse_funzioni(ws)
        cells = {}
        for t in check:
            b, col = sh.find(t.func_id, t.doc_id), sh.col(t.config)
            if b and b.rif_row and col:
                cells[(b.rif_row, col)] = t
        scope = Scope(sorted({t.doc_id for t in check}), sorted({t.func_id for t in check}),
                      sorted({t.config for t in check}))
        try:
            functions = rif_pagina.scan_and_resolve(ws, ws_data, sd, "", scope)
            for fr in functions:
                fr.refs = [r for r in fr.refs if (r.row, r.col) in cells]
                for r in fr.refs:
                    title = getattr(r, "matched_title", "") or ""
                    idx = getattr(r, "matched_index", "") or ""
                    if title:
                        found[(r.row, r.col)] = f"{idx} {title}".strip()
            stats = rif_pagina.write_refs(ws, [fr for fr in functions if fr.refs])
            info(f"🔎 Riferimenti di pagina trovati e scritti: {stats.written} su {len(cells)}")
        except Exception as exc:
            log.error(f"Ricerca del Rif. Pagina non completata: {exc}", exc_info=True)
            yellow(f"  Ricerca automatica non riuscita ({exc}): i riferimenti vanno inseriti a mano.")
        save(wb)
        if st is not None:
            st.mark("rif_auto")

    if st is None or not st.done("rif_review"):
        ws = load()[cfg.SHEET_FUNZIONI]
        sh = parse_funzioni(ws)
        rows = []
        for t in check:
            b, col = sh.find(t.func_id, t.doc_id), sh.col(t.config)
            if not b or not b.rif_row or not col:
                continue
            c = ws.cell(b.rif_row, col)
            label = t.label() + (f"  [indice: {found[(c.row, c.column)]}]" if (c.row, c.column) in found else "")
            rows.append((c.coordinate, label, _str(c.value)))
        info("📑 Riferimenti di pagina calcolati:")
        review_refs(rows, f"{len(rows)} funzioni dei documenti aggiornati")
        if st is not None:
            st.mark("rif_review")

    while True:
        wb = load()
        ws = wb[cfg.SHEET_FUNZIONI]
        sh = parse_funzioni(ws)
        todo = []
        for t in check:
            b, col = sh.find(t.func_id, t.doc_id), sh.col(t.config)
            if not b or not b.rif_row or not col:
                continue
            v = ws.cell(b.rif_row, col).value
            if page_number(v) is None:
                todo.append((t, ws.cell(b.rif_row, col).coordinate, _str(v)))
        if not todo:
            break
        yellow(f"\n  ✋ AZIONE RICHIESTA: {len(todo)} funzioni con link non hanno un riferimento di pagina numerico.\n"
               "  COSA FARE:\n"
               f"    1. apri il file {cfg.EXCEL_PATH.name}, foglio «{cfg.SHEET_FUNZIONI}»;\n"
               "    2. per ogni cella elencata apri il PDF (link soprastante) e scrivi SOLO il numero della pagina\n"
               "       in cui inizia la funzione (es. 14); se c'è «N utente - M dinamico» lascia un solo numero;\n"
               "    3. se la funzione non esiste nel documento lascia la cella VUOTA: verrà scritto\n"
               f"       «{txt_not_present()}» nel campo Funzioni AI;\n"
               "    4. salva e chiudi il file Excel, poi rispondi S.\n"
               "  Celle da compilare:")
        for t, coord, v in todo[:60]:
            yellow(f"      • cella {coord}: {t.label()}" + (f"  (attuale: «{v}»)" if v else "  (vuota)")
                   + (f"\n          PDF: {t.url}" if t.url else ""))
        if len(todo) > 60:
            yellow(f"      … e altre {len(todo) - 60}")
        ask_go(QUESTION_RIF)
        wb = load()
        ws = wb[cfg.SHEET_FUNZIONI]
        sh = parse_funzioni(ws)
        non_numeric = []
        for t, _, _ in todo:
            b, col = sh.find(t.func_id, t.doc_id), sh.col(t.config)
            if not b or not b.rif_row or not col:
                continue
            v = ws.cell(b.rif_row, col).value
            if page_number(v) is None and _str(v):
                non_numeric.append(t)
        if non_numeric:
            yellow(f"  ⚠ {len(non_numeric)} riferimenti di pagina non sono ancora numerici: correggili.")
            continue
        break

    # Esito: vuoto → FUNZIONE NON PRESENTE; numero → Funzioni AI da ricalcolare
    wb = load()
    ws = wb[cfg.SHEET_FUNZIONI]
    ws_req = wb[cfg.SHEET_REQUISITI] if cfg.SHEET_REQUISITI in wb.sheetnames else None
    sh = parse_funzioni(ws)
    n_np = n_ok = 0
    for t in check:
        b, col = sh.find(t.func_id, t.doc_id), sh.col(t.config)
        if not b or not col:
            continue
        rif = ws.cell(b.rif_row, col).value if b.rif_row else None
        ai = ws.cell(b.ai_row, col) if b.ai_row else None
        if page_number(rif) is None:
            t.state = "not_present"
            if ai is not None:
                set_not_present(ai)
            n_np += 1
        else:
            t.state = "ok"
            if ai is not None:
                set_empty_white(ai)
            n_ok += 1
    clear_requisiti(ws_req, {t.key for t in check})
    save(wb)
    done(f"Esito STEP 5.2: {n_ok} funzioni con riferimento di pagina, {n_np} «{txt_not_present()}»")


# ---------------------------------------------------------------------------
# STEP 3
# ---------------------------------------------------------------------------

def classify(ws, sh: Sheet, t: Target) -> tuple[str, str]:
    """(caso, problema): caso '1' | '2' | '3' | '' se anomalo."""
    b, col = sh.find(t.func_id, t.doc_id), sh.col(t.config)
    if not b or not col:
        return "-", ""
    link = has_link(ws, b.link_row, col)
    rif = ws.cell(b.rif_row, col).value if b.rif_row else None
    ai = ws.cell(b.ai_row, col) if b.ai_row else None
    ai_txt = _str(ai.value) if ai is not None else ""
    if ai is None:
        return ("3", "") if link and page_number(rif) else ("2", "")
    if not link:
        if norm(ai_txt) == norm(txt_link_missing()):
            return "1", ""
        return "", f"link assente: il campo Funzioni AI deve contenere «{txt_link_missing()}»"
    if not _str(rif):
        if norm(ai_txt) == norm(txt_not_present()):
            return "2", ""
        return "", f"link presente ma Rif. Pagina vuoto: inserisci il numero di pagina oppure scrivi «{txt_not_present()}» in Funzioni AI"
    if page_number(rif) is None:
        return "", f"Rif. Pagina non numerico («{_str(rif)}»): scrivi solo il numero di pagina"
    if ai_txt:
        return "", "link e Rif. Pagina presenti: il campo Funzioni AI deve essere vuoto (verrà ricalcolato)"
    if not is_white(ai):
        return "", "il campo Funzioni AI deve avere lo sfondo bianco"
    return "3", ""


def _autofix(ws, sh: Sheet, t: Target) -> bool:
    b, col = sh.find(t.func_id, t.doc_id), sh.col(t.config)
    if not b or not col or not b.ai_row:
        return False
    link = has_link(ws, b.link_row, col)
    rif = ws.cell(b.rif_row, col).value if b.rif_row else None
    ai = ws.cell(b.ai_row, col)
    if not link:
        set_link_missing(ai)
    elif not _str(rif):
        set_not_present(ai)
    elif page_number(rif) is not None:
        set_empty_white(ai)
    else:
        return False
    return True


def step3(targets: list[Target]) -> list[Target]:
    step_header("5.3", "CHECK delle funzioni aggiornate", [
        f"CASO 1: nessun Link → Funzioni AI = «{txt_link_missing()}» (sfondo salmone).",
        f"CASO 2: Link presente, Rif. Pagina vuoto → Funzioni AI = «{txt_not_present()}» (sfondo giallo).",
        "CASO 3: Link presente, Rif. Pagina numerico → Funzioni AI vuoto (sfondo bianco), da ricalcolare.",
        "In tutti i casi le celle del foglio Requisiti delle funzioni aggiornate devono essere vuote.",
    ])
    while True:
        wb = load()
        ws = wb[cfg.SHEET_FUNZIONI]
        ws_req = wb[cfg.SHEET_REQUISITI] if cfg.SHEET_REQUISITI in wb.sheetnames else None
        sh = parse_funzioni(ws)
        # Requisiti: le celle dei documenti aggiornati devono essere vuote
        dirty = requisiti_dirty(ws_req, {t.key for t in targets})
        if dirty:
            clear_requisiti(ws_req, dirty)
            save(wb)
            continue
        bad, counts = [], {"1": 0, "2": 0, "3": 0}
        for t in targets:
            case, problem = classify(ws, sh, t)
            if case in counts:
                counts[case] += 1
                t.state = {"1": "missing", "2": "not_present", "3": "ok"}[case]
            elif problem:
                b, col = sh.find(t.func_id, t.doc_id), sh.col(t.config)
                bad.append((t, ws.cell(b.ai_row or b.rif_row or b.link_row, col).coordinate, problem))
        info("Situazione attuale:")
        item(f"CASO 1 (link mancante)        : {counts['1']}")
        item(f"CASO 2 (funzione non presente): {counts['2']}")
        item(f"CASO 3 (da ricalcolare)       : {counts['3']}")
        item(f"anomalie da sanare            : {len(bad)}")
        REPORT["casi"] = dict(counts)
        if not bad:
            return [t for t in targets if t.state == "ok"]
        yellow(f"\n  ✋ AZIONE RICHIESTA: {len(bad)} anomalie da sanare nel foglio «{cfg.SHEET_FUNZIONI}».\n"
               "  Ogni funzione aggiornata deve trovarsi in uno di questi casi:\n"
               f"    CASO 1  nessun Link → Funzioni AI = «{txt_link_missing()}» (sfondo salmone)\n"
               f"    CASO 2  Link presente, Rif. Pagina vuoto → Funzioni AI = «{txt_not_present()}» (sfondo giallo)\n"
               "    CASO 3  Link presente, Rif. Pagina numerico → Funzioni AI vuoto (sfondo bianco)\n"
               "  COSA FARE:\n"
               "    • correggi le celle elencate, salva e chiudi il file Excel, poi rispondi S;\n"
               "    • oppure rispondi C per far applicare al programma la correzione automatica (dove possibile).\n"
               "  Celle da sanare:")
        for t, coord, problem in bad[:60]:
            yellow(f"      • {coord}: {t.label()}\n          → {problem}")
        if len(bad) > 60:
            yellow(f"      … e altre {len(bad) - 60}")
        if ask_go(QUESTION_CHECK, {"C": "correggi automaticamente"}) == "C":
            wb = load()
            ws = wb[cfg.SHEET_FUNZIONI]
            sh = parse_funzioni(ws)
            n = sum(_autofix(ws, sh, t) for t, _, _ in bad)
            if n:
                save(wb)
            done(f"Correzioni automatiche applicate: {n}")


# ---------------------------------------------------------------------------
# STEP 4
# ---------------------------------------------------------------------------

@dataclass
class EmptyScan:
    """Celle «Funzioni AI» di documenti NON aggiornati, controllate allo STEP 5.4."""
    recover: list[Target] = field(default_factory=list)       # vuote, link + pagina → da compilare
    no_page: list[tuple[Target, str]] = field(default_factory=list)  # vuote, link senza pagina valida
    filled: int = 0                                           # compilate → lasciate invariate
    cells: set[tuple[int, int]] = field(default_factory=set)  # (riga, colonna) delle celle in recover


def scan_empty_ai(ws, sh: Sheet, exclude: set[tuple[str, str, str]]) -> EmptyScan:
    """
    Cerca nel foglio Funzioni le celle «Funzioni AI» vuote (per esempio
    cancellate per sbaglio) di funzioni e documenti NON coinvolti
    nell'aggiornamento del foglio CONFIG. Sono da compilare le celle con link
    e Rif. Pagina numerico; quelle compilate restano come sono.
    """
    out = EmptyScan()
    excl = {(norm(f), norm(d), norm(c)) for f, d, c in exclude}
    last = ws.max_column          # come excel_scanner: l'ultima colonna non e' una configurazione
    for b in sh.blocks:
        if not b.ai_row:
            continue
        for name, col in sh.config_cols.items():
            if col >= last or (norm(b.func_id), norm(b.doc_id), norm(name)) in excl:
                continue
            if not has_link(ws, b.link_row, col):
                continue
            if _str(ws.cell(b.ai_row, col).value):
                out.filled += 1
                continue
            t = Target(b.func_id, b.doc_id, name, state="recover")
            rif = ws.cell(b.rif_row, col).value if b.rif_row else None
            if page_number(rif) is not None:
                out.recover.append(t)
                out.cells.add((b.ai_row, col))
            elif _str(rif).upper() != txt_invalid().upper():     # le X sono segnalate a parte
                out.no_page.append((t, ws.cell(b.rif_row or b.ai_row, col).coordinate))
    return out


def step4(ok: list[Target], req_groups: set[tuple[str, str]] | None = None, resume: bool = False) -> int:
    """
    ok: funzioni del CASO 3 (Funzioni AI da ricalcolare). req_groups: gruppi
    (FUNC ID, DOC ID) dei documenti aggiornati, i cui requisiti vengono riestratti
    e rimatchati per tutte le configurazioni. resume: ripresa dopo
    un'interruzione, solo le celle «Funzioni AI» ancora da compilare.
    """
    step_header("5.4", "Ricalcolo Funzioni AI e Requisiti", [
        "Per le funzioni del CASO 3 dei documenti aggiornati: sintesi «Funzioni AI» e similarità (come la voce 1) "
        "della configurazione aggiornata; se è cambiato il documento della configurazione base "
        f"({getattr(cfg, 'REQ_BASE_CONFIG', 'VZI_Base')}) viene ricalcolata anche la similarità delle altre.",
        "Foglio Requisiti: i requisiti del documento aggiornato vengono riestratti e confrontati con le altre "
        "configurazioni (nuovi requisiti scritti, eliminati tolti, Description cambiate → match ricalcolato).",
        "Controllo delle altre celle «Funzioni AI» (documenti non aggiornati): quelle VUOTE con link e "
        "Rif. Pagina vengono compilate e i loro requisiti rimatchati; quelle compilate restano invariate.",
    ])
    req_groups = set(req_groups or ())
    wb = load()
    ws = wb[cfg.SHEET_FUNZIONI]
    sh = parse_funzioni(ws)
    if resume:
        left = {t.key for t, _, _ in unfinished_ai(ok)}
        n0 = len(ok)
        ok = [t for t in ok if t.key in left]
        info(f"⏯ Ripresa: {n0 - len(ok)} celle «Funzioni AI» già compilate, {len(ok)} ancora da compilare.")
    es = scan_empty_ai(ws, sh, {t.key for t in ok})
    info(f"🧠 Funzioni aggiornate da ricalcolare (CASO 3): {len(ok)}")
    for t in ok[:30]:
        item(t.label(), 2)
    if len(ok) > 30:
        info(f"    … e altre {len(ok) - 30}")
    info("🔍 Controllo delle altre celle «Funzioni AI» (documenti non aggiornati):")
    item(f"già compilate, lasciate invariate: {es.filled}")
    item(f"vuote, da compilare di nuovo     : {len(es.recover)}")
    item(f"vuote, senza Rif. Pagina valido  : {len(es.no_page)}")
    if es.recover:
        yellow(f"\n  ℹ {len(es.recover)} celle «Funzioni AI» di documenti NON aggiornati sono vuote (forse cancellate\n"
               "    per sbaglio): il programma le compila di nuovo e rifà il match dei loro requisiti.")
        for t in es.recover[:40]:
            yellow(f"      • {t.label()}")
        if len(es.recover) > 40:
            yellow(f"      … e altre {len(es.recover) - 40}")
    if es.no_page:
        yellow(f"\n  ℹ {len(es.no_page)} celle «Funzioni AI» vuote hanno il link ma non un Rif. Pagina numerico:\n"
               "    non possono essere compilate. Se vuoi compilarle inserisci il numero di pagina nella cella\n"
               "    indicata e riesegui la voce A (o la voce 1).")
        for t, coord in es.no_page[:40]:
            yellow(f"      • cella {coord}: {t.label()}")
        if len(es.no_page) > 40:
            yellow(f"      … e altre {len(es.no_page) - 40}")
    REPORT["recuperate"] = len(es.recover)
    REPORT["ricalcolate"] = len(ok)
    only = set(es.cells)
    for t in ok:
        b, col = sh.find(t.func_id, t.doc_id), sh.col(t.config)
        if b and b.ai_row and col:
            only.add((b.ai_row, col))
    # Documento della configurazione base aggiornato: la similarità delle altre
    # configurazioni (confronto con la base) va ricalcolata
    base = getattr(cfg, "REQ_BASE_CONFIG", "VZI_Base")
    sim = 0
    for t in ok:
        if norm(t.config) != norm(base):
            continue
        b = sh.find(t.func_id, t.doc_id)
        if not b or not b.ai_row:
            continue
        for name, col in sh.config_cols.items():
            if norm(name) == norm(base) or col >= ws.max_column or (b.ai_row, col) in only:
                continue
            if has_link(ws, b.link_row, col) and b.rif_row \
                    and page_number(ws.cell(b.rif_row, col).value) is not None \
                    and _str(ws.cell(b.ai_row, col).value) not in (txt_link_missing(), txt_not_present()):
                only.add((b.ai_row, col))
                sim += 1
    if sim:
        info(f"🔁 Documento della configurazione base aggiornato: ricalcolo la similarità di altre {sim} celle.")
    todo = list(ok) + es.recover
    if not todo and not req_groups:
        info("Nessuna cella «Funzioni AI» da compilare.")
        return 0
    if req_groups:
        info(f"📋 Requisiti da riestrarre e rimatchare su tutte le configurazioni: {len(req_groups)} funzioni "
             "dei documenti aggiornati.")
    del wb
    import funzioni_ai_filter as FAF
    import run_options
    from analysis_scope import Scope
    docs = sorted({t.doc_id for t in todo} | {d for _, d in req_groups})
    funcs = sorted({t.func_id for t in todo} | {f for f, _ in req_groups})
    configs = [] if req_groups else sorted({t.config for t in todo} | {base})
    params = run_options.Option1Params(
        overwrite="S",
        scope=Scope(docs, funcs, configs),
        only_cells=only, req_groups=req_groups or None, mark_not_updated=False)
    if not FAF.check_prerequisites():
        raise Failed("analisi AI non avviabile: Ollama non raggiungibile o file Excel mancante "
                     "(vedi i messaggi sopra)")
    info(f"⏳ Avvio dell'analisi AI su {len(only)} celle «Funzioni AI»"
         + (f" e sui requisiti di {len(req_groups)} funzioni" if req_groups else "")
         + " (il dettaglio segue nel log)…\n")
    FAF.run(params=params)
    say("")
    if FAF.last_error:
        raise Failed(f"analisi AI non completata: {FAF.last_error}")
    bad = unfinished_ai(ok)
    if bad:
        yellow(f"\n  ⚠ {len(bad)} celle «Funzioni AI» delle funzioni aggiornate (CASO 3) non sono state "
               "compilate correttamente:")
        for t, coord, why in bad[:40]:
            yellow(f"      • cella {coord}: {t.label()} → {why}")
        if len(bad) > 40:
            yellow(f"      … e altre {len(bad) - 40}")
        raise Failed(f"{len(bad)} celle «Funzioni AI» delle funzioni aggiornate non compilate")
    left = unfinished_ai(es.recover)
    if left:
        yellow(f"\n  ℹ {len(left)} celle «Funzioni AI» di documenti NON aggiornati non sono state compilate "
               "(controlla link e documento):")
        for t, coord, why in left[:40]:
            yellow(f"      • cella {coord}: {t.label()} → {why}")
    done("STEP 5.4 terminato")
    return len(only)


def unfinished_ai(targets: list[Target]) -> list[tuple[Target, str, str]]:
    """Celle «Funzioni AI» dei target rimaste vuote o con un messaggio di errore."""
    if not targets:
        return []
    ws = load()[cfg.SHEET_FUNZIONI]
    sh = parse_funzioni(ws)
    errors = [norm(getattr(cfg, "FUNC_TXT_DOC_NOT_FOUND", "RICHIESTO CHECK LINK, DOCUMENTO NON TROVATO"))]
    out = []
    for t in targets:
        b, col = sh.find(t.func_id, t.doc_id), sh.col(t.config)
        if not b or not b.ai_row or not col:
            continue
        cell = ws.cell(b.ai_row, col)
        txt = _str(cell.value)
        if not txt:
            why = "cella vuota (link, Rif. Pagina o documento non utilizzabili)"
        elif norm(txt) in errors:
            why = txt
        elif "[Errore AI:" in txt or txt.startswith(("[Testo non estratto", "[Testo non disponibile")):
            why = txt.splitlines()[0][:120]
        else:
            continue
        out.append((t, cell.coordinate, why))
    return out


# ---------------------------------------------------------------------------
# Pagina web (voce 0W / AVVIA_WEB.bat)
# ---------------------------------------------------------------------------

def update_web_data(progress=print) -> bool:
    """
    Dati della pagina DBFlotte1000.html nel foglio nascosto _ATM_WEB del file Excel
    (web_data.py): voci 0C e 0D. La pagina, creata una sola volta (voce 0W), li
    legge dal file Excel copiato nella cartella sincronizzata.
    """
    import web_data
    from webapp import workbook as W
    head = web_data.update(progress, W.excel_path())
    if head is None:
        yellow(f"  ⚠ Dati della pagina web NON scritti nel file Excel: chiudi il file in Excel e usa la voce D.")
        return False
    done(f"Dati della pagina web scritti nel file Excel (foglio nascosto «{web_data.SHEET}»).")
    return True


def memory_page(table: dict | None = None, progress=print) -> list[Path]:
    """
    MemoryDBFlotte1000.html: copia di solo testo del foglio CONFIG (stato della
    documentazione, riferimento della prossima voce A). Scritta nella cartella
    sincronizzata DB_ETR1000 (accanto al file Excel) e in db_config/.
    """
    import memory_page as M
    try:
        return M.write(table, progress=progress)
    except Exception as exc:
        log.warning(f"{cfg.MEMORY_PAGE_NAME} non creata: {exc}", exc_info=True)
        yellow(f"  ⚠ {cfg.MEMORY_PAGE_NAME} non creata: {exc}")
        return []


def offer_copy(files: list[Path], progress=print) -> None:
    """
    Copia (su conferma) i file indicati nella cartella sincronizzata con SharePoint
    che contiene DOC_FLOTTE, se esiste su questo computer. Una pagina
    DBFlotte1000.html già presente non viene sostituita.
    """
    dest = _db_dir()
    files = [Path(f) for f in files if f and Path(f).is_file() and not _same(Path(f).parent, dest)]
    if not files or not dest.is_dir() or not sys.stdin or not sys.stdin.isatty():
        return
    say("")
    yellow(f"  Cartella sincronizzata: {dest}")
    for f in files:
        yellow(f"    • {f.name}")
    try:
        v = input(f"{YELLOW}  ➜ Copio questi file nella cartella sincronizzata? [S = sì, N = no]: {RESET}")
    except (EOFError, KeyboardInterrupt):
        return
    if v.strip().lower() not in ("s", "si", "sì", "y", "yes"):
        yellow("    File non copiati: copiali a mano (istruzioni: USER.md).")
        return
    for f in files:
        target = dest / f.name
        try:
            if target.resolve() == f.resolve():
                continue
            shutil.copy2(f, target)
            progress(f"  ✔ Copiato {f.name} in {dest}")
        except PermissionError:
            yellow(f"  ⚠ {target.name} è aperto (Excel / browser) o bloccato da OneDrive: chiudilo e copialo a mano.")
        except OSError as exc:
            yellow(f"  ⚠ {f.name} non copiato: {exc}")


def _excel() -> Path:
    from webapp import workbook as W
    return W.excel_path() or Path(cfg.EXCEL_PATH)


def _db_dir() -> Path:
    """Cartella sincronizzata DB_ETR1000: file Excel, memoria, pagina web e DOC_FLOTTE."""
    return config_db.db_dir()


def _sync_folder() -> str:
    """Nome della cartella sincronizzata che contiene DOC_FLOTTE (es. DB_ETR1000)."""
    parts = [x for x in re.split(r"[\\/]", str(_db_dir())) if x]
    return parts[-1] if parts else "DB_ETR1000"


def export_web(progress=print, quiet: bool = False, dest: Path | None = None) -> Path:
    """
    Crea SOLO la pagina DBFlotte1000.html (senza dati: all'apertura legge il file
    Excel della propria cartella e i PDF di DOC_FLOTTE), da fare UNA SOLA VOLTA.
    dest: cartella di destinazione; None = cartella sincronizzata DB_ETR1000 se
    esiste su questo computer, altrimenti dist/<AAAA-MM-GG>/ (con LEGGIMI.txt).
    Non modifica il file Excel e non ricalcola nulla.
    """
    import export_user
    import web_data
    from webapp import workbook as W
    out = dest or (_db_dir() if _db_dir().is_dir() else Path(cfg.DIST_DIR) / datetime.now().strftime("%Y-%m-%d"))
    out.mkdir(parents=True, exist_ok=True)
    xp = W.excel_path()
    st, head = web_data.status(xp) if xp else ("missing", None)
    if quiet:
        pass
    elif st == "missing":
        yellow(f"  ⚠ Il file Excel {xp.name if xp else ''} non contiene ancora i dati della pagina: esegui la voce D\n"
               "    (la pagina si crea lo stesso; mostrerà i dati quando il file Excel li conterrà).")
    elif st == "stale":
        yellow("  ⚠ Il file Excel è stato modificato dopo l'ultimo calcolo dei dati della pagina: esegui la voce A\n"
               "    (se hai cambiato il foglio CONFIG) oppure la voce D (se hai modificato a mano Funzioni/Requisiti).")
    folder = _sync_folder()
    page = export_user.write_shell(out / cfg.OPZIONE0_PAGE_NAME, (head or {}).get("spfolder", ""), folder)
    progress(f"  🌐 {page.name}: {page}")
    if not _same(out, _db_dir()):
        (out / "LEGGIMI.txt").write_text(_leggimi(folder), encoding="utf-8")
    return page


def _leggimi(folder: str) -> str:
    return f"""PAGINA WEB {cfg.OPZIONE0_PAGE_NAME} — DB Flotte ETR1000
=========================================================
(istruzioni complete: USER.md nella cartella del programma)

Cartella sincronizzata {folder} (SharePoint):

  {folder}/
    {cfg.OPZIONE0_PAGE_NAME}        <- la pagina (voce P o W, UNA SOLA VOLTA)
    {cfg.MEMORY_PAGE_NAME}  <- memoria del foglio CONFIG, solo testo (voci A e P)
    DB Flotte ETR1000 Ver_x.y.xlsx    <- il file Excel (fogli CONFIG, Funzioni, Requisiti + dati della pagina)
    {cfg.USER_DOCS_FOLDER}/<configurazione>/CONFIG/<tipo>/<Codice>.pdf

Non serve nessun'altra cartella.

PRIMO UTILIZZO (file Excel con Funzioni e Requisiti mai compilati)
  Voce P : analisi completa (voce 1) + memoria del foglio CONFIG + dati della pagina
           + {cfg.OPZIONE0_PAGE_NAME}; propone la copia dei file in {folder}.

AGGIORNAMENTO (la pagina NON va rigenerata)
  1. Copia in locale il file Excel e aggiorna il foglio CONFIG (Codice / Rev).
  2. Carica i PDF nuovi o aggiornati in {folder}/{cfg.USER_DOCS_FOLDER}/... (eliminati: toglili).
  3. Voce A : confronta il foglio CONFIG con {cfg.MEMORY_PAGE_NAME}, aggiorna Funzioni e
              Requisiti SOLO dei documenti cambiati, riscrive la memoria e i dati della pagina
              e propone la copia del file Excel e di {cfg.MEMORY_PAGE_NAME} in {folder}.
  Se ci sono più file Excel nella cartella la pagina chiede quale aprire: sposta il vecchio.

ALTRE VOCI
  Voce D : riscrive solo i dati della pagina nel file Excel (file modificato a mano,
           file aperto in Excel durante la voce A, calcolo interrotto).
  Voce W : ricrea {cfg.OPZIONE0_PAGE_NAME} (solo se l'hai persa).

INTERRUZIONI
  Le voci A / P / D salvano man mano le spiegazioni AI: se il prompt si chiude durante i dati
  della pagina, esegui la voce D e riparte da dove era arrivata.

APERTURA
  - Dalla cartella sincronizzata (doppio clic): la prima volta scegli la cartella {folder}
    («Visualizza file»); Edge e Chrome la ricordano.
  - Da SharePoint nel browser: la pagina chiede la cartella {folder} sincronizzata sul PC;
    i PDF si vedono con il visualizzatore integrato.
"""


# ---------------------------------------------------------------------------
# STEP 5
# ---------------------------------------------------------------------------

def step5(new_table: dict) -> None:
    step_header(6, f"Chiusura: DB Flotte aggiornato e nuovo {cfg.MEMORY_PAGE_NAME}", [
        f"Tutti gli step sono terminati con esito positivo: il file Excel {Path(cfg.EXCEL_PATH).name} "
        f"è aggiornato. Subito dopo vengono scritti nel file Excel i dati della pagina web.",
        f"Il foglio CONFIG aggiornato diventa il nuovo stato della documentazione: {cfg.MEMORY_PAGE_NAME} "
        f"nella cartella sincronizzata {_sync_folder()} (accanto al file Excel) e in db_config/.",
    ])
    xs = pending_x()
    REPORT["x"] = len(xs)
    if xs:
        report_x(xs)
    config_db.save(new_table)
    done(f"Memoria «{cfg.CONFIG_DB_TITLE}» aggiornata: {cfg.CONFIG_DB_FILE}")
    REPORT["memory"] = memory_page(new_table, progress=lambda m: info(str(m).strip()))


# ---------------------------------------------------------------------------
# Orchestrazione
# ---------------------------------------------------------------------------

def _support():
    import support_loader
    try:
        sd = support_loader.load(load(data_only=True))
        return sd if sd.is_valid() else None
    except Exception as exc:
        log.warning(f"Fogli di supporto non leggibili: {exc}")
        return None


def _console() -> None:
    if os.name == "nt":
        os.system("")          # colori ANSI nella console di Windows


def crea_db_config(progress=print, check: bool = True, extra: list[Path] = ()) -> int:
    """
    OPZIONE 0 CREA DB CONFIG. Ritorna 0 se completata.
    check=True: se il foglio CONFIG è diverso dalla memoria salvata chiede conferma
    (salvarlo ora cancellerebbe le differenze che la voce A deve elaborare).
    extra: altri file da proporre per la copia nella cartella sincronizzata.
    """
    _console()
    banner("OPZIONE 0 CREA DB CONFIG",
           f"Legge il foglio CONFIG e salva la memoria «{cfg.CONFIG_DB_TITLE}» (Codice e Rev di ogni DOC ID "
           f"per configurazione), crea {cfg.MEMORY_PAGE_NAME} e scrive nel file Excel i dati della pagina "
           f"{cfg.OPZIONE0_PAGE_NAME} (foglio nascosto «{cfg.WEB_DATA_SHEET}»: i fogli CONFIG, Funzioni e "
           "Requisiti non vengono modificati).")
    if check:
        try:
            if not choose_excel() or not _guard_memory_overwrite():
                return 130
        except Aborted:
            return 130
    with History("OPZIONE 0 CREA DB CONFIG") as hist:
        try:
            say("")
            progress("  [  0%] Memoria del foglio CONFIG…")
            table = config_db.create(progress)
            pages = memory_page(table, progress=progress)
            ok = update_web_data(progress=progress)
            if not _db_dir().is_dir():
                yellow(f"  👉 Copia il file Excel e {cfg.MEMORY_PAGE_NAME} nella cartella sincronizzata "
                       f"{_sync_folder()} (istruzioni: USER.md).")
            if ok:
                offer_copy([_excel(), *pages[:1], *extra], progress)
        except KeyboardInterrupt:
            yellow("\n  OPZIONE 0 CREA DB CONFIG interrotta. Le spiegazioni AI già calcolate sono salvate:\n"
                   "  rilancia la stessa voce (o la voce D se la memoria è già stata salvata) e riparte da dove era arrivata.")
            return 130
        hist.ok = True
    say("")
    done("OPZIONE 0 CREA DB CONFIG completata.")
    return 0


def _guard_memory_overwrite() -> bool:
    """
    Voce 0C: se il foglio CONFIG ha documenti diversi dalla memoria salvata,
    salvarlo come memoria nasconderebbe le modifiche alla voce A. Chiede conferma.
    """
    old, src = config_db.reference()
    if old is None or not _tty():
        return True
    changes = config_db.diff(old, config_db.build())
    if not changes:
        return True
    yellow(f"\n  ⚠ ATTENZIONE: il foglio CONFIG ha {len(changes)} documenti diversi dalla memoria del "
           f"{_when(old)} ({src.name if src else ''}):")
    for c in changes[:10]:
        yellow(f"      • {c.describe()}")
    if len(changes) > 10:
        yellow(f"      … e altri {len(changes) - 10}")
    yellow("    Se Funzioni e Requisiti NON sono ancora stati aggiornati per questi documenti, NON proseguire:\n"
           "    usa la voce A (AGGIORNA). Proseguendo, la memoria diventa il foglio CONFIG attuale e la voce A\n"
           "    non vedrà più questi documenti come cambiati.")
    return _choice("Funzioni e Requisiti sono già aggiornati a questo foglio CONFIG: salvo la memoria?",
                   {"S": "sì, salva"}) == "S"


# ---------------------------------------------------------------------------
# Voce A (AGGIORNA) e voce P (PRIMO UTILIZZO): percorsi guidati
# ---------------------------------------------------------------------------

def _tty() -> bool:
    return bool(sys.stdin) and sys.stdin.isatty() and not os.environ.get("ASKTRAINMIND_NONINTERACTIVE")


def _choice(question: str, options: dict[str, str]) -> str:
    """Chiede una delle chiavi di 'options' (q = interrompi → Aborted)."""
    hint = ", ".join(f"{k} = {v}" for k, v in options.items()) + ", q = esci"
    keys = {k.lower(): k for k in options}
    while True:
        try:
            v = input(f"{YELLOW}  ➜ {question} [{hint}]: {RESET}").strip().lower()
        except EOFError:
            raise Aborted()
        if v in ("si", "sì", "y", "yes") and "S" in options:
            return "S"
        if v in keys:
            return keys[v]
        if v in ("q", "esci", "exit"):
            raise Aborted()
        yellow(f"    Risposta non valida: scrivi {' / '.join(options)} oppure q.")


def _when(table: dict | None) -> str:
    v = str((table or {}).get("created", "") or "?")
    try:
        return datetime.fromisoformat(v).strftime("%d/%m/%Y %H:%M")
    except ValueError:
        return v


def _mtime(p: Path) -> str:
    try:
        return datetime.fromtimestamp(p.stat().st_mtime).strftime("%d/%m/%Y %H:%M")
    except OSError:
        return "?"


def _same(a: Path, b: Path) -> bool:
    try:
        return a.resolve() == b.resolve()
    except OSError:
        return str(a) == str(b)


def _xlsx_in(folder: Path, pattern: str = "*.xlsx") -> list[Path]:
    try:
        return [p for p in folder.glob(pattern) if p.is_file() and not p.name.startswith("~$")
                and "flotte" in p.name.lower()]
    except OSError:
        return []


def choose_excel() -> bool:
    """
    Mostra il file Excel che verrà aggiornato (EXCEL_PATH) e, se nella sua
    cartella o in quella del programma ci sono altri file «DB Flotte», lascia
    sceglierlo. La scelta è salvata in config_overrides.json.
    """
    cur = Path(cfg.EXCEL_PATH)
    folders = [cur.parent, Path(__file__).resolve().parent]
    cands: list[Path] = []
    for f in folders:
        for p in _xlsx_in(f):
            if not any(_same(p, c) for c in cands):
                cands.append(p)
    cands.sort(key=lambda p: p.stat().st_mtime, reverse=True)
    if cur.is_file() and not any(_same(cur, c) for c in cands):
        cands.insert(0, cur)
    say("")
    if cur.is_file() and (len(cands) <= 1 or not _tty()):
        info(f"📊 File Excel da aggiornare: {cur}  (modificato il {_mtime(cur)})")
        return True
    if not cands:
        yellow(f"  ✖ File Excel non trovato: {cur}\n"
               "    Copia il file Excel in locale e indica il percorso con la voce 11 (EXCEL_PATH).")
        return False
    if not _tty():
        yellow(f"  ✖ File Excel non trovato: {cur}")
        return False
    if not cur.is_file():
        yellow(f"  ⚠ Il file Excel indicato in EXCEL_PATH non esiste: {cur}")
    yellow("  Quale file Excel vuoi aggiornare? (di solito il più recente, con il foglio CONFIG aggiornato)")
    default = next((i for i, p in enumerate(cands, 1) if _same(p, cur)), 1)
    for i, p in enumerate(cands, 1):
        tag = "  ← EXCEL_PATH attuale" if _same(p, cur) else ""
        yellow(f"     {i}) {p.name}   (modificato il {_mtime(p)}){tag}")
        info(f"   {p.parent}", 2)
    while True:
        try:
            v = input(f"{YELLOW}  ➜ Numero del file [Invio = {default}, q = esci]: {RESET}").strip().lower()
        except EOFError:
            return False
        if v in ("q", "esci"):
            return False
        if not v:
            v = str(default)
        if v.isdigit() and 1 <= int(v) <= len(cands):
            break
        yellow("    Scrivi il numero di uno dei file elencati.")
    chosen = cands[int(v) - 1]
    if not _same(chosen, cur):
        try:
            from webapp import tools
            tools.set_override("EXCEL_PATH", str(chosen))
            info(f"💾 EXCEL_PATH = {chosen} (salvato in config_overrides.json)")
        except Exception as exc:
            log.warning(f"EXCEL_PATH non salvato: {exc}")
        cfg.EXCEL_PATH = chosen
    done(f"File Excel da aggiornare: {chosen.name}")
    return True


def table_from_excel(path: Path) -> dict:
    """Foglio CONFIG di un file Excel precedente, usato come memoria di riferimento."""
    t = config_db.build(path)
    t["created"] = datetime.fromtimestamp(path.stat().st_mtime).isoformat(timespec="seconds")
    return t


def _reference_choices(skip_current: bool = True) -> list[tuple[str, Path, dict | None]]:
    """
    Memorie salvate e file Excel precedenti (storico, _OLD, cartella del file
    Excel). skip_current: esclude il file Excel da aggiornare (EXCEL_PATH).
    """
    out: list[tuple[str, Path, dict | None]] = []
    for p in [*config_db.memory_candidates(), Path(cfg.CONFIG_DB_PREV_FILE)]:
        t = config_db.load(p) if p.suffix.lower() == ".json" else config_db.load_html(p)
        if t:
            out.append(("memoria", p, t))
    cur = Path(cfg.EXCEL_PATH)
    hist = Path(getattr(cfg, "OPZ0_HISTORY_DIR", Path(__file__).with_name("DB_FLOTTE HISTORY OPZ. 0")))
    import old_archive
    xl: list[Path] = []
    for folder, pat in ((hist, "*/*.xlsx"), (old_archive.archive_root(), "*/*.xlsx"), (cur.parent, "*.xlsx")):
        xl += [p for p in _xlsx_in(folder, pat) if not (skip_current and _same(p, cur))]
    xl.sort(key=lambda p: p.stat().st_mtime, reverse=True)
    out += [("excel", p, None) for p in xl[:12]]
    return out


def pick_reference(new: dict | None) -> tuple[dict | None, Path | None]:
    """
    L'utente sceglie lo stato precedente: un MemoryDBFlotte1000.html (o memoria
    salvata) oppure il foglio CONFIG di un file Excel precedente.
    new: foglio CONFIG aggiornato (None = non ancora scelto: niente conteggio).
    """
    ch = _reference_choices(skip_current=new is not None)
    yellow("\n  Qual è lo stato PRECEDENTE della documentazione? Scegli il foglio CONFIG di PRIMA delle modifiche,")
    yellow("  cioè quello con cui sono stati generati i fogli Funzioni e Requisiti attuali.")
    for i, (kind, p, t) in enumerate(ch, 1):
        if kind == "memoria":
            n = f" → {len(config_db.diff(t, new))} documenti cambiati" if new else ""
            yellow(f"     {i}) memoria del {_when(t)} (file Excel {t.get('excel', '?')}){n}")
        else:
            yellow(f"     {i}) foglio CONFIG del file Excel {p.name} (modificato il {_mtime(p)})")
        info(f"   {p}", 2)
    yellow(f"     oppure scrivi il percorso completo di {cfg.MEMORY_PAGE_NAME} precedente o del file Excel precedente")
    while True:
        try:
            v = input(f"{YELLOW}  ➜ Numero o percorso [q = esci]: {RESET}").strip().strip('"')
        except EOFError:
            raise Aborted()
        if v.lower() in ("q", "esci"):
            raise Aborted()
        try:
            if v.isdigit() and 1 <= int(v) <= len(ch):
                kind, p, t = ch[int(v) - 1]
                return (t, p) if kind == "memoria" else (table_from_excel(p), p)
            p = Path(v)
            if p.is_file() and p.suffix.lower() in (".xlsx", ".xlsm"):
                return table_from_excel(p), p
            if p.is_file() and p.suffix.lower() in (".html", ".htm", ".json"):
                t = config_db.load(p) if p.suffix.lower() == ".json" else config_db.load_html(p)
                if t:
                    return t, p
        except Exception as exc:
            yellow(f"    File non leggibile: {exc}")
            continue
        yellow("    Scelta non valida.")


def _show_reference(old: dict | None, src: Path | None, new: dict) -> list:
    """Riquadro: file Excel, riferimento e documenti cambiati. Ritorna i cambiamenti."""
    say("")
    info(f"📖 Foglio CONFIG attuale ({Path(cfg.EXCEL_PATH).name}): {len(new['docs'])} DOC ID")
    if old is None:
        info("🧾 Riferimento: NESSUNA memoria del foglio CONFIG trovata")
        return []
    changes = config_db.diff(old, new)
    info(f"🧾 Riferimento: foglio CONFIG del {_when(old)} (file Excel {old.get('excel', '?')})")
    info(f"   {src}", 2)
    info(f"🔁 Documenti cambiati (Codice o Rev diversi): {len(changes)}")
    for c in changes[:25]:
        item(f"{'FRS' if c.is_frs else c.category:<4} {c.describe()}  ({c.kind})")
    if len(changes) > 25:
        info(f"    … e altri {len(changes) - 25}")
    return changes


def _sync_page() -> Path:
    return _db_dir() / cfg.OPZIONE0_PAGE_NAME


def _check_pdfs(changes: list) -> list:
    """FRS aggiornati il cui PDF non è ancora nella cartella DOC_FLOTTE."""
    out = []
    for c in changes:
        if c.is_frs and c.new_code and not config_db.find_file(c.config, c.category, c.new_code, c.ext):
            out.append(c)
    return out


def _ask_previous() -> tuple[dict | None, Path | None, str]:
    """
    STEP 1 della voce A: stato precedente della documentazione. Ritorna
    (tabella, origine, scelta) con scelta "" (prosegui), "C" (file Excel già
    completo) o "P" (primo utilizzo).
    """
    step_header(1, "Stato precedente della documentazione", [
        f"Serve il foglio CONFIG con cui sono stati generati i fogli «{cfg.SHEET_FUNZIONI}» e "
        f"«{cfg.SHEET_REQUISITI}» attuali: il file {cfg.MEMORY_PAGE_NAME} precedente oppure il file Excel precedente.",
        f"Di default il programma propone l'ultimo {cfg.MEMORY_PAGE_NAME} che trova (cartella sincronizzata "
        f"{_sync_folder()}, cartella del file Excel, db_config/).",
    ])
    old, src = config_db.reference()
    if old is not None:
        info(f"🧾 Trovato: foglio CONFIG del {_when(old)} (file Excel {old.get('excel', '?')})")
        info(f"   {src}", 2)
        if not _tty():
            return old, src, ""
        a = _choice(f"È lo stato precedente da usare?",
                    {"S": "sì", "E": f"indico io il file ({cfg.MEMORY_PAGE_NAME} o file Excel precedente)"})
        if a == "S":
            return old, src, ""
        old, src = pick_reference(None)
        return old, src, ""
    yellow(f"\n  Non trovo un {cfg.MEMORY_PAGE_NAME} precedente.\n"
           f"    E = indico io il file {cfg.MEMORY_PAGE_NAME} o il file Excel PRECEDENTE (con cui sono stati generati\n"
           "        Funzioni AI e Requisiti attuali): verranno aggiornati solo i documenti cambiati;\n"
           "    C = il file Excel è GIÀ completo (CONFIG, Funzioni AI e Requisiti aggiornati): creo solo\n"
           f"        {cfg.MEMORY_PAGE_NAME} e la pagina {cfg.OPZIONE0_PAGE_NAME};\n"
           "    P = PRIMO UTILIZZO: Funzioni AI e Requisiti vanno compilati da zero.")
    if not _tty():
        return None, None, "C"
    a = _choice("Come procedo?", {"E": "indico il file precedente", "C": "Excel già completo", "P": "primo utilizzo"})
    if a in ("C", "P"):
        return None, None, a
    old, src = pick_reference(None)
    return old, src, ""


def _ask_excel(step: int = 2, total: int = 7) -> bool:
    """Richiesta del file Excel aggiornato, con l'avviso sui PDF in DOC_FLOTTE."""
    step_header(step, "File Excel con il foglio CONFIG aggiornato", [
        "Indica il file Excel da aggiornare: quello con i nuovi Codice/Rev nel foglio CONFIG.",
        f"IMPORTANTE: il foglio CONFIG aggiornato deve corrispondere ai PDF aggiornati nella cartella "
        f"sincronizzata {_sync_folder()}/{cfg.USER_DOCS_FOLDER} ({_db_dir() / cfg.USER_DOCS_FOLDER}): per ogni "
        "Codice/Rev nuovo copia il PDF in <configurazione>/CONFIG/<FRS|FS|…>/ prima di proseguire.",
    ], total=total)
    yellow(f"  👉 Il foglio CONFIG aggiornato deve essere associato ai PDF aggiornati in "
           f"{_sync_folder()}/{cfg.USER_DOCS_FOLDER}.")
    return choose_excel()


def _resume_or_start(phase: str, key: str, label: str, **values):
    """Punto di ripresa della voce: chiede se riprendere un'esecuzione interrotta con gli stessi file."""
    import aggiorna_state
    st = aggiorna_state.find(phase, key)
    if st is not None and st.completed():
        yellow(f"\n  ⏯ {label} interrotta il {_when({'created': st.data.get('updated', '')})} con gli STESSI file.\n"
               "     Passi già completati: " + ", ".join(st.completed()) + ".")
        if not _tty() or _choice("Riprendo da dove si era fermata?",
                                 {"S": "sì, riprendi", "N": "no, ricomincia da capo"}) == "S":
            return st
    return aggiorna_state.start(phase, key, excel=str(cfg.EXCEL_PATH), **values)


def aggiorna() -> int:
    """
    Voce A — AGGIORNA (FASE DI AGGIORNAMENTO): il file Excel ha il foglio CONFIG
    aggiornato, ma Funzioni AI e Requisiti sono ancora quelli dei documenti
    precedenti. Step: 1 stato precedente · 2 file Excel aggiornato · 3 FRS
    aggiornati · 4 funzioni nell'indice · 5 Rif. Pagina (controllo dell'utente),
    Funzioni AI e Requisiti · 6 MemoryDBFlotte1000.html · 7 pagina web (a richiesta).
    Interrotta e rilanciata con gli stessi file, riprende da dove si era fermata.
    """
    import aggiorna_state
    _console()
    banner("A · AGGIORNA IL DB FLOTTE",
           "Da usare dopo aver aggiornato Codice/Rev nel foglio CONFIG e i PDF in DOC_FLOTTE: aggiorna Rif. Pagina, "
           f"Funzioni AI e Requisiti dei SOLI documenti cambiati e crea il nuovo {cfg.MEMORY_PAGE_NAME}. "
           "Se la interrompi, rilanciala con gli stessi file: riprende da dove si era fermata. "
           "Le istruzioni per te sono scritte in GIALLO.")
    try:
        old, src, other = _ask_previous()
        if other == "C":
            return completo(ask_excel=True)
        if other == "P":
            return primo_utilizzo()
        if not _ask_excel(2):
            return 1
        new = config_db.build()
        while True:
            step_header(3, "Documenti FRS aggiornati (Codice e/o Rev)", [
                "Confronto del foglio CONFIG aggiornato con lo stato precedente: un documento è aggiornato se "
                "Codice o Rev sono diversi. Solo questi documenti vengono rielaborati.",
            ])
            changes = _show_reference(old, src, new)
            if old is None:
                break
            missing = _check_pdfs(changes)
            if missing:
                yellow(f"\n  ⚠ {len(missing)} FRS aggiornati non hanno ancora il PDF in {cfg.USER_DOCS_FOLDER}:")
                for c in missing[:20]:
                    yellow(f"      • {c.describe()} → {config_db.relative_path(c.config, c.category, c.new_code, c.ext)}")
                yellow("    Copia i PDF e rispondi R per ricontrollare; proseguendo, le loro funzioni avranno\n"
                       f"    «{txt_link_missing()}» in Funzioni AI.")
            if not _tty():
                break
            if not changes:
                yellow(f"\n  ℹ Nessun documento cambiato rispetto allo stato precedente del {_when(old)}.\n"
                       "    Se hai modificato il foglio CONFIG scegli E e indica il file precedente giusto.\n"
                       "    S = prosegui lo stesso: compila solo le celle «Funzioni AI» vuote e crea la memoria.")
            else:
                yellow(f"\n  Verranno rielaborati in Funzioni e Requisiti SOLO i {len(changes)} documenti elencati.\n"
                       "  Se l'elenco non è quello che ti aspetti, scegli E e indica lo stato precedente giusto.")
            opts = {"S": "prosegui", "E": "altro stato precedente"}
            if missing:
                opts["R"] = "ricontrolla i PDF"
            a = _choice("Procedo?", opts)
            if a == "S":
                break
            if a == "E":
                old, src = pick_reference(new)
        key = aggiorna_state.fingerprint("A", cfg.EXCEL_PATH, old, new)
        st = _resume_or_start("A", key, "La voce A", ref=str(src or ""))
    except Aborted:
        yellow("\n  Voce A annullata: nessuna modifica.")
        return 130
    rc = total((old, src), new, st)
    if rc:
        return rc
    say("")
    info(f"[ 98%] Dati della pagina {cfg.OPZIONE0_PAGE_NAME} nel file Excel…")
    try:
        ok = update_web_data(progress=info)
    except KeyboardInterrupt:
        yellow("\n  Scrittura dei dati della pagina interrotta: Funzioni, Requisiti e memoria sono già aggiornati.\n"
               "  Esegui la voce D: riparte da dove era arrivata.")
        return 130
    st.clear()
    if ok:
        offer_copy([_excel()], info)
    step_page(force=False)
    _final_notes(ok)
    return 0 if ok else 1


def step_page(force: bool) -> Path | None:
    """
    STEP 7: pagina DBFlotte1000.html nella cartella sincronizzata DB_ETR1000.
    force=True (PRIMO UTILIZZO): sempre ricreata. Altrimenti solo su richiesta
    dell'utente (default no): la pagina non contiene dati e non va rigenerata.
    """
    page = _sync_page()
    step_header(7, f"Pagina web {cfg.OPZIONE0_PAGE_NAME}" + (" (creazione)" if force else " (facoltativa)"), [
        f"La pagina non contiene dati: a ogni apertura legge il file Excel della sua cartella e i PDF di "
        f"{cfg.USER_DOCS_FOLDER}, quindi resta sempre la stessa e NON va copiata a ogni aggiornamento.",
        "Viene creata di sicuro solo al PRIMO UTILIZZO; negli altri casi solo se lo chiedi tu.",
    ])
    if not force:
        if page.is_file():
            info(f"🌐 {cfg.OPZIONE0_PAGE_NAME} già presente: {page}")
        else:
            yellow(f"  ℹ {cfg.OPZIONE0_PAGE_NAME} non è nella cartella sincronizzata {_sync_folder()}.")
        if not _tty():
            return None
        try:
            a = _choice(f"Ricreo {cfg.OPZIONE0_PAGE_NAME}?", {"N": "no (consigliato se c'è già)", "S": "sì"})
        except Aborted:
            return None
        if a != "S":
            return None
    out = export_web(progress=info, quiet=True)
    done(f"Pagina web: {out}")
    if not _same(out.parent, _db_dir()):
        yellow(f"  👉 Copia {out.name} nella cartella sincronizzata {_sync_folder()} accanto al file Excel "
               "(una volta sola).")
    return out


def _final_notes(ok: bool) -> None:
    pages = [p for p in (REPORT.get("memory") or []) if Path(p).is_file()]
    say("\n" + "═" * W)
    if ok:
        done("AGGIORNAMENTO COMPLETATO")
        yellow(f"  👉 Nella cartella sincronizzata {_sync_folder()} ({_db_dir()}) devono esserci:\n"
               f"       • il file Excel aggiornato ({_excel().name});\n"
               f"       • {cfg.MEMORY_PAGE_NAME} ({pages[0] if pages else 'vedi sopra'});\n"
               f"       • {cfg.OPZIONE0_PAGE_NAME} (sempre la stessa) e {cfg.USER_DOCS_FOLDER} con i PDF aggiornati.\n"
               "     Se nella cartella c'è ancora il file Excel vecchio, spostalo altrove.")
    else:
        yellow("  ⚠ Funzioni, Requisiti e memoria sono aggiornati, ma i dati della pagina NON sono stati scritti:\n"
               "     chiudi il file in Excel ed esegui la voce D.")
    say("═" * W)


def _rif_overview() -> list[tuple[str, str, str]]:
    """Celle «Rif. Pagina» con link (cella, funzione, valore) per il controllo dell'utente."""
    ws = load()[cfg.SHEET_FUNZIONI]
    sh = parse_funzioni(ws)
    last = ws.max_column
    rows = []
    for b in sh.blocks:
        if not b.rif_row:
            continue
        for name, col in sh.config_cols.items():
            if col >= last or not has_link(ws, b.link_row, col):
                continue
            c = ws.cell(b.rif_row, col)
            rows.append((c.coordinate, f"{b.func_id} · {b.doc_id} · {name}", _str(c.value)))
    return rows


def primo_utilizzo() -> int:
    """
    Voce P — PRIMO UTILIZZO: foglio CONFIG aggiornato, nessun MemoryDBFlotte1000.html
    né DBFlotte1000.html. Compilazione standard: Rif. Pagina (voce 3) → controllo
    obbligatorio dell'utente → Funzioni AI e Requisiti (voce 1) → memoria, dati
    della pagina e creazione FORZATA di DBFlotte1000.html. Riprendibile.
    """
    import subprocess
    import aggiorna_state
    _console()
    banner("P · PRIMO UTILIZZO",
           "Nessuno stato precedente: Rif. Pagina, Funzioni AI e Requisiti vengono compilati da zero con la logica "
           f"standard. I riferimenti di pagina li controlli SEMPRE tu prima del calcolo. Alla fine vengono creati "
           f"{cfg.MEMORY_PAGE_NAME} e la pagina {cfg.OPZIONE0_PAGE_NAME}. Se la interrompi, rilanciala con lo "
           "stesso file Excel: riprende da dove si era fermata.")
    try:
        if not _ask_excel(1, 5):
            return 1
        new = config_db.build()
        st = _resume_or_start("P", aggiorna_state.fingerprint("P", cfg.EXCEL_PATH, None, new), "La voce P")
        step_header(2, "Riferimenti di pagina (come la voce 3)", [
            "Il programma cerca nell'indice dei PDF la pagina in cui inizia ogni funzione e la scrive nelle celle "
            "«Rif. Pagina» del foglio Funzioni.",
        ], total=5)
        if st.done("rif_auto"):
            info(f"⏯ Riferimenti di pagina già calcolati il {st.when('rif_auto')}: non vengono ricalcolati.")
        else:
            import funzioni_ai_filter as FAF
            import interrupt_guard
            import old_archive
            import run_options
            run_options.set_update_db(True)
            old_archive.begin("3", "Rif. Pagina (voce P)", details={}, sheets=[cfg.SHEET_FUNZIONI])
            old_archive.set_update_db(True)
            FAF.run_rif_pagina()
            if interrupt_guard.interrupted:
                old_archive.finish("interrotta, dati parziali salvati")
                raise Aborted()
            old_archive.finish("completata")
            st.mark("rif_auto")
        step_header(3, "Controllo dei riferimenti di pagina", [
            "PAUSA: apri il file Excel, controlla i riferimenti di pagina e correggi quelli sbagliati.",
        ], total=5)
        if st.done("rif_review"):
            info(f"⏯ Riferimenti di pagina già controllati il {st.when('rif_review')}.")
        else:
            rows = _rif_overview()
            doubt = [r for r in rows if page_number(r[2]) is None]
            info(f"📑 Celle «Rif. Pagina» con link: {len(rows)}, di cui {len(doubt)} vuote o non numeriche "
                 "(elencate sotto; controlla anche le altre).")
            review_refs(doubt, f"{len(rows)} celle con link")
            st.mark("rif_review")
        step_header(4, "Funzioni AI e Requisiti (come la voce 1)", [
            "Analisi completa: sintesi «Funzioni AI», similarità tra configurazioni e foglio Requisiti con il match. "
            "È il passo più lungo; se lo interrompi riparte dall'ultima funzione elaborata.",
        ], total=5)
        if st.done("ai"):
            info(f"⏯ Funzioni AI e Requisiti già calcolati il {st.when('ai')}.")
        else:
            st.mark("ai_avviata")
            rc = subprocess.call([sys.executable, "-W", "ignore", str(Path(__file__).with_name("funzioni_ai_filter.py")),
                                  "--mode", "1", "--ask"])
            if rc != 0:
                yellow("  ⛔ Analisi non completata: rilancia la voce P con lo stesso file Excel per riprendere.")
                return rc
            st.mark("ai")
    except (Aborted, KeyboardInterrupt):
        yellow("\n  Voce P interrotta: rilanciala con lo stesso file Excel per riprendere da dove si era fermata.")
        return 130
    step_header(5, f"{cfg.MEMORY_PAGE_NAME}, dati della pagina e {cfg.OPZIONE0_PAGE_NAME}", [], total=5)
    rc = primo()
    if rc == 0:
        st.clear()
    return rc


def completo(ask_excel: bool = True) -> int:
    """
    Voce C — il file Excel è GIÀ completo (CONFIG, Funzioni AI e Requisiti
    aggiornati), mancano MemoryDBFlotte1000.html e DBFlotte1000.html: crea la
    memoria per i prossimi aggiornamenti, i dati della pagina e la pagina (se non
    c'è già nella cartella sincronizzata).
    """
    _console()
    banner("C · FILE EXCEL GIÀ COMPLETO",
           f"Crea {cfg.MEMORY_PAGE_NAME} (stato della documentazione per i prossimi aggiornamenti) dal foglio CONFIG, "
           f"scrive i dati della pagina nel file Excel e crea {cfg.OPZIONE0_PAGE_NAME} se manca. "
           "Funzioni e Requisiti non vengono modificati.")
    if ask_excel:
        try:
            if not _ask_excel(1, 2):
                return 1
        except Aborted:
            return 130
    rc = crea_db_config(check=False)
    if rc == 0 and not _sync_page().is_file():
        page = export_web(progress=info, quiet=True)
        done(f"Pagina web creata: {page}")
    return rc


def primo() -> int:
    """
    Chiusura del PRIMO UTILIZZO: memoria del foglio CONFIG, MemoryDBFlotte1000.html,
    dati della pagina nel file Excel e creazione forzata di DBFlotte1000.html nella
    cartella sincronizzata DB_ETR1000.
    """
    page = export_web(progress=info, quiet=True)
    extra = [page] if not _same(page.parent, _db_dir()) else []
    rc = crea_db_config(check=False, extra=extra)
    if rc == 0:
        yellow(f"  👉 Apri {cfg.OPZIONE0_PAGE_NAME} dalla cartella sincronizzata {_sync_folder()}.")
    return rc


def _summary(changes: list, hist: History) -> None:
    say("\n" + "═" * W)
    say("  ✅ Aggiornamento dei documenti cambiati completato — RIEPILOGO")
    say("═" * W)
    rows = [("Documenti cambiati nel foglio CONFIG", len(changes))]
    if changes:
        rows.append(("  di cui FRS", sum(c.is_frs for c in changes)))
    ind = REPORT.get("indice") or {}
    if ind:
        rows += [("Funzioni dell'indice già nel foglio Funzioni", ind.get("presenti", 0)),
                 ("Funzioni dell'indice NON presenti nel foglio Funzioni", ind.get("nuove", 0))]
    casi = REPORT.get("casi") or {}
    if casi:
        rows += [("Funzioni CASO 1 (link mancante)", casi.get("1", 0)),
                 ("Funzioni CASO 2 (funzione non presente)", casi.get("2", 0)),
                 ("Funzioni CASO 3 (ricalcolate)", casi.get("3", 0))]
    if "requisiti" in REPORT:
        c, d = REPORT["requisiti"]
        rows.append(("Requisiti: celle svuotate / righe eliminate", f"{c} / {d}"))
    rd = REPORT.get("req_diff")
    if rd:
        rows.append(("Requisiti: nuovi / eliminati / testo cambiato / match cambiato",
                     f"{rd['nuovi']} / {rd['eliminati']} / {rd['testo']} / {rd['match']}"))
    if "recuperate" in REPORT:
        rows.append(("Celle Funzioni AI vuote ricompilate (altri documenti)", REPORT["recuperate"]))
    rows.append((f"Rif. Pagina con la {txt_invalid()} rossa da sanare", REPORT.get("x", 0)))
    for k, v in rows:
        say(f"  {k:<56} {v}")
    say("")
    say(f"  📊 File Excel     : {cfg.EXCEL_PATH}")
    if hist.folder:
        say(f"  🗂  Storico DB     : {hist.folder}")
    say(f"  🧾 Memoria CONFIG : {cfg.CONFIG_DB_FILE}")
    if REPORT.get("memory"):
        say(f"  🧾 {cfg.MEMORY_PAGE_NAME}: {REPORT['memory'][0]}")
    info(f"⏭  Ora scrivo nel file Excel i dati della pagina {cfg.OPZIONE0_PAGE_NAME} (che non va rigenerata).")
    if REPORT.get("x"):
        yellow(f"\n  ⚠ Ricorda: sostituisci le {REPORT['x']} «{txt_invalid()}» rosse con il nuovo numero di pagina.")
    say("═" * W)


def _not_saved(reason: str, st=None) -> None:
    yellow(f"\n  ⛔ Aggiornamento {reason}: {cfg.MEMORY_PAGE_NAME} NON è stata aggiornata.")
    if st is not None and st.completed():
        yellow("     Passi completati e salvati nel punto di ripresa: " + ", ".join(st.completed()) + ".\n"
               "     Rilancia la voce A indicando gli STESSI file (stato precedente e file Excel): riparte da qui.")
    else:
        yellow("     Rilancia la voce A (AGGIORNA): i documenti cambiati verranno rielaborati.")


def _targets_to_state(targets: list[Target]) -> list[dict]:
    return [{"func_id": t.func_id, "doc_id": t.doc_id, "config": t.config,
             "file": str(t.file) if t.file else "", "state": t.state, "url": t.url} for t in targets]


def _targets_from_state(rows: list[dict]) -> list[Target]:
    return [Target(r["func_id"], r["doc_id"], r["config"], Path(r["file"]) if r.get("file") else None,
                   r.get("state", ""), r.get("url", "")) for r in rows or []]


def total(ref: tuple[dict | None, Path | None] | None = None, new: dict | None = None, st=None) -> int:
    """
    OPZIONE 0 TOTAL (cuore della voce A). Ritorna 0 se completata.

    ref = (stato precedente della documentazione, origine), new = foglio CONFIG
    aggiornato, già scelti dalla voce A (None = letti qui). st = punto di ripresa
    (aggiorna_state.State): i passi già completati con gli stessi file non vengono
    ripetuti. La nuova memoria viene salvata solo allo step 6, cioè se tutti gli
    step terminano con esito positivo.
    """
    import aggiorna_state
    import old_archive
    import run_options
    _console()
    REPORT.clear()
    banner("AGGIORNAMENTO DEI DOCUMENTI CAMBIATI",
           "STEP 4 funzioni nell'indice · 5.1 pulizia · 5.2 Rif. Pagina (con il tuo controllo) · 5.3 CHECK · "
           "5.4 Funzioni AI e Requisiti · 6 memoria. Le istruzioni per te sono scritte in GIALLO.")
    old, src = ref if ref is not None else config_db.reference()
    if new is None:
        new = config_db.build()
    if st is None:
        key = aggiorna_state.fingerprint("A", cfg.EXCEL_PATH, old, new)
        st = aggiorna_state.find("A", key) or aggiorna_state.start("A", key, excel=str(cfg.EXCEL_PATH))
    changes = config_db.diff(old, new) if old is not None else []
    with History("OPZIONE 0 TOTAL") as hist:
        run_options.set_update_db(True)
        old_archive.begin("0", "OPZIONE 0 TOTAL", details={}, sheets=[cfg.SHEET_FUNZIONI, cfg.SHEET_REQUISITI])
        old_archive.set_update_db(True)
        try:
            frs = [c for c in changes if c.is_frs]
            other = [c for c in changes if not c.is_frs]
            old_archive.set_details({"Documenti cambiati": str(len(changes)),
                                     "FRS cambiati": ", ".join(sorted({c.doc_id for c in frs}))})
            if old is None:
                yellow("  ℹ Nessuno stato precedente: salvo solo il foglio CONFIG attuale come riferimento.")
            elif changes:
                sd = _support()
                if not st.done("indice"):
                    step_index(changes, sd)
                    st.mark("indice")
                else:
                    info(f"⏯ STEP 4 (funzioni nell'indice) già mostrato il {st.when('indice')}.")
                if st.done("pulizia"):
                    targets = _targets_from_state(st.get("targets"))
                    REPORT["req_before"] = st.get("req_before") or {}
                    info(f"⏯ STEP 5.1 (pulizia) già eseguito il {st.when('pulizia')}: {len(targets)} funzioni "
                         "riprese dal punto di ripresa, il file Excel non viene ripulito di nuovo.")
                else:
                    targets, _ = step1(frs + other, sd)
                    st.mark("pulizia", targets=_targets_to_state(targets), req_before=REPORT.get("req_before") or {})
                groups = {(t.func_id, t.doc_id) for t in targets}
                resume = st.done("ai_avviata")
                if resume:
                    # 5.2 e 5.3 svuoterebbero le celle «Funzioni AI» già compilate
                    ok = _targets_from_state(st.get("ok"))
                    info(f"⏯ STEP 5.2-5.3 già completati: riprendo il calcolo di Funzioni AI e Requisiti "
                         f"(iniziato il {st.when('ai_avviata')}).")
                else:
                    step2(targets, sd, st)
                    ok = step3(targets)
                    st.mark("ai_avviata", ok=_targets_to_state(ok))
                step4(ok, groups, resume=resume)
                st.mark("ai")
                say("")
                report_requisiti(REPORT.get("req_before") or {})
            else:
                info("Nessun documento cambiato: controllo solo le celle «Funzioni AI» vuote.")
                step4([])
            step5(new)
            st.mark("memoria")
            old_archive.finish("completata")
            hist.ok = True
        except (Aborted, KeyboardInterrupt):
            _not_saved("interrotta", st)
            old_archive.finish("interrotta dall'utente")
            return 130
        except Failed as exc:
            yellow(f"\n  ✖ {exc}")
            _not_saved("non completata", st)
            old_archive.finish(f"non completata: {exc}")
            return 1
        except Exception as exc:
            log.error(f"OPZIONE 0 TOTAL non completata: {exc}", exc_info=True)
            yellow(f"\n  ✖ Errore: {exc}")
            _not_saved("non completata", st)
            old_archive.finish(f"errore: {exc}")
            return 1
    _summary(changes, hist)
    return 0


def web(open_page: bool = True, progress=print) -> int:
    """
    Voce W / AVVIA_WEB.bat: ricrea DBFlotte1000.html nella cartella sincronizzata
    DB_ETR1000 (se non esiste su questo computer: dist/<data>/) e la apre.
    """
    _console()
    from webapp import workbook as W
    xp = W.excel_path()           # EXCEL_PATH oppure il file Excel nella cartella del progetto
    banner(f"PAGINA WEB {cfg.OPZIONE0_PAGE_NAME}",
           "Crea SOLO la pagina (UNA SOLA VOLTA): non contiene dati, a ogni apertura legge il file Excel della "
           f"sua cartella e i PDF di {cfg.USER_DOCS_FOLDER}. Gli aggiornamenti passano dal file Excel "
           f"(voci A e D): la pagina non va rigenerata.")
    if xp:
        info(f"📊 File Excel: {xp}")
    page = export_web(progress)
    say("")
    done(f"Pagina web creata: {page}")
    if not _same(page.parent, _db_dir()):
        yellow(f"  👉 Copia {cfg.OPZIONE0_PAGE_NAME} nella cartella sincronizzata {_sync_folder()} "
               f"(accanto al file Excel e a {cfg.USER_DOCS_FOLDER}). Istruzioni: USER.md")
    if open_page and page.is_file():
        import webbrowser
        info("🌐 Apertura nel browser…")
        try:
            if os.name == "nt":
                os.startfile(str(page))          # type: ignore[attr-defined]
            else:
                webbrowser.open(page.resolve().as_uri())
        except Exception as exc:
            yellow(f"  Apertura automatica non riuscita ({exc}): apri a mano {page}")
    return 0


def memory_only() -> int:
    """Voce 0M: crea solo MemoryDBFlotte1000.html dalla memoria salvata del foglio CONFIG."""
    _console()
    banner(f"PAGINA {cfg.MEMORY_PAGE_NAME}",
           f"Ricrea la pagina (solo testo) con la memoria «{cfg.CONFIG_DB_TITLE}» salvata: il foglio CONFIG "
           "dell'ultimo aggiornamento completato. Il file Excel non viene letto né modificato.")
    table, _src = config_db.reference()
    if table is None:
        yellow("  ✖ Nessuna memoria del foglio CONFIG: esegui prima la voce A (o P al primo utilizzo).")
        return 1
    pages = memory_page(table, progress=info)
    if not pages:
        return 1
    yellow(f"  👉 Copia {cfg.MEMORY_PAGE_NAME} nella cartella sincronizzata {_sync_folder()}.")
    return 0


def web_data_only() -> int:
    """Voce 0D: scrive nel file Excel solo i dati della pagina DBFlotte1000.html."""
    _console()
    banner("D · DATI DELLA PAGINA WEB NEL FILE EXCEL",
           f"Scrive nel file Excel i dati di {cfg.OPZIONE0_PAGE_NAME} (foglio nascosto «{cfg.WEB_DATA_SHEET}»), "
           "come al termine della voce A. Le spiegazioni AI già calcolate sono riusate: se interrotta, "
           "rilanciala e riparte da dove era arrivata. Poi copia il file Excel nella cartella sincronizzata.")
    if not choose_excel():
        return 1
    if not update_web_data(progress=info):
        return 1
    offer_copy([_excel()], info)
    return 0


def main() -> int:
    import argparse
    import app_logging
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except Exception:
            pass
    app_logging.setup(logging.INFO)
    ap = argparse.ArgumentParser(description="Aggiornamento del DB Flotte (senza opzioni: voce A, AGGIORNA)")
    ap.add_argument("--aggiorna", action="store_true",
                    help="voce A (default): AGGIORNAMENTO dei soli FRS cambiati, memoria in DB_ETR1000")
    ap.add_argument("--primo-utilizzo", action="store_true",
                    help="voce P (PRIMO UTILIZZO): Rif. Pagina, controllo, Funzioni AI e Requisiti, memoria e pagina")
    ap.add_argument("--completo", action="store_true",
                    help="voce C: file Excel già completo → memoria, dati della pagina e pagina (se manca)")
    ap.add_argument("--primo", action="store_true",
                    help="solo la chiusura della voce P: memoria CONFIG, dati della pagina e pagina web")
    ap.add_argument("--scegli-excel", action="store_true", help="sceglie solo il file Excel da aggiornare")
    ap.add_argument("--total", action="store_true",
                    help="solo l'OPZIONE 0 TOTAL, senza i dati della pagina (voce avanzata)")
    ap.add_argument("--crea-db-config", action="store_true",
                    help="solo la memoria del foglio CONFIG + dati della pagina (voce avanzata 0C)")
    ap.add_argument("--web", action="store_true",
                    help=f"crea solo la pagina {cfg.OPZIONE0_PAGE_NAME} in DB_ETR1000 (voce W, AVVIA_WEB.bat)")
    ap.add_argument("--no-open", action="store_true", help="con --web: non aprire la pagina nel browser")
    ap.add_argument("--web-data", action="store_true",
                    help=f"solo i dati di {cfg.OPZIONE0_PAGE_NAME} nel file Excel (voce D)")
    ap.add_argument("--memory", action="store_true",
                    help=f"solo {cfg.MEMORY_PAGE_NAME} dalla memoria salvata (voce avanzata 0M)")
    a = ap.parse_args()
    _console()
    if a.scegli_excel:
        return 0 if choose_excel() else 1
    if a.primo_utilizzo:
        return primo_utilizzo()
    if a.completo:
        return completo()
    if a.primo:
        return primo()
    if a.memory:
        return memory_only()
    if a.web_data:
        return web_data_only()
    if a.web:
        return web(open_page=not a.no_open)
    if a.crea_db_config:
        return crea_db_config()
    if a.total:
        return total()
    return aggiorna()


if __name__ == "__main__":
    sys.exit(main())
