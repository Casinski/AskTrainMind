"""
opzione0.py — voci del terminale developer per l'aggiornamento del DB Flotte.

Percorsi guidati (guida visiva: GUIDA_AGGIORNAMENTO.html):
    A  AGGIORNA       python opzione0.py            (= --aggiorna; ex voce 0 + 0D)
    P  PRIMO UTILIZZO python opzione0.py --primo    (dopo la voce 1: 0C + 0W)
    D  DATI PAGINA    python opzione0.py --web-data (ex 0D)
    W  PAGINA WEB     python opzione0.py --web      (ex 0W, AVVIA_WEB.bat)
Voci avanzate: 0C (--crea-db-config), 0M (--memory), solo OPZIONE 0 TOTAL (--total).

OPZIONE 0 CREA DB CONFIG (voce 0C)
    Legge il foglio CONFIG e salva la memoria "FOGLIO CONFIG CODICE-REV FRS
    PER CONFIGURAZIONE" (config_db.py): Codice e Rev di ogni DOC ID per
    ogni configurazione. Serve a creare (o ricreare) il riferimento quando
    lo decide l'utente.

OPZIONE 0 TOTAL (voce 0, aggiornamento incrementale dopo una modifica del
foglio CONFIG). Aggiorna SOLO il file Excel del DB Flotte: nessuna pagina web.
    STEP 0  nuova memoria del foglio CONFIG (come la voce 0C), tenuta da parte,
            e confronto con quella salvata: un documento e' cambiato se ha
            Codice o Rev diversi.
    STEP 1  per ogni FRS cambiato, nelle funzioni con quel DOC ID e quella
            configurazione:
              - file presente nella cartella <cfg>/CONFIG/FRS → Rif. Pagina e
                Funzioni AI svuotati (sfondo bianco);
              - file assente → Link e Rif. Pagina svuotati, Funzioni AI =
                "LINK DOCUMENTALE NON INSERITO" (sfondo salmone);
            in entrambi i casi le celle del foglio Requisiti della
            configurazione vengono svuotate (riga eliminata se resta vuota).
            Documenti non FRS cambiati e collegati nel foglio Funzioni: "X"
            rossa in Rif. Pagina (la pagina web non li mostra finche' l'utente
            non reinserisce il riferimento di pagina).
    STEP 2  nuovo Rif. Pagina (stessa ricerca dell'opzione 3); i riferimenti
            mancanti o non numerici li inserisce l'utente nel file Excel. Le
            celle rimaste vuote → "FUNZIONE NON PRESENTE" (sfondo giallo).
    STEP 3  CHECK dei casi ammessi (1 link mancante, 2 funzione non presente,
            3 da ricalcolare); le anomalie le sana l'utente.
    STEP 4  Funzioni AI e Requisiti ricalcolati (opzione 1) solo per le
            celle del caso 3; in piu' le celle "Funzioni AI" VUOTE di altri
            documenti (cancellate per sbaglio) con link e Rif. Pagina vengono
            compilate di nuovo; quelle compilate restano invariate.
    STEP 5  solo se TUTTI gli step sono terminati con esito positivo la
            nuova memoria dello STEP 0 viene salvata e diventa il riferimento.
            In caso di errore o interruzione la memoria resta quella di prima:
            l'utente riparte da capo con l'OPZIONE 0 TOTAL.

All'avvio (TOTAL e CREA DB CONFIG) il file Excel viene copiato in
"DB_FLOTTE HISTORY OPZ. 0/<AAAA-MM-GG_hh-mm-ss>/": la copia resta solo se
l'opzione termina con successo.

python opzione0.py --web   voce 0W: solo la pagina dist/<data>/DBFlotte1000.html
                           dal file Excel attuale (AVVIA_WEB.bat)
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
STEP_PCT = {0: 0, 1: 5, 2: 12, 3: 22, 4: 30, 5: 97}


def step_header(n: int | str, title: str, what: list[str] = ()) -> None:
    """Intestazione di uno STEP con l'elenco di cosa succede."""
    pct = STEP_PCT.get(n)
    tag = f"[{pct:3d}%] " if pct is not None else ""
    say("\n" + f"┌─ {tag}STEP {n}/5 · {title} ".ljust(W, "─"))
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
# STEP 1
# ---------------------------------------------------------------------------

def step1(changes: list[config_db.Change], sd) -> tuple[list[Target], list[dict]]:
    step_header(1, "Pulizia delle funzioni dei documenti aggiornati", [
        "FRS con il file nella cartella <configurazione>/CONFIG/FRS: Rif. Pagina e Funzioni AI svuotati "
        "(sfondo bianco), da ricalcolare.",
        f"FRS senza file o senza link: Funzioni AI = «{txt_link_missing()}».",
        "Foglio Requisiti: svuotate le celle della configurazione (riga eliminata se resta vuota).",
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
                req_items.add(t.key)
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

def step2(targets: list[Target], sd) -> None:
    check = [t for t in targets if t.state == "check"]
    step_header(2, f"Ricerca del nuovo Riferimento di pagina ({len(check)} funzioni)", [
        "Il programma cerca nei PDF aggiornati la pagina in cui inizia ogni funzione (come la voce 3).",
        "I riferimenti mancanti o non numerici li inserisci tu nel file Excel, poi confermi con S.",
        f"Celle lasciate vuote → «{txt_not_present()}» in Funzioni AI (sfondo giallo).",
    ])
    if not check:
        info("Nessuna funzione da controllare: nessun FRS aggiornato ha file e link.")
        return
    import rif_pagina
    from analysis_scope import Scope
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
        stats = rif_pagina.write_refs(ws, [fr for fr in functions if fr.refs])
        info(f"🔎 Riferimenti di pagina trovati e scritti: {stats.written} su {len(cells)}")
    except Exception as exc:
        log.error(f"Ricerca del Rif. Pagina non completata: {exc}", exc_info=True)
        yellow(f"  Ricerca automatica non riuscita ({exc}): i riferimenti vanno inseriti a mano.")
    save(wb)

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
    done(f"Esito STEP 2: {n_ok} funzioni con riferimento di pagina, {n_np} «{txt_not_present()}»")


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
    step_header(3, "CHECK delle funzioni aggiornate", [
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
    """Celle «Funzioni AI» di documenti NON aggiornati, controllate allo STEP 4."""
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


def step4(ok: list[Target]) -> int:
    step_header(4, "Ricalcolo Funzioni AI e Requisiti", [
        "Per le funzioni del CASO 3 dei documenti aggiornati: sintesi «Funzioni AI», similarità e match "
        "del foglio Requisiti (come la voce 1), solo per la loro configurazione.",
        "Controllo delle altre celle «Funzioni AI» (documenti non aggiornati): quelle VUOTE con link e "
        "Rif. Pagina vengono compilate e i loro requisiti rimatchati; quelle compilate restano invariate.",
    ])
    wb = load()
    ws = wb[cfg.SHEET_FUNZIONI]
    sh = parse_funzioni(ws)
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
    todo = list(ok) + es.recover
    if not todo:
        info("Nessuna cella «Funzioni AI» da compilare.")
        return 0
    only = set(es.cells)
    for t in ok:
        b, col = sh.find(t.func_id, t.doc_id), sh.col(t.config)
        if b and b.ai_row and col:
            only.add((b.ai_row, col))
    del wb
    import funzioni_ai_filter as FAF
    import run_options
    from analysis_scope import Scope
    base = getattr(cfg, "REQ_BASE_CONFIG", "VZI_Base")
    configs = sorted({t.config for t in todo} | {base})
    params = run_options.Option1Params(
        overwrite="S",
        scope=Scope(sorted({t.doc_id for t in todo}), sorted({t.func_id for t in todo}), configs),
        only_cells=only, mark_not_updated=False)
    if not FAF.check_prerequisites():
        raise Failed("analisi AI non avviabile: Ollama non raggiungibile o file Excel mancante "
                     "(vedi i messaggi sopra)")
    info(f"⏳ Avvio dell'analisi AI su {len(only)} celle (il dettaglio segue nel log)…\n")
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
    done("STEP 4 terminato")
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
    """MemoryDBFlotte1000.html: copia di solo testo del foglio CONFIG (riferimento dell'OPZIONE 0 TOTAL)."""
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
    dest = Path(cfg.ONEDRIVE_DOCS_ROOT).parent
    files = [Path(f) for f in files if f and Path(f).is_file()]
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


def _sync_folder() -> str:
    """Nome della cartella sincronizzata che contiene DOC_FLOTTE (es. DB_ETR1000)."""
    parts = [x for x in re.split(r"[\\/]", str(cfg.ONEDRIVE_DOCS_ROOT)) if x]
    return parts[-2] if len(parts) > 1 else "DB_ETR1000"


def export_web(progress=print, quiet: bool = False) -> Path:
    """
    Voce 0W / AVVIA_WEB.bat, da eseguire UNA SOLA VOLTA: crea in dist/<AAAA-MM-GG>/
    SOLO la pagina DBFlotte1000.html (senza dati: all'apertura legge il file Excel
    della propria cartella e i PDF di DOC_FLOTTE) e LEGGIMI.txt. Non modifica il
    file Excel e non ricalcola nulla: i dati li scrive la voce 0C.
    """
    import export_user
    import web_data
    from webapp import workbook as W
    out = Path(cfg.DIST_DIR) / datetime.now().strftime("%Y-%m-%d")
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
    step_header(5, "Chiusura: DB Flotte aggiornato e nuova memoria CONFIG", [
        f"Tutti gli step sono terminati con esito positivo: il file Excel {Path(cfg.EXCEL_PATH).name} "
        f"è aggiornato. Subito dopo vengono scritti nel file Excel i dati della pagina web.",
        f"Il foglio CONFIG letto allo STEP 0 diventa il nuovo riferimento: memoria «{cfg.CONFIG_DB_TITLE}» "
        f"e {cfg.MEMORY_PAGE_NAME}.",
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


def _reference_choices() -> list[tuple[str, Path, dict | None]]:
    """Memorie salvate e file Excel precedenti (storico, _OLD, cartella del file Excel)."""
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
        xl += [p for p in _xlsx_in(folder, pat) if not _same(p, cur)]
    xl.sort(key=lambda p: p.stat().st_mtime, reverse=True)
    out += [("excel", p, None) for p in xl[:12]]
    return out


def pick_reference(new: dict) -> tuple[dict | None, Path | None]:
    """L'utente sceglie il riferimento: una memoria salvata o il foglio CONFIG di un file Excel precedente."""
    ch = _reference_choices()
    yellow("\n  Con cosa confronto il foglio CONFIG attuale? Scegli il foglio CONFIG di PRIMA delle tue modifiche,")
    yellow("  cioè quello con cui sono stati generati i fogli Funzioni e Requisiti attuali.")
    for i, (kind, p, t) in enumerate(ch, 1):
        if kind == "memoria":
            n = len(config_db.diff(t, new))
            yellow(f"     {i}) memoria del {_when(t)} (file Excel {t.get('excel', '?')}) → {n} documenti cambiati")
        else:
            yellow(f"     {i}) foglio CONFIG del file Excel {p.name} (modificato il {_mtime(p)})")
        info(f"   {p}", 2)
    yellow("     oppure scrivi il percorso completo di un file Excel precedente (o di MemoryDBFlotte1000.html)")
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
    return Path(cfg.ONEDRIVE_DOCS_ROOT).parent / cfg.OPZIONE0_PAGE_NAME


def aggiorna() -> int:
    """
    Voce A — AGGIORNA (percorso unico dopo una modifica del foglio CONFIG e dei PDF):
    sceglie il file Excel, mostra il riferimento e i documenti cambiati, esegue
    l'OPZIONE 0 TOTAL, scrive i dati della pagina web nel file Excel (ex voce 0D)
    e propone la copia nella cartella sincronizzata.
    """
    _console()
    banner("A · AGGIORNA IL DB FLOTTE",
           "Da usare dopo aver aggiornato Codice/Rev nel foglio CONFIG e i PDF in DOC_FLOTTE. Fa tutto in "
           "sequenza: confronto del foglio CONFIG con quello dell'ultimo aggiornamento, Funzioni e Requisiti "
           "dei soli documenti cambiati, nuova memoria (MemoryDBFlotte1000.html) e dati della pagina "
           f"{cfg.OPZIONE0_PAGE_NAME} nel file Excel. Le istruzioni per te sono scritte in GIALLO.")
    try:
        if not choose_excel():
            return 1
        new = config_db.build()
        old, src = config_db.reference()
        while True:
            changes = _show_reference(old, src, new)
            if not _tty():
                break
            if old is None:
                yellow("\n  Non trovo il foglio CONFIG dell'ultimo aggiornamento (MemoryDBFlotte1000.html).\n"
                       "    E = indico il file Excel PRECEDENTE (quello con cui sono stati generati Funzioni e Requisiti):\n"
                       "        verranno aggiornati solo i documenti cambiati;\n"
                       "    G = Funzioni e Requisiti sono GIÀ aggiornati al foglio CONFIG attuale: salvo solo la\n"
                       "        memoria e i dati della pagina.")
                a = _choice("Come procedo?", {"E": "file Excel precedente", "G": "già aggiornati"})
                if a == "G":
                    return crea_db_config(check=False)
            elif not changes:
                yellow(f"\n  ℹ Nessun documento cambiato rispetto al foglio CONFIG del {_when(old)}.\n"
                       "    Se invece hai modificato il foglio CONFIG, la memoria è già stata riscritta dopo la\n"
                       "    modifica (es. voce 0C): scegli E e indica il file Excel precedente.\n"
                       "    S = prosegui lo stesso: ricompila solo le celle «Funzioni AI» vuote e riscrive i dati della pagina.")
                a = _choice("Come procedo?", {"S": "prosegui", "E": "file Excel precedente"})
            else:
                yellow(f"\n  Verranno rielaborati in Funzioni e Requisiti SOLO i {len(changes)} documenti elencati sopra.\n"
                       "  Se l'elenco non è quello che ti aspetti, scegli E e indica il foglio CONFIG di prima delle modifiche.")
                a = _choice("Procedo?", {"S": "sì", "E": "altro riferimento"})
            if a == "S":
                break
            old, src = pick_reference(new)
    except Aborted:
        yellow("\n  Voce A annullata: nessuna modifica.")
        return 130
    chosen = src is not None and src != config_db.reference()[1]
    rc = total((old, src), new)
    if rc:
        if chosen:
            yellow(f"  ℹ Quando rilanci la voce A scegli di nuovo E e lo stesso riferimento:\n      {src}")
        return rc
    say("")
    info(f"[ 98%] Dati della pagina {cfg.OPZIONE0_PAGE_NAME} nel file Excel…")
    try:
        ok = update_web_data(progress=info)
    except KeyboardInterrupt:
        yellow("\n  Scrittura dei dati della pagina interrotta: Funzioni, Requisiti e memoria sono già aggiornati.\n"
               "  Esegui la voce D: riparte da dove era arrivata.")
        return 130
    pages = [p for p in (REPORT.get("memory") or []) if Path(p).is_file()]
    if ok:
        offer_copy([_excel(), *pages[:1]], info)
    say("\n" + "═" * W)
    if ok:
        done("AGGIORNAMENTO COMPLETATO")
        yellow(f"  👉 Nella cartella sincronizzata {_sync_folder()} devono esserci il file Excel aggiornato e\n"
               f"     {cfg.MEMORY_PAGE_NAME} (se non li hai copiati ora, copiali a mano da:\n"
               f"       {_excel()}\n       {pages[0] if pages else cfg.MEMORY_PAGE_NAME}).\n"
               f"     Se nella cartella c'è ancora il file Excel vecchio, spostalo altrove.\n"
               f"     Poi apri {cfg.OPZIONE0_PAGE_NAME}: NON va rigenerata.")
    else:
        yellow("  ⚠ Funzioni, Requisiti e memoria sono aggiornati, ma i dati della pagina NON sono stati scritti:\n"
               "     chiudi il file in Excel ed esegui la voce D.")
    if not _sync_page().is_file() and Path(cfg.ONEDRIVE_DOCS_ROOT).parent.is_dir():
        yellow(f"  ℹ {cfg.OPZIONE0_PAGE_NAME} non è nella cartella sincronizzata: creala con la voce W.")
    say("═" * W)
    return 0 if ok else 1


def primo() -> int:
    """
    Voce P (dopo la voce 1): memoria del foglio CONFIG, MemoryDBFlotte1000.html,
    dati della pagina nel file Excel e pagina DBFlotte1000.html, con la copia
    nella cartella sincronizzata.
    """
    page = export_web(progress=info, quiet=True)
    extra = [page] if not _sync_page().is_file() else []
    rc = crea_db_config(check=False, extra=extra)
    if rc == 0:
        yellow(f"  👉 Apri {cfg.OPZIONE0_PAGE_NAME} dalla cartella sincronizzata {_sync_folder()}.")
    return rc


def _summary(changes: list, hist: History) -> None:
    say("\n" + "═" * W)
    say("  ✅ OPZIONE 0 TOTAL completata — RIEPILOGO")
    say("═" * W)
    rows = [("Documenti cambiati nel foglio CONFIG", len(changes))]
    if changes:
        rows.append(("  di cui FRS", sum(c.is_frs for c in changes)))
    casi = REPORT.get("casi") or {}
    if casi:
        rows += [("Funzioni CASO 1 (link mancante)", casi.get("1", 0)),
                 ("Funzioni CASO 2 (funzione non presente)", casi.get("2", 0)),
                 ("Funzioni CASO 3 (ricalcolate)", casi.get("3", 0))]
    if "requisiti" in REPORT:
        c, d = REPORT["requisiti"]
        rows.append(("Requisiti: celle svuotate / righe eliminate", f"{c} / {d}"))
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


def _not_saved(reason: str) -> None:
    yellow(f"\n  ⛔ OPZIONE 0 TOTAL {reason}: la memoria del foglio CONFIG NON è stata aggiornata.\n"
           "     Rilancia la voce A (AGGIORNA): i documenti cambiati verranno rielaborati.")


def total(ref: tuple[dict | None, Path | None] | None = None, new: dict | None = None) -> int:
    """
    OPZIONE 0 TOTAL. Ritorna 0 se completata.

    La nuova memoria del foglio CONFIG (STEP 0, come la voce 0C) resta in
    memoria e viene salvata come riferimento solo allo STEP 5, cioè se tutti
    gli step terminano con esito positivo; altrimenti l'utente riparte da capo.
    'ref' (memoria di riferimento, origine) e 'new' (foglio CONFIG attuale) già
    letti e confermati dalla voce A (aggiorna()); None = letti qui.
    """
    import old_archive
    import run_options
    _console()
    REPORT.clear()
    banner("OPZIONE 0 TOTAL",
           "Aggiornamento incrementale del DB Flotte dopo una modifica di Codice/Rev nel foglio CONFIG: "
           "STEP 0 memoria · STEP 1 pulizia · STEP 2 Rif. Pagina · STEP 3 CHECK · STEP 4 Funzioni AI e "
           "Requisiti · STEP 5 chiusura. Poi scrive i dati della pagina web nel file Excel. "
           "Le istruzioni per te sono scritte in GIALLO.")
    with History("OPZIONE 0 TOTAL") as hist:
        run_options.set_update_db(True)
        old_archive.begin("0", "OPZIONE 0 TOTAL", details={}, sheets=[cfg.SHEET_FUNZIONI, cfg.SHEET_REQUISITI])
        old_archive.set_update_db(True)
        try:
            step_header(0, f"Confronto del foglio CONFIG con {cfg.MEMORY_PAGE_NAME}", [
                "Legge Codice e Rev di ogni DOC ID per configurazione dal foglio CONFIG aggiornato e "
                "tiene la nuova memoria da parte: diventa il riferimento solo se l'opzione termina con successo.",
                f"La confronta con la memoria dell'ultimo aggiornamento ({cfg.MEMORY_PAGE_NAME} / "
                "config_db.json, la più recente): un documento è cambiato se Codice o Rev sono diversi. "
                "Solo i documenti cambiati vengono rielaborati.",
            ])
            old, src = ref if ref is not None else config_db.reference()
            if new is None:
                new = config_db.build()
            n = sum(len(d["codes"]) for d in new["docs"])
            info(f"📖 Letti dal foglio CONFIG: {len(new['docs'])} DOC ID, {n} coppie Codice/Rev")
            if src:
                info(f"🧾 Memoria di riferimento: {src}")
            if old is None:
                yellow("  ℹ Nessuna memoria precedente del foglio CONFIG: la creo ora come riferimento.\n"
                       "    Le prossime esecuzioni dell'OPZIONE 0 TOTAL aggiorneranno solo i documenti cambiati\n"
                       "    rispetto a questa memoria (Codice o Rev diversi). Il DB Flotte non viene modificato.")
                changes = []
            else:
                changes = config_db.diff(old, new)
                info(f"🧾 Memoria salvata del {old.get('created', '?')}: {len(changes)} documenti cambiati")
            frs = [c for c in changes if c.is_frs]
            other = [c for c in changes if not c.is_frs]
            for c in changes:
                item(f"{'FRS' if c.is_frs else c.category:<4} {c.describe()}  ({c.kind})")
            old_archive.set_details({"Documenti cambiati": str(len(changes)),
                                     "FRS cambiati": ", ".join(sorted({c.doc_id for c in frs}))})
            if changes:
                sd = _support()
                targets, _ = step1(frs + other, sd)
                step2(targets, sd)
                ok = step3(targets)
                step4(ok)
            elif old is not None:
                info("Nessun documento cambiato: salto gli STEP 1-3.")
                step4([])
            else:
                info("Prima esecuzione: salto gli STEP 1-4.")
            step5(new)
            old_archive.finish("completata")
            hist.ok = True
        except (Aborted, KeyboardInterrupt):
            _not_saved("interrotta")
            old_archive.finish("interrotta dall'utente")
            return 130
        except Failed as exc:
            yellow(f"\n  ✖ {exc}")
            _not_saved("non completata")
            old_archive.finish(f"non completata: {exc}")
            return 1
        except Exception as exc:
            log.error(f"OPZIONE 0 TOTAL non completata: {exc}", exc_info=True)
            yellow(f"\n  ✖ Errore: {exc}")
            _not_saved("non completata")
            old_archive.finish(f"errore: {exc}")
            return 1
    _summary(changes, hist)
    return 0


def web(open_page: bool = True, progress=print) -> int:
    """Voce 0W / AVVIA_WEB.bat: crea dist/<data>/DBFlotte1000.html (una sola volta) e la apre."""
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
                    help="voce A (default): OPZIONE 0 TOTAL + dati della pagina + copia nella cartella sincronizzata")
    ap.add_argument("--primo", action="store_true",
                    help="voce P dopo la voce 1: memoria CONFIG, dati della pagina e pagina web")
    ap.add_argument("--scegli-excel", action="store_true", help="sceglie solo il file Excel da aggiornare")
    ap.add_argument("--total", action="store_true",
                    help="solo l'OPZIONE 0 TOTAL, senza i dati della pagina (voce avanzata)")
    ap.add_argument("--crea-db-config", action="store_true",
                    help="solo la memoria del foglio CONFIG + dati della pagina (voce avanzata 0C)")
    ap.add_argument("--web", action="store_true",
                    help=f"crea solo la pagina dist/<data>/{cfg.OPZIONE0_PAGE_NAME} (voce W, AVVIA_WEB.bat)")
    ap.add_argument("--no-open", action="store_true", help="con --web: non aprire la pagina nel browser")
    ap.add_argument("--web-data", action="store_true",
                    help=f"solo i dati di {cfg.OPZIONE0_PAGE_NAME} nel file Excel (voce D)")
    ap.add_argument("--memory", action="store_true",
                    help=f"solo {cfg.MEMORY_PAGE_NAME} dalla memoria salvata (voce avanzata 0M)")
    a = ap.parse_args()
    _console()
    if a.scegli_excel:
        return 0 if choose_excel() else 1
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
