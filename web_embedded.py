"""
web_embedded.py
---------------
Voce W1 del terminale developer: pagina DBFlotte1000.html AUTONOMA.

La pagina della voce W non contiene dati: a ogni apertura chiede la cartella
DB_ETR1000 (sincronizzata con OneDrive) per leggere il file Excel e i PDF di
DOC_FLOTTE. Chi non vuole aggiungere la cartella ai propri file non può quindi
vedere i documenti. La voce W1 crea invece una pagina che contiene già:

  * il file Excel del DB Flotte della cartella DB_ETR1000 (con i dati della
    pagina nel foglio nascosto _ATM_WEB, scritti dalle voci A / P / C / D);
  * tutti i PDF richiamati dal file Excel (fogli Funzioni e CONFIG), letti da
    DB_ETR1000/DOC_FLOTTE.

La pagina si carica su SharePoint e si apre con doppio clic (o scaricandola):
non chiede nessuna cartella. È una fotografia: dopo un aggiornamento (voce A o
D) va ricreata con la voce W1.

Accorgimenti per tempi e dimensioni (DOC_FLOTTE può superare i 10 GB):
  * solo i PDF richiamati dal file Excel (non tutta la cartella);
  * PDF identici (stesso contenuto in più configurazioni) incorporati una volta;
  * compressione facoltativa (W1_PDF_PROFILE) in più processi paralleli;
  * cache dei PDF compressi e delle impronte: le esecuzioni successive
    rielaborano solo i PDF nuovi o cambiati (pochi minuti);
  * scrittura a flusso (memoria costante) in un file temporaneo locale;
  * nella pagina ogni PDF viene decodificato solo quando si apre.

Uso:
    python web_embedded.py                     # interattivo (voce W1)
    python web_embedded.py --profile ridotta --out D:\\pagine --yes
"""
from __future__ import annotations

import argparse
import base64
import hashlib
import json
import logging
import os
import sys
import threading
import time
from concurrent.futures import FIRST_COMPLETED, ProcessPoolExecutor, ThreadPoolExecutor, wait
from datetime import datetime
from pathlib import Path
from urllib.parse import unquote

import config as cfg

PROGRAM_DIR = Path(__file__).resolve().parent
log = logging.getLogger("web_embedded")

PROFILES = {
    "originale": "PDF così come sono (la più veloce, nessuna elaborazione)",
    "compatta": "riscrittura senza perdita di qualità (di solito -5/-30%)",
    "ridotta": "come «compatta» + immagini a {dpi} dpi in JPEG (testo e disegni vettoriali identici; "
               "molto più piccola per i documenti scansionati)",
}
LINE = 3 * 1024 * 1024            # byte per riga base64 (multiplo di 3: righe decodificabili una per una)
CACHE_VERSION = 1

YELLOW, GREEN, RESET = "\033[93m", "\033[92m", "\033[0m"


def say(msg: str = "") -> None:
    print(msg, flush=True)


def yellow(msg: str) -> None:
    say(f"{YELLOW}{msg}{RESET}")


def green(msg: str) -> None:
    say(f"{GREEN}{msg}{RESET}")


def _gb(n: float) -> str:
    return f"{n / 1e9:.2f} GB" if n >= 1e9 else f"{n / 1e6:.1f} MB"


def _eta(seconds: float) -> str:
    from progress import fmt_eta
    return fmt_eta(seconds)


# ---------------------------------------------------------------------------
# Cartella, file Excel e PDF richiamati
# ---------------------------------------------------------------------------

def db_dir() -> Path:
    import config_db
    return config_db.db_dir()


def excel_candidates(folder: Path) -> list[Path]:
    """File Excel del DB Flotte nella cartella DB_ETR1000 (il più recente per primo)."""
    try:
        out = [p for p in folder.glob("*.xls[xm]") if p.is_file() and not p.name.startswith("~$")
               and "flotte" in p.name.lower()]
    except OSError:
        out = []
    return sorted(out, key=lambda p: p.stat().st_mtime, reverse=True)


class Resolver:
    """Percorso relativo DOC_FLOTTE/... -> file nella cartella DB_ETR1000 (maiuscole/minuscole indifferenti)."""

    def __init__(self, root: Path):
        self.root = root
        self.cache: dict[Path, dict[str, Path]] = {}

    def _list(self, d: Path) -> dict[str, Path]:
        if d not in self.cache:
            try:
                self.cache[d] = {p.name.lower(): p for p in d.iterdir()}
            except OSError:
                self.cache[d] = {}
        return self.cache[d]

    def find(self, rel: str) -> Path | None:
        rel = unquote(rel).replace("\\", "/").strip("/")
        p = self.root / rel
        if p.is_file():
            return p
        cur = self.root
        segs = [s for s in rel.split("/") if s]
        for i, s in enumerate(segs):
            nxt = self._list(cur).get(s.lower())
            if nxt is None:
                return None
            cur = nxt
        return cur if cur.is_file() else None


def online_only(p: Path) -> bool:
    """Windows/OneDrive: file «solo online» (si scarica alla lettura, molto più lento)."""
    try:
        attrs = getattr(os.stat(p), "st_file_attributes", 0)
    except OSError:
        return False
    return bool(attrs & (0x00400000 | 0x00040000 | 0x00001000))   # RECALL_ON_DATA_ACCESS | RECALL_ON_OPEN | OFFLINE


# ---------------------------------------------------------------------------
# Impronte e compressione (processi paralleli, risultati in cache)
# ---------------------------------------------------------------------------

def cache_dir() -> Path:
    d = getattr(cfg, "W1_CACHE_DIR", None)
    d = Path(d) if d else Path(cfg.HISTORY_DIR) / "w1_cache"
    try:
        d.mkdir(parents=True, exist_ok=True)
    except OSError:
        d = PROGRAM_DIR / ".w1_cache"
        d.mkdir(parents=True, exist_ok=True)
    return d


def _sha1(path: str) -> str:
    h = hashlib.sha1()
    with open(path, "rb") as f:
        for b in iter(lambda: f.read(8 * 1024 * 1024), b""):
            h.update(b)
    return h.hexdigest()


def _cached(cache: str, sha: str, profile: str) -> tuple[str, int] | None:
    """(file da incorporare, dimensione) dalla cache, se il PDF è già stato elaborato con questo profilo."""
    if profile == "originale":
        return None
    p = Path(cache) / f"{sha}.{profile}.pdf"
    if p.is_file():
        return str(p), p.stat().st_size
    if (Path(cache) / f"{sha}.{profile}.orig").is_file():          # compressione inutile: si usa l'originale
        return "", 0
    return None


def prepare(path: str, profile: str, cache: str, sha: str = "", dpi: int = 150, quality: int = 80) -> dict:
    """
    Impronta (sha1) del PDF e, se richiesto, versione compressa in cache. Eseguita in
    processi separati (PyMuPDF non lavora in parallelo nei thread).
    Ritorna {sha, out (file da incorporare, "" = originale), size, note}.
    """
    sha = sha or _sha1(path)
    if profile == "originale":
        return {"sha": sha, "out": "", "size": 0, "note": ""}
    hit = _cached(cache, sha, profile)
    if hit is not None:
        return {"sha": sha, "out": hit[0], "size": hit[1], "note": "cache"}
    src_size = os.path.getsize(path)
    dst = Path(cache) / f"{sha}.{profile}.pdf"
    tmp = dst.with_name(f"{dst.name}.{os.getpid()}.tmp")
    note = ""
    try:
        import fitz
        doc = fitz.open(path)
        try:
            if doc.needs_pass or doc.is_encrypted:
                raise ValueError("PDF protetto")
            if profile == "ridotta":
                if hasattr(doc, "rewrite_images"):
                    doc.rewrite_images(dpi_threshold=int(dpi * 1.3), dpi_target=int(dpi), quality=int(quality))
                else:
                    note = "PyMuPDF senza rewrite_images: solo compressione senza perdita"
            opts = dict(garbage=3, deflate=True, deflate_images=True, deflate_fonts=True)
            try:
                doc.save(str(tmp), use_objstms=1, **opts)
            except TypeError:                 # PyMuPDF meno recente
                doc.save(str(tmp), **opts)
        finally:
            doc.close()
        size = tmp.stat().st_size
        if size < src_size * 0.97:
            os.replace(tmp, dst)
            return {"sha": sha, "out": str(dst), "size": size, "note": note}
        tmp.unlink(missing_ok=True)
    except Exception as exc:              # PDF non elaborabile: si incorpora l'originale
        try:
            tmp.unlink(missing_ok=True)
        except OSError:
            pass
        note = f"non compresso ({exc})"
    try:
        (Path(cache) / f"{sha}.{profile}.orig").write_text(note or "compressione inutile", encoding="utf-8")
    except OSError:
        pass
    return {"sha": sha, "out": "", "size": 0, "note": note}


class Index:
    """Impronte già calcolate: (percorso, dimensione, data) -> sha1, per non rileggere i PDF non cambiati."""

    def __init__(self, folder: Path):
        self.file = folder / "index.json"
        try:
            data = json.loads(self.file.read_text(encoding="utf-8"))
            self.map = data.get("files", {}) if data.get("v") == CACHE_VERSION else {}
        except (OSError, ValueError):
            self.map = {}
        self.lock = threading.Lock()

    @staticmethod
    def key(p: Path) -> str:
        st = p.stat()
        return f"{str(p).lower()}|{st.st_size}|{st.st_mtime_ns}"

    def get(self, p: Path) -> str:
        try:
            return self.map.get(self.key(p), "")
        except OSError:
            return ""

    def put(self, p: Path, sha: str) -> None:
        try:
            with self.lock:
                self.map[self.key(p)] = sha
        except OSError:
            pass

    def save(self) -> None:
        try:
            with self.lock:
                tmp = self.file.with_suffix(".tmp")
                tmp.write_text(json.dumps({"v": CACHE_VERSION, "files": self.map}), encoding="utf-8")
                os.replace(tmp, self.file)
        except OSError as exc:
            log.warning("indice W1 non salvato: %s", exc)


class Meter:
    """Avanzamento per byte con velocità e tempo stimato."""

    def __init__(self, label: str, total_files: int, total_bytes: int):
        self.label, self.nf, self.nb = label, total_files, max(1, total_bytes)
        self.f = self.b = 0
        self.t0 = self.last = time.time()

    def add(self, nbytes: int, files: int = 1, force: bool = False) -> None:
        self.f += files
        self.b += nbytes
        now = time.time()
        if not force and now - self.last < 2:
            return
        self.last = now
        el = max(0.001, now - self.t0)
        speed = self.b / el
        left = (self.nb - self.b) / speed if speed > 0 else 0
        say(f"  [{min(100, self.b * 100 // self.nb):3d}%] {self.label}: {self.f}/{self.nf} file · "
            f"{_gb(self.b)} di {_gb(self.nb)} · {speed / 1e6:.0f} MB/s · restano ~{_eta(left)}")


def process_all(paths: list[Path], profile: str, workers: int, idx: Index) -> dict[Path, dict]:
    """Impronta (e compressione) di tutti i PDF: risultati per percorso. Ctrl+C: il lavoro fatto resta in cache."""
    cache = str(cache_dir())
    dpi, q = int(getattr(cfg, "W1_IMAGE_DPI", 150)), int(getattr(cfg, "W1_JPEG_QUALITY", 80))
    res: dict[Path, dict] = {}
    todo: list[tuple[Path, str]] = []
    for p in paths:
        sha = idx.get(p)
        if sha and profile == "originale":
            res[p] = {"sha": sha, "out": "", "size": 0, "note": "cache"}
            continue
        hit = _cached(cache, sha, profile) if sha else None
        if hit is not None:
            res[p] = {"sha": sha, "out": hit[0], "size": hit[1], "note": "cache"}
            continue
        todo.append((p, sha))
    if not todo:
        say(f"  ✔ Tutti i {len(paths)} PDF sono già elaborati (cache): nessuna attesa.")
        return res
    sizes = {p: p.stat().st_size for p, _ in todo}
    total = sum(sizes.values())
    what = "Impronte dei PDF" if profile == "originale" else f"Compressione «{profile}» dei PDF"
    say(f"  {what}: {len(todo)} file da elaborare ({_gb(total)}), {len(paths) - len(todo)} già in cache · "
        f"{workers} {'thread' if profile == 'originale' else 'processi'} in parallelo")
    meter = Meter(what, len(todo), total)
    # impronte: lettura del disco (thread); compressione: PyMuPDF in processi separati
    Pool = ThreadPoolExecutor if profile == "originale" else ProcessPoolExecutor
    pool = Pool(max_workers=workers)
    saved = time.time()
    try:
        pending = {pool.submit(prepare, str(p), profile, cache, sha, dpi, q): p for p, sha in todo}
        while pending:
            done, _ = wait(pending, timeout=5, return_when=FIRST_COMPLETED)
            for fu in done:
                p = pending.pop(fu)
                try:
                    r = fu.result()
                except Exception as exc:                 # processo terminato in modo anomalo
                    log.warning("W1 %s: %s", p, exc)
                    r = {"sha": _sha1(str(p)), "out": "", "size": 0, "note": f"errore ({exc})"}
                res[p] = r
                idx.put(p, r["sha"])
                if r.get("note") and r["note"] != "cache":
                    log.info("W1 %s: %s", p.name, r["note"])
                meter.add(sizes[p])
            if time.time() - saved > 30:
                idx.save()
                saved = time.time()
        meter.add(0, 0, force=True)
    except KeyboardInterrupt:
        pool.shutdown(wait=False, cancel_futures=True)
        idx.save()
        raise
    finally:
        pool.shutdown(wait=True, cancel_futures=True)
    idx.save()
    return res


# ---------------------------------------------------------------------------
# Scrittura della pagina (a flusso)
# ---------------------------------------------------------------------------

def _write_b64(out, src: Path, meter: Meter | None = None) -> None:
    with open(src, "rb") as f:
        while True:
            b = f.read(LINE)
            if not b:
                break
            out.write(base64.b64encode(b))
            out.write(b"\n")
            if meter:
                meter.add(len(b), 0)


def write_page(page: Path, html: str, xlsx: Path, blobs: list[Path]) -> int:
    """Interfaccia + file Excel + PDF (uno per blocco, in base64) in un file temporaneo, poi sostituzione."""
    head, sep, tail = html.rpartition("</body>")
    if not sep:
        head, tail = html, ""
    page.parent.mkdir(parents=True, exist_ok=True)
    tmp = page.with_name(f".~{page.name}.tmp")
    total = sum(p.stat().st_size for p in blobs) + xlsx.stat().st_size
    meter = Meter("Scrittura della pagina", len(blobs) + 1, total)
    try:
        with open(tmp, "wb", buffering=16 * 1024 * 1024) as out:
            out.write(head.encode("utf-8"))
            out.write(b'\n<script type="application/x-atm-xlsx" id="atmXlsx">\n')
            _write_b64(out, xlsx, meter)
            out.write(b"</script>\n")
            meter.add(0, 1)
            for i, p in enumerate(blobs):
                out.write(f'<script type="application/x-atm-pdf" id="atmPdf{i}">\n'.encode("ascii"))
                _write_b64(out, p, meter)
                out.write(b"</script>\n")
                meter.add(0, 1)
            out.write(sep.encode("utf-8") + tail.encode("utf-8"))
        meter.add(0, 0, force=True)
        os.replace(tmp, page)
    except BaseException:
        try:
            tmp.unlink(missing_ok=True)
        except OSError:
            pass
        raise
    return page.stat().st_size


# ---------------------------------------------------------------------------
# Voce W1
# ---------------------------------------------------------------------------

def _ask(prompt: str, default: str = "", interactive: bool = True) -> str:
    if not interactive:
        return default
    try:
        v = input(f"{YELLOW}  ➜ {prompt}{f' [{default}]' if default else ''}: {RESET}").strip()
    except EOFError:
        return default
    return v or default


def _yes(prompt: str, default: bool, interactive: bool) -> bool:
    v = _ask(prompt + (" (S/n)" if default else " (s/N)"), "", interactive).lower()
    return default if not v else v in ("s", "si", "sì", "y", "yes")


def run(profile: str | None = None, out_dir: Path | None = None, excel: Path | None = None,
        folder: Path | None = None, interactive: bool = True, workers: int | None = None) -> int:
    import export_user
    import web_data

    t0 = time.time()
    say("═" * 100)
    say(f"  W1 · PAGINA AUTONOMA {getattr(cfg, 'W1_PAGE_NAME', cfg.OPZIONE0_PAGE_NAME)} CON I DOCUMENTI INCORPORATI")
    say("═" * 100)
    say("  Crea la pagina con dentro il file Excel del DB Flotte e TUTTI i PDF che richiama (fogli Funzioni e\n"
        "  CONFIG): l'utente la apre da SharePoint o con doppio clic, senza indicare la cartella DB_ETR1000.\n"
        "  È una fotografia: dopo un aggiornamento (voce A o D) ricreala con la voce W1 (rielabora solo i PDF nuovi).")

    # 1. cartella DB_ETR1000 e file Excel
    root = Path(folder) if folder else db_dir()
    if not root.is_dir():
        v = _ask(f"Cartella DB_ETR1000 non trovata ({root}): scrivi il percorso", "", interactive)
        root = Path(v.strip('"')) if v else root
    if not root.is_dir():
        yellow(f"  ✖ Cartella DB_ETR1000 non trovata: {root} (CONFIG: DB_ETR1000_DIR / ONEDRIVE_DOCS_ROOT)")
        return 1
    say(f"\n  📁 Cartella DB_ETR1000: {root}")
    if excel:
        xp = Path(excel)
    else:
        cands = excel_candidates(root)
        if not cands:
            yellow(f"  ✖ Nessun file Excel «DB Flotte…» in {root}.")
            return 1
        xp = cands[0]
        if len(cands) > 1 and interactive:
            say("  File Excel nella cartella:")
            for i, c in enumerate(cands, 1):
                say(f"    {i}) {c.name}  ({datetime.fromtimestamp(c.stat().st_mtime):%d/%m/%Y %H:%M})")
            v = _ask("Quale file Excel incorporare? (numero)", "1", interactive)
            if v.isdigit() and 1 <= int(v) <= len(cands):
                xp = cands[int(v) - 1]
    if not xp.is_file():
        yellow(f"  ✖ File Excel non trovato: {xp}")
        return 1
    say(f"  📊 File Excel: {xp.name}  ({datetime.fromtimestamp(xp.stat().st_mtime):%d/%m/%Y %H:%M})")

    # 2. dati della pagina nel file Excel (foglio _ATM_WEB)
    st, _h = web_data.status(xp)
    got = web_data.read_data(xp)
    if not got:
        yellow(f"  ✖ Il file Excel non contiene i dati della pagina (foglio nascosto «{web_data.SHEET}»): esegui la "
               "voce D (o A / P / C), copia il file in DB_ETR1000 e rilancia la voce W1.")
        return 1
    head, data = got
    if st == "stale":
        yellow("  ⚠ Il file Excel è stato modificato dopo l'ultimo calcolo dei dati della pagina: la pagina mostrerà\n"
               "    i dati di quel calcolo. Per allinearla esegui prima la voce A (foglio CONFIG cambiato) o la voce D.")
        if not _yes("Continuo lo stesso?", False, interactive):
            return 1
    files: dict[str, str] = data.get("files") or {}
    say(f"  ✔ Dati della pagina del {head.get('created', '?')}: {len(files)} documenti richiamati")

    # 3. PDF richiamati nella cartella DOC_FLOTTE
    say(f"\n  🔎 Ricerca dei PDF in {root / str(getattr(cfg, 'USER_DOCS_FOLDER', 'DOC_FLOTTE'))}…")
    rs = Resolver(root)
    found: dict[str, Path] = {}
    missing: dict[str, str] = {}
    for fid, rel in files.items():
        p = rs.find(rel)
        if p:
            found[fid] = p
        else:
            missing[fid] = unquote(rel)
    paths = sorted(set(found.values()))
    src_bytes = sum(p.stat().st_size for p in paths)
    say(f"  ✔ {len(paths)} file trovati ({_gb(src_bytes)}), {len(set(missing.values()))} mancanti")
    if missing:
        for m in sorted(set(missing.values()))[:10]:
            yellow(f"    • manca {m}")
        if len(set(missing.values())) > 10:
            yellow(f"    … e altri {len(set(missing.values())) - 10} (nella pagina restano con 🌐 SharePoint)")
    if not paths:
        yellow("  ✖ Nessun PDF trovato: controlla la cartella DOC_FLOTTE.")
        return 1
    off = [p for p in paths if online_only(p)]
    if off:
        yellow(f"  ⚠ {len(off)} PDF ({_gb(sum(p.stat().st_size for p in off))}) sono «solo online» in OneDrive: verranno\n"
               "    scaricati durante la lettura (più lento). Per velocizzare: tasto destro su DOC_FLOTTE →\n"
               "    «Mantieni sempre su questo dispositivo» e attendi la fine della sincronizzazione.")

    # 4. profilo di compressione
    profile = (profile or str(getattr(cfg, "W1_PDF_PROFILE", "compatta"))).lower()
    if profile not in PROFILES:
        profile = "compatta"
    dpi = int(getattr(cfg, "W1_IMAGE_DPI", 150))
    if interactive:
        say("\n  Compressione dei PDF (i risultati restano in cache per le prossime volte):")
        keys = list(PROFILES)
        for i, k in enumerate(keys, 1):
            say(f"    {i}) {k:<9} {PROFILES[k].format(dpi=dpi)}")
        v = _ask("Profilo (numero o nome)", str(keys.index(profile) + 1), interactive).lower()
        profile = keys[int(v) - 1] if v.isdigit() and 1 <= int(v) <= len(keys) else (v if v in PROFILES else profile)
    n = workers or int(getattr(cfg, "W1_WORKERS", 0) or 0) or max(1, (os.cpu_count() or 2) - 1)
    if profile == "originale":
        n = max(4, min(16, n * 2))              # lettura dal disco: più thread aiutano OneDrive
    say(f"  Profilo: {profile}")

    # 5. destinazione
    name = str(getattr(cfg, "W1_PAGE_NAME", "") or cfg.OPZIONE0_PAGE_NAME)
    out = Path(out_dir) if out_dir else Path(cfg.DIST_DIR) / f"{datetime.now():%Y-%m-%d}_W1"
    if interactive and not out_dir:
        v = _ask("Cartella in cui creare la pagina (Invio = proposta)", str(out), interactive)
        out = Path(v.strip('"'))
    page = out / name
    try:
        if root.resolve() in [page.parent.resolve(), *page.parent.resolve().parents]:
            yellow("  ⚠ La cartella scelta è dentro DB_ETR1000 (sincronizzata): OneDrive caricherà la pagina intera.")
    except OSError:
        pass

    # 6. impronte, compressione e PDF uguali
    say("")
    cdir = cache_dir()
    idx = Index(cdir)
    try:
        res = process_all(paths, profile, n, idx)
    except KeyboardInterrupt:
        yellow("\n  Interrotto: il lavoro fatto è in cache, rilanciando la voce W1 riparte da lì.")
        return 1
    by_sha: dict[str, int] = {}          # stesso contenuto (sha1) = un solo blocco nella pagina
    blob_of: dict[Path, int] = {}
    blobs: list[Path] = []
    for p in paths:
        r = res[p]
        if r["sha"] not in by_sha:
            by_sha[r["sha"]] = len(blobs)
            blobs.append(Path(r["out"]) if r.get("out") else p)
        blob_of[p] = by_sha[r["sha"]]
    emb_bytes = sum(b.stat().st_size for b in blobs)
    est = int((emb_bytes + xp.stat().st_size) * 4 / 3) + 3_000_000
    dup = len(paths) - len(blobs)
    say(f"\n  📦 PDF da incorporare: {len(blobs)} ({dup} doppioni tolti) · {_gb(src_bytes)} → {_gb(emb_bytes)}"
        f"{f' (-{100 - emb_bytes * 100 // max(1, src_bytes)}%)' if emb_bytes < src_bytes else ''}")
    say(f"  📄 Dimensione stimata della pagina: {_gb(est)}")
    lim = int(getattr(cfg, "W1_MAX_PAGE_MB", 2500)) * 1_000_000
    if est > lim:
        yellow(f"  ⚠ La pagina supera {_gb(lim)} (W1_MAX_PAGE_MB): si aprirà lentamente e richiede molta memoria\n"
               f"    del browser (scaricarla da SharePoint richiede tempo).{' Prova il profilo «ridotta».' if profile != 'ridotta' else ''}")
        if not _yes("Creo la pagina lo stesso?", True, interactive):
            return 1

    # 7. pagina
    spf = (data.get("meta") or {}).get("spfolder", "") or head.get("spfolder", "")
    created = datetime.now().strftime("%d/%m/%Y %H:%M")
    emb = {"v": 1, "created": created, "profile": profile, "count": len(blobs), "bytes": est,
           "excel": {"name": xp.name, "mtime": int(xp.stat().st_mtime * 1000), "size": xp.stat().st_size},
           "pdfs": {fid: blob_of[p] for fid, p in found.items()}}
    html = export_user.shell_html(name, spf, root.name, extra={"embedded": emb})
    say(f"\n  ✍ Scrittura di {page}…")
    try:
        size = write_page(page, html, xp, blobs)
    except KeyboardInterrupt:
        yellow("\n  Interrotto durante la scrittura: la pagina non è stata creata (i PDF elaborati restano in cache).")
        return 1
    except OSError as exc:
        yellow(f"  ✖ Pagina non scritta: {exc}")
        return 1
    say("")
    green(f"  ✔ Pagina autonoma creata in {_eta(time.time() - t0)}: {page}")
    green(f"    {_gb(size)} · {len(blobs)} PDF incorporati · file Excel {xp.name}")
    say(f"  👉 Caricala su SharePoint (es. nella cartella {root.name}): l'utente la apre con doppio clic o la\n"
        "     scarica e la apre dal browser (Edge / Chrome), senza scegliere nessuna cartella.\n"
        "     Dopo ogni aggiornamento del DB Flotte (voci A / D) ricreala con la voce W1.")
    return 0


def main() -> int:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except Exception:
            pass
    if os.name == "nt":
        os.system("")                       # colori ANSI nel prompt di Windows
    logging.basicConfig(level=logging.WARNING, format="%(levelname)s %(name)s: %(message)s")
    ap = argparse.ArgumentParser(description="Voce W1: pagina DBFlotte1000.html con file Excel e PDF incorporati")
    ap.add_argument("--profile", choices=list(PROFILES), help="compressione dei PDF (default W1_PDF_PROFILE)")
    ap.add_argument("--out", type=Path, help="cartella in cui creare la pagina (default dist/<data>_W1)")
    ap.add_argument("--excel", type=Path, help="file Excel (default: il più recente «DB Flotte…» in DB_ETR1000)")
    ap.add_argument("--db-dir", type=Path, help="cartella DB_ETR1000 (default DB_ETR1000_DIR / ONEDRIVE_DOCS_ROOT)")
    ap.add_argument("--workers", type=int, help="processi paralleli (default W1_WORKERS)")
    ap.add_argument("--yes", action="store_true", help="nessuna domanda: valori di default")
    a = ap.parse_args()
    interactive = not a.yes and bool(sys.stdin) and sys.stdin.isatty()
    try:
        return run(a.profile, a.out, a.excel, a.db_dir, interactive, a.workers)
    except KeyboardInterrupt:
        say("\n  Interrotto.")
        return 1


if __name__ == "__main__":
    sys.exit(main())
