"""
web_data.py
-----------
Dati della pagina web DBFlotte1000.html DENTRO il file Excel del DB Flotte.

La pagina DBFlotte1000.html (voce P o W) si crea UNA sola volta: non contiene i
dati, li legge all'apertura dal file Excel che sta nella sua stessa cartella
(DB_ETR1000, accanto a DOC_FLOTTE). I dati (Esplora, Chiedi, Guida, conoscenza
dell'AI, indice del testo dei PDF) sono calcolati dal programma e salvati nel
foglio nascosto «_ATM_WEB» del file Excel:

    A1      intestazione JSON {app, v, created, excel, chunks, size, fp}
    A2..An  dati JSON compressi (deflate) in base64, a pezzi di 32000 caratteri

«fp» è l'impronta dei fogli CONFIG, Funzioni e Requisiti al momento del
calcolo: la pagina la ricalcola e avvisa se il file Excel è stato modificato a
mano dopo l'ultimo aggiornamento dei dati (stesse regole in webapp/static/loader.js).

Il foglio si scrive modificando direttamente il pacchetto .xlsx (gli altri
fogli restano identici byte per byte). Aggiornamento con le voci A / P (e 0C)
oppure da solo con la voce D:

    python web_data.py [percorso.xlsx]
"""
from __future__ import annotations

import base64
import html
import json
import logging
import os
import re
import sys
import time
import zipfile
import zlib
from datetime import datetime
from pathlib import Path

import config as cfg

log = logging.getLogger("web_data")

SHEET = getattr(cfg, "WEB_DATA_SHEET", "_ATM_WEB")
FP_SHEETS = (getattr(cfg, "SHEET_CONFIG", "CONFIG"), getattr(cfg, "SHEET_FUNZIONI", "Funzioni"),
             getattr(cfg, "SHEET_REQUISITI", "Requisiti"))
CHUNK = 32000                      # una cella Excel contiene al massimo 32767 caratteri
VERSION = 1
PART = "xl/worksheets/atm_web.xml"
REL_ID = "rIdAtmWeb"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
WS_TYPE = NS_R + "/worksheet"
WS_CT = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"


class ExcelBusy(RuntimeError):
    """Il file Excel è aperto (bloccato) e non si può riscrivere."""


# ---------------------------------------------------------------------------
# Lettura grezza del pacchetto .xlsx (stesse regole di loader.js)
# ---------------------------------------------------------------------------

_ENT = {"amp": "&", "lt": "<", "gt": ">", "quot": '"', "apos": "'"}


def _unxml(s: str) -> str:
    def rep(m):
        e = m.group(1)
        if e[0] == "#":
            try:
                return chr(int(e[2:], 16) if e[1] in "xX" else int(e[1:]))
            except ValueError:
                return m.group(0)
        return _ENT.get(e, m.group(0))
    return re.sub(r"&(#x[0-9a-fA-F]+|#[0-9]+|[a-zA-Z]+);", rep, s)


def _attrs(tag: str) -> dict:
    return {k.split(":")[-1] if k != "r:id" else "r:id": _unxml(v)
            for k, v in re.findall(r'([\w:]+)="([^"]*)"', tag)}


def _rich_text(xml: str) -> str:
    xml = re.sub(r"<rPh\b.*?</rPh>", "", xml, flags=re.S)
    return "".join(_unxml(t) for t in re.findall(r"<t(?:\s[^>]*)?>(.*?)</t>", xml, flags=re.S))


def _target(base: str, target: str) -> str:
    if target.startswith("/"):
        return target[1:]
    parts = base.split("/")[:-1]
    for seg in target.split("/"):
        if seg == "..":
            parts = parts[:-1]
        elif seg and seg != ".":
            parts.append(seg)
    return "/".join(parts)


def workbook_sheets(z: zipfile.ZipFile) -> list[dict]:
    """[{name, rid, state, part}] nell'ordine del file."""
    wb = z.read("xl/workbook.xml").decode("utf-8")
    rels = z.read("xl/_rels/workbook.xml.rels").decode("utf-8")
    targets = {a.get("Id"): a for a in (_attrs(t) for t in re.findall(r"<Relationship\b[^>]*>", rels))}
    out = []
    for tag in re.findall(r"<(?:\w+:)?sheet\b[^>]*>", wb):
        a = _attrs(tag)
        rid = a.get("r:id") or a.get("id") or ""
        t = targets.get(rid, {})
        out.append({"name": a.get("name", ""), "rid": rid, "state": a.get("state", "visible"),
                    "part": _target("xl/workbook.xml", t.get("Target", "")) if t else ""})
    return out


def _shared_strings(z: zipfile.ZipFile) -> list[str]:
    rels = z.read("xl/_rels/workbook.xml.rels").decode("utf-8")
    part = "xl/sharedStrings.xml"
    for t in re.findall(r"<Relationship\b[^>]*>", rels):
        a = _attrs(t)
        if a.get("Type", "").endswith("/sharedStrings"):
            part = _target("xl/workbook.xml", a.get("Target", ""))
    try:
        xml = z.read(part).decode("utf-8")
    except KeyError:
        return []
    return [_rich_text(si) for si in re.findall(r"<si\b[^>]*>(.*?)</si>|<si\s*/>", xml, flags=re.S)]


_CELL = re.compile(r"<c\b([^>]*?)(?:/>|>(.*?)</c>)", re.S)
_WS = re.compile(r"[ \t\r\n\f\v\u00a0]+")
_XESC = re.compile(r"_x([0-9A-Fa-f]{4})_")


def _col(letters: str) -> int:
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n


def _num(v: str) -> str:
    try:
        n = float(v)
    except ValueError:
        return v
    if n != n or n in (float("inf"), float("-inf")):
        return v
    r = round(n)
    if abs(n - r) < 1e-9:
        return str(int(r))
    s = f"{n:.6f}".rstrip("0").rstrip(".")
    return "0" if s in ("-0", "") else s


def _fnv(h: int, data: bytes) -> int:
    for b in data:
        h = ((h ^ b) * 0x01000193) & 0xFFFFFFFF
    return h


def sheet_fingerprint(xml: str, shared: list[str]) -> str:
    """
    Impronta dei valori scritti (non delle formule) di un foglio: "<fnv1a32 hex>:<celle>".
    Regole identiche a fingerprint() di loader.js.
    """
    h, n, row, col = 0x811C9DC5, 0, 0, 0
    for m in _CELL.finditer(xml):
        a, inner = m.group(1), m.group(2) or ""
        r = re.search(r'\br="([A-Z]+)(\d+)"', a)
        if r:
            col, row = _col(r.group(1)), int(r.group(2))
        else:
            col += 1
        if "<f" in inner and re.search(r"<f[\s>/]", inner):
            continue
        t = re.search(r'\bt="(\w+)"', a)
        t = t.group(1) if t else "n"
        v = re.search(r"<v(?:\s[^>]*)?>(.*?)</v>", inner, re.S)
        v = _unxml(v.group(1)) if v else None
        if t == "s":
            try:
                val = shared[int(v)] if v is not None else ""
            except (ValueError, IndexError):
                val = ""
        elif t == "inlineStr":
            val = _rich_text(inner)
        elif t == "n":
            val = _num(v) if v is not None else ""
        elif t == "e":
            continue
        else:
            val = v or ""
        if t in ("s", "inlineStr", "str"):
            val = _WS.sub("", _XESC.sub(lambda x: chr(int(x.group(1), 16)), val))
        if not val:
            continue
        h = _fnv(h, f"R{row}C{col}={val}\u0001".encode("utf-8"))
        n += 1
    return f"{h:08x}:{n}"


def fingerprint(z: zipfile.ZipFile, sheets: list[dict] | None = None) -> dict:
    sheets = sheets or workbook_sheets(z)
    by = {s["name"]: s for s in sheets}
    shared = _shared_strings(z)
    out = {}
    for name in FP_SHEETS:
        s = by.get(name)
        out[name] = sheet_fingerprint(z.read(s["part"]).decode("utf-8"), shared) if s and s["part"] else ""
    return out


# ---------------------------------------------------------------------------
# Lettura / scrittura del foglio _ATM_WEB
# ---------------------------------------------------------------------------

def read_header(xp: Path) -> dict | None:
    """Intestazione dei dati della pagina nel file Excel (None se assente)."""
    try:
        with zipfile.ZipFile(xp) as z:
            s = next((s for s in workbook_sheets(z) if s["name"] == SHEET), None)
            if not s or not s["part"]:
                return None
            xml = z.read(s["part"]).decode("utf-8")
            m = re.search(r'<c\b([^>]*\br="A1"[^>]*)>(.*?)</c>', xml, re.S)
            if not m:
                return None
            if re.search(r'\bt="s"', m.group(1)):          # file risalvato da Excel: stringhe condivise
                v = re.search(r"<v>(\d+)</v>", m.group(2))
                txt = _shared_strings(z)[int(v.group(1))] if v else ""
            else:
                txt = _rich_text(m.group(2))
    except (OSError, KeyError, IndexError, zipfile.BadZipFile):
        return None
    try:
        return json.loads(txt)
    except ValueError:
        return None


def read_data(xp: Path) -> tuple[dict, dict] | None:
    """(intestazione, dati) della pagina letti dal foglio _ATM_WEB del file Excel (None se assenti)."""
    try:
        with zipfile.ZipFile(xp) as z:
            s = next((s for s in workbook_sheets(z) if s["name"] == SHEET), None)
            if not s or not s["part"]:
                return None
            xml = z.read(s["part"]).decode("utf-8")
            shared = _shared_strings(z) if 't="s"' in xml else []
    except (OSError, KeyError, zipfile.BadZipFile):
        return None
    col = {}
    for m in re.finditer(r'<c\b([^>]*\br="A(\d+)"[^>]*)>(.*?)</c>', xml, re.S):
        if re.search(r'\bt="s"', m.group(1)):
            v = re.search(r"<v>(\d+)</v>", m.group(3))
            col[int(m.group(2))] = shared[int(v.group(1))] if v else ""
        else:
            col[int(m.group(2))] = _rich_text(m.group(3))
    try:
        head = json.loads(col.get(1, ""))
        parts = [col.get(i, "") for i in range(2, 2 + int(head["chunks"]))]
        if not all(parts):
            return None
        raw = zlib.decompress(base64.b64decode("".join(parts)), -15)
        return head, json.loads(raw.decode("utf-8"))
    except (ValueError, KeyError, TypeError, zlib.error):
        return None


def status(xp: Path) -> tuple[str, dict | None]:
    """("ok" | "stale" | "missing", intestazione): i dati della pagina sono allineati ai fogli?"""
    head = read_header(xp)
    if not head:
        return "missing", None
    try:
        with zipfile.ZipFile(xp) as z:
            fp = fingerprint(z)
    except (OSError, KeyError, zipfile.BadZipFile):
        return "missing", head
    return ("ok" if fp == head.get("fp") else "stale"), head


def _sheet_xml(cells: list[str]) -> bytes:
    rows = []
    for i, txt in enumerate(cells, 1):
        rows.append(f'<row r="{i}"><c r="A{i}" t="inlineStr"><is><t>{html.escape(txt, quote=False)}</t></is></c></row>')
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            f'<sheetData>{"".join(rows)}</sheetData></worksheet>').encode("utf-8")


def _drop_sheet(files: dict, sheets: list[dict]) -> None:
    """Toglie dal pacchetto un foglio _ATM_WEB già presente (parte, relazione, tipo, voce)."""
    old = next((s for s in sheets if s["name"] == SHEET), None)
    if not old:
        return
    wb = files["xl/workbook.xml"].decode("utf-8")
    wb = re.sub(r"<(?:\w+:)?sheet\b[^>]*\bname=\"" + re.escape(html.escape(SHEET)) + r"\"[^>]*/>", "", wb)
    files["xl/workbook.xml"] = wb.encode("utf-8")
    if old["rid"]:
        rels = files["xl/_rels/workbook.xml.rels"].decode("utf-8")
        rels = re.sub(r"<Relationship\b[^>]*\bId=\"" + re.escape(old["rid"]) + r"\"[^>]*/>", "", rels)
        files["xl/_rels/workbook.xml.rels"] = rels.encode("utf-8")
    if old["part"]:
        files.pop(old["part"], None)
        d, f = old["part"].rsplit("/", 1)
        files.pop(f"{d}/_rels/{f}.rels", None)
        ct = files["[Content_Types].xml"].decode("utf-8")
        ct = re.sub(r"<Override\b[^>]*\bPartName=\"/" + re.escape(old["part"]) + r"\"[^>]*/>", "", ct)
        files["[Content_Types].xml"] = ct.encode("utf-8")


def embed(xp: Path, data: dict, progress=print) -> dict:
    """Scrive i dati della pagina nel foglio nascosto _ATM_WEB del file Excel. Ritorna l'intestazione."""
    xp = Path(xp)
    raw = json.dumps(data, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
    co = zlib.compressobj(9, zlib.DEFLATED, -15)
    b64 = base64.b64encode(co.compress(raw) + co.flush()).decode("ascii")
    chunks = [b64[i:i + CHUNK] for i in range(0, len(b64), CHUNK)]

    with zipfile.ZipFile(xp) as z:
        infos = z.infolist()
        files = {i.filename: z.read(i.filename) for i in infos}
        sheets = workbook_sheets(z)
        fp = fingerprint(z, sheets)
    missing = [s for s in FP_SHEETS if not fp.get(s)]
    if missing:
        raise ValueError(f"Fogli mancanti in {xp.name}: {', '.join(missing)}")
    head = {"app": "AskTrainMind", "v": VERSION, "created": datetime.now().isoformat(timespec="seconds"),
            "excel": xp.name, "chunks": len(chunks), "size": len(raw), "fp": fp,
            "spfolder": (data.get("meta") or {}).get("spfolder", ""),
            "note": "Dati della pagina web DBFlotte1000.html (AskTrainMind): non modificare questo foglio."}

    _drop_sheet(files, sheets)
    wb = files["xl/workbook.xml"].decode("utf-8")
    ids = [int(x) for x in re.findall(r"<(?:\w+:)?sheet\b[^>]*\bsheetId=\"(\d+)\"", wb)]
    prefix = re.match(r"<(\w+:)?sheets\b", re.search(r"<(?:\w+:)?sheets\b", wb).group(0)).group(1) or ""
    tag = (f'<{prefix}sheet xmlns:r="{NS_R}" name="{SHEET}" sheetId="{max(ids, default=0) + 1}" '
           f'state="veryHidden" r:id="{REL_ID}"/>')
    wb = re.sub(r"</(?:\w+:)?sheets>", lambda m: tag + m.group(0), wb, count=1)
    files["xl/workbook.xml"] = wb.encode("utf-8")
    rels = files["xl/_rels/workbook.xml.rels"].decode("utf-8")
    rels = rels.replace("</Relationships>",
                        f'<Relationship Id="{REL_ID}" Type="{WS_TYPE}" Target="/{PART}"/></Relationships>')
    files["xl/_rels/workbook.xml.rels"] = rels.encode("utf-8")
    ct = files["[Content_Types].xml"].decode("utf-8")
    ct = ct.replace("</Types>", f'<Override PartName="/{PART}" ContentType="{WS_CT}"/></Types>')
    files["[Content_Types].xml"] = ct.encode("utf-8")
    files[PART] = _sheet_xml([json.dumps(head, ensure_ascii=False), *chunks])

    tmp = xp.with_name(f".~atm_{xp.stem}.tmp")
    names = [i.filename for i in infos if i.filename in files] + \
            [n for n in files if n not in {i.filename for i in infos}]
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as out:
        for n in names:
            out.writestr(zipfile.ZipInfo(n, date_time=time.localtime()[:6]), files[n], zipfile.ZIP_DEFLATED)
    try:
        os.replace(tmp, xp)
    except PermissionError as exc:
        tmp.unlink(missing_ok=True)
        raise ExcelBusy(f"{xp.name} è aperto in Excel (o bloccato da OneDrive): chiudilo e usa la voce D "
                        "per scrivere i dati della pagina web.") from exc
    progress(f"  ✔ Dati della pagina web scritti nel foglio nascosto «{SHEET}» di {xp.name}: "
             f"{len(raw) / 1e6:.1f} MB di dati ({len(chunks)} celle)")
    return head


def update(progress=print, xp: Path | None = None) -> dict | None:
    """
    Calcola i dati della pagina dal file Excel (default: quello del progetto) e
    li salva nel suo foglio _ATM_WEB. Ritorna l'intestazione (None se non riuscito).
    """
    import export_user
    from webapp import workbook as W
    xp = Path(xp) if xp else W.excel_path()
    if not xp or not Path(xp).is_file():
        progress(f"  ✖ File Excel non trovato: {xp or cfg.EXCEL_PATH}")
        return None
    t0 = time.time()
    progress(f"  🌐 Dati della pagina web {getattr(cfg, 'OPZIONE0_PAGE_NAME', 'DBFlotte1000.html')} "
             f"(possono servire alcuni minuti)…")
    data, _ = export_user.build_data(lambda m: progress("  " + str(m).strip()), mode="relative", xp=xp)
    progress(f"  [ 98%] Scrittura dei dati nel foglio nascosto «{SHEET}» di {xp.name}…")
    try:
        head = dict(embed(xp, data, progress))
    except ExcelBusy as exc:
        progress(f"  ⚠️ {exc}")
        return None
    progress(f"  [100%] ({time.time() - t0:.0f} s) La pagina {getattr(cfg, 'OPZIONE0_PAGE_NAME', 'DBFlotte1000.html')} "
             f"mostrerà questi dati quando il file Excel sarà nella sua cartella.")
    return head


def main() -> int:
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except Exception:
            pass
    logging.basicConfig(level=logging.WARNING, format="%(levelname)s %(name)s: %(message)s")
    xp = Path(sys.argv[1]) if len(sys.argv) > 1 else None
    try:
        return 0 if update(print, xp) else 1
    except Exception as exc:
        log.exception(exc)
        print(f"\n  ✖ Dati della pagina web non scritti: {exc}")
        return 1


if __name__ == "__main__":
    sys.exit(main())
