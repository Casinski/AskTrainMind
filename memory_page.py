"""
memory_page.py
--------------
MemoryDBFlotte1000.html: memoria del foglio CONFIG («FOGLIO CONFIG
CODICE-REV FRS PER CONFIGURAZIONE»), SOLO TESTO.

Riporta il foglio CONFIG com'era all'ultimo aggiornamento completato
(DOC ID, tipo, descrizione e, per ogni configurazione, Codice e Rev) e lo
contiene anche in formato leggibile dal programma (JSON nel blocco
<script id="atm-config-memory">). Non contiene riferimenti ai PDF.

OPZIONE 0 TOTAL confronta il foglio CONFIG aggiornato con questa memoria
(config_db.reference()): solo i documenti con Codice/Rev cambiati vengono
rielaborati in Funzioni e Requisiti. Al termine la memoria viene riscritta.

Si crea con le voci A e P (e con le voci avanzate 0C e 0M), alla fine di ogni
aggiornamento riuscito: in dist/<AAAA-MM-GG>/ e in
db_config/ (va copiata nella cartella sincronizzata accanto al file Excel).
"""
from __future__ import annotations

import html
import json
import os
from datetime import datetime
from pathlib import Path

import config as cfg
import config_db

PAGE_NAME = getattr(cfg, "MEMORY_PAGE_NAME", "MemoryDBFlotte1000.html")
JSON_ID = config_db.MEMORY_JSON_ID


def build_html(table: dict) -> str:
    e = lambda s: html.escape(str(s or ""))
    configs = list(table.get("configs") or [])
    created = table.get("created", "")
    try:
        created = datetime.fromisoformat(created).strftime("%d/%m/%Y %H:%M")
    except ValueError:
        pass
    head = "".join(f'<th colspan="2">{e(c)}</th>' for c in configs)
    sub = "".join("<th>Codice</th><th>Rev</th>" for _ in configs)
    body, section = [], None
    for d in table.get("docs", []):
        if d.get("section", "") != section:
            section = d.get("section", "")
            if section:
                body.append(f'<tr class="sec"><td colspan="{3 + 2 * len(configs)}">{e(section)}</td></tr>')
        cells = []
        for c in configs:
            v = (d.get("codes") or {}).get(c) or {}
            cells.append(f'<td class="c">{e(v.get("code", "")).replace(chr(10), "<br>")}</td>'
                         f'<td class="r">{e(v.get("rev", ""))}</td>')
        body.append(f'<tr><td><b>{e(d.get("doc_id"))}</b></td><td>{e(d.get("category"))}</td>'
                    f'<td class="d">{e(d.get("description"))}</td>{"".join(cells)}</tr>')
    n = sum(len(d.get("codes") or {}) for d in table.get("docs", []))
    data = json.dumps(table, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
    return f"""<!doctype html>
<html lang="it"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>Memoria CONFIG — DB Flotte ETR1000</title>
<style>
body{{font:13px/1.4 "Segoe UI",Arial,sans-serif;margin:0;color:#1d2330;background:#f4f6fa}}
header{{background:linear-gradient(90deg,#1d2330,#2b3446);color:#fff;padding:14px 20px}}
header h1{{font-size:18px;margin:0 0 4px}} header small{{color:#cfd6e4}}
main{{padding:14px 20px}}
.note{{background:#fff3cd;border-left:4px solid #e8a317;padding:8px 12px;border-radius:6px;margin:0 0 10px}}
input[type=search]{{padding:7px 10px;border:1px solid #c9d0dc;border-radius:8px;min-width:320px;margin-bottom:10px}}
.wrap{{overflow:auto;max-height:calc(100vh - 210px);box-shadow:0 1px 4px rgba(0,0,0,.08)}}
table{{border-collapse:collapse;background:#fff;min-width:100%}}
th,td{{padding:5px 7px;border:1px solid #e6e9f0;text-align:left;vertical-align:top}}
thead th{{background:#eef1f6;position:sticky;top:0}} thead tr+tr th{{top:28px}}
td.d{{color:#555;min-width:220px;max-width:320px}} td.c{{font-family:Consolas,monospace;font-size:12px;white-space:nowrap}}
td.r{{text-align:center}} tr.sec td{{background:#1d2330;color:#fff;font-weight:600}}
</style></head><body>
<header><h1>🧾 {e(table.get("title", cfg.CONFIG_DB_TITLE))}</h1>
<small>Memoria del foglio CONFIG al <b>{e(created)}</b> · file Excel <b>{e(table.get("excel", ""))}</b> ·
{len(table.get("docs", []))} DOC ID · {n} coppie Codice/Rev · {len(configs)} configurazioni</small></header>
<main>
<div class="note">Copia di sola lettura del foglio <b>CONFIG</b> all'ultimo aggiornamento completato di Funzioni e Requisiti.
<b>OPZIONE 0 TOTAL</b> confronta il foglio CONFIG aggiornato con questa memoria ed elabora solo i documenti con Codice o Rev
cambiati; al termine la memoria viene aggiornata. Non modificare questo file.</div>
<input type="search" id="q" placeholder="Cerca DOC ID, tipo, descrizione, codice…">
<div class="wrap"><table><thead><tr><th rowspan="2">DOC ID</th><th rowspan="2">Tipo</th><th rowspan="2">Descrizione</th>{head}</tr>
<tr>{sub}</tr></thead>
<tbody id="tb">
{chr(10).join(body)}
</tbody></table></div>
</main>
<script type="application/json" id="{JSON_ID}">{data}</script>
<script>
(function(){{
const rows=[...document.querySelectorAll("#tb tr:not(.sec)")],q=document.getElementById("q");
q.oninput=()=>{{const t=q.value.toLowerCase().trim();for(const r of rows)r.hidden=!!t&&!r.textContent.toLowerCase().includes(t);}};
}})();
</script>
</body></html>
"""


def write(table: dict | None = None, out_dirs: list[Path] | None = None, progress=print) -> list[Path]:
    """
    Scrive MemoryDBFlotte1000.html. Default: cartella sincronizzata DB_ETR1000
    (accanto al file Excel) e db_config/; se DB_ETR1000 non esiste su questo
    computer, dist/<oggi>/ al suo posto. Ritorna i file scritti (il primo è
    quello da tenere accanto al file Excel).
    """
    table = table or config_db.reference()[0]
    if not table:
        progress(f"  ⚠️ {PAGE_NAME} non creata: nessuna memoria del foglio CONFIG (usa la voce A o P).")
        return []
    if out_dirs is None:
        sync = config_db.db_dir()
        first = sync if sync.is_dir() else Path(cfg.DIST_DIR) / datetime.now().strftime("%Y-%m-%d")
        out_dirs = [first, Path(cfg.CONFIG_DB_FILE).parent]
    text = build_html(table)
    done = []
    for d in out_dirs:
        try:
            d.mkdir(parents=True, exist_ok=True)
            p = d / PAGE_NAME
            tmp = p.with_suffix(".tmp")
            tmp.write_text(text, encoding="utf-8")
            os.replace(tmp, p)
            done.append(p)
        except OSError as exc:
            progress(f"  ⚠️ {PAGE_NAME} non scritta in {d}: {exc}")
    if done:
        progress(f"  🧾 {PAGE_NAME} (memoria del foglio CONFIG al {table.get('created', '')}): {done[0]}")
        if not config_db.db_dir().is_dir():
            progress(f"     Copiala nella cartella sincronizzata DB_ETR1000 accanto al file Excel e a "
                     f"{getattr(cfg, 'OPZIONE0_PAGE_NAME', 'DBFlotte1000.html')}.")
    return done


if __name__ == "__main__":
    import sys
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except Exception:
            pass
    sys.exit(0 if write() else 1)
