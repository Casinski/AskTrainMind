"""
memory_page.py
--------------
MemoryDBFlotte1000.html: che cosa contiene la memoria «FOGLIO CONFIG
CODICE-REV FRS PER CONFIGURAZIONE» (db_config/config_db.json) e quali PDF
devono trovarsi nella cartella DOC_FLOTTE.

Per ogni DOC ID e configurazione: tipo, Codice, Rev, descrizione e percorso
atteso DOC_FLOTTE/<configurazione>/CONFIG/<tipo>/<Codice>.<ext>, con lo stato
al momento della creazione (presente nella cartella sincronizzata DOC_FLOTTE,
solo nella cartella docs/ del programma = da caricare, mancante). Il pulsante
«Verifica la cartella» della pagina ricontrolla i file in qualsiasi momento,
dopo aver caricato i PDF (sceglie la cartella DB_ETR1000 sincronizzata).

Si crea con la memoria (voci 0C, STEP 5 della voce 0) e con la voce 0W,
in dist/<AAAA-MM-GG>/ accanto a DBFlotte1000.html e in db_config/.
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


def _rows(table: dict) -> list[dict]:
    docroot = str(getattr(cfg, "USER_DOCS_FOLDER", "DOC_FLOTTE"))
    synced = Path(cfg.ONEDRIVE_DOCS_ROOT)
    local = Path(config_db.__file__).with_name("docs")
    configs = table.get("configs") or []
    out = []
    for d in table.get("docs", []):
        for c in sorted(d.get("codes", {}), key=lambda x: configs.index(x) if x in configs else 999):
            v = d["codes"][c]
            code, ext, cat = v.get("code", ""), d.get("ext") or "pdf", d.get("category", "")
            variants = config_db.code_variants(code)
            folder = f"{c}/CONFIG/{config_db.folder_of(cat)}"
            names = sorted({f"{x}.{ext}".lower() for x in variants} | {f"{x}.pdf".lower() for x in variants})
            status, rel = "invalid", ""
            if variants:
                rel = f"{docroot}/{folder}/{variants[0]}.{ext}"
                p = config_db.find_file(c, cat, code, ext, roots=[synced])
                if p:
                    status, rel = "ok", f"{docroot}/{folder}/{p.name}"
                elif config_db.find_file(c, cat, code, ext, roots=[local]):
                    status = "local"
                else:
                    status = "missing"
            out.append({"doc": d["doc_id"], "cat": cat, "desc": d.get("description", ""), "cfg": c,
                        "code": code, "rev": v.get("rev", ""), "rel": rel, "dir": f"{docroot}/{folder}",
                        "names": names, "status": status})
    return out


_LABEL = {"ok": ("✔ presente", "ok"), "local": ("⬆ da caricare (solo nel PC del developer)", "up"),
          "missing": ("✖ mancante", "ko"), "invalid": ("– nessun file (Codice non valido)", "na")}


def build_html(table: dict) -> str:
    rows = _rows(table)
    e = lambda s: html.escape(str(s or ""))
    count = {k: sum(r["status"] == k for r in rows) for k in _LABEL}
    created = table.get("created", "")
    try:
        created = datetime.fromisoformat(created).strftime("%d/%m/%Y %H:%M")
    except ValueError:
        pass
    body = []
    for r in rows:
        lab, cls = _LABEL[r["status"]]
        link = f'<a href="{e(r["rel"])}" target="_blank" rel="noopener">{e(r["rel"])}</a>' if r["rel"] else ""
        body.append(f'<tr data-s="{cls}" data-dir="{e(r["dir"])}" data-names="{e(json.dumps(r["names"]))}">'
                    f'<td><b>{e(r["doc"])}</b></td><td>{e(r["cat"])}</td><td>{e(r["cfg"])}</td>'
                    f'<td>{e(r["code"]).replace(chr(10), "<br>")}</td><td>{e(r["rev"])}</td><td class="d">{e(r["desc"])}</td>'
                    f'<td class="p">{link}</td><td class="st {cls}">{lab}</td></tr>')
    configs = ", ".join(e(c) for c in table.get("configs", []))
    docroot = e(getattr(cfg, "USER_DOCS_FOLDER", "DOC_FLOTTE"))
    return f"""<!doctype html>
<html lang="it"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>Memoria CONFIG — DB Flotte ETR1000</title>
<style>
body{{font:14px/1.45 "Segoe UI",Arial,sans-serif;margin:0;color:#1d2330;background:#f4f6fa}}
header{{background:linear-gradient(90deg,#1d2330,#2b3446);color:#fff;padding:14px 20px}}
header h1{{font-size:18px;margin:0 0 4px}} header small{{color:#cfd6e4}}
main{{padding:14px 20px}}
.cards{{display:flex;flex-wrap:wrap;gap:10px;margin-bottom:12px}}
.card{{background:#fff;border-radius:10px;padding:10px 14px;box-shadow:0 1px 4px rgba(0,0,0,.08);cursor:pointer;border:2px solid transparent}}
.card.on{{border-color:#c8102e}} .card b{{font-size:20px;display:block}}
.bar{{display:flex;flex-wrap:wrap;gap:10px;align-items:center;margin-bottom:10px}}
input[type=search]{{padding:7px 10px;border:1px solid #c9d0dc;border-radius:8px;min-width:300px}}
button{{padding:7px 12px;border-radius:8px;border:1px solid #c9d0dc;background:#fff;cursor:pointer}}
button.p{{background:#c8102e;color:#fff;border-color:#c8102e}}
table{{border-collapse:collapse;width:100%;background:#fff;box-shadow:0 1px 4px rgba(0,0,0,.08)}}
th,td{{padding:6px 8px;border-bottom:1px solid #e6e9f0;text-align:left;vertical-align:top}}
th{{background:#eef1f6;position:sticky;top:0}}
td.d{{color:#555;max-width:260px}} td.p{{font-family:Consolas,monospace;font-size:12px;word-break:break-all}}
.st{{white-space:nowrap;font-weight:600}} .ok{{color:#1a7f37}} .up{{color:#b35900}} .ko{{color:#c8102e}} .na{{color:#888}}
.note{{background:#fff3cd;border-left:4px solid #e8a317;padding:8px 12px;border-radius:6px;margin:8px 0}}
#vmsg{{margin-left:6px;color:#555}}
</style></head><body>
<header><h1>🧾 {e(table.get("title", cfg.CONFIG_DB_TITLE))}</h1>
<small>Memoria creata il <b>{e(created)}</b> dal file Excel <b>{e(table.get("excel", ""))}</b> · {len(table.get("docs", []))} DOC ID · configurazioni: {configs}</small></header>
<main>
<div class="note">Ogni riga è un documento della memoria del foglio CONFIG (Codice e Rev per configurazione) con il percorso in cui
la pagina <b>DBFlotte1000.html</b> cerca il PDF: <b>{docroot}/&lt;configurazione&gt;/CONFIG/&lt;tipo&gt;/&lt;Codice&gt;.pdf</b>, nella cartella
sincronizzata che contiene questa pagina. Lo stato è quello del momento della creazione: dopo aver caricato i PDF premi
<b>🔍 Verifica la cartella</b> e scegli la cartella che contiene {docroot}.</div>
<div class="cards" id="cards">
<div class="card on" data-f=""><b>{len(rows)}</b>documenti × configurazione</div>
<div class="card" data-f="ok"><b class="ok">{count["ok"]}</b>presenti in {docroot}</div>
<div class="card" data-f="up"><b class="up">{count["local"]}</b>da caricare</div>
<div class="card" data-f="ko"><b class="ko">{count["missing"]}</b>mancanti</div>
<div class="card" data-f="na"><b class="na">{count["invalid"]}</b>senza file</div>
</div>
<div class="bar"><input type="search" id="q" placeholder="Cerca DOC ID, configurazione, codice, descrizione…">
<button class="p" id="verify">🔍 Verifica la cartella</button><span id="vmsg"></span>
<input type="file" id="dirIn" webkitdirectory directory multiple hidden></div>
<table><thead><tr><th>DOC ID</th><th>Tipo</th><th>Configurazione</th><th>Codice</th><th>Rev</th><th>Descrizione</th><th>Percorso del PDF</th><th>Stato</th></tr></thead>
<tbody id="tb">
{chr(10).join(body)}
</tbody></table>
</main>
<script>
(function(){{
const rows=[...document.querySelectorAll("#tb tr")], q=document.getElementById("q");
let f="";
const apply=()=>{{const t=q.value.toLowerCase().trim();for(const r of rows)r.hidden=(f&&r.dataset.s!==f)||(t&&!r.textContent.toLowerCase().includes(t));}};
q.oninput=apply;
document.getElementById("cards").onclick=e=>{{const c=e.target.closest(".card");if(!c)return;f=c.dataset.f;document.querySelectorAll(".card").forEach(x=>x.classList.toggle("on",x===c));apply();}};
const L={{ok:["✔ presente","ok"],ko:["✖ mancante","ko"]}};
const msg=document.getElementById("vmsg"), docroot={json.dumps(str(getattr(cfg, "USER_DOCS_FOLDER", "DOC_FLOTTE")))}.toLowerCase();
function check(has){{
  const n={{ok:0,ko:0}};
  for(const r of rows){{if(r.dataset.s==="na")continue;const names=JSON.parse(r.dataset.names),dir=r.dataset.dir.toLowerCase();
    const hit=names.find(x=>has(dir+"/"+x));const s=hit?"ok":"ko";n[s]++;r.dataset.s=s;const c=r.querySelector(".st");c.className="st "+L[s][1];c.textContent=L[s][0]+" (verificato)";}}
  const cards=document.querySelectorAll(".card b");cards[1].textContent=n.ok;cards[2].textContent=0;cards[3].textContent=n.ko;
  msg.textContent="Verificato il "+new Date().toLocaleString("it-IT")+": "+n.ok+" presenti, "+n.ko+" mancanti.";apply();
}}
async function viaHandle(){{
  const root=await window.showDirectoryPicker({{id:"atm-db",mode:"read"}});const set=new Set();
  let base=root;if(root.name.toLowerCase()!==docroot){{try{{base=await root.getDirectoryHandle({json.dumps(str(getattr(cfg, "USER_DOCS_FOLDER", "DOC_FLOTTE")))});}}catch(e){{base=null;for await(const [n,h] of root.entries())if(h.kind==="directory"&&n.toLowerCase()===docroot)base=h;}}}}
  if(!base){{msg.textContent="⚠️ La cartella scelta non contiene "+docroot.toUpperCase()+".";return;}}
  msg.textContent="Lettura della cartella…";
  async function walk(h,p,depth){{for await(const [n,e] of h.entries()){{const k=p+"/"+n.toLowerCase();if(e.kind==="file")set.add(k);else if(depth<4)await walk(e,k,depth+1);}}}}
  await walk(base,docroot,0);check(k=>set.has(k));
}}
const dirIn=document.getElementById("dirIn");
dirIn.onchange=()=>{{const set=new Set();for(const f of dirIn.files){{const p=f.webkitRelativePath.toLowerCase().split("/");const i=p.indexOf(docroot);if(i>=0)set.add(p.slice(i).join("/"));}}
  if(!set.size){{msg.textContent="⚠️ La cartella scelta non contiene "+docroot.toUpperCase()+".";return;}}check(k=>set.has(k));}};
document.getElementById("verify").onclick=async()=>{{
  if(window.showDirectoryPicker){{try{{return await viaHandle();}}catch(e){{if(e&&e.name==="AbortError")return;}}}}
  dirIn.click();
}};
}})();
</script>
</body></html>
"""


def write(table: dict | None = None, out_dirs: list[Path] | None = None, progress=print) -> list[Path]:
    """Scrive MemoryDBFlotte1000.html (default: dist/<oggi>/ e db_config/). Ritorna i file scritti."""
    table = table or config_db.load()
    if not table:
        progress(f"  ⚠️ {PAGE_NAME} non creata: nessuna memoria del foglio CONFIG (usa la voce 0C).")
        return []
    if out_dirs is None:
        out_dirs = [Path(cfg.DIST_DIR) / datetime.now().strftime("%Y-%m-%d"), Path(cfg.CONFIG_DB_FILE).parent]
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
        progress(f"  🧾 {PAGE_NAME}: {done[0]} (copiala nella cartella sincronizzata accanto a "
                 f"{getattr(cfg, 'OPZIONE0_PAGE_NAME', 'DBFlotte1000.html')})")
    return done


if __name__ == "__main__":
    import sys
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8")
        except Exception:
            pass
    sys.exit(0 if write() else 1)
