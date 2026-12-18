/* AskTrainMind — avvio della pagina DBFlotte1000.html (creata UNA volta con la voce P o W).
   La pagina non contiene i dati: all'apertura legge il file Excel del DB Flotte che sta nella
   sua stessa cartella (DB_ETR1000) e i PDF della cartella DOC_FLOTTE accanto.
   I dati sono nel foglio nascosto «_ATM_WEB» del file Excel (scritto dal programma con le
   voci A / P / D, vedi web_data.py e USER.md); la pagina:
     • ottiene il file Excel: cartella scelta dall'utente (ricordata per le aperture successive),
       file Excel scelto o trascinato, oppure SharePoint (pagina aperta dal sito, stessa origine);
     • se nella cartella ci sono più file Excel chiede quale usare;
     • ricalcola l'impronta dei fogli CONFIG, Funzioni e Requisiti (stesse regole di web_data.py)
       e avvisa se il file è stato modificato dopo l'ultimo aggiornamento dei dati;
     • collega i PDF di DOC_FLOTTE (file della cartella scelta, percorsi relativi o SharePoint)
       e li mostra con il visualizzatore del browser oppure, nelle anteprime web
       (SharePoint/OneDrive/Teams, dove il browser blocca i PDF nei riquadri), con il
       visualizzatore integrato (pdf.js);
     • avvia l'interfaccia (app.js, explore.js, offline.js incorporati come testo).
   Pagina AUTONOMA (voce W1, web_embedded.py): file Excel e PDF sono incorporati nella pagina
   (blocchi <script type="application/x-atm-…"> in base64, indice in ATM_SHELL.embedded): non
   serve scegliere nessuna cartella e ogni PDF viene decodificato solo quando si apre. */
(function () {
"use strict";
const SH = window.ATM_SHELL || {};
const DOCROOT = SH.docroot || "DOC_FLOTTE";
const SHEET = SH.sheet || "_ATM_WEB";
const NEED = SH.sheets || ["CONFIG", "Funzioni", "Requisiti"];
const PAGE = SH.page || "DBFlotte1000.html";
const MEMPAGE = SH.memory || "MemoryDBFlotte1000.html";
const $ = (s, el) => (el || document).querySelector(s);
const esc = s => String(s == null ? "" : s).replace(/[&<>"']/g, c => ({"&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;"}[c]));
const lc = s => String(s || "").toLowerCase();
const store = {
  get(k) { try { return localStorage.getItem("atm-" + k); } catch (e) { return null; } },
  set(k, v) { try { localStorage.setItem("atm-" + k, v); } catch (e) { /* anteprime senza localStorage */ } },
};
const fmtDate = d => { const p = n => String(n).padStart(2, "0"); return `${p(d.getDate())}/${p(d.getMonth() + 1)}/${d.getFullYear()} ${p(d.getHours())}:${p(d.getMinutes())}`; };

/* ── Ambiente ─────────────────────────────────────────────────────── */
const PROTO = location.protocol;
let EMBEDDED = false;
try { EMBEDDED = window.top !== window.self; } catch (e) { EMBEDDED = true; }
const ORIGIN = String(self.origin || location.origin || "null");
/* anteprima web (SharePoint/OneDrive/Teams/Outlook): iframe «about:srcdoc», blob:, origine opaca */
const PREVIEW = PROTO === "blob:" || PROTO === "about:" || PROTO === "data:" || (ORIGIN === "null" && PROTO !== "file:") || (EMBEDDED && PROTO !== "file:");
const HAS_PICKER = typeof window.showDirectoryPicker === "function";
const EMB = SH.embedded || null;

/* ════════════════════════════════════════════════════════════════════
   Lettura del file .xlsx (zip + XML)
   ════════════════════════════════════════════════════════════════════ */
/* inflate (deflate «raw») in JavaScript: usato se il browser non ha DecompressionStream */
const LB = [3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 15, 17, 19, 23, 27, 31, 35, 43, 51, 59, 67, 83, 99, 115, 131, 163, 195, 227, 258];
const LE = [0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2, 3, 3, 3, 3, 4, 4, 4, 4, 5, 5, 5, 5, 0];
const DB = [1, 2, 3, 4, 5, 7, 9, 13, 17, 25, 33, 49, 65, 97, 129, 193, 257, 385, 513, 769, 1025, 1537, 2049, 3073, 4097, 6145, 8193, 12289, 16385, 24577];
const DE = [0, 0, 0, 0, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 6, 7, 7, 8, 8, 9, 9, 10, 10, 11, 11, 12, 12, 13, 13];
const CLO = [16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15];
function inflateJS(src) {
  let pos = 0, bb = 0, bc = 0, op = 0, out = new Uint8Array(Math.max(1024, src.length * 4));
  const room = n => { if (op + n > out.length) { const m = new Uint8Array(Math.max(out.length * 2, op + n)); m.set(out.subarray(0, op)); out = m; } };
  const bits = n => {
    while (bc < n) { if (pos >= src.length) throw new Error("dati compressi incompleti"); bb |= src[pos++] << bc; bc += 8; }
    const v = bb & ((1 << n) - 1); bb >>>= n; bc -= n; return v;
  };
  const build = lens => {
    const count = new Uint16Array(16), offs = new Uint16Array(16), sym = new Uint16Array(lens.length);
    for (const l of lens) count[l]++;
    count[0] = 0;
    for (let i = 1; i < 16; i++) offs[i] = offs[i - 1] + count[i - 1];
    for (let i = 0; i < lens.length; i++) if (lens[i]) sym[offs[lens[i]]++] = i;
    return {count, sym};
  };
  const decode = h => {
    let code = 0, first = 0, index = 0;
    for (let len = 1; len < 16; len++) {
      code |= bits(1);
      const c = h.count[len];
      if (code - c < first) return h.sym[index + (code - first)];
      index += c; first = (first + c) << 1; code <<= 1;
    }
    throw new Error("dati compressi non validi");
  };
  let fixL = null, fixD = null, final = 0;
  while (!final) {
    final = bits(1);
    const type = bits(2);
    if (type === 0) {
      bb = 0; bc = 0;
      const len = src[pos] | (src[pos + 1] << 8); pos += 4;
      room(len); out.set(src.subarray(pos, pos + len), op); op += len; pos += len;
      continue;
    }
    let L, D;
    if (type === 1) {
      if (!fixL) {
        const l = new Uint8Array(288); l.fill(8, 0, 144); l.fill(9, 144, 256); l.fill(7, 256, 280); l.fill(8, 280, 288);
        fixL = build(l); fixD = build(new Uint8Array(30).fill(5));
      }
      L = fixL; D = fixD;
    } else if (type === 2) {
      const hl = bits(5) + 257, hd = bits(5) + 1, hc = bits(4) + 4, cl = new Uint8Array(19);
      for (let i = 0; i < hc; i++) cl[CLO[i]] = bits(3);
      const ch = build(cl), lens = new Uint8Array(hl + hd);
      for (let i = 0; i < hl + hd;) {
        const s = decode(ch);
        if (s < 16) lens[i++] = s;
        else {
          let rep, v = 0;
          if (s === 16) { v = lens[i - 1]; rep = 3 + bits(2); } else if (s === 17) rep = 3 + bits(3); else rep = 11 + bits(7);
          while (rep--) lens[i++] = v;
        }
      }
      L = build(lens.subarray(0, hl)); D = build(lens.subarray(hl));
    } else throw new Error("dati compressi non validi");
    for (;;) {
      let s = decode(L);
      if (s < 256) { room(1); out[op++] = s; continue; }
      if (s === 256) break;
      s -= 257;
      const len = LB[s] + bits(LE[s]), ds = decode(D), dist = DB[ds] + bits(DE[ds]);
      room(len);
      for (let k = 0; k < len; k++, op++) out[op] = out[op - dist];
    }
  }
  return out.subarray(0, op);
}
async function inflateRaw(u8) {
  if (typeof DecompressionStream === "function") {
    try {
      const s = new Blob([u8]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
      return new Uint8Array(await new Response(s).arrayBuffer());
    } catch (e) { /* formato non supportato: inflate in JavaScript */ }
  }
  return inflateJS(u8);
}

function openZip(buf) {
  const u8 = new Uint8Array(buf), dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
  let e = -1;
  for (let i = u8.length - 22; i >= Math.max(0, u8.length - 65557); i--) if (dv.getUint32(i, true) === 0x06054b50) { e = i; break; }
  if (e < 0) throw new Error("non è un file Excel .xlsx valido");
  const n = dv.getUint16(e + 10, true), td = new TextDecoder();
  let p = dv.getUint32(e + 16, true);
  const ents = new Map();
  for (let k = 0; k < n; k++) {
    if (dv.getUint32(p, true) !== 0x02014b50) throw new Error("file Excel danneggiato");
    const method = dv.getUint16(p + 10, true), csize = dv.getUint32(p + 20, true);
    const nl = dv.getUint16(p + 28, true), xl = dv.getUint16(p + 30, true), cl = dv.getUint16(p + 32, true);
    const off = dv.getUint32(p + 42, true), name = td.decode(u8.subarray(p + 46, p + 46 + nl)).replace(/\\/g, "/");
    ents.set(lc(name), {method, csize, off});
    p += 46 + nl + xl + cl;
  }
  return {
    has: name => ents.has(lc(name)),
    async bytes(name) {
      const en = ents.get(lc(name));
      if (!en) return null;
      const s = en.off + 30 + dv.getUint16(en.off + 26, true) + dv.getUint16(en.off + 28, true);
      const data = u8.subarray(s, s + en.csize);
      if (en.method === 0) return data;
      if (en.method === 8) return inflateRaw(data);
      throw new Error("compressione non supportata nel file Excel");
    },
    async text(name) { const b = await this.bytes(name); return b ? new TextDecoder().decode(b) : null; },
  };
}

const ENT = {amp: "&", lt: "<", gt: ">", quot: '"', apos: "'"};
const unxml = s => s.replace(/&(#x[0-9a-fA-F]+|#[0-9]+|[a-zA-Z]+);/g, (m, e) => {
  if (e[0] === "#") { const n = e[1] === "x" || e[1] === "X" ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10); return isFinite(n) ? String.fromCodePoint(n) : m; }
  return e in ENT ? ENT[e] : m;
});
const attrs = tag => { const o = {}; tag.replace(/([\w:]+)="([^"]*)"/g, (m, k, v) => { o[k === "r:id" ? "r:id" : k.split(":").pop()] = unxml(v); return m; }); return o; };
const richText = xml => {
  xml = xml.replace(/<rPh\b[\s\S]*?<\/rPh>/g, "");
  let s = "";
  xml.replace(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g, (m, t) => { s += unxml(t); return m; });
  return s;
};
function target(base, t) {
  if (t.startsWith("/")) return t.slice(1);
  const parts = base.split("/").slice(0, -1);
  for (const seg of t.split("/")) { if (seg === "..") parts.pop(); else if (seg && seg !== ".") parts.push(seg); }
  return parts.join("/");
}
async function readWorkbook(buf) {
  const z = openZip(buf);
  const wb = await z.text("xl/workbook.xml"), rels = await z.text("xl/_rels/workbook.xml.rels");
  if (!wb || !rels) throw new Error("non è un file Excel .xlsx valido");
  const tg = {};
  let ssPart = "xl/sharedStrings.xml";
  for (const t of rels.match(/<Relationship\b[^>]*>/g) || []) {
    const a = attrs(t);
    tg[a.Id] = a.Target || "";
    if (/\/sharedStrings$/.test(a.Type || "")) ssPart = target("xl/workbook.xml", a.Target || "");
  }
  const sheets = (wb.match(/<(?:\w+:)?sheet\b[^>]*>/g) || []).map(t => {
    const a = attrs(t), rid = a["r:id"] || a.id || "";
    return {name: a.name || "", state: a.state || "visible", part: tg[rid] ? target("xl/workbook.xml", tg[rid]) : ""};
  });
  let shared = null;
  return {
    sheets,
    async shared() {
      if (shared) return shared;
      const x = await z.text(ssPart);
      shared = [];
      if (x) x.replace(/<si\b[^>]*>([\s\S]*?)<\/si>|<si\s*\/>/g, (m, si) => { shared.push(richText(si || "")); return m; });
      return shared;
    },
    async sheetXml(name) { const s = sheets.find(x => x.name === name); return s && s.part ? z.text(s.part) : null; },
  };
}

/* ── Impronta dei fogli (identica a web_data.sheet_fingerprint) ── */
const WS = /[ \t\r\n\f\v\u00a0]+/g, XESC = /_x([0-9A-Fa-f]{4})_/g;
const colNum = l => { let n = 0; for (const ch of l) n = n * 26 + ch.charCodeAt(0) - 64; return n; };
function numTxt(v) {
  if (v.trim() === "") return v;
  const n = Number(v);
  if (!isFinite(n)) return v;
  const r = Math.round(n);
  if (Math.abs(n - r) < 1e-9) return String(r);
  const s = n.toFixed(6).replace(/0+$/, "").replace(/\.$/, "");
  return s === "-0" || s === "" ? "0" : s;
}
function* cells(xml, shared) {
  const re = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
  let m, row = 0, col = 0;
  while ((m = re.exec(xml))) {
    const a = m[1], inner = m[2] || "";
    const r = /\br="([A-Z]+)(\d+)"/.exec(a);
    if (r) { col = colNum(r[1]); row = +r[2]; } else col++;
    if (inner.includes("<f") && /<f[\s>\/]/.test(inner)) continue;
    const tm = /\bt="(\w+)"/.exec(a), t = tm ? tm[1] : "n";
    const vm = /<v(?:\s[^>]*)?>([\s\S]*?)<\/v>/.exec(inner), v = vm ? unxml(vm[1]) : null;
    let val;
    if (t === "s") val = v !== null && /^\s*\d+\s*$/.test(v) ? (shared[+v] || "") : "";
    else if (t === "inlineStr") val = richText(inner);
    else if (t === "n") val = v !== null ? numTxt(v) : "";
    else if (t === "e") continue;
    else val = v || "";
    yield {row, col, t, val};
  }
}
function fnv(h, bytes) { for (let i = 0; i < bytes.length; i++) h = Math.imul(h ^ bytes[i], 0x01000193) >>> 0; return h; }
function sheetFingerprint(xml, shared) {
  const enc = new TextEncoder();
  let h = 0x811c9dc5, n = 0, parts = [], size = 0;
  const flush = () => { if (parts.length) { h = fnv(h, enc.encode(parts.join(""))); parts = []; size = 0; } };
  for (const c of cells(xml, shared)) {
    let v = c.val;
    if (c.t === "s" || c.t === "inlineStr" || c.t === "str") v = v.replace(XESC, (m, x) => String.fromCharCode(parseInt(x, 16))).replace(WS, "");
    if (!v) continue;
    const s = `R${c.row}C${c.col}=${v}\u0001`;
    parts.push(s); size += s.length; n++;
    if (size > 1 << 20) flush();
  }
  flush();
  return h.toString(16).padStart(8, "0") + ":" + n;
}

/* ── Dati della pagina dal foglio _ATM_WEB ── */
async function loadExcel(buf, name, mtime, progress) {
  progress(`Lettura di «${name}»…`);
  const wb = await readWorkbook(buf);
  const names = wb.sheets.map(s => s.name);
  const lack = NEED.filter(s => !names.includes(s));
  if (lack.length) throw new UserError(`Il file «${name}» non contiene i fogli ${lack.map(s => "«" + s + "»").join(", ")}: non è un file DB Flotte.`, "nodata");
  const xml = await wb.sheetXml(SHEET);
  if (!xml) throw new UserError(`Il file «${name}» non contiene ancora i dati della pagina web (foglio nascosto «${SHEET}»).`, "nodata");
  const shared = await wb.shared();
  const col = [];
  for (const c of cells(xml, shared)) if (c.col === 1) col[c.row] = c.val;
  let head;
  try { head = JSON.parse(col[1] || ""); } catch (e) { throw new UserError(`Il foglio «${SHEET}» del file «${name}» è danneggiato.`, "nodata"); }
  const b64 = col.slice(2, 2 + head.chunks).join("");
  if (col.slice(2, 2 + head.chunks).length !== head.chunks || col.slice(2, 2 + head.chunks).some(x => !x))
    throw new UserError(`Il foglio «${SHEET}» del file «${name}» è incompleto.`, "nodata");
  progress("Decompressione dei dati…");
  const bin = atob(b64), z = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) z[i] = bin.charCodeAt(i);
  const data = JSON.parse(new TextDecoder().decode(await inflateRaw(z)));
  progress("Controllo dei fogli CONFIG, Funzioni e Requisiti…");
  const changed = [];
  for (const s of NEED) {
    const x = await wb.sheetXml(s);
    if ((head.fp || {})[s] && x && sheetFingerprint(x, shared) !== head.fp[s]) changed.push(s);
  }
  return {data, head, changed, name, mtime};
}

class UserError extends Error { constructor(msg, kind) { super(msg); this.kind = kind || ""; } }

/* ════════════════════════════════════════════════════════════════════
   Sorgenti: cartella (File System Access), cartella da <input>, file Excel, SharePoint
   ════════════════════════════════════════════════════════════════════ */
const IDB = {
  db() {
    return new Promise((ok, ko) => {
      const r = indexedDB.open("asktrainmind", 1);
      r.onupgradeneeded = () => r.result.createObjectStore("kv");
      r.onsuccess = () => ok(r.result); r.onerror = () => ko(r.error);
    });
  },
  async get(k) { try { const db = await this.db(); return await new Promise(ok => { const q = db.transaction("kv").objectStore("kv").get(k); q.onsuccess = () => ok(q.result); q.onerror = () => ok(null); }); } catch (e) { return null; } },
  async set(k, v) { try { const db = await this.db(); await new Promise(ok => { const t = db.transaction("kv", "readwrite"); t.objectStore("kv").put(v, k); t.oncomplete = ok; t.onerror = ok; }); } catch (e) { /* non memorizzata */ } },
};

/* cartella scelta con showDirectoryPicker: ricerca dei file senza distinzione maiuscole/minuscole */
function dirSource(root) {
  const cache = new Map();
  const list = async h => {
    if (!cache.has(h)) cache.set(h, (async () => { const m = new Map(); for await (const [n, e] of h.entries()) m.set(lc(n), e); return m; })());
    return cache.get(h);
  };
  return {
    kind: "dir", name: root.name,
    async excels() {
      const out = [];
      for (const [n, e] of await list(root)) if (e.kind === "file" && /\.xls[xm]$/.test(n) && !n.startsWith("~$")) {
        const f = await e.getFile(); out.push({name: f.name, mtime: f.lastModified, size: f.size, file: f});
      }
      return out;
    },
    async read(x) { return x.file.arrayBuffer(); },
    async hasDocs() { return (await list(root)).has(lc(DOCROOT)); },
    async file(rel) {
      let h = root;
      const segs = rel.split("/").filter(Boolean);
      for (let i = 0; i < segs.length; i++) {
        const e = (await list(h)).get(lc(segs[i]));
        if (!e || (i < segs.length - 1 ? e.kind !== "directory" : e.kind !== "file")) return null;
        h = e;
      }
      return h.getFile();
    },
  };
}
/* cartella scelta con <input webkitdirectory> o trascinata */
function listSource(files) {
  const all = Array.from(files), rootName = ((all[0] && all[0].webkitRelativePath) || "").split("/")[0];
  const map = new Map();
  for (const f of all) map.set(lc((f.webkitRelativePath || f.name).split("/").slice(1).join("/")), f);
  return {
    kind: "list", name: rootName,
    async excels() { return all.filter(f => { const p = (f.webkitRelativePath || "").split("/"); return p.length === 2 && /\.xls[xm]$/i.test(f.name) && !f.name.startsWith("~$"); }).map(f => ({name: f.name, mtime: f.lastModified, size: f.size, file: f})); },
    async read(x) { return x.file.arrayBuffer(); },
    async hasDocs() { const p = lc(DOCROOT) + "/"; for (const k of map.keys()) if (k.startsWith(p)) return true; return false; },
    async file(rel) { return map.get(lc(rel)) || null; },
  };
}
/* SharePoint (pagina aperta dal sito o da un'anteprima con la stessa origine): API REST con le credenziali dell'utente */
function spSource(folderUrl) {
  const u = new URL(folderUrl);
  const m = /^(\/(?:sites|teams)\/[^/]+)/i.exec(u.pathname);
  const site = u.origin + (m ? m[1] : "");
  const path = decodeURIComponent(u.pathname).replace(/\/+$/, "");
  const q = s => encodeURIComponent(s.replace(/'/g, "''"));
  const get = (api, accept) => fetch(site + "/_api/web/" + api, {credentials: "include", headers: {Accept: accept || "application/json;odata=nometadata"}})
    .then(r => { if (!r.ok) throw new Error(`SharePoint ha risposto ${r.status}`); return r; });
  return {
    kind: "sp", name: path.split("/").pop(), folder: u.origin + path,
    async excels() {
      const r = await (await get(`GetFolderByServerRelativePath(decodedurl='${q(path)}')/Files?$select=Name,TimeLastModified,Length`)).json();
      return (r.value || []).filter(f => /\.xls[xm]$/i.test(f.Name) && !f.Name.startsWith("~$"))
        .map(f => ({name: f.Name, mtime: Date.parse(f.TimeLastModified) || 0, size: +f.Length || 0}));
    },
    async read(x) { return (await get(`GetFileByServerRelativePath(decodedurl='${q(path + "/" + x.name)}')/$value`, "*/*")).arrayBuffer(); },
    async hasDocs() { return true; },
    async bytes(rel) { return (await get(`GetFileByServerRelativePath(decodedurl='${q(path + "/" + rel)}')/$value`, "*/*")).arrayBuffer(); },
    url(rel) { return u.origin + encodeURI(path + "/" + rel); },
  };
}
function spCandidates() {
  const out = [];
  if (/^https:/.test(ORIGIN)) {
    if (/^https?:/.test(PROTO) && /\.html?$/i.test(location.pathname)) out.push(location.origin + location.pathname.replace(/\/[^/]*$/, ""));
    if (SH.spFolder) try { if (new URL(SH.spFolder).origin === ORIGIN) out.push(SH.spFolder); } catch (e) { /* indirizzo non valido */ }
  }
  return [...new Set(out)];
}

/* pagina AUTONOMA (voce W1): file Excel e PDF incorporati, in righe base64 allineate (una riga = 3 MiB) */
function embBlob(id, type) {
  const el = document.getElementById(id);
  if (!el) return null;
  const parts = [];
  for (const line of el.textContent.split("\n")) {
    const b = line.trim();
    if (!b) continue;
    let u;
    if (typeof Uint8Array.fromBase64 === "function") u = Uint8Array.fromBase64(b);
    else { const bin = atob(b); u = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i); }
    parts.push(u);
  }
  el.remove();                     // il testo base64 non serve più: memoria liberata
  return new Blob(parts, {type: type || "application/octet-stream"});
}
function embSource() {
  const x = EMB.excel || {};
  let xlsx = null;
  return {
    kind: "emb", name: SH.folder || "DB_ETR1000",
    async excels() { return [{name: x.name || "DB Flotte.xlsx", mtime: x.mtime || 0, size: x.size || 0}]; },
    async read() { xlsx = xlsx || embBlob("atmXlsx"); if (!xlsx) throw new Error("file Excel incorporato non trovato nella pagina"); return xlsx.arrayBuffer(); },
    async hasDocs() { return true; },
    async file() { return null; },
  };
}

/* ════════════════════════════════════════════════════════════════════
   PDF: indirizzi per il visualizzatore del browser e visualizzatore integrato (pdf.js)
   ════════════════════════════════════════════════════════════════════ */
const PDF = {
  viewer: "native",        // "native" (riquadro del browser) | "pdfjs" (visualizzatore integrato)
  src: null, files: {}, rel: {}, objs: {}, docs: new Map(),
  missing: {},
  emb: {}, blobs: {}, burls: {},     // pagina autonoma (W1): fid → blocco incorporato, Blob e indirizzi blob:
  embBlob(fid) {
    const id = this.emb[fid];
    if (id == null) return null;
    if (!this.blobs[id]) this.blobs[id] = embBlob("atmPdf" + id, "application/pdf");
    return this.blobs[id];
  },
  embUrl(fid) {
    const id = this.emb[fid];
    if (id == null) return "";
    if (!this.burls[id]) { const b = this.embBlob(fid); this.burls[id] = b ? URL.createObjectURL(b) : ""; }
    return this.burls[id];
  },
  url(fid) { return (window.ATM_STATIC.files || {})[fid] || ""; },
  async bytes(fid) {
    const rel = this.rel[fid];
    if (this.emb[fid] != null) { const b = this.embBlob(fid); if (b) return b.arrayBuffer(); throw new Error("PDF incorporato non trovato nella pagina"); }
    if (this.objs[fid]) return this.objs[fid].arrayBuffer();
    if (this.src && this.src.kind === "sp" && rel) return this.src.bytes(rel);
    const u = this.url(fid);
    if (!u) throw new Error("PDF non disponibile");
    if (/^blob:/.test(u) || /^https?:/.test(PROTO)) { const r = await fetch(u.split("#")[0]); if (!r.ok) throw new Error(`file non trovato (${r.status})`); return r.arrayBuffer(); }
    throw new UserError(`Il visualizzatore integrato non può leggere ${esc(rel || "il file")} senza la cartella: usa «📂 Cartella» in alto e scegli ${esc(SH.folder || "DB_ETR1000")}.`);
  },
  lib: null,
  async pdfjs() {
    if (this.lib) return this.lib;
    if (!window.pdfjsLib) {
      const t = document.getElementById("atmPdfjs");
      if (!t) throw new Error("visualizzatore PDF integrato non incluso nella pagina");
      addScript(t.textContent);
    }
    const lib = window.pdfjsLib, wt = document.getElementById("atmPdfjsWorker");
    if (!lib) throw new Error("visualizzatore PDF integrato non avviato");
    if (wt) {
      const src = URL.createObjectURL(new Blob([wt.textContent], {type: "text/javascript"}));
      // worker creato qui e passato a pdf.js (su file:// e nelle anteprime l'origine è «null»)
      try { lib.GlobalWorkerOptions.workerPort = new Worker(src); }
      catch (e) { if (!window.pdfjsWorker) addScript(wt.textContent); }   // senza worker: lavora nella pagina
      lib.GlobalWorkerOptions.workerSrc = src;
    }
    return (this.lib = lib);
  },
  doc(fid) {
    if (!this.docs.has(fid)) {
      const p = (async () => { const lib = await this.pdfjs(); const data = await this.bytes(fid); return lib.getDocument({data: new Uint8Array(data), isEvalSupported: false}).promise; })();
      p.catch(() => this.docs.delete(fid));
      this.docs.set(fid, p);
    }
    return this.docs.get(fid);
  },
  async mount(el) {
    el.dataset.on = "1";
    const fid = el.dataset.fid;
    el.innerHTML = `<div class="pjs-msg"><span class="spin"></span> Apertura del PDF…</div>`;
    let doc;
    try { doc = await this.doc(fid); } catch (e) {
      el.innerHTML = `<div class="pjs-msg">⚠️ PDF non leggibile: ${e instanceof UserError ? e.message : esc(e.message || e)}</div>`;
      return;
    }
    if (!el.isConnected) return;
    const p1 = (await doc.getPage(1)).getViewport({scale: 1});
    el.innerHTML = "";
    el._doc = doc;
    el._zoom = 1;
    this.toolbar(el);
    const pages = [];
    for (let i = 1; i <= doc.numPages; i++) {
      const d = document.createElement("div");
      d.className = "pjs-page"; d.dataset.p = i; d.style.aspectRatio = `${p1.width} / ${p1.height}`;
      d.innerHTML = `<span class="pjs-n">${i}</span>`;
      el.appendChild(d); pages.push(d);
    }
    const io = new IntersectionObserver(es => {
      for (const e of es) {
        const d = e.target;
        if (e.isIntersecting) this.draw(el, d);
        else if (d._c) { d._c.remove(); d._c = null; }
      }
    }, {root: el, rootMargin: "1200px 0px"});
    pages.forEach(d => io.observe(d));
    el._io = io; el._pages = pages;
    el.addEventListener("scroll", () => {
      const y = el.scrollTop + el.clientHeight / 3;
      const cur = pages.find(d => d.offsetTop + d.offsetHeight > y);
      const inp = el.closest(".pdfcol") && $("[data-pgo]", el.closest(".pdfcol"));
      if (cur && inp && document.activeElement !== inp) inp.value = cur.dataset.p;
    }, {passive: true});
    this.go(el, +el.dataset.page || 1);
    if (el._wantFind) { el._wantFind = false; this.openFind(el); }
  },
  async draw(el, d) {
    if (d._c || d._busy) return;
    d._busy = true;
    try {
      const page = await el._doc.getPage(+d.dataset.p), v1 = page.getViewport({scale: 1});
      d.style.aspectRatio = `${v1.width} / ${v1.height}`;
      const w = Math.max(d.clientWidth, 300), scale = Math.min(w / v1.width * (window.devicePixelRatio || 1), 4);
      const vp = page.getViewport({scale}), c = document.createElement("canvas");
      c.width = Math.floor(vp.width); c.height = Math.floor(vp.height);
      await page.render({canvasContext: c.getContext("2d"), viewport: vp}).promise;
      if (!d._c && d.isConnected) { d.appendChild(c); d._c = c; }
    } catch (e) { /* pagina non disegnata: resta il segnaposto */ }
    d._busy = false;
  },
  go(el, page) {
    el.dataset.page = page;
    if (!el._doc) return;
    const d = el.querySelector(`.pjs-page[data-p="${Math.min(Math.max(1, page), el._doc.numPages)}"]`);
    if (d) el.scrollTop = d.offsetTop - 4;           // .pdfjs è position:relative
  },

  /* ── barra del visualizzatore integrato: zoom − / + e lente 🔍 (ricerca dentro QUESTO PDF) ── */
  toolbar(el) {
    const top = document.createElement("div");
    top.className = "pjs-top";
    top.innerHTML = `<div class="pjs-tools"><button type="button" data-pz="-1" title="Riduci">−</button><span class="pjs-zv" title="Zoom">100%</span><button type="button" data-pz="1" title="Ingrandisci">+</button><button type="button" data-pf title="Cerca una parola in questo PDF (Ctrl+F)">🔍</button></div>
      <div class="pjs-find" hidden><input type="search" placeholder="Cerca nel PDF…" title="Invio = risultato successivo · Maiusc+Invio = precedente · Esc = chiudi"><span class="pjs-fc"></span><button type="button" data-fs="-1" title="Risultato precedente (Maiusc+Invio)">▲</button><button type="button" data-fs="1" title="Risultato successivo (Invio)">▼</button><button type="button" data-fx title="Chiudi la ricerca (Esc)">✕</button></div>`;
    el.appendChild(top);
    top.addEventListener("click", e => {
      const b = e.target.closest("button");
      if (!b) return;
      if (b.dataset.pz) this.zoom(el, +b.dataset.pz);
      else if (b.hasAttribute("data-pf")) { if (top.querySelector(".pjs-find").hidden) this.openFind(el); else this.closeFind(el); }
      else if (b.dataset.fs) this.step(el, +b.dataset.fs);
      else if (b.hasAttribute("data-fx")) this.closeFind(el);
    });
    const inp = top.querySelector("input");
    let timer = 0;
    inp.addEventListener("input", () => { clearTimeout(timer); timer = setTimeout(() => this.search(el, inp.value), 350); });
    inp.addEventListener("keydown", e => {
      if (e.key === "Enter") {
        e.preventDefault(); clearTimeout(timer);
        if (el._fq === inp.value && el._hits) this.step(el, e.shiftKey ? -1 : 1); else this.search(el, inp.value);
      } else if (e.key === "Escape") { e.preventDefault(); e.stopPropagation(); this.closeFind(el); }
    });
  },
  zoom(el, dir) {
    const steps = [0.5, 0.75, 1, 1.25, 1.5, 2, 3];
    const i = steps.indexOf(el._zoom || 1), z = steps[Math.min(Math.max(i + dir, 0), steps.length - 1)];
    if (z === el._zoom) return;
    const ry = el.scrollTop / Math.max(el.scrollHeight, 1);
    el._zoom = z;
    el.style.setProperty("--pz", z);
    el.querySelector(".pjs-zv").textContent = Math.round(z * 100) + "%";
    el.scrollTop = ry * el.scrollHeight;
    // pagine ridisegnate alla nuova risoluzione (le evidenziazioni sono in % e restano al loro posto)
    for (const d of el._pages || []) { if (d._c) { d._c.remove(); d._c = null; } el._io.unobserve(d); el._io.observe(d); }
  },

  /* ── ricerca nel PDF ── */
  norm(s) {
    // minuscole e senza accenti, stessa lunghezza del testo (per ritrovare la posizione sulla pagina)
    let o = "";
    for (let i = 0; i < s.length; i++) { const c = s[i], n = c.normalize("NFD")[0].toLowerCase(); o += n.length === 1 ? n : c; }
    return o;
  },
  async pageText(doc, i) {
    doc._tx = doc._tx || [];
    if (!doc._tx[i]) doc._tx[i] = (async () => {
      const page = await doc.getPage(i), vp = page.getViewport({scale: 1}), tc = await page.getTextContent();
      let s = "";
      const spans = [];
      for (const it of tc.items) {
        if (typeof it.str !== "string") continue;
        spans.push({a: s.length, it});
        s += it.str;
        if (it.hasEOL) s += " ";
      }
      return {low: this.norm(s), spans, vp, styles: tc.styles || {}};
    })();
    return doc._tx[i];
  },
  /* rettangoli (in % della pagina) del testo [a, b) */
  rects(t, a, b) {
    const out = [], U = this.lib.Util, W = t.vp.width, H = t.vp.height;
    for (const {a: sa, it} of t.spans) {
      const n = it.str.length, s0 = Math.max(a, sa), s1 = Math.min(b, sa + n);
      if (!n || s1 <= s0) continue;
      const m = U.transform(t.vp.transform, it.transform);
      const fh = Math.hypot(m[2], m[3]) || 10, len = Math.hypot(m[0], m[1]) || 1;
      const dx = m[0] / len, dy = m[1] / len, ux = dy, uy = -dx;          // direzione del testo e «verso l'alto»
      const w = (it.width || n * fh * 0.5) * t.vp.scale, f0 = w * this.frac(it, t.styles, s0 - sa), f1 = w * this.frac(it, t.styles, s1 - sa);
      const x0 = m[4] + dx * f0, y0 = m[5] + dy * f0, x1 = m[4] + dx * f1, y1 = m[5] + dy * f1;
      const xs = [], ys = [];
      for (const [x, y] of [[x0, y0], [x1, y1]]) for (const k of [0.9, -0.25]) { xs.push(x + ux * fh * k); ys.push(y + uy * fh * k); }
      const l = Math.min(...xs), tp = Math.min(...ys);
      out.push({l: l / W * 100, t: tp / H * 100, w: (Math.max(...xs) - l) / W * 100, h: (Math.max(...ys) - tp) / H * 100});
    }
    return out;
  },
  /* frazione della larghezza del testo occupata dai primi k caratteri (misurata con un font simile) */
  frac(it, styles, k) {
    const n = it.str.length;
    if (k <= 0 || k >= n) return k <= 0 ? 0 : 1;
    const ctx = this._ctx || (this._ctx = document.createElement("canvas").getContext("2d"));
    ctx.font = `20px ${(styles[it.fontName] || {}).fontFamily || "sans-serif"}`;
    const all = ctx.measureText(it.str).width;
    return all > 0 ? ctx.measureText(it.str.slice(0, k)).width / all : k / n;
  },
  async search(el, q) {
    if (!el._doc) return;
    const tok = (el._ftok || 0) + 1;
    el._ftok = tok; el._fq = q; el._hits = null;
    this.clearHits(el);
    const fc = el.querySelector(".pjs-fc"), nq = this.norm(q.trim());
    fc.className = "pjs-fc";
    if (!nq) { fc.textContent = ""; return; }
    const re = new RegExp(nq.split(/\s+/).map(w => w.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")).join("\\s*"), "g");
    const doc = el._doc, hits = [], N = doc.numPages;
    for (let i = 1; i <= N; i++) {
      if (i % 10 === 1) fc.textContent = `ricerca… ${i}/${N}`;
      let t;
      try { t = await this.pageText(doc, i); } catch (e) { continue; }
      if (el._ftok !== tok) return;                   // nel frattempo è partita un'altra ricerca
      let m;
      re.lastIndex = 0;
      while ((m = re.exec(t.low))) {
        if (!m[0].length) { re.lastIndex++; continue; }
        hits.push({p: i, r: this.rects(t, m.index, m.index + m[0].length)});
      }
    }
    el._hits = hits;
    if (!hits.length) { fc.textContent = "nessun risultato"; fc.className = "pjs-fc none"; return; }
    this.paintHits(el);
    // primo risultato dalla pagina che stai guardando in avanti
    const cur = +((el.closest(".pdfcol") && $("[data-pgo]", el.closest(".pdfcol")) || {}).value) || this.visiblePage(el);
    const k = hits.findIndex(h => h.p >= cur);
    this.show(el, k < 0 ? 0 : k);
  },
  visiblePage(el) {
    const y = el.scrollTop + el.clientHeight / 3, d = (el._pages || []).find(x => x.offsetTop + x.offsetHeight > y);
    return d ? +d.dataset.p : 1;
  },
  clearHits(el) { el.querySelectorAll(".pjs-hl").forEach(x => x.remove()); el._hi = -1; },
  paintHits(el) {
    const by = {};
    el._hits.forEach((h, i) => { (by[h.p] = by[h.p] || []).push(h.r.map(r => `<i data-h="${i}" style="left:${r.l}%;top:${r.t}%;width:${r.w}%;height:${r.h}%"></i>`).join("")); });
    for (const [p, html] of Object.entries(by)) {
      const d = el.querySelector(`.pjs-page[data-p="${p}"]`);
      if (!d) continue;
      const layer = document.createElement("div");
      layer.className = "pjs-hl"; layer.innerHTML = html.join("");
      d.appendChild(layer);
    }
  },
  step(el, dir) {
    if (!el._hits || !el._hits.length) return;
    const n = el._hits.length;
    this.show(el, ((el._hi < 0 ? (dir > 0 ? -1 : 0) : el._hi) + dir + n) % n);
  },
  show(el, k) {
    el._hi = k;
    const h = el._hits[k], fc = el.querySelector(".pjs-fc");
    el.querySelectorAll(".pjs-hl i.cur").forEach(x => x.classList.remove("cur"));
    el.querySelectorAll(`.pjs-hl i[data-h="${k}"]`).forEach(x => x.classList.add("cur"));
    fc.className = "pjs-fc"; fc.textContent = `${k + 1} di ${el._hits.length} · pag. ${h.p}`;
    const d = el.querySelector(`.pjs-page[data-p="${h.p}"]`), r = h.r[0];
    if (!d) return;
    el.scrollTop = d.offsetTop + (r ? r.t / 100 * d.offsetHeight : 0) - el.clientHeight / 3;
    if (r && el.scrollWidth > el.clientWidth) el.scrollLeft = d.offsetLeft + r.l / 100 * d.offsetWidth - el.clientWidth / 3;
  },
  openFind(el) {
    if (!el._doc) { el._wantFind = true; return; }
    const f = el.querySelector(".pjs-find"), inp = f.querySelector("input");
    f.hidden = false;
    el.querySelector("[data-pf]").classList.add("on");
    const sel = String(window.getSelection ? window.getSelection() : "").trim();
    if (sel && sel.length < 80 && !inp.value) inp.value = sel;
    inp.focus(); inp.select();
    if (inp.value && el._fq !== inp.value) this.search(el, inp.value);
  },
  closeFind(el) {
    const f = el.querySelector(".pjs-find");
    if (!f) return;
    f.hidden = true;
    el.querySelector("[data-pf]").classList.remove("on");
    el._ftok = (el._ftok || 0) + 1; el._fq = null; el._hits = null;
    f.querySelector("input").value = ""; f.querySelector(".pjs-fc").textContent = "";
    this.clearHits(el);
  },
  /* lente 🔍 dell'intestazione o Ctrl+F: «host» è il riquadro (.pdfcol) o la finestra del PDF;
     con il visualizzatore del browser il riquadro passa al visualizzatore integrato (l'unico che sa cercare dentro il PDF) */
  find(host) {
    if (!host) return false;
    let v = host.matches("div.pdfjs") ? host : host.querySelector("div.pdfjs");
    if (!v) {
      const f = host.querySelector("iframe[data-fid]");
      if (!f) return false;
      const inp = host.closest(".pdfcol") && $("[data-pgo]", host.closest(".pdfcol"));
      const box = document.createElement("div");
      box.innerHTML = pjsHtml(f.dataset.fid, +(inp && inp.value) || +f.dataset.page || 1, f.title);
      v = box.firstElementChild;
      f.replaceWith(v);
    }
    this.openFind(v);
    return true;
  },
  /* riquadro a cui si riferisce Ctrl+F: quello sotto il mouse, poi l'ultimo usato, poi il primo visibile */
  target() {
    const sel = "#modal:not([hidden]) #modalBody, .pdfcol[data-fid]";
    const ok = h => h && h.isConnected && h.querySelector("div.pdfjs, iframe[data-fid]") && (() => {
      const r = h.getBoundingClientRect();
      return r.width > 0 && r.bottom > 0 && r.top < innerHeight && r.right > 0 && r.left < innerWidth;
    })();
    const modal = $("#modal:not([hidden]) #modalBody");
    if (modal) return ok(modal) ? modal : null;
    for (const h of [this.hover, this.last]) if (ok(h)) return h;
    return [...document.querySelectorAll(sel)].find(ok) || null;
  },
  /* cambia visualizzatore senza ricaricare: i riquadri aperti vengono sostituiti */
  setViewer(v) {
    this.viewer = v; store.set("pdfviewer", v);
    document.documentElement.classList.toggle("atm-pdfjs", v === "pdfjs");
    for (const col of document.querySelectorAll(".pdfcol[data-fid]")) {
      const fid = col.dataset.fid, cur = col.querySelector("iframe, div.pdfjs");
      if (!fid || !cur) continue;
      const pg = +(($("[data-pgo]", col) || {}).value) || +col.dataset.first || 1;
      const n = window.ATM_PDF_ELEMENT(fid, pg, cur.title || "");
      const box = document.createElement("div"); box.innerHTML = n; cur.replaceWith(box.firstElementChild);
    }
    const viewBtn = $("#atmViewer");
    if (viewBtn) viewBtn.textContent = v === "pdfjs" ? "📄 PDF: integrato" : "📄 PDF: browser";
  },
};
/* riquadro del PDF (usato da explore.js e app.js) */
const pjsHtml = (fid, page, title) => `<div class="pdfjs" data-fid="${esc(fid)}" data-page="${page || 1}" title="${esc(title || "")}"></div>`;
window.ATM_PDF_ELEMENT = (fid, page, title) => {
  if (PDF.viewer === "pdfjs") return pjsHtml(fid, page, title);
  const u = PDF.url(fid);
  return `<iframe src="${esc(u ? u.split("#")[0] + "#page=" + (page || 1) : "")}" data-fid="${esc(fid)}" data-page="${page || 1}" title="${esc(title || "")}" loading="lazy"></iframe>`;
};
window.ATM_PDF = PDF;
new MutationObserver(() => { for (const el of document.querySelectorAll("div.pdfjs:not([data-on])")) PDF.mount(el); })
  .observe(document.documentElement, {childList: true, subtree: true});
/* lente 🔍 sull'intestazione dei PDF affiancati e Ctrl+F: ricerca dentro il PDF, non in tutta la pagina */
const pdfHost = t => t && t.closest ? t.closest("#modalBody, .pdfcol[data-fid]") : null;
document.addEventListener("pointerover", e => { PDF.hover = pdfHost(e.target); }, {passive: true});
document.addEventListener("pointerdown", e => { const h = pdfHost(e.target); if (h) PDF.last = h; }, {passive: true, capture: true});
document.addEventListener("click", e => {
  const b = e.target.closest && e.target.closest("[data-pfind]");
  if (b) { e.preventDefault(); PDF.find(pdfHost(b)); }
});
document.addEventListener("keydown", e => {
  if (!(e.ctrlKey || e.metaKey) || e.altKey || lc(e.key) !== "f") return;
  const ae = document.activeElement;
  if (ae && ae.closest && ae.closest(".pjs-find")) return;       // secondo Ctrl+F: ricerca del browser in tutta la pagina
  if (PDF.find(PDF.target())) e.preventDefault();
}, true);

/* ════════════════════════════════════════════════════════════════════
   Schermata iniziale
   ════════════════════════════════════════════════════════════════════ */
function addScript(code) { const s = document.createElement("script"); s.textContent = code; document.head.appendChild(s); s.remove(); }
const UI = {
  el: null,
  show(html) {
    if (!this.el) { this.el = document.createElement("div"); this.el.id = "atmStart"; document.body.appendChild(this.el); }
    this.el.hidden = false;
    this.el.innerHTML = `<div class="as-box"><div class="as-head"><span class="logo">AT</span><div><b>AskTrainMind — DB Flotte ETR1000</b><small>${esc(PAGE)}</small></div></div>${html}</div>`;
    return this.el;
  },
  progress(msg) { const p = $("#asProg"); if (p) p.textContent = msg; else this.show(`<div class="as-wait"><span class="spin"></span> <span id="asProg">${esc(msg)}</span></div>`); },
  hide() { if (this.el) this.el.remove(); this.el = null; },
};

function choices(opts) {
  const folder = esc(SH.folder || "DB_ETR1000");
  const err = opts.error ? `<div class="as-err">${opts.error}</div>` : "";
  const reopen = opts.reopen ? `<button class="btn primary big" id="asReopen">↻ Riapri la cartella «${esc(opts.reopen.name)}»</button>` : "";
  const prev = PREVIEW ? `<div class="as-note">Stai aprendo la pagina in un'<b>anteprima web</b> (SharePoint / OneDrive / Teams): il browser non le permette di leggere da sola i file di SharePoint.
    Scegli qui la cartella <b>${folder}</b> sincronizzata sul tuo PC, oppure apri <b>${esc(PAGE)}</b> con doppio clic dalla cartella sincronizzata (Esplora file).</div>` : "";
  const el = UI.show(`${err}${prev}
    <p>La pagina legge il <b>file Excel del DB Flotte</b> e i PDF della cartella <b>${esc(DOCROOT)}</b> che si trovano nella sua stessa cartella (<b>${folder}</b>, sincronizzata con OneDrive).</p>
    <div class="as-btns">${reopen}
      <button class="btn ${reopen ? "" : "primary "}big" id="asDir">📂 Scegli la cartella ${folder}</button>
      <button class="btn big" id="asFile">📊 Scegli solo il file Excel</button>
    </div>
    <div class="as-drop" id="asDrop">oppure trascina qui la cartella ${folder} o il file Excel</div>
    <details class="as-help"><summary>Come funziona</summary>
      <ul><li><b>Cartella</b>: scegli <b>${folder}</b> (quella che contiene questa pagina, il file Excel e ${esc(DOCROOT)}) e conferma «Visualizza file». ${HAS_PICKER ? "Il browser la ricorda: le volte successive basta «Riapri» (o si apre da sola)." : "In questo browser va scelta a ogni apertura (Edge e Chrome la ricordano)."} I PDF si vedono dentro la pagina.</li>
      <li><b>Solo il file Excel</b>: ${PROTO === "file:" ? `i PDF vengono letti dalla cartella ${esc(DOCROOT)} accanto alla pagina.` : "i PDF si aprono su SharePoint (🌐)."}</li>
      <li>Se nella cartella ci sono più file Excel la pagina chiede quale usare. Nulla viene modificato: la pagina legge soltanto.</li>
      <li>Il foglio CONFIG dell'ultimo aggiornamento (Codice e Rev di ogni documento per configurazione): apri <b>${esc(MEMPAGE)}</b> nella stessa cartella.</li></ul></details>
    <input type="file" id="asDirIn" webkitdirectory directory multiple hidden>
    <input type="file" id="asFileIn" accept=".xlsx,.xlsm,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" hidden>`);
  const dirIn = $("#asDirIn", el), fileIn = $("#asFileIn", el);
  if (opts.reopen) $("#asReopen", el).onclick = async () => {
    try { if (await opts.reopen.requestPermission({mode: "read"}) === "granted") return run(dirSource(opts.reopen)); } catch (e) { /* scelta di nuovo */ }
    choices({error: "Permesso non concesso: scegli di nuovo la cartella."});
  };
  $("#asDir", el).onclick = async () => {
    if (HAS_PICKER && !PREVIEW) {
      try {
        const h = await window.showDirectoryPicker({id: "atm-db", mode: "read"});
        IDB.set("dir", h);
        return run(dirSource(h));
      } catch (e) { if (e && e.name === "AbortError") return; }
    }
    dirIn.click();
  };
  dirIn.onchange = () => { if (dirIn.files.length) run(listSource(dirIn.files)); };
  $("#asFile", el).onclick = () => fileIn.click();
  fileIn.onchange = () => { const f = fileIn.files[0]; if (f) run(fileSource(f)); };
  const drop = $("#asDrop", el);
  el.addEventListener("dragover", e => { e.preventDefault(); drop.classList.add("on"); });
  el.addEventListener("dragleave", () => drop.classList.remove("on"));
  el.addEventListener("drop", async e => {
    e.preventDefault(); drop.classList.remove("on");
    const it = e.dataTransfer.items && e.dataTransfer.items[0];
    if (it && it.getAsFileSystemHandle) {
      try {
        const h = await it.getAsFileSystemHandle();
        if (h && h.kind === "directory") { IDB.set("dir", h); return run(dirSource(h)); }
        if (h && h.kind === "file") return run(fileSource(await h.getFile()));
      } catch (err) { /* lettura classica */ }
    }
    const f = e.dataTransfer.files[0];
    if (f && /\.xls[xm]$/i.test(f.name)) run(fileSource(f));
    else choices({error: "Trascina la cartella " + folder + " oppure il file Excel (.xlsx)."});
  });
}
function fileSource(f) {
  return {kind: "file", name: "", async excels() { return [{name: f.name, mtime: f.lastModified, size: f.size, file: f}]; },
    async read(x) { return x.file.arrayBuffer(); }, async hasDocs() { return null; }, async file() { return null; }};
}

/* più file Excel nella cartella: l'utente sceglie (proposto l'ultimo usato, altrimenti il più recente) */
function pickExcel(list, folderName) {
  return new Promise(resolve => {
    list.sort((a, b) => b.mtime - a.mtime);
    const last = store.get("xlsx");
    const sel = list.some(x => x.name === last) ? last : list[0].name;
    const el = UI.show(`<p>Nella cartella <b>${esc(folderName || "")}</b> ci sono <b>${list.length} file Excel</b>: quale vuoi consultare?</p>
      <div class="as-list">${list.map((x, i) => `<label><input type="radio" name="asx" value="${i}"${x.name === sel ? " checked" : ""}>
        <b>${esc(x.name)}</b><small>${x.mtime ? "modificato il " + fmtDate(new Date(x.mtime)) : ""}${x.size ? ` · ${(x.size / 1e6).toFixed(1)} MB` : ""}</small></label>`).join("")}</div>
      <div class="as-btns"><button class="btn primary big" id="asOk">Apri il file scelto</button></div>`);
    $("#asOk", el).onclick = () => { const i = +($("input[name=asx]:checked", el) || {}).value || 0; store.set("xlsx", list[i].name); resolve(list[i]); };
  });
}

/* ════════════════════════════════════════════════════════════════════
   Caricamento
   ════════════════════════════════════════════════════════════════════ */
async function run(src) {
  try {
    UI.progress("Ricerca del file Excel…");
    if (src.kind !== "file" && src.kind !== "sp" && lc(src.name) === lc(DOCROOT))
      throw new UserError(`Hai scelto la cartella <b>${esc(DOCROOT)}</b>: scegli la cartella che la contiene (<b>${esc(SH.folder || "DB_ETR1000")}</b>), dove si trovano anche il file Excel e ${esc(PAGE)}.`);
    const list = await src.excels();
    if (!list.length) throw new UserError(`Nella cartella <b>${esc(src.name)}</b> non c'è nessun file Excel: copia lì il file del DB Flotte (con i fogli CONFIG, Funzioni e Requisiti) oppure scegli la cartella giusta.`);
    let x = list.length > 1 ? await pickExcel(list, src.name) : list[0];
    let res;
    for (;;) {
      UI.progress(`Lettura di «${x.name}»…`);
      try { res = await loadExcel(await src.read(x), x.name, x.mtime, m => UI.progress(m)); break; }
      catch (e) {
        if (!(e instanceof UserError) || e.kind !== "nodata" || list.length < 2) throw e;
        const others = list.filter(y => y !== x);
        UI.show(`<div class="as-err">${esc(e.message)}</div>${noDataHelp()}<div class="as-btns"><button class="btn primary big" id="asOther">Scegli un altro file Excel</button></div>`);
        await new Promise(r => { $("#asOther").onclick = r; });
        x = others.length > 1 ? await pickExcel(others, src.name) : others[0];
      }
    }
    await start(res, src);
  } catch (e) {
    console.warn("AskTrainMind:", e);
    choices({error: (e instanceof UserError ? e.message : esc(e.message || e)) + (e.kind === "nodata" ? noDataHelp() : "")});
  }
}
function noDataHelp() {
  return `<div class="as-note">I dati della pagina si scrivono nel file Excel con il programma AskTrainMind (menu developer: voce <b>A</b> dopo aver aggiornato il foglio CONFIG, voce <b>P</b> al primo utilizzo, oppure voce <b>D</b>). Poi copia il file Excel aggiornato in questa cartella.</div>`;
}

async function start(res, src) {
  const S = res.data, files = S.files || {};
  PDF.src = src;
  for (const [fid, rel] of Object.entries(files)) PDF.rel[fid] = decodeURIComponent(rel);
  const notes = [];
  // PDF della cartella scelta: indirizzi blob: (visualizzatore del browser) e file (visualizzatore integrato)
  if (src.kind === "dir" || src.kind === "list") {
    if (!(await src.hasDocs())) notes.push(`⚠️ Nella cartella <b>${esc(src.name)}</b> non c'è la cartella <b>${esc(DOCROOT)}</b>: i PDF non si possono mostrare (usa 🌐 per aprirli su SharePoint).`);
    UI.progress("Collegamento dei PDF della cartella " + DOCROOT + "…");
    const ids = Object.keys(files);
    let done = 0;
    await Promise.all(Array.from({length: 8}, async () => {
      while (ids.length) {
        const fid = ids.pop();
        let f = null;
        try { f = await src.file(PDF.rel[fid]); } catch (e) { f = null; }
        if (f) { PDF.objs[fid] = f; files[fid] = URL.createObjectURL(f); } else { PDF.missing[fid] = PDF.rel[fid]; files[fid] = ""; }
        if (++done % 50 === 0) UI.progress(`Collegamento dei PDF: ${done}/${Object.keys(PDF.rel).length}…`);
      }
    }));
  } else if (src.kind === "emb") {
    // PDF incorporati: l'indirizzo blob: si crea (e il PDF si decodifica) solo quando il riquadro lo mostra
    for (const fid of Object.keys(files)) {
      if (EMB.pdfs[fid] == null) { PDF.missing[fid] = PDF.rel[fid]; files[fid] = ""; continue; }
      PDF.emb[fid] = EMB.pdfs[fid];
      Object.defineProperty(files, fid, {enumerable: true, configurable: true, get: () => PDF.embUrl(fid)});
    }
  } else if (src.kind === "sp") {
    for (const fid of Object.keys(files)) files[fid] = src.url(PDF.rel[fid]);
  } else if (PROTO !== "file:") {
    // file Excel scelto fuori dalla cartella sincronizzata: restano i link SharePoint (🌐)
    for (const fid of Object.keys(files)) { PDF.missing[fid] = PDF.rel[fid]; files[fid] = ""; }
    notes.push(`ℹ️ Hai scelto solo il file Excel: per vedere i PDF dentro la pagina scegli la cartella <b>${esc(SH.folder || "DB_ETR1000")}</b> (pulsante 📂 in alto); intanto 🌐 li apre su SharePoint.`);
  }
  S.missing = PDF.missing;
  const nMiss = Object.keys(PDF.missing).length;
  if (nMiss && (src.kind === "dir" || src.kind === "list" || src.kind === "emb") && nMiss < Object.keys(files).length) {
    const list = [...new Set(Object.values(PDF.missing))].sort();
    notes.push(`⚠️ <b>${list.length} PDF</b> indicati nel file Excel ${src.kind === "emb" ? `non erano nella cartella ${esc(DOCROOT)} quando è stata creata la pagina (${esc(EMB.created || SH.created || "")})` : `non sono nella cartella ${esc(DOCROOT)}`} (nei riquadri resta 🌐 SharePoint).
      <details><summary>Elenco dei file mancanti</summary><div class="as-miss">${list.map(esc).join("<br>")}</div></details>
      ${src.kind === "emb" ? "Il developer deve caricarli in " + esc(DOCROOT) + " e ricreare la pagina (voce W1)." : `Caricali nella cartella sincronizzata (percorso ${esc(DOCROOT)}/&lt;configurazione&gt;/CONFIG/&lt;tipo&gt;/&lt;Codice&gt;.pdf).`}`);
  }
  if (res.changed.length && src.kind !== "emb") {
    notes.push(`⚠️ Il file <b>${esc(res.name)}</b> è stato modificato (fogli ${res.changed.map(s => "<b>" + esc(s) + "</b>").join(", ")}) dopo l'ultimo aggiornamento dei dati della pagina
      (${esc(fmtDate(new Date(res.head.created)))}): la pagina mostra i dati di quell'aggiornamento. Esegui la voce <b>A</b> del programma (se hai cambiato il foglio CONFIG) oppure la voce <b>D</b>, poi ricopia qui il file.`);
  }
  // meta: file effettivamente letto
  const m = S.meta;
  m.meta = m.meta || {};
  m.meta.file = res.name;
  m.meta.name = res.name.replace(/\.xls[xm]$/i, "");
  if (res.mtime) m.meta.mtime = fmtDate(new Date(res.mtime));
  m.exported = fmtDate(new Date(res.head.created));
  m.pdf = src.kind === "sp" ? "sharepoint-api" : "relative";
  m.shell = {source: src.kind, folder: src.name || "", missing: nMiss};

  // visualizzatore: quello integrato (con la ricerca 🔍 dentro il PDF) salvo scelta «📄 PDF: browser» dell'utente;
  // sempre integrato nelle anteprime web e da SharePoint
  const forced = store.get("pdfviewer");
  PDF.viewer = PREVIEW || src.kind === "sp" || navigator.pdfViewerEnabled === false ? "pdfjs" : (forced === "native" || !document.getElementById("atmPdfjs") ? "native" : "pdfjs");
  document.documentElement.classList.toggle("atm-pdfjs", PDF.viewer === "pdfjs");
  if (src.kind === "dir" || src.kind === "list") IDB.set("last", {name: src.name, xlsx: res.name});
  store.set("xlsx", res.name);

  if (SH.guide) S.guide = SH.guide;               // guida aggiornata a ogni creazione della pagina (voci W / W1)
  window.ATM_STATIC = S;
  window.ATM_DEFER = true;
  UI.progress("Avvio dell'interfaccia…");
  for (const s of document.querySelectorAll('script[type="text/x-atm"]')) addScript(s.textContent);
  UI.hide();
  topbar(src);
  if (notes.length) banner(notes);
  document.dispatchEvent(new Event("atm-ready"));
}

function topbar(src) {
  const st = $("#status");
  if (!st || $("#atmBar")) return;
  const d = document.createElement("div");
  d.id = "atmBar";
  d.innerHTML = (src.kind === "emb"
    ? `<span class="btn small" id="atmEmb" title="Pagina autonoma creata il ${esc(EMB.created || SH.created || "")}: file Excel «${esc((EMB.excel || {}).name || "")}» e ${EMB.count || 0} PDF incorporati (non serve nessuna cartella)">📦 Documenti incorporati · ${esc(EMB.created || SH.created || "")}</span>`
    : `<button class="btn small" id="atmChange" title="Scegli un'altra cartella o un altro file Excel">📂 ${esc(src.name || "File")}</button>`) +
    (document.getElementById("atmPdfjs") && !PREVIEW && src.kind !== "sp" ? `<button class="btn small" id="atmViewer" title="Visualizzatore dei PDF: quello del browser oppure quello integrato nella pagina">${PDF.viewer === "pdfjs" ? "📄 PDF: integrato" : "📄 PDF: browser"}</button>` : "");
  st.parentNode.insertBefore(d, st);
  if ($("#atmChange")) $("#atmChange").onclick = () => { try { sessionStorage.setItem("atm-choose", "1"); } catch (e) { /* ignorato */ } location.reload(); };
  const v = $("#atmViewer");
  if (v) v.onclick = () => PDF.setViewer(PDF.viewer === "pdfjs" ? "native" : "pdfjs");
}
function banner(notes) {
  const d = document.createElement("div");
  d.id = "atmNotes";
  d.innerHTML = notes.map(n => `<div>${n}</div>`).join("") + `<button class="btn small" title="Chiudi">✕</button>`;
  d.querySelector("button:last-child").onclick = () => d.remove();
  document.body.insertBefore(d, document.body.firstChild);
}

async function boot() {
  let choose = false;
  try { choose = sessionStorage.getItem("atm-choose") === "1"; sessionStorage.removeItem("atm-choose"); } catch (e) { /* ignorato */ }
  UI.progress("Avvio…");
  // 0) pagina autonoma (voce W1): file Excel e PDF sono già dentro la pagina
  if (EMB) return run(embSource());
  // 1) pagina aperta da SharePoint (stessa origine): elenco dei file della cartella con l'API REST
  if (!choose) for (const f of spCandidates()) {
    try { const s = spSource(f); await s.excels(); return run(s); } catch (e) { console.warn("AskTrainMind: SharePoint", e); }
  }
  // 2) cartella già scelta in precedenza (Edge / Chrome)
  let reopen = null;
  if (HAS_PICKER && !PREVIEW) {
    const h = await IDB.get("dir");
    if (h && h.queryPermission) {
      try {
        if (!choose && await h.queryPermission({mode: "read"}) === "granted") return run(dirSource(h));
        reopen = h;
      } catch (e) { reopen = null; }
    }
  }
  choices({reopen});
}
// pagina autonoma: i PDF incorporati seguono questo script, il browser li legge prima di avviare la pagina
if (EMB && document.readyState === "loading") UI.progress(`Caricamento della pagina con ${EMB.count || 0} PDF incorporati (${((EMB.bytes || 0) / 1e9).toFixed(1)} GB): può richiedere qualche minuto…`);
if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", boot); else boot();
window.ATM_LOADER = {openZip, readWorkbook, loadExcel, sheetFingerprint, inflateJS, inflateRaw};
})();
