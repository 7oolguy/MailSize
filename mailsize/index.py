"""Backup catalog: MailSize-index.jsonl (data) + index.html (offline search page).

The .jsonl is append-only, one record per email per event; the last record
for an id wins. That makes it crash-safe (a partial run only loses its tail)
and lets later runs update a record (e.g. deleted: true) without rewriting.
index.html is regenerated from it after every run, with the data embedded,
so it opens from disk with no server.
"""
from __future__ import annotations

import hashlib
import json
import os

DATA_NAME, HTML_NAME, SEARCH_DIR = "MailSize-index.jsonl", "index.html", "MailSize-search"


def email_id(entry_id: bytes) -> str:
    """Stable id for an email: hash of its long-term entry ID (keeps the raw ID out of the files)."""
    return hashlib.sha1(entry_id).hexdigest()


def load(dest: str) -> dict[str, dict]:
    """id -> latest record. Ignores a torn last line from an interrupted run."""
    recs: dict[str, dict] = {}
    path = os.path.join(dest, DATA_NAME)
    if os.path.exists(path):
        with open(path, encoding="utf-8") as f:
            for line in f:
                try:
                    r = json.loads(line)
                    recs[r["id"]] = r
                except (ValueError, KeyError):
                    continue
    return recs


class Writer:
    """Appends records; call flush() after each folder so a crash keeps what was done."""

    def __init__(self, dest: str):
        self.f = open(os.path.join(dest, DATA_NAME), "a", encoding="utf-8")

    def add(self, rec: dict):
        self.f.write(json.dumps(rec, ensure_ascii=False) + "\n")

    def flush(self):
        self.f.flush()

    def close(self):
        self.f.close()


def write_html(root: str) -> str:
    """Regenerate <root>/index.html, plus MailSize-search/<year>.js with the body text.

    Body text is kept out of index.html so the page opens fast; the browser loads
    the per-year text files in the background (via <script>, which works from
    file:// where fetch() doesn't) and full-text search switches on when done.
    """
    recs = sorted(load(root).values(), key=lambda r: r.get("date") or "", reverse=True)
    by_year: dict[str, dict[str, str]] = {}
    for r in recs:
        if text := r.get("text"):
            by_year.setdefault(str(r.get("year")), {})[r["id"]] = text
    search_dir = os.path.join(root, SEARCH_DIR)
    os.makedirs(search_dir, exist_ok=True)
    for year, texts in by_year.items():
        with open(os.path.join(search_dir, f"{year}.js"), "w", encoding="utf-8") as f:
            f.write("MAILSIZE_TEXT(" + json.dumps(texts, ensure_ascii=False, separators=(",", ":")) + ");\n")
    slim = [{k: v for k, v in r.items() if k != "text"} for r in recs]
    # "</" would end the <script> block early if a subject contained "</script>".
    data = json.dumps(slim, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
    files = json.dumps([f"{SEARCH_DIR}/{y}.js" for y in sorted(by_year)])
    path = os.path.join(root, HTML_NAME)
    with open(path, "w", encoding="utf-8") as f:
        f.write(_TEMPLATE.replace("/*DATA*/[]", data).replace("/*TEXT_FILES*/[]", files))
    return path


_TEMPLATE = r"""<!DOCTYPE html>
<html lang="pt-BR"><head><meta charset="utf-8"><title>Backup MailSize</title>
<meta name="viewport" content="width=device-width,initial-scale=1">
<meta name="color-scheme" content="light dark">
<style>
 :root{color-scheme:light dark;--bg:#fff;--surf:#f6f7f9;--fg:#1b1f24;--mute:#5a6470;--line:#e2e5e9;--hover:#eceff3;--sel:#dcebfa;--selfg:#0a4a85;
  --accent:#0f6cbd;--acc-h:#0c5a9e;--on-acc:#fff;--acc-soft:#e6f0fa;--acc-fg:#0a4a85;--del-bg:#fde7e9;--del-fg:#a4262c;--warn-bg:#fff4ce;--warn-fg:#7a5b00;
  --mark:#ffe97a;--shadow:0 1px 2px #0000000f,0 4px 14px #0000000d}
 @media (prefers-color-scheme:dark){:root{--bg:#17191d;--surf:#1e2126;--fg:#e8eaed;--mute:#a4acb8;--line:#2f343b;--hover:#272b32;--sel:#1d3956;--selfg:#d3e7fb;
  --accent:#4f9de0;--acc-h:#6aaeea;--on-acc:#08182a;--acc-soft:#1b2e44;--acc-fg:#a9d1f7;--del-bg:#4a1f23;--del-fg:#ffb3b8;--warn-bg:#493a0b;--warn-fg:#ffd866;
  --mark:#6f5d00;--shadow:0 1px 2px #0006,0 4px 14px #0004}}
 *{box-sizing:border-box} html,body{height:100%;margin:0}
 body{font:14px/1.45 "Segoe UI",system-ui,-apple-system,sans-serif;color:var(--fg);background:var(--bg);display:flex;flex-direction:column;min-width:900px}
 :focus-visible{outline:2px solid var(--accent);outline-offset:-2px;border-radius:4px}
 button{font:inherit;color:inherit;cursor:pointer} .ic{flex:none;display:block}
 /* header */
 header{display:flex;gap:14px;align-items:center;padding:10px 16px;background:var(--surf);border-bottom:1px solid var(--line)}
 .brand{display:flex;align-items:center;gap:10px;min-width:244px;margin-right:2px}
 .logo{width:32px;height:32px;border-radius:8px;background:var(--accent);color:var(--on-acc);display:flex;align-items:center;justify-content:center}
 .brand b{display:block;font-size:15px;line-height:1.15} .brand small{display:block;color:var(--mute);font-size:12px;max-width:190px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
 .sbox{position:relative;flex:1 1 440px;max-width:640px}
 #sico{position:absolute;left:12px;top:50%;transform:translateY(-50%);color:var(--mute);pointer-events:none;display:flex}
 #q{width:100%;height:38px;padding:0 70px 0 38px;border:1px solid var(--line);border-radius:19px;background:var(--bg);color:var(--fg);font:inherit}
 #q:hover{border-color:var(--mute)} #q:focus{outline:2px solid var(--accent);outline-offset:0;border-color:transparent}
 #q::placeholder{color:var(--mute)} #q::-webkit-search-cancel-button{display:none}
 #qx{position:absolute;right:38px;top:50%;transform:translateY(-50%);border:0;background:none;color:var(--mute);width:26px;height:26px;border-radius:50%;display:none;align-items:center;justify-content:center}
 #qx.on{display:flex} #qx:hover{background:var(--hover)}
 kbd{position:absolute;right:12px;top:50%;transform:translateY(-50%);font:12px ui-monospace,monospace;color:var(--mute);border:1px solid var(--line);border-radius:4px;padding:0 6px;background:var(--surf)}
 .chips{display:flex;gap:8px;align-items:center}
 .chip{display:inline-flex;align-items:center;gap:6px;height:32px;padding:0 12px;border:1px solid var(--line);border-radius:16px;background:var(--bg);white-space:nowrap;font-size:13px;user-select:none}
 .chip:hover{background:var(--hover)} .chip.on,.chip[aria-pressed=true],.chip[aria-expanded=true]{background:var(--acc-soft);border-color:var(--accent);color:var(--acc-fg);font-weight:600}
 /* advanced panel */
 #adv{display:flex;flex-wrap:wrap;gap:10px 14px;align-items:flex-end;padding:12px 16px 10px;background:var(--surf);border-bottom:1px solid var(--line);font-size:13px}
 #adv[hidden]{display:none} #adv label{display:flex;flex-direction:column;gap:3px;color:var(--mute);font-weight:600;font-size:12px}
 #adv label.ck{flex-direction:row;align-items:center;gap:6px;font-size:13px;height:34px;color:var(--fg);font-weight:400}
 #adv input:not([type=checkbox]){height:34px;padding:0 10px;border:1px solid var(--line);border-radius:6px;background:var(--bg);color:var(--fg);font:inherit;min-width:160px}
 #adv input[type=checkbox]{width:16px;height:16px;accent-color:var(--accent)}
 #adv button{height:34px;padding:0 16px;border:1px solid var(--line);border-radius:6px;background:var(--bg)} #adv button:hover{background:var(--hover)}
 #adv button[type=submit]{background:var(--accent);color:var(--on-acc);border-color:var(--accent);font-weight:600} #adv button[type=submit]:hover{background:var(--acc-h)}
 .help{flex-basis:100%;color:var(--mute);line-height:2} .help summary{cursor:pointer;font-weight:600;width:max-content}
 .help code{background:var(--bg);border:1px solid var(--line);border-radius:4px;padding:1px 5px;font:12px ui-monospace,Consolas,monospace;color:var(--fg)}
 /* layout */
 main{flex:1;display:grid;grid-template-columns:264px clamp(340px,30vw,440px) minmax(0,1fr);min-height:0}
 nav{overflow:auto;background:var(--surf);border-right:1px solid var(--line);padding:10px 8px;font-size:13.5px}
 .node{display:flex;align-items:center;gap:6px;height:34px;padding:0 8px 0 calc(6px + var(--d,0)*16px);border-radius:6px;cursor:pointer;white-space:nowrap;position:relative}
 .node:hover{background:var(--hover)} .node.sel{background:var(--sel);color:var(--selfg);font-weight:600}
 .node.sel::before{content:"";position:absolute;left:0;top:7px;bottom:7px;width:3px;border-radius:2px;background:var(--accent)}
 .node .tw{width:18px;height:18px;flex:none;display:flex;align-items:center;justify-content:center;color:var(--mute);border-radius:4px}
 .node .tw:hover{background:var(--line)} .node .tw .ic{transition:transform .12s} .node.open>.tw .ic{transform:rotate(90deg)}
 .node .ico{color:var(--mute);display:flex} .node.sel .ico{color:var(--accent)}
 .node .nm{overflow:hidden;text-overflow:ellipsis} .node .n{margin-left:auto;padding-left:8px;color:var(--mute);font-size:12px;font-weight:400;font-variant-numeric:tabular-nums}
 .kids.closed{display:none}
 #lcol{display:flex;flex-direction:column;min-height:0;border-right:1px solid var(--line)}
 #lh{display:flex;align-items:baseline;gap:10px;padding:12px 16px 10px;border-bottom:1px solid var(--line)}
 #lt{font-size:16px;font-weight:600;overflow:hidden;text-overflow:ellipsis;white-space:nowrap} #count{margin-left:auto;color:var(--mute);font-size:12px;white-space:nowrap}
 #list{flex:1;overflow:auto}
 .item{display:flex;gap:12px;padding:11px 14px 11px 13px;border-bottom:1px solid var(--line);border-left:3px solid transparent;cursor:pointer}
 .item:hover{background:var(--hover)} .item.sel{background:var(--sel);border-left-color:var(--accent)}
 .av{border-radius:50%;color:#fff;display:flex;align-items:center;justify-content:center;font-weight:600;flex:none;width:38px;height:38px;font-size:14px}
 .ib{flex:1;min-width:0}
 .l1{display:flex;gap:8px;align-items:baseline} .l1 .who{font-weight:700;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;flex:1}
 .l1 .d{color:var(--mute);font-size:12px;white-space:nowrap}
 .l2{display:flex;align-items:center;gap:6px;min-width:0;font-weight:500} .l2 .sj{overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
 .l2 .ic{color:var(--mute)} .item.sel .l2 .sj{color:var(--selfg)}
 .l3{color:var(--mute);font-size:12.5px;line-height:1.4;margin-top:2px;display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical;overflow:hidden}
 .badge{display:inline-flex;align-items:center;gap:4px;font-size:11.5px;font-weight:600;line-height:18px;padding:0 8px;border-radius:9px;background:var(--hover);color:var(--mute);white-space:nowrap;flex:none}
 .badge.acc{background:var(--acc-soft);color:var(--acc-fg)} .badge.del{background:var(--del-bg);color:var(--del-fg)} .badge.warn{background:var(--warn-bg);color:var(--warn-fg)}
 mark{background:var(--mark);color:inherit;padding:0;border-radius:2px}
 /* reading pane */
 #read{display:flex;flex-direction:column;min-width:0;min-height:0;background:var(--bg)}
 .rh{padding:18px 24px 14px;border-bottom:1px solid var(--line);background:var(--bg);max-height:55%;overflow:auto}
 .rtop{display:flex;gap:16px;align-items:flex-start} .rtop h1{flex:1;font-size:20px;line-height:1.3;font-weight:600;margin:0;overflow-wrap:anywhere}
 .btn{display:inline-flex;align-items:center;gap:7px;height:34px;padding:0 14px;border-radius:6px;background:var(--accent);color:var(--on-acc);font-weight:600;font-size:13px;text-decoration:none;white-space:nowrap;flex:none}
 .btn:hover{background:var(--acc-h)}
 .tags{display:flex;flex-wrap:wrap;gap:6px;margin-top:10px}
 .from{display:flex;gap:12px;align-items:flex-start;margin-top:14px;padding:12px;border:1px solid var(--line);border-radius:10px;background:var(--surf)}
 .from .av{width:42px;height:42px;font-size:15px}
 .meta{flex:1;min-width:0} .meta .nm{font-weight:700} .meta .ad{color:var(--mute);overflow-wrap:anywhere}
 .rc{display:flex;gap:8px;color:var(--mute);font-size:13px;margin-top:3px;cursor:pointer} .rc b{flex:none;width:34px;font-weight:600;color:var(--fg)}
 .rc span{display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical;overflow:hidden;overflow-wrap:anywhere} .rc.x span{display:block;-webkit-line-clamp:unset}
 .when{color:var(--mute);font-size:12.5px;white-space:nowrap;text-align:right;padding-top:2px}
 .atts{display:flex;flex-wrap:wrap;gap:8px;margin-top:12px}
 .att{display:flex;align-items:center;gap:9px;border:1px solid var(--line);border-radius:8px;padding:5px 12px 5px 5px;color:var(--fg);text-decoration:none;max-width:280px;background:var(--bg)}
 .att:hover{background:var(--hover);border-color:var(--mute)}
 .fi{width:32px;height:32px;border-radius:6px;display:flex;align-items:center;justify-content:center;flex:none;background:color-mix(in srgb,var(--c) 15%,transparent);color:color-mix(in srgb,var(--c) 70%,var(--fg))}
 .att .t{min-width:0;font-size:13px;line-height:1.25} .att .t span{display:block;overflow:hidden;text-overflow:ellipsis;white-space:nowrap} .att .t small{color:var(--mute);font-size:11px;font-weight:600}
 iframe{flex:1;border:0;width:100%;background:#fff;color-scheme:light} .nobody{padding:28px 24px;color:var(--mute)}
 .empty{margin:auto;padding:32px;text-align:center;color:var(--mute);max-width:320px}
 .empty .big{width:72px;height:72px;border-radius:50%;background:var(--hover);display:flex;align-items:center;justify-content:center;margin:0 auto 14px}
 .empty b{display:block;color:var(--fg);font-size:16px;margin-bottom:4px}
 #list .empty{margin:48px auto}
 /* status bar */
 footer{display:flex;gap:18px;align-items:center;padding:6px 16px;background:var(--surf);border-top:1px solid var(--line);color:var(--mute);font-size:12px}
 footer b{color:var(--fg);font-weight:600} #textState{margin-left:auto}
 @media (prefers-reduced-motion:reduce){*{transition:none!important}}
</style></head><body>
<header>
 <div class="brand"><div class="logo" id="logo"></div><div><b id="title">Backup MailSize</b><small id="mbx">Backup de emails</small></div></div>
 <div class="sbox"><span id="sico"></span>
  <input id="q" type="search" placeholder="Pesquisar remetente, destinatários, assunto, texto, anexos…" aria-label="Pesquisar emails" autofocus autocomplete="off">
  <button type="button" id="qx" aria-label="Limpar pesquisa"></button><kbd title="Atalho: tecla /">/</kbd></div>
 <div class="chips">
  <button type="button" class="chip" data-f="att" aria-pressed="false" id="cAtt">Com anexos</button>
  <button type="button" class="chip" data-f="large" aria-pressed="false">Grandes</button>
  <button type="button" class="chip" data-f="deleted" aria-pressed="false">Apagados da caixa</button>
  <button type="button" class="chip" id="advBtn" aria-expanded="false" aria-controls="adv">Filtros</button>
 </div>
</header>
<form id="adv" hidden>
 <label>De <input name="from" placeholder="nome ou endereço"></label>
 <label>Para / Cc <input name="to" placeholder="nome ou endereço"></label>
 <label>Assunto <input name="subject"></label>
 <label>Contém <input name="words" placeholder="palavras no assunto, no corpo…"></label>
 <label>Nome do anexo <input name="attachment"></label>
 <label>Desde <input name="after" type="date"></label>
 <label>Até <input name="before" type="date"></label>
 <label class="ck"><input name="has" type="checkbox"> Com anexos</label>
 <button type="submit">Pesquisar</button><button type="button" id="advClear">Limpar</button>
 <details class="help"><summary>Sintaxe de pesquisa</summary>Ou digite na caixa de pesquisa:
  <code>de:ana</code> <code>para:@gmail.com</code> <code>cc:joao</code> <code>destinatarios:maria</code> <code>assunto:contrato</code> <code>corpo:"prazo final"</code>
  <code>anexo:pdf</code> <code>pasta:enviados</code> <code>categoria:externos</code> <code>tem:anexo</code> <code>esta:apagado</code>
  <code>depois:2024-03-01</code> <code>antes:2024-06-30</code> <code>tamanho&gt;5mb</code> <code>"frase exata"</code> <code>-excluir</code>.
  Acentos e maiúsculas/minúsculas são ignorados. Os nomes em inglês (from:, to:, subject:…) também funcionam.</details>
</form>
<main><nav id="nav" role="tree" aria-label="Pastas"></nav>
 <section id="lcol"><div id="lh"><span id="lt">Todos os emails</span><span id="count"></span></div><div id="list" role="listbox" aria-label="Lista de emails"></div></section>
 <section id="read"><div class="empty" id="empty"><div class="big" id="eico"></div><b>Selecione um email para ler</b>O conteúdo aparece aqui.</div></section></main>
<footer><span><b id="sTotal"></b> emails no backup</span><span><b id="sSize"></b> no total</span><span id="sShown"></span><span id="textState"></span></footer>
<script>
const D = /*DATA*/[];
const TEXT_FILES = /*TEXT_FILES*/[];
const $ = id => document.getElementById(id);
const esc = s => String(s ?? "").replace(/[&<>"']/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
const href = p => p.split("/").map(encodeURIComponent).join("/");
const day = s => s ? new Date(s).toLocaleDateString("pt-BR", {day:"2-digit", month:"2-digit", year:"numeric"}) : "";
const full = s => s ? new Date(s).toLocaleString("pt-BR", {weekday:"short", day:"2-digit", month:"short", year:"numeric", hour:"2-digit", minute:"2-digit"}) : "";
const fsize = b => b >= 1073741824 ? (b / 1073741824).toLocaleString("pt-BR", {maximumFractionDigits: 2}) + " GB" : b >= 1048576 ? (b / 1048576).toLocaleString("pt-BR", {maximumFractionDigits: 1}) + " MB" : Math.max(1, Math.round(b / 1024)).toLocaleString("pt-BR") + " KB";
const COLORS = ["#0f6cbd","#6b4fa0","#a62d98","#b52a2e","#a8450c","#3f7405","#036a6d","#4254c6","#7d5a08","#5c2e91"];
const color = s => COLORS[[...String(s)].reduce((h, c) => (h * 31 + c.charCodeAt(0)) >>> 0, 7) % COLORS.length];
const initials = s => (String(s).replace(/[<"'(].*$/, "").trim().split(/[\s@._-]+/).filter(Boolean).slice(0, 2).map(w => w[0]).join("") || "?").toUpperCase();
// Inline SVG icons (stroke style), so the page needs no font or image files.
const IC = {mail:'<rect x="3" y="5" width="18" height="14" rx="2"/><path d="m3 7 9 6 9-6"/>',
 inbox:'<path d="M22 12h-6l-2 3h-4l-2-3H2"/><path d="M5.5 5h13l3.5 7v6a2 2 0 0 1-2 2H4a2 2 0 0 1-2-2v-6z"/>',
 send:'<path d="m22 2-7 20-4-9-9-4z"/><path d="M22 2 11 13"/>',
 trash:'<path d="M3 6h18"/><path d="M8 6V4h8v2"/><path d="m19 6-1 14H6L5 6"/>',
 cal:'<rect x="3" y="4" width="18" height="18" rx="2"/><path d="M16 2v4M8 2v4M3 10h18"/>',
 bld:'<rect x="4" y="3" width="16" height="18" rx="1"/><path d="M9 7h2M13 7h2M9 11h2M13 11h2M9 15h2M13 15h2"/>',
 globe:'<circle cx="12" cy="12" r="9"/><path d="M3 12h18M12 3a14 14 0 0 1 0 18M12 3a14 14 0 0 0 0 18"/>',
 news:'<path d="M4 4h13a1 1 0 0 1 1 1v15H6a2 2 0 0 1-2-2z"/><path d="M18 9h2v9a2 2 0 0 1-2 2M8 8h6M8 12h6M8 16h4"/>',
 users:'<circle cx="9" cy="8" r="3.5"/><path d="M2.5 20a6.5 6.5 0 0 1 13 0"/><path d="M16 4.5a3.5 3.5 0 0 1 0 7M18 14a6.5 6.5 0 0 1 3.5 6"/>',
 folder:'<path d="M3 6a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v9a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"/>',
 clip:'<path d="m21 11-9 9a5 5 0 0 1-7-7l9-9a3.5 3.5 0 0 1 5 5l-9 9a2 2 0 0 1-3-3l8-8"/>',
 search:'<circle cx="11" cy="11" r="7"/><path d="m20 20-3.5-3.5"/>',
 chev:'<path d="m9 6 6 6-6 6"/>', x:'<path d="M6 6l12 12M18 6 6 18"/>',
 ext:'<path d="M14 4h6v6M20 4l-9 9"/><path d="M18 14v5a1 1 0 0 1-1 1H5a1 1 0 0 1-1-1V7a1 1 0 0 1 1-1h5"/>',
 file:'<path d="M14 3H7a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V8z"/><path d="M14 3v5h5"/>',
 clock:'<circle cx="12" cy="12" r="9"/><path d="M12 7v5l3 2"/>', all:'<path d="M4 7h16M4 12h16M4 17h16"/>',
 sliders:'<path d="M4 6h8M18 6h2M4 12h2M12 12h8M4 18h10M20 18h0"/><circle cx="15" cy="6" r="2"/><circle cx="9" cy="12" r="2"/><circle cx="17" cy="18" r="2"/>'};
const ic = (n, s = 16) => `<svg class="ic" width="${s}" height="${s}" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${IC[n]}</svg>`;
$("logo").innerHTML = ic("mail", 18); $("sico").innerHTML = ic("search", 18); $("qx").innerHTML = ic("x", 14); $("eico").innerHTML = ic("mail", 32);
$("cAtt").insertAdjacentHTML("afterbegin", ic("clip", 14)); $("advBtn").insertAdjacentHTML("afterbegin", ic("sliders", 14));
// Case- and accent-insensitive: "relatorio" finds "Relatório".
const CAT = {"Calendar, contacts & tasks": "Calendário, contatos e tarefas", "Internal": "Internos", "External": "Externos", "Newsletters & automated": "Newsletters e automáticos", "Meetings": "Reuniões"};
const CATI = {"Calendário, contatos e tarefas": "cal", "Internos": "bld", "Externos": "globe", "Newsletters e automáticos": "news", "Reuniões": "users"};
const TAG = {"Attachments": "Anexos", "Large": "Grandes"};
const catL = c => CAT[c] || c, tagL = t => TAG[t] || t;
const norm = s => String(s ?? "").normalize("NFD").replace(/[̀-ͯ]/g, "").toLowerCase();
// File-type look for attachment chips: [match, label color]
const FT = [[/\.pdf$/i, "#d13438"], [/\.(xlsx?|xlsm|csv|ods)$/i, "#107c41"], [/\.(docx?|rtf|odt)$/i, "#185abd"], [/\.(pptx?|odp)$/i, "#c43e1c"],
            [/\.(png|jpe?g|gif|bmp|webp|svg|heic|tiff?)$/i, "#8764b8"], [/\.(zip|rar|7z|gz|tar)$/i, "#a06a00"]];
const ftype = n => ({c: (FT.find(([re]) => re.test(n)) || [0, "#5a6470"])[1], e: (/\.([a-z0-9]{1,5})$/i.exec(n) || [0, "arquivo"])[1].toUpperCase()});
const byId = new Map();
let totalSize = 0;
for (const r of D) {
  r._path = [String(r.year), catL(r.category), ...String(r.folder || "").split("/")];
  r.f = {from: norm(`${r.from_name} ${r.from}`), to: norm(r.to), cc: norm(r.cc), subject: norm(r.subject),
         body: norm(r.preview), attachment: norm((r.attachments||[]).join(" ")), folder: norm(r.folder), category: norm(`${catL(r.category)} ${r.category}`)};
  byId.set(r.id, r); totalSize += r.size || 0;
}
const allText = r => `${r.f.from} ${r.f.to} ${r.f.cc} ${r.f.subject} ${r.f.body} ${r.f.attachment} ${r.f.folder}`;

// Body text arrives in per-year files after the page is up; search widens to it as they land.
let textLeft = TEXT_FILES.length;
window.MAILSIZE_TEXT = texts => { for (const [id, t] of Object.entries(texts)) { const r = byId.get(id); if (r) r.f.body = norm(t); } };
const textState = () => $("textState").textContent = textLeft ? `Carregando o texto dos emails para a pesquisa no corpo… (${TEXT_FILES.length - textLeft}/${TEXT_FILES.length})` : "";
for (const f of TEXT_FILES) {
  const sc = document.createElement("script"); sc.src = href(f); sc.async = true;
  sc.onload = sc.onerror = () => { textLeft--; textState(); if (!textLeft && $("q").value.trim()) apply(true); };
  document.head.appendChild(sc);
}
textState();

// Query syntax (Outlook-like): words, "phrases", -exclude, field:value, has:/is:, after:/before:, size>N / size<N.
const FIELDS = {from: "from", de: "from", to: "to", para: "to", cc: "cc", recipients: "recipients", destinatarios: "recipients", subject: "subject", assunto: "subject",
                body: "body", corpo: "body", attachment: "attachment", anexo: "attachment", file: "attachment", folder: "folder",
                pasta: "folder", category: "category", categoria: "category"};
const UNITS = {b: 1, kb: 1024, mb: 1048576, gb: 1073741824};
function parse(q) {
  const terms = [], re = /(-?)(?:(\w+):)?(?:"([^"]*)"|(\S+))/g;
  for (let m; (m = re.exec(q));) {
    const neg = !!m[1], key = (m[2] || "").toLowerCase(), val = m[3] ?? m[4] ?? "";
    const sz = !key && /^(size|tamanho)([<>])(\d+(?:[.,]\d+)?)(b|kb|mb|gb)?$/i.exec(val);
    if (sz) { terms.push({kind: "size", op: sz[2], n: parseFloat(sz[3].replace(",", ".")) * UNITS[(sz[4] || "b").toLowerCase()]}); continue; }
    if (key === "has" || key === "tem") terms.push({kind: "has", v: norm(val), neg});
    else if (key === "is" || key === "esta") terms.push({kind: "is", v: norm(val), neg});
    else if (key === "after" || key === "depois" || key === "before" || key === "antes")
      terms.push({kind: key === "after" || key === "depois" ? "after" : "before", v: val});
    else if (FIELDS[key]) terms.push({kind: "field", f: FIELDS[key], v: norm(val), neg});
    else if (val) terms.push({kind: "word", v: norm(key ? `${key}:${val}` : val), neg});
  }
  return terms;
}
function test(r, t) {
  switch (t.kind) {
    case "word": return allText(r).includes(t.v) !== t.neg;
    case "field": return (t.f === "recipients" ? `${r.f.to} ${r.f.cc}` : r.f[t.f]).includes(t.v) !== t.neg;
    case "has": return (/^(attach|anexo)/.test(t.v) ? (r.attachments||[]).length > 0 : true) !== t.neg;
    case "is": return (/^(delet|exclu|apag)/.test(t.v) ? !!r.deleted : /^(large|grande)/.test(t.v) ? (r.tags||[]).includes("Large") : true) !== t.neg;
    case "after": return (r.date || "") >= t.v;
    case "before": return (r.date || "").slice(0, t.v.length) <= t.v;
    case "size": return t.op === ">" ? (r.size || 0) > t.n : (r.size || 0) < t.n;
  }
  return true;
}
let marks = [];   // plain words/phrases to highlight in the list

// ---- folder tree: Year > Category > Folder > Subfolder… (one index per mailbox)
if (D.length) { document.title = `Backup MailSize · ${D[0].mailbox}`; $("mbx").textContent = D[0].mailbox; }
$("sTotal").textContent = D.length.toLocaleString("pt-BR"); $("sSize").textContent = fsize(totalSize);
const root = {kids: new Map(), n: 0};
for (const r of D) { let n = root; n.n++; for (const p of r._path) { if (!n.kids.has(p)) n.kids.set(p, {kids: new Map(), n: 0}); n = n.kids.get(p); n.n++; } }
let scope = [];   // selected tree path prefix
// Icon per level: year > category (own icon) > folder (inbox/sent/trash by name, else generic).
function nodeIcon(k, depth) {
  if (depth === 0) return "clock"; if (depth === 1) return CATI[k] || "folder";
  const n = norm(k); return /entrada|inbox/.test(n) ? "inbox" : /enviad|sent/.test(n) ? "send" : /exclu|delet|lixo|trash/.test(n) ? "trash" : /calend/.test(n) ? "cal" : "folder";
}
function tree(node, path, depth) {
  const keys = [...node.kids.keys()].sort((a, b) => depth === 0 ? b.localeCompare(a) : a.localeCompare(b));  // years newest first
  return keys.map(k => {
    const c = node.kids.get(k), p = [...path, k], id = esc(JSON.stringify(p)), open = depth < 1;
    return `<div class="node${open && c.kids.size ? " open" : ""}" role="treeitem" tabindex="0" data-p="${id}" style="--d:${depth}"${c.kids.size ? ` aria-expanded="${open}"` : ""}>`
      + `<span class="tw">${c.kids.size ? ic("chev", 14) : ""}</span><span class="ico">${ic(nodeIcon(k, depth))}</span><span class="nm">${esc(k)}</span><span class="n">${c.n.toLocaleString("pt-BR")}</span></div>`
      + (c.kids.size ? `<div class="kids${open ? "" : " closed"}" role="group">${tree(c, p, depth + 1)}</div>` : "");
  }).join("");
}
$("nav").innerHTML = `<div class="node sel" role="treeitem" tabindex="0" data-p="[]" style="--d:0"><span class="tw"></span><span class="ico">${ic("mail")}</span><span class="nm">Todos os emails</span><span class="n">${D.length.toLocaleString("pt-BR")}</span></div>` + tree(root, [], 0);
function setOpen(el, kids, open) { kids.classList.toggle("closed", !open); el.classList.toggle("open", open); el.setAttribute("aria-expanded", open); }
function navPick(el, toggleOnly) {
  const kids = el.nextElementSibling, has = kids?.classList.contains("kids");
  if (toggleOnly) { if (has) setOpen(el, kids, kids.classList.contains("closed")); return; }
  if (has && kids.classList.contains("closed")) setOpen(el, kids, true);
  document.querySelectorAll(".node.sel").forEach(n => n.classList.remove("sel")); el.classList.add("sel");
  scope = JSON.parse(el.dataset.p); apply();
}
$("nav").addEventListener("click", e => {
  const el = e.target.closest(".node"); if (el) navPick(el, !!e.target.closest(".tw"));   // the arrow only expands/collapses
});
$("nav").addEventListener("keydown", e => {
  const el = e.target.closest(".node"); if (!el) return;
  if (e.key === "Enter" || e.key === " ") { e.preventDefault(); navPick(el); }
  else if (e.key === "ArrowRight" || e.key === "ArrowLeft") { const k = el.nextElementSibling; if (k?.classList.contains("kids")) { e.preventDefault(); setOpen(el, k, e.key === "ArrowRight"); } }
});

// ---- message list
const flags = {att: false, large: false, deleted: false};
document.querySelectorAll(".chip[data-f]").forEach(c => c.addEventListener("click", () => {
  flags[c.dataset.f] = !flags[c.dataset.f]; c.classList.toggle("on"); c.setAttribute("aria-pressed", flags[c.dataset.f]); apply();
}));
let hits = [], shown = 0, cur = -1;
const PAGE = 200;
const N = n => n.toLocaleString("pt-BR");
function empty(icon, title, sub) { return `<div class="empty"><div class="big">${ic(icon, 32)}</div><b>${title}</b>${sub}</div>`; }
function apply(keep) {
  const terms = parse($("q").value), prev = hits[cur];
  marks = terms.filter(t => !t.neg && (t.kind === "word" || (t.kind === "field" && t.f === "subject")) && t.v.length > 1).map(t => t.v);
  hits = D.filter(r => scope.every((p, i) => r._path[i] === p)
    && (!flags.att || (r.tags||[]).includes("Attachments")) && (!flags.large || (r.tags||[]).includes("Large"))
    && (!flags.deleted || r.deleted) && terms.every(t => test(r, t)));
  hits.sort((a, b) => (b.date || "").localeCompare(a.date || ""));
  $("qx").classList.toggle("on", !!$("q").value);
  $("lt").textContent = scope.length ? scope[scope.length - 1] : "Todos os emails"; $("lt").title = scope.join(" › ");
  $("count").textContent = `${N(hits.length)} de ${N(D.length)} emails`;
  $("sShown").innerHTML = `Exibindo <b>${N(hits.length)}</b> emails · <b>${fsize(hits.reduce((s, r) => s + (r.size || 0), 0))}</b>`;
  $("list").innerHTML = ""; shown = 0; cur = -1; more();
  if (keep === true && prev && hits.includes(prev)) return select(hits.indexOf(prev));
  if (hits.length) select(0);
  else {
    $("list").innerHTML = empty("search", "Nenhum email encontrado", "Revise a pesquisa ou remova alguns filtros.");
    $("read").innerHTML = empty("mail", "Nenhum email encontrado", "Nada corresponde aos critérios atuais.");
  }
}
function hl(s) {
  let out = esc(s);
  if (!marks.length) return out;
  const n = norm(s);
  // Map matches found in the accent-free text back onto the original string (NFD keeps base-letter positions
  // only for single-codepoint chars, so fall back to no highlight when lengths differ).
  if (n.length !== String(s).length) return out;
  const spans = [];
  for (const m of marks) for (let i = n.indexOf(m); i >= 0; i = n.indexOf(m, i + m.length)) spans.push([i, i + m.length]);
  if (!spans.length) return out;
  spans.sort((a, b) => a[0] - b[0]);
  let res = "", at = 0;
  for (const [a, b] of spans) { if (a < at) continue; res += esc(String(s).slice(at, a)) + "<mark>" + esc(String(s).slice(a, b)) + "</mark>"; at = b; }
  return res + esc(String(s).slice(at));
}
function more() {
  $("list").insertAdjacentHTML("beforeend", hits.slice(shown, shown + PAGE).map((r, i) => { const who = r.from_name || r.from || "?"; return `<div class="item" role="option" data-i="${shown + i}">
    <div class="av" style="background:${color(who)}">${esc(initials(who))}</div><div class="ib">
    <div class="l1"><span class="who">${hl(r.from_name || r.from || "(remetente desconhecido)")}</span><span class="d">${day(r.date)}</span></div>
    <div class="l2">${(r.attachments||[]).length ? ic("clip", 13) : ""}<span class="sj">${hl(r.subject || "(sem assunto)")}</span>${r.deleted ? '<span class="badge del">apagado</span>' : ""}</div>
    <div class="l3">${hl(r.preview || "")}</div></div></div>`; }).join(""));
  shown += PAGE;
}
$("list").addEventListener("scroll", e => { const l = e.target; if (l.scrollTop + l.clientHeight > l.scrollHeight - 300 && shown < hits.length) more(); });
$("list").addEventListener("click", e => { const it = e.target.closest(".item"); if (it) select(+it.dataset.i); });

// ---- reading pane
// The email body is in its own view file. No allow-scripts: nothing in an email can run, and the view file's
// CSP also blocks scripts and remote loads. allow-same-origin is needed: some browsers leave an opaque-origin
// (fully sandboxed) frame blank.
function select(i) {
  if (i < 0 || i >= hits.length) return;
  while (i >= shown) more();
  const old = document.querySelector(".item.sel"); old?.classList.remove("sel"); old?.removeAttribute("aria-selected");
  const el = document.querySelector(`.item[data-i="${i}"]`); el.classList.add("sel"); el.setAttribute("aria-selected", "true"); el.scrollIntoView({block: "nearest"});
  cur = i; const r = hits[i], who = r.from_name || r.from || "?";
  const msg = href(r.file);
  $("read").innerHTML = `<div class="rh">
    <div class="rtop"><h1>${esc(r.subject || "(sem assunto)")}</h1>
      <a class="btn" href="${esc(msg)}" title="Abre o arquivo .msg no Outlook">${ic("ext", 15)}Abrir no Outlook</a></div>
    <div class="tags"><span class="badge acc">${esc(catL(r.category))}</span>${(r.tags||[]).map(t => `<span class="badge${t === "Large" ? " warn" : ""}">${esc(tagL(t))}</span>`).join("")}
      <span class="badge">${ic("folder", 12)}${esc(r.folder)}</span>${r.size ? `<span class="badge">${esc(fsize(r.size))}</span>` : ""}${r.deleted ? '<span class="badge del">apagado da caixa de correio</span>' : ""}</div>
    <div class="from"><div class="av" style="background:${color(who)}">${esc(initials(who))}</div>
      <div class="meta"><div><span class="nm">${esc(r.from_name || r.from)}</span> ${r.from && r.from_name ? `<span class="ad">&lt;${esc(r.from)}&gt;</span>` : ""}</div>
        ${r.to ? `<div class="rc" title="Clique para expandir"><b>Para</b><span>${esc(r.to)}</span></div>` : ""}${r.cc ? `<div class="rc" title="Clique para expandir"><b>Cc</b><span>${esc(r.cc)}</span></div>` : ""}</div>
      <div class="when">${esc(full(r.date))}</div></div>
    ${(r.attachments||[]).length ? `<div class="atts">${r.attachments.map(a => { const t = ftype(a); return `<a class="att" href="${esc(msg)}" title="Os anexos ficam dentro do .msg: abre no Outlook"><span class="fi" style="--c:${t.c}">${ic("file", 18)}</span><span class="t"><span>${esc(a)}</span><small>${esc(t.e)}</small></span></a>`; }).join("")}</div>` : ""}
  </div>` + (r.view
    ? `<iframe sandbox="allow-same-origin allow-popups allow-popups-to-escape-sandbox" referrerpolicy="no-referrer" src="${esc(href(r.view))}" title="Conteúdo do email"></iframe>`
    : `<div class="nobody">Sem visualização para este email. Use “Abrir no Outlook”.</div>`);
}
$("read").addEventListener("click", e => { const rc = e.target.closest(".rc"); if (rc) rc.classList.toggle("x"); });
document.addEventListener("keydown", e => {
  if (e.target === $("q")) {
    if (e.key === "ArrowDown") { e.preventDefault(); $("q").blur(); select(cur + 1); }
    else if (e.key === "Escape" && $("q").value) { $("q").value = ""; apply(); }
    return;
  }
  if (e.ctrlKey || e.metaKey || e.altKey || /^(INPUT|TEXTAREA|SELECT)$/.test(e.target.tagName)) return;   // don't hijack typing in the Filtros form
  if (e.key === "ArrowDown" || e.key === "j") { e.preventDefault(); select(cur + 1); }
  if (e.key === "ArrowUp" || e.key === "k") { e.preventDefault(); select(cur - 1); }
  if (e.key === "/") { e.preventDefault(); $("q").focus(); }
});
let t; $("q").addEventListener("input", () => { $("qx").classList.toggle("on", !!$("q").value); clearTimeout(t); t = setTimeout(apply, 150); });
$("qx").addEventListener("click", () => { $("q").value = ""; apply(); $("q").focus(); });
$("advBtn").addEventListener("click", () => { $("adv").hidden = !$("adv").hidden; $("advBtn").setAttribute("aria-expanded", !$("adv").hidden); });
const quote = v => /\s/.test(v) ? `"${v.replace(/"/g, "")}"` : v;
$("adv").addEventListener("submit", e => {
  e.preventDefault();
  const f = new FormData(e.target), q = [];
  for (const [k, op] of [["from", "from"], ["to", "recipients"], ["subject", "subject"], ["attachment", "attachment"]])
    if (f.get(k).trim()) q.push(`${op}:${quote(f.get(k).trim())}`);
  if (f.get("words").trim()) q.push(f.get("words").trim());
  if (f.get("after")) q.push(`after:${f.get("after")}`);
  if (f.get("before")) q.push(`before:${f.get("before")}`);
  if (f.get("has")) q.push("has:attachment");
  $("q").value = q.join(" "); apply();
});
$("advClear").addEventListener("click", () => { $("adv").reset(); $("q").value = ""; apply(); });
apply();
</script></body></html>
"""
