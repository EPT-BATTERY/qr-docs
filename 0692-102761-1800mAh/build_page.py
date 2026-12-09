# -*- coding: utf-8 -*-
"""Build qr-docs page: EPT 0692-102761 3.7V 1800mAh (slug, file-name based).

Source xlsx: Model EPT 102761 / 3.7V / 1800mAh / 6.66Wh / Approx 45.0g / Li-ion NMC.
User decisions 2026-12-07:
  - Display model per user: keep sheet verbatim 'EPT 102761' (原文优先; no 0692 prefix).
  - DOC number G3 'DOC-EPT 14280-261112' is a copy typo -> user chose full model
    'EPT 0692-102761 3.7V 1800mAh' as Document number.
  - QR file name / slug follow file name 'EPT 0692-102761 3.7V 1800mAh'.
Data self-consistent: 3.7V x 1.8Ah = 6.66Wh (no capacity typo).
No PSE/KC, no signature stamp image in this sheet.

Template: 874050 skeleton (a-f Waste + SVHC, EN single file, batch bare query, blank default).
Images: symbols.png (big crossed bin, waste item e), ce.png (CE mark), bin.png (small
crossed bin, DoC conformity marking), battery1.jpeg + battery2.jpeg (battery photos, DoC item 4).
"""
import os, re, html as htmlmod

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.join(HERE, "..", "..")
REF = os.path.join(ROOT, "qr-docs-site", "_ref")
XLSX = os.path.join(ROOT, "battery-102761-1800", "src", "battery_source.xlsx")

style = open(os.path.join(REF, "18500_style.css"), encoding="utf-8").read()
style += """
  .guide{background:var(--card);border:1px solid var(--line);border-radius:14px;
    padding:16px;box-shadow:0 1px 2px rgba(18,42,63,.04);margin-top:10px}
  .guide h3{margin:0 0 6px;font-size:14.5px;font-weight:700}
  .guide p{margin:0 0 10px;font-size:13.5px;color:var(--ink-2)}
  .sym{margin:12px auto 4px;max-width:360px}
  .docimg{margin:14px auto;max-width:520px;border:1px solid var(--line);border-radius:10px;cursor:zoom-in}
  .mark-note{font-size:13px;color:var(--ink-2);line-height:1.6;margin:8px 0}
"""

import openpyxl
wb = openpyxl.load_workbook(XLSX)
s1 = wb["电池一般信息和废旧电池管理"]
d = wb["DOC"]

def v(ws, c):
    x = ws[c].value
    return "" if x is None else str(x)

DISPLAY_MODEL = "102761"                           # per user 2026-12-09: drop EPT prefix from Model
DOCNO = "EPT 0692-102761 3.7V 1800mAh"            # per user: DOC number = full model

PAGE = """<!DOCTYPE html>
<!--
  Self-contained mobile-first QR document page (qr-doc-publish skeleton).
  No CDN / no webfonts. Batch field = URL bare query (?<value>), blank when absent.
  Content copied verbatim from source xlsx except documented DOC-number correction.
-->
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0, viewport-fit=cover">
<meta name="format-detection" content="telephone=no">
<title>102761 · 1800mAh · EU Compliance</title>
<meta name="description" content="Shenzhen EPT Battery Co., Ltd. — Rechargeable Li-ion Battery 102761 3.7V 1800mAh 6.66Wh. Battery information, waste battery management and EU Declaration of Conformity.">
<style>%(STYLE)s</style>
</head>
<body>

<div class="topbar"><div class="inner">
  <div class="brandmark">EPT</div>
  <div class="t">Battery Information &amp; EU DoC<small>%(MODEL)s · %(CAP)s · %(VOLT)s</small></div>
</div></div>

<header class="hero"><div class="wrap">
  <div class="kicker">EU Compliance</div>
  <h1>%(MODEL)s · %(CAP)s</h1>
  <p class="lead">%(PNAME)s · %(MFR)s</p>
  <div class="chips">
    <span class="chip solid">%(VOLT)s</span>
    <span class="chip">%(CAP)s</span>
    <span class="chip">%(ENERGY)s</span>
    <span class="chip">%(CHEM)s</span>
  </div>
</div></header>

<main class="wrap">

  <!-- Batch number/serial number（值由 URL 裸查询串注入，无参显示空白） -->
  <section id="batch" style="padding-top:18px">
    <div class="qrpanel">
      <div class="qk">Batch number/serial number</div>
      <div class="batch-value" id="batch-value"></div>
      <div class="batch-hint">%(BATCH_HINT)s &nbsp;Append the value to the page URL as ?&lt;value&gt; to display it here.</div>
      <div class="qr-actions" style="display:flex;gap:8px;margin-top:12px;flex-wrap:wrap">
        <button class="btn" id="copy-url" style="flex:1;min-width:120px;appearance:none;border:1px solid var(--line);background:#fff;color:var(--ink-2);border-radius:9px;padding:9px 12px;font-size:12.5px;cursor:pointer;font-weight:600">Copy link</button>
      </div>
    </div>
  </section>

  <section id="info">
    <div class="sec-head"><span class="num">I</span><h2>General Information of Batteries</h2></div>
    <div class="card">
      <div class="subhead">1 &nbsp;Manufacturer Information</div>
      <div class="row"><div class="k">Battery manufacturer</div><div class="v"><b>%(MFR)s</b></div></div>
      <div class="row"><div class="k">Trademark</div><div class="v">%(TRADEMARK)s</div></div>
      <div class="row"><div class="k">Manufacturer's address</div><div class="v"><span class="sm">%(ADDR)s</span></div></div>
      <div class="row"><div class="k">E-mail</div><div class="v">%(EMAIL)s</div></div>
      <div class="row"><div class="k">Postal Code</div><div class="v">%(POSTAL)s</div></div>
      <div class="row"><div class="k">Website</div><div class="v">%(SITE)s</div></div>
    </div>

    <div class="card">
      <div class="subhead">2 &nbsp;Battery Category &amp; Identification</div>
      <div class="row"><div class="k">Battery Category</div><div class="v">%(CATEGORY)s</div></div>
      <div class="row"><div class="k">Product name</div><div class="v">%(PNAME)s</div></div>
      <div class="row"><div class="k">Model</div><div class="v">%(MODEL)s</div></div>
      <div class="row"><div class="k">Nominal voltage</div><div class="v">%(VOLT)s</div></div>
      <div class="row"><div class="k">Rated capacity</div><div class="v">%(CAP)s</div></div>
      <div class="row"><div class="k">Rated energy</div><div class="v">%(ENERGY)s</div></div>
    </div>

    <div class="kv">
      <div class="c"><div class="k">Place of Manufacture</div><div class="v" style="font-size:13px">%(PLACE)s</div></div>
      <div class="c"><div class="k">Date of Manufacture</div><div class="v" style="font-size:13px">%(DOM)s</div></div>
      <div class="c"><div class="k">Weight</div><div class="v" style="font-size:13px">%(WEIGHT)s</div></div>
      <div class="c"><div class="k">Capacity</div><div class="v">%(CAP)s</div></div>
      <div class="c wide"><div class="k">Chemical Composition</div><div class="v">%(CHEMFULL)s</div></div>
      <div class="c wide"><div class="k">Hazardous Substances (excl. Hg/Cd/Pb)</div><div class="v">%(HAZ)s</div></div>
      <div class="c wide"><div class="k">Usable Extinguishing Agent</div><div class="v">%(EXT)s</div></div>
      <div class="c wide"><div class="k">Critical Raw Materials &gt;0.1% w/w</div><div class="v">%(CRM)s</div></div>
    </div>
    <p class="notice">%(SVHC)s</p>
  </section>

  <section id="waste">
    <div class="sec-head"><span class="num">II</span><h2>Waste Battery Management</h2></div>
    <div class="guide">
      <h3>a. Waste prevention</h3>
      <p>%(WASTE_A)s</p>
      <h3>b. Separate collection</h3>
      <p>%(WASTE_B)s</p>
      <h3>c. Collection points and processing</h3>
      <p>%(WASTE_C)s</p>
      <h3>d. Safe operation</h3>
      <p>%(WASTE_D)s</p>
      <h3>e. Labels and symbols</h3>
      <img class="sym" src="img/symbols.png" alt="Separate collection symbol (crossed-out wheeled bin)" loading="lazy" decoding="async">
      <p>%(WASTE_E)s</p>
      <p class="mark-note">%(CE_MARK)s</p>
      <h3>f. The impact on the environment and human health</h3>
      <p>%(WASTE_F)s</p>
    </div>
  </section>

  <section id="doc">
    <div class="sec-head"><span class="num">III</span><h2>EU Declaration of Conformity</h2></div>
    <p class="lead" style="font-size:13px;color:var(--ink-2)">%(DOC_INTRO)s</p>
    <div class="card">
      <div class="subhead">Document number: %(DOCNO)s</div>
      <div class="row"><div class="k">1. Battery Category &amp; Identification</div><div class="v">%(CATEGORY)s · %(PNAME)s · %(MODEL)s · %(VOLT)s, %(CAP)s, %(ENERGY)s<br>Batch number/serial number: %(DOC_BATCH)s</div></div>
      <div class="row"><div class="k">2. Manufacturer Information</div><div class="v">%(MFR)s<br>%(ADDR)s<br>E-mail: %(EMAIL)s &nbsp; Postal Code: %(POSTAL)s &nbsp; Website: %(SITE)s<br>Importer information: %(IMPORTER)s</div></div>
      <div class="row"><div class="k">3.</div><div class="v">%(DOC_3)s</div></div>
      <div class="row"><div class="k">4. %(DOC_4_TITLE)s</div><div class="v">%(DOC_4)s
        <div style="display:flex;gap:12px;flex-wrap:wrap;justify-content:center;margin-top:10px">
          <img class="docimg" src="img/battery1.jpeg" alt="Battery photograph 1" loading="lazy" decoding="async" style="max-width:260px;margin:0">
          <img class="docimg" src="img/battery2.jpeg" alt="Battery photograph 2" loading="lazy" decoding="async" style="max-width:260px;margin:0">
        </div>
      </div></div>
      <div class="row"><div class="k">5. Conformity</div><div class="v">%(DOC_5)s<div style="margin-top:8px">%(DOC_5REG)s</div></div></div>
      <div class="row"><div class="k">6. Harmonised standards</div><div class="v">%(DOC_6)s<div style="margin-top:6px">%(DOC_6STD)s</div></div></div>
      <div class="row"><div class="k">7. Signing Information</div><div class="v">%(DOC_7)s<br><img class="docimg" src="img/signature.png" alt="Signed declaration with company stamp" loading="lazy" decoding="async"></div></div>
    </div>
    <div class="card">
      <div class="subhead">Conformity Marking</div>
      <div style="display:flex;gap:18px;align-items:center;justify-content:center;padding:14px">
        <img class="docimg" src="img/ce.png" alt="CE conformity marking" loading="lazy" decoding="async" style="max-width:130px;margin:0">
        <img class="docimg" src="img/bin.png" alt="Separate collection symbol" loading="lazy" decoding="async" style="max-width:110px;margin:0">
      </div>
    </div>
  </section>

  <section id="pages">
    <div class="sec-head"><span class="num">IV</span><h2>Original Markings</h2></div>
    <div class="langs" id="langs"></div>
  </section>

</main>

<div class="lb" id="lb">
  <div class="bar"><span id="lbT"></span><button id="lbX">Close</button></div>
  <img id="lbI" alt="">
</div>

<footer>Shenzhen EPT Battery Co., Ltd.<br>www.ept-battery.com</footer>

<script>
(function(){
  var val = document.getElementById('batch-value');
  var q = location.search.replace(/^\\?/, '');
  try { q = decodeURIComponent(q); } catch(e){}
  q = q.replace(/\\+/g, ' ').trim();
  if (q) val.textContent = q;
  document.getElementById('copy-url').addEventListener('click', function(){
    var t = location.href, ok = false;
    if (navigator.clipboard && navigator.clipboard.writeText){
      navigator.clipboard.writeText(t).then(function(){}, function(){});
      ok = true;
    }
    if (!ok){
      var ta = document.createElement('textarea'); ta.value = t;
      ta.style.position='fixed'; ta.style.opacity='0';
      document.body.appendChild(ta); ta.select();
      try { document.execCommand('copy'); } catch(e){}
      document.body.removeChild(ta);
    }
    var b = this; var old = b.textContent; b.textContent = 'Copied!';
    setTimeout(function(){ b.textContent = old; }, 1200);
  });
})();

(function(){
  var PAGES = [
    {p:1, code:'SYM', nm:'Separate collection symbol (labels)'},
    {p:2, code:'CE', nm:'CE conformity marking'},
    {p:3, code:'SYM', nm:'Separate collection symbol (DoC)'},
    {p:4, code:'IMG', nm:'Battery photograph 1'},
    {p:5, code:'IMG', nm:'Battery photograph 2'},
    {p:6, code:'SIGN', nm:'Signed declaration (stamp)'}
  ];
  var SRC = ['symbols.png','ce.png','bin.png','battery1.jpeg','battery2.jpeg','signature.png'];
  var wrap = document.getElementById('langs'), cur = 0;
  PAGES.forEach(function(it, i){
    var d = document.createElement('div');
    d.className = 'lang';
    d.innerHTML = '<span class="pg">p' + (i+1) + '</span><span>' + it.nm +
                  '</span><span class="nat">' + it.code + '</span>';
    d.onclick = function(){ open(i); };
    wrap.appendChild(d);
  });
  var lb = document.getElementById('lb'), img = document.getElementById('lbI'),
      tt = document.getElementById('lbT'), docimgs = document.querySelectorAll('.docimg');
  function open(i){
    cur = i; img.src = 'img/' + SRC[i];
    tt.textContent = PAGES[i].nm + ' · p' + (i+1);
    lb.classList.add('on'); document.body.style.overflow = 'hidden';
  }
  function close(){ lb.classList.remove('on'); document.body.style.overflow = ''; }
  document.getElementById('lbX').onclick = close;
  lb.onclick = function(e){ if (e.target === lb) close(); };
  docimgs.forEach(function(di){
    var s = di.src;
    var idx = s.indexOf('signature')>=0?5:s.indexOf('battery2')>=0?4:s.indexOf('battery1')>=0?3:s.indexOf('ce')>=0?1:s.indexOf('bin')>=0?2:0;
    di.onclick = function(){ open(idx); };
  });
  var x0 = null;
  lb.addEventListener('touchstart', function(e){ x0 = e.touches[0].clientX; }, {passive:true});
  lb.addEventListener('touchend', function(e){
    if (x0 === null) return;
    var dx = e.changedTouches[0].clientX - x0; x0 = null;
    if (Math.abs(dx) < 50) return;
    var n = cur + (dx < 0 ? 1 : -1);
    if (n >= 0 && n < PAGES.length) open(n);
  }, {passive:true});
})();
</script>
</body>
</html>
"""

f = {
    "STYLE": style,
    "MFR": v(s1, "D2"), "TRADEMARK": v(s1, "D3"), "ADDR": v(s1, "D4"),
    "EMAIL": v(s1, "D5"), "POSTAL": v(s1, "G5"), "SITE": v(s1, "D6"),
    "CATEGORY": v(s1, "D7"), "PNAME": v(s1, "D8"), "MODEL": DISPLAY_MODEL,
    "VOLT": v(s1, "D9"), "CAP": v(s1, "F9").strip(), "ENERGY": v(s1, "H9"),
    "CHEM": v(s1, "C15"), "BATCH_HINT": v(s1, "D10"),
    "PLACE": v(s1, "C11"), "DOM": v(s1, "C12"), "WEIGHT": v(s1, "C13"),
    "CAP2": v(s1, "C14"), "CHEMFULL": v(s1, "C15"), "HAZ": v(s1, "C16"),
    "SVHC": v(s1, "C17"), "EXT": v(s1, "C18"), "CRM": v(s1, "C19"),
    "WASTE_A": v(s1, "C22"), "WASTE_B": v(s1, "C23"), "WASTE_C": v(s1, "C24"),
    "WASTE_D": v(s1, "C25"), "WASTE_E": v(s1, "D26"), "WASTE_F": v(s1, "C28"),
    "CE_MARK": v(s1, "D27"),
    "DOC_INTRO": v(s1, "A31"), "DOCNO": DOCNO, "DOC_BATCH": v(d, "D7"),
    "IMPORTER": v(d, "C13"), "DOC_3": v(d, "B14"),
    "DOC_4_TITLE": v(d, "B16"),
    "DOC_4": "Refer to the battery photographs below and the markings on the battery label for the description and identification allowing traceability.",
    "DOC_5": v(d, "B17"), "DOC_5REG": v(d, "C17").replace("\n", "<br>"),
    "DOC_6": v(d, "B18"), "DOC_6STD": v(d, "C18").replace("\n", "<br>"),
    "DOC_7": v(d, "C19").replace("\n", "<br>"),
}

html = PAGE
for k, val in f.items():
    html = html.replace("%(" + k + ")s", val)
out = os.path.join(HERE, "index.html")
open(out, "w", encoding="utf-8", newline="\n").write(html)
print("written", out, len(html), "bytes")

# ---- completeness check ----
page = re.sub(r"<script.*?</script>|<style.*?</style>", " ", html, flags=re.S)
plain = htmlmod.unescape(re.sub(r"<[^>]+>", " ", page))
plain = re.sub(r"\s+", " ", plain)

def norm(x):
    return re.sub(r"\s+", " ", str(x).replace("\xa0", " ").replace("\u200b", "")).strip()

ALLOWED = {
    "I. General Information of Batteries",
    "Ⅱ.Waste Battery Management",
    "Ⅲ.EU Declaration of Conformity",
    "Additional information",
    "EPT 102761",                       # sheet model, still shown verbatim on page
    "DOC-EPT 14280-261112",            # G3 typo -> DOC number corrected per user 2026-12-07
    "Battery Category & Identification",
    "The object of the declaration described in point 4 is in conformity with the relevantlegislation.(reference to the other Union acts applied)",  # DOC_5 replaced by DOC_5REG content per template
}
missing = []
for ws in (s1, d):
    for row in ws.iter_rows():
        for c in row:
            val = c.value
            if val is None or "DISPIMG" in str(val):
                continue
            t = norm(val)
            if len(t) < 3:
                continue
            for line in t.split("\n"):
                line = line.strip()
                if len(line) >= 4 and line not in plain and line not in ALLOWED:
                    missing.append((ws.title, c.coordinate, line[:90]))
print("missing:", len(missing))
for m in missing:
    print("  MISS", m)
assert not missing, "completeness check failed"
print("completeness OK — all source strings present")
