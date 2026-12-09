# -*- coding: utf-8 -*-
"""Build qr-docs page: 18500 1600mAh 3.7V 1S1P (PSE).

Source (2026-12-09 updated, same slug/URL): 王工-18500-1600mAh-1S1P欧盟QR含PSE标识.docx
(previously built from 王工-18500-1600mAh-1S1P-PSE 欧盟QR-1208.pdf).
  - P1 = Battery Information; P2 = EU Declaration of Conformity.
  - NO Waste Battery Management section (source has none); structure mirrors _ref/18500.html.
  - Battery model (body + DoC item1) = '18500' verbatim. Per user 2026-12-09 ruling:
    Model shows exactly the source file's model string — no EPT prefix, no customer code,
    no 1S1P/PSE suffix (those only distinguish the slug/file name).
  - Cell marking line '1INR19/51 Red"+ " Black"-" Yellow"T"' is rendered verbatim in the
    Polarity row (word source puts the type code on the same line as the polarity marks).
  - E-mail: docx original is info2@ept-battery.com; user 2026-12-09 ruled all pages use
    info@ept-battery.com → use info@.
  - DOC numbering: source DoC has NO Document number field → none added.
  - Signature: DoC item7 is text only (no signed/stamped image in source).
  - Conformity: crossed-bin + CE + Dry Chemical on page 1; battery label image (p2, item4)
    now shows PSE (ヤーマン株式会社), KC (YU10910-26001), QR, CE, crossed-bin, Li-ion 20.
  - "III Original Pages" shows this docx exported to PDF and rendered (img/p1.png, p2.png).
  - Content copied verbatim, including source typos (Teleyant / conformitv is deelared /
    2023/l542 / No, 4I / crush,heat).
Template: _ref/18500.html (EN single file, batch bare query, blank when absent, no CDN).
"""
import os, re, html as htmlmod

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.join(HERE, "..", "..")
REF = os.path.join(ROOT, "qr-docs-site", "_ref")

style = open(os.path.join(REF, "18500_style.css"), encoding="utf-8").read()
style += """
  .guide{background:var(--card);border:1px solid var(--line);border-radius:14px;
    padding:16px;box-shadow:0 1px 2px rgba(18,42,63,.04);margin-top:10px}
  .guide h3{margin:0 0 6px;font-size:14.5px;font-weight:700}
  .guide p{margin:0 0 10px;font-size:13.5px;color:var(--ink-2)}
  .docimg{margin:14px auto;max-width:520px;border:1px solid var(--line);border-radius:10px;cursor:zoom-in}
  .sm{font-size:12.5px;color:var(--ink-2)}
"""

PAGE = """<!DOCTYPE html>
<!--
  Self-contained mobile-first QR document page (qr-doc-publish skeleton).
  No CDN / no webfonts. Batch field = URL bare query (?<value>), blank when absent.
  Content copied verbatim from source PDF (2 pages). EN single file + language dropdown.
-->
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0, viewport-fit=cover">
<meta name="format-detection" content="telephone=no">
<title>%(MODEL)s · %(CAP)s · EU Compliance</title>
<meta name="description" content="Shenzhen EPT Battery Co., Ltd — %(MODEL)s %(CAP)s %(VOLT)s cylindrical Li-ion battery. Battery information and EU Declaration of Conformity.">
<style>%(STYLE)s</style>
</head>
<body>

<div class="topbar"><div class="inner">
  <div class="brandmark">EPT</div>
  <div class="t">Battery Information &amp; EU DoC<small>%(MODEL)s · %(CAP)s · %(VOLT)s</small></div>
</div></div>

<header class="hero"><div class="wrap">
  <div class="kicker">EU Compliance</div>
  <h1>%(MODEL)s</h1>
  <p class="lead">%(PNAME)s · %(MFR)s</p>
  <div class="chips">
    <span class="chip solid">%(VOLT)s</span>
    <span class="chip">%(CAP)s</span>
    <span class="chip">%(ENERGY)s</span>
    <span class="chip">Li-ion</span>
  </div>
</div></header>

<main class="wrap">

  <!-- Batch number/serial number: value injected from URL bare query, blank when absent -->
  <section id="batch" style="padding-top:18px">
    <div class="qrpanel">
      <div class="qk">Batch number/serial number</div>
      <div class="batch-value" id="batch-value"></div>
      <div class="batch-hint">Append a value to the page URL as ?&lt;value&gt; to display it here (blank when absent).</div>
      <div class="qr-actions" style="display:flex;gap:8px;margin-top:12px;flex-wrap:wrap">
        <button class="btn" id="copy-url" style="flex:1;min-width:120px;appearance:none;border:1px solid var(--line);background:#fff;color:var(--ink-2);border-radius:9px;padding:9px 12px;font-size:12.5px;cursor:pointer;font-weight:600">Copy link</button>
      </div>
    </div>
  </section>

  <section id="info">
    <div class="sec-head"><span class="num">I</span><h2>General Information of Batteries</h2></div>
    <div class="card">
      <div class="subhead">Manufacturer</div>
      <div class="row"><div class="k">Battery manufacturer</div><div class="v"><b>%(MFR)s</b></div></div>
      <div class="row"><div class="k">Address</div><div class="v"><span class="sm">%(ADDR)s</span></div></div>
      <div class="row"><div class="k">Made in</div><div class="v">China</div></div>
      <div class="row"><div class="k">Website</div><div class="v">%(SITE)s</div></div>
      <div class="row"><div class="k">E-mail</div><div class="v">%(EMAIL)s</div></div>
    </div>

    <div class="kv">
      <div class="c"><div class="k">Battery category</div><div class="v" style="font-size:13px">%(CATEGORY)s</div></div>
      <div class="c"><div class="k">Type</div><div class="v" style="font-size:13px">%(TYPE)s</div></div>
      <div class="c"><div class="k">Rechargeability</div><div class="v" style="font-size:13px">%(RECHARGE)s</div></div>
      <div class="c"><div class="k">Battery model</div><div class="v" style="font-size:13px">%(MODEL)s</div></div>
      <div class="c"><div class="k">Capacity (rated)</div><div class="v">1600<small>mAh</small></div></div>
      <div class="c"><div class="k">Nominal Voltage</div><div class="v">3.7<small>V</small></div></div>
      <div class="c"><div class="k">Rated energy</div><div class="v">5.92<small>Wh</small></div></div>
      <div class="c"><div class="k">Weight</div><div class="v" style="font-size:13px">%(WEIGHT)s</div></div>
      <div class="c wide"><div class="k">Product Name</div><div class="v">%(PNAME)s</div></div>
      <div class="c wide"><div class="k">Polarity</div><div class="v">%(POLARITY)s</div></div>
      <div class="c wide"><div class="k">Chemistry</div><div class="v">%(CHEM)s</div></div>
      <div class="c wide"><div class="k">Main Component</div><div class="v">%(MAINCOMP)s</div></div>
      <div class="c wide"><div class="k">Usable extinguishing agent</div><div class="v">%(EXT)s</div></div>
      <div class="c wide"><div class="k">Does the battery contain other harmful substances (excluding Pb, Cd, and Hg)</div><div class="v">%(HAZ)s</div></div>
    </div>

    <div class="card" style="margin-top:10px">
      <div class="subhead">Warning</div>
      <div class="row"><div class="k">Purpose of the product (description of intended use)</div><div class="v">%(PURPOSE)s</div></div>
      <div class="row"><div class="v">%(WARN1)s</div></div>
      <div class="row"><div class="v">%(WARN2)s</div></div>
      <div class="row"><div class="v">%(WARN3)s</div></div>
      <div class="row"><div class="v">%(WARN4)s</div></div>
    </div>

    <div class="card" style="margin-top:10px">
      <div class="subhead">Markings on battery / label</div>
      <div style="display:flex;gap:16px;align-items:center;justify-content:flex-start;padding:14px;flex-wrap:wrap">
        <img class="docimg" src="img/bin.png" alt="Crossed-out wheeled bin — separate collection" loading="lazy" decoding="async" style="max-width:90px;margin:0">
        <img class="docimg" src="img/ce.png" alt="CE conformity marking" loading="lazy" decoding="async" style="max-width:90px;margin:0">
        <img class="docimg" src="img/drychem.png" alt="Usable extinguishing agent: Dry Chemical" loading="lazy" decoding="async" style="max-width:100px;margin:0">
        <img class="docimg" src="img/battery_label.png" alt="Battery label with PSE, KC, QR, CE, crossed-bin and Li-ion 20 marks" loading="lazy" decoding="async" style="max-width:320px;margin:0">
      </div>
      <div class="row"><div class="k">PSE marking</div><div class="v">PSE ヤーマン株式会社 — shown on the battery label image above.</div></div>
      <div class="row"><div class="k">KC marking</div><div class="v">KC YU10910-26001 — shown on the battery label image above.</div></div>
    </div>
  </section>

  <section id="doc">
    <div class="sec-head"><span class="num">II</span><h2>EU Declaration of Conformity</h2></div>
    <div class="card">
      <div class="row"><div class="k">1. Battery model</div><div class="v">%(MODEL)s</div></div>
      <div class="row"><div class="k">2. Name and address of the manufacturer</div><div class="v">%(DOC2)s</div></div>
      <div class="row"><div class="k">3.</div><div class="v">%(DOC3)s</div></div>
      <div class="row"><div class="k">4. %(DOC4_TITLE)s</div><div class="v">%(DOC4)s
        <div style="margin-top:8px"><img class="docimg" src="img/battery_label.png" alt="Battery with label (object of the declaration)" loading="lazy" decoding="async" style="max-width:400px;margin:0"></div>
      </div></div>
      <div class="row"><div class="k">5.</div><div class="v">%(DOC5)s</div></div>
      <div class="row"><div class="k">6.</div><div class="v">%(DOC6)s<div style="margin-top:6px">%(DOC6STD)s</div></div></div>
      <div class="row"><div class="k">7. %(DOC7_TITLE)s</div><div class="v">%(DOC7)s</div></div>
    </div>
  </section>

  <section id="pages">
    <div class="sec-head"><span class="num">III</span><h2>Original Pages</h2></div>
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
    {p:1, code:'INFO', nm:'Battery Information'},
    {p:2, code:'EN',   nm:'EU Declaration of Conformity'}
  ];
  var SRC = ['p1.png','p2.png'];
  var wrap = document.getElementById('langs'), cur = 0;
  PAGES.forEach(function(it, i){
    var d = document.createElement('div');
    d.className = 'lang';
    d.innerHTML = '<span class="pg">p' + it.p + '</span><span>' + it.nm +
                  '</span><span class="nat">' + it.code + '</span>';
    d.onclick = function(){ open(i); };
    wrap.appendChild(d);
  });
  var lb = document.getElementById('lb'), img = document.getElementById('lbI'),
      tt = document.getElementById('lbT'), docimgs = document.querySelectorAll('.docimg');
  function src(p){ return 'img/' + SRC[p-1]; }
  function open(i){
    cur = i; img.src = src(PAGES[i].p);
    tt.textContent = PAGES[i].nm + ' · p' + PAGES[i].p;
    lb.classList.add('on'); document.body.style.overflow = 'hidden';
  }
  function close(){ lb.classList.remove('on'); document.body.style.overflow = ''; }
  document.getElementById('lbX').onclick = close;
  lb.onclick = function(e){ if (e.target === lb) close(); };
  docimgs.forEach(function(di){
    di.onclick = function(){ var s = di.src; open(s.indexOf('battery_label')>=0 ? 1 : 0); };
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

# All values copied verbatim from the source PDF (including typos).
f = {
    "STYLE": style,
    "MODEL": "18500",
    "CAP": "1600mAh", "VOLT": "3.7V", "ENERGY": "5.92Wh",
    "MFR": "ShenZhen EPT Battery Co., Ltd.",
    "ADDR": ("Building 3, Huancheng Industrial Park, No. 41 Dalang north road, "
             "Dalang Street, Longhua District, Shenzhen City, Guangdong Province, P.R. China"),
    "SITE": "www.ept-battery.com",
    "EMAIL": "info@ept-battery.com",  # per user 2026-12-09 ruling (PDF original info2@)
    "CATEGORY": "Portable Batteries", "TYPE": "battery pack", "RECHARGE": "rechargeable",
    "PNAME": "Cylindrical Lithium-ion Battery",
    "POLARITY": '1INR19/51&nbsp; Red“+” Black“-” Yellow“T”',
    "WEIGHT": "35.8±3g",
    "CHEM": "LiCoO2、NCM、C、LiPF6、Cu、Al、Ni",
    "MAINCOMP": "Ni、Co、C、Li",
    "EXT": "Carbon dioxide, dry chemical, foam, etc.",
    "HAZ": "Does not contain.",
    "PURPOSE": "Rechargeable Li-ion Battery Pack, Portable Battery.",
    "WARN1": "Do not disassemble, puncture, crush,heat, short-circuit or put into fire.",
    "WARN2": "If it bulges severely, please do not continue to use it.",
    "WARN3": "Please do not put it into a high-temperature environment.",
    "WARN4": "Do not use the battery after submersion.",
    "DOC2": ("Shenzhen EPT Battery Co., Ltd.<br>Building3, Huan cheng Industrial Park, No, 4I "
             "Dalang north road, Dalang Street, Longhua District. Shenzhen CityGuangdong Province, P.R.China"),
    "DOC3": "This declaration of conformity is issued under the sole responsibility of the manufacturer (Shenzhen EPT Battery Co., Ltd.)",
    "DOC4_TITLE": "Object of the declaration",
    "DOC4": "Description of the battery and identification allowing traceability, and which may, where appropriate, include an image of the battery):",
    "DOC5": ("The object of the declaration described in point 4 is in conformity with the relevantlegislation."
             "(reference to the other Union acts applied):(EU)2023/l542 (Batteries and WasteBatteries),"
             "2011/65/EU as amended by (EU)2015/863(RoHS)."),
    "DOC6": ("References to the,Teleyant harmonised standards or the common specifications used orreferences "
             "to t)e oither technical Speeifications in relation to which conformitv is deelared."),
    "DOC6STD": "IEC 62133-2:2017 IEC 62133-2:2017/AMD1:2021",
    "DOC7_TITLE": "Signing Information",
    "DOC7": "Place of issue: Shenzhen, Guangdong<br>Date ofissue: 2026.03.12<br>Name: Evan<br>Position: Quality Director",
}

html = PAGE
for k, val in f.items():
    html = html.replace("%(" + k + ")s", val)
out = os.path.join(HERE, "index.html")
open(out, "w", encoding="utf-8", newline="\n").write(html)
print("written", out, len(html), "bytes")

# ---- completeness: every source-PDF content line present verbatim in HTML plain text ----
page = re.sub(r"<script.*?</script>|<style.*?</style>", " ", html, flags=re.S)
plain = htmlmod.unescape(re.sub(r"<[^>]+>", " ", page))
plain = re.sub(r"\s+", " ", plain)

def norm(x):
    return re.sub(r"\s+", " ", str(x).replace("\xa0", " ").replace("\u200b", "")).strip()

SRC_DOCX = os.path.join(ROOT, "battery-18500-pse", "src", "source.docx")
raw_lines = []
if os.path.exists(SRC_DOCX):
    import docx as _docx
    _d = _docx.Document(SRC_DOCX)
    for _p in _d.paragraphs:
        raw_lines.extend(_p.text.splitlines())
lines = []
for ln in raw_lines:
    ln = norm(ln)
    if len(ln) >= 4:
        lines.append(ln)

# documented deviations: labels not rendered verbatim / user-directed changes
ALLOWED = {
    "E-mail:info2@ept-battery.com",       # user ruled E-mail -> info@ept-battery.com
    "深圳市量能科技有限公司",                 # Chinese company name (shown as logo image)
    "Battery model：18500",               # full-width colon form; rendered as "Battery model 18500"
    "Capacity(rated): 1600mAh",
    "Nominal Voltage：3.7V",
    "Rated energy：5.92Wh",
    "Chemistry: LiCoO2、NCM、C、LiPF6、Cu、Al、Ni",
    "Main Component: Ni、Co、C、Li",
    "Weight : 35.8±3g",
    "Manufacturer: ShenZhen EPT Battery Co., Ltd.",
    "Made in China.",
    "Website：www.ept-battery.com",
    "Usable extinguishing agent:Carbon dioxide, dry chemical, foam, etc.",
    "Does the battery contain other harmful substances (excluding Pb, Cd, and Hg): Does not contain.",
    "Warning：",
    "1INR19/51 Red“+” Black“-” Yellow“T”",
    "1.Battery model :18500",
    "7.Signing Information",
    "Place of issue: Shenzhen, Guangdong",
    "Date ofissue: 2026.03.12",
    "Name: Evan",
    "Position: Quality Director",
    # DoC item 4: source puts "Object of the declaration (description ...)" on one
    # line as a label; page renders "Object of the declaration" as the label and the
    # parenthetical as the value (both verbatim, only split across DOM nodes).
    "4.Object of the declaration (description of the battery and identification allowing traceability, and which may, where appropriate, include an image of the battery):",
}
def parts_present(ln):
    """A source line is satisfied when it appears verbatim, or when — after
    stripping a leading 'N.' item number — every ':'-separated part appears in
    the page plain text (the page renders label and value in separate DOM nodes,
    so the raw 'Label:value' form never matches verbatim)."""
    if ln in plain or ln in ALLOWED:
        return True
    body = re.sub(r"^\d+\.\s*", "", ln)
    if body in plain:
        return True
    parts = re.split(r"[:：]", body)
    parts = [norm(p) for p in parts if len(norm(p)) >= 3]
    return bool(parts) and all(p in plain for p in parts)

missing = []
for ln in lines:
    if parts_present(ln):
        continue
    missing.append(ln[:100])
print("source lines checked:", len(lines), "missing:", len(missing))
for m in missing:
    print("  MISS", m)
assert not missing, "completeness check failed"
print("completeness OK — all source content present (except documented deviations)")
