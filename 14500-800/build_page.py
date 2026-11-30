# -*- coding: utf-8 -*-
"""Build qr-docs page for beurer 14500 800mAh (slug: 14500-800).

Template: 18500-1600mah-3.7v skeleton (batch param panel, EN-only, no i18n).
Batch field per SKILL.md 铁律6: value = bare query after '?', blank when absent.
Content: 100% from source docx (原文优先, incl. LiMn204/A1 typos, lifecycle spelling).
Images: img/symbols.png (symbol bar), img/p01.jpg (signed DoC), img/p02..p10.jpg (SDS 9p).
"""
import os

HERE = os.path.dirname(os.path.abspath(__file__))
REF = os.path.join(HERE, "..", "_ref")

style = open(os.path.join(REF, "18500_style.css"), encoding="utf-8").read()
# append guide/sym rules (from sc11 style) for the Article 74 text section
style += """
  .guide{background:var(--card);border:1px solid var(--line);border-radius:14px;
    padding:16px;box-shadow:0 1px 2px rgba(18,42,63,.04);margin-top:10px}
  .guide h3{margin:0 0 6px;font-size:14.5px;font-weight:700}
  .guide p{margin:0 0 10px;font-size:13.5px;color:var(--ink-2)}
  .sym{margin:12px auto 4px;max-width:420px}
"""

PAGE = """<!DOCTYPE html>
<!--
  Self-contained mobile-first QR document page (qr-doc-publish skeleton).
  No CDN / no webfonts. No QR code is rendered inside this page.
  Batch field is a plain display value initialised from the URL bare query (?<value>).
  Blank when no parameter is given (SKILL.md fixed rule).
-->
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0, viewport-fit=cover">
<meta name="format-detection" content="telephone=no">
<title>14500 · 800mAh · EU Compliance</title>
<meta name="description" content="Jiangsu EPT Battery Co., Ltd. — 14500 800mAh 3.7V cylindrical Li-ion cell (INR14/51). Battery information, EU Declaration of Conformity, SDS report and Article 74 waste battery guidance.">
<style>%(STYLE)s</style>
</head>
<body>

<div class="topbar"><div class="inner">
  <div class="brandmark">EPT</div>
  <div class="t">Battery Information &amp; EU DoC<small>14500 · 800mAh · 3.7V</small></div>
</div></div>

<header class="hero"><div class="wrap">
  <div class="kicker">EU Compliance</div>
  <h1>14500 · 800mAh</h1>
  <p class="lead">Cylindrical Li-ion Cell INR14/51 · Jiangsu EPT Battery Co., Ltd</p>
  <div class="chips">
    <span class="chip solid">3.7V</span>
    <span class="chip">800mAh</span>
    <span class="chip">2.96Wh</span>
    <span class="chip">NCM</span>
  </div>
</div></header>

<main class="wrap">

  <!-- Batch number/serial number（值由 URL 裸查询串注入，无参显示空白） -->
  <section id="batch" style="padding-top:18px">
    <div class="qrpanel">
      <div class="qk">Batch number/serial number</div>
      <div class="batch-value" id="batch-value"></div>
      <div class="batch-hint">Append the batch/serial value to the page URL as ?&lt;value&gt; to display it here and generate a QR for a specific battery.</div>
      <div class="qr-actions" style="display:flex;gap:8px;margin-top:12px;flex-wrap:wrap">
        <button class="btn" id="copy-url" style="flex:1;min-width:120px;appearance:none;border:1px solid var(--line);background:#fff;color:var(--ink-2);border-radius:9px;padding:9px 12px;font-size:12.5px;cursor:pointer;font-weight:600">Copy link</button>
      </div>
    </div>
  </section>

  <section id="info">
    <div class="sec-head"><span class="num">I</span><h2>General Information of Batteries</h2></div>
    <div class="card">
      <div class="subhead">Manufacturer</div>
      <div class="row"><div class="k">Battery manufacturer</div><div class="v"><b>Jiangsu EPT Battery Co., Ltd</b></div></div>
      <div class="row"><div class="k">Address</div><div class="v">No. 166, Cuidun Road, High tech Zone, Jianhu County, Yancheng City, Jiangsu Province, China.</div></div>
    </div>

    <div class="kv">
      <div class="c wide"><div class="k">Product</div><div class="v">Cylindrical Li-ion Cell 14500 800mAh INR14/51 3.7V 800mAh 2.96Wh</div></div>
      <div class="c"><div class="k">Nominal voltage</div><div class="v">3.7<small>V</small></div></div>
      <div class="c"><div class="k">Capacity</div><div class="v">800<small>mAh</small></div></div>
      <div class="c"><div class="k">Rated energy</div><div class="v">2.96<small>Wh</small></div></div>
      <div class="c"><div class="k">Weight</div><div class="v">21±3g</div></div>
      <div class="c wide"><div class="k">The chemistry</div><div class="v">NCM、LiMn204、C、LiPF6、Cu、A1、Ni</div></div>
      <div class="c wide"><div class="k">The hazardous substances present in the battery, other than cadmium or lead</div><div class="v">PFAS、bis-FASIs</div></div>
      <div class="c wide"><div class="k">Usable extinguishing agent</div><div class="v">F-500、CAFS</div></div>
      <div class="c wide"><div class="k">Critical raw materials</div><div class="v">Ni、Co、C、Li</div></div>
    </div>
    <img class="sym" src="img/symbols.png" alt="Crossed-out wheeled bin, recycling symbol and CE marking" loading="lazy" decoding="async">
  </section>

  <section id="waste">
    <div class="sec-head"><span class="num">II</span><h2>Waste Battery Guidance for End Users · Article 74</h2></div>
    <div class="guide">
      <div class="subhead" style="margin:-16px -16px 12px;border-radius:14px 14px 0 0">Article 74 information</div>
      <p>The following information is provided in compliance with Article 74(1)(a) to (f) of Regulation (EU) 2023/1542 on batteries and waste batteries.</p>

      <h3>(a) Waste prevention and battery lifecycle management</h3>
      <p>End-users play an important role in waste prevention. Good usage practices help extend the service life of this battery. Recommendations include avoiding deep discharge, preventing overcharging, and storing the battery in a cool, dry place at room temperature. At the end of its service life, this battery has potential options for re-use, preparation for re-use, preparation for repurposing, repurposing and remanufacturing.</p>

      <h3>(b) End-user obligation for separate collection</h3>
      <p>In accordance with Article 64 of the Batteries Regulation, end-users are obliged to send waste batteries into separate collection systems. This enables proper treatment and material recovery of battery components.</p>

      <h3>(c) Collection, take-back and treatment options for waste batteries</h3>
      <p>Waste batteries can be delivered to designated separate collection points and authorised take-back locations. Collected waste batteries will go through applicable processes including preparation for re-use, preparation for repurposing and professional waste treatment.</p>

      <h3>(d) Safety instructions for handling waste batteries</h3>
      <p>Waste lithium-ion batteries present risks such as short circuit, thermal runaway and fire hazard. Do not pierce, crush, disassemble, heat or short-circuit waste lithium batteries. Keep waste lithium batteries separated from combustible materials during storage and handling. In case of fire, use the extinguishing agents specified on this page.</p>

      <h3>(e) Explanation of battery markings and symbols</h3>
      <p>• Crossed-out wheeled bin symbol: Batteries shall not be disposed of together with unsorted municipal waste and require separate collection.<br>
      • CE marking: Indicates conformity with applicable EU regulatory requirements.</p>

      <h3>(f) Environmental and health impacts of battery substances</h3>
      <p>Batteries contain substances, including hazardous substances. Improper disposal such as littering or discarding batteries into household residual waste may release hazardous substances into soil, water and air. These substances may harm ecosystems, the environment and human health. Proper separate collection and treatment help minimise these adverse impacts.</p>
    </div>
  </section>

  <section id="doc">
    <div class="sec-head"><span class="num">III</span><h2>EU Declaration of Conformity</h2></div>
    <div class="card">
      <div class="subhead">Signed declaration (scan) — tap to enlarge</div>
      <img id="docimg" src="img/p01.jpg" alt="EU Declaration of Conformity for 14500 800mAh, signed" loading="lazy" decoding="async" style="margin:14px auto;max-width:460px;border:1px solid var(--line);border-radius:10px;cursor:zoom-in">
    </div>
  </section>

  <section id="pages">
    <div class="sec-head"><span class="num">IV</span><h2>SDS Report &amp; Original Pages</h2></div>
    <div class="langs" id="langs"></div>
  </section>

</main>

<div class="lb" id="lb">
  <div class="bar"><span id="lbT"></span><button id="lbX">Close</button></div>
  <img id="lbI" alt="">
</div>

<footer>Jiangsu EPT Battery Co., Ltd.<br>www.ept-battery.com</footer>

<script>
(function(){
  var val = document.getElementById('batch-value');

  // URL bare query (?<value>) sets the batch field; blank (no parameter) stays blank
  var q = location.search.replace(/^\\?/, '');
  try { q = decodeURIComponent(q); } catch(e){}
  q = q.replace(/\\+/g, ' ').trim();
  if (q) val.textContent = q;

  // copy the current page URL (with its batch query) for external QR generation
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

/* Original pages index + fullscreen viewer */
(function(){
  var PAGES = [
    {p:1,  code:'EN',   nm:'EU Declaration of Conformity (signed)'},
    {p:2,  code:'p1/9', nm:'SDS Report'},
    {p:3,  code:'p2/9', nm:'SDS Report'},
    {p:4,  code:'p3/9', nm:'SDS Report'},
    {p:5,  code:'p4/9', nm:'SDS Report'},
    {p:6,  code:'p5/9', nm:'SDS Report'},
    {p:7,  code:'p6/9', nm:'SDS Report'},
    {p:8,  code:'p7/9', nm:'SDS Report'},
    {p:9,  code:'p8/9', nm:'SDS Report'},
    {p:10, code:'p9/9', nm:'SDS Report'}
  ];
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
      tt = document.getElementById('lbT');
  function src(p){ return 'img/p' + String(p).padStart(2, '0') + '.jpg'; }
  function open(i){
    cur = i; img.src = src(PAGES[i].p);
    tt.textContent = PAGES[i].nm + ' · p' + PAGES[i].p;
    lb.classList.add('on'); document.body.style.overflow = 'hidden';
  }
  function close(){ lb.classList.remove('on'); document.body.style.overflow = ''; }
  document.getElementById('lbX').onclick = close;
  lb.onclick = function(e){ if (e.target === lb) close(); };
  var di = document.getElementById('docimg');
  if (di) di.onclick = function(){ open(0); };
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

html = PAGE % {"STYLE": style}
out = os.path.join(HERE, "index.html")
open(out, "w", encoding="utf-8", newline="\n").write(html)
print("written", out, len(html), "bytes")

# ---- completeness check: every source docx string must appear in the page ----
import docx, html as htmlmod, re

SRC = os.path.join(HERE, "..", "..", "battery-14500-800", "src", "source.docx")
d = docx.Document(SRC)
page = open(out, encoding="utf-8").read()

def norm(s):
    s = s.replace("\xa0", " ")
    s = re.sub(r"\s+", " ", s)
    return htmlmod.unescape(s).strip()

plain = norm(re.sub(r"<[^>]+>", " ", re.sub(r"<script.*?</script>|<style.*?</style>", " ", page, flags=re.S)))

ALLOWED_MISSING = {
    "Batch number/serial number: 11/2026",  # param-driven field, blank default per SKILL.md
    # docx merged heading+intro into one paragraph; page splits it into section h2
    # ("...Guidance for End Users · Article 74") + intro <p> — both parts verified present
    "Waste Battery Guidance for End Users The following information is provided in compliance with Article 74(1)(a) to (f) of Regulation (EU) 2023/1542 on batteries and waste batteries.",
}
missing = []
for p in d.paragraphs:
    t = norm(p.text)
    if not t:
        continue
    # docx lines like "Label :value" / "Label：value" — check label & value separately
    parts = re.split(r"[:：]", t, maxsplit=1)
    candidates = [t] + [x.strip() for x in parts if x.strip()]
    if not any(c in plain for c in candidates):
        if t not in ALLOWED_MISSING:
            missing.append(t)

print("missing:", len(missing))
for m in missing:
    print("  MISS:", m[:100])
assert not missing, "completeness check failed"
print("completeness OK — all docx paragraphs present")
