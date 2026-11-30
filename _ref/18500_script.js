
(function(){
  var DEFAULT_BATCH = "EPT-188-185000-004-YYMMDD-000001";
  var val = document.getElementById('batch-value');

  // URL bare query (?<value>) sets the batch field; blank falls back to preset default
  var q = location.search.replace(/^\?/, '');
  try { q = decodeURIComponent(q); } catch(e){}
  q = q.replace(/\+/g, ' ').trim();
  val.textContent = q || DEFAULT_BATCH;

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
    {p:1, code:'INFO', nm:'Battery Information'},
    {p:2, code:'EN',   nm:'EU Declaration of Conformity'}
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
