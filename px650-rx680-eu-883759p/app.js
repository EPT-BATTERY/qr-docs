(function () {
  'use strict';
  var STORE_KEY = 'ept-qr-docs-lang';
  var currentLang = 'en';
  function t(key) {
    var dict = window.I18N[currentLang] || window.I18N.en;
    return dict[key] !== undefined ? dict[key] : (window.I18N.en[key] || key);
  }
  function render() {
    document.documentElement.lang = currentLang === 'zh' ? 'zh-CN' : currentLang;
    document.title = 'EPT · PX650/RX680 EU · ' + t('siteTitle');
    document.querySelectorAll('[data-i18n]').forEach(function (el) {
      el.textContent = t(el.getAttribute('data-i18n'));
    });
    var select = document.getElementById('langSelect');
    if (select) select.value = currentLang;
  }
  function remember(code) {
    try { window.localStorage.setItem(STORE_KEY, code); } catch (e) {}
    try {
      var url = new URL(window.location.href);
      url.searchParams.set('lang', code);
      window.history.replaceState({}, '', url.toString());
    } catch (e) {}
  }
  function initialLanguage() {
    var fromUrl = new URLSearchParams(window.location.search).get('lang');
    if (fromUrl && window.I18N[fromUrl]) return fromUrl;
    var saved = null;
    try { saved = window.localStorage.getItem(STORE_KEY); } catch (e) {}
    return saved && window.I18N[saved] ? saved : 'en';
  }
  var select = document.getElementById('langSelect');
  window.LANGS.forEach(function (lang) {
    var option = document.createElement('option');
    option.value = lang.code;
    option.textContent = lang.native + ' — ' + lang.en;
    select.appendChild(option);
  });
  select.addEventListener('change', function () {
    if (!window.I18N[select.value]) return;
    currentLang = select.value;
    remember(currentLang);
    render();
  });
  currentLang = initialLanguage();
  render();
})();
