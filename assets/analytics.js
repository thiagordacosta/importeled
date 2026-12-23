(() => {
  'use strict';
  const id = 'G-JFTBFQFYG2';
  const key = 'importeled.ga4.consent';
  const settings = document.getElementById('analytics-settings');
  let started = false;
  let allowed = false;

  function readChoice() {
    try { return localStorage.getItem(key); } catch { return null; }
  }

  function start(storage) {
    if (started || !['importeled.club', 'www.importeled.club'].includes(location.hostname)) return;
    started = true;
    window['ga-disable-' + id] = false;
    window.dataLayer = window.dataLayer || [];
    function gtag() { window.dataLayer.push(arguments); }
    window.gtag = gtag;
    gtag('consent', 'default', {
      analytics_storage: storage, ad_storage: 'denied',
      ad_user_data: 'denied', ad_personalization: 'denied'
    });
    gtag('js', new Date());
    gtag('config', id, {
      page_location: location.origin + location.pathname,
      page_referrer: document.referrer ? new URL(document.referrer).origin : '',
      allow_google_signals: false,
      allow_ad_personalization_signals: false
    });
    const script = document.createElement('script');
    script.async = true;
    script.src = 'https://www.googletagmanager.com/gtag/js?id=' + id;
    document.head.append(script);
  }

  function stop() {
    window['ga-disable-' + id] = true;
    if (started) window.gtag('consent', 'update', { analytics_storage: 'denied' });
    for (const name of ['_ga', '_ga_' + id.slice(2)]) {
      for (const domain of ['', '; Domain=importeled.club']) {
        document.cookie = name + '=; Max-Age=0; Path=/' + domain;
      }
    }
  }

  function apply(choice) {
    // Uma recusa explícita impede a coleta. Sem escolha, o GA4 não usa cookies.
    allowed = choice !== 'denied';
    const storage = choice === 'granted' ? 'granted' : 'denied';
    if (!allowed) stop();
    else if (!started) start(storage);
    else {
      window['ga-disable-' + id] = false;
      window.gtag('consent', 'update', { analytics_storage: storage });
    }
    if (settings) settings.textContent = allowed ? 'Desativar Google Analytics' : 'Ativar Google Analytics sem cookies';
  }

  if (settings) {
    settings.hidden = false;
    settings.onclick = () => {
      const choice = allowed ? 'denied' : 'cookieless';
      try { localStorage.setItem(key, choice); } catch { /* Só nesta página. */ }
      apply(choice);
    };
  }
  window.addEventListener('storage', event => {
    if (event.key === key || event.key === null) apply(event.newValue);
  });
  apply(readChoice());
})();
