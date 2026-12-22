(() => {
  'use strict';
  const id = 'G-JFTBFQFYG2';
  const key = 'importeled.ga4.consent';
  const settings = document.getElementById('analytics-settings');
  const policy = new URL('../politica-privacidade.html#analytics', document.currentScript.src);
  let started = false;
  let allowed = false;

  function readChoice() {
    try { return localStorage.getItem(key); } catch { return null; }
  }

  function start() {
    if (started || !['importeled.club', 'www.importeled.club'].includes(location.hostname)) return;
    started = true;
    window['ga-disable-' + id] = false;
    window.dataLayer = window.dataLayer || [];
    function gtag() { window.dataLayer.push(arguments); }
    window.gtag = gtag;
    gtag('consent', 'default', {
      analytics_storage: 'granted', ad_storage: 'denied',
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

  const box = document.createElement('section');
  box.id = 'ga-choice';
  box.setAttribute('aria-label', 'Preferências do Google Analytics');
  box.innerHTML = `
    <div>Podemos usar cookies do Google Analytics para entender como você usa o site?
      <a href="${policy.href}">Política de privacidade</a>
    </div>
    <div><button type="button" value="denied">Recusar</button>
    <button type="button" value="granted">Aceitar</button></div>`;
  const style = document.createElement('style');
  style.textContent = `
    #ga-choice{position:fixed;z-index:10000;bottom:14px;left:50%;transform:translateX(-50%);
      box-sizing:border-box;width:min(730px,94vw);display:flex;align-items:center;gap:14px;
      padding:16px;background:#fff;color:#101c34;border:1px solid #dee5ef;border-radius:12px;
      box-shadow:0 4px 28px #101c3426;font:14px/1.5 system-ui,sans-serif}
    #ga-choice a{color:#155bea;text-decoration:underline}
    #ga-choice div:last-child{display:flex;gap:10px}
    #ga-choice button,#analytics-settings{cursor:pointer;border:1px solid #155bea;border-radius:7px;
      padding:10px 16px;font:600 14px system-ui;color:#155bea;background:white;min-height:42px}
    #ga-choice button:hover,#analytics-settings:hover{background:#edf4ff}
    @media(max-width:620px){#ga-choice{flex-direction:column;align-items:stretch}#ga-choice button{flex:1}}`;
  document.head.append(style);

  function apply(choice) {
    allowed = choice === 'granted';
    box.remove();
    if (choice === 'granted') {
      if (started) {
        window['ga-disable-' + id] = false;
        window.gtag('consent', 'update', { analytics_storage: 'granted' });
      } else start();
    } else if (choice === 'denied') stop();
    else document.body.append(box);
    if (settings) settings.textContent = choice === 'granted' ? 'Desativar Google Analytics' : 'Ativar Google Analytics';
  }

  function choose(choice) {
    try { localStorage.setItem(key, choice); } catch { /* Só nesta página. */ }
    apply(choice);
  }

  for (const button of box.querySelectorAll('button')) {
    button.onclick = () => choose(button.value);
  }
  if (settings) {
    settings.hidden = false;
    settings.onclick = () => choose(allowed ? 'denied' : 'granted');
  }
  window.addEventListener('storage', event => {
    if (event.key === key || event.key === null) {
      if (!event.newValue && started) stop();
      apply(event.newValue);
    }
  });
  apply(readChoice());
})();
