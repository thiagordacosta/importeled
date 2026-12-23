const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');
const path = require('node:path');
const read = file => fs.readFileSync(path.resolve(__dirname, '..', file), 'utf8');
const source = read('assets/analytics.js');
const id = 'G-JFTBFQFYG2';

function visit(choice, host = 'importeled.club') {
  const scripts = [];
  const settings = {};
  const window = { addEventListener(type, fn) { this[type] = fn; } };
  const location = new URL('https://' + host + '/LED/novo.html?email=example#private');
  const document = {
    referrer: 'https://example.org/test?phone=123',
    getElementById: () => settings,
    createElement: tag => { assert.equal(tag, 'script'); return {}; },
    head: { append(el) { if (el.src) scripts.push(el.src); } },
    body: { append() { assert.fail('Unexpected banner'); } }
  };
  const localStorage = { getItem: () => choice, setItem(key, value) { choice = value; } };
  vm.runInNewContext(source, { document, window, location, localStorage, URL });
  return { window, scripts, settings, localStorage };
}

test('One shared GA script per page, skipping the redirect', () => {
  for (const file of ['index.html','politica-privacidade.html','LED/novo.html','LED/calc.html','LED/crowd.html']) {
    const html = read(file);
    const matches = [...html.matchAll(/<script defer src="([^"]*analytics\.js)"/g)];
    assert.equal(matches.length, 1);
    assert.equal(path.join(path.dirname(file), matches[0][1]), 'assets/analytics.js');
  }
  assert.doesNotMatch(read('LED/index.html'), /analytics\.js/);
});

test('New visitors get cookieless measurement without a banner', () => {
  const page = visit();
  assert.equal(page.scripts.length, 1);
  assert.equal(page.window.dataLayer[0][2].analytics_storage, 'denied');
  assert.equal(page.localStorage.getItem(), undefined);
  assert.equal(visit(undefined, 'localhost').scripts.length, 0);
});

test('Refusal prevents loading GA4 until the visitor re-enables it', () => {
  const page = visit('denied');
  assert.equal(page.scripts.length, 0);
  page.settings.onclick();
  assert.equal(page.scripts.length, 1);
  assert.equal(page.window.dataLayer[0][2].analytics_storage, 'denied');
  assert.equal(visit(page.localStorage.getItem()).window.dataLayer[0][2].analytics_storage, 'denied');
});

test('Previous opt-in is respected and can be revoked across tabs', () => {
  const page = visit('granted');
  assert.equal(page.window.dataLayer[0][2].analytics_storage, 'granted');
  assert.deepEqual(page.scripts, ['https://www.googletagmanager.com/gtag/js?id=' + id]);
  const queue = page.window.dataLayer;
  assert.equal(queue[0][2].ad_storage, 'denied');
  assert.equal(queue[2][0], 'config');
  assert.equal(queue[2][1], id);
  assert.equal(queue[2][2].page_location, 'https://importeled.club/LED/novo.html');
  assert.equal(queue[2][2].page_referrer, 'https://example.org');
  assert.equal(visit(page.localStorage.getItem()).scripts.length, 1);
  page.settings.onclick();
  assert.equal(page.window['ga-disable-' + id], true);
  assert.equal(visit(page.localStorage.getItem()).scripts.length, 0);
  page.settings.onclick();
  assert.equal(page.window['ga-disable-' + id], false);
  assert.equal(page.scripts.length, 1);
  page.window.storage({key:'importeled.ga4.consent', newValue:'denied'});
  assert.equal(page.window['ga-disable-' + id], true);
});
