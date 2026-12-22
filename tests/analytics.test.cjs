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
  const buttons = [{ value: 'denied' }, { value: 'granted' }];
  const box = { setAttribute() {}, querySelectorAll: () => buttons, remove() { this.visible = false; } };
  const window = { addEventListener(type, fn) { this[type] = fn; } };
  const location = new URL('https://' + host + '/LED/novo.html?email=example#private');
  const document = {
    currentScript: { src: location.origin + '/assets/analytics.js' },
    referrer: 'https://example.org/test?phone=123',
    getElementById: () => settings,
    createElement: tag => tag === 'section' ? box : {},
    head: { append(el) { if (el.src) scripts.push(el.src); } },
    body: { append(el) { el.visible = true; } }
  };
  const localStorage = { getItem: () => choice, setItem(key, value) { choice = value; } };
  vm.runInNewContext(source, { document, window, location, localStorage, URL });
  return { window, scripts, settings, buttons, box, localStorage };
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

test('No tag before consent, after refusal or on development hosts', () => {
  const page = visit();
  assert.equal(page.box.visible, true);
  assert.equal(page.scripts.length, 0);
  page.buttons[0].onclick();
  assert.equal(page.box.visible, false);
  assert.equal(page.scripts.length, 0);
  assert.equal(visit(page.localStorage.getItem()).scripts.length, 0);
  assert.equal(visit('granted', 'localhost').scripts.length, 0);
});

test('Opt-in loads one GA4 config with sanitized URLs and no advertising consent', () => {
  const page = visit();
  page.buttons[1].onclick();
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
