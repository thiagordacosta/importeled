// Local file:// previews cannot fetch JSON. Hosted pages read the JSON directly.
const fs = require('node:fs');
const path = require('node:path');
for (const environment of ['indoor', 'outdoor']) {
  const base = 'prices_' + environment;
  const data = require('../LED/data/' + base + '.json');
  fs.writeFileSync(path.join(__dirname, '../LED/data/' + base + '.local.js'),
    '// Generated from ' + base + '.json by node scripts/build-indoor-prices.cjs\n' +
    'globalThis.' + environment + 'Preview = ' + JSON.stringify(data) + ';\n');
}
