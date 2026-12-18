// Local file:// previews cannot fetch JSON. Hosted pages read the JSON directly.
const fs = require('node:fs');
const path = require('node:path');
const data = require('../LED/data/prices_indoor.json');
fs.writeFileSync(path.join(__dirname, '../LED/data/prices_indoor.local.js'),
  '// Generated from prices_indoor.json by node scripts/build-indoor-prices.cjs\n' +
  'globalThis.indoorPreview = ' + JSON.stringify(data) + ';\n');
