// O navegador bloqueia fetch de JSON em file://. Gere a cópia local após editar prices.json.
const fs = require('node:fs');
const path = require('node:path');
const prices = require('../LED/data/prices.json');
fs.writeFileSync(path.join(__dirname, '../LED/data/prices.local.js'),
  '// Generated from prices.json by node scripts/build-novo-prices.cjs\n' +
  'globalThis.novoPrices = ' + JSON.stringify(prices) + ';\n');
