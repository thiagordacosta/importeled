const test = require('node:test');
const assert = require('node:assert/strict');
const {calculate} = require('../LED/import-cost.js');

test('reproduz o estudo v3 com o FOB sem arredondamento de Impostos!C16', () => {
  const result = calculate(6185.9088, 15.0528);
  const expected = {
    goods: 36757.74, customsValue: 37376.46, expenses: 7531.96, customsExpenses: 4059.98,
    ii: 4036.66, ipi: 6211.97, pis: 784.91, cofins: 3606.83, icms: 11485.61,
    afrmm: 53.36, siscomex: 154.23, taxesAndFees: 26333.56,
    total: 70623.26, perM2: 4691.70
  };
  for (const [key, value] of Object.entries(expected)) {
    assert.equal(Number(result[key].toFixed(2)), value, key);
  }
  assert.equal((result.nationalizationRate * 100).toFixed(2), '92.13');
});

test('rateia as despesas uma vez por pedido e reduz o custo unitário para áreas maiores', () => {
  const small = calculate(451 * 10, 10);
  const large = calculate(451 * 50, 50);
  assert.equal(small.expenses, large.expenses);
  assert.ok(small.perM2 > large.perM2);
  assert.ok(large.total > small.total);
});

test('frete, transporte nacional e armazenagem afetam bases diferentes', () => {
  const base = calculate(5000, 12);
  const delivery = calculate(5000, 12, {deliveryBrl: 2100});
  assert.equal(delivery.taxesAndFees, base.taxesAndFees);
  assert.equal(delivery.total - base.total, 100);
  const storage = calculate(5000, 12, {storageBrl: 1837});
  assert.equal(storage.customsValue, base.customsValue);
  assert.ok(Math.abs(storage.total - base.total - 100 / 0.83) < 1e-8);
  const freight = calculate(5000, 12, {freightUsd: 100});
  assert.ok(freight.afrmm > base.afrmm && freight.ii > base.ii);
});

test('rejeita parâmetros inválidos', () => {
  for (const args of [[100,0], [NaN,1], [10,10,{icmsRate:1}], [10,10,{exchangeRate:0}]]) {
    assert.throws(() => calculate(...args), RangeError);
  }
});
