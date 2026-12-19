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
  assert.equal(small.freightUsd, 50);
  assert.equal(large.freightUsd, 131.25);
  assert.ok(large.expenses > small.expenses);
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

test('Rental Outdoor P2,976 RA com 24 m², taxa FOB única e consultoria separada', () => {
  const r = calculate(632 * 24 + 225, 24);
  assert.equal(r.volumeM3, 5.25);
  assert.equal(r.freightUsd, 63);
  assert.equal(r.storageBrl, 1737);
  assert.equal(r.customsValue.toFixed(2), '92163.83');
  assert.equal(r.taxesAndFees.toFixed(2), '63420.06');
  assert.equal(r.expenses.toFixed(2), '7612.30');
  assert.equal(r.total.toFixed(2), '162500.23');
  assert.equal(r.perM2.toFixed(2), '6770.84');
  assert.equal(r.investment, 165500.23);
  assert.deepEqual(r.installments, [40625.06, 40625.06, 81250.11]);
  const noFee = calculate(15393, 24, {consultingBrl: 0});
  assert.equal(noFee.total, r.total);
  assert.deepEqual(noFee.installments, r.installments);
});

test('aplica cada mínimo de armazenagem separadamente e inclui a diferença no ICMS', () => {
  for (const [cif, expected] of [[130200,1737],[150000,1836],[180000,2040],[200000,2250]]) {
    const fob = (cif - 24.5) / 5.942173 - 100;
    const result = calculate(fob, 10);
    assert.equal(Number(result.storageBrl.toFixed(2)), expected);
    const minimum = calculate(fob, 10, {storageBrl: 1737});
    assert.ok(Math.abs(result.total - minimum.total - (expected - 1737) / 0.83) < 1e-7);
  }
});
