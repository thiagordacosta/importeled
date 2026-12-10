const test = require('node:test');
const assert = require('node:assert/strict');
const { area, estimate } = require('../LED/calc.js');
const prices = { indoor_fixed_front: [
  {pitch: 3, usd_per_m2: 20, lamp: 'A'}, {pitch: 5, usd_per_m2: 40, lamp: 'B'}, {pitch: 5, usd_per_m2: 30, lamp: 'C'}
], rental_outdoor: [{pitch: 10, usd_per_m2: 50, lamp: 'D'}] };
test('escolhe maior pitch e menor preço entre suas lâmpadas', () => {
  const result = estimate({application:'indoor_(interno)',installation:'sim',purpose:'revender',area:'2x3'}, prices);
  assert.deepEqual([result.pitch, result.lamp, result.area, result.total], [5, 'C', 6, 2160]);
});
test('escolhe família móvel para instalação externa móvel', () => {
  assert.equal(estimate({application:'outdoor_(externo)',installation:'não',purpose:'uso próprio',area:'2'}, prices).family, 'rental_outdoor');
});
test('rejeita áreas imprecisas e informações incompletas', () => {
  assert.equal(area('6m² a 12m²'), null);
  assert.equal(area('2,5 por 3 metros'), 7.5);
  assert.throws(() => estimate({application:'indoor',installation:'sim',purpose:'uso',area:'a definir'}, prices));
  assert.throws(() => estimate({application:'indoor',installation:'',purpose:'uso',area:'5'}, prices));
});
test('selecionar outra lâmpada atualiza o valor e preserva o maior pitch', () => {
  const lead = {application:'indoor',installation:'sim',purpose:'revender',area:'2x3'};
  const initial = estimate(lead, prices);
  assert.deepEqual(initial.lamps, ['C', 'B']);
  const alternative = estimate(lead, prices, 'B');
  assert.equal(alternative.pitch, 5);
  assert.equal(alternative.total, 2880);
  assert.throws(() => estimate(lead, prices, 'A'));
});
test('usa menor preço quando existem modelos repetidos para a mesma lâmpada', () => {
  const table = { indoor_fixed_front: [...prices.indoor_fixed_front, {pitch:5, usd_per_m2:35, lamp:'C'}] };
  const result = estimate({application:'indoor',installation:'sim',purpose:'uso',area:'2'}, table, 'C');
  assert.deepEqual(result.lamps, ['C','B']);
  assert.equal(result.total, 720);
});
test('exclui Sinyopto mesmo quando é a opção mais barata', () => {
  const table = { indoor_fixed_front: [
    {pitch: 5, usd_per_m2: 10, lamp: 'Sinyopto'},
    {pitch: 5, usd_per_m2: 20, lamp: 'Kinglight'}
  ] };
  const lead = {application:'indoor', installation:'sim', purpose:'uso', area:'2'};
  const result = estimate(lead, table);
  assert.deepEqual(result.lamps, ['Kinglight']);
  assert.equal(result.total, 480);
  assert.throws(() => estimate(lead, table, 'Sinyopto'));
});
test('mostra quatro sobrenomes diferentes incluindo o correto', () => {
  const { surnameChoices } = require('../LED/calc.js');
  const challenge = surnameChoices('Ana da Silva');
  assert.equal(challenge.correct, 'Silva');
  assert.equal(challenge.choices.length, 4);
  assert.equal(new Set(challenge.choices).size, 4);
  assert.equal(challenge.choices.filter(name => name === 'Silva').length, 1);
  assert.throws(() => surnameChoices('Ana'));
});
