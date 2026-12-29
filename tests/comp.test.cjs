const test = require('node:test');
const assert = require('node:assert/strict');
const {dimensions, project} = require('../scripts/build-comp-projects.cjs');

test('preserva a ordem das medidas e converte centímetros e milímetros', () => {
  assert.deepEqual(dimensions('2,88 m × 3,84 m'), {width:2.88,height:3.84});
  assert.deepEqual(dimensions('2m de altura x 80 cm largura'), {width:0.8,height:2});
  assert.deepEqual(dimensions('largura 06 metros altura 90cm'), {width:6,height:0.9});
  assert.deepEqual(dimensions('3200 x 2400 mm'), {width:3.2,height:2.4});
  assert.deepEqual(dimensions('3 por 3'), {width:3,height:3});
});
test('não inventa dimensões para área, campo livre ou pedidos ambíguos', () => {
  assert.deepEqual(dimensions('12m²'),{area:12});
  for(const input of ['','4 x 3 ou 3 x 2','0x2','sem medidas','36 peças de 50x100','123456789']) {
    assert.deepEqual(dimensions(input),{});
  }
});
test('exporta apenas dados técnicos normalizados', () => {
  const c=['indoor_(interno)','p2.0_/_p2.5','P4','sim','4x3','exemplo@example.org','Nome'].map(v=>({v}));
  assert.deepEqual(project({c},10),{id:'LED-0012',env:'indoor',installation:'fixed',pitches:['2.0','2.5'],width:4,height:3});
});
