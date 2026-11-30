'use strict';
/** Тесты сопоставления названий. */
const test = require('node:test');
const assert = require('node:assert');
const { prepareItem, similarity, matchItems, normalizeName } = require('../src/shared/match');

const sim = (a, b) => similarity(prepareItem(a), prepareItem(b)).score;

test('match: нормализация убирает регистр/ё/латиницу-двойники', () => {
  assert.strictEqual(normalizeName('ЗВ4-70.06  OB'), 'зв4 70 06 ов');
});

test('match: точное название с дописанным цветом → 1.0', () => {
  assert.ok(sim('АЛЛЮР АРТ ЗВ4-70.09 AB', 'АЛЛЮР АРТ ЗВ4-70.09 AB ст.бронза Замок врезной с/руч НОВИНКА') > 0.95);
});

test('match: разные модели одного бренда не склеиваются', () => {
  assert.ok(sim('АЛЛЮР АРТ ЗВ4-70.06 OB', 'АЛЛЮР ЗВ4-1/55A CP хром ДЛЯ КАЛИТОК') < 0.5);
  const near = sim('АЛЛЮР АРТ ЗВ4-70.06 OB', 'АЛЛЮР АРТ ЗВ4-70.09 AB');
  assert.ok(near < 0.9, String(near));
  assert.ok(sim('АЛЛЮР АРТ ЗВ4-70.06 OB', 'АЛЛЮР АРТ ЗВ4-70.06 AS') > near + 0.15);
});

test('match: артикул с пробелом распознаётся как тот же', () => {
  assert.ok(sim('Стандарт Цилиндр.механизм MAX60', 'Стандарт MAX 60 (30х30В) SB 5кл') > 0.7);
});

test('match: длинные числа 2600/1870 различаются', () => {
  assert.ok(sim('Замок врезной Apecs 2600-СР', 'Замок врезной Apecs 1870-СР') < 0.8);
});

test('match: порог управляет числом пар', () => {
  const itemsA = [
    { id: 0, name: 'АЛЛЮР АРТ ЗВ4-70.06 OB' },
    { id: 1, name: 'Замок врезной Apecs 2600-СР' },
  ];
  const itemsB = [
    { id: 0, name: 'АЛЛЮР АРТ ЗВ4-70.06 OB ст.бронза' },
    { id: 1, name: 'Замок врезной Apecs 2600-СР (м/р 85мм)' },
    { id: 2, name: 'АЛЛЮР АРТ ЗВ4-70.07 AS' },
  ];
  const low = matchItems(itemsA, itemsB, 0.1);
  const high = matchItems(itemsA, itemsB, 0.95);
  assert.ok(low.pairs > high.pairs, `${low.pairs} <= ${high.pairs}`);
  assert.ok(high.pairs >= 2, 'точные пары должны остаться при высоком пороге');
  for (const [, arr] of low.forward) for (const m of arr) assert.ok(m.score > 0 && m.score <= 1);
});
