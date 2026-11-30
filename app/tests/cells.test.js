'use strict';
/** Тесты разбора товарных строк и определения колонок. */
const test = require('node:test');
const assert = require('node:assert');
const path = require('path');
const fs = require('fs');
const { loadWorkbook } = require('../src/main/loader');
const { detectColumns, isProductName } = require('../src/shared/cells');

const ROOT = path.join(__dirname, '..', '..');
const XLS = path.join(ROOT, 'Оберег Торг октябрь 1 (1).xls');
const hasXls = fs.existsSync(XLS);

test('cells: колонки определяются в каждом прайс-листе', { skip: !hasXls }, async () => {
  const { model } = await loadWorkbook(XLS);
  for (const sh of model.sheets) {
    const cols = detectColumns(sh);
    assert.ok(cols.nameCol >= 0, `${sh.name}: не найдена колонка наименования`);
    assert.ok(cols.priceCols.length > 0, `${sh.name}: не найдены ценовые колонки`);
  }
});

test('cells: служебные подписи не считаются товаром', () => {
  assert.strictEqual(isProductName('Наименование'), false);
  assert.strictEqual(isProductName(''), false);
  assert.strictEqual(isProductName('Замок врезной Apecs 2600-СР'), true);
});

test('cells: позиции по листам соответствуют ожидаемым', { skip: !hasXls }, async () => {
  const { products } = await loadWorkbook(XLS);
  const count = {};
  for (const p of products) count[p.sheetName] = (count[p.sheetName] || 0) + 1;
  assert.deepStrictEqual(count, {
    'ЗАМКИ В СБОРЕ': 129,
    'НАКЛАДНЫЕ': 57,
    'НАВЕСНЫЕ': 121,
    'ЛИЧИНЫ': 258,
    'РУЧКИ-ЗАЩЁЛКИ': 385,
    'КОРПУСА': 118,
    'ПЕТЛИ': 61,
    'ДОП.ФУРНИТУРА': 295,
    'ПОЧТА': 27,
    'ЦИФРЫ И ПРОЧЕЕ': 65,
  });
});
