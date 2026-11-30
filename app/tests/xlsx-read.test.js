'use strict';
/** Тесты чтения .xlsx (свой ZIP+XML-ридер, без SheetJS). */
const test = require('node:test');
const assert = require('node:assert');
const fs = require('fs');
const path = require('path');
const { loadWorkbook } = require('../src/main/loader');

const ROOT = path.join(__dirname, '..', '..');
const XLSX = path.join(ROOT, 'Прайс ДДФ-трейд -10 ЗАМКИ 02.10.2026.xlsx');
const hasXlsx = fs.existsSync(XLSX);

test('xlsx: один лист TDSheet, шапка в строке 2', { skip: !hasXlsx }, async () => {
  const { model } = await loadWorkbook(XLSX);
  assert.strictEqual(model.sheets.length, 1);
  const sh = model.sheets[0];
  assert.strictEqual(sh.name, 'TDSheet');
  const header = sh.rows[2].cells;
  const byText = (t) => header.some((c) => String(c.v).toLowerCase().includes(t));
  assert.ok(byText('наименование'), 'нет колонки «Наименование»');
  assert.ok(byText('опт'), 'нет колонки «ОПТ»');
});

test('xlsx: 2981 позиция, диапазон не раздувается до 1 048 576 строк', { skip: !hasXlsx }, async () => {
  const { model, products } = await loadWorkbook(XLSX);
  assert.strictEqual(products.length, 2981);
  assert.ok(model.sheets[0].rowCount < 4000, String(model.sheets[0].rowCount));
});

test('xlsx: картинки — jpg с корректными границами', { skip: !hasXlsx }, async () => {
  const { images } = await loadWorkbook(XLSX);
  assert.ok(images.length > 2000);
  const bad = images.filter((im) => !(im.data[0] === 0xff && im.data[1] === 0xd8));
  assert.strictEqual(bad.length, 0);
});
