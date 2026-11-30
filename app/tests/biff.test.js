'use strict';
/**
 * Тесты .xls-декодера: CFB/OLE2, BIFF8 SST, ячейки, объединения, картинки.
 * Данные — реальные файлы из корня репозитория (тесты пропускаются, если файла нет).
 */
const test = require('node:test');
const assert = require('node:assert');
const fs = require('fs');
const path = require('path');
const { parseXls } = require('../src/shared/biff');
const { loadWorkbook } = require('../src/main/loader');

const ROOT = path.join(__dirname, '..', '..');
const XLS = path.join(ROOT, 'Оберег Торг октябрь 1 (1).xls');
const hasXls = fs.existsSync(XLS);

test('xls: книга разбирается, листы и SST на месте', { skip: !hasXls }, () => {
  const book = parseXls(fs.readFileSync(XLS));
  const names = book.sheets.map((s) => s.name);
  assert.deepStrictEqual(names, [
    'ГЛАВНАЯ СТРАНИЦА',
    'ЗАМКИ В СБОРЕ',
    'НАКЛАДНЫЕ',
    'НАВЕСНЫЕ',
    'ЛИЧИНЫ',
    'РУЧКИ-ЗАЩЁЛКИ',
    'КОРПУСА',
    'ПЕТЛИ',
    'ДОП.ФУРНИТУРА',
    'ПОЧТА',
    'Счёт(NEW)',
    'ЦИФРЫ И ПРОЧЕЕ',
    'Лист1',
  ]);
  // строки, которые ломались при неверном чтении CONTINUE
  const digits = book.sheets.find((s) => s.name === 'ЦИФРЫ И ПРОЧЕЕ');
  const c = digits.cells.get('1,1');
  assert.ok(String(c.v).startsWith('Цифра дверная АЛЛЮР'), String(c.v));
});

test('xls: загрузка даёт 10 прайс-листов и 1516 позиций', { skip: !hasXls }, async () => {
  const { model, products } = await loadWorkbook(XLS);
  assert.strictEqual(products.length, 1516);
  assert.strictEqual(model.sheets.length, 10);
  assert.deepStrictEqual(model.skippedSheetNames, ['ГЛАВНАЯ СТРАНИЦА', 'Счёт(NEW)', 'Лист1']);
  const z = model.sheets.find((s) => s.name === 'ЗАМКИ В СБОРЕ');
  const row3 = z.rows[3].cells.find((c) => c.c === 2);
  assert.strictEqual(row3.v, 'АЛЛЮР АРТ ЗВ4-70.06 OB');
});

test('xls: шрифты читаются как UTF-16 (Times New Roman, а не «T\\0i\\0m\\0e»)', { skip: !hasXls }, async () => {
  const { model } = await loadWorkbook(XLS);
  const font = model.styles.xfs.find((x) => x.font && x.font.name)?.font;
  assert.ok(font, 'нет ни одного шрифта');
  assert.ok(!font.name.includes('\u0000'), font.name);
});

test('xls: картинки имеют корректные границы (все jpg заканчиваются на FFD9)', { skip: !hasXls }, async () => {
  const { images } = await loadWorkbook(XLS);
  const jpgs = images.filter((im) => im.kind === 'jpg');
  assert.ok(jpgs.length > 300);
  const bad = jpgs.filter((im) => !(im.data[0] === 0xff && im.data[1] === 0xd8 && im.data[im.data.length - 2] === 0xff && im.data[im.data.length - 1] === 0xd9));
  assert.deepStrictEqual(bad.map((b) => b.data.length), []);
});
