'use strict';
/**
 * Регрессия «пляшущих столбцов»: все строки всех листов обоих прайсов
 * обязаны укладываться в одну сетку — без выхода за границу и без наезда
 * ячеек друг на друга (см. image-5: «столбцы пляшут то влево то вправо»).
 */
const test = require('node:test');
const assert = require('node:assert');
const path = require('path');
const fs = require('fs');
const { renderAndCheck } = require('./helpers/grid');

const ROOT = path.join(__dirname, '..', '..');
const XLS = path.join(ROOT, 'Оберег Торг октябрь 1 (1).xls');
const XLSX = path.join(ROOT, 'Прайс ДДФ-трейд -10 ЗАМКИ 02.10.2026.xlsx');
const hasFiles = fs.existsSync(XLS) && fs.existsSync(XLSX);

test('grid: строки всех листов в единой сетке, фото внутри ячеек, без фиолетовых заливок', { skip: !hasFiles, timeout: 120000 }, async () => {
  const errors = await renderAndCheck({ xlsPath: XLS, xlsxPath: XLSX });
  assert.deepStrictEqual(errors, [], `ошибки сетки (${errors.length}): ${errors.slice(0, 10).join('; ')}`);
});
