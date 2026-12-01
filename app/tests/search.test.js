'use strict';
/**
 * Поиск-фильтр в шапке таблицы (запрос пользователя: «сделать в шапке
 * таблицы фильтр по поиску»): строка поиска есть в обеих панелях, фильтрует
 * строки по тексту, показывает счётчик и снимается полностью.
 */
const test = require('node:test');
const assert = require('node:assert');
const path = require('path');
const fs = require('fs');
const { JSDOM } = require('jsdom');
const { loadWorkbook } = require('../src/main/loader');

const ROOT = path.join(__dirname, '..', '..');
const XLS = path.join(ROOT, 'Оберег Торг октябрь 1 (1).xls');
const XLSX = path.join(ROOT, 'Прайс ДДФ-трейд -10 ЗАМКИ 02.10.2026.xlsx');
const hasFiles = fs.existsSync(XLS) && fs.existsSync(XLSX);

test('search: фильтр в шапке отбирает строки и очищается', { skip: !hasFiles, timeout: 120000 }, async () => {
  const A = await loadWorkbook(XLS);
  const B = await loadWorkbook(XLSX);
  const appRoot = path.join(__dirname, '..');
  const dom = new JSDOM(fs.readFileSync(path.join(appRoot, 'src', 'renderer', 'index.html'), 'utf8'), {
    runScripts: 'outside-only',
    pretendToBeVisual: true,
  });
  const w = dom.window;
  Object.defineProperty(w, 'innerWidth', { value: 1480, configurable: true });
  w.sravnenie = {
    invoke: async (ch, a) => {
      if (ch === 'openFile') {
        const d = a.side === 'A' ? A : B;
        return { ok: true, file: { name: a.side }, model: d.model, products: d.products, imageSizes: d.images.map((i) => [i.w, i.h]) };
      }
      if (ch === 'getImage') return { dataUrl: 'data:image/png;base64,iVBORw0KGgo=' };
      if (ch === 'match') return {
        ok: true,
        forward: [{ index: 0, matches: [{ index: 0, score: 0.91 }] }],
        backward: [{ index: 0, matches: [{ index: 0, score: 0.91 }] }],
        pairs: 1,
      };
      return { ok: true };
    },
    getPathForFile: (f) => f.path,
    ready: async () => ({}),
    onMenu: () => {},
  };
  w.eval(fs.readFileSync(path.join(appRoot, 'src', 'renderer', 'renderer.js'), 'utf8'));
  await w.__sravnenie.openFile('A', '/a');
  await w.__sravnenie.openFile('B', '/b');
  await new Promise((r) => setTimeout(r, 15000));
  const d = w.document;
  const input = d.getElementById('searchA');
  assert.ok(input, 'нет строки поиска в шапке таблицы A');
  const total = d.querySelectorAll('#gridA tr[data-row]').length;
  assert.ok(total > 100, `строк в таблице мало: ${total}`);
  const matchButtonsBeforeSearch = d.querySelectorAll('#gridA .match-btn').length;
  assert.ok(matchButtonsBeforeSearch > 0, 'в тестовой таблице не появились значки сопоставления');

  input.value = 'аллюр';
  input.dispatchEvent(new w.Event('input', { bubbles: true }));
  await new Promise((r) => setTimeout(r, 400));
  const shown = [...d.querySelectorAll('#gridA tr[data-row]:not(.filtered-out)')];
  assert.ok(shown.length > 0, 'фильтр не нашёл ни одной строки по «аллюр»');
  assert.ok(shown.length < total, 'фильтр ничего не скрыл');
  for (const tr of shown) {
    assert.match((tr.dataset.text || '').toLowerCase(), /аллюр/, 'в выдачу попала строка без совпадения');
  }
  assert.match(d.getElementById('searchCountA').textContent, new RegExp(String(shown.length)), 'счётчик не совпал с числом строк');
  assert.ok(d.querySelectorAll('#gridA mark.search-hit').length > 0, 'нет подсветки найденного');

  input.value = '';
  input.dispatchEvent(new w.Event('input', { bubbles: true }));
  await new Promise((r) => setTimeout(r, 400));
  assert.strictEqual(d.querySelectorAll('#gridA tr[data-row]:not(.filtered-out)').length, total, 'фильтр не снялся');
  assert.strictEqual(d.querySelectorAll('#gridA mark.search-hit').length, 0, 'подсветка осталась после снятия фильтра');

  // При обычном выходе из поля (например, клике по таблице) поиск также
  // сбрасывается, а рассчитанные ранее значки совпадений остаются на месте.
  input.value = 'аллюр';
  input.dispatchEvent(new w.Event('input', { bubbles: true }));
  await new Promise((r) => setTimeout(r, 400));
  input.dispatchEvent(new w.Event('blur'));
  assert.strictEqual(input.value, '', 'при выходе из поиска поле не очистилось');
  assert.strictEqual(d.querySelectorAll('#gridA tr[data-row]:not(.filtered-out)').length, total, 'при выходе из поиска таблица не восстановилась');
  assert.strictEqual(d.querySelectorAll('#gridA .match-btn').length, matchButtonsBeforeSearch, 'при снятии фильтра пропали значки сопоставления');
});
