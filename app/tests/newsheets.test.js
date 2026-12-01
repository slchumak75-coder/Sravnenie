'use strict';
/**
 * Регрессия по файлу «Оберег Торг 11111.xls»: в нём появились новые вкладки
 * (Лист1…Лист4), где Excel пишет ВСЕМ столбцам ширину 0.03 символа.
 * Раньше такие листы рисовались без колонок (2 вместо 10) — пустые таблицы.
 */
const test = require('node:test');
const assert = require('node:assert');
const path = require('path');
const fs = require('fs');
const { JSDOM } = require('jsdom');
const { loadWorkbook } = require('../src/main/loader');
const { checkTableGrid } = require('./helpers/grid');

const ROOT = path.join(__dirname, '..', '..');
const XLS = path.join(ROOT, 'Оберег Торг 11111.xls');
const XLSX = path.join(ROOT, 'Прайс ДДФ-трейд -10 ЗАМКИ 02.10.2026.xlsx');
const hasFiles = fs.existsSync(XLS) && fs.existsSync(XLSX);

test('новые вкладки: Лист1…Лист4 рисуются с колонками, ценами и фото', { skip: !hasFiles, timeout: 180000 }, async () => {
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
      if (ch === 'match') return { ok: true, forward: [], backward: [], pairs: 0 };
      return { ok: true };
    },
    getPathForFile: (f) => f.path,
    ready: async () => ({}),
    onMenu: () => {},
  };
  w.eval(fs.readFileSync(path.join(appRoot, 'src', 'renderer', 'renderer.js'), 'utf8'));
  await w.__sravnenie.openFile('A', '/a');
  await new Promise((r) => setTimeout(r, 22000));
  const d = w.document;

  assert.strictEqual(A.model.sheets.length, 14, 'в файле должно быть 14 листов');
  const newNames = ['Лист1', 'Лист2', 'Лист3', 'Лист4'];
  for (const name of newNames) {
    const si = A.model.sheets.findIndex((s) => s.name === name);
    assert.ok(si >= 0, `нет листа ${name}`);
    const table = d.querySelector(`#gridA table.grid-table[data-sheet="${si}"]`);
    assert.ok(table, `лист ${name} не отрисован`);
    const cols = table.querySelectorAll('colgroup col').length;
    assert.ok(cols >= 8, `${name}: колонок ${cols}, ожидалось ≥8 (таблица была пустой)`);
    const rows = table.querySelectorAll('tr[data-row]').length;
    assert.ok(rows > 50, `${name}: строк ${rows}`);
    const imgs = table.querySelectorAll('.img-box').length;
    assert.ok(imgs > 0, `${name}: нет фотографий`);
    // подписи столбцов должны быть над колонками
    const labels = [...table.querySelectorAll('tr.cols-labels td')].map((td) => td.textContent);
    assert.ok(labels.some((t) => /НАИМЕНОВАНИЕ/i.test(t)), `${name}: нет подписи «НАИМЕНОВАНИЕ»`);
    assert.ok(labels.some((t) => /ЦЕНА/i.test(t)), `${name}: нет подписи «ЦЕНА»`);
    // и сама сетка должна быть валидной
    const { errors } = checkTableGrid(table);
    assert.deepStrictEqual(errors, [], `${name}: ошибки сетки — ${errors.slice(0, 3).join('; ')}`);
  }
});
