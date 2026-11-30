'use strict';
/**
 * Проверка сетки отрисованной таблицы алгоритмом HTML-таблиц.
 *
 * Для каждой строки вычисляем занятость колонок (colSpan/rowSpan), как это
 * делает браузер, и проверяем, что ни одна ячейка не выходит за границу
 * таблицы и не наезжает на уже занятую колонку. Именно эти ошибки давали
 * «пляшущие» столбцы на листах с объединёнными по несколько строк ячейками.
 */
function checkTableGrid(table) {
  const nCols = table.querySelectorAll('colgroup col').length;
  const occ = []; // occ[r] = Set занятых колонок
  const errors = [];
  [...table.querySelectorAll('tr')].forEach((tr, ri) => {
    while (occ.length <= ri) occ.push(new Set());
    const rowNo = tr.dataset.row !== undefined ? tr.dataset.row : ri;
    let c = 0;
    for (const td of tr.children) {
      const cs = td.colSpan || 1;
      const rs = td.rowSpan || 1;
      while (occ[ri].has(c)) c++;
      if (c + cs > nCols) {
        errors.push(`r${rowNo}: выход за границу ${c + cs}>${nCols}`);
        break;
      }
      for (let r = ri; r < ri + rs; r++) {
        while (occ.length <= r) occ.push(new Set());
        for (let k = 0; k < cs; k++) {
          if (occ[r].has(c + k)) errors.push(`r${rowNo}: наезд на занятую колонку ${c + k}`);
          occ[r].add(c + k);
        }
      }
      c += cs;
    }
  });
  return { nCols, errors };
}

/** Рендер обоих прайсов в jsdom и проверка всех таблиц. Возвращает массив ошибок. */
async function renderAndCheck({ xlsPath, xlsxPath }) {
  const fs = require('fs');
  const path = require('path');
  const { JSDOM } = require('jsdom');
  const { loadWorkbook } = require('../../src/main/loader');
  const A = await loadWorkbook(xlsPath);
  const B = await loadWorkbook(xlsxPath);
  const root = path.join(__dirname, '..', '..');
  const html = fs.readFileSync(path.join(root, 'src', 'renderer', 'index.html'), 'utf8');
  const renderer = fs.readFileSync(path.join(root, 'src', 'renderer', 'renderer.js'), 'utf8');
  const dom = new JSDOM(html, { runScripts: 'outside-only', pretendToBeVisual: true });
  const w = dom.window;
  Object.defineProperty(w, 'innerWidth', { value: 1480, configurable: true });
  w.sravnenie = {
    invoke: async (ch, a) => {
      if (ch === 'openFile') {
        const d = a.side === 'A' ? A : B;
        return { ok: true, file: { name: a.side }, model: d.model, products: d.products, imageSizes: d.images.map((i) => [i.w, i.h]) };
      }
      if (ch === 'getImage') return { dataUrl: 'data:image/png;base64,iVBORw0KGgo=' };
      return { ok: true };
    },
    getPathForFile: (f) => f.path,
    ready: async () => ({}),
    onMenu: () => {},
  };
  w.eval(renderer);
  await w.__sravnenie.openFile('A', xlsPath);
  await w.__sravnenie.openFile('B', xlsxPath);
  await new Promise((r) => setTimeout(r, 15000));
  const out = [];
  for (const side of ['A', 'B']) {
    for (const table of w.document.querySelectorAll(`#grid${side} table.grid-table`)) {
      const { errors } = checkTableGrid(table);
      const si = Number(table.dataset.sheet);
      const name = (side === 'A' ? A : B).model.sheets[si].name;
      for (const e of errors) out.push(`${side}/${name} ${e}`);
    }
  }
  return out;
}

module.exports = { checkTableGrid, renderAndCheck };
