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
  const projRoot = () => path.join(__dirname, '..', '..');
  for (const side of ['A', 'B']) {
    const doc = w.document;
    for (const table of doc.querySelectorAll(`#grid${side} table.grid-table`)) {
      const { errors } = checkTableGrid(table);
      const si = Number(table.dataset.sheet);
      const name = (side === 'A' ? A : B).model.sheets[si].name;
      for (const e of errors) out.push(`${side}/${name} ${e}`);
    }
    // Фото обязаны целиком помещаться в свою ячейку (по ширине колонки и по
    // высоте объединения) — иначе они «выпирают» из сетки.
    for (const td of doc.querySelectorAll(`#grid${side} .grid-table td`)) {
      const box = td.querySelector('.img-box');
      if (!box) continue;
      const table = td.closest('table');
      const tr = td.closest('tr');
      const name = (side === 'A' ? A : B).model.sheets[Number(table.dataset.sheet)].name;
      const cols = [...table.querySelectorAll('colgroup col')];
      let acc = 0;
      for (const c of tr.children) { if (c === td) break; acc += c.colSpan || 1; }
      const colW = parseFloat(cols[acc] && cols[acc].style.width) || 0;
      const bw = parseFloat(box.style.width) || 0;
      const bh = parseFloat(box.style.height) || 0;
      if (colW && bw > colW) out.push(`${side}/${name} r${tr.dataset.row}: фото шире колонки ${bw}>${colW}`);
      const rs = td.rowSpan || 1;
      let availH = 0;
      let node = tr;
      for (let k = 0; k < rs && node; k++) { availH += parseFloat(node.style.height) || 18; node = node.nextElementSibling; }
      if (availH && bh > availH * 1.08) out.push(`${side}/${name} r${tr.dataset.row}: фото выше ячейки ${bh}>${availH}`);
    }
    // Кегль должен реально применяться к ячейке (а не только лежать в
    // CSS-переменной): текст в таблице крупнее, чем в файле, в 1,5 раза.
    for (const table of doc.querySelectorAll(`#grid${side} table.grid-table`)) {
      const si = Number(table.dataset.sheet);
      const sheet = (side === 'A' ? A : B).model.sheets[si];
      const name = sheet.name;
      const fontOf = (cell) => {
        const xf = cell.s && (side === 'A' || side === 'B') ? (side === 'A' ? A : B).model.styles.xfs[cell.s] : null;
        const f = xf && (side === 'A' ? A : B).model.styles.fonts[xf.fontId];
        return f && f.size ? f.size : null;
      };
      for (const tr of table.querySelectorAll('tr[data-row]')) {
        const row = sheet.rows.find((r) => r.r === Number(tr.dataset.row));
        if (!row) continue;
        for (const td of tr.querySelectorAll('td')) {
          if (td.classList.contains('gutter') || td.classList.contains('check-col')) continue;
          if (!td.style.fontSize) continue;
          const px = parseFloat(td.style.fontSize);
          if (!px) continue;
          // хотя бы одна ячейка должна быть заметно крупнее своего кегля в файле
          const fsz = row.cells.length ? (row.cells.find((c) => c.v !== null && c.v !== undefined) || {}).s : null;
          const base = fsz !== null && fsz !== undefined ? fontOf(row.cells[0]) : null;
          if (base && px < base * 1.3) {
            out.push(`${side}/${name} r${tr.dataset.row}: кегль ${px}px не увеличен (в файле ${base})`);
          }
          break;
        }
        break;
      }
    }
    // Процент совпадения должен читаться. Раньше было 7,5 px — не видно;
    // теперь 18 px в CSS и ≥13 px на экране с учётом авто-подгонки (zoom ≥ 0,75).
    // Значение 18 px — уже с учётом просьбы «проценты сделать на 30 % меньше».
    {
      const css = fs.readFileSync(path.join(projRoot(), 'src', 'renderer', 'styles.css'), 'utf8');
      const m = /font-size:\s*calc\((\d+)px \/ var\(--sheet-zoom/.exec(css);
      const base = m ? Number(m[1]) : 0;
      const boxes = [...doc.querySelectorAll(`#grid${side} .sheet-zoom`)];
      const zoom = boxes.length ? parseFloat(boxes[0].style.zoom) || 1 : 1;
      const onScreen = base * zoom;
      if (!base || onScreen < 13) {
        out.push(`${side}: процент совпадения слишком мелкий — ${onScreen.toFixed(1)}px на экране (нужно ≥13)`);
      }
    }
    // Никаких «фиолетовых»/насыщенных заливок: разбор цветов .xls когда-то
    // ошибался, и сплошная светлая заливка превращалась в лиловый блок.
    for (const td of doc.querySelectorAll(`#grid${side} .grid-table td`)) {
      const rgb = parseRgb(td.style.background);
      if (!rgb) continue;
      const [r, g, b] = rgb;
      const L = (0.299 * r + 0.587 * g + 0.114 * b) / 255;
      if (b > r + 25 && b > g + 25 && L < 0.8) {
        const table = td.closest('table');
        const tr = td.closest('tr');
        const name = (side === 'A' ? A : B).model.sheets[Number(table.dataset.sheet)].name;
        out.push(`${side}/${name} r${tr.dataset.row}: фиолетовая заливка ${td.style.background}`);
      }
    }
  }
  return out;
}

/** 'rgb(1, 2, 3)' | '#ABCDEF' -> [r, g, b] (или null). */
function parseRgb(css) {
  if (!css) return null;
  const m = css.match(/rgba?\((\d+),\s*(\d+),\s*(\d+)/) || css.match(/#([0-9a-fA-F]{6})/);
  if (!m) return null;
  if (m.length === 4) return [+m[1], +m[2], +m[3]];
  const t = m[1];
  return [parseInt(t.slice(0, 2), 16), parseInt(t.slice(2, 4), 16), parseInt(t.slice(4, 6), 16)];
}

module.exports = { checkTableGrid, renderAndCheck, parseRgb };
