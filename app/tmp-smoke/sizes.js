const fs = require('fs');
const { JSDOM } = require('/home/user/Sravnenie/app/node_modules/jsdom');
const { loadWorkbook } = require('/home/user/Sravnenie/app/src/main/loader');
(async () => {
  const A = await loadWorkbook('/home/user/Sravnenie/Оберег Торг октябрь 1 (1).xls');
  const dom = new JSDOM(fs.readFileSync('/home/user/Sravnenie/app/src/renderer/index.html','utf8'), { runScripts: 'outside-only', pretendToBeVisual: true });
  const w = dom.window;
  Object.defineProperty(w, 'innerWidth', { value: 1480, configurable: true });
  w.sravnenie = { invoke: async (ch, a) => {
      if (ch === 'openFile') return { ok: true, file: { name: 'A' }, model: A.model, products: A.products, imageSizes: A.images.map(i => [i.w, i.h]) };
      if (ch === 'getImage') return { dataUrl: 'data:image/png;base64,iVBORw0KGgo=' };
      return { ok: true };
    }, getPathForFile: f => f.path, ready: async () => ({}), onMenu: () => {} };
  w.eval(fs.readFileSync('/home/user/Sravnenie/app/src/renderer/renderer.js','utf8'));
  await w.__sravnenie.openFile('A','/a');
  await new Promise(r => setTimeout(r, 9000));
  const d = w.document;
  const tables = [...d.querySelectorAll('#gridA table.grid-table')];
  for (const t of tables.slice(0, 4)) {
    const si = t.dataset.sheet;
    const cols = [...t.querySelectorAll('colgroup col')].map(c => c.style.width);
    const boxes = [...t.querySelectorAll('.img-box')].slice(0, 3).map(b => b.style.width + 'x' + b.style.height);
    console.log(A.model.sheets[si].name.padEnd(18), 'font', t.style.fontSize, 'cols', cols.join(','), '| boxes', boxes.join(' '));
  }
  // первая строка листа «ЗАМКИ» — что в ячейках
  const tr = d.querySelector('#gridA table.grid-table[data-sheet="0"] tr[data-row="22"]');
  console.log('row22 cells:', [...tr.children].map(td => (td.className || '-') + ':' + (td.textContent || '').slice(0, 14)).join(' | '));
})();
