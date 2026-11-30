const fs = require('fs');
const { JSDOM } = require('/home/user/Sravnenie/app/node_modules/jsdom');
const { loadWorkbook } = require('/home/user/Sravnenie/app/src/main/loader');
(async () => {
  const A = await loadWorkbook('/home/user/Sravnenie/Оберег Торг октябрь 1 (1).xls');
  const dom = new JSDOM(fs.readFileSync('/home/user/Sravnenie/app/src/renderer/index.html','utf8'), { runScripts: 'outside-only', pretendToBeVisual: true });
  const w = dom.window;
  Object.defineProperty(w, 'innerWidth', { value: 1480, configurable: true });
  w.__debugRender = true;
  w.sravnenie = { invoke: async (ch, a) => {
      if (ch === 'openFile') return { ok: true, file: { name: 'A' }, model: A.model, products: A.products, imageSizes: A.images.map(i => [i.w, i.h]) };
      return { ok: true };
    }, getPathForFile: f => f.path, ready: async () => ({}), onMenu: () => {} };
  w.eval(fs.readFileSync('/home/user/Sravnenie/app/src/renderer/renderer.js','utf8'));
  await w.__sravnenie.openFile('A','/a');
  await new Promise(r => setTimeout(r, 9000));
  const d = w.document;
  const tables = [...d.querySelectorAll('#gridA table.grid-table')];
  console.log('tables', tables.length);
  for (const t of tables) {
    const cols = [...t.querySelectorAll('colgroup col')].map(c => c.style.width);
    const sheet = t.dataset.sheet;
    const name = A.model.sheets[sheet].name;
    console.log(name.padEnd(20), 'cols', cols.length, 'sum', cols.reduce((a,b)=>a+parseInt(b||'0',10),0), cols.join(','));
  }
})();
