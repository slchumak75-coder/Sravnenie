const fs = require('fs');
const { JSDOM } = require('/home/user/Sravnenie/app/node_modules/jsdom');
const { loadWorkbook } = require('/home/user/Sravnenie/app/src/main/loader');
(async () => {
  const [A, B] = await Promise.all([
    loadWorkbook('/home/user/Sravnenie/Оберег Торг октябрь 1 (1).xls'),
    loadWorkbook('/home/user/Sravnenie/Прайс ДДФ-трейд -10 ЗАМКИ 02.10.2026.xlsx'),
  ]);
  const dom = new JSDOM(fs.readFileSync('/home/user/Sravnenie/app/src/renderer/index.html','utf8'), { runScripts: 'outside-only', pretendToBeVisual: true });
  const w = dom.window;
  Object.defineProperty(w, 'innerWidth', { value: 1480, configurable: true });
  w.sravnenie = { invoke: async (ch, a) => {
      if (ch === 'openFile') { const d = a.side === 'A' ? A : B; return { ok: true, file: { name: a.side }, model: d.model, products: d.products, imageSizes: d.images.map(i => [i.w, i.h]) }; }
      if (ch === 'getImage') return { dataUrl: 'data:image/png;base64,iVBORw0KGgo=' };
      return { ok: true };
    }, getPathForFile: f => f.path, ready: async () => ({}), onMenu: () => {} };
  w.eval(fs.readFileSync('/home/user/Sravnenie/app/src/renderer/renderer.js','utf8'));
  await w.__sravnenie.openFile('A','/a'); await w.__sravnenie.openFile('B','/b');
  await new Promise(r => setTimeout(r, 12000));
  const d = w.document;
  const pick = (side, n) => [...d.querySelectorAll(`#grid${side} tr[data-row]`)].filter(tr => tr.querySelector('.img-box')).slice(0, n)
    .map(tr => 'r' + tr.dataset.row + ' box=' + tr.querySelector('.img-box').style.width + 'x' + tr.querySelector('.img-box').style.height + ' row=' + tr.style.height);
  console.log('A:', pick('A', 3).join(' | '));
  console.log('B:', pick('B', 3).join(' | '));
  const cb = [...d.querySelectorAll('#gridB colgroup col')].map(c => c.style.width);
  const ca = [...d.querySelectorAll('#gridA colgroup col')].map(c => c.style.width);
  console.log('A cols:', ca.slice(0,4).join(','), '| B cols:', cb.slice(0,5).join(','));
  const sum = a => a.reduce((x,y)=>x+parseInt(y||'0',10),0);
  console.log('sums A/B:', sum(ca), sum(cb));
})();
