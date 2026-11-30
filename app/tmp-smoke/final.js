const fs = require('fs');
const { JSDOM } = require('/home/user/Sravnenie/app/node_modules/jsdom');
const { loadWorkbook } = require('/home/user/Sravnenie/app/src/main/loader');
const { matchItems } = require('/home/user/Sravnenie/app/src/shared/match');
(async () => {
  const [A, B] = await Promise.all([
    loadWorkbook('/home/user/Sravnenie/Оберег Торг октябрь 1 (1).xls'),
    loadWorkbook('/home/user/Sravnenie/Прайс ДДФ-трейд -10 ЗАМКИ 02.10.2026.xlsx'),
  ]);
  const dom = new JSDOM(fs.readFileSync('/home/user/Sravnenie/app/src/renderer/index.html','utf8'), { runScripts: 'outside-only', pretendToBeVisual: true });
  const w = dom.window;
  Object.defineProperty(w, 'innerWidth', { value: 1480, configurable: true });
  const t0 = Date.now();
  w.sravnenie = { invoke: async (ch, a) => {
      if (ch === 'openFile') { const d = a.side === 'A' ? A : B; return { ok: true, file: { name: a.side }, model: d.model, products: d.products, imageSizes: d.images.map(i => [i.w, i.h]) }; }
      if (ch === 'match') {
        const r = matchItems(A.products.map((p,i)=>({id:i,name:p.matchText})), B.products.map((p,i)=>({id:i,name:p.matchText})), a.threshold);
        return { ok: true, forward: [...r.forward].map(([k,v])=>({index:k,matches:v})), backward: [...r.backward].map(([k,v])=>({index:k,matches:v})), pairs: r.pairs };
      }
      if (ch === 'getImage') return { dataUrl: 'data:image/png;base64,iVBORw0KGgo=' };
      return { ok: true };
    }, getPathForFile: f => f.path, ready: async () => ({}), onMenu: () => {} };
  w.eval(fs.readFileSync('/home/user/Sravnenie/app/src/renderer/renderer.js','utf8'));
  await w.__sravnenie.openFile('A','/a'); await w.__sravnenie.openFile('B','/b');
  await new Promise(r => setTimeout(r, 14000));
  const d = w.document;
  const chips = d.querySelectorAll('.match-btn');
  console.log('время', ((Date.now()-t0)/1000).toFixed(1)+'s', '| значков совпадений:', chips.length);
  const chip = [...chips].find(c => c.querySelector('.price'));
  console.log('значок с ценой:', chip && chip.textContent.trim());
  // проверка ширины: таблица листа не шире панели
  let overflow = 0, maxSum = 0;
  for (const t of d.querySelectorAll('#gridA table.grid-table')) {
    const s = [...t.querySelectorAll('colgroup col')].reduce((a,c)=>a+parseInt(c.style.width||'0',10),0);
    maxSum = Math.max(maxSum, s); if (s > 1230) overflow++;
  }
  console.log('A макс. ширина таблицы', maxSum, '| переполнений', overflow);
  let overflowB = 0, maxSumB = 0;
  for (const t of d.querySelectorAll('#gridB table.grid-table')) {
    const s = [...t.querySelectorAll('colgroup col')].reduce((a,c)=>a+parseInt(c.style.width||'0',10),0);
    maxSumB = Math.max(maxSumB, s); if (s > 1230) overflowB++;
  }
  console.log('B макс. ширина таблицы', maxSumB, '| переполнений', overflowB);
  const imgs = d.querySelectorAll('.img-box');
  console.log('картинок на экране:', imgs.length);
  const sizes = [...imgs].slice(0, 6).map(b => b.style.width + 'x' + b.style.height);
  console.log('размеры первых фото:', sizes.join(', '));
})();
