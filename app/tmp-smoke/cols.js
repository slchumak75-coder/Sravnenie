const fs = require('fs');
const { JSDOM } = require('/home/user/Sravnenie/app/node_modules/jsdom');
const { loadWorkbook } = require('/home/user/Sravnenie/app/src/main/loader');
(async () => {
  const A = await loadWorkbook('/home/user/Sravnenie/Оберег Торг октябрь 1 (1).xls');
  const dom = new JSDOM(fs.readFileSync('/home/user/Sravnenie/app/src/renderer/index.html','utf8'), { runScripts: 'outside-only', pretendToBeVisual: true });
  const w = dom.window;
  Object.defineProperty(w, 'innerWidth', { value: 1480, configurable: true });
  w.sravnenie = { invoke: async (ch,a) => ch==='openFile' ? { ok:true, file:{name:'A'}, model:A.model, products:A.products, imageSizes:A.images.map(i=>[i.w,i.h]) } : { ok:true },
    getPathForFile: f=>f.path, ready: async()=>({}), onMenu: ()=>{} };
  w.eval(fs.readFileSync('/home/user/Sravnenie/app/src/renderer/renderer.js','utf8'));
  await w.__sravnenie.openFile('A','/a');
  await new Promise(r => setTimeout(r, 9000));
  const d = w.document;
  const tables = [...d.querySelectorAll('#gridA table.grid-table')];
  for (const t of tables.slice(0, 5)) {
    const si = Number(t.dataset.sheet);
    const shown = [];
    const firstRow = t.querySelector('tr[data-row]');
    console.log(A.model.sheets[si].name.padEnd(16), 'столбцов:', [...t.querySelectorAll('colgroup col')].length - 2,
      '| заголовки:', [...t.querySelectorAll('tr')].slice(0, 3).map(tr => [...tr.children].map(td => (td.textContent||'').slice(0,9)).filter(Boolean).slice(0,8).join(' / ')).join(' || '));
  }
})();
