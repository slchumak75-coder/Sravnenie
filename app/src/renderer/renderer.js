'use strict';
/**
 * Окно приложения (renderer).
 *
 * Две независимые таблицы (файл 1 слева, файл 2 справа), отрисованные «как в Excel»:
 *  - стили шрифта/заливки/рамок/выравнивания из исходного файла;
 *  - ширины столбцов и явные высоты строк;
 *  - изображения товаров из самих прайсов;
 *  - объединённые ячейки.
 *
 * Сравнение:
 *  - в колонке слева от наименования — «чип» со числом пар и лучшим процентом;
 *  - клик по чипу: если пара одна — сразу подсветка, иначе список всех пар;
 *  - подсветка = прокрутка к строке + фрагмент ±5 строк + «мост» над строкой
 *    с названием файла, листа и номером строки, кнопки переключения ↑/↓.
 */
const api = window.sravnenie || null;

const NEAR_ROWS = 5;
const MATCH_COL_WIDTH = 68;
const GUTTER_WIDTH = 38;

const state = {
  A: makeSide(),
  B: makeSide(),
  threshold: 60,
  imageCache: new Map(),
  splitRatio: 0.5,
};

function makeSide() {
  return {
    file: null,
    model: null,
    products: [],
    byRow: new Map(), // "sheetIndex:row" -> [productIndex]
    matches: new Map(), // productIndex -> [{index, score}]
    rowsEl: new Map(), // "sheetIndex:row" -> <tr>
    wrap: null,
    status: 'empty',
  };
}

function $(id) {
  return document.getElementById(id);
}

function setStatus(msg) {
  $('status').textContent = msg;
}

async function callMain(channel, args) {
  if (!api) return null;
  return api.invoke(channel, args);
}

// ---------------------------------------------------------------------------
// Загрузка
// ---------------------------------------------------------------------------

async function openFile(sideKey, path) {
  if (!path) return;
  const side = state[sideKey];
  setStatus(`${sideKey === 'A' ? 'Файл 1' : 'Файл 2'}: чтение «${path.split(/[\\/]/).pop()}»…`);
  try {
    const res = await callMain('openFile', { path, side: sideKey });
    if (!res || !res.ok) {
      setStatus('Ошибка: ' + (res && res.error ? res.error : 'не удалось прочитать файл'));
      return;
    }
    side.file = res.file;
    side.model = res.model;
    side.products = res.products;
    side.matches = new Map();
    side.rowsEl = new Map();
    side.byRow = new Map();
    side.products.forEach((p, i) => {
      const key = p.sheetIndex + ':' + p.row;
      if (!side.byRow.has(key)) side.byRow.set(key, []);
      side.byRow.get(key).push(i);
    });
    state.imageCache.clear();
    renderSide(sideKey);
    updateChips();
    setStatus(`Загружено: ${res.file.name}`);
    await recalc();
  } catch (err) {
    console.error(err);
    setStatus('Ошибка загрузки: ' + err.message);
  }
}

async function pickFile(sideKey) {
  const res = await callMain('pickFile', {});
  if (!res || !res.ok) return;
  await openFile(sideKey, res.path);
}

// ---------------------------------------------------------------------------
// Отрисовка таблицы
// ---------------------------------------------------------------------------

function renderSide(sideKey) {
  const side = state[sideKey];
  const grid = $('grid' + sideKey);
  const wrap = $('wrap' + sideKey);
  side.wrap = wrap;
  grid.innerHTML = '';
  side.rowsEl = new Map();
  if (!side.model) return;

  const model = side.model;
  const visibleCols = computeVisibleCols(model);
  side.visibleCols = visibleCols;

  const table = document.createElement('table');
  table.className = 'grid-table';

  const colgroup = document.createElement('colgroup');
  const gc = document.createElement('col');
  gc.style.width = GUTTER_WIDTH + 'px';
  colgroup.appendChild(gc);
  const mc = document.createElement('col');
  mc.style.width = MATCH_COL_WIDTH + 'px';
  colgroup.appendChild(mc);
  const colPx = [];
  for (const c of visibleCols) {
    const w = colWidthPx(model, c);
    colPx.push(w);
    const col = document.createElement('col');
    col.style.width = w + 'px';
    colgroup.appendChild(col);
  }
  table.appendChild(colgroup);
  side.colPx = colPx;

  const tbody = document.createElement('tbody');
  model.sheets.forEach((sheet, sheetIndex) => {
    if (!sheet.rows.length) return;
    // заголовок листа (только если листов с данными больше одного)
    const sheetsWithRows = model.sheets.filter((s) => s.rows.length > 2);
    if (sheetsWithRows.length > 1) {
      tbody.appendChild(makeSheetTitleRow(sheet.name, 2 + visibleCols.length));
    }
    const mergeStart = new Map();
    for (const m of sheet.merges || []) mergeStart.set(m.r0 + ',' + m.c0, m);
    const rowMap = new Map();
    for (const row of sheet.rows) rowMap.set(row.r, row);
    const rowHeightCache = new Map();

    for (const row of sheet.rows) {
      if (row.hidden) continue;
      // пустые строки без явной высоты не рисуем: они не несут информации и
      // сильно замедляют построение DOM на листах вида «Счёт» или «TDSheet»
      if (!row.cells.length && !row.height) continue;
      const tr = document.createElement('tr');
      tr.dataset.side = sideKey;
      tr.dataset.sheet = sheetIndex;
      tr.dataset.row = row.r;
      const gutter = document.createElement('td');
      gutter.className = 'gutter';
      gutter.textContent = String(row.r + 1);
      tr.appendChild(gutter);
      const act = document.createElement('td');
      act.className = 'check-col sticky-left';
      tr.appendChild(act);

      for (let i = 0; i < visibleCols.length; i++) {
        const c = visibleCols[i];
        const cell = row.cells.find((x) => x.c === c);
        const td = document.createElement('td');
        if (!cell) {
          tr.appendChild(td);
          continue;
        }
        {
          if (cell.merged) {
            tr.appendChild(td);
            continue;
          }
          styleCell(td, cell, model);
          if (cell.mr) td.rowSpan = cell.mr + 1;
          if (cell.mc) td.colSpan = cell.mc + 1;
          if (cell.img && cell.img.length) {
            td.classList.add('img-cell');
            const img = document.createElement('img');
            img.alt = '';
            img.draggable = false;
            td.appendChild(img);
            loadImage(sideKey, cell.img[0], img);
          }
          if (cell.v !== null && cell.v !== undefined && cell.v !== '') {
            td.textContent = displayText(cell, model);
          }
        }
        tr.appendChild(td);
      }
      // высота строки: явная из файла, иначе автоподбор по картинке/тексту
      const h = rowHeightPx(model, sheet, row, cellHeightHint(row, visibleCols, model, sideKey), mergeStart, rowMap);
      if (h) tr.style.height = h + 'px';
      tbody.appendChild(tr);
      side.rowsEl.set(sheetIndex + ':' + row.r, tr);
    }
  });
  table.appendChild(tbody);
  grid.appendChild(table);

  // отладка: убеждаемся, что число ячеек в строке совпадает с числом колонок
  if (window.__debugRender) {
    const first = tbody.querySelector('tr[data-row]');
    if (first) console.log('[render] ' + sideKey + ' cols=' + (2 + visibleCols.length) + ' cells=' + first.children.length);
  }

  $('title' + sideKey).textContent = side.file ? side.file.name : 'Файл не выбран';
  const info = $('info' + sideKey);
  info.textContent = side.model
    ? `${side.model.sheets.filter((s) => s.rows.length > 2).length} лист(ов) · ${side.products.length} позиций`
    : '';
}

function makeSheetTitleRow(name, colSpan) {
  const tr = document.createElement('tr');
  const td = document.createElement('td');
  td.colSpan = colSpan;
  td.className = 'section-row sheet-title';
  td.textContent = 'Лист: ' + name;
  tr.appendChild(td);
  return tr;
}

function computeVisibleCols(model) {
  // Набор столбцов определяем по СОДЕРЖИМОМУ, а не по ширине:
  // у .xls COLINFO часто задаёт ширину для столбцов вплоть до 256,
  // и по ширине в таблицу попадают десятки пустых колонок.
  const info = new Map(); // c -> { sheets:Set, hiddenSheets:Set, content:bool, boolOnly:bool }
  const bump = (c) => {
    let e = info.get(c);
    if (!e) info.set(c, (e = { sheets: new Set(), hidden: new Set(), content: false, onlyBool: true }));
    return e;
  };
  model.sheets.forEach((sh, si) => {
    if (!sh.rows.length) return;
    const hidden = new Set(sh.hiddenCols || []);
    // столбцы, помеченные в модели как «нулевой ширины» — тоже скрытые
    sh.colWidths.forEach((w, i) => { if (w <= 0.6) hidden.add(i); });
    for (const row of sh.rows) {
      for (const cell of row.cells) {
        if (cell.v === null || cell.v === undefined || cell.v === '') continue;
        const e = bump(cell.c);
        e.sheets.add(si);
        if (hidden.has(cell.c)) e.hidden.add(si);
        e.content = true;
        if (cell.t !== 'b') e.onlyBool = false;
      }
    }
    // объединения тоже занимают столбцы
    for (const m of sh.merges || []) {
      for (let c = m.c0; c <= m.c1; c++) {
        const e = bump(c);
        e.sheets.add(si);
        if (hidden.has(c)) e.hidden.add(si);
      }
    }
  });
  const out = [];
  for (const c of [...info.keys()].sort((a, b) => a - b)) {
    const e = info.get(c);
    if (!e.content) continue;             // пустой столбец
    if (e.hidden.size === e.sheets.size) continue; // скрыт везде, где есть данные
    if (e.onlyBool) continue;             // только булевы остатки формул
    out.push(c);
  }
  return out;
}

function colWidthPx(model, c) {
  let maxW = 8.43;
  for (const sh of model.sheets) {
    if (sh.colWidths[c] !== undefined && sh.colWidths[c] > maxW) maxW = sh.colWidths[c];
  }
  return Math.max(24, Math.min(430, Math.round(maxW * 7) + 6));
}

function cellHeightHint(row, visibleCols, model, sideKey) {
  let hint = 0;
  const sheet = model.sheets[Number(row.sheetIndex)] || null;
  return hint;
}

function rowHeightPx(model, sheet, row, hint, mergeStart, rowMap) {
  if (row.height && row.height > 0) {
    const px = Math.round(row.height * 96 / 72);
    return Math.max(12, Math.min(px, 1400));
  }
  // строки с картинками в этих прайсах всегда имеют явную высоту;
  return Math.max(18, hint || 0);
}

function styleCell(td, cell, model) {
  const styles = model.styles || {};
  const xf = styles.xfs[cell.s || 0];
  if (!xf) return;
  const font = xf.font || styles.fonts[xf.fontId];
  if (font) {
    if (font.name) td.style.fontFamily = `"${font.name}", "Segoe UI", sans-serif`;
    if (font.size) td.style.fontSize = Math.max(8, Math.round(font.size * 1.05)) + 'px';
    if (font.bold) td.style.fontWeight = '700';
    if (font.italic) td.style.fontStyle = 'italic';
    if (font.underline) td.style.textDecoration = 'underline';
    if (font.color) td.style.color = font.color;
  }
  const fill = xf.fill;
  if (fill && fill.fg) td.style.background = fill.fg;
  const b = xf.borders;
  if (b) {
    const sides = [
      ['borderLeft', b.left],
      ['borderRight', b.right],
      ['borderTop', b.top],
      ['borderBottom', b.bottom],
    ];
    for (const [prop, sd] of sides) {
      if (!sd || !sd.style) continue;
      const css = borderStyleToCss(sd.style);
      if (!css) continue;
      td.style[prop] = `${borderWidth(sd.style)} ${css} ${sd.color || '#6b7280'}`;
    }
  }
  const al = xf.alignment;
  if (al) {
    if (al.horizontal === 'center' || al.horizontal === 'centerContinuous') td.style.textAlign = 'center';
    else if (al.horizontal === 'right') td.style.textAlign = 'right';
    else if (al.horizontal === 'left') td.style.textAlign = 'left';
    if (al.vertical === 'center') td.style.verticalAlign = 'middle';
    else if (al.vertical === 'top') td.style.verticalAlign = 'top';
    else if (al.vertical === 'bottom') td.style.verticalAlign = 'bottom';
    if (al.wrapText) td.dataset.wrap = '1';
  }
}

function borderStyleToCss(style) {
  if (typeof style === 'string') {
    const map = {
      thin: 'solid', medium: 'solid', thick: 'solid', hair: 'solid',
      dashed: 'dashed', dotted: 'dotted', double: 'double', dashDot: 'dashed',
      dashDotDot: 'dashed', mediumDashed: 'dashed', slantDashDot: 'dashed',
      mediumDashDot: 'dashed', mediumDashDotDot: 'dashed',
    };
    return map[style] || 'solid';
  }
  const map = { 1: 'solid', 2: 'solid', 3: 'dashed', 4: 'dotted', 5: 'solid', 6: 'double', 7: 'solid' };
  return map[style] || 'solid';
}

function borderWidth(style) {
  if (style === 'medium' || style === 2) return '2px';
  if (style === 'thick' || style === 5) return '2px';
  if (style === 'double' || style === 6) return '3px';
  return '1px';
}

function displayText(cell, model) {
  if (cell.v === null || cell.v === undefined) return '';
  if (cell.t === 'n' && typeof cell.v === 'number') {
    if (Number.isInteger(cell.v)) return String(cell.v);
    return String(Math.round(cell.v * 100) / 100).replace('.', ',');
  }
  if (cell.t === 'b') return cell.v ? 'ИСТИНА' : 'ЛОЖЬ';
  return String(cell.v);
}

// ---------------------------------------------------------------------------
// Картинки
// ---------------------------------------------------------------------------

const imgQueue = new Map();

function loadImage(sideKey, imgIndex, imgEl) {
  const key = sideKey + ':' + imgIndex;
  if (state.imageCache.has(key)) {
    imgEl.src = state.imageCache.get(key);
    return;
  }
  if (!imgQueue.has(key)) imgQueue.set(key, []);
  imgQueue.get(key).push(imgEl);
  if (imgQueue.get(key).length > 1) return;
  callMain('getImage', { side: sideKey, index: imgIndex }).then((res) => {
    const list = imgQueue.get(key) || [];
    imgQueue.delete(key);
    if (!res || !res.dataUrl) return;
    state.imageCache.set(key, res.dataUrl);
    for (const el of list) el.src = res.dataUrl;
  });
}

// ---------------------------------------------------------------------------
// Сопоставление и «чипы»
// ---------------------------------------------------------------------------

async function recalc() {
  const A = state.A;
  const B = state.B;
  if (!A.products.length || !B.products.length) return;
  setStatus('Сопоставление названий…');
  const res = await callMain('match', { threshold: state.threshold / 100 });
  if (!res || !res.ok) {
    setStatus('Ошибка сопоставления: ' + (res && res.error));
    return;
  }
  A.matches = toMap(res.forward);
  B.matches = toMap(res.backward);
  updateAllChips();
  updateStats(res);
  setStatus(`Сопоставление готово: ${res.pairs} пар при пороге ${state.threshold}%`);
}

function toMap(list) {
  const m = new Map();
  for (const it of list || []) m.set(it.index, it.matches || []);
  return m;
}

function updateStats(res) {
  const A = state.A;
  const B = state.B;
  const aWith = A.products.filter((p, i) => (A.matches.get(i) || []).length).length;
  const bWith = B.products.filter((p, i) => (B.matches.get(i) || []).length).length;
  $('stats').textContent =
    `пар: ${res.pairs} · с парой: в файле 1 — ${aWith} из ${A.products.length}, в файле 2 — ${bWith} из ${B.products.length}`;
}

function updateAllChips() {
  for (const sideKey of ['A', 'B']) {
    const side = state[sideKey];
    if (!side.model) continue;
    for (const [key, tr] of side.rowsEl) {
      const act = tr.children[1];
      if (!act) continue;
      act.innerHTML = '';
      const idxs = side.byRow.get(key);
      if (!idxs) continue;
      const matches = collectMatches(side, idxs);
      if (!matches.length) continue;
      const best = matches[0];
      const btn = document.createElement('button');
      btn.className = 'match-btn';
      const count = matches.length;
      btn.innerHTML = `<span class="cnt">${count}</span><span class="best">${Math.round(best.score * 100)}%</span>`;
      btn.title = count === 1 ? 'Показать пару' : `Найдено пар: ${count}. Нажмите для выбора`;
      btn.addEventListener('click', (ev) => {
        ev.preventDefault();
        ev.stopPropagation();
        if (count === 1) applyPair(sideKey, best, btn);
        else showPopover(btn, sideKey, matches);
      });
      if (count === 1) btn.dataset.single = '1';
      act.appendChild(btn);
    }
  }
}

function collectMatches(side, idxs) {
  const seen = new Map();
  for (const pi of idxs) {
    for (const m of side.matches.get(pi) || []) {
      const prev = seen.get(m.index);
      if (!prev || m.score > prev.score) seen.set(m.index, m);
    }
  }
  return [...seen.values()].sort((a, b) => b.score - a.score);
}

// ---------------------------------------------------------------------------
// Подсветка пары
// ---------------------------------------------------------------------------

function applyPair(fromSideKey, match, btnEl) {
  const otherKey = fromSideKey === 'A' ? 'B' : 'A';
  const other = state[otherKey];
  const product = other.products[match.index];
  if (!product) return;
  document.querySelectorAll('.match-btn.active').forEach((b) => b.classList.remove('active'));
  if (btnEl) btnEl.classList.add('active');
  // подсвечиваем и исходную строку (там, откуда нажали)
  if (btnEl) {
    const srcTr = btnEl.closest('tr');
    if (srcTr) srcTr.classList.add('hl-self');
  }
  highlightAndScroll(otherKey, product);
  showHud(otherKey, product);
}

function clearHighlights(sideKey) {
  const side = state[sideKey];
  const grid = $('grid' + sideKey);
  grid.querySelectorAll('tr.hl-row').forEach((tr) => tr.classList.remove('hl-row'));
  grid.querySelectorAll('tr.hl-near').forEach((tr) => tr.classList.remove('hl-near'));
  grid.querySelectorAll('tr.bridge-row').forEach((tr) => tr.remove());
  grid.querySelectorAll('tr.hl-self').forEach((tr) => tr.classList.remove('hl-self'));
  grid.querySelectorAll('.match-btn.active').forEach((b) => b.classList.remove('active'));
}

function highlightAndScroll(sideKey, product) {
  const side = state[sideKey];
  clearHighlights(sideKey);
  const tr = side.rowsEl.get(product.sheetIndex + ':' + product.row);
  if (!tr) return;
  tr.classList.add('hl-row');
  // ±5 строк — «фрагмент таблицы»
  let cur = tr.previousElementSibling;
  let n = 0;
  while (cur && n < NEAR_ROWS) {
    if (cur.dataset && cur.dataset.row !== undefined) {
      cur.classList.add('hl-near');
      n++;
    }
    cur = cur.previousElementSibling;
  }
  cur = tr.nextElementSibling;
  n = 0;
  while (cur && n < NEAR_ROWS) {
    if (cur.dataset && cur.dataset.row !== undefined) {
      cur.classList.add('hl-near');
      n++;
    }
    cur = cur.nextElementSibling;
  }
  // «мост» над найденной строкой
  const bridge = document.createElement('tr');
  bridge.className = 'bridge-row';
  const td = document.createElement('td');
  td.colSpan = 2 + (side.visibleCols ? side.visibleCols.length : 0);
  const div = document.createElement('div');
  div.className = 'bridge';
  const sheetName = side.model.sheets[product.sheetIndex] ? side.model.sheets[product.sheetIndex].name : '';
  div.innerHTML = `<b>${esc(side.file ? side.file.name : 'файл')}</b> · лист «${esc(sheetName)}» · строка ${product.row + 1}`;
  td.appendChild(div);
  bridge.appendChild(td);
  tr.parentElement.insertBefore(bridge, tr);

  // прокрутка к фрагменту (с учётом «холодных» высот строк)
  const wrap = $('wrap' + sideKey);
  const trRect = tr.getBoundingClientRect();
  const wrapRect = wrap.getBoundingClientRect();
  const target = trRect.top - wrapRect.top + wrap.scrollTop - wrap.clientHeight / 2 + trRect.height / 2;
  const top = Math.max(0, target);
  if (typeof wrap.scrollTo === 'function') wrap.scrollTo({ top, behavior: 'smooth' });
  else wrap.scrollTop = top;
  side.currentProduct = product;
}

function showHud(sideKey, product) {
  const hud = $('hud' + sideKey);
  const side = state[sideKey];
  const sheetName = side.model.sheets[product.sheetIndex] ? side.model.sheets[product.sheetIndex].name : '';
  hud.innerHTML = '';
  const text = document.createElement('span');
  text.className = 'hud-text';
  text.textContent = `Лист «${sheetName}», строка ${product.row + 1}: ${product.name}`;
  hud.appendChild(text);
  const up = document.createElement('button');
  up.className = 'hud-btn';
  up.textContent = '↑';
  up.title = 'Предыдущая найденная строка';
  up.onclick = () => jumpNeighbor(sideKey, -1);
  const down = document.createElement('button');
  down.className = 'hud-btn';
  down.textContent = '↓';
  down.title = 'Следующая найденная строка';
  down.onclick = () => jumpNeighbor(sideKey, 1);
  const close = document.createElement('button');
  close.className = 'hud-btn';
  close.textContent = '×';
  close.title = 'Снять подсветку';
  close.onclick = () => {
    hud.classList.remove('show');
    clearHighlights(sideKey);
  };
  hud.appendChild(up);
  hud.appendChild(down);
  hud.appendChild(close);
  hud.classList.add('show');
  side.currentProduct = product;
}

function jumpNeighbor(sideKey, dir) {
  const side = state[sideKey];
  const cur = side.currentProduct;
  if (!cur) return;
  const matched = side.products
    .map((p, i) => ({ p, i }))
    .filter((x) => (side.matches.get(x.i) || []).length);
  if (!matched.length) return;
  let pos = matched.findIndex((x) => x.p.row === cur.row && x.p.sheetIndex === cur.sheetIndex);
  if (pos < 0) pos = 0;
  else pos = Math.min(matched.length - 1, Math.max(0, pos + dir));
  highlightAndScroll(sideKey, matched[pos].p);
  showHud(sideKey, matched[pos].p);
}

// ---------------------------------------------------------------------------
// Список пар
// ---------------------------------------------------------------------------

function showPopover(anchor, fromSideKey, matches) {
  const pop = $('popover');
  const otherKey = fromSideKey === 'A' ? 'B' : 'A';
  const other = state[otherKey];
  pop.innerHTML = '';
  const head = document.createElement('div');
  head.className = 'popover-head';
  const t = document.createElement('span');
  t.textContent = `Найденные пары (${matches.length})`;
  const closeBtn = document.createElement('button');
  closeBtn.className = 'btn';
  closeBtn.textContent = '×';
  closeBtn.style.padding = '0 8px';
  closeBtn.onclick = () => pop.classList.add('hidden');
  head.appendChild(t);
  head.appendChild(closeBtn);
  pop.appendChild(head);
  const list = document.createElement('div');
  list.className = 'popover-list';
  for (const m of matches) {
    const p = other.products[m.index];
    if (!p) continue;
    const item = document.createElement('div');
    item.className = 'popover-item';
    const sc = document.createElement('div');
    sc.className = 'score';
    sc.textContent = Math.round(m.score * 100) + '%';
    const nm = document.createElement('div');
    nm.className = 'nm';
    nm.textContent = p.name + (p.color ? ` · ${p.color}` : '');
    const sh = document.createElement('div');
    sh.className = 'sheet';
    const sheetName = other.model.sheets[p.sheetIndex] ? other.model.sheets[p.sheetIndex].name : '';
    sh.textContent = `${sheetName} · стр. ${p.row + 1}`;
    item.appendChild(sc);
    item.appendChild(nm);
    item.appendChild(sh);
    item.addEventListener('click', () => {
      pop.classList.add('hidden');
      applyPair(fromSideKey, m, anchor);
    });
    list.appendChild(item);
  }
  pop.appendChild(list);
  const rect = anchor.getBoundingClientRect();
  pop.classList.remove('hidden');
  const pw = pop.offsetWidth;
  const ph = pop.offsetHeight;
  let left = fromSideKey === 'A' ? rect.right + 10 : rect.left - pw - 10;
  if (left < 8) left = 8;
  if (left + pw > window.innerWidth - 8) left = window.innerWidth - pw - 8;
  let top = rect.top - 10;
  if (top + ph > window.innerHeight - 44) top = window.innerHeight - ph - 44;
  if (top < 8) top = 8;
  pop.style.left = left + 'px';
  pop.style.top = top + 'px';
}

function esc(s) {
  return String(s === undefined || s === null ? '' : s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}

// ---------------------------------------------------------------------------
// Панель, разделитель, drag&drop
// ---------------------------------------------------------------------------

function updateChips() {
  const a = state.A;
  const b = state.B;
  for (const [key, side] of [['A', a], ['B', b]]) {
    const chip = $('chip' + key);
    chip.textContent = side.file ? side.file.name : `Файл ${key === 'A' ? 1 : 2} не выбран`;
    chip.title = side.file ? side.file.path : '';
    chip.style.fontWeight = side.file ? '600' : '400';
  }
}

function bindUi() {
  $('btnOpenA').addEventListener('click', () => pickFile('A'));
  $('btnOpenB').addEventListener('click', () => pickFile('B'));
  $('btnRefresh').addEventListener('click', () => recalc());
  $('btnExport').addEventListener('click', () => exportCsv());
  const range = $('thresholdRange');
  const num = $('thresholdNum');
  let timer = null;
  const setThreshold = (v) => {
    let val = Math.round(Number(v) || 60);
    val = Math.max(30, Math.min(100, val));
    state.threshold = val;
    range.value = String(val);
    num.value = String(val);
    clearTimeout(timer);
    timer = setTimeout(() => recalc(), 250);
  };
  range.addEventListener('input', () => setThreshold(range.value));
  num.addEventListener('change', () => setThreshold(num.value));
  num.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') setThreshold(num.value);
  });
  range.value = String(state.threshold);
  num.value = String(state.threshold);

  document.addEventListener('keydown', (e) => {
    if (e.key === 'F5') {
      e.preventDefault();
      recalc();
    } else if (e.ctrlKey && e.key === '1') {
      e.preventDefault();
      pickFile('A');
    } else if (e.ctrlKey && e.key === '2') {
      e.preventDefault();
      pickFile('B');
    } else if (e.ctrlKey && (e.key === 'e' || e.key === 'E')) {
      e.preventDefault();
      exportCsv();
    } else if (e.key === 'Escape') {
      $('popover').classList.add('hidden');
    }
  });

  // разделитель
  const divider = $('divider');
  let dragging = false;
  divider.addEventListener('mousedown', (e) => {
    dragging = true;
    e.preventDefault();
  });
  window.addEventListener('mousemove', (e) => {
    if (!dragging) return;
    const ratio = Math.max(0.18, Math.min(0.82, e.clientX / window.innerWidth));
    state.splitRatio = ratio;
    $('paneA').style.flex = `0 0 ${ratio * 100}%`;
    $('paneB').style.flex = `0 0 ${100 - ratio * 100}%`;
  });
  window.addEventListener('mouseup', () => (dragging = false));

  // drag&drop файлов
  const overlay = $('dropOverlay');
  for (const key of ['A', 'B']) {
    const pane = $('pane' + key);
    pane.addEventListener('dragenter', (e) => {
      if (!e.dataTransfer || ![...e.dataTransfer.types].includes('Files')) return;
      e.preventDefault();
      $('dropTarget').textContent = key === 'A' ? 'Файл 1' : 'Файл 2';
      overlay.classList.remove('hidden');
    });
    pane.addEventListener('dragover', (e) => e.preventDefault());
    pane.addEventListener('drop', (e) => {
      e.preventDefault();
      overlay.classList.add('hidden');
      const file = e.dataTransfer.files && e.dataTransfer.files[0];
      if (!file) return;
      const p = api && api.getPathForFile ? api.getPathForFile(file) : file.path;
      if (p) openFile(key, p);
    });
  }
  overlay.addEventListener('dragleave', () => overlay.classList.add('hidden'));
  overlay.addEventListener('dragover', (e) => e.preventDefault());

  if (api && api.onMenu) {
    api.onMenu((action) => {
      if (action === 'open-a') pickFile('A');
      else if (action === 'open-b') pickFile('B');
      else if (action === 'refresh') recalc();
      else if (action === 'export') exportCsv();
    });
  }
}

async function exportCsv() {
  const res = await callMain('exportCsv', { threshold: state.threshold / 100 });
  if (res && res.ok) setStatus('Сохранено: ' + res.path);
  else if (res && res.canceled) setStatus('Экспорт отменён');
  else if (res && res.error) setStatus('Ошибка экспорта: ' + res.error);
}

// ---------------------------------------------------------------------------
// Старт
// ---------------------------------------------------------------------------

if (api) {
  api.ready().then((payload) => {
    bindUi();
    const pre = (payload && payload.preload) || [];
    if (pre[0]) openFile('A', pre[0]);
    if (pre[1]) openFile('B', pre[1]);
  });
} else {
  bindUi();
}

window.__sravnenie = { state, openFile, recalc, applyPair };
