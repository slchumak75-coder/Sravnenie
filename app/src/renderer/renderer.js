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
const MATCH_COL_WIDTH = 96; // значок процента: крупнее исходного, но не громоздкий
const GUTTER_WIDTH = 38;
// Шрифт таблицы можно уменьшить/увеличить кнопками A− / A+ (в 1.5 раза по умолчанию)
const FONT_SCALES = [0.5, 0.6, 0.65, 0.75, 1, 1.25];
// По умолчанию — 100 %, как в Excel; вписывание в ширину делает авто-масштаб
// (он один на всю панель и не искажает пропорции прайса).
const DEFAULT_SCALE_INDEX = 4;
// Насколько текст ЯЧЕЙКИ крупнее, чем в файле (пользователь: «увеличь шрифты
// на 50 % в рамках отображаемых ячеек»). Фото при этом уменьшаются в те же
// 1,5 раза, чтобы по-прежнему помещаться в свою ячейку и не растягивать строки.
const CELL_TEXT_BOOST = 1.5;
// средняя ширина символа Times New Roman при кегле 12px (для min-width колонки)
let FONT_W = 5.4;
// ширина одного «символа Excel» в px при 100 % (8,43 символа ≈ 64 px)
const CHAR_PX = 7.2;

const state = {
  A: makeSide(),
  B: makeSide(),
  threshold: 60,
  imageCache: new Map(),
  splitRatio: 0.5,
  scaleIndex: DEFAULT_SCALE_INDEX,
  // поиск-фильтр по таблице (своя строка поиска на каждую панель)
  query: { A: '', B: '' },
  baseFontPx: 12,
};

function makeSide() {
  return {
    file: null,
    model: null,
    products: [],
    byRow: new Map(), // "sheetIndex:row" -> [productIndex]
    imgByRow: new Map(), // "sheetIndex:row" -> [imgIndex] (картинки могут «висеть» без ячейки)
    imageSizes: [], // [w, h] по индексу картинки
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
    side.imgByRow = new Map();
    side.imgByCell = new Map();
    // .xlsx/.xls рисуют картинку поверх сетки: строка/колонка у неё своя,
    // поэтому индексируем все картинки листа, даже если в ячейке их нет
    (side.model.sheets || []).forEach((sh, si) => {
      for (const im of sh.images || []) {
        const k = si + ':' + im.row;
        if (!side.imgByRow.has(k)) side.imgByRow.set(k, []);
        if (!side.imgByRow.get(k).includes(im.imgIndex)) side.imgByRow.get(k).push(im.imgIndex);
        // «ячейка» картинки по анкору Excel: колонка+строка, где она нарисована
        const ck = si + ':' + im.row + ':' + im.col;
        if (!side.imgByCell.has(ck)) side.imgByCell.set(ck, []);
        side.imgByCell.get(ck).push(im.imgIndex);
      }
      for (const row of sh.rows || []) {
        for (const cell of row.cells || []) {
          for (const ii of cell.img || []) {
            const k = si + ':' + row.r;
            if (!side.imgByRow.has(k)) side.imgByRow.set(k, []);
            if (!side.imgByRow.get(k).includes(ii)) side.imgByRow.get(k).push(ii);
          }
        }
      }
    });
    side.imageSizes = res.imageSizes || [];
    side.byRow = side.byRow || new Map();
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
  // У каждого листа свой набор колонок и своя ширина — иначе на листах с
  // «коротким» набором появлялись пустые колонки-«квадратики».
  const colsBySheet = model.sheets.map((sh) => (sh.rows.length ? computeVisibleCols(sh) : []));
  side.colsBySheet = colsBySheet;
  const allCols = [...new Set(colsBySheet.flat())].sort((a, b) => a - b);
  side.visibleCols = allCols;

  // ---- Ширины колонок: «фотография» прайса --------------------------------
  // Ширина колонки = ширина из файла Excel (в «символах» × 7,2 px), без
  // подгонки под содержимое: иначе широкий текст растягивал колонки и
  // таблицы «разбегались». Единственное исключение — колонка фотографий:
  // ей даём минимум, чтобы фото было видно.
  const gridWidth = panelWidth(sideKey);
  const avail = Math.max(240, gridWidth - GUTTER_WIDTH - MATCH_COL_WIDTH - 2);
  const skips = model.sheets.map((sh, si) => buildColSkip(sh, colsBySheet[si] || []));
  side.sheetCols = model.sheets.map((sh, si) => (colsBySheet[si] || []).filter((c) => !skips[si].has(c)));
  side.sheetColPx = new Map();
  const CHAR_W = 7.2;     // px на «символ Excel» при 100 %
  const PHOTO_MIN = 92;   // минимум для колонки с фото, чтобы картинку было видно

  for (let si = 0; si < model.sheets.length; si++) {
    const sh = model.sheets[si];
    if (!sh.rows.length) continue;
    const cols = side.sheetCols[si];
    if (!cols.length) continue;
    // Есть ли в столбце реальные данные (нужно для «нулевых» ширин)
    const dataCols = new Set();
    for (const row of sh.rows) {
      for (const cell of row.cells) {
        if ((cell.v !== null && cell.v !== undefined && cell.v !== '') || (cell.img && cell.img.length)) dataCols.add(cell.c);
      }
    }
    const exact = cols.map((c) => {
      let wChars = sh.colWidths[c] !== undefined ? sh.colWidths[c] : (sh.defaultColWidth || 8.43);
      // в файле ширина может быть «нулевой» (0.03 символа), а данные в столбце
      // есть — тогда берём нормальную ширину, иначе столбец нечитаем
      if (wChars <= 0.6 && dataCols.has(c)) wChars = sh.defaultColWidth || 8.43;
      let w = Math.round(wChars * CHAR_W) + 4;
      const isPhotoCol = (sh.layout && sh.layout.photoCol === c) || hasPhoto(sideKey, sh, c);
      if (isPhotoCol) w = Math.max(w, PHOTO_MIN);
      return Math.max(24, w);
    });
    side.sheetColPx.set(si, new Map(cols.map((c, i) => [c, exact[i]])));
  }
  // Выравниваем листы по смыслу колонок (см. syncSheetLayouts) — после этого
  // у всех листов одинаковые ширины одинаковых по смыслу столбцов.
  syncSheetLayouts(side, model);
  // Общий авто-масштаб панели: подгоняем САМЫЙ ШИРОКИЙ лист по ширине панели
  // и применяем ко всем листам — так таблицы не «прыгают» при переходе.
  let maxSum = 0;
  for (const [, map] of side.sheetColPx) {
    const sum = [...map.values()].reduce((a, b) => a + b, 0);
    maxSum = Math.max(maxSum, sum);
  }
  // Авто-подгонка по ширине панели: ужимать таблицу больше чем на четверть
  // НЕЛЬЗЯ — иначе «мелкий шрифт, ничего не видно» (проценты и текст
  // невозможно прочитать). Лучше пусть таблица прокручивается вправо.
  side.autoScale = maxSum > avail ? Math.max(0.75, avail / maxSum) : 1;
  side.fitsWidth = !(maxSum * side.autoScale > avail + 1);
  if (window.__debugRender) {
    console.log('[cols] ' + sideKey + ' widest=' + maxSum + ' avail=' + avail + ' auto=' + side.autoScale.toFixed(3));
  }

  // совместимость со старым кодом (подсветка/мост)
  const allColsW = side.sheetCols[0] || allCols;
  const colPx = allColsW.map((c) => side.sheetColPx.get(0).get(c) || 60);
  side.colPx = colPx;
  side.colPxByCol = new Map(allCols.map((c, i) => [c, colPx[i]]));

  const sheetsWithRows = model.sheets.filter((sh) => sh.rows.length > 2);
  model.sheets.forEach((sheet, sheetIndex) => {
    if (!sheet.rows.length) return;
    const visibleCols = colsBySheet[sheetIndex] || [];
    const table = document.createElement('table');
    table.className = 'grid-table';
    table.dataset.sheet = String(sheetIndex);
    // Масштаб (CSS zoom на обёртке листа): px остаются «логическими», поэтому
    // доли колонок и высоты строк такие же, как в Excel.
    table.style.setProperty('--font-scale', String(FONT_SCALES[state.scaleIndex]));
    table.style.fontSize = Math.round(state.baseFontPx * CELL_TEXT_BOOST * FONT_SCALES[state.scaleIndex]) + 'px';
    const colgroup = document.createElement('colgroup');
    const gc = document.createElement('col');
    gc.style.width = GUTTER_WIDTH + 'px';
    colgroup.appendChild(gc);
    const mc = document.createElement('col');
    mc.style.width = MATCH_COL_WIDTH + 'px';
    colgroup.appendChild(mc);
    // Колонки листа ставим в «эталонном» порядке (фото → наименование → цвет →
    // цены → прочее), а ширину берём из выровненной карты: так таблицы всех
    // листов идут столбец в столбец, как один и тот же прайс.
    const sheetPxMap = side.sheetColPx.get(sheetIndex) || new Map();
    const layout = sheet.layout || {};
    const shownCols = visibleCols.filter((c) => !skips[sheetIndex].has(c));
    const orderedCols = orderSheetCols(sheet, shownCols);
    orderedCols.forEach((c) => {
      const col = document.createElement('col');
      col.dataset.c = String(c);
      col.style.width = (sheetPxMap.get(c) || 60) + 'px';
      colgroup.appendChild(col);
    });
    table.appendChild(colgroup);
    const tbody = document.createElement('tbody');
    // Масштаб листа: zoom применяется к обёртке, поэтому таблица остаётся
    // ровной «фотографией» Excel, просто меньше/больше целиком.
    const zoomBox = document.createElement('div');
    zoomBox.className = 'sheet-zoom';
    zoomBox.dataset.sheet = String(sheetIndex);
    // общий авто-масштаб для ВСЕХ листов панели: тогда таблицы не «прыгают»
    // по крупности при переходе с листа на лист
    const sheetAuto = side.autoScale || 1;
    zoomBox.style.zoom = String(Number((FONT_SCALES[state.scaleIndex] * sheetAuto).toFixed(3)));
    zoomBox.appendChild(table);
    grid.appendChild(zoomBox);
    side.sheetShown = side.sheetShown || new Map();
    side.sheetShown.set(sheetIndex, shownCols);
    // Шапка-«указатель»: файл/лист и подпись над КАЖДЫМ столбцом таблицы.
    tbody.appendChild(makeColumnsHeadRow(sideKey, sheet, orderedCols));
    tbody.appendChild(makeColumnLabelsRow(sheet, orderedCols));
    const mergeStart = new Map();
    for (const m of sheet.merges || []) mergeStart.set(m.r0 + ',' + m.c0, m);
    const rowMap = new Map();
    for (const row of sheet.rows) rowMap.set(row.r, row);
    const rowHeightCache = new Map();

    // Какие строки реально попадут в таблицу (скрытые/пустые пропускаются).
    // Без этой карты rowSpan считался по «модельным» строкам, а скрытые строки
    // не рисуются — объединение накрывало ЛИШНЮЮ видимую строку, её первая
    // ячейка уезжала на колонку вправо: это и были «пляшущие» столбцы.
    const renderedRows = [];
    for (let rr = 0; rr < sheet.rows.length; rr++) {
      const rr0 = sheet.rows[rr];
      if (rr0.hidden) continue;
      if (!rr0.cells.length && !rr0.height) continue;
      renderedRows.push(rr);
    }
    const renderIdxOf = new Map(renderedRows.map((rr, i) => [rr, i]));
    // Сколько отрисованных строк идёт ДО модельной строки rr.
    const renderedBefore = new Array(sheet.rows.length + 1).fill(0);
    for (let rr = 0, k = 0; rr < sheet.rows.length; rr++) {
      renderedBefore[rr] = k;
      if (renderIdxOf.has(rr)) k++;
    }
    renderedBefore[sheet.rows.length] = renderedRows.length;
    // Сколько ОТРИСОВАННЫХ строк накрывает rowSpan ячейки строки rr (mr —
    // конец объединения в модельных строках).
    const spanInRender = (rr, mr) => {
      const end = Math.min(rr + mr, sheet.rows.length - 1);
      return renderedBefore[end + 1] - renderedBefore[rr];
    };
    // Сумма высот ОТРИСОВАННЫХ строк, которые накрывает rowSpan: на неё
    // опираемся при вписывании фото, иначе фото вылезало за низ объединения.
    const spanHeightPx = (rIdx, rowSpan) => {
      let h = 0;
      for (let k = 0; k < rowSpan && rIdx + k < renderedRows.length; k++) {
        h += rowHeightPx(model, sheet, sheet.rows[renderedRows[rIdx + k]]);
      }
      return h;
    };
    // «Занятые» колонки: карту заполняем ПО ХОДУ отрисовки — только теми
    // rowSpan-ами, которые реально нарисованы (иначе смещение из-за скрытых
    // колонок и переупорядочивания). Это ключ к ровным столбцам.
    const rowSpanBusy = new Map(); // индекс строки в sheet.rows -> Set(col)
    for (let rr = 0; rr < sheet.rows.length; rr++) rowSpanBusy.set(rr, new Set());

    for (let rowIdx = 0; rowIdx < sheet.rows.length; rowIdx++) {
      const row = sheet.rows[rowIdx];
      if (row.hidden) continue;
      // пустые строки без явной высоты не рисуем: они не несут информации и
      // сильно замедляют построение DOM на листах вида «Счёт» или «TDSheet»
      if (!row.cells.length && !row.height) continue;
      const busyCols = rowSpanBusy.get(row.r) || new Set();
      const tr = document.createElement('tr');
      // высота строки — как в прайсе (из файла), масштабируется вместе со шрифтом
      const rowPx = rowHeightPx(model, sheet, row);
      tr.dataset.side = sideKey;
      tr.dataset.sheet = sheetIndex;
      tr.dataset.row = row.r;
      // текст строки — для поиска-фильтра: ячейки через «│», чтобы цифры
      // соседних колонок не склеивались в ложные совпадения (8,4 + 10,08 ≠ 8,410,08)
      tr.dataset.text = row.cells
        .map((c) => (c.v === null || c.v === undefined ? '' : String(c.v)))
        .join(' │ ')
        .toLowerCase();
      const gutter = document.createElement('td');
      gutter.className = 'gutter';
      gutter.textContent = String(row.r + 1);
      tr.appendChild(gutter);
      const act = document.createElement('td');
      act.className = 'check-col sticky-left';
      tr.appendChild(act);

      // ---- Ячейки строки --------------------------------------------------
      // Модель уже убрала «поглощённые» ячейки объединений, поэтому здесь
      // позиция определяется НЕ номером колонки, а последовательным
      // потреблением ячеек (как это делает сам Excel):
      //   1) сортируем ячейки по номеру столбца;
      //   2) идём по видимым колонкам и ставим ячейку только тогда, когда её
      //      номер совпал с текущей колонкой;
      //   3) ячейка занимает colSpan видимых колонок, они «съедаются».
      // Так объединения и скрытые/служебные столбцы не сдвигают строку.
      const rowCells = row.cells.slice().sort((a, b) => a.c - b.c);
      let ci = 0;
      let pos = 0;
      let guard = 0;
      const total = orderedCols.length;
      while (pos < total && guard++ < total * 4) {
        const col = orderedCols[pos];
        // пропускаем ячейки, чьи столбцы уже позади (в скрытых/пропущенных)
        while (ci < rowCells.length && rowCells[ci].c < col) ci++;
        let cell = null;
        if (ci < rowCells.length && rowCells[ci].c === col) {
          cell = rowCells[ci];
          ci++;
        }
        const anchoredHere = side.imgByCell.get(sheetIndex + ':' + row.r + ':' + col) || [];
        // Колонка занята объединением из строки выше — ячейку НЕ создаём:
        // её место уже занимает td из верхней строки (иначе строка съезжает).
        if (busyCols.has(col)) { pos++; continue; }
        if (!cell && !anchoredHere.length) {
          // пустая ячейка — просто место в сетке
          tr.appendChild(document.createElement('td'));
          pos++;
          continue;
        }
        const td = document.createElement('td');
        // сколько ВИДИМЫХ колонок займёт ячейка
        let span = 1;
        if (cell && cell.mc) {
          span = 1;
          for (let k = pos + 1; k < total; k++) {
            const cc = orderedCols[k];
            // ячейка занимает столбцы, входящие в её объединение,
            // но останавливается там, где начинается следующая ячейка
            if (cc <= cell.c + cell.mc && !(ci < rowCells.length && rowCells[ci].c === cc)) span++;
            else break;
          }
        }
        if (span > 1) td.colSpan = span;
        // rowSpan — в ОТРИСОВАННЫХ строках (скрытые строки не считаются)
        let rowSpan = 1;
        if (cell && cell.mr) rowSpan = spanInRender(row.r, cell.mr);
        if (rowSpan > 1) td.rowSpan = rowSpan;
        if (cell) styleCell(td, cell, model);
        // «квадратики»: пустая ячейка с заливкой не несёт информации
        if (cell && (cell.v === null || cell.v === undefined || cell.v === '') && !cell.mr && !cell.mc) {
          td.style.background = '';
          td.style.borderLeft = td.style.borderRight = td.style.borderTop = td.style.borderBottom = '';
        }
        const rowImgs = (((cell && cell.img && cell.img.length) ? cell.img : anchoredHere) || []).slice(0, 1);
        if (rowImgs.length) {
          td.classList.add('img-cell');
          const box = document.createElement('div');
          box.className = 'img-box';
          box.dataset.img = String(rowImgs[0]);
          box.dataset.side = sideKey;
          box.dataset.title = (cell ? displayText(cell, model) : '') || '';
          const img = document.createElement('img');
          img.alt = '';
          img.draggable = false;
          img.loading = 'eager';
          img.decoding = 'sync';
          // Строки, накрытые фото, могут быть скрыты/отсутствовать в модели —
      // подставляем пустую строку, иначе rowHeightPx падает на row.cells.
      const anchorH = anchorRowSpanPx(sideKey, model, rowImgs[0], (rr) => rowHeightPx(model, sheet, rowMap.get(rr) || { height: 0, cells: [], r: rr }));
          const boxH = anchorH || rowPx;
          const colWidthPx = sheetPxMap.get(col) || 60;
          const boxSize = imgBoxPx(sideKey, model, rowImgs[0], boxH, colWidthPx);
          // В Excel фото выровнены ПО ЦЕНТРУ колонки и не шире её. Если давать
          // каждому фото его «анкорную» ширину, картинки разной ширины
          // выглядят как «пляшущие» столбцы. Поэтому ширина = минимум(анкор,
          // колонка), высота — по пропорциям; всё центрируется CSS-ом.
          const maxW = Math.max(24, colWidthPx - 8);
          const spanH = rowSpan > 1 ? spanHeightPx(renderIdxOf.get(row.r), rowSpan) : rowPx;
          const maxH = Math.max(14, spanH - 4);
          const scaleToFit = Math.min(1, maxW / Math.max(1, boxSize.w), maxH / Math.max(1, boxSize.h));
          const fw = Math.max(16, Math.round(boxSize.w * scaleToFit));
          const fh = Math.max(12, Math.round(boxSize.h * scaleToFit));
          box.style.width = Math.min(fw, maxW) + 'px';
          box.style.height = Math.min(fh, maxH) + 'px';
          box.appendChild(img);
          td.appendChild(box);
          loadImage(sideKey, rowImgs[0], img);
        }
        if (cell && cell.v !== null && cell.v !== undefined && cell.v !== '') {
          td.textContent = displayText(cell, model);
        }
        // запоминаем, какие колонки накрывает эта ячейка — для следующих
        // ОТРИСОВАННЫХ строк (скрытые строки в таблице отсутствуют, а номер
        // строки в rowSpan считается по отрисованным строкам)
        if (cell && cell.mr && rowSpan > 1) {
          const rIdx = renderIdxOf.get(row.r);
          for (let k = 1; k < rowSpan && rIdx + k < renderedRows.length; k++) {
            const busyNext = rowSpanBusy.get(renderedRows[rIdx + k]);
            if (busyNext) for (let j = 0; j < span; j++) busyNext.add(orderedCols[pos + j]);
          }
        }
        tr.appendChild(td);
        pos += span;
      }
      // добиваем строку пустыми ячейками, чтобы все строки были одинаковой
      // ширины (занятые rowSpan-ом колонки пропускаем — они уже накрыты)
      while (pos < total) {
        const col = orderedCols[pos];
        if (!busyCols.has(col)) tr.appendChild(document.createElement('td'));
        pos++;
      }
      if (rowPx) tr.style.height = rowPx + 'px';
      tbody.appendChild(tr);
      side.rowsEl.set(sheetIndex + ':' + row.r, tr);
    }
    table.appendChild(tbody);
    // отладка: число ячеек в строке должно совпадать с числом колонок
    if (window.__debugRender) {
      const first = tbody.querySelector('tr[data-row]');
      if (first) console.log('[render] ' + sideKey + ' s' + sheetIndex + ' cols=' + (2 + shownCols.length) + ' cells=' + first.children.length);
    }
  });

  // масштаб применяем ПОСЛЕ расчёта ширин: он компенсирует нехватку места
  applyScale(grid, sideKey);
  updateScaleLabel();
  applyFilter(sideKey);
  setPaneHeader(sideKey);
  const info = $('info' + sideKey);
  info.textContent = side.model
    ? `${side.model.sheets.filter((s) => s.rows.length > 2).length} лист(ов) · ${side.products.length} позиций`
    : '';
}

/**
 * Первая строка шапки: «Файл: … · Лист: …» на всю ширину таблицы.
 */
function makeColumnsHeadRow(sideKey, sheet, orderedCols) {
  const side = state[sideKey];
  const tr = document.createElement('tr');
  tr.className = 'cols-head';
  const info = document.createElement('td');
  info.colSpan = 2 + orderedCols.length;
  info.className = 'cols-head-info';
  const fileName = side && side.file ? side.file.name : '';
  info.textContent = `Файл: ${fileName}   ·   Лист: ${sheet.name}`;
  info.title = info.textContent;
  tr.appendChild(info);
  return tr;
}

/**
 * Вторая строка шапки: подпись над КАЖДЫМ столбцом — ширина подписи равна
 * ширине столбца, поэтому она стоит ровно над ним. Текст берём из шапки
 * прайса; где заголовка нет — «столбец N».
 */
function makeColumnLabelsRow(sheet, orderedCols) {
  const tr = document.createElement('tr');
  tr.className = 'cols-labels';
  const labels = columnLabels(sheet);
  for (const c of orderedCols) {
    const td = document.createElement('td');
    td.className = 'col-label';
    td.dataset.c = String(c);
    td.textContent = labels.get(c) || `столбец ${c + 1}`;
    td.title = td.textContent;
    tr.appendChild(td);
  }
  return tr;
}

/** Заголовки столбцов листа: номер столбца → текст из строки шапки прайса. */
function columnLabels(sheet) {
  const L = sheet.layout || {};
  const map = new Map();
  if (L.headerRow === undefined || L.headerRow === null) return map;
  const row = (sheet.rows || []).find((r) => r.r === L.headerRow);
  if (!row) return map;
  for (const cell of row.cells) {
    const v = cell.v === null || cell.v === undefined ? '' : String(cell.v).trim();
    if (v) map.set(cell.c, v);
  }
  return map;
}

function computeVisibleCols(modelOrSheet) {
  // Для таблицы «на лист» набор колонок считается по одному листу: у листов
  // .xls разные наборы (ЗАМКИ 1,2,4..8,14,15; ЦИФРЫ 0..13), и общий набор
  // добавлял пустые колонки-«квадратики» на каждом листе.
  const single = !!modelOrSheet.rows;
  const model = single ? { sheets: [modelOrSheet] } : modelOrSheet;
  // Набор столбцов определяем по СОДЕРЖИМОМУ, а не по ширине:
  // у .xls COLINFO часто задаёт ширину для столбцов вплоть до 256,
  // и по ширине в таблицу попадают десятки пустых колонок.
  const info = new Map(); // c -> { sheets:Set, hiddenSheets:Set, content:bool, boolOnly:bool }
  const bump = (c) => {
    let e = info.get(c);
    if (!e) info.set(c, (e = { sheets: new Set(), hidden: new Set(), content: false, onlyBool: true, values: 0, text: 0, merges: 0 }));
    return e;
  };
  model.sheets.forEach((sh, si) => {
    if (!sh.rows.length) return;
    const hidden = new Set(sh.hiddenCols || []);
    // ВАЖНО: сами по себе «нулевые» ширины НЕ означают скрытый столбец.
    // В новых вкладках (Лист1…Лист4) Excel пишет всем колонкам ширину
    // 0.03 символа, а данные в них есть — раньше из-за этого лист рисовался
    // без колонок вообще (2 вместо 10). Скрытым считаем только то, что
    // помечено в файле как скрытое (hiddenCols).
    for (const row of sh.rows) {
      for (const cell of row.cells) {
        // колонка только с фотографиями (в ДДФ это колонка A) — тоже контент
        if (cell.img && cell.img.length) {
          const ei = bump(cell.c);
          ei.sheets.add(si);
          ei.content = true;
          ei.hasImage = true;
          if (hidden.has(cell.c)) ei.hidden.add(si);
        }
        if (cell.v === null || cell.v === undefined || cell.v === '') continue;
        const e = bump(cell.c);
        e.sheets.add(si);
        if (hidden.has(cell.c)) e.hidden.add(si);
        e.content = true;
        e.values++;
        if (cell.t === 's') e.text++;
        if (cell.t !== 'b') e.onlyBool = false;
      }
    }
    // объединения тоже занимают столбцы
    for (const m of sh.merges || []) {
      for (let c = m.c0; c <= m.c1; c++) {
        const e = bump(c);
        e.sheets.add(si);
        e.merges++;
        if (hidden.has(c)) e.hidden.add(si);
      }
    }
  });
  const out = [];
  let last = -1;
  for (const c of [...info.keys()].sort((a, b) => a - b)) {
    const e = info.get(c);
    if (!e.content) continue;             // пустой столбец
    if (e.hidden.size === e.sheets.size) continue; // скрыт везде, где есть данные
    if (e.onlyBool) continue;             // только булевы остатки формул
    out.push(c);
    last = c;
  }
  // Колонка-«украшение»: значений почти нет (или нет вовсе), а объединений
  // много — это пустые квадратики справа («Примечание» в НАВЕСНЫХ и т.п.).
  for (let i = out.length - 1; i >= 0; i--) {
    const c = out[i];
    const e = info.get(c);
    if (e.hasImage) continue;
    if (e.merges > 0 && e.values <= 2) out.splice(i, 1);
  }
  return out;
}

/** Применить текущий масштаб шрифта к таблице (вызывается при каждой перерисовке). */
function applyScale(grid, sideKey) {
  // итоговый масштаб = кнопки A−/A+ × авто-подгонка листа под ширину панели.
  // zoom применяется к обёртке листа, поэтому вся «фотография» прайса
  // уменьшается целиком — колонки не разъезжаются.
  const base = FONT_SCALES[state.scaleIndex];
  grid.style.setProperty('--font-scale', String(base));
  const auto = (state[sideKey] && state[sideKey].autoScale) || 1;
  for (const box of grid.querySelectorAll('.sheet-zoom')) {
    const z = Number((base * auto).toFixed(3));
    box.style.zoom = String(z);
    // значок совпадения компенсирует этот zoom, чтобы процент не мельчал
    box.style.setProperty('--sheet-zoom', String(z));
  }
}

/**
 * Подпись масштаба — ТОЛЬКО выбранный пользователем масштаб (кнопки A−/A+).
 * Авто-подгонку в подписи не показываем: «100% → 75%» только путало.
 */
function updateScaleLabel() {
  const label = $('scaleLabel');
  if (!label) return;
  label.textContent = Math.round(FONT_SCALES[state.scaleIndex] * 100) + '%';
  label.title = 'Масштаб таблицы (A− / A+)';
}

/** Уменьшить (−1) или увеличить (+1) шрифт таблиц и перерисовать обе панели. */
function changeScale(dir) {
  const next = Math.min(FONT_SCALES.length - 1, Math.max(0, state.scaleIndex + dir));
  if (next === state.scaleIndex) return;
  state.scaleIndex = next;
  // ширина символа для расчёта колонок пропорциональна кеглю
  FONT_W = 5.4 * FONT_SCALES[state.scaleIndex] / FONT_SCALES[DEFAULT_SCALE_INDEX];
  rowImgCache.A.clear();
  rowImgCache.B.clear();
  for (const sideKey of ['A', 'B']) {
    if (state[sideKey].model) renderSide(sideKey);
  }
  updateChips();
  updateScaleLabel();
}
/**
 * Какие колонки на каких листах не показывать.
 * В .xls «0» и «false» — остатки формул, а «Примечание» часто пустая.
 * Такие колонки дают пустые рамки-«квадратики».
 */
function buildColSkip(sh, visibleCols) {
  const skip = new Set();
  for (const c of visibleCols) {
      let vals = 0;
      let zeros = 0;
      let bools = 0;
      let texts = 0;
      let imgs = 0;
      let longest = 0;
      for (const row of sh.rows) {
        for (const cell of row.cells) {
          if (cell.c !== c) continue;
          if (cell.img && cell.img.length) imgs++;
          if (cell.v === null || cell.v === undefined || cell.v === '') continue;
          vals++;
          if (cell.t === 'n' && Number(cell.v) === 0) zeros++;
          else if (cell.t === 'b') bools++;
          else if (cell.t === 's') { texts++; longest = Math.max(longest, String(cell.v).length); }
        }
      }
      // пустая колонка (только картинки учтены отдельно) или «только нули/false»
      if (!imgs && (vals === 0 || zeros + bools === vals)) skip.add(c);
      // «Примечание»-пустышка: одно короткое слово в заголовке и больше ничего
      else if (!imgs && vals === 1 && texts === 1 && longest <= 20) skip.add(c);
    }
  return skip;
}
/** Доля строк листа, где в колонке есть значение (для оценки «важности»). */
function colFill(sh, c) {
  const rows = sh.rows.length || 1;
  let n = 0;
  for (const row of sh.rows) {
    const cell = row.cells.find((x) => x.c === c);
    if (cell && cell.v !== null && cell.v !== undefined && cell.v !== '') n++;
  }
  return n / rows;
}
/** Числовая ли колонка (цены, количества): такие не переносим по словам. */
function isNumericCol(model, col) {
  let nums = 0;
  let others = 0;
  for (const sh of model.sheets) {
    for (const row of sh.rows) {
      const cell = row.cells.find((x) => x.c === col);
      if (!cell || cell.v === null || cell.v === undefined || cell.v === '') continue;
      if (cell.t === 'n') nums++;
      else others++;
    }
  }
  return nums > 0 && others === 0;
}

/** Порядок колонок листа в таблице: как в прайсе, но семантические — первыми. */
function orderSheetCols(sheet, cols) {
  const L = sheet.layout;
  if (!L || L.nameCol === undefined || L.nameCol < 0) return cols;
  // порядок: фото → наименование → цвет → цены → «хвост» (как в прайсе)
  const tail = cols.filter((c) => c !== L.photoCol && c !== L.nameCol && c !== L.colorCol && !(L.priceCols || []).includes(c))
    .sort((a, b) => a - b);
  const order = [];
  for (const c of [L.photoCol, L.nameCol, L.colorCol, ...(L.priceCols || []), ...tail]) {
    if (c !== undefined && c !== null && c >= 0 && cols.includes(c) && !order.includes(c)) order.push(c);
  }
  return order;
}

/**
 * Выравнивает раскладку листов по «смыслу» колонок, чтобы таблицы разных
 * листов стояли столбец в столбец, как один и тот же прайс.
 *
 * Порядок «эталонного» шаблона: [фото] [наименование] [цвет] [цены…] [остальное]
 * Номера колонок при этом сохраняются (по ним ищутся картинки и цены),
 * но ширина колонок берётся из эталона, чтобы столбцы не «разъезжались».
 */
function syncSheetLayouts(side, model) {
  const sheets = model.sheets.filter((sh) => sh.rows.length && sh.layout && sh.layout.nameCol >= 0);
  if (!sheets.length) return;
  // Эталон — самый «полный» лист (наибольшая сумма ширин показанных колонок).
  let ref = sheets[0];
  let refW = -1;
  for (const sh of sheets) {
    const si = model.sheets.indexOf(sh);
    const map = side.sheetColPx.get(si) || new Map();
    const w = [...map.values()].reduce((a, b) => a + b, 0);
    if (w > refW) { refW = w; ref = sh; }
  }
  const refIdx = model.sheets.indexOf(ref);
  const refMap = side.sheetColPx.get(refIdx) || new Map();
  const refL = ref.layout;
  // Позиция колонки в шаблоне: 0 — фото, 1 — наименование, 2 — цвет,
  // 3.. — цены по порядку, 100+ — всё остальное (по номеру).
  // Слоты: 0 фото, 1 наименование, 2 цвет, 3+р — цены, 50+к — «хвост»
  // (заказ, остаток, примечание…). Хвост выравниваем по ПОРЯДКУ, а не по
  // номеру столбца: на одном листе это K, на другом — L.
  const tailOrder = (sh) => {
    const L = sh.layout;
    const out = [];
    const pcs = L.priceCols || [];
    const maxPrice = pcs.length ? Math.max(...pcs) : -1;
    for (const c of (side.sheetCols[model.sheets.indexOf(sh)] || [])) {
      if (c === L.photoCol || c === L.nameCol || c === L.colorCol) continue;
      if (pcs.includes(c)) continue;
      out.push(c);
    }
    return out;
  };
  const tailSlots = new Map();
  for (const sh of sheets) {
    const t = tailOrder(sh);
    t.forEach((c, i) => tailSlots.set(model.sheets.indexOf(sh) + ':' + c, i));
  }
  const slotOf = (sh, c) => {
    const L = sh.layout;
    if (c === L.photoCol) return 0;
    if (c === L.nameCol) return 1;
    if (c === L.colorCol) return 2;
    const pi = (L.priceCols || []).indexOf(c);
    if (pi >= 0) return 3 + pi;
    const ti = tailSlots.get(model.sheets.indexOf(sh) + ':' + c);
    return 50 + (ti === undefined ? 99 : ti);
  };
  const refSlots = new Map();
  for (const [c, w] of refMap) refSlots.set(slotOf(ref, c), w);
  for (const sh of sheets) {
    if (sh === ref) continue;
    const si = model.sheets.indexOf(sh);
    const map = side.sheetColPx.get(si);
    if (!map) continue;
    for (const [c, w] of map) {
      const slot = slotOf(sh, c);
      const rw = refSlots.get(slot);
      // ширина как у эталонной колонки того же смысла (но не меньше 24 px)
      if (rw && rw > 0) map.set(c, rw);
      map.set(c, Math.max(24, map.get(c)));
    }
  }
}

/** Есть ли в колонке фотографии (конкретного листа). */
function hasPhoto(sideKey, sh, col) {
  if ((sh.images || []).some((im) => im.col === col)) return true;
  for (const row of sh.rows) {
    if (row.cells.some((x) => x.c === col && x.img && x.img.length)) return true;
  }
  return false;
}

/**
 * Ширина колонки, если в ней лежат фотографии: фото должно занимать высоту
 * строки «как в прайсе», значит колонке нужна его ширина по пропорциям.
 */
function photoColWidth(sideKey, sh, col) {
  // Ширина колонки = самое широкое фото в ней (как в Excel: колонку в файле
  // и так растянули под фото). Медиана приводила к наезду фото на соседей.
  let widest = 0;
  for (const im of sh.images || []) {
    if (im.col !== col) continue;
    const anchor = anchorSizePx(sideKey, side.model, im.imgIndex);
    if (anchor && anchor.w > widest) widest = anchor.w;
  }
  return widest ? Math.min(240, Math.round(widest) + 8) : 0;
}

/** Числовая ли колонка (цены, количества): такие не переносим по словам. */
function isNumericCol(model, col) {
  let nums = 0;
  let others = 0;
  for (const sh of model.sheets) {
    for (const row of sh.rows) {
      const cell = row.cells.find((x) => x.c === col);
      if (!cell || cell.v === null || cell.v === undefined || cell.v === '') continue;
      if (cell.t === 'n') nums++;
      else others++;
    }
  }
  return nums > 0 && others === 0;
}

/** Порядок колонок листа в таблице: как в прайсе, но семантические — первыми. */

/** Есть ли в колонке фотографии (конкретного листа). */
function hasPhoto(sideKey, sh, col) {
  if ((sh.images || []).some((im) => im.col === col)) return true;
  for (const row of sh.rows) {
    if (row.cells.some((x) => x.c === col && x.img && x.img.length)) return true;
  }
  return false;
}

/**
 * Ширина колонки, если в ней лежат фотографии: фото должно занимать высоту
 * строки «как в прайсе», значит колонке нужна его ширина по пропорциям.
 */
function photoColWidth(sideKey, sh, col) {
  const side = state[sideKey];
  // размеры берём из анкора: именно так фото нарисовано в прайсе
  let need = 0;
  let seen = 0;
  for (const im of sh.images || []) {
    if (im.col !== col) continue;
    if (seen++ >= 60) break;
    const anchor = anchorSizePx(sideKey, side.model, im.imgIndex);
    if (!anchor) continue;
    need = Math.max(need, Math.min(anchor.w, 160) + 6);
  }
  return need;
}

/** Ширина панели в px (окно ещё не показано → берём размер окна). */
function panelWidth(sideKey) {
  const grid = $('grid' + sideKey);
  const wrap = $('wrap' + sideKey);
  const el = grid || wrap;
  const w = el && el.clientWidth ? el.clientWidth : Math.floor(window.innerWidth * state.splitRatio) - 8;
  return Math.max(240, w);
}

function colWidthPx(modelOrSheet, c) {
  // Ширину считаем по КОНКРЕТНОМУ листу: у «Цифр и прочего» и «Замков» одни и
  // те же номера колонок означают разное, и общий максимум раздувал таблицу.
  const sheets = modelOrSheet.sheets ? modelOrSheet.sheets : [modelOrSheet];
  let maxW = 0;
  let longestWord = 0;
  for (const sh of sheets) {
    if (sh.colWidths[c] !== undefined && sh.colWidths[c] > maxW) maxW = sh.colWidths[c];
    for (const row of sh.rows) {
      const cell = row.cells.find((x) => x.c === c);
      if (!cell || cell.v === null || cell.v === undefined || cell.v === '') continue;
      // Самое длинное СЛОВО не должно переноситься по буквам; числа
      // («60,96») тоже считаем словами — иначе они ломаются на две строки.
      const txt = typeof cell.v === 'number' ? displayNumber(cell.v) : String(cell.v);
      for (const word of txt.split(/\s+/)) longestWord = Math.max(longestWord, word.length);
    }
  }
  // ширина из файла: не больше 200 px (иначе колонка-фото раздувается)
  const fromFile = Math.min(200, Math.round(maxW * CHAR_PX) + 6);
  const byContent = Math.round(longestWord * FONT_W) + 8;
  return Math.max(36, Math.min(320, Math.max(fromFile, byContent)));
}

/**
 * Подсказка по высоте строки: если в строке есть картинка, строка должна быть
 * не ниже «читаемой» картинки (как в прайсе, где товар — это фото + текст).
 * В файлах высота строк с фото уже задана, но в .xls часть строк без height.
 */
function cellHeightHint(row, visibleCols, model, sideKey) {
  const sheet = model.sheets[Number(row.sheetIndex)] || null;
  if (!sheet) return 0;
  if (!(sideKey in rowImgCache)) rowImgCache[sideKey] = new Map();
  const cache = rowImgCache[sideKey];
  const key = Number(row.sheetIndex) + ':' + row.r;
  if (cache.has(key)) return cache.get(key);
  let hint = 0;
  const byRow = state[sideKey] && state[sideKey].imgByRow;
  for (const cell of row.cells) {
    const idxs = (cell.img && cell.img.length) ? cell.img : (byRow && byRow.get ? byRow.get(row.r) || [] : []);
    if (!idxs.length) continue;
    const size = imageSize(model, idxs[0]);
    if (!size) continue;
    // минимальная высота — натуральная высота фото (при сильном уменьшении
    // картинка не должна превращаться в марку); строки с высотой из файла
    // всё равно останутся «как в прайсе»
    hint = Math.max(hint, Math.min(220, Math.max(28, Math.round(size.h))));
  }
  cache.set(key, hint);
  return hint;
}

/** Натуральный размер картинки в пикселях (приходит из главного процесса). */
function imageSize(model, imgIndex) {
  const sideKey = state.A.model === model ? 'A' : 'B';
  const sizes = state[sideKey] && state[sideKey].imageSizes;
  if (!sizes || !sizes[imgIndex]) return null;
  const [w, h] = sizes[imgIndex];
  return w > 0 && h > 0 ? { w, h } : null;
}

function rowHeightPx(model, sheet, row) {
  // Высоты — как в Excel: pt → px (72 pt = 96 px при 100 %). Это «фотография»
  // прайса: фото плавает поверх строк и НЕ растягивает их.
  let px = row.height && row.height > 0 ? Math.round((row.height * 96) / 72) : Math.round((15 * 96) / 72);
  // но если текст в ячейке физически не влезает в высоту из файла (Excel
  // показывает его шире строки), даём минимум под одну строку текста:
  // иначе названия «срезаются» посередине.
  let maxFont = 0;
  for (const cell of row.cells) {
    if (!cell.s || !model.styles) continue;
    const xf = model.styles.xfs[cell.s];
    const f = xf && model.styles.fonts[xf.fontId];
    if (f && f.size) maxFont = Math.max(maxFont, f.size);
  }
  if (maxFont) {
    // минимум под одну строку УВЕЛИЧЕННОГО текста, но не выше 1,5 от высоты
    // файла — чтобы лист оставался «как в Excel», а не распухал в 2 раза
    const need = Math.round(maxFont * CELL_TEXT_BOOST * 1.3) + 5;
    px = Math.max(px, Math.min(need, Math.round(px * 1.5)));
  }
  return Math.max(10, Math.min(px, 1400));
}

// кэш подсказок высоты по строкам (сбрасывается при смене масштаба)
const rowImgCache = { A: new Map(), B: new Map() };

function styleCell(td, cell, model) {
  const styles = model.styles || {};
  const xf = styles.xfs[cell.s || 0];
  if (!xf) return;
  const font = xf.font || styles.fonts[xf.fontId];
  if (font) {
    if (font.name) td.style.fontFamily = `"${font.name}", "Segoe UI", sans-serif`;
    // Кегль ставим ПРЯМО ячейке. Раньше он писался в CSS-переменную --cell-fs
    // на самой же ячейке — а переменная, объявленная на элементе, НЕ влияет на
    // его собственный font-size (только на потомков). Из-за этого все ячейки
    // рисовались базовыми 12 px и «+50 %» не применялся вовсе.
    // Коэффициенты: CELL_TEXT_BOOST (просьба «+50 %») и +5 % — поправка на
    // Times New Roman, который в Chromium мельче, чем в Excel.
    if (font.size) td.style.fontSize = Math.round(font.size * 1.05 * CELL_TEXT_BOOST) + 'px';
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

function displayNumber(v) {
  if (Number.isInteger(v)) return String(v);
  return String(Math.round(v * 100) / 100).replace('.', ',');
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

/** Крупный предпросмотр картинки из ячейки. */
function openImageViewer(sideKey, imgIndex, title) {
  const viewer = $('imgViewer');
  if (!viewer) return;
  const img = viewer.querySelector('img');
  const cap = viewer.querySelector('.img-viewer-cap');
  img.removeAttribute('src');
  cap.textContent = title || '';
  viewer.classList.remove('hidden');
  const cached = state.imageCache.get(sideKey + ':' + imgIndex);
  if (cached) {
    img.src = cached;
  } else {
    callMain('getImage', { side: sideKey, index: imgIndex }).then((res) => {
      if (!res || !res.dataUrl) return;
      state.imageCache.set(sideKey + ':' + imgIndex, res.dataUrl);
      img.src = res.dataUrl;
    });
  }
}

/**
 * Размер фото так, как оно нарисовано в прайсе (анкор Excel): высота — по
 * строкам/смещениям анкора, ширина — по пропорциям картинки.
 * Для .xlsx смещения в EMU (1 px = 9525), для .xls — в 1/1024 колонки и 1/256 строки.
 */
function anchorSizePx(sideKey, model, imgIndex) {
  const side = state[sideKey];
  const si = model.sheets.findIndex((sh) => (sh.images || []).some((im) => im.imgIndex === imgIndex));
  if (si < 0) return null;
  const sh = model.sheets[si];
  const im = (sh.images || []).find((x) => x.imgIndex === imgIndex);
  if (!im) return null;
  const rowH = (r) => {
    const row = sh.rows.find((x) => x.r === r);
    return row && row.height ? Math.round((row.height * 96) / 72) : 18;
  };
  const colW = (c) => (sh.colWidths[c] !== undefined ? Math.round(sh.colWidths[c] * CHAR_PX) + 6 : 64);
  const isXlsx = !!(im.dx2 > 4096 || im.dy2 > 4096); // EMU-порядок величин
  if (isXlsx) {
    // EMU
    const emu = (v) => v / 9525;
    let h = 0;
    if (im.row2 !== undefined && im.row2 > im.row) {
      h = rowH(im.row) - emu(im.y);
      for (let r = im.row + 1; r < im.row2; r++) h += rowH(r);
      h += emu(im.dy2);
    } else {
      h = emu(im.dy2 - im.y);
    }
    let w = 0;
    if (im.col2 !== undefined && im.col2 > im.col) {
      w = colW(im.col) - emu(im.dx1);
      for (let c = im.col + 1; c < im.col2; c++) w += colW(c);
      w += emu(im.dx2);
    } else {
      w = emu(im.dx2 - im.dx1);
    }
    if (h > 4 && w > 4) return { w: Math.round(w), h: Math.round(h) };
    return null;
  }
  // .xls: dx в 1/1024 ширины колонки, dy в 1/256 высоты строки
  let h = 0;
  if (im.row2 !== undefined && im.row2 > im.row) {
    h = rowH(im.row) * (1 - (im.dy1 || 0) / 256);
    for (let r = im.row + 1; r < im.row2; r++) h += rowH(r);
    h += rowH(im.row2) * ((im.dy2 || 0) / 256);
  } else {
    h = rowH(im.row) * (((im.dy2 || 0) - (im.dy1 || 0)) / 256);
  }
  let w = 0;
  if (im.col2 !== undefined && im.col2 > im.col) {
    w = colW(im.col) * (1 - (im.dx1 || 0) / 1024);
    for (let c = im.col + 1; c < im.col2; c++) w += colW(c);
    w += colW(im.col2) * ((im.dx2 || 0) / 1024);
  } else {
    w = colW(im.col) * (((im.dx2 || 0) - (im.dx1 || 0)) / 1024);
  }
  if (h > 4 && w > 4) return { w: Math.round(w), h: Math.round(h) };
  return null;
}

/**
 * Размер картинки на экране — «как в прайсе»: фото занимает всю высоту своей
 * строки (Excel рисует его поверх сетки), ширина — по пропорциям оригинала,
 * но не больше колонки, в которой оно лежит.
 */
/** Высота строк, которые занимает фото по анкору Excel (0, если анкора нет). */
function anchorRowSpanPx(sideKey, model, imgIndex, rowH) {
  const side = state[sideKey];
  for (let si = 0; si < model.sheets.length; si++) {
    const im = (model.sheets[si].images || []).find((x) => x.imgIndex === imgIndex);
    if (!im) continue;
    if (im.row2 === undefined || im.row2 === null || im.row2 <= im.row) return 0;
    let h = 0;
    for (let r = im.row; r <= im.row2; r++) h += rowH(r);
    return h;
  }
  return 0;
}

function imgBoxPx(sideKey, model, imgIndex, rowPx, colPx) {
  const size = imageSize(model, imgIndex);
  // «как в прайсе»: реальный размер из анкора Excel
  // «Как в прайсе» — это ПРОПОРЦИИ и масштаб фото из файла; абсолютный размер
  // пересчитываем в размер экрана (Excel ≈ 100 px на дюйм, экран ≈ 96).
  const anchor = anchorSizePx(sideKey, model, imgIndex);
  if (anchor) {
    // фото «как в Excel»: размер из анкора, по пропорциям оригинала (100→96 px на дюйм)
    const k0 = 96 / 100;
    return { w: Math.max(16, Math.round(anchor.w * k0)), h: Math.max(16, Math.round(anchor.h * k0)) };
  }
  const maxH = Math.max(24, Math.round((rowPx || 60) - 2));
  const maxW = Math.max(24, Math.round((colPx || 60) - 3));
  if (!size || !size.w || !size.h) return { w: Math.min(maxH, maxW), h: maxH };
  const scale = maxH / size.h;
  let w = Math.round(size.w * scale);
  let h = maxH;
  if (w > maxW) {
    w = maxW;
    h = Math.max(18, Math.round((size.h * w) / size.w));
  }
  return { w: Math.max(18, w), h: Math.max(18, h) };
}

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
      // В значке — только число пар и лучший процент. Цену показываем в
      // списке пар при клике (там же все ценовые колонки), в значке она мешает.
      btn.innerHTML =
        `<span class="cnt">${count}</span>` +
        `<span class="best">${Math.round(best.score * 100)}%</span>`;
      btn.title = count === 1 ? 'Показать пару' : `Найдено пар: ${count}. Нажмите для выбора`;
      btn.addEventListener('click', (ev) => {
        ev.preventDefault();
        ev.stopPropagation();
        // выбранная строка подсвечивается цветом
        markSelected(sideKey, btn.closest('tr'));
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
      if (!prev || m.score > prev.score) {
        // цену берём у найденного товара: пользователь должен видеть,
        // совпал ли не только название, но и цена
        const p = side.products[m.index];
        seen.set(m.index, { ...m, price: p && p.price !== undefined ? p.price : null });
      }
    }
  }
  return [...seen.values()].sort((a, b) => b.score - a.score);
}

/** Цена для показа: 60,96 (без «₽»: в прайсах рубли подразумеваются). */
function priceText(v) {
  if (v === null || v === undefined || v === '') return '';
  const n = Number(v);
  if (!Number.isFinite(n)) return String(v);
  return displayNumber(n);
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
    markSelected(fromSideKey, srcTr);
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
  const shown = side.sheetShown && side.sheetShown.get(product.sheetIndex);
  td.colSpan = 2 + (shown ? shown.length : side.visibleCols ? side.visibleCols.length : 0);
  const div = document.createElement('div');
  div.className = 'bridge';
  const sheetName = side.model.sheets[product.sheetIndex] ? side.model.sheets[product.sheetIndex].name : '';
  const pPrice = (product.prices && product.prices.length)
    ? ' · ' + product.prices.map((x) => esc(priceText(x.value))).join(' / ')
    : (product.price !== null && product.price !== undefined && product.price !== ''
      ? ` · цена ${esc(priceText(product.price))}`
      : '');
  const pColor = product.color ? ` · ${esc(product.color)}` : '';
  div.innerHTML =
    `<b>${esc(side.file ? side.file.name : 'файл')}</b> · лист «${esc(sheetName)}» · строка ${product.row + 1}` +
    pColor + pPrice;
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
  const priceStr = (product.prices && product.prices.length)
    ? ' · ' + product.prices.map((x) => priceText(x.value)).join(' / ')
    : (product.price !== null && product.price !== undefined && product.price !== ''
      ? ` · ${priceText(product.price)}`
      : '');
  text.textContent = `Лист «${sheetName}», строка ${product.row + 1}: ${product.name}${priceStr}`;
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
  // Шапка таблицы цен: показываем ВСЕ ценовые колонки файла, а не одну.
  // Подписи берём из шапки прайса («ЦЕНА (без НДС)», «ОПТ -10 с НДС» и т.д.).
  const priceHeads = [];
  for (const m of matches) {
    const p = other.products[m.index];
    if (!p) continue;
    for (const pr of p.prices || []) {
      if (priceHeads.length >= 4) break;
      if (!priceHeads.some((h) => h.col === pr.col && h.sheetIndex === p.sheetIndex)) {
        priceHeads.push({ col: pr.col, sheetIndex: p.sheetIndex, title: pr.title || 'Цена' });
      }
    }
    if (priceHeads.length >= 4) break;
  }
  if (priceHeads.length > 1) {
    const hdr = document.createElement('div');
    hdr.className = 'popover-prices-head';
    hdr.style.gridTemplateColumns = `repeat(${priceHeads.length}, minmax(0, 1fr))`;
    for (const h of priceHeads) {
      const hc = document.createElement('div');
      hc.className = 'ph';
      hc.textContent = h.title;
      hc.title = h.title;
      hdr.appendChild(hc);
    }
    list.appendChild(hdr);
  }
  for (const m of matches) {
    const p = other.products[m.index];
    if (!p) continue;
    const item = document.createElement('div');
    item.className = 'popover-item';
    item.title = p.name + (p.color ? ` · ${p.color}` : '');
    const sc = document.createElement('div');
    sc.className = 'score';
    sc.textContent = Math.round(m.score * 100) + '%';
    const nm = document.createElement('div');
    nm.className = 'nm';
    // наименование ЦЕЛИКОМ — переносится по словам, без обрезки
    nm.textContent = p.name + (p.color ? ` · ${p.color}` : '');
    const sh = document.createElement('div');
    sh.className = 'sheet';
    const sheetName = other.model.sheets[p.sheetIndex] ? other.model.sheets[p.sheetIndex].name : '';
    sh.textContent = `${sheetName} · стр. ${p.row + 1}`;
    // цены всех ценовых колонок этой строки
    const prWrap = document.createElement('div');
    prWrap.className = 'prices';
    prWrap.style.gridTemplateColumns = `repeat(${Math.max(1, priceHeads.length)}, minmax(0, 1fr))`;
    const byCol = new Map((p.prices || []).map((x) => [x.col, x.value]));
    if (priceHeads.length) {
      for (const h of priceHeads) {
        const val = byCol.has(h.col) ? byCol.get(h.col) : null;
        const cell = document.createElement('div');
        cell.className = 'price';
        cell.textContent = val === null || val === undefined ? '—' : priceText(val);
        prWrap.appendChild(cell);
      }
    } else {
      const cell = document.createElement('div');
      cell.className = 'price';
      cell.textContent = priceText(p.price);
      prWrap.appendChild(cell);
    }
    item.appendChild(sc);
    item.appendChild(nm);
    item.appendChild(prWrap);
    item.appendChild(sh);
    item.addEventListener('click', () => {
      pop.classList.add('hidden');
      applyPair(fromSideKey, m, anchor);
    });
    list.appendChild(item);
  }
  pop.appendChild(list);
  pop.classList.remove('hidden');
  const rect = anchor.getBoundingClientRect();
  const pw = pop.offsetWidth;
  const ph = pop.offsetHeight;
  // Окно — ПОД выбранной строкой (если снизу не влезает, то НАД ней),
  // по левому краю своей панели: сравниваемая строка остаётся видимой.
  const paneEl = document.getElementById(fromSideKey === 'A' ? 'paneA' : 'paneB');
  const paneRect = paneEl ? paneEl.getBoundingClientRect() : rect;
  let left = Math.max(8, Math.min(paneRect.left, window.innerWidth - pw - 8));
  const spaceBelow = window.innerHeight - 40 - rect.bottom;
  const spaceAbove = rect.top - 8;
  let top = (spaceBelow >= ph + 12 || spaceBelow >= spaceAbove) ? rect.bottom + 8 : rect.top - ph - 8;
  if (top < 8) top = 8;
  if (top + ph > window.innerHeight - 40) top = Math.max(8, window.innerHeight - ph - 40);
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

/**
 * Шапка панели: «Файл: …» и «Лист: …» — двумя подписанными строками.
 */
function setPaneHeader(sideKey) {
  const side = state[sideKey];
  const box = $('title' + sideKey);
  if (!box) return;
  box.innerHTML = '';
  if (!side.file) {
    box.textContent = sideKey === 'A' ? 'Файл 1 не выбран' : 'Файл 2 не выбран';
    return;
  }
  const mk = (label, value, cls) => {
    const line = document.createElement('span');
    line.className = 'pane-line ' + (cls || '');
    const lb = document.createElement('span');
    lb.className = 'pane-lb';
    lb.textContent = label + ': ';
    const vl = document.createElement('span');
    vl.className = 'pane-vl';
    vl.textContent = value;
    vl.title = value;
    line.appendChild(lb);
    line.appendChild(vl);
    return line;
  };
  const sheets = (side.model && side.model.sheets) || [];
  let sheetName = side.activeSheetName || '';
  if (!sheetName && sheets.length) {
    const first = sheets.find((sh) => sh.rows && sh.rows.length > 2) || sheets[0];
    sheetName = first ? first.name : '';
  }
  box.appendChild(mk('Файл', side.file.name, 'file'));
  box.appendChild(mk('Лист', sheetName || '—', 'sheet'));
}

/**
 * Поиск-фильтр в шапке таблицы: показываем только строки, где встречается
 * запрос (наименование, цвет, артикул, цена — любой текст ячейки).
 * Скрытие через CSS-класс: сетку не перестраиваем, rowSpan/colSpan остаются
 * валидными, зато строки «прыгают» без перерисовки.
 */
/**
 * Подсветка строки, которую пользователь выбрал для сравнения.
 */
function markSelected(sideKey, tr) {
  const grid = $('grid' + sideKey);
  if (!grid) return;
  for (const el of grid.querySelectorAll('tr.selected-row')) el.classList.remove('selected-row');
  if (tr) tr.classList.add('selected-row');
}

function applyFilter(sideKey) {
  const side = state[sideKey];
  const grid = $('grid' + sideKey);
  const counter = $('searchCount' + sideKey);
  if (!grid) return;
  // снимаем прошлую подсветку
  for (const mark of grid.querySelectorAll('mark.search-hit')) {
    const parent = mark.parentNode;
    parent.replaceChild(document.createTextNode(mark.textContent), mark);
    parent.normalize();
  }
  const q = (state.query[sideKey] || '').trim().toLowerCase();
  const rows = grid.querySelectorAll('tr[data-row]');
  if (!q) {
    rows.forEach((tr) => tr.classList.remove('filtered-out'));
    if (counter) { counter.textContent = ''; counter.classList.remove('has'); }
    return;
  }
  // слова запроса должны найтись в строке все (AND) — так точнее
  const words = q.split(/\s+/).filter(Boolean);
  let shown = 0;
  const matchedSheets = new Set();
  rows.forEach((tr) => {
    // текст кэширован при отрисовке; для строк без кэша берём DOM
    const hay = tr.dataset.text !== undefined ? tr.dataset.text : tr.textContent.toLowerCase();
    const ok = words.every((wd) => hay.includes(wd));
    tr.classList.toggle('filtered-out', !ok);
    if (ok) {
      shown++;
      matchedSheets.add(tr.dataset.sheet);
      // подсвечиваем первое совпадение в строке — сразу видно, почему строка нашлась
      highlightFirstHit(tr, words[0]);
    }
  });
  if (counter) {
    counter.textContent = shown ? `найдено: ${shown}` : 'не найдено';
    counter.classList.toggle('has', shown > 0);
    counter.title = shown
      ? `Показано строк: ${shown}${matchedSheets.size > 1 ? ` на ${matchedSheets.size} листах` : ''}`
      : 'Ни одна строка не содержит этот текст';
  }
}

/**
 * Подсветка найденного текста в строке: первая подходящая ячейка получает
 * <mark>, чтобы было понятно, по какому слову строка попала в фильтр.
 * Строка берётся ровно один раз и только если совпадение там реально есть.
 */
function highlightFirstHit(tr, word) {
  if (!word) return;
  const cells = tr.querySelectorAll('td');
  for (const td of cells) {
    if (td.classList.contains('gutter') || td.classList.contains('check-col')) continue;
    const text = td.textContent;
    if (!text) continue;
    const idx = text.toLowerCase().indexOf(word);
    if (idx < 0) continue;
    // внутрь ячейки с фото/кнопками не лезем — только в простые текстовые
    if (td.children.length) return;
    const mark = document.createElement('mark');
    mark.className = 'search-hit';
    mark.textContent = text.slice(idx, idx + word.length);
    td.textContent = '';
    td.appendChild(document.createTextNode(text.slice(0, idx)));
    td.appendChild(mark);
    td.appendChild(document.createTextNode(text.slice(idx + word.length)));
    return;
  }
}

function bindSearch() {
  for (const sideKey of ['A', 'B']) {
    const input = $('search' + sideKey);
    if (!input) continue;
    let timer = null;
    const run = () => {
      state.query[sideKey] = input.value;
      applyFilter(sideKey);
    };
    // Поиск — только временный фильтр отображения, он не запускает и не
    // меняет алгоритм сопоставления. При выходе из поля снимаем фильтр,
    // чтобы снова были видны все строки и сохранённые значки совпадений.
    const clear = () => {
      clearTimeout(timer);
      input.value = '';
      state.query[sideKey] = '';
      applyFilter(sideKey);
    };
    input.addEventListener('input', () => {
      clearTimeout(timer);
      timer = setTimeout(run, 120); // не дёргаем DOM на каждую букву
    });
    input.addEventListener('blur', clear);
    input.addEventListener('keydown', (ev) => {
      if (ev.key === 'Escape') clear();
      // Enter — сразу, без задержки
      if (ev.key === 'Enter') { clearTimeout(timer); run(); }
    });
  }
}

function bindUi() {
  bindSearch();
  $('btnOpenA').addEventListener('click', () => pickFile('A'));
  $('btnOpenB').addEventListener('click', () => pickFile('B'));
  $('btnRefresh').addEventListener('click', () => recalc());
  $('btnExport').addEventListener('click', () => exportCsv());
  // окно изменило размер / пользователь потянул разделитель — пересчитываем ширины,
  // чтобы вся таблица по-прежнему помещалась в панель
  let resizeTimer = null;
  window.addEventListener('resize', () => {
    clearTimeout(resizeTimer);
    resizeTimer = setTimeout(() => {
      for (const sideKey of ['A', 'B']) if (state[sideKey].model) renderSide(sideKey);
    }, 200);
  });
  updateScaleLabel();
  FONT_W = 5.4 * FONT_SCALES[state.scaleIndex] / FONT_SCALES[DEFAULT_SCALE_INDEX];
  $('btnFontMinus').addEventListener('click', () => changeScale(-1));
  $('btnFontPlus').addEventListener('click', () => changeScale(1));
  // клик по картинке — крупный предпросмотр (в таблице она маленькая)
  document.addEventListener('click', (e) => {
    const box = e.target.closest && e.target.closest('.img-box');
    if (box) {
      openImageViewer(box.dataset.side, Number(box.dataset.img), box.dataset.title || '');
      return;
    }
    if (e.target.id === 'imgViewer' || e.target.classList && e.target.classList.contains('img-viewer-close')) {
      $('imgViewer').classList.add('hidden');
    }
  });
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
  window.addEventListener('mouseup', () => {
    if (!dragging) return;
    dragging = false;
    // после перетаскивания разделителя пересчитываем ширины колонок
    for (const sideKey of ['A', 'B']) if (state[sideKey].model) renderSide(sideKey);
  });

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
