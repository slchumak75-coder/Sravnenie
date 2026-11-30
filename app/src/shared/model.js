'use strict';
/**
 * Преобразование прочитанной книги (biff или xlsx-read) в «модель таблицы»,
 * которую отрисовывает интерфейс.
 *
 * Модель:
 *  {
 *    styles: { fonts, fills, xfs, numFmts },
 *    images: [ {kind} ],              // только метаданные картинок (данные — отдельно)
 *    sheets: [ {
 *      name, sourceName, rowCount, visibleRowCount,
 *      colWidths: [..], defaultColWidth, defaultRowHeight,
 *      rows: [ { r, hidden, height, outline, cells: [...] } ],
 *      images: [ {row, col, imgIndex} ],
 *      merges: [ {r0,r1,c0,c1} ],
 *    } ]
 *  }
 * Ячейка: { c, v, t, s, mr?, mc?, img? }
 */
const RX = 0.0;

function buildModel(book, opts = {}) {
  const { sheets, global } = book;
  const styles = global.styles || deriveXlsStyles(book);
  const out = {
    kind: 'book',
    styles: {
      fonts: styles.fonts || [],
      fills: styles.fills || [],
      xfs: (styles.xfs || []).map((x) => ({
        fontId: x.fontId !== undefined ? x.fontId : x.fontIndex,
        fillId: x.fillId || 0,
        numFmtId: x.numFmtId || 0,
        font: x.font || null,
        fill: x.fill || null,
        borders: x.borders || null,
        alignment: x.alignment || null,
      })),
    },
    images: (global.images || []).map((im) => ({ kind: im.kind })),
    sheets: [],
    totalRows: 0,
  };
  for (const sheet of sheets) {
    out.sheets.push(buildSheetModel(sheet, out, opts));
  }
  let offset = 0;
  for (const sh of out.sheets) {
    sh.firstRow = offset;
    offset += sh.rowCount;
  }
  out.totalRows = offset;
  return out;
}

function buildSheetModel(sheet, out, opts) {
  const maxCol = sheet.maxCol;
  const cellsMap = sheet.cells instanceof Map ? sheet.cells : new Map(Object.entries(sheet.cells || {}));
  const defW = sheet.defaultColWidth || 8.43;

  // картинки: раскладываем по ячейкам (строка, столбец)
  const images = (sheet.images || []).slice();
  const imgByCell = new Map();
  for (const im of images) {
    const key = im.row + ',' + im.col;
    if (!imgByCell.has(key)) imgByCell.set(key, []);
    imgByCell.get(key).push(im);
  }

  const colHiddenSet = new Set(sheet.colHidden ? [...sheet.colHidden.keys()] : []);
  // объединения: стартовая ячейка получает span, остальные скрываются
  const merges = [];
  const mergeStart = new Map();
  // карта «поглощённая ячейка -> стартовая ячейка объединения».
  // Нужно для отрисовки: если стартовая ячейка за пределами видимых колонок,
  // объединение всё равно должно занять колонки, которые видны.
  const mergedInto = new Map();
  for (const m of sheet.merges || []) {
    merges.push(m);
    if (m.r0 === m.r1 && m.c0 === m.c1) continue;
    mergeStart.set(m.r0 + ',' + m.c0, m);
    for (let r = m.r0; r <= m.r1; r++) {
      for (let c = m.c0; c <= m.c1; c++) {
        if (r === m.r0 && c === m.c0) continue;
        mergedInto.set(r + ',' + c, m);
      }
    }
  }
  // «видимый старт» объединения: если якорь скрыт/вне диапазона, но объединение
  // перекрывает видимые столбцы — значение показываем в первом видимом столбце.
  const visibleCol = (c) => !colHiddenSet.has(c) && c <= maxCol;

  const colWidths = [];
  const hiddenCols = [];
  const colHiddenMap = sheet.colHidden || new Map();
  if (colHiddenMap.size) {
    for (const c of colHiddenMap.keys()) hiddenCols.push(c);
  }
  for (let c = 0; c <= Math.max(maxCol, 0); c++) {
    let w = sheet.colWidths && sheet.colWidths.has(c) ? sheet.colWidths.get(c) : defW;
    if (colHiddenMap.has(c)) w = 0;
    colWidths.push(w);
  }

  const rows = [];
  for (let r = 0; r <= Math.max(sheet.maxRow, 0); r++) {
    const cells = [];
    for (let c = 0; c <= maxCol; c++) {
      const key = r + ',' + c;
      const merged = mergedInto.get(key);
      if (merged) {
        // продолжающая ячейка объединения; одиночная ячейка не нужна:
        // либо её закроет rowSpan/colSpan видимого старта, либо она скрыта
        continue;
      }
      const cell = cellsMap.get(key);
      const mc = mergeStart.get(key);
      const imgs = imgByCell.get(key);
      if (!cell && !mc && !imgs) continue;
      const entry = { c };
      if (mc) {
        // пересчитываем span по видимым столбцам (скрытые выпадают из таблицы)
        let vis = 0;
        for (let cc = mc.c0; cc <= mc.c1; cc++) if (visibleCol(cc)) vis++;
        entry.mc = Math.max(0, vis - 1);
        if (mc.r1 > mc.r0) entry.mr = mc.r1 - mc.r0;
        // «сырые» размеры объединения: нужны для эвристик (заголовок раздела)
        entry.mrRaw = mc.r1 - mc.r0;
        entry.mcRaw = mc.c1 - mc.c0;
      }
      if (cell) {
        entry.v = cell.v === undefined ? null : cell.v;
        entry.t = cell.t;
        entry.s = cell.xf || 0;
        if (cell.formula) entry.f = cell.formula;
      }
      if (imgs && imgs.length) entry.img = imgs.map((i) => i.imgIndex);
      cells.push(entry);
    }
    rows.push({
      r,
      hidden: !!(sheet.rowHidden && sheet.rowHidden.has(r)),
      height: sheet.rowHeights && sheet.rowHeights.has(r) ? sheet.rowHeights.get(r) : 0,
      outline: sheet.rowOutline && sheet.rowOutline.has(r) ? sheet.rowOutline.get(r) : 0,
      cells,
    });
  }

  return {
    name: sheet.name,
    sourceName: sheet.sourceName || sheet.name,
    hidden: !!sheet.hidden,
    rowCount: Math.max(sheet.maxRow, 0) + 1,
    visibleRowCount: rows.filter((r) => !r.hidden).length,
    rows,
    colWidths,
    hiddenCols,
    defaultColWidth: defW,
    defaultRowHeight: 15,
    merges,
    images: images.map((i) => ({
      row: i.row,
      col: i.col,
      row2: i.row2 !== undefined ? i.row2 : i.row,
      col2: i.col2 !== undefined ? i.col2 : i.col,
      dx1: i.x || 0,
      dy1: i.y || 0,
      dx2: i.dx2 || 0,
      dy2: i.dy2 || 0,
      cx: i.cx || 0,
      cy: i.cy || 0,
      imgIndex: i.imgIndex,
    })),
    dimRows: sheet.dimRows || sheet.maxRow + 1,
    dimCols: sheet.dimCols || sheet.maxCol + 1,
  };
}

// Стандартная палитра Excel 97 (BIOS-порядок): icv 8..63 → элемент icv-8.
const PALETTE_DEFAULT_XLS = [
  [0, 0, 0], [255, 255, 255], [255, 0, 0], [0, 255, 0], [0, 0, 255], [255, 255, 0], [255, 0, 255], [0, 255, 255],
  [128, 0, 0], [0, 128, 0], [0, 0, 128], [128, 128, 0], [128, 0, 128], [0, 128, 128], [192, 192, 192], [128, 128, 128],
  [153, 153, 255], [153, 51, 102], [255, 255, 204], [204, 255, 255], [102, 0, 102], [255, 128, 128], [0, 102, 204], [204, 204, 255],
  [51, 51, 153], [51, 153, 51], [153, 51, 51], [51, 51, 51], [153, 153, 51], [153, 51, 153], [51, 153, 153], [51, 51, 51],
  [0, 0, 0], [255, 255, 255], [255, 0, 0], [0, 255, 0], [0, 0, 255], [255, 255, 0], [255, 0, 255], [0, 255, 255],
  [128, 0, 0], [0, 128, 0], [0, 0, 128], [128, 128, 0], [128, 0, 128], [0, 128, 128], [192, 192, 192], [128, 128, 128],
  [153, 153, 255], [153, 51, 102], [255, 255, 204], [204, 255, 255], [102, 0, 102], [255, 128, 128], [0, 102, 204], [204, 204, 255],
];

/** Светлая ли заливка (L > 0.72) — такие оставляем как «полосатость» прайса. */
function isLightFill(hex) {
  if (!hex || hex[0] !== '#' || hex.length < 7) return true;
  const r = parseInt(hex.slice(1, 3), 16);
  const g = parseInt(hex.slice(3, 5), 16);
  const b = parseInt(hex.slice(5, 7), 16);
  const L = (0.299 * r + 0.587 * g + 0.114 * b) / 255;
  return L >= 0.72;
}

/** Приводит «сырые» BIFF-стили к единой структуре. */
function deriveXlsStyles(book) {
  const g = book.global || {};
  const palette = g.palette || [];
  // ICV (indexed colour, BIFF8) — как в эталонном xlrd: цвет хранится
  // в палитре по индексу (icv - 8). 0..7 — системные цвета, 64/65 — «авто»
  // (цвет текста/фона по умолчанию), 0x7FFF — системный.
  const pal = Array.isArray(palette) && palette.length ? palette : PALETTE_DEFAULT_XLS;
  const sysColors = { 0x00: '#000000', 0x01: '#FFFFFF', 0x02: '#FF0000', 0x03: '#00FF00', 0x04: '#0000FF', 0x05: '#FFFF00', 0x06: '#FF00FF', 0x07: '#00FFFF' };
  const color = (idx) => {
    if (idx === undefined || idx === null) return null;
    if (idx === 0x7fff || idx === 64 || idx === 65) return null;
    if (idx < 8) return sysColors[idx] || null;
    const p = pal[idx - 8];
    if (!p) return null;
    return '#' + p.map((x) => x.toString(16).padStart(2, '0')).join('').toUpperCase();
  };
  const fonts = (g.fonts || []).map((f) => ({
    name: f.name,
    size: f.size,
    bold: f.bold,
    italic: f.italic,
    underline: f.underline,
    strike: f.strike,
    color: color(f.colorIdx),
  }));
  const xfs = (g.xfs || []).map((x) => {
    const fill = x.fill || {};
    const pattern = fill.pattern || 0;
    // fg — цвет УЗОРА (icvFg), bg — цвет ФОНА (icvBg).
    //   fls = 0            — заливки нет (64/65 = «авто» → null);
    //   fls = 1 (solid)    — вся ячейка залита цветом узора;
    //   fls > 1 (узор)     — фон = цвет фона, сверху рисуется узор.
    // Светлые фоновые заливки нужны (полосатость прайса), а вот сплошные
    // яркие/фиолетовые блоки только мешают читать таблицу — их не рисуем.
    let fg = null;
    let bg = null;
    if (pattern >= 1) {
      const patCol = color(fill.fgIdx);
      const bgCol = color(fill.bgIdx);
      const solid = pattern === 1 ? patCol : null;
      fg = pattern === 1 ? patCol : bgCol;
      bg = bgCol;
      if (solid && !isLightFill(solid)) fg = bg || null;
    }
    return {
      fontId: x.fontIndex,
      fillId: 0,
      numFmtId: 0,
      font: fonts[x.fontIndex] || null,
      fill: pattern > 0 ? { fg: fg || bg, bg } : null,
      borders: {
        left: { style: x.borders.left, color: color(x.borders.lColor) },
        right: { style: x.borders.right, color: color(x.borders.rColor) },
        top: { style: x.borders.top, color: color(x.borders.tColor) },
        bottom: { style: x.borders.bottom, color: color(x.borders.bColor) },
      },
      alignment: {
        horizontal: ['general', 'left', 'center', 'right', 'fill', 'justify', 'centerContinuous', 'distributed'][x.alignment.h] || null,
        vertical: ['top', 'center', 'bottom', 'justify', 'distributed'][x.alignment.v] || null,
        wrapText: !!x.alignment.wrap,
      },
    };
  });
  return { fonts, fills: [], xfs, numFmts: new Map() };
}

module.exports = { buildModel, deriveXlsStyles };
