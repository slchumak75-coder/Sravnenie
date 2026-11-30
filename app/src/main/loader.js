'use strict';
/**
 * Загрузка .xls/.xlsx: чтение, нормализация книги, построение модели
 * отрисовки и списка товаров для сравнения.
 */
const fs = require('fs');
const path = require('path');
const { parseXls } = require('../shared/biff');
const { parseXlsx } = require('../shared/xlsx-read');
const { buildModel, deriveXlsStyles } = require('../shared/model');
const { collectProducts } = require('../shared/cells');
const { imageSize } = require('../shared/img-size');

/** Загружает книгу и возвращает { model, products, images }. */
async function loadWorkbook(filePath) {
  const ext = path.extname(filePath).toLowerCase();
  const buf = fs.readFileSync(filePath);
  let book;
  if (ext === '.xls' || ext === '.xlt') {
    book = parseXls(buf);
  } else if (ext === '.xlsx' || ext === '.xlsm') {
    book = parseXlsx(buf);
  } else {
    // определяем по сигнатуре
    if (buf.length > 8 && buf[0] === 0xd0 && buf[1] === 0xcf) book = parseXls(buf);
    else book = parseXlsx(buf);
  }
  // для xls стили приходят в «сыром» виде — приводим к общему
  if (!book.global.styles) book.global.styles = deriveXlsStyles(book);
  ensureNumericCells(book);
  let model = buildModel(book);
  const originalNames = model.sheets.map((sh) => sh.name);
  const keptName = (i) => originalNames[i];
  // собираем товары по листам
  const perSheet = model.sheets.map((sheet) => collectProducts(sheet));
  // служебные листы (шапка/счёт/пустые) не имеют колонки наименований и
  // не дают ни одной позиции — в общей таблице они не нужны
  const priceSheetIdx = perSheet
    .map((r, i) => (r.cols.nameCol >= 0 && r.products.length ? i : -1))
    .filter((i) => i >= 0);
  if (priceSheetIdx.length && priceSheetIdx.length < model.sheets.length) {
    const remap = new Map();
    const kept = [];
    priceSheetIdx.forEach((oldIdx, newIdx) => {
      remap.set(oldIdx, newIdx);
      kept.push(model.sheets[oldIdx]);
    });
    model = { ...model, sheets: kept };
    // пересчитываем сквозные смещения строк
    let offset = 0;
    for (const sh of model.sheets) {
      sh.firstRow = offset;
      offset += sh.rowCount;
    }
    model.totalRows = offset;
    model.skippedSheetNames = perSheet
      .map((r, i) => (remap.has(i) ? null : keptName(i)))
      .filter(Boolean);
    model.skippedSheets = model.skippedSheetNames.length;
  }
  // связываем индексы строк модели с индексами листов
  const products = [];
  model.sheets.forEach((sheet, sheetIndex) => {
    const { cols, products: list } = collectProducts(sheet);
    // Раскладка листа: на разных листах .xls наименование может быть в C или D,
    // поэтому таблицу выравниваем «по смыслу», а не по номеру столбца.
    sheet.layout = {
      nameCol: cols.nameCol,
      priceCols: (cols.priceCols || []).map((pc) => pc.col),
      priceTitles: (cols.priceCols || []).map((pc) => pc.title),
      colorCol: cols.colorCol,
      photoCol: cols.photoCol,
      headerRow: cols.headerRow,
    };
    if (cols.nameCol < 0) return;
    for (const p of list) {
      products.push({
        ...p,
        sheetIndex,
        sheetName: sheet.name,
        matchText: p.text,
      });
    }
  });
  // Размеры картинок считаем здесь: в окно (renderer) уходят только сами
  // картинки по запросу, а таблице нужно знать натуральные w/h «как в прайсе».
  const images = (book.global.images || []).map((img) => ({
    kind: img.kind,
    data: img.data,
    w: 0,
    h: 0,
  }));
  images.forEach((img) => {
    const size = imageSize(img);
    if (size) { img.w = size.w; img.h = size.h; }
  });
  return { model, products, images };
}

/**
 * В .xls числа хранятся как числа, но в LABELSST-ячейках иногда лежит
 * «числовой» текст. Приводим такие ячейки к числам, чтобы форматировать как в Excel.
 */
function ensureNumericCells(book) {
  /* пока не требуется: формат вывода обрабатывает строки */
}

module.exports = { loadWorkbook };
