'use strict';
/**
 * Вспомогательные функции над «моделью листа»: разбор текста ячеек,
 * определение семантических колонок (наименование, цена, цвет, код, фото)
 * и сборка строк для сравнения.
 */

/** Значения по умолчанию для служебных слов в шапках. */
const NAME_HEADER_RE = /наимен|товар|продук|номенклат|описан/i;
const PRICE_HEADER_RE = /цена|стоим|price|опт|розн|без\s*ндс|с\s*ндс/i;
const COLOR_HEADER_RE = /цвет|материал/i;
const CODE_HEADER_RE = /код|артикул|штрих|sku|barcode/i;
const PHOTO_HEADER_RE = /фото|изображ/i;

/** Строка ячейки -> текст. */
function cellText(cell) {
  if (!cell) return '';
  const v = cell.v;
  if (v === null || v === undefined) return '';
  if (typeof v === 'string') return v;
  if (typeof v === 'number') return formatNumber(v);
  if (typeof v === 'boolean') return v ? 'ИСТИНА' : 'ЛОЖЬ';
  return String(v);
}

function formatNumber(v) {
  if (Number.isInteger(v)) return String(v);
  const s = String(Math.round(v * 100) / 100);
  return s.replace('.', ',');
}

/** Находит в листе колонки-семантику по первым строкам. */
function detectColumns(sheet, maxScanRows = 12) {
  const result = {
    headerRow: -1,
    nameCol: -1,
    priceCols: [],
    colorCol: -1,
    codeCol: -1,
    photoCol: -1,
    nameHeader: '',
  };
  const rows = sheet.rows.slice(0, maxScanRows);
  for (const row of rows) {
    let nameCol = -1;
    let priceCol = -1;
    let colorCol = -1;
    let codeCol = -1;
    let photoCol = -1;
    for (const cell of row.cells) {
      const t = cellText(cell).trim();
      if (!t || t.length > 60) continue;
      if (nameCol < 0 && NAME_HEADER_RE.test(t)) nameCol = cell.c;
      if (priceCol < 0 && PRICE_HEADER_RE.test(t) && !COLOR_HEADER_RE.test(t)) priceCol = cell.c;
      if (colorCol < 0 && COLOR_HEADER_RE.test(t)) colorCol = cell.c;
      if (codeCol < 0 && CODE_HEADER_RE.test(t)) codeCol = cell.c;
      if (photoCol < 0 && PHOTO_HEADER_RE.test(t)) photoCol = cell.c;
    }
    if (nameCol >= 0) {
      result.headerRow = row.r;
      result.nameCol = nameCol;
      result.colorCol = colorCol;
      result.codeCol = codeCol;
      result.photoCol = photoCol;
      result.nameHeader = cellText(row.cells.find((c) => c.c === nameCol)).trim();
      // все «ценовые» колонки в строке шапки
      const prices = [];
      for (const cell of row.cells) {
        const t = cellText(cell).trim();
        if (!t) continue;
        if (PRICE_HEADER_RE.test(t) && !COLOR_HEADER_RE.test(t)) {
          prices.push({ col: cell.c, title: t });
        }
      }
      result.priceCols = prices;
      if (priceCol >= 0 && !prices.some((p) => p.col === priceCol)) {
        result.priceCols.unshift({ col: priceCol, title: result.nameHeader ? '' : 'Цена' });
      }
      break;
    }
  }
  return result;
}

/** Числовые значения цены в строке (максимум два столбца). */
function priceOf(row, priceCols) {
  const res = [];
  for (const pc of priceCols) {
    const cell = row.cells.find((c) => c.c === pc.col);
    if (!cell) continue;
    if (typeof cell.v === 'number' && Number.isFinite(cell.v)) res.push({ col: pc.col, value: cell.v, title: pc.title });
    else if (typeof cell.v === 'string') {
      const num = parseFloat(String(cell.v).replace(/\s/g, '').replace(',', '.'));
      if (Number.isFinite(num)) res.push({ col: pc.col, value: num, title: pc.title });
    }
  }
  return res;
}

/** Строка считается «товарной», если в колонке наименования есть осмысленный текст. */
function isProductName(text) {
  const t = normalize(text);
  if (!t) return false;
  if (t.length < 3) return false;
  // служебные подписи и заголовки колонок
  if (/^(наименование|изображение|цвет|цена|заказ|примечание|код|фото|штрихкод)$/i.test(t)) return false;
  // строки-разделители (одно слово капсом без цифр) — тоже товар, если в кавычках нет
  return true;
}

function normalize(s) {
  return String(s || '').replace(/\s+/g, ' ').trim();
}

/**
 * Собирает товарные строки листа.
 *
 * В исходном .xls название модели записано ОДИН раз, а следующие строки
 * относятся к вариантам цвета (название пустое, есть только «ЦВЕТ (материал)»).
 * Для сопоставления такие строки нельзя терять: каждая из них — отдельный товар
 * с унаследованным названием, но со своим цветом.
 * Если в строке есть собственное название — оно становится «текущим».
 */
function collectProducts(sheet) {
  const cols = detectColumns(sheet);
  const products = [];
  if (cols.nameCol < 0) return { cols, products };
  let lastName = '';
  let currentBrand = '';
  let lastRow = -1;
  let lastNameRow = -1;
  const visibleRows = sheet.rows.filter((r) => !r.hidden);
  for (const row of visibleRows) {
    if (row.r <= cols.headerRow) {
      // в шапке название запоминать не нужно
      continue;
    }
    const nameCell = row.cells.find((c) => c.c === cols.nameCol);
    const ownName = nameCell ? cellText(nameCell).trim() : '';
    const colorCell = cols.colorCol >= 0 ? row.cells.find((c) => c.c === cols.colorCol) : null;
    const color = colorCell ? cellText(colorCell).trim() : '';
    const codeCell = cols.codeCol >= 0 ? row.cells.find((c) => c.c === cols.codeCol) : null;
    const code = codeCell ? cellText(codeCell).trim() : '';
    const prices = priceOf(row, cols.priceCols);
    const hasPrices = prices.some((p) => p.value !== null && p.value !== undefined && p.value !== 0);
    // Подпись раздела: одиночный текст в колонке наименования, при пустых цене и цвете
    const hasAnyPrice = prices.some((p) => p.value !== null && p.value !== undefined);
    const isHeaderText = ownName && !color && !hasAnyPrice && (ownName.length > 60 || /^поставщик|производител/i.test(ownName));
    // одиночное слово/бренд CAPS без цены и цвета — заголовок раздела, а не товар
    const isBrandHeader = ownName && !color && !hasAnyPrice && /^[A-ZА-ЯЁ0-9_\s()./&-]{3,}$/.test(ownName) && !/\d{2,}/.test(ownName.replace(/[^\d]/g, '')) && ownName.split(/\s+/).length <= 3;
    const isSectionTitle = ownName && !color && !hasAnyPrice && isSectionLike(ownName, sheet, row, cols);
    let name = '';
    let inherited = false;
    if (isSectionTitle || isHeaderText || isBrandHeader) {
      // заголовок раздела/бренд запоминаем: строки ниже могут наследовать название
      currentBrand = isBrandHeader ? ownName : '';
      lastName = '';
      continue;
    }
    if (ownName && isProductName(ownName)) {
      name = ownName;
      lastName = ownName;
      lastNameRow = row.r;
    } else if (!ownName && lastName && (color || hasPrices)) {
      name = lastName;
      inherited = true;
    } else if (!ownName && !lastName && currentBrand && (color || hasPrices)) {
      // название не заполнено, но выше был бренд/раздел — товар принадлежит ему
      name = currentBrand;
      inherited = true;
    } else if (ownName && ownName === lastName) {
      // повтор названия (сгруппированная ячейка) — новый вариант
      name = ownName;
    } else if (ownName && !isProductName(ownName)) {
      // служебные подписи — сбрасываем контекст
      if (/^поставщик|^итого|^примечан/i.test(ownName)) lastName = '';
      continue;
    }
    if (!name) continue;
    if (inherited && row.r - lastNameRow > 40) continue;
    const photoCol = cols.photoCol >= 0 ? row.r + ',' + cols.photoCol : row.r + ',' + (cols.nameCol - 1);
    products.push({
      row: row.r,
      name,
      ownName,
      inherited,
      color,
      code,
      prices,
      price: prices.length ? prices[0].value : null,
      image: null,
      text: buildSearchText(name, color),
    });
  }
  return { cols, products };
}

/**
 * Раздел прайса: короткая строка-заголовок, обычно выделена жирным/заливкой,
 * без цены и цвета, и объединена по горизонтали (в .xls) или начинается с «...».
 */
function isSectionLike(text, sheet, row, cols) {
  const t = normalize(text);
  if (!t || t.length > 50) return false;
  // объединение по горизонтали — типичный признак заголовка раздела
  const cell = row.cells.find((c) => c.c === cols.nameCol);
  const span = cell ? (cell.mcRaw !== undefined ? cell.mcRaw : cell.mc) : 0;
  if (span && span > 0) return true;
  // в прайсе есть строки типа «1_Замки навесные», «АЛЛЮР», «APECS» — первое слово капсом
  return false;
}

/** Текст для сопоставления: наименование + цвет (если он содержит код покрытия). */
function buildSearchText(name, color) {
  const c = normalize(color);
  return normalize(name + ' ' + (c && /^[A-ZА-Я]{1,3}\b/i.test(c) ? c : ''));
}

module.exports = {
  cellText,
  formatNumber,
  detectColumns,
  collectProducts,
  isProductName,
  normalize,
  priceOf,
};
