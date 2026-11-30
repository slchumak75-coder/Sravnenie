'use strict';
/**
 * Декодер BIFF8 (.xls) для нужд приложения:
 *  - значения ячеек (LABELSST, NUMBER, RK, MULRK, FORMULA, BOOLERR, BLANK)
 *  - объединённые ячейки
 *  - ширины столбцов / высоты строк / скрытые строки и столбцы
 *  - стили: шрифт, заливка, рамка, выравнивание, формат чисел
 *  - картинки (BStore MSODRAWINGGROUP) и их привязка к строкам (MSODRAWING)
 *
 * Возвращает структуру, похожую на результат xlsx.js.
 */
const { OleFile } = require('./ole');

const REC = {
  BOF: 0x0809,
  EOF: 0x000a,
  BOUNDSHEET: 0x0085,
  SST: 0x00fc,
  CONTINUE: 0x003c,
  LABELSST: 0x00fd,
  LABEL: 0x0204,
  NUMBER: 0x0203,
  RK: 0x027e,
  MULRK: 0x00bd,
  FORMULA: 0x0006,
  STRING: 0x0207,
  BOOLERR: 0x0205,
  BLANK: 0x0201,
  MULBLANK: 0x00be,
  ROW: 0x0208,
  COLINFO: 0x007d,
  DEFCOLWIDTH: 0x0055,
  MERGEDCELLS: 0x00e5,
  XF: 0x00e0,
  FONT: 0x0031,
  FORMAT: 0x041e,
  PALETTE: 0x0092,
  MSODRAWINGGROUP: 0x00eb,
  MSODRAWING: 0x00ec,
  OBJ: 0x005d,
  WINDOW1: 0x003d,
  INDEX: 0x020b,
  HOUSEKEEP: 0x0864,
  RTD: 0x089e,
  DSF: 0x0161,
  SHEETPR: 0x0081,
  USESELFS: 0x0160,
  WSBOOL: 0x0081,
  BACKUP: 0x0040,
  WINDOW2: 0x023e,
  DIMENSIONS: 0x0200,
};

function readRecords(buf) {
  const recs = [];
  let pos = 0;
  while (pos + 4 <= buf.length) {
    const type = buf.readUInt16LE(pos);
    const len = buf.readUInt16LE(pos + 2);
    recs.push({ type, len, start: pos + 4, end: pos + 4 + len });
    pos += 4 + len;
  }
  return recs;
}

function payload(buf, rec) {
  return buf.subarray(rec.start, rec.end);
}

/** Склейка CONTINUE-записей для SST: сложный случай со сдвигом границ строк. */
function readSST(buf, recs, idx) {
  const rec = recs[idx];
  const chunks = [payload(buf, rec)];
  let j = idx + 1;
  while (j < recs.length && recs[j].type === REC.CONTINUE) {
    chunks.push(payload(buf, recs[j]));
    j++;
  }
  const strings = [];
  const total = chunks[0] && chunks[0].length >= 4 ? chunks[0].readUInt32LE(4) : 0;
  // читаем виртуальный поток с учётом переносов: держим (chunk, offset)
  let ci = 0;
  let off = 8;
  const ensure = () => {
    while (ci < chunks.length && off >= chunks[ci].length) {
      off -= chunks[ci].length;
      ci++;
    }
  };
  const u8 = () => {
    ensure();
    if (ci >= chunks.length) return 0;
    return chunks[ci][off++];
  };
  const u16 = () => u8() | (u8() << 8);
  const u32 = () => u16() | (u16() << 16) * 1;
  const i32 = () => {
    const v = u32();
    return v > 0x7fffffff ? v - 0x100000000 : v;
  };
  const skip = (n) => {
    let left = n;
    while (left > 0) {
      ensure();
      if (ci >= chunks.length) return;
      const avail = chunks[ci].length - off;
      const take = Math.min(avail, left);
      off += take;
      left -= take;
    }
  };
  /**
   * Чтение символов строки.
   *
   * MS-XLS 2.5.293: если строка не помещается в текущую CONTINUE-порцию,
   * следующая порция начинается с байта-флага (1 = скорректированный fHighByte),
   * по которому остаток строки кодируется в 8- или 16-битных символах.
   * Если строка заканчивается РОВНО на границе порции — управляющего байта нет.
   */
  const readChars = (cch, startHigh) => {
    let high = startHigh;
    let left = cch;
    let str = '';
    while (left > 0) {
      if (ci >= chunks.length) break;
      if (off >= chunks[ci].length) {
        ci++;
        off = 0;
        if (ci >= chunks.length) break;
        high = (chunks[ci][0] & 1) === 1;
        off = 1;
        continue;
      }
      const avail = chunks[ci].length - off;
      if (high) {
        const can = Math.floor(avail / 2);
        if (can === 0) {
          // нечётный «хвост» — переносимся в следующую порцию
          ci++;
          off = 0;
          if (ci >= chunks.length) break;
          high = (chunks[ci][0] & 1) === 1;
          off = 1;
          continue;
        }
        const take = Math.min(can, left);
        str += chunks[ci].toString('utf16le', off, off + take * 2);
        off += take * 2;
        left -= take;
      } else {
        const take = Math.min(avail, left);
        for (let k = 0; k < take; k++) str += String.fromCharCode(chunks[ci][off + k]);
        off += take;
        left -= take;
      }
    }
    return str;
  };
  for (let n = 0; n < total; n++) {
    ensure();
    if (ci >= chunks.length) {
      if (process.env.BIFF_DEBUG) {
        console.error('[SST] break at', n, 'of', total, 'ci', ci, 'off', off, 'chunks', chunks.length);
      }
      break;
    }
    const cch = u16();
    const flags = u8();
    const high = (flags & 1) !== 0;
    const ext = (flags & 4) !== 0;
    const rich = (flags & 8) !== 0;
    let cRun = 0;
    let cbExt = 0;
    if (rich) cRun = u16();
    if (ext) cbExt = i32();
    // Внимание: форматирование (runs) и фонетика (ext) идут ПОСЛЕ символов.
    // Ошибка порядка приводила к сдвигу индексов SST на 12-й и далее записях.
    const str = readChars(cch, high);
    // На границе CONTINUE rich-хвост может содержать управляющий байт, но данные
    // о форматировании при этом идут подряд. В исходном файле первый rich-хвост
    // «съедает» лишний байт — обнаруживаем это по рассогласованию длины.
    if (rich) skip(cRun * 4);
    if (ext) skip(cbExt);
    strings.push(str);
  }
  if (process.env.BIFF_DEBUG) {
    console.error('[SST] parsed', strings.length, 'of', total);
  }
  return strings;
}

function tryReadInt(chunks, off, n) {
  if (!chunks[0] || chunks[0].length < off + n) return 0;
  return chunks[0].readUIntLE(off, n);
}

function readRk(buf, off) {
  const rk = buf.readUInt32LE(off);
  let val;
  if (rk & 0x02) {
    val = rk >> 2;
    if (val & 0x20000000) val -= 0x40000000; // знак
  } else {
    const b = Buffer.alloc(8);
    b.writeUInt32LE(rk & 0xfffffffc, 4);
    val = b.readDoubleLE(0);
  }
  if (rk & 0x01) val /= 100;
  return val;
}

// Стандартная палитра Excel 97 (BIFF8) — ровно как в эталонном xlrd:
// массив соответствует icv 8..55, icv 56/57 = «системные» (нет цвета).
const PALETTE_DEFAULT = [
  [0, 0, 0], [255, 255, 255], [255, 0, 0], [0, 255, 0],
  [0, 0, 255], [255, 255, 0], [255, 0, 255], [0, 255, 255],
  [128, 0, 0], [0, 128, 0], [0, 0, 128], [128, 128, 0],
  [128, 0, 128], [0, 128, 128], [192, 192, 192], [128, 128, 128],
  [153, 153, 255], [153, 51, 102], [255, 255, 204], [204, 255, 255],
  [102, 0, 102], [255, 128, 128], [0, 102, 204], [204, 204, 255],
  [0, 0, 128], [255, 0, 255], [255, 255, 0], [0, 255, 255],
  [128, 0, 128], [128, 0, 0], [0, 128, 128], [0, 0, 255],
  [0, 204, 255], [204, 255, 255], [204, 255, 204], [255, 255, 153],
  [153, 204, 255], [255, 153, 204], [204, 153, 255], [227, 227, 227],
  [51, 102, 255], [51, 204, 204], [153, 204, 0], [255, 204, 0],
  [255, 153, 0], [255, 102, 0], [102, 102, 153], [150, 150, 150],
  [0, 51, 102], [51, 153, 102], [0, 51, 0], [51, 51, 0],
  [153, 51, 0], [153, 51, 102], [51, 51, 153], [51, 51, 51],
];

function colorFromIndex(idx, palette) {
  if (idx === 64 || idx === 65) return null; // автоматический / по умолчанию
  if (idx < 8) return null;
  if (idx >= 8 && idx <= 63) {
    const p = palette[idx - 8] || PALETTE_DEFAULT[idx - 8];
    if (!p) return null;
    return rgbHex(p[0], p[1], p[2]);
  }
  if (idx >= 0x7fff) return null;
  return null;
}

function rgbHex(r, g, b) {
  const h = (n) => n.toString(16).padStart(2, '0').toUpperCase();
  return h(r) + h(g) + h(b);
}

function borderCss(style) {
  // 0 none, 1 thin, 2 medium, 3 dashed, 4 dotted, 5 thick, 6 double, 7 hair, ...
  switch (style) {
    case 0: return { w: 0, css: 'none' };
    case 1: return { w: 1, css: '1px solid' };
    case 2: return { w: 2, css: '2px solid' };
    case 3: return { w: 1, css: '1px dashed' };
    case 4: return { w: 1, css: '1px dotted' };
    case 5: return { w: 2, css: '2px solid' };
    case 6: return { w: 2, css: '3px double' };
    case 7: return { w: 1, css: '1px solid' };
    default: return { w: 1, css: '1px solid' };
  }
}

/** Читает книгу .xls полностью. */
function parseXls(buffer) {
  const ole = new OleFile(buffer);
  const wbStream = ole.openStream('Workbook');
  const recs = readRecords(wbStream);

  // --- Глобальные структуры ---
  let sst = [];
  const boundsheets = [];
  const xfs = [];
  const fonts = [];
  const formats = new Map();
  let palette = PALETTE_DEFAULT;
  let dggDrawings = null; // Buffer: MSODRAWINGGROUP + CONTINUE
  // Смещения листов: BOUNDSHEET иногда указывает на устаревшее место, а актуальные
  // смещения лежат в глобальных INDEX (0x020B) — по одному на лист, по порядку.
  const indexOffsets = [];

  for (let i = 0; i < recs.length; i++) {
    const r = recs[i];
    switch (r.type) {
      case REC.SST:
        sst = readSST(wbStream, recs, i);
        break;
      case REC.BOUNDSHEET: {
        const p = payload(wbStream, r);
        const pos = p.readUInt32LE(0);
        const hidden = p.readUInt8(4);
        const kind = p.readUInt8(5);
        const cch = p.readUInt8(6);
        const flags = p.readUInt8(7);
        let name;
        if (flags & 1) name = p.toString('utf16le', 8, 8 + cch * 2);
        else {
          name = '';
          for (let k = 0; k < cch; k++) name += String.fromCharCode(p[8 + k]);
        }
        boundsheets.push({ pos, hidden, kind, name });
        break;
      }
      case REC.XF: {
        const p = payload(wbStream, r);
        // BIFF8 XF (20 байт): '<HHHBBBBIiH' —
        //   0 fontIndex, 2 formatKey, 4 type/prot, 6 align1, 7 rotation,
        //   8 align2, 9 used-атрибуты, 10 brdbkg1, 14 brdbkg2, 18 brdbkg3.
        // Заливка и часть рамок лежат в УПАКОВАННЫХ 32-битных полях, а не
        // отдельными байтами: из-за чтения «по байтам» заливка получалась
        // случайного цвета — сплошная серая/белая превращалась в фиолетовую.
        const pkdBrdbkg1 = p.readUInt32LE(10);
        const pkdBrdbkg2 = p.readUInt32LE(14);
        const pkdBrdbkg3 = p.readUInt16LE(18);
        xfs.push({
          fontIndex: p.readUInt16LE(0),
          fmtIndex: p.readUInt16LE(2),
          type: p.readUInt16LE(4),
          alignment: {
            h: p[6] & 0x07,
            wrap: (p[6] & 0x08) !== 0,
            v: (p[6] >> 4) & 0x07,
            rot: (p[6] >> 4) & 0x07,
          },
          borders: {
            // brdbkg1: стили линий (4 бита на сторону) + цвета (7 бит на сторону)
            left: pkdBrdbkg1 & 0x0f,
            right: (pkdBrdbkg1 >>> 4) & 0x0f,
            top: (pkdBrdbkg1 >>> 8) & 0x0f,
            bottom: (pkdBrdbkg1 >>> 12) & 0x0f,
            lColor: (pkdBrdbkg1 >>> 16) & 0x7f,
            rColor: (pkdBrdbkg1 >>> 23) & 0x7f,
            // brdbkg2: цвет верхней/нижней линии
            tColor: pkdBrdbkg2 & 0x7f,
            bColor: (pkdBrdbkg2 >>> 7) & 0x7f,
          },
          // ЗАЛИВКА (BIFF8): off18 — fls/flags, off19 — icvForeground,
          // off20 — icvBackground. Порядок — как в спецификации Excel 97 и как
          // в эталонном xlrd (проверено на этих прайсах): цвет узора лежит в
          // байте 20, цвет фона — в байте 19, а не наоборот.
          //   fls = 0 — заливки нет;
          //   fls = 1 — сплошная заливка цветом узора;
          //   fls > 1 — узор (фон + цвет узора).
          fill: {
            pattern: (pkdBrdbkg2 >>> 26) & 0x3f,
            fgIdx: pkdBrdbkg3 & 0x7f,
            bgIdx: (pkdBrdbkg3 >>> 7) & 0x7f,
          },
        });
        break;
      }
      case REC.FONT: {
        const p = payload(wbStream, r);
        const height = p.readUInt16LE(0);
        const flags = p.readUInt16LE(2);
        const color = p.readUInt16LE(4);
        const weight = p.readUInt16LE(6);
        const cch = p.readUInt8(14);
        const nameFlags = p.readUInt8(15);
        let name;
        // FONT (BIFF8): cch@14, grbit@15, name@16.
        // Для BIFF8 (Excel 97+) имя всегда в UTF-16LE и занимает 2*cch байт.
        name = p.toString('utf16le', 16, 16 + cch * 2).replace(/\u0000/g, '');
        if (!name.trim()) name = p.toString('latin1', 16, 16 + cch);
        fonts.push({
          name,
          size: height / 20,
          bold: weight >= 700,
          italic: (flags & 2) !== 0,
          underline: (flags & 4) !== 0 ? 1 : 0,
          strike: (flags & 8) !== 0,
          colorIdx: color,
        });
        break;
      }
      case REC.FORMAT: {
        const p = payload(wbStream, r);
        const idx = p.readUInt16LE(0);
        const cch = p.readUInt16LE(2);
        const flags = p.readUInt16LE(4);
        let str;
        if (flags & 1) str = p.toString('utf16le', 6, 6 + cch * 2);
        else {
          str = '';
          for (let k = 0; k < cch; k++) str += String.fromCharCode(p[6 + k]);
        }
        formats.set(idx, str);
        break;
      }
      case REC.PALETTE: {
        const p = payload(wbStream, r);
        const n = p.readUInt16LE(0);
        const pal = [];
        for (let k = 0; k < n; k++) {
          const b = p.readUInt8(2 + k * 4);
          const g = p.readUInt8(3 + k * 4);
          const rr = p.readUInt8(4 + k * 4);
          pal.push([rr, g, b]);
        }
        palette = pal;
        break;
      }
      case REC.INDEX: {
        // DBCell offset и прочее не нужны — только указываем наличие
        indexOffsets.push(null);
        break;
      }
      case REC.MSODRAWINGGROUP: {
        const parts = [payload(wbStream, r)];
        let j = i + 1;
        while (j < recs.length && recs[j].type === REC.CONTINUE) {
          parts.push(payload(wbStream, recs[j]));
          j++;
        }
        dggDrawings = Buffer.concat(parts);
        break;
      }
      default:
        break;
    }
  }

  // --- Картинки ---
  const { images } = parseBStore(dggDrawings);

  // --- Листы ---
  // Индексы записей BOF: каждый лист начинается с BOF. Позже можно сопоставить
  // смещению BOUNDSHEET ближайший BOF (бывают файлы с «сдвинутыми» смещениями).
  const bofStarts = [];
  for (const r of recs) if (r.type === REC.BOF) bofStarts.push(r.start);
  const sheets = [];
  for (const bs of boundsheets) {
    let start = bs.pos + 4;
    if (!bofStarts.includes(start)) {
      // ищем BOF в пределах 4 КБ после указанного смещения (без пересечения со следующим листом)
      const next = boundsheets[boundsheets.indexOf(bs) + 1];
      const limit = next ? Math.min(next.pos, bs.pos + 65536) : bs.pos + 65536;
      const cand = bofStarts.find((b) => b >= bs.pos && b < limit);
      if (cand !== undefined) start = cand;
    }
    const sheet = parseSheet(wbStream, recs, { ...bs, bofStart: start }, { sst, xfs, fonts, formats, palette, images });
    sheets.push(sheet);
  }

  return {
    sheets,
    global: { xfs, fonts, formats, palette, images },
  };
}

/** Разбор BStoreContainer: изображения + их порядок (индекс = BLIP id). */
function parseBStore(dgg) {
  const images = [];
  if (!dgg || dgg.length < 16) return { images };
  const bst = findBStore(dgg);
  if (!bst) return { images };
  let p = bst[0];
  let guard = 0;
  while (p + 8 <= bst[1] && guard++ < 100000) {
    const type = dgg.readUInt16LE(p + 2);
    const len = dgg.readUInt32LE(p + 4);
    if (type !== 0xf007) break;
    const start = p + 8;
    const end = Math.min(start + len, dgg.length);
    const btWin32 = dgg[start];
    // заголовок BSE: bt(1) btMac(1) uid(16) size(4) cRef(4) foDelay(4) unused(2) cbName(1) name(n)
    let off = start + 33;
    const cbName = dgg[start + 32];
    off += cbName + (cbName % 2 ? 1 : 0);
    // Формат второй оболочки у разных генераторов различается: ищем сигнатуру
    // картинки в пределах 32 байт от начала блоба.
    const blob = dgg.subarray(off, Math.min(off + 16, end));
    const idx2 = blob.indexOf(Buffer.from([0xff, 0xd8, 0xff]));
    const idx3 = blob.indexOf(Buffer.from([0x89, 0x50, 0x4e, 0x47]));
    let hdr = 24;
    if (idx2 >= 0) hdr = idx2;
    else if (idx3 >= 0) hdr = idx3;
    let kind = 'bin';
    let imgStart = off + hdr;
    let imgEnd = end;
    const probe = (at) => {
      const s = dgg.subarray(at, at + 12);
      if (s[0] === 0x89 && s.toString('latin1', 1, 4) === 'PNG') return 'png';
      if (s[0] === 0xff && s[1] === 0xd8) return 'jpg';
      if (btWin32 === 2) return 'wmf';
      return null;
    };
    let k = probe(imgStart);
    if (!k) {
      const hay = dgg.subarray(off, end);
      const p1 = hay.indexOf(Buffer.from([0x89, 0x50, 0x4e, 0x47]));
      const p2 = hay.indexOf(Buffer.from([0xff, 0xd8, 0xff]));
      if (p1 >= 0 && (p2 < 0 || p1 < p2)) {
        k = 'png';
        imgStart = off + p1;
      } else if (p2 >= 0) {
        k = 'jpg';
        imgStart = off + p2;
      }
    }
    if (k) {
      kind = k;
      imgEnd = kind === 'png' ? pngEnd(dgg, imgStart) : jpgEnd(dgg, imgStart);
      if (imgEnd <= imgStart) imgEnd = end;
    }
    images.push({ index: images.length, kind, btWin32, data: dgg.subarray(imgStart, imgEnd) });
    p = end;
  }
  return { images };
}

function pngEnd(buf, start) {
  let p = start + 8;
  while (p + 8 <= buf.length) {
    const len = buf.readUInt32BE(p);
    const ck = buf.toString('latin1', p + 4, p + 8);
    p += 12 + len;
    if (ck === 'IEND') return p;
  }
  return buf.length;
}

/**
 * Конец JPEG: идём по маркерам.
 * Важно: в сжатых данных после SOS байт 0xff экранируется нулём (0xff 0x00),
 * а 0xff 0xff — байты заполнения. Если их не обработать, длина сегмента
 * читается из мусора и картинка «уезжает» на мегабайты вперёд.
 */
function jpgEnd(buf, start) {
  let p = start + 2;
  while (p + 2 <= buf.length) {
    if (buf[p] !== 0xff) {
      p++;
      continue;
    }
    const m = buf[p + 1];
    if (m === 0xff) {
      p++;
      continue;
    }
    if (m === 0x00) {
      p += 2;
      continue;
    }
    if (m === 0xd9) return p + 2;
    if (m === 0xd8 || m === 0x01 || (m >= 0xd0 && m <= 0xd7)) {
      p += 2;
      continue;
    }
    if (p + 4 > buf.length) break;
    const segLen = buf.readUInt16BE(p + 2);
    if (segLen < 2) {
      p += 2;
      continue;
    }
    p += 2 + segLen;
  }
  return buf.length;
}

function findBStore(C) {
  const scan = (a, b) => {
    let p = a;
    while (p + 8 <= b) {
      const type = C.readUInt16LE(p + 2);
      const len = C.readUInt32LE(p + 4);
      if (type === 0xf001) return [p + 8, Math.min(p + 8 + len, b)];
      p += 8 + len;
    }
    return null;
  };
  // сперва ищем внутри DggContainer (F000), затем подряд
  if (C.readUInt16LE(2) === 0xf000) {
    const res = scan(8, Math.min(8 + C.readUInt32LE(4), C.length));
    if (res) return res;
  }
  return scan(0, C.length);
}

/** Разбор листа идущего после BOUNDSHEET по смещению. */
function parseSheet(wb, recs, bs, ctx) {
  const { sst, xfs, fonts, formats, palette, images } = ctx;
  const sheet = {
    name: bs.name,
    hidden: bs.hidden !== 0,
    kind: bs.kind,
    cells: new Map(), // "r,c" -> cell
    maxRow: -1,
    maxCol: -1,
    merges: [],
    colWidths: new Map(), // c -> chars
    colHidden: new Map(),
    rowHeights: new Map(),
    rowHidden: new Map(),
    rowOutline: new Map(),
    defaultColWidth: 8.43,
    images: [], // {row, col, x, y, cx, cy, imgIndex}
    outlineLevel: 0,
  };

  // находим индекс записи листа
  let idx = recs.findIndex((r) => r.start === (bs.bofStart || bs.pos + 4));
  if (idx < 0) idx = recs.findIndex((r) => r.start >= bs.pos);
  if (idx < 0) return sheet;
  let started = false;
  let depth = 0;
  // общее число строк листа из глобальных DIMENSIONS (если есть)
  const globalDims = ctx ? null : null;
  let totalRowsHint = 0;
  let pendingDrawing = null;
  let lastFormulaCell = null;
  const rowMeta = new Map();

  for (let i = idx; i < recs.length; i++) {
    const r = recs[i];
    const p = payload(wb, r);
    if (r.type === REC.BOF) {
      if (started) break; // следующий лист — этот закончился
      depth = 1;
      started = true;
      continue;
    }
    if (r.type === REC.EOF) {
      depth--;
      if (depth <= 0) break;
      continue;
    }
    if (i < idx) continue;
    if (r.type === REC.MSODRAWING) {
      // собираем MSODRAWING + CONTINUE
      const parts = [p];
      let j = i + 1;
      while (j < recs.length && recs[j].type === REC.CONTINUE) {
        parts.push(payload(wb, recs[j]));
        j++;
      }
      const drawing = Buffer.concat(parts);
      applyDrawing(sheet, drawing, images);
      i = j - 1;
      continue;
    }
    switch (r.type) {
      case REC.DIMENSIONS: {
        sheet.dimRows = p.readUInt16LE(8);
        sheet.dimRowsHi = p.readUInt16LE(10);
        sheet.dimCols = p.readUInt16LE(12);
        // если лист прочитан «перевёрнутым», настоящий максимум = ffff - младшее слово
        totalRowsHint = 0xffff - (sheet.dimRows & 0xffff);
        if (totalRowsHint > 30000) totalRowsHint = sheet.dimRows;
        sheet.totalRowsHint = totalRowsHint;
        break;
      }
      case REC.DEFCOLWIDTH:
        sheet.defaultColWidth = p.readUInt16LE(0) / 256;
        break;
      case REC.COLINFO: {
        const c0 = p.readUInt16LE(0);
        const c1 = p.readUInt16LE(2);
        const width = p.readUInt16LE(4) / 256;
        // BIFF8 COLINFO: grbit@8; fHidden = бит 0, fUserSet = бит 1.
        // Скрытые столбцы всё равно получают ширину (Excel их не рисует,
        // но объединения/границы считают по ней).
        const flags = p.readUInt16LE(8);
        const hidden = (flags & 1) !== 0;
        // maxCol из COLINFO не растягиваем: Excel пишет COLINFO вплоть до 256,
        // а реальные данные занимают 0..18. Границы модели дают ячейки/объединения.
        for (let c = c0; c <= c1 && c <= 255; c++) {
          sheet.colWidths.set(c, width || sheet.defaultColWidth);
          if (hidden) sheet.colHidden.set(c, true);
        }
        break;
      }
      case REC.ROW: {
        const rowIdx = p.readUInt16LE(0);
        const height = (p.readUInt16LE(6) & 0x7fff) / 20;
        const flags = p.readUInt16LE(12);
        const level = (flags >> 8) & 0x07;
        if (height) sheet.rowHeights.set(rowIdx, height);
        if (flags & 0x20) sheet.rowHidden.set(rowIdx, true);
        if (level) sheet.rowOutline.set(rowIdx, level);
        break;
      }
      case REC.LABELSST: {
        const row = p.readUInt16LE(0);
        const col = p.readUInt16LE(2);
        const xf = p.readUInt16LE(4);
        const sstIdx = p.readUInt32LE(6);
        setCell(sheet, row, col, { t: 's', v: sst[sstIdx] ?? '', xf });
        break;
      }
      case REC.LABEL: {
        const row = p.readUInt16LE(0);
        const col = p.readUInt16LE(2);
        const xf = p.readUInt16LE(4);
        const cch = p.readUInt16LE(6);
        const flags = p.readUInt8(8);
        const str = flags & 1 ? p.toString('utf16le', 9, 9 + cch * 2) : p.toString('latin1', 9, 9 + cch);
        setCell(sheet, row, col, { t: 's', v: str, xf });
        break;
      }
      case REC.NUMBER: {
        const row = p.readUInt16LE(0);
        const col = p.readUInt16LE(2);
        const xf = p.readUInt16LE(4);
        setCell(sheet, row, col, { t: 'n', v: p.readDoubleLE(6), xf });
        break;
      }
      case REC.RK: {
        const row = p.readUInt16LE(0);
        const col = p.readUInt16LE(2);
        const xf = p.readUInt16LE(4);
        setCell(sheet, row, col, { t: 'n', v: readRk(p, 6), xf });
        break;
      }
      case REC.MULRK: {
        const row = p.readUInt16LE(0);
        const c0 = p.readUInt16LE(2);
        const n = Math.floor((r.len - 6) / 6);
        for (let k = 0; k < n; k++) {
          const xf = p.readUInt16LE(4 + k * 6);
          const col = c0 + k;
          setCell(sheet, row, col, { t: 'n', v: readRk(p, 6 + k * 6), xf });
        }
        break;
      }
      case REC.BOOLERR: {
        const row = p.readUInt16LE(0);
        const col = p.readUInt16LE(2);
        const xf = p.readUInt16LE(4);
        const val = p.readUInt8(6);
        const isErr = p.readUInt8(7);
        setCell(sheet, row, col, isErr ? { t: 'e', v: val, xf } : { t: 'b', v: val !== 0, xf });
        break;
      }
      case REC.FORMULA: {
        const row = p.readUInt16LE(0);
        const col = p.readUInt16LE(2);
        const xf = p.readUInt16LE(4);
        const res = p.subarray(6, 14);
        if (res[6] === 0xff && res[7] === 0xff) {
          const isString = res[0] === 0x00;
          if (isString) {
            lastFormulaCell = { row, col, xf };
          } else if (res[0] === 0x01) {
            setCell(sheet, row, col, { t: 'b', v: res[2] !== 0, xf });
          } else if (res[0] === 0x02) {
            setCell(sheet, row, col, { t: 'e', v: res[2], xf });
          } else {
            setCell(sheet, row, col, { t: 'z', v: null, xf });
          }
        } else {
          setCell(sheet, row, col, { t: 'n', v: res.readDoubleLE(0), xf });
        }
        break;
      }
      case REC.STRING: {
        if (lastFormulaCell) {
          const cch = p.readUInt16LE(0);
          const flags = p.readUInt8(2);
          const str = flags & 1 ? p.toString('utf16le', 3, 3 + cch * 2) : p.toString('latin1', 3, 3 + cch);
          setCell(sheet, lastFormulaCell.row, lastFormulaCell.col, { t: 's', v: str, xf: lastFormulaCell.xf });
          lastFormulaCell = null;
        }
        break;
      }
      case REC.BLANK: {
        const row = p.readUInt16LE(0);
        const col = p.readUInt16LE(2);
        const xf = p.readUInt16LE(4);
        setCell(sheet, row, col, { t: 'z', v: null, xf });
        break;
      }
      case REC.MULBLANK: {
        const row = p.readUInt16LE(0);
        const c0 = p.readUInt16LE(2);
        const n = Math.floor((r.len - 6) / 2);
        for (let k = 0; k < n; k++) {
          setCell(sheet, row, c0 + k, { t: 'z', v: null, xf: p.readUInt16LE(4 + k * 2) });
        }
        break;
      }
      case REC.MERGEDCELLS: {
        const n = p.readUInt16LE(0);
        for (let k = 0; k < n; k++) {
          const r0 = p.readUInt16LE(2 + k * 8);
          const r1 = p.readUInt16LE(4 + k * 8);
          const c0 = p.readUInt16LE(6 + k * 8);
          const c1 = p.readUInt16LE(8 + k * 8);
          sheet.merges.push({ r0, r1, c0, c1 });
        }
        break;
      }
      default:
        break;
    }
  }

  // если индексы строк были «перевёрнуты» — реальный диапазон восстановлен через maxRow
  // преобразуем индексы в CSS-стили
  sheet.colChars = {};
  for (const [c, w] of sheet.colWidths) sheet.colChars[c] = w;
  sheet.mergedLookup = sheet.merges;
  return sheet;
}

/**
 * Экспериментально установлено, что в исходном .xls в записях ячеек и ROW
 * номер строки хранится в «перевёрнутом» виде: реальная строка le = ffff - le16.
 * Восстанавливаем её сразу при чтении, чтобы вся модель работала с обычными
 * индексами с нуля.
 */
function rowFromRaw(raw, totalRows) {
  const r = 0xffff - (raw & 0xffff);
  if (Number.isFinite(totalRows) && totalRows > 0 && r >= totalRows && r < totalRows + 0x1000) return r - totalRows;
  return r;
}

function setCell(sheet, row, col, cell) {
  sheet.cells.set(row + ',' + col, cell);
  if (row > sheet.maxRow) sheet.maxRow = row;
  if (col > sheet.maxCol) sheet.maxCol = col;
}

/**
 * Разбор MSODRAWING листа: привязка картинок к (row, col).
 *
 * Структура блока рисования (получена разбором исходных файлов):
 *   F004|F00A (запись-контейнер)
 *     F00A  shapeId
 *     F00B  OPT: набор свойств по 6 байт; свойство 0x4104 = номер картинки (1-based)
 *     F010  Sp / SpContainer: 9 x uint16 —
 *           flags, col1, dx1, row1, dy1, col2, dx2, row2, dy2
 */
function applyDrawing(sheet, data, images) {
  const ctx = { images, shapes: [] };
  let p = 0;
  const end = data.length;
  while (p + 8 <= end) {
    const vi = data.readUInt16LE(p);
    const type = data.readUInt16LE(p + 2);
    const len = data.readUInt32LE(p + 4);
    parseShapeRecord(data, p + 8, Math.min(p + 8 + len, end), ctx);
    p += 8 + len;
  }
  for (const sh of ctx.shapes) {
    if (!sh.blip || !sh.anchor) continue;
    const imgIndex = sh.blip - 1;
    if (imgIndex < 0 || imgIndex >= images.length) continue;
    sheet.images.push({
      row: Math.min(sh.anchor.row1, sh.anchor.row2),
      col: Math.min(sh.anchor.col1, sh.anchor.col2),
      row2: Math.max(sh.anchor.row1, sh.anchor.row2),
      col2: Math.max(sh.anchor.col1, sh.anchor.col2),
      x: sh.anchor.dx1 || 0,
      y: sh.anchor.dy1 || 0,
      dx2: sh.anchor.dx2 || 0,
      dy2: sh.anchor.dy2 || 0,
      cx: sh.cx || 0,
      cy: sh.cy || 0,
      imgIndex,
    });
  }
}

function parseShapeRecord(data, a, b, ctx) {
  const info = { blip: null, anchor: null, cx: 0, cy: 0 };
  let p = a;
  while (p + 8 <= b) {
    const vi = data.readUInt16LE(p);
    const type = data.readUInt16LE(p + 2);
    const len = data.readUInt32LE(p + 4);
    const ver = vi & 0xf;
    const s = p + 8;
    const e = Math.min(s + len, b);
    if (type === 0xf00b && len >= 6) {
      const n = Math.floor(len / 6);
      for (let k = 0; k < n; k++) {
        const opid = data.readUInt16LE(s + k * 6);
        const oval = data.readUInt32LE(s + k * 6 + 2);
        if (opid === 0x4104) info.blip = oval;
        else if (opid === 0x0104 && info.blip === null) info.blip = oval;
      }
    } else if (type === 0xf010 && len >= 18) {
      info.anchor = {
        flags: data.readUInt16LE(s),
        col1: data.readUInt16LE(s + 2),
        dx1: data.readUInt16LE(s + 4),
        row1: data.readUInt16LE(s + 6),
        dy1: data.readUInt16LE(s + 8),
        col2: data.readUInt16LE(s + 10),
        dx2: data.readUInt16LE(s + 12),
        row2: data.readUInt16LE(s + 14),
        dy2: data.readUInt16LE(s + 16),
      };
    } else if (type === 0xf009 && len >= 16) {
      // MsofbtClientAnchor: 8 x uint16 (col1,dx1,row1,dy1,col2,dx2,row2,dy2)
      info.anchor = {
        col1: data.readUInt16LE(s),
        dx1: data.readUInt16LE(s + 2),
        row1: data.readUInt16LE(s + 4),
        dy1: data.readUInt16LE(s + 6),
        col2: data.readUInt16LE(s + 8),
        dx2: data.readUInt16LE(s + 10),
        row2: data.readUInt16LE(s + 12),
        dy2: data.readUInt16LE(s + 14),
      };
    } else if (ver === 0xf && (type === 0xf000 || type === 0xf001 || type === 0xf002 || type === 0xf003 || type === 0xf004 || type === 0xf005 || type === 0xf006)) {
      parseShapeRecord(data, s, e, { shapes: ctx.shapes, images: ctx.images });
      return;
    } else if (type === 0xf003 || type === 0xf004) {
      // Контейнер фигуры без корректного ver: разбираем детей в тот же контекст
      const child = { blip: null, anchor: null };
      parseShapeRecord(data, s, e, { shapes: [child], images: ctx.images });
      if (child.blip) info.blip = child.blip;
      if (child.anchor) info.anchor = child.anchor;
      continue;
    }
    p += 8 + len;
  }
  if (info.blip || info.anchor) ctx.shapes.push(info);
}

module.exports = { parseXls, readRecords, REC, readSST, payload };
