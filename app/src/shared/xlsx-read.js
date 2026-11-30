'use strict';
/**
 * Чтение .xlsx без сторонних библиотек (кроме fflate для распаковки ZIP).
 * Возвращает модель, совместимую с biff.js:
 *   { sheets: [{ name, cells: Map("r,c" -> {t,v,xf}), merges, colWidths, rowHeights,
 *                rowHidden, images }], global: { styles } }
 */
const { unzipSync, strFromU8 } = require('fflate');

const ENTITIES = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };

function decodeXml(s) {
  if (s.indexOf('&') < 0) return s;
  return s.replace(/&(#x?[0-9a-fA-F]+|[a-zA-Z]+);/g, (m, g) => {
    if (g[0] === '#') {
      const code = g[1] === 'x' || g[1] === 'X' ? parseInt(g.slice(2), 16) : parseInt(g.slice(1), 10);
      return Number.isFinite(code) ? String.fromCodePoint(code) : m;
    }
    return ENTITIES[g] !== undefined ? ENTITIES[g] : m;
  });
}

/**
 * Простой потоковый XML-сканер. Возвращает «плоскую» структуру:
 *   { tag, attrs, text, children } с ограничением глубины 1000 (защита от стека).
 */
function parseXml(xml) {
  const root = { name: '#root', attrs: {}, children: [], text: '' };
  const stack = [root];
  let i = 0;
  const n = xml.length;
  const textBuf = [];
  while (i < n) {
    const lt = xml.indexOf('<', i);
    if (lt < 0) { appendText(stack[stack.length - 1], xml.slice(i)); break; }
    if (lt > i) appendText(stack[stack.length - 1], xml.slice(i, lt));
    if (xml.startsWith('<!--', lt)) {
      const end = xml.indexOf('-->', lt + 4);
      i = end < 0 ? n : end + 3;
      continue;
    }
    if (xml.startsWith('<![CDATA[', lt)) {
      const end = xml.indexOf(']]>', lt + 9);
      const node = stack[stack.length - 1];
      node.text += xml.slice(lt + 9, end < 0 ? n : end);
      i = end < 0 ? n : end + 3;
      continue;
    }
    if (xml.startsWith('<?', lt) || xml.startsWith('<!', lt)) {
      const end = xml.indexOf('>', lt);
      i = end < 0 ? n : end + 1;
      continue;
    }
    const gt = xml.indexOf('>', lt);
    if (gt < 0) break;
    let tag = xml.slice(lt + 1, gt);
    if (tag.startsWith('/')) {
      // закрывающий тег
      if (stack.length > 1) stack.pop();
      i = gt + 1;
      continue;
    }
    const selfClosing = tag.endsWith('/');
    if (selfClosing) tag = tag.slice(0, -1);
    const nameMatch = /^([^\s/>]+)/.exec(tag);
    const name = nameMatch ? nameMatch[1] : '';
    const attrs = {};
    const attrStr = tag.slice(name.length);
    const attrRe = /([\w:.-]+)\s*=\s*"([^"]*)"|([\w:.-]+)\s*=\s*'([^']*)'/g;
    let m;
    while ((m = attrRe.exec(attrStr))) {
      const key = m[1] || m[3];
      const val = m[2] !== undefined ? m[2] : m[4];
      attrs[key] = val.indexOf('&') >= 0 ? decodeXml(val) : val;
    }
    const node = { name, attrs, children: [], text: '' };
    stack[stack.length - 1].children.push(node);
    if (!selfClosing && stack.length < 900) stack.push(node);
    i = gt + 1;
  }
  return root;
}

function appendText(node, raw) {
  if (!raw) return;
  node.text += raw.indexOf('&') >= 0 ? decodeXml(raw) : raw;
}

function localName(n) {
  const i = n.indexOf(':');
  return i >= 0 ? n.slice(i + 1) : n;
}

function childByName(node, name) {
  return node.children.find((c) => localName(c.name) === name) || null;
}

function childrenByName(node, name) {
  return node.children.filter((c) => localName(c.name) === name);
}

function findAll(node, name, out = []) {
  const stack = [node];
  while (stack.length) {
    const cur = stack.pop();
    for (const c of cur.children) {
      if (localName(c.name) === name) out.push(c);
      stack.push(c);
    }
  }
  return out;
}

function findFirst(node, name) {
  const stack = [node];
  while (stack.length) {
    const cur = stack.shift();
    for (const c of cur.children) {
      if (localName(c.name) === name) return c;
      stack.push(c);
    }
  }
  return null;
}

function colToIndex(ref) {
  let n = 0;
  for (let i = 0; i < ref.length; i++) {
    const ch = ref.charCodeAt(i);
    if (ch >= 65 && ch <= 90) n = n * 26 + (ch - 64);
    else break;
  }
  return n - 1;
}

function parseRef(ref) {
  const m = /^([A-Z]+)(\d+)$/.exec(ref || '');
  if (!m) return null;
  return { c: colToIndex(m[1]), r: parseInt(m[2], 10) - 1 };
}

function applyThemeTint(color) {
  // для упрощения: без tint-коррекции, только RGB
  return color;
}

function parseColor(node) {
  if (!node) return null;
  const a = node.attrs;
  if (a.rgb) {
    let rgb = a.rgb;
    if (rgb.length === 8) rgb = rgb.slice(2);
    if (rgb.toLowerCase() === '00000000') return null;
    return '#' + rgb.toUpperCase();
  }
  if (a.indexed !== undefined) {
    const idx = parseInt(a.indexed, 10);
    if (idx === 64 || idx === 65) return null;
    const pal = [
      '#000000', '#FFFFFF', '#FF0000', '#00FF00', '#0000FF', '#FFFF00', '#FF00FF', '#00FFFF',
      '#000000', '#FFFFFF', '#FF0000', '#00FF00', '#0000FF', '#FFFF00', '#FF00FF', '#00FFFF',
      '#800000', '#008000', '#000080', '#808000', '#800080', '#008080', '#C0C0C0', '#808080',
      '#9999FF', '#993366', '#FFFFCC', '#CCFFFF', '#660066', '#FF8080', '#0066CC', '#CCCCFF',
    ];
    return pal[idx] || null;
  }
  if (a.theme !== undefined) {
    // значения темы Office по умолчанию
    const themes = {
      0: '#FFFFFF', 1: '#000000', 2: '#E7E6E6', 3: '#44546A', 4: '#4472C4',
      5: '#ED7D31', 6: '#A5A5A5', 7: '#FFC000', 8: '#5B9BD5', 9: '#70AD47',
    };
    return themes[parseInt(a.theme, 10)] || null;
  }
  return null;
}

function hexToRgb(hex) {
  if (!hex || hex[0] !== '#') return null;
  const h = hex.slice(1);
  return [parseInt(h.slice(0, 2), 16), parseInt(h.slice(2, 4), 16), parseInt(h.slice(4, 6), 16)];
}

function rgbToHex(r, g, b) {
  const f = (x) => Math.max(0, Math.min(255, Math.round(x))).toString(16).padStart(2, '0').toUpperCase();
  return '#' + f(r) + f(g) + f(b);
}

/** Приближённая коррекция tint из Excel. */
function tintColor(hex, tint) {
  if (!tint || !hex) return hex;
  const rgb = hexToRgb(hex);
  if (!rgb) return hex;
  let [r, g, b] = rgb;
  if (tint < 0) {
    r = r * (1 + tint);
    g = g * (1 + tint);
    b = b * (1 + tint);
  } else {
    r = r + (255 - r) * tint;
    g = g + (255 - g) * tint;
    b = b + (255 - b) * tint;
  }
  return rgbToHex(r, g, b);
}

function parseStyleColor(node) {
  if (!node) return null;
  const a = node.attrs;
  const base = parseColor(node);
  if (!base) return null;
  const tint = a.tint ? parseFloat(a.tint) : 0;
  return tint ? tintColor(base, tint) : base;
}

function parseStyles(stylesXml) {
  const styles = {
    fonts: [],
    fills: [],
    borders: [],
    numFmts: new Map(),
    xfs: [],
  };
  const doc = parseXml(stylesXml);
  const numFmts = findAll(doc, 'numFmt');
  for (const nf of numFmts) {
    styles.numFmts.set(parseInt(nf.attrs.numFmtId, 10), nf.attrs.formatCode || 'General');
  }
  const fontsNode = findFirst(doc, 'fonts');
  if (fontsNode) {
    for (const f of childrenByName(fontsNode, 'font')) {
      const fontSize = findFirst(f, 'sz');
      const fontName = findFirst(f, 'name');
      const colorNode = childByName(f, 'color');
      styles.fonts.push({
        name: fontName ? fontName.attrs.val : 'Calibri',
        size: fontSize ? parseFloat(fontSize.attrs.val) : 11,
        bold: f.children.some((c) => localName(c.name) === 'b' && (c.attrs.val === undefined || c.attrs.val !== '0')),
        italic: f.children.some((c) => localName(c.name) === 'i' && (c.attrs.val === undefined || c.attrs.val !== '0')),
        underline: f.children.some((c) => localName(c.name) === 'u'),
        strike: f.children.some((c) => localName(c.name) === 'strike'),
        color: parseStyleColor(colorNode),
      });
    }
  }
  const fillsNode = findFirst(doc, 'fills');
  if (fillsNode) {
    for (const f of childrenByName(fillsNode, 'fill')) {
      const pattern = findFirst(f, 'patternFill');
      const fg = pattern ? parseStyleColor(childByName(pattern, 'fgColor')) : null;
      const bg = pattern ? parseStyleColor(childByName(pattern, 'bgColor')) : null;
      const grad = findFirst(f, 'gradientFill');
      let gradient = null;
      if (grad) {
        const stops = findAll(grad, 'stop');
        gradient = stops.map((s) => ({ pos: parseFloat(s.attrs.position || '0'), color: parseStyleColor(childByName(s, 'color')) }));
      }
      styles.fills.push({
        patternType: pattern ? pattern.attrs.patternType || 'none' : 'none',
        fg,
        bg,
        gradient,
      });
    }
  }
  const bordersNode = findFirst(doc, 'borders');
  if (bordersNode) {
    for (const b of childrenByName(bordersNode, 'border')) {
      const side = (name) => {
        const n = childByName(b, name);
        if (!n) return { style: null, color: null };
        return { style: n.attrs.style || null, color: parseStyleColor(childByName(n, 'color')) };
      };
      styles.borders.push({
        left: side('left'),
        right: side('right'),
        top: side('top'),
        bottom: side('bottom'),
        diagonal: side('diagonal'),
      });
    }
  }
  const xfsNode = findFirst(doc, 'cellXfs');
  if (xfsNode) {
    for (const xf of childrenByName(xfsNode, 'xf')) {
      const al = findFirst(xf, 'alignment');
      const prot = findFirst(xf, 'protection');
      styles.xfs.push({
        fontId: parseInt(xf.attrs.fontId || '0', 10),
        fillId: parseInt(xf.attrs.fillId || '0', 10),
        borderId: parseInt(xf.attrs.borderId || '0', 10),
        numFmtId: parseInt(xf.attrs.numFmtId || '0', 10),
        alignment: al
          ? {
              horizontal: al.attrs.horizontal || null,
              vertical: al.attrs.vertical || null,
              wrapText: al.attrs.wrapText === '1' || al.attrs.wrapText === 'true',
              textRotation: al.attrs.textRotation ? parseInt(al.attrs.textRotation, 10) : 0,
              shrinkToFit: al.attrs.shrinkToFit === '1',
            }
          : null,
        protection: prot
          ? { locked: prot.attrs.locked !== '0', hidden: prot.attrs.hidden === '1' }
          : null,
        applyAlignment: xf.attrs.applyAlignment,
      });
    }
  }
  return styles;
}

function readSharedStrings(xml) {
  if (!xml) return [];
  const doc = parseXml(xml);
  const out = [];
  const sis = findAll(doc, 'si');
  for (const si of sis) {
    // plain <t> и rich text <r><t>
    const tNodes = [];
    const collect = (node) => {
      for (const c of node.children) {
        const ln = localName(c.name);
        if (ln === 't') tNodes.push(c.text);
        else if (ln === 'r') collect(c);
      }
    };
    collect(si);
    out.push(tNodes.join(''));
  }
  return out;
}

function isDateFormat(code) {
  if (!code) return false;
  if (/[dmyhs]/i.test(code.replace(/"[^"]*"/g, '').replace(/\[[^\]]*\]/g, ''))) {
    return /[dmyhs]/i.test(code.replace(/"[^"]*"/g, '').replace(/\[[^\]]*\]/g, ''));
  }
  return false;
}

/** Читает книгу .xlsx из Buffer. */
function parseXlsx(buffer) {
  const files = unzipSync(new Uint8Array(buffer));
  const get = (name) => (files[name] ? strFromU8(files[name]) : null);

  const workbookXml = get('xl/workbook.xml');
  const relsXml = get('xl/_rels/workbook.xml.rels');
  if (!workbookXml) throw new Error('Некорректный xlsx: нет xl/workbook.xml');

  const rels = new Map();
  if (relsXml) {
    const rdoc = parseXml(relsXml);
    for (const r of findAll(rdoc, 'Relationship')) {
      rels.set(r.attrs.Id, r.attrs.Target);
    }
  }
  const shared = readSharedStrings(get('xl/sharedStrings.xml'));
  const styles = parseStyles(get('xl/styles.xml') || '<?xml version="1.0"?><styleSheet/>');

  const doc = parseXml(workbookXml);
  const sheetNodes = findAll(doc, 'sheet');
  const sheets = [];
  let sheetsOrder = [];
  const wbRels = get('xl/_rels/workbook.xml.rels');
  if (wbRels) {
    const rdoc = parseXml(wbRels);
    for (const r of findAll(rdoc, 'Relationship')) {
      if ((r.attrs.Type || '').includes('/worksheet')) sheetsOrder.push(r.attrs.Target);
    }
  }
  // сопоставляем r:id листа -> путь
  const sheetPathById = new Map();
  for (const s of sheetNodes) {
    const rid = s.attrs['r:id'];
    let target = rels.get(rid);
    if (target) {
      if (target.startsWith('/')) target = target.slice(1);
      else target = 'xl/' + target;
      sheetPathById.set(rid, target);
    }
  }

  const images = [];
  const sheetInfos = [];
  for (const s of sheetNodes) {
    const rid = s.attrs['r:id'];
    const path = sheetPathById.get(rid) || (sheetsOrder[sheetInfos.length] ? 'xl/' + sheetsOrder[sheetInfos.length].replace(/^\/?/, '') : null);
    sheetInfos.push({ name: s.attrs.name, state: s.attrs.state || 'visible', path });
  }

  for (const info of sheetInfos) {
    const xml = info.path ? get(info.path) : null;
    if (!xml) {
      sheets.push(emptySheet(info.name));
      continue;
    }
    const sheet = parseWorksheet(xml, { shared, styles, images });
    sheet.name = info.name;
    sheet.hidden = info.state !== 'visible';
    if (info.path) {
      const relsPath = info.path.replace(/([^/]*)$/, '_rels/$1.rels');
      const sheetRels = get(relsPath);
      if (sheetRels) attachDrawing(sheet, info.path, sheetRels, files, styles, images);
    }
    sheets.push(sheet);
  }

  return { sheets, global: { images, styles } };
}

function emptySheet(name) {
  return {
    name,
    hidden: false,
    cells: new Map(),
    maxRow: -1,
    maxCol: -1,
    merges: [],
    colWidths: new Map(),
    colHidden: new Map(),
    rowHeights: new Map(),
    rowHidden: new Map(),
    rowOutline: new Map(),
    defaultColWidth: 8.43,
    images: [],
  };
}

function parseWorksheet(xml, ctx) {
  const sheet = emptySheet('');
  const { shared, styles, images } = ctx;
  const doc = parseXml(xml);

  // размеры листа: в некоторых файлах dimension содержит огромный диапазон
  // (A1:I1048576) из-за форматирования — поэтому maxRow/maxCol считаем по ячейкам.
  const dim = findFirst(doc, 'dimension');
  if (dim && dim.attrs.ref) {
    const parts = dim.attrs.ref.split(':');
    const a = parseRef(parts[0]);
    const b = parseRef(parts[1] || parts[0]);
    if (a && b) {
      sheet.dimRows = b.r + 1;
      sheet.dimCols = b.c + 1;
    }
  }

  const colsNode = findFirst(doc, 'cols');
  if (colsNode) {
    for (const c of childrenByName(colsNode, 'col')) {
      const min = parseInt(c.attrs.min, 10) - 1;
      const max = parseInt(c.attrs.max, 10) - 1;
      const width = parseFloat(c.attrs.width || '0');
      const hidden = c.attrs.hidden === '1' || c.attrs.hidden === 'true';
      for (let i = min; i <= max; i++) {
        sheet.colWidths.set(i, width);
        if (hidden) sheet.colHidden.set(i, true);
      }
    }
  }

  const sheetData = findFirst(doc, 'sheetData');
  // Формально лист может тянуться до 1048576-й строки (например, в конце стоит
  // =SUM(E1:E1048575)). Для отрисовки такие «хвосты» бессмысленны: обрезаем
  // по последней строке, где есть реальные данные (текст/число или картинка).
  if (sheetData) {
    for (const row of childrenByName(sheetData, 'row')) {
      const rIdx = parseInt(row.attrs.r, 10) - 1;
      if (Number.isNaN(rIdx)) continue;
      if (row.attrs.ht) sheet.rowHeights.set(rIdx, parseFloat(row.attrs.ht));
      if (row.attrs.hidden === '1') sheet.rowHidden.set(rIdx, true);
      if (row.attrs.outlineLevel) sheet.rowOutline.set(rIdx, parseInt(row.attrs.outlineLevel, 10));
      for (const c of childrenByName(row, 'c')) {
        const ref = parseRef(c.attrs.r);
        if (!ref) continue;
        const t = c.attrs.t || 'n';
        const styleIdx = c.attrs.s !== undefined ? parseInt(c.attrs.s, 10) : 0;
        const vNode = childByName(c, 'v');
        const isNode = childByName(c, 'is');
        let cell;
        if (t === 's') {
          const idx = vNode ? parseInt(vNode.text, 10) : -1;
          cell = { t: 's', v: shared[idx] ?? '', xf: styleIdx };
        } else if (t === 'inlineStr') {
          const texts = [];
          const collect = (node) => {
            for (const ch of node.children) {
              if (localName(ch.name) === 't') texts.push(ch.text);
              else collect(ch);
            }
          };
          if (isNode) collect(isNode);
          cell = { t: 's', v: texts.join(''), xf: styleIdx };
        } else if (t === 'str') {
          cell = { t: 's', v: vNode ? vNode.text : '', xf: styleIdx };
        } else if (t === 'b') {
          cell = { t: 'b', v: vNode && vNode.text === '1', xf: styleIdx };
        } else if (t === 'e') {
          cell = { t: 'e', v: vNode ? vNode.text : '', xf: styleIdx };
        } else {
          const num = vNode ? parseFloat(vNode.text) : null;
          if (num === null || Number.isNaN(num)) cell = { t: 'z', v: null, xf: styleIdx };
          else cell = { t: 'n', v: num, xf: styleIdx };
        }
        sheet.cells.set(ref.r + ',' + ref.c, cell);
        const hasValue = !(cell.t === 'z' || cell.v === null || cell.v === undefined || cell.v === '');
        const isTotal = !!c.children.find((x) => localName(x.name) === 'f');
        if (hasValue && !isTotal) {
          if (ref.r > sheet.maxRow) sheet.maxRow = ref.r;
          if (ref.c > sheet.maxCol) sheet.maxCol = ref.c;
        }
      }
    }
  }

  sheet.maxRow = Math.max(sheet.maxRow, ...sheet.images.map((i) => i.row), 0);
  sheet.maxCol = Math.max(sheet.maxCol, ...sheet.images.map((i) => i.col), 0);

  const mergesNode = findFirst(doc, 'mergeCells');
  if (mergesNode) {
    for (const m of childrenByName(mergesNode, 'mergeCell')) {
      const range = (m.attrs.ref || '').split(':');
      const a = parseRef(range[0]);
      const b = parseRef(range[1] || range[0]);
      if (a && b) sheet.merges.push({ r0: a.r, r1: b.r, c0: a.c, c1: b.c });
    }
  }

  return sheet;
}

/** Подключает drawing (картинки) листа. */
function attachDrawing(sheet, sheetPath, sheetRelsXml, files, styles, images) {
  const rdoc = parseXml(sheetRelsXml);
  const rels = new Map();
  const sheetDir = sheetPath.replace(/[^/]+$/, '');
  for (const r of findAll(rdoc, 'Relationship')) {
    const target = normalizePath(sheetDir + (r.attrs.Target || ''));
    rels.set(r.attrs.Id, target);
  }
  const drawingRel = [...rels.values()].find((t) => /drawings\/drawing[^/]*\.xml$/i.test(t));
  if (!drawingRel) return;
  const xml = files[drawingRel] ? strFromU8(files[drawingRel]) : null;
  if (!xml) return;
  parseDrawingXml(xml, drawingRel, rels, files, images, sheet);
}

/** Убирает "../" и "./" из пути внутри архива. */
function normalizePath(p) {
  const parts = [];
  for (const seg of String(p).split('/')) {
    if (seg === '.' || seg === '') continue;
    if (seg === '..') parts.pop();
    else parts.push(seg);
  }
  return parts.join('/');
}

function parseDrawingXml(xml, drawingPath, sheetRels, files, images, sheet) {
  const doc = parseXml(xml);
  const drawingDir = drawingPath.replace(/[^/]+$/, '');
  const relsPath = drawingDir + '_rels/' + drawingPath.split('/').pop() + '.rels';
  const relMap = new Map();
  if (files[relsPath]) {
    const rdoc = parseXml(strFromU8(files[relsPath]));
    for (const r of findAll(rdoc, 'Relationship')) {
      relMap.set(r.attrs.Id, normalizePath(drawingDir + (r.attrs.Target || '')));
    }
  }
  const anchors = [];
  const collectAnchors = (node) => {
    for (const c of node.children) {
      const ln = localName(c.name);
      if (ln === 'twoCellAnchor' || ln === 'oneCellAnchor' || ln === 'absoluteAnchor') anchors.push(c);
      else collectAnchors(c);
    }
  };
  collectAnchors(doc);
  for (const anchor of anchors) {
    const from = childByName(anchor, 'from');
    const to = childByName(anchor, 'to');
    const ext = childByName(anchor, 'ext');
    if (!from) continue;
    const col = parseInt((childByName(from, 'col') || { text: '0' }).text, 10);
    const row = parseInt((childByName(from, 'row') || { text: '0' }).text, 10);
    const blip = findFirst(anchor, 'blip');
    if (!blip) continue;
    const embed = blip.attrs['r:embed'] || blip.attrs.embed;
    let imgPath = embed ? relMap.get(embed) : null;
    if (!imgPath) continue;
    const data = files[imgPath];
    if (!data) continue;
    const kind = /\.png$/i.test(imgPath) ? 'png'
      : /\.(jpg|jpeg)$/i.test(imgPath) ? 'jpg'
      : /\.gif$/i.test(imgPath) ? 'gif'
      : /\.bmp$/i.test(imgPath) ? 'bmp'
      : /\.(emf|wmf)$/i.test(imgPath) ? 'emf'
      : 'bin';
    const imgIndex = images.length;
    images.push({ index: imgIndex, kind, data: Buffer.from(data) });
    const col2 = to ? parseInt((childByName(to, 'col') || { text: String(col) }).text, 10) : col;
    const row2 = to ? parseInt((childByName(to, 'row') || { text: String(row) }).text, 10) : row;
    sheet.images.push({
      row: Math.min(row, row2),
      col: Math.min(col, col2),
      row2: Math.max(row, row2),
      col2: Math.max(col, col2),
      // смещения в EMU (1 px = 9525 EMU) — по ним считаем реальный размер фото
      x: from && childByName(from, 'colOff') ? parseInt(childByName(from, 'colOff').text, 10) : 0,
      y: from && childByName(from, 'rowOff') ? parseInt(childByName(from, 'rowOff').text, 10) : 0,
      dx2: to && childByName(to, 'colOff') ? parseInt(childByName(to, 'colOff').text, 10) : 0,
      dy2: to && childByName(to, 'rowOff') ? parseInt(childByName(to, 'rowOff').text, 10) : 0,
      imgIndex,
      cx: ext && ext.attrs.cx ? parseInt(ext.attrs.cx, 10) : 0,
      cy: ext && ext.attrs.cy ? parseInt(ext.attrs.cy, 10) : 0,
    });
  }
}

module.exports = { parseXlsx, parseXml, parseStyles, decodeXml, localName, childByName, childrenByName, findAll, findFirst };
