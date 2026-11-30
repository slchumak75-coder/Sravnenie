/**
 * Размеры картинок по их заголовкам (без декодирования).
 * Нужны, чтобы рисовать фото «как в прайсе»: в натуральную величину,
 * а не квадратиком-заглушкой.
 */
function jpegSize(buf) {
  if (!buf || buf.length < 24) return null;
  let p = 2;
  while (p + 9 < buf.length) {
    if (buf[p] !== 0xff) { p++; continue; }
    const m = buf[p + 1];
    if (m === 0xd8 || m === 0x01 || (m >= 0xd0 && m <= 0xd7)) { p += 2; continue; }
    if (m >= 0xc0 && m <= 0xcf && m !== 0xc4 && m !== 0xc8 && m !== 0xcc) {
      return { w: buf.readUInt16BE(p + 7), h: buf.readUInt16BE(p + 5) };
    }
    const len = buf.readUInt16BE(p + 2);
    if (len < 2) return null;
    p += 2 + len;
  }
  return null;
}

function pngSize(buf) {
  if (!buf || buf.length < 24) return null;
  if (buf[0] !== 0x89 || buf[1] !== 0x50) return null;
  return { w: buf.readUInt32BE(16), h: buf.readUInt32BE(20) };
}

function imageSize(entry) {
  if (!entry || !entry.data) return null;
  if (entry.kind === 'jpg') return jpegSize(entry.data);
  if (entry.kind === 'png') return pngSize(entry.data);
  return null;
}

module.exports = { imageSize, jpegSize, pngSize };
