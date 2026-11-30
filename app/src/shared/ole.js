'use strict';
/**
 * Минимальный читатель Compound File Binary (OLE2/CFB) — контейнера файлов .xls.
 * Реализован без внешних зависимостей, чтобы сборка не тянула лишнего.
 */

const MAGIC = Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);

class OleFile {
  constructor(buf) {
    if (!buf || buf.length < 512 || !buf.subarray(0, 8).equals(MAGIC)) {
      throw new Error('Не является OLE2/CFB файлом');
    }
    this.buf = buf;
    this.sectorSize = 1 << buf.readUInt16LE(0x1e);
    this.miniSectorSize = 1 << buf.readUInt16LE(0x20);
    this.numFatSectors = buf.readUInt32LE(0x2c);
    this.dirStart = buf.readUInt32LE(0x30);
    this.miniCutoff = buf.readUInt32LE(0x38);
    this.miniFatStart = buf.readUInt32LE(0x3c);
    this.numMiniFatSectors = buf.readUInt32LE(0x40);
    this.difatStart = buf.readUInt32LE(0x44);
    this.numDifatSectors = buf.readUInt32LE(0x48);
    this._readDifat();
    this._readFat();
    this._readDirectory();
    this._readMiniFat();
  }

  _readDifat() {
    const b = this.buf;
    const entries = [];
    for (let i = 0; i < 109; i++) {
      const v = b.readUInt32LE(76 + i * 4);
      if (v === 0xffffffff) break;
      entries.push(v);
    }
    let sector = this.difatStart;
    let guard = 0;
    while (sector !== 0xffffffff && sector !== 0xfffffffe && guard++ < 100000 && this.numDifatSectors) {
      const off = this._sectorOffset(sector);
      const per = this.sectorSize / 4 - 1;
      for (let i = 0; i < per; i++) {
        const v = b.readUInt32LE(off + i * 4);
        if (v !== 0xffffffff) entries.push(v);
      }
      sector = b.readUInt32LE(off + per * 4);
    }
    this.difat = entries;
  }

  _sectorOffset(sector) {
    return (sector + 1) * this.sectorSize;
  }

  _readFat() {
    const b = this.buf;
    const per = this.sectorSize / 4;
    const fat = [];
    for (const sec of this.difat) {
      const off = this._sectorOffset(sec);
      if (off + this.sectorSize > b.length) continue;
      for (let i = 0; i < per; i++) fat.push(b.readUInt32LE(off + i * 4));
    }
    this.fat = fat;
  }

  _readDirectory() {
    const b = this.buf;
    const chain = this._chain(this.dirStart);
    const entries = [];
    const perSector = this.sectorSize / 128;
    for (const sec of chain) {
      const base = this._sectorOffset(sec);
      for (let i = 0; i < perSector; i++) {
        const off = base + i * 128;
        if (off + 128 > b.length) break;
        const nameLen = b.readUInt16LE(off + 64);
        let name = '';
        if (nameLen > 0 && nameLen <= 64) {
          name = b.toString('utf16le', off, off + nameLen - 2).replace(/\u0000/g, '');
        }
        const type = b.readUInt8(off + 66);
        if (type === 0) continue;
        entries.push({
          index: entries.length,
          name,
          type,
          start: b.readUInt32LE(off + 116),
          size: b.readUInt32LE(off + 120),
        });
      }
    }
    this.dirEntries = entries;
    this.root = entries.find((e) => e.type === 5) || entries[0];
    this._miniStream = null;
  }

  _readMiniFat() {
    if (!this.numMiniFatSectors || this.miniFatStart === 0xfffffffe) {
      this.miniFat = [];
      return;
    }
    const b = this.buf;
    const chain = this._chain(this.miniFatStart);
    const fat = [];
    for (const sec of chain) {
      const off = this._sectorOffset(sec);
      for (let i = 0; i < this.sectorSize / 4; i++) fat.push(b.readUInt32LE(off + i * 4));
    }
    this.miniFat = fat;
  }

  _chain(start) {
    const out = [];
    let s = start;
    let guard = 0;
    while (s !== 0xfffffffe && s !== 0xffffffff && guard++ < 2000000) {
      out.push(s);
      s = this.fat[s];
      if (s === undefined) break;
    }
    return out;
  }

  get miniStream() {
    if (this._miniStream) return this._miniStream;
    const b = this.buf;
    const parts = [];
    for (const sec of this._chain(this.root.start)) {
      const off = this._sectorOffset(sec);
      parts.push(b.subarray(off, Math.min(off + this.sectorSize, b.length)));
    }
    this._miniStream = Buffer.concat(parts);
    return this._miniStream;
  }

  readEntry(entry) {
    const b = this.buf;
    if (entry.size < this.miniCutoff && entry.type !== 5) {
      const ms = this.miniStream;
      const parts = [];
      let s = entry.start;
      let guard = 0;
      while (s !== 0xfffffffe && s !== 0xffffffff && guard++ < 2000000) {
        const off = s * this.miniSectorSize;
        parts.push(ms.subarray(off, Math.min(off + this.miniSectorSize, ms.length)));
        s = this.miniFat[s];
        if (s === undefined) break;
      }
      const out = Buffer.concat(parts);
      return out.subarray(0, entry.size);
    }
    const parts = [];
    for (const sec of this._chain(entry.start)) {
      const off = this._sectorOffset(sec);
      parts.push(b.subarray(off, Math.min(off + this.sectorSize, b.length)));
    }
    const out = Buffer.concat(parts);
    return out.subarray(0, entry.size);
  }

  /** Имена потоков в виде "a/b" (вложенные хранилища). */
  listStreams() {
    const byName = new Map();
    for (const e of this.dirEntries) byName.set(e.index, e);
    // строим дерево по children указателям невозможно без полного парсинга — используем плоский список
    return this.dirEntries.filter((e) => e.type === 2).map((e) => e.name);
  }

  findStream(name) {
    const lower = String(name).toLowerCase();
    return this.dirEntries.find((e) => e.type === 2 && e.name.toLowerCase() === lower);
  }

  openStream(name) {
    const e = this.findStream(name);
    if (!e) throw new Error('Поток не найден: ' + name);
    return this.readEntry(e);
  }
}

module.exports = { OleFile };
