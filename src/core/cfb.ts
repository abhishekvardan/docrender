// Compound File Binary (OLE2 / "structured storage") reader — the container of legacy Office
// files (.doc, .xls, .ppt) and of encrypted OOXML. Implements MS-CFB: header, DIFAT, FAT,
// mini-FAT, red-black directory (read as a flat array) and stream extraction.

export interface CfbEntry { name: string; type: number; start: number; size: number; index: number; child: number; left: number; right: number }

const END = 0xfffffffe, FREE = 0xffffffff;

export class CompoundFile {
  readonly entries: CfbEntry[] = [];
  private sectorSize: number;
  private fat: Uint32Array;
  private miniFat: Uint32Array = new Uint32Array(0);
  private miniStream: Uint8Array = new Uint8Array(0);
  private miniCutoff: number;
  private v: DataView;

  static isCfb(b: Uint8Array) {
    return b.length >= 8 && b[0] === 0xd0 && b[1] === 0xcf && b[2] === 0x11 && b[3] === 0xe0 && b[4] === 0xa1 && b[5] === 0xb1 && b[6] === 0x1a && b[7] === 0xe1;
  }

  constructor(private data: Uint8Array) {
    if (!CompoundFile.isCfb(data)) throw new Error('Not a Compound File (bad signature)');
    this.v = new DataView(data.buffer, data.byteOffset, data.byteLength);
    const v = this.v;
    this.sectorSize = 1 << v.getUint16(0x1e, true);
    const miniShift = v.getUint16(0x20, true);
    const nFat = v.getUint32(0x2c, true);
    const dirStart = v.getUint32(0x30, true);
    this.miniCutoff = v.getUint32(0x38, true);
    const miniFatStart = v.getUint32(0x3c, true);
    const nMiniFat = v.getUint32(0x40, true);
    let difatStart = v.getUint32(0x44, true);
    const nDifat = v.getUint32(0x48, true);

    // DIFAT: 109 entries in the header, then chained DIFAT sectors.
    const fatSectors: number[] = [];
    for (let i = 0; i < 109 && fatSectors.length < nFat; i++) {
      const s = v.getUint32(0x4c + i * 4, true);
      if (s !== FREE) fatSectors.push(s);
    }
    const per = this.sectorSize / 4;
    for (let d = 0; d < nDifat && difatStart !== END && difatStart !== FREE; d++) {
      const off = this.off(difatStart);
      for (let i = 0; i < per - 1 && fatSectors.length < nFat; i++) {
        const s = v.getUint32(off + i * 4, true);
        if (s !== FREE) fatSectors.push(s);
      }
      difatStart = v.getUint32(off + (per - 1) * 4, true);
    }
    this.fat = new Uint32Array(fatSectors.length * per);
    fatSectors.forEach((s, i) => {
      const off = this.off(s);
      for (let k = 0; k < per; k++) this.fat[i * per + k] = off + k * 4 + 4 <= data.length ? v.getUint32(off + k * 4, true) : FREE;
    });

    // Directory
    const dir = this.chain(dirStart);
    for (let i = 0; i * 128 + 128 <= dir.length; i++) {
      const o = i * 128;
      const dv = new DataView(dir.buffer, dir.byteOffset + o, 128);
      const nameLen = dv.getUint16(64, true);
      const type = dv.getUint8(66);
      if (type === 0) { this.entries.push({ name: '', type: 0, start: 0, size: 0, index: i, child: -1, left: -1, right: -1 }); continue; }
      let name = '';
      for (let k = 0; k + 2 <= Math.min(nameLen, 64) - 2; k += 2) name += String.fromCharCode(dv.getUint16(k, true));
      this.entries.push({
        name, type, index: i,
        left: dv.getInt32(68, true), right: dv.getInt32(72, true), child: dv.getInt32(76, true),
        start: dv.getUint32(116, true),
        size: this.sectorSize === 512 ? dv.getUint32(120, true) : Number(dv.getBigUint64(120, true)),
      });
    }
    const root = this.entries[0];
    if (root && root.type === 5) {
      this.miniStream = this.chain(root.start).subarray(0, root.size);
      if (nMiniFat && miniFatStart !== END) {
        const mf = this.chain(miniFatStart);
        this.miniFat = new Uint32Array(mf.buffer.slice(mf.byteOffset, mf.byteOffset + (mf.byteLength & ~3)));
      }
    }
    this.miniSize = 1 << miniShift;
  }
  private miniSize = 64;

  private off(sector: number) { return (sector + 1) * this.sectorSize; }

  private chain(start: number, limit = Infinity): Uint8Array {
    const parts: number[] = [];
    let s = start, guard = 0;
    while (s !== END && s !== FREE && s < this.fat.length && guard++ < 1e7) { parts.push(s); if (parts.length * this.sectorSize >= limit) break; s = this.fat[s]; }
    const out = new Uint8Array(parts.length * this.sectorSize);
    parts.forEach((p, i) => { const o = this.off(p); out.set(this.data.subarray(o, Math.min(o + this.sectorSize, this.data.length)), i * this.sectorSize); });
    return out;
  }

  private miniChain(start: number, size: number): Uint8Array {
    const out = new Uint8Array(size);
    let s = start, o = 0, guard = 0;
    while (s !== END && s !== FREE && o < size && guard++ < 1e7) {
      const from = s * this.miniSize;
      const n = Math.min(this.miniSize, size - o);
      out.set(this.miniStream.subarray(from, from + n), o);
      o += n; s = this.miniFat[s];
    }
    return out;
  }

  /** Stream names directly below the root storage (or anywhere, if deep=true). */
  streamNames(): string[] { return this.entries.filter((e) => e.type === 2).map((e) => e.name); }

  has(name: string) { return this.entries.some((e) => e.type !== 0 && e.name.toLowerCase() === name.toLowerCase()); }

  /** Read a stream by (case-insensitive) name. Paths like "ObjectPool/_123/Ole" are not needed by
   *  the current adapters, so lookup is by leaf name; the first match in directory order wins. */
  stream(name: string): Uint8Array | undefined {
    const e = this.entries.find((x) => x.type === 2 && x.name.toLowerCase() === name.toLowerCase());
    if (!e) return undefined;
    return e.size < this.miniCutoff ? this.miniChain(e.start, e.size) : this.chain(e.start, e.size).subarray(0, e.size);
  }
}
