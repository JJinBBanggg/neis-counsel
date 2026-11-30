/* 최소 ZIP 읽기/쓰기 (외부 라이브러리 없음)
 * - 변경하지 않은 항목은 원본 압축 바이트를 그대로 복사해 원본 구조를 최대한 보존합니다.
 * - 브라우저 내장 CompressionStream / DecompressionStream('deflate-raw') 사용 */
(function (global) {
  'use strict';

  const CRC_TABLE = (() => {
    const t = new Uint32Array(256);
    for (let n = 0; n < 256; n++) {
      let c = n;
      for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
      t[n] = c >>> 0;
    }
    return t;
  })();

  function crc32(bytes) {
    let c = 0xffffffff;
    for (let i = 0; i < bytes.length; i++) c = CRC_TABLE[(c ^ bytes[i]) & 0xff] ^ (c >>> 8);
    return (c ^ 0xffffffff) >>> 0;
  }

  async function streamThrough(bytes, stream) {
    const res = new Response(new Blob([bytes]).stream().pipeThrough(stream));
    return new Uint8Array(await res.arrayBuffer());
  }
  const inflateRaw = (b) => streamThrough(b, new DecompressionStream('deflate-raw'));
  const deflateRaw = (b) => streamThrough(b, new CompressionStream('deflate-raw'));

  class ZipArchive {
    constructor() {
      this.entries = []; // {name, method, flags, time, date, crc, compSize, size, raw, extAttr, versionMadeBy, data?}
    }

    static async read(buffer) {
      const u8 = buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer);
      const dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
      let eocd = -1;
      for (let i = u8.length - 22; i >= Math.max(0, u8.length - 65557); i--) {
        if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
      }
      if (eocd < 0) throw new Error('ZIP 구조를 찾을 수 없습니다.');
      const count = dv.getUint16(eocd + 10, true);
      let p = dv.getUint32(eocd + 16, true);
      const zip = new ZipArchive();
      const dec = new TextDecoder();
      for (let i = 0; i < count; i++) {
        if (dv.getUint32(p, true) !== 0x02014b50) throw new Error('ZIP 중앙 디렉터리 오류');
        const e = {
          versionMadeBy: dv.getUint16(p + 4, true),
          flags: dv.getUint16(p + 8, true),
          method: dv.getUint16(p + 10, true),
          time: dv.getUint16(p + 12, true),
          date: dv.getUint16(p + 14, true),
          crc: dv.getUint32(p + 16, true),
          compSize: dv.getUint32(p + 20, true),
          size: dv.getUint32(p + 24, true),
          extAttr: dv.getUint32(p + 38, true),
        };
        const nameLen = dv.getUint16(p + 28, true);
        const extraLen = dv.getUint16(p + 30, true);
        const commentLen = dv.getUint16(p + 32, true);
        const localOff = dv.getUint32(p + 42, true);
        e.name = dec.decode(u8.subarray(p + 46, p + 46 + nameLen));
        const lNameLen = dv.getUint16(localOff + 26, true);
        const lExtraLen = dv.getUint16(localOff + 28, true);
        const start = localOff + 30 + lNameLen + lExtraLen;
        e.raw = u8.slice(start, start + e.compSize);
        zip.entries.push(e);
        p += 46 + nameLen + extraLen + commentLen;
      }
      return zip;
    }

    has(name) { return this.entries.some((e) => e.name === name); }
    get(name) { return this.entries.find((e) => e.name === name); }
    names() { return this.entries.map((e) => e.name); }

    async bytes(name) {
      const e = this.get(name);
      if (!e) return null;
      if (e.data) return e.data;
      if (e.method === 0) return e.raw;
      if (e.method === 8) return inflateRaw(e.raw);
      throw new Error('지원하지 않는 압축 방식: ' + e.method);
    }

    async text(name) {
      const b = await this.bytes(name);
      return b ? new TextDecoder('utf-8').decode(b) : null;
    }

    /** 항목 내용 교체(새로 압축). 나머지 항목은 원본 바이트 유지 */
    async setText(name, str) {
      const data = new TextEncoder().encode(str);
      const e = this.get(name);
      const raw = await deflateRaw(data);
      const upd = { method: 8, crc: crc32(data), size: data.length, compSize: raw.length, raw, data, flags: 0 };
      if (e) Object.assign(e, upd);
      else this.entries.push(Object.assign({ name, versionMadeBy: 20, time: 0, date: 0x21, extAttr: 0 }, upd));
    }

    clone() {
      const z = new ZipArchive();
      z.entries = this.entries.map((e) => Object.assign({}, e));
      return z;
    }

    toUint8Array() {
      const enc = new TextEncoder();
      const parts = [];
      const central = [];
      let offset = 0;
      for (const e of this.entries) {
        const name = enc.encode(e.name);
        const flags = (e.flags & ~0x0008) | (/[^\x00-\x7f]/.test(e.name) ? 0x0800 : 0);
        const lh = new DataView(new ArrayBuffer(30));
        lh.setUint32(0, 0x04034b50, true);
        lh.setUint16(4, 20, true);
        lh.setUint16(6, flags, true);
        lh.setUint16(8, e.method, true);
        lh.setUint16(10, e.time, true);
        lh.setUint16(12, e.date, true);
        lh.setUint32(14, e.crc, true);
        lh.setUint32(18, e.raw.length, true);
        lh.setUint32(22, e.size, true);
        lh.setUint16(26, name.length, true);
        lh.setUint16(28, 0, true);
        parts.push(new Uint8Array(lh.buffer), name, e.raw);

        const ch = new DataView(new ArrayBuffer(46));
        ch.setUint32(0, 0x02014b50, true);
        ch.setUint16(4, e.versionMadeBy || 20, true);
        ch.setUint16(6, 20, true);
        ch.setUint16(8, flags, true);
        ch.setUint16(10, e.method, true);
        ch.setUint16(12, e.time, true);
        ch.setUint16(14, e.date, true);
        ch.setUint32(16, e.crc, true);
        ch.setUint32(20, e.raw.length, true);
        ch.setUint32(24, e.size, true);
        ch.setUint16(28, name.length, true);
        ch.setUint32(38, e.extAttr || 0, true);
        ch.setUint32(42, offset, true);
        central.push(new Uint8Array(ch.buffer), name);
        offset += 30 + name.length + e.raw.length;
      }
      const cdSize = central.reduce((s, a) => s + a.length, 0);
      const end = new DataView(new ArrayBuffer(22));
      end.setUint32(0, 0x06054b50, true);
      end.setUint16(8, this.entries.length, true);
      end.setUint16(10, this.entries.length, true);
      end.setUint32(12, cdSize, true);
      end.setUint32(16, offset, true);
      const all = parts.concat(central, [new Uint8Array(end.buffer)]);
      const out = new Uint8Array(all.reduce((s, a) => s + a.length, 0));
      let o = 0;
      for (const a of all) { out.set(a, o); o += a.length; }
      return out;
    }
  }

  global.ZipArchive = ZipArchive;
  global.crc32 = crc32;
})(window);
