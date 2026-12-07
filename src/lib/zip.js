/*
 * Minimal ZIP reader for Office Open XML packages.
 *
 * Reads the central directory, then decompresses a single entry with
 * DecompressionStream("deflate-raw"). No dependencies: this runs inside a
 * Thunderbird background page and inside Node for the tests.
 */
var SGZip = (function () {
  const EOCD_SIG = 0x06054b50;
  const CEN_SIG = 0x02014b50;
  const LOC_SIG = 0x04034b50;
  const MAX_COMMENT = 65535;

  function view(bytes) {
    return new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  }

  function findEOCD(bytes) {
    const dv = view(bytes);
    const stop = Math.max(0, bytes.length - 22 - MAX_COMMENT);
    for (let i = bytes.length - 22; i >= stop; i--) {
      if (dv.getUint32(i, true) === EOCD_SIG) return i;
    }
    return -1;
  }

  // Returns Map<name, {offset, method, compSize, size}>.
  function entries(bytes) {
    const dv = view(bytes);
    const eocd = findEOCD(bytes);
    if (eocd < 0) throw new Error("ZIP: end of central directory not found");
    const count = dv.getUint16(eocd + 10, true);
    let p = dv.getUint32(eocd + 16, true);
    const out = new Map();
    const dec = new TextDecoder("utf-8");
    for (let n = 0; n < count; n++) {
      if (p + 46 > bytes.length) break;
      if (dv.getUint32(p, true) !== CEN_SIG) break;
      const method = dv.getUint16(p + 10, true);
      const compSize = dv.getUint32(p + 20, true);
      const size = dv.getUint32(p + 24, true);
      const nameLen = dv.getUint16(p + 28, true);
      const extraLen = dv.getUint16(p + 30, true);
      const commentLen = dv.getUint16(p + 32, true);
      const localOffset = dv.getUint32(p + 42, true);
      const name = dec.decode(bytes.subarray(p + 46, p + 46 + nameLen));
      out.set(name, { offset: localOffset, method, compSize, size });
      p += 46 + nameLen + extraLen + commentLen;
    }
    return out;
  }

  async function readEntry(bytes, entry) {
    const dv = view(bytes);
    const o = entry.offset;
    if (o + 30 > bytes.length || dv.getUint32(o, true) !== LOC_SIG) {
      throw new Error("ZIP: bad local file header");
    }
    const nameLen = dv.getUint16(o + 26, true);
    const extraLen = dv.getUint16(o + 28, true);
    const start = o + 30 + nameLen + extraLen;
    const length = entry.compSize || entry.size;
    const data = bytes.subarray(start, start + length);
    if (entry.method === 0) return data;
    if (entry.method !== 8) {
      throw new Error("ZIP: unsupported compression method " + entry.method);
    }
    const stream = new Blob([data]).stream().pipeThrough(
      new DecompressionStream("deflate-raw")
    );
    return new Uint8Array(await new Response(stream).arrayBuffer());
  }

  // Returns the entry as UTF-8 text, or null when the entry is absent.
  async function readText(bytes, name) {
    const entry = entries(bytes).get(name);
    if (!entry) return null;
    return new TextDecoder("utf-8").decode(await readEntry(bytes, entry));
  }

  return { entries, readEntry, readText };
})();

if (typeof globalThis !== "undefined") globalThis.SGZip = SGZip;
