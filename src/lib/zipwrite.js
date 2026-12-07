/*
 * Minimal ZIP writer.
 *
 * Rebuilds an existing archive with some entries replaced or added. Every
 * entry is re-compressed with CompressionStream("deflate-raw") and stored
 * uncompressed when that turns out smaller. Fixed timestamps keep the output
 * deterministic, which the tests rely on.
 */
var SGZipWrite = (function () {
  const textEncoder = new TextEncoder();

  const CRC_TABLE = (() => {
    const table = new Uint32Array(256);
    for (let i = 0; i < 256; i++) {
      let c = i;
      for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
      table[i] = c >>> 0;
    }
    return table;
  })();

  function crc32(bytes) {
    let crc = 0xffffffff;
    for (let i = 0; i < bytes.length; i++) {
      crc = CRC_TABLE[(crc ^ bytes[i]) & 0xff] ^ (crc >>> 8);
    }
    return (crc ^ 0xffffffff) >>> 0;
  }

  async function deflateRaw(bytes) {
    const stream = new Blob([bytes]).stream().pipeThrough(new CompressionStream("deflate-raw"));
    return new Uint8Array(await new Response(stream).arrayBuffer());
  }

  async function rebuild(bytes, changes) {
    const replaced = (changes && changes.replace) || {};
    const added = (changes && changes.add) || {};
    const entries = SGZip.entries(bytes);

    const names = [];
    for (const name of entries.keys()) {
      if (!name.endsWith("/")) names.push(name);
    }
    for (const name of Object.keys(added)) {
      if (!names.includes(name)) names.push(name);
    }

    const parts = [];
    const central = [];
    let offset = 0;

    for (const name of names) {
      const nameBytes = textEncoder.encode(name);
      let data;
      if (Object.prototype.hasOwnProperty.call(replaced, name)) data = replaced[name];
      else if (Object.prototype.hasOwnProperty.call(added, name)) data = added[name];
      else data = await SGZip.readEntry(bytes, entries.get(name));

      if (!(data instanceof Uint8Array)) data = textEncoder.encode(String(data));

      const crc = crc32(data);
      const compressed = await deflateRaw(data);
      const useDeflate = compressed.length < data.length;
      const body = useDeflate ? compressed : data;
      const method = useDeflate ? 8 : 0;

      const local = new DataView(new ArrayBuffer(30));
      local.setUint32(0, 0x04034b50, true);
      local.setUint16(4, 20, true);
      local.setUint16(6, 0x0800, true); // UTF-8 names
      local.setUint16(8, method, true);
      local.setUint16(10, 0, true); // time
      local.setUint16(12, 0x0021, true); // 1980-01-01
      local.setUint32(14, crc, true);
      local.setUint32(18, body.length, true);
      local.setUint32(22, data.length, true);
      local.setUint16(26, nameBytes.length, true);
      local.setUint16(28, 0, true);

      const header = new DataView(new ArrayBuffer(46));
      header.setUint32(0, 0x02014b50, true);
      header.setUint16(4, 20, true);
      header.setUint16(6, 20, true);
      header.setUint16(8, 0x0800, true);
      header.setUint16(10, method, true);
      header.setUint16(12, 0, true);
      header.setUint16(14, 0x0021, true);
      header.setUint32(16, crc, true);
      header.setUint32(20, body.length, true);
      header.setUint32(24, data.length, true);
      header.setUint16(28, nameBytes.length, true);
      header.setUint16(30, 0, true);
      header.setUint16(32, 0, true);
      header.setUint16(34, 0, true);
      header.setUint16(36, 0, true);
      header.setUint32(38, 0, true);
      header.setUint32(42, offset, true);

      parts.push(new Uint8Array(local.buffer), nameBytes, body);
      central.push(new Uint8Array(header.buffer), nameBytes);
      offset += 30 + nameBytes.length + body.length;
    }

    const centralBytes = concat(central);
    const end = new DataView(new ArrayBuffer(22));
    end.setUint32(0, 0x06054b50, true);
    end.setUint16(8, names.length, true);
    end.setUint16(10, names.length, true);
    end.setUint32(12, centralBytes.length, true);
    end.setUint32(16, offset, true);

    return concat([concat(parts), centralBytes, new Uint8Array(end.buffer)]);
  }

  function concat(chunks) {
    let total = 0;
    for (const c of chunks) total += c.length;
    const out = new Uint8Array(total);
    let at = 0;
    for (const c of chunks) {
      out.set(c, at);
      at += c.length;
    }
    return out;
  }

  return { rebuild, crc32 };
})();

if (typeof globalThis !== "undefined") globalThis.SGZipWrite = SGZipWrite;
