/*
 * Writing the General label into a PDF.
 *
 * A PDF label lives in the XMP metadata stream (pdfx:MSIP_Label_<GUID>_*), and
 * the Purview client also mirrors it into the document information dictionary.
 * Rather than rewriting the whole document, this appends an incremental update:
 * a new version of the metadata object, a new version of the Info dictionary
 * when it can be found, a cross-reference table and a trailer with /Prev.
 *
 * Nothing is re-encoded, so the pages, fonts and streams are untouched.
 */
var SGPDFWrite = (function () {
  const PDFX_NS = "http://ns.adobe.com/pdfx/1.3/";

  /* ---------- tokenizer ---------- */

  function isWhite(code) {
    return code === 0x20 || code === 0x0a || code === 0x0d || code === 0x09 || code === 0x0c || code === 0x00;
  }

  function Stream(text, pos) {
    this.text = text;
    this.pos = pos;
  }

  Stream.prototype.skip = function () {
    for (;;) {
      while (this.pos < this.text.length && isWhite(this.text.charCodeAt(this.pos))) this.pos++;
      if (this.text[this.pos] === "%") {
        while (this.pos < this.text.length && this.text[this.pos] !== "\n") this.pos++;
        continue;
      }
      return;
    }
  };

  Stream.prototype.value = function () {
    this.skip();
    const c = this.text[this.pos];

    if (c === "<" && this.text[this.pos + 1] === "<") return this.dict();
    if (c === "[") return this.array();
    if (c === "/") return this.name();
    if (c === "(") return this.literal();
    if (c === "<") return this.hex();

    const num = /^[-+]?\d*\.?\d+/.exec(this.text.slice(this.pos, this.pos + 32));
    if (num) {
      this.pos += num[0].length;
      if (Number.isInteger(Number(num[0]))) {
        const ref = /^\s+(\d+)\s+R(?![A-Za-z])/.exec(this.text.slice(this.pos, this.pos + 32));
        if (ref) {
          this.pos += ref[0].length;
          return { ref: Number(num[0]), gen: Number(ref[1]) };
        }
      }
      return Number(num[0]);
    }

    const keyword = /^[A-Za-z]+/.exec(this.text.slice(this.pos, this.pos + 16));
    if (keyword) {
      this.pos += keyword[0].length;
      return keyword[0];
    }
    this.pos++;
    return null;
  };

  Stream.prototype.dict = function () {
    this.skip();
    if (!(this.text[this.pos] === "<" && this.text[this.pos + 1] === "<")) {
      throw new Error("PDF: expected a dictionary");
    }
    this.pos += 2;
    const out = {};
    for (;;) {
      this.skip();
      if (this.pos >= this.text.length) break;
      if (this.text[this.pos] === ">" && this.text[this.pos + 1] === ">") {
        this.pos += 2;
        break;
      }
      if (this.text[this.pos] !== "/") {
        // not a key: skip a token so a malformed dict cannot loop forever
        const before = this.pos;
        this.value();
        if (this.pos === before) this.pos++;
        continue;
      }
      const key = this.name();
      out[key] = this.value();
    }
    return out;
  };

  Stream.prototype.array = function () {
    this.pos++;
    const out = [];
    for (;;) {
      this.skip();
      if (this.pos >= this.text.length) break;
      if (this.text[this.pos] === "]") {
        this.pos++;
        break;
      }
      const before = this.pos;
      out.push(this.value());
      if (this.pos === before) this.pos++;
    }
    return out;
  };

  Stream.prototype.name = function () {
    this.pos++;
    let out = "";
    while (this.pos < this.text.length) {
      const c = this.text[this.pos];
      if (isWhite(c.charCodeAt(0)) || "()<>[]{}/%".includes(c)) break;
      if (c === "#" && /^[0-9A-Fa-f]{2}$/.test(this.text.slice(this.pos + 1, this.pos + 3))) {
        out += String.fromCharCode(parseInt(this.text.slice(this.pos + 1, this.pos + 3), 16));
        this.pos += 3;
        continue;
      }
      out += c;
      this.pos++;
    }
    return out;
  };

  Stream.prototype.literal = function () {
    this.pos++;
    let depth = 1;
    let out = "";
    while (this.pos < this.text.length) {
      const c = this.text[this.pos];
      if (c === "\\") {
        out += c + (this.text[this.pos + 1] || "");
        this.pos += 2;
        continue;
      }
      if (c === "(") depth++;
      if (c === ")") {
        depth--;
        if (depth === 0) {
          this.pos++;
          break;
        }
      }
      out += c;
      this.pos++;
    }
    return out;
  };

  Stream.prototype.hex = function () {
    const end = this.text.indexOf(">", this.pos);
    const body = this.text.slice(this.pos + 1, end < 0 ? this.text.length : end);
    this.pos = end < 0 ? this.text.length : end + 1;
    return "<" + body + ">";
  };

  /* ---------- document inspection ---------- */

  function toText(bytes) {
    let text = "";
    const CHUNK = 0x8000;
    for (let i = 0; i < bytes.length; i += CHUNK) {
      text += String.fromCharCode.apply(null, bytes.subarray(i, i + CHUNK));
    }
    return text;
  }

  function findObject(text, num) {
    const pattern = new RegExp("(^|[^0-9])" + num + "\\s+0\\s+obj\\b", "g");
    let match;
    let last = null;
    while ((match = pattern.exec(text)) !== null) {
      last = { start: match.index + match[1].length, end: pattern.lastIndex };
    }
    if (!last) return null;

    const stream = new Stream(text, last.end);
    const dict = stream.dict();
    return { offset: last.start, dict, dictStart: last.end, dictEnd: stream.pos };
  }

  function trailerOf(text) {
    const starts = [...text.matchAll(/startxref\s+(\d+)/g)];
    if (!starts.length) throw new Error("PDF: no startxref");
    const offset = Number(starts[starts.length - 1][1]);
    const head = text.slice(offset, offset + 8);

    if (head.startsWith("xref")) {
      const trailerAt = text.indexOf("trailer", offset);
      if (trailerAt < 0) throw new Error("PDF: no trailer");
      const stream = new Stream(text, trailerAt + "trailer".length);
      return { dict: stream.dict(), startxref: offset };
    }

    const object = findObjectAt(text, offset);
    if (!object) throw new Error("PDF: cannot read the cross-reference stream");
    return { dict: object.dict, startxref: offset };
  }

  function findObjectAt(text, offset) {
    const stream = new Stream(text, offset);
    stream.skip();
    const head = /^(\d+)\s+(\d+)\s+obj\b/.exec(text.slice(stream.pos, stream.pos + 40));
    if (!head) return null;
    stream.pos += head[0].length;
    return { num: Number(head[1]), dict: stream.dict() };
  }

  function streamBytes(bytes, text, object) {
    const dict = object.dict;
    let length = dict.Length;
    if (length && typeof length === "object" && length.ref !== undefined) {
      const lengthObject = findObject(text, length.ref);
      length = lengthObject ? lengthObject.dict : null;
    }
    if (typeof length !== "number") throw new Error("PDF: metadata stream has no length");

    const streamAt = text.indexOf("stream", object.dictEnd);
    if (streamAt < 0) throw new Error("PDF: no stream keyword");
    let start = streamAt + "stream".length;
    if (text[start] === "\r") start++;
    if (text[start] === "\n") start++;

    const filter = dict.Filter;
    const filters = Array.isArray(filter) ? filter : filter ? [filter] : [];
    return {
      bytes: bytes.subarray(start, start + length),
      flate: filters.length === 1 && /FlateDecode/.test(String(filters[0])),
      unsupported: filters.some((f) => !/FlateDecode/.test(String(f))),
    };
  }

  /* ---------- XMP ---------- */

  function escapeXml(value) {
    return String(value).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
  }

  function isLabelled(xmp) {
    return new RegExp("MSIP_Label_[0-9a-fA-F-]{36}_Enabled[^>]*>\\s*true", "i").test(xmp);
  }

  function labelElements(label, actionId, setDate) {
    const prefix = "pdfx:MSIP_Label_" + label.guid;
    const rows = [
      ["Enabled", "true"],
      ["SetDate", setDate],
      ["Method", "Privileged"],
      ["Name", label.name],
    ];
    if (label.siteId) rows.push(["SiteId", label.siteId]);
    rows.push(["ActionId", actionId], ["ContentBits", "0"]);
    return rows
      .map(([key, value]) => `<${prefix}_${key}>${escapeXml(value)}</${prefix}_${key}>\r\n`)
      .join("");
  }

  /*
   * Inserts the properties into the first rdf:Description, declaring the pdfx
   * namespace there when the document never had one.
   */
  function mergeIntoXmp(xmp, label, actionId, setDate) {
    const elements = labelElements(label, actionId, setDate);
    const open = /<rdf:Description\b([^>]*?)(\/?)>/.exec(xmp);
    if (!open) throw new Error("PDF: XMP has no rdf:Description");

    const attributes = open[1];
    const withNs = /xmlns:pdfx\s*=/.test(attributes)
      ? attributes
      : attributes + '\r\n  xmlns:pdfx="' + PDFX_NS + '"';
    const replacement = "<rdf:Description" + withNs + ">" + elements;

    if (open[2] === "/") {
      // was self-closing: turn it into an element that holds our properties
      return xmp.slice(0, open.index) + replacement + "</rdf:Description>" + xmp.slice(open.index + open[0].length);
    }
    return xmp.slice(0, open.index) + replacement + xmp.slice(open.index + open[0].length);
  }

  /* ---------- writing ---------- */

  function pdfString(value) {
    return "(" + String(value).replace(/\\/g, "\\\\").replace(/\(/g, "\\(").replace(/\)/g, "\\)") + ")";
  }

  function infoAddition(label, actionId, setDate) {
    const prefix = "/MSIP_Label_" + label.guid;
    const parts = [
      prefix + "_Enabled " + pdfString("true"),
      prefix + "_SetDate " + pdfString(setDate),
      prefix + "_Method " + pdfString("Privileged"),
      prefix + "_Name " + pdfString(label.name),
    ];
    if (label.siteId) parts.push(prefix + "_SiteId " + pdfString(label.siteId));
    parts.push(prefix + "_ActionId " + pdfString(actionId), prefix + "_ContentBits " + pdfString("0"));
    return parts.join(" ");
  }

  function dictText(value) {
    if (value === undefined) return "";
    if (Array.isArray(value)) return "[" + value.map(dictText).join(" ") + "]";
    if (typeof value === "object" && value !== null) {
      if (value.ref !== undefined) return value.ref + " " + (value.gen || 0) + " R";
      return "<< " + Object.keys(value).map((k) => "/" + k + " " + dictText(value[k])).join(" ") + " >>";
    }
    if (typeof value === "string") return "/" + value;
    return String(value);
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

  async function inflate(bytes) {
    const stream = new Blob([bytes]).stream().pipeThrough(new DecompressionStream("deflate"));
    return new Uint8Array(await new Response(stream).arrayBuffer());
  }

  function freshXmp(label, actionId, setDate) {
    return (
      '<?xpacket begin="\uFEFF" id="W5M0MpCehiHzreSzNTczkc9d"?>\r\n' +
      '<x:xmpmeta xmlns:x="adobe:ns:meta/">\r\n' +
      ' <rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">\r\n' +
      '  <rdf:Description rdf:about="" xmlns:pdfx="' + PDFX_NS + '">\r\n' +
      labelElements(label, actionId, setDate) +
      "  </rdf:Description>\r\n" +
      " </rdf:RDF>\r\n" +
      "</x:xmpmeta>\r\n" +
      '<?xpacket end="w"?>\r\n'
    );
  }

  function maxObjectNumber(text) {
    let max = 0;
    const re = /(^|[^0-9])(\d{1,8})\s+0\s+obj\b/g;
    let m;
    while ((m = re.exec(text)) !== null) {
      const n = Number(m[2]);
      if (n > max) max = n;
    }
    return max;
  }

  function metadataBody(xmlBytes) {
    return concat([
      new TextEncoder().encode(`<< /Type /Metadata /Subtype /XML /Length ${xmlBytes.length} >>\nstream\n`),
      xmlBytes,
      new TextEncoder().encode("\nendstream"),
    ]);
  }

  async function applyLabel(bytes, label) {
    const guid = String((label && label.guid) || "").trim();
    const name = String((label && label.name) || "").trim();
    const siteId = String((label && label.siteId) || "").trim();
    if (!/^[0-9a-fA-F-]{36}$/.test(guid)) throw new Error("label guid is not a GUID");
    if (!name) throw new Error("label name is empty");

    const text = toText(bytes);
    if (!text.startsWith("%PDF-")) throw new Error("PDF: not a PDF file");
    if (/\/Encrypt\s/.test(text) || /\/Encrypt<</.test(text)) {
      return { changed: false, reason: "pdf-encrypted" };
    }

    const trailer = trailerOf(text);
    const root = trailer.dict.Root;
    if (!root || root.ref === undefined) throw new Error("PDF: trailer has no Root");

    const catalog = findObject(text, root.ref);
    if (!catalog) throw new Error("PDF: catalog object not found");

    const setDate = new Date().toISOString().replace(/\.\d{3}Z$/, "Z");
    const actionId =
      typeof crypto !== "undefined" && crypto.randomUUID
        ? crypto.randomUUID()
        : "00000000-0000-4000-8000-" + String(Date.now()).slice(-12).padStart(12, "0");

    // New versions of the objects we change.
    const objects = [];
    const encoder = new TextEncoder();
    let metadataNum;

    const metadataRef = catalog.dict.Metadata;
    if (metadataRef && metadataRef.ref !== undefined) {
      const metadataObject = findObject(text, metadataRef.ref);
      if (!metadataObject) return { changed: false, reason: "pdf-xmp-compressed" };

      const raw = streamBytes(bytes, text, metadataObject);
      if (raw.unsupported) return { changed: false, reason: "pdf-xmp-compressed" };

      let xmpBytes = raw.bytes;
      if (raw.flate) {
        try {
          xmpBytes = await inflate(raw.bytes);
        } catch (e) {
          return { changed: false, reason: "pdf-xmp-compressed" };
        }
      }
      const xmp = new TextDecoder("utf-8").decode(xmpBytes);

      if (isLabelled(xmp)) return { changed: false, reason: "already-labeled" };
      if (xmp.includes("<pdfx:MSIP_Label_")) return { changed: false, reason: "already-labeled" };

      const merged = mergeIntoXmp(xmp, { guid, name, siteId }, actionId, setDate);
      metadataNum = metadataRef.ref;
      objects.push({ num: metadataNum, body: metadataBody(encoder.encode(merged)) });
    } else {
      /*
       * No XMP at all (LibreOffice and many LaTeX outputs). Add the part and
       * point the catalog at it, instead of refusing: those are exactly the
       * files that get blocked for having no label.
       */
      metadataNum = Math.max(maxObjectNumber(text) + 1, Number(trailer.dict.Size) || 0);
      const body = text.slice(catalog.dictStart, catalog.dictEnd).replace(/\s*>>\s*$/, "");
      objects.push({
        num: root.ref,
        body: encoder.encode(body + " /Metadata " + metadataNum + " 0 R >>"),
      });
      objects.push({ num: metadataNum, body: metadataBody(encoder.encode(freshXmp({ guid, name, siteId }, actionId, setDate))) });
    }

    let infoNum = null;
    if (trailer.dict.Info && trailer.dict.Info.ref !== undefined) {
      const info = findObject(text, trailer.dict.Info.ref);
      if (info && typeof info.dictEnd === "number") {
        // dictStart is right after "N 0 obj"; the header must not be repeated.
        const bodyText = text.slice(info.dictStart, info.dictEnd).replace(/\s*>>\s*$/, "");
        const updated = bodyText + " " + infoAddition({ guid, name, siteId }, actionId, setDate) + " >>";
        objects.push({ num: trailer.dict.Info.ref, body: new TextEncoder().encode(updated) });
        infoNum = trailer.dict.Info.ref;
      }
    }
    objects.sort((a, b) => a.num - b.num);

    const prev = trailer.startxref;
    const size = Math.max(Number(trailer.dict.Size) || 0, ...objects.map((o) => o.num + 1));

    const chunks = [];
    let offset = bytes.length;
    const offsets = [];
    for (const object of objects) {
      const head = new TextEncoder().encode(`\n${object.num} 0 obj\n`);
      offsets.push({ num: object.num, offset });
      chunks.push(head, object.body);
      offset += head.length + object.body.length;
      const tail = new TextEncoder().encode("\nendobj\n");
      chunks.push(tail);
      offset += tail.length;
    }

    const xrefOffset = offset;
    const xref = ["xref", "0 1", "0000000000 65535 f "];
    const groups = [];
    for (const entry of offsets) {
      const last = groups[groups.length - 1];
      if (last && last.num + last.entries.length === entry.num) last.entries.push(entry);
      else groups.push({ num: entry.num, entries: [entry] });
    }
    for (const group of groups) {
      xref.push(`${group.num} ${group.entries.length}`);
      for (const entry of group.entries) {
        xref.push(String(entry.offset).padStart(10, "0") + " 00000 n ");
      }
    }

    const id = trailer.dict.ID;
    const trailerDict =
      "<< /Size " + size +
      " /Root " + root.ref + " 0 R" +
      (infoNum !== null ? " /Info " + infoNum + " 0 R" : "") +
      " /Prev " + prev +
      (id ? " /ID " + dictText(id) : "") +
      " >>";
    xref.push("trailer", trailerDict, "startxref", String(xrefOffset), "%%EOF", "");

    const tailText = xref.join("\n");
    const tailBytes = new TextEncoder().encode(tailText);
    const out = concat([bytes, concat(chunks), tailBytes]);

    return { changed: true, bytes: out, labelName: name, setDate, actionId };
  }

  return { applyLabel, toText, trailerOf, findObject, mergeIntoXmp, isLabelled, dictText };
})();

if (typeof globalThis !== "undefined") globalThis.SGPDFWrite = SGPDFWrite;
