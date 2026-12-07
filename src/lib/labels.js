/*
 * Reading Microsoft Purview sensitivity labels out of files and headers.
 *
 * Labels are plain metadata, not encryption:
 *   Office (docx/xlsx/pptx): custom document properties in docProps/custom.xml,
 *     as MSIP_Label_<GUID>_Name / _Enabled key-value pairs.
 *   PDF: custom entries in the info dictionary (and often XMP) with the same keys.
 *   Mail: one MSIP_Labels header holding the pairs, separated by "; ".
 *
 * Detection is deliberately metadata-based: it never decrypts and never opens
 * the document body.
 */
var SGLabels = (function () {
  const RANK_ORDER = { none: 0, general: 1, internal: 2, confidential: 3, secret: 4 };
  const RANK_LABEL = {
    0: "unlabeled",
    1: "general",
    2: "internal",
    3: "confidential",
    4: "secret",
  };

  // Order matters: 社外秘 contains 秘, "highly confidential" contains
  // "confidential", and vendor-style names carry a -C1-/-C2-/-C3- token.
  const PATTERNS = [
    {
      rank: "secret",
      re: /(極秘|トップシークレット|top[\s_-]*secret|highly[\s_-]*confidential|strictly[\s_-]*confidential|(^|[^a-z0-9])c3([^0-9]|$))/i,
    },
    {
      rank: "internal",
      re: /(社外秘|社外秘|社内限|社内専用|internal[\s_-]*only|(^|[^a-z0-9])c2([^0-9]|$))/i,
    },
    {
      rank: "confidential",
      re: /(秘|confidential|restricted)/i,
    },
    {
      rank: "general",
      re: /(一般|公開|public|general|(^|[^a-z0-9])c1([^0-9]|$))/i,
    },
  ];

  function rankOfName(name, customMap) {
    const raw = String(name || "").trim();
    if (!raw) return "none";
    const lower = raw.toLowerCase();

    // Explicit map wins. Keys are matched as substrings, longest key first,
    // so "C3-Secret" can be pinned without listing every variant.
    if (customMap && typeof customMap === "object") {
      let best = null;
      for (const key of Object.keys(customMap)) {
        const k = key.toLowerCase().trim();
        if (!k) continue;
        if (lower === k || lower.includes(k)) {
          if (!best || k.length > best.length) best = k;
        }
      }
      if (best) {
        const r = String(customMap[best] || "").toLowerCase().trim();
        if (Object.prototype.hasOwnProperty.call(RANK_ORDER, r)) return r;
      }
    }

    for (const p of PATTERNS) {
      if (p.re.test(raw)) return p.rank;
    }
    return "unknown";
  }

  function rankNumber(rank) {
    return Object.prototype.hasOwnProperty.call(RANK_ORDER, rank) ? RANK_ORDER[rank] : -1;
  }

  function rankName(number) {
    return RANK_LABEL[number] || "unknown";
  }

  /* ---------- Office ---------- */

  function parseCustomXml(xml) {
    // <property name="MSIP_Label_<guid>_Name" ...><vt:lpwstr>C1-General</vt:lpwstr></property>
    const out = { name: null, guid: null, enabled: null };
    if (!xml) return out;
    const re = /<property\b[^>]*\bname\s*=\s*"([^"]+)"[^>]*>([\s\S]*?)<\/property>/gi;
    let m;
    while ((m = re.exec(xml)) !== null) {
      const key = m[1];
      const inner = m[2];
      const valueMatch = /<[a-z0-9]+:([a-z0-9]+)[^>]*>([\s\S]*?)<\/[a-z0-9]+:\1>/i.exec(inner);
      const value = (valueMatch ? valueMatch[2] : inner.replace(/<[^>]*>/g, "")).trim();
      if (!/^MSIP_Label_/i.test(key)) continue;
      const guid = /^MSIP_Label_([0-9a-f-]{36})_/i.exec(key);
      if (guid && !out.guid) out.guid = guid[1];
      if (/_Name$/i.test(key) && !out.name) out.name = value;
      if (/_Enabled$/i.test(key)) out.enabled = value.toLowerCase() === "true";
    }
    return out;
  }

  async function fromOfficeBytes(bytes) {
    const xml = await SGZip.readText(bytes, "docProps/custom.xml");
    if (xml === null) {
      // A valid OOXML package with no custom properties carries no label.
      return { labelName: null, guid: null, enabled: false, readable: true };
    }
    const parsed = parseCustomXml(xml);
    return {
      labelName: parsed.name,
      guid: parsed.guid,
      enabled: parsed.enabled === null ? Boolean(parsed.name) : parsed.enabled,
      readable: true,
    };
  }

  /* ---------- PDF ---------- */

  function widenBytes(s) {
    // A PDF literal string holds bytes, not characters. When the generator
    // wrote raw multi-byte text, the unescaped code units are still bytes:
    // reinterpret them and let TextDecoder find the encoding.
    if (!/[\u0080-\u00ff]/.test(s)) return s;
    const bytes = new Uint8Array(s.length);
    for (let i = 0; i < s.length; i++) bytes[i] = s.charCodeAt(i) & 0xff;
    for (const enc of ["utf-8", "shift_jis", "euc-jp"]) {
      try {
        return new TextDecoder(enc, { fatal: true }).decode(bytes);
      } catch (e) {
        /* try the next one */
      }
    }
    return s;
  }

  function decodePdfString(body) {
    const s = String(body || "").trim();
    if (!s) return "";
    // Hex string of UTF-16BE, e.g. <FEFF004A0041...>
    if (/^[0-9A-Fa-f\s]+$/.test(s) && s.replace(/\s+/g, "").length % 4 === 0) {
      const hex = s.replace(/\s+/g, "");
      try {
        const units = [];
        for (let i = 0; i < hex.length; i += 4) {
          units.push(parseInt(hex.slice(i, i + 4), 16));
        }
        return String.fromCharCode.apply(null, units).replace(/^\uFEFF/, "");
      } catch (e) {
        return "";
      }
    }
    const unescaped = s
      .replace(/\\(\d{3})/g, (_, o) => String.fromCharCode(parseInt(o, 8)))
      .replace(/\\([()\\])/g, "$1");
    return widenBytes(unescaped);
  }

  function fromPdfBytes(bytes) {
    // latin1 keeps byte offsets intact so the patterns stay readable.
    let text = "";
    const CHUNK = 0x8000;
    for (let i = 0; i < bytes.length; i += CHUNK) {
      text += String.fromCharCode.apply(null, bytes.subarray(i, i + CHUNK));
    }

    const out = { labelName: null, guid: null, enabled: null, readable: true };
    const keyRe = /MSIP_Label_([0-9a-fA-F-]{36})_(Name|Enabled)/g;
    let m;
    while ((m = keyRe.exec(text)) !== null) {
      const guid = m[1];
      const attr = m[2].toLowerCase();
      const tail = text.slice(m.index + m[0].length, m.index + m[0].length + 220);
      let value = null;

      // (literal string) — may sit right after "/Key " or ">"
      const lit = /^\s*\(([^()\\]*(?:\\.[^()\\]*)*)\)/.exec(tail);
      if (lit) value = decodePdfString(lit[1]);
      if (value === null) {
        // <hex string>
        const hex = /^\s*<([0-9A-Fa-f\s]{4,400})>/.exec(tail);
        if (hex) value = decodePdfString(hex[1]);
      }
      if (value === null) {
        // XMP / name object form: /Key /Value or <Key>Value</Key>
        const nameObj = /^\s*\/([A-Za-z0-9_.-]{1,60})/.exec(tail);
        if (nameObj) value = nameObj[1];
      }
      if (value === null) {
        // XMP attribute form: Key="Confidential"
        const attr = /^\s*=\s*"([^"]{1,120})"/.exec(tail);
        if (attr) value = attr[1];
      }
      if (value === null) {
        // XMP element with a namespace prefix, as Microsoft writes it:
        // <pdfx:MSIP_Label_<guid>_Name>C1-General</pdfx:...>
        const element = /^\s*>([^<]{1,120})</.exec(tail);
        if (element) value = element[1];
      }
      if (value === null) {
        // XMP element form: <Key>Confidential</Key>
        const xml = /^[^<]{0,40}<([^>/][^>]{0,120})>/.exec(tail);
        if (xml) value = xml[1];
      }
      if (value === null) continue;

      if (!out.guid) out.guid = guid;
      if (attr === "name" && !out.labelName) out.labelName = value.trim();
      if (attr === "enabled" && out.enabled === null) {
        out.enabled = String(value).trim().toLowerCase() === "true";
      }
    }

    if (!out.labelName) {
      // XMP attribute form: MSIP_Label_<guid>_Name="Confidential"
      const attrRe = /MSIP_Label_[0-9a-fA-F-]{36}_Name\s*=\s*"([^"]{1,120})"/g;
      const a = attrRe.exec(text);
      if (a) out.labelName = a[1];
    }

    return {
      labelName: out.labelName,
      guid: out.guid,
      enabled: out.enabled === null ? Boolean(out.labelName) : out.enabled,
      readable: true,
    };
  }

  /* ---------- Mail header ---------- */

  function fromHeaderValue(value) {
    const raw = String(value || "");
    if (!raw) return { labelName: null, guid: null, enabled: false, readable: true };
    const out = { labelName: null, guid: null, enabled: null, readable: true };
    const guid = /MSIP_Label_([0-9a-fA-F-]{36})_/i.exec(raw);
    if (guid) out.guid = guid[1];
    const name = /MSIP_Label_[0-9a-fA-F-]{36}_Name=([^;]+)/i.exec(raw);
    if (name) out.labelName = name[1].trim();
    const enabled = /MSIP_Label_[0-9a-fA-F-]{36}_Enabled=(true|false)/i.exec(raw);
    if (enabled) out.enabled = enabled[1].toLowerCase() === "true";
    return {
      labelName: out.labelName,
      guid: out.guid,
      enabled: out.enabled === null ? Boolean(out.labelName) : out.enabled,
      readable: true,
    };
  }

  /* ---------- shared ---------- */

  function describe(raw, customMap) {
    const meta = raw || {};
    const labelled = meta.labelName && meta.enabled !== false;
    const rank = labelled ? rankOfName(meta.labelName, customMap) : "none";
    return {
      labelName: meta.labelName || null,
      guid: meta.guid || null,
      labelled: Boolean(labelled),
      rank,
      rankNumber: rankNumber(rank),
      readable: meta.readable !== false,
    };
  }

  return {
    RANK_ORDER,
    rankOfName,
    rankNumber,
    rankName,
    parseCustomXml,
    fromOfficeBytes,
    fromPdfBytes,
    fromHeaderValue,
    describe,
  };
})();

if (typeof globalThis !== "undefined") globalThis.SGLabels = SGLabels;
