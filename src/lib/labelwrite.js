/*
 * Writing the General label into an Office Open XML package.
 *
 * Scope is deliberately narrow:
 *   - only the single label configured in Options (the General label),
 *   - only docx / xlsx / pptx,
 *   - never a file that already carries a label (no downgrades).
 *
 * The output follows the shape the Purview client itself writes: the vt
 * namespace is declared on the root element and values are vt:lpwstr / vt:i4,
 * because a custom.xml that declares the namespace on each element is read as
 * unlabelled by the labeller.
 */
var SGLabelsWrite = (function () {
  const CUSTOM_PROPS_NS = "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties";
  const VT_NS = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes";
  const REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const FMTID = "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}";
  const VALUE_TYPES = ["lpwstr", "bool", "i4", "i8", "r8", "bstr", "filetime", "date"];

  function escapeXml(value) {
    return String(value)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function parseProperties(xml) {
    const out = [];
    if (!xml) return out;
    const re = /<property\b([^>]*)>([\s\S]*?)<\/property>/gi;
    let m;
    while ((m = re.exec(xml)) !== null) {
      const nameMatch = /\bname\s*=\s*"([^"]*)"/.exec(m[1]);
      if (!nameMatch) continue;
      const inner = m[2];
      const typed = new RegExp("<(?:[A-Za-z0-9]+:)?(" + VALUE_TYPES.join("|") + ")\\b[^>]*>([\\s\\S]*?)</", "i").exec(inner);
      if (typed) {
        out.push({ name: nameMatch[1], type: typed[1].toLowerCase(), value: typed[2] });
      } else {
        out.push({
          name: nameMatch[1],
          type: "lpwstr",
          value: inner.replace(/<[^>]*>/g, ""),
        });
      }
    }
    return out;
  }

  function buildCustomXml(properties) {
    const lines = properties.map(
      (p, i) =>
        `  <property fmtid="${FMTID}" pid="${i + 2}" name="${escapeXml(p.name)}">` +
        `<vt:${p.type}>${escapeXml(p.value)}</vt:${p.type}></property>`
    );
    return (
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      `<Properties xmlns="${CUSTOM_PROPS_NS}" xmlns:vt="${VT_NS}">\n` +
      lines.join("\n") +
      "\n</Properties>"
    );
  }

  function ensureContentType(xml) {
    if (!xml) throw new Error("missing [Content_Types].xml");
    if (/PartName\s*=\s*"\/docProps\/custom\.xml"/i.test(xml)) return xml;
    const override =
      '<Override PartName="/docProps/custom.xml" ' +
      'ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/>';
    return xml.replace(/<\/Types>\s*$/i, `  ${override}\n</Types>`);
  }

  function ensureRels(xml) {
    if (!xml) throw new Error("missing _rels/.rels");
    if (/custom-properties/.test(xml)) return xml;
    const used = new Set();
    for (const m of xml.matchAll(/\bId\s*=\s*"([^"]*)"/g)) used.add(m[1]);
    let id = "rIdSensitivityGuard";
    let n = 1;
    while (used.has(id)) id = "rIdSensitivityGuard" + n++;

    const rel =
      `<Relationship Id="${id}" Type="${REL_NS}/custom-properties" ` +
      'Target="docProps/custom.xml"/>';
    return xml.replace(/<\/Relationships>\s*$/i, `  ${rel}\n</Relationships>`);
  }

  function newActionId() {
    if (typeof crypto !== "undefined" && crypto.randomUUID) return crypto.randomUUID();
    return "xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx".replace(/[xy]/g, (c) => {
      const r = (Math.random() * 16) | 0;
      return (c === "x" ? r : (r & 0x3) | 0x8).toString(16);
    });
  }

  function isLabelled(properties) {
    return properties.some(
      (p) => /^MSIP_Label_/i.test(p.name) && /_Enabled$/i.test(p.name) && /^true$/i.test(p.value.trim())
    );
  }

  /*
   * label: { guid, name, siteId }
   * Returns { changed, bytes, reason, labelName }.
   */
  async function applyLabel(bytes, label) {
    const guid = String((label && label.guid) || "").trim();
    const name = String((label && label.name) || "").trim();
    const siteId = String((label && label.siteId) || "").trim();
    if (!/^[0-9a-fA-F-]{36}$/.test(guid)) throw new Error("label guid is not a GUID");
    if (!name) throw new Error("label name is empty");

    const entries = SGZip.entries(bytes);
    if (!entries.has("[Content_Types].xml")) throw new Error("not an OOXML package");

    const existingXml = entries.has("docProps/custom.xml")
      ? await SGZip.readText(bytes, "docProps/custom.xml")
      : "";
    const existing = parseProperties(existingXml);

    if (isLabelled(existing)) {
      return { changed: false, reason: "already-labeled", labelName: null };
    }

    const kept = existing.filter((p) => !/^MSIP_Label_/i.test(p.name));
    const now = new Date().toISOString().replace(/\.\d{3}Z$/, "Z");
    const prefix = "MSIP_Label_" + guid;
    // Field order, types and the ActionId follow what Set-AIPFileLabel writes.
    // The labeller reported IsLabeled=false for the same set without ActionId
    // and with vt:bool / vt:i4 values, so these details are load-bearing.
    const properties = kept.concat([
      { name: prefix + "_Enabled", type: "lpwstr", value: "true" },
      { name: prefix + "_SetDate", type: "lpwstr", value: now },
      { name: prefix + "_Method", type: "lpwstr", value: "Privileged" },
      { name: prefix + "_Name", type: "lpwstr", value: name },
      { name: prefix + "_ActionId", type: "lpwstr", value: newActionId() },
    ]);
    if (siteId) properties.push({ name: prefix + "_SiteId", type: "lpwstr", value: siteId });
    properties.push({ name: prefix + "_ContentBits", type: "lpwstr", value: "0" });

    const customXml = buildCustomXml(properties);
    const contentTypes = ensureContentType(await SGZip.readText(bytes, "[Content_Types].xml"));
    const rels = ensureRels(await SGZip.readText(bytes, "_rels/.rels"));

    const out = await SGZipWrite.rebuild(bytes, {
      replace: {
        "[Content_Types].xml": new TextEncoder().encode(contentTypes),
        "_rels/.rels": new TextEncoder().encode(rels),
      },
      add: {
        "docProps/custom.xml": new TextEncoder().encode(customXml),
      },
    });

    return { changed: true, bytes: out, labelName: name, setDate: now };
  }

  return { applyLabel, parseProperties, buildCustomXml, ensureContentType, ensureRels, isLabelled, FMTID };
})();

if (typeof globalThis !== "undefined") globalThis.SGLabelsWrite = SGLabelsWrite;
