/*
 * Dependency-free test suite: node test/run-tests.mjs
 *
 * The libraries are plain scripts that publish themselves on globalThis, the
 * same way they load in a Thunderbird background page. Load them with vm and
 * exercise the parser, the recipient classification and the policy.
 */
import fs from "node:fs";
import path from "node:path";
import vm from "node:vm";
import zlib from "node:zlib";
import { fileURLToPath } from "node:url";

const ROOT = path.dirname(path.dirname(fileURLToPath(import.meta.url)));

for (const rel of ["src/lib/zip.js", "src/lib/labels.js", "src/lib/policy.js"]) {
  vm.runInThisContext(fs.readFileSync(path.join(ROOT, rel), "utf8"), { filename: rel });
}

const { SGZip, SGLabels, SGPolicy } = globalThis;

let passed = 0;
const failures = [];

function check(name, fn) {
  try {
    const r = fn();
    if (r === false) throw new Error("returned false");
    passed++;
  } catch (e) {
    failures.push({ name, error: e && e.message ? e.message : String(e) });
  }
}

async function checkAsync(name, fn) {
  try {
    const r = await fn();
    if (r === false) throw new Error("returned false");
    passed++;
  } catch (e) {
    failures.push({ name, error: e && e.message ? e.message : String(e) });
  }
}

function eq(actual, expected, what) {
  if (JSON.stringify(actual) !== JSON.stringify(expected)) {
    throw new Error(`${what || "value"}: expected ${JSON.stringify(expected)}, got ${JSON.stringify(actual)}`);
  }
  return true;
}

/* ---------- fixtures ---------- */

function crc32(buf) {
  let table = crc32.table;
  if (!table) {
    table = crc32.table = new Uint32Array(256);
    for (let i = 0; i < 256; i++) {
      let c = i;
      for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
      table[i] = c >>> 0;
    }
  }
  let crc = 0xffffffff;
  for (let i = 0; i < buf.length; i++) crc = table[(crc ^ buf[i]) & 0xff] ^ (crc >>> 8);
  return (crc ^ 0xffffffff) >>> 0;
}

function makeZip(files, { deflate = true } = {}) {
  const local = [];
  const central = [];
  let offset = 0;

  for (const file of files) {
    const data = Buffer.isBuffer(file.data) ? file.data : Buffer.from(file.data, "utf8");
    const name = Buffer.from(file.name, "utf8");
    const crc = crc32(data);
    const body = deflate ? zlib.deflateRawSync(data) : data;
    const method = deflate ? 8 : 0;

    const lh = Buffer.alloc(30);
    lh.writeUInt32LE(0x04034b50, 0);
    lh.writeUInt16LE(20, 4);
    lh.writeUInt16LE(0, 6);
    lh.writeUInt16LE(method, 8);
    lh.writeUInt32LE(0, 10);
    lh.writeUInt32LE(crc, 14);
    lh.writeUInt32LE(body.length, 18);
    lh.writeUInt32LE(data.length, 22);
    lh.writeUInt16LE(name.length, 26);
    lh.writeUInt16LE(0, 28);

    local.push(lh, name, body);

    const ch = Buffer.alloc(46);
    ch.writeUInt32LE(0x02014b50, 0);
    ch.writeUInt16LE(20, 4);
    ch.writeUInt16LE(20, 6);
    ch.writeUInt16LE(0, 8);
    ch.writeUInt16LE(0, 10);
    ch.writeUInt16LE(method, 10);
    ch.writeUInt32LE(0, 12);
    ch.writeUInt32LE(crc, 16);
    ch.writeUInt32LE(body.length, 20);
    ch.writeUInt32LE(data.length, 24);
    ch.writeUInt16LE(name.length, 28);
    ch.writeUInt16LE(0, 30);
    ch.writeUInt16LE(0, 32);
    ch.writeUInt16LE(0, 34);
    ch.writeUInt16LE(0, 36);
    ch.writeUInt32LE(0, 38);
    ch.writeUInt32LE(offset, 42);

    central.push(ch, name);
    offset += 30 + name.length + body.length;
  }

  const centralBuf = Buffer.concat(central);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(0, 4);
  eocd.writeUInt16LE(0, 6);
  eocd.writeUInt16LE(files.length, 8);
  eocd.writeUInt16LE(files.length, 10);
  eocd.writeUInt32LE(centralBuf.length, 12);
  eocd.writeUInt32LE(offset, 16);
  eocd.writeUInt16LE(0, 20);

  return Buffer.concat([Buffer.concat(local), centralBuf, eocd]);
}

const GUID = "2096f6a2-d2f7-48be-b329-b73aaa526e5d";

function customXml(entries) {
  const props = entries
    .map(
      ([name, value, type]) =>
        `  <property xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes" name="${name}" fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2">` +
        (type === "bool" ? `<vt:bool>${value}</vt:bool>` : `<vt:lpwstr>${value}</vt:lpwstr>`) +
        `</property>`
    )
    .join("\n");
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties">\n${props}\n</Properties>`;
}

async function docx({ label, enabled = true, deflate = true, xml = null } = {}) {
  const files = [
    { name: "[Content_Types].xml", data: "<Types/>" },
    { name: "word/document.xml", data: "<w:document/>" },
  ];
  if (xml !== null) {
    files.push({ name: "docProps/custom.xml", data: xml });
  } else if (label) {
    files.push({
      name: "docProps/custom.xml",
      data: customXml([
        [`MSIP_Label_${GUID}_Enabled`, String(enabled), "bool"],
        [`MSIP_Label_${GUID}_Name`, label],
        [`MSIP_Label_${GUID}_SiteId`, "cb46c030-1825-4e81-a295-151c039dbf02"],
      ]),
    });
  }
  return makeZip(files, { deflate });
}

function pdfWith(infoDict) {
  const head = "%PDF-1.7\n1 0 obj\n<< /Type /Catalog >>\nendobj\n2 0 obj\n<< /Producer (test) >>\nendobj\n";
  const info = `3 0 obj\n<< ${infoDict} >>\nendobj\n`;
  const tail = "trailer\n<< /Root 1 0 R /Info 3 0 R >>\n%%EOF\n";
  return Buffer.from(head + info + tail, "latin1");
}

function utf16beHex(text) {
  const units = [0xfeff];
  for (const ch of text) units.push(ch.codePointAt(0));
  return units.map((u) => u.toString(16).padStart(4, "0")).join("");
}

/* ---------- zip / office ---------- */

await checkAsync("office: deflated docx with a General label", async () => {
  const bytes = new Uint8Array(await docx({ label: "C1-General" }));
  const parsed = await SGLabels.fromOfficeBytes(bytes);
  eq(parsed.labelName, "C1-General", "labelName");
  eq(parsed.guid, GUID, "guid");
  eq(parsed.enabled, true, "enabled");
});

await checkAsync("office: stored (method 0) docx", async () => {
  const bytes = new Uint8Array(await docx({ label: "C2-Internal", deflate: false }));
  const parsed = await SGLabels.fromOfficeBytes(bytes);
  eq(parsed.labelName, "C2-Internal", "labelName");
});

await checkAsync("office: enabled=false means unlabeled", async () => {
  const bytes = new Uint8Array(await docx({ label: "C1-General", enabled: false }));
  const described = SGLabels.describe(await SGLabels.fromOfficeBytes(bytes));
  eq(described.labelled, false, "labelled");
  eq(described.rank, "none", "rank");
});

await checkAsync("office: package without custom.xml has no label", async () => {
  const bytes = new Uint8Array(await docx({}));
  const parsed = await SGLabels.fromOfficeBytes(bytes);
  eq(parsed.labelName, null, "labelName");
  eq(parsed.readable, true, "readable");
});

await checkAsync("office: property order does not matter", async () => {
  const xml = customXml([
    [`MSIP_Label_${GUID}_Name`, "極秘"],
    [`MSIP_Label_${GUID}_Enabled`, "true", "bool"],
  ]);
  const bytes = new Uint8Array(await docx({ xml }));
  const described = SGLabels.describe(await SGLabels.fromOfficeBytes(bytes));
  eq(described.labelName, "極秘", "labelName");
  eq(described.rank, "secret", "rank");
});

check("zip: truncated input throws instead of guessing", () => {
  const bytes = new Uint8Array([0x50, 0x4b, 0x03, 0x04, 0, 0, 0]);
  try {
    SGZip.entries(bytes);
    return false;
  } catch (e) {
    return /central directory/.test(e.message);
  }
});

/* ---------- pdf ---------- */

check("pdf: literal string label", () => {
  const bytes = new Uint8Array(
    pdfWith(`/MSIP_Label_${GUID}_Enabled (true) /MSIP_Label_${GUID}_Name (C2-Internal)`)
  );
  const described = SGLabels.describe(SGLabels.fromPdfBytes(bytes));
  eq(described.labelName, "C2-Internal", "labelName");
  eq(described.rank, "internal", "rank");
});

check("pdf: UTF-16BE hex string label", () => {
  const bytes = new Uint8Array(
    pdfWith(`/MSIP_Label_${GUID}_Name <${utf16beHex("社外秘")}> /MSIP_Label_${GUID}_Enabled (true)`)
  );
  const described = SGLabels.describe(SGLabels.fromPdfBytes(bytes));
  eq(described.labelName, "社外秘", "labelName");
  eq(described.rank, "internal", "rank");
});

check("pdf: XMP attribute form", () => {
  const bytes = new Uint8Array(
    Buffer.from(
      `%PDF-1.7\n<x:xmpmeta><rdf:Description MSIP_Label_${GUID}_Name="Confidential"/></x:xmpmeta>\n%%EOF\n`,
      "latin1"
    )
  );
  const described = SGLabels.describe(SGLabels.fromPdfBytes(bytes));
  eq(described.labelName, "Confidential", "labelName");
  eq(described.rank, "confidential", "rank");
});

check("pdf: XMP element with namespace prefix (as Office writes it)", () => {
  const bytes = new Uint8Array(
    Buffer.from(
      `%PDF-1.7\n<x:xmpmeta><rdf:Description><pdfx:MSIP_Label_${GUID}_Name>C1-General</pdfx:MSIP_Label_${GUID}_Name></rdf:Description></x:xmpmeta>\n%%EOF\n`,
      "latin1"
    )
  );
  const described = SGLabels.describe(SGLabels.fromPdfBytes(bytes));
  eq(described.labelName, "C1-General", "labelName");
  eq(described.rank, "general", "rank");
});

check("pdf: no label metadata", () => {
  const described = SGLabels.describe(SGLabels.fromPdfBytes(new Uint8Array(pdfWith("/Creator (Word)"))));
  eq(described.labelled, false, "labelled");
  eq(described.rank, "none", "rank");
});

check("pdf: Japanese literal in Shift-JIS bytes", () => {
  // 一般 in Shift-JIS is 0x88 0xEA 0x94 0xCA
  const bytes = new Uint8Array(
    pdfWith(`/MSIP_Label_${GUID}_Name (\\210\\352\\224\\312) /MSIP_Label_${GUID}_Enabled (true)`)
  );
  const described = SGLabels.describe(SGLabels.fromPdfBytes(bytes));
  eq(described.labelName, "一般", "labelName");
  eq(described.rank, "general", "rank");
});

check("pdf: escaped parentheses in a literal", () => {
  const bytes = new Uint8Array(
    pdfWith(`/MSIP_Label_${GUID}_Name (Confidential \\(Draft\\)) /MSIP_Label_${GUID}_Enabled (true)`)
  );
  const described = SGLabels.describe(SGLabels.fromPdfBytes(bytes));
  eq(described.labelName, "Confidential (Draft)", "labelName");
});

/* ---------- mail header ---------- */

check("header: msip_labels value", () => {
  const value =
    `MSIP_Label_${GUID}_Enabled=true; MSIP_Label_${GUID}_Name=C3-Secret; ` +
    `MSIP_Label_${GUID}_SiteId=cb46c030-1825-4e81-a295-151c039dbf02;`;
  const described = SGLabels.describe(SGLabels.fromHeaderValue(value));
  eq(described.labelName, "C3-Secret", "labelName");
  eq(described.rank, "secret", "rank");
});

/* ---------- rank inference ---------- */

for (const [name, expected] of [
  ["極秘", "secret"],
  ["秘", "confidential"],
  ["社外秘", "internal"],
  ["社外秘", "internal"],
  ["一般", "general"],
  ["C1-General", "general"],
  ["C2-Internal", "internal"],
  ["C3-Secret", "secret"],
  ["Highly Confidential", "secret"],
  ["Confidential", "confidential"],
  ["Internal Only", "internal"],
  ["Public", "general"],
  ["Project Falcon", "unknown"],
]) {
  check(`rank: ${name} -> ${expected}`, () => eq(SGLabels.rankOfName(name), expected, name));
}

check("rank: custom map wins", () => {
  eq(SGLabels.rankOfName("Project Falcon", { "project falcon": "secret" }), "secret", "mapped");
  eq(SGLabels.rankOfName("Project Kestrel", { "project falcon": "secret" }), "unknown", "unmapped");
});

/* ---------- recipients ---------- */

const settings = SGPolicy.mergeSettings(undefined);

check("recipients: display names, subdomains, external", () => {
  const r = SGPolicy.collectRecipients(
    {
      to: ["Taro <taro@example.go.jp>", "Hanako <hanako@sub.example.go.jp>"],
      cc: ["partner@example.com"],
      bcc: [],
    },
    settings
  );
  eq(r.all.length, 3, "count");
  eq(r.internal.length, 2, "internal");
  eq(r.external.map((x) => x.domain), ["example.com"], "external domains");
});

check("recipients: lookalike domain is external", () => {
  const r = SGPolicy.collectRecipients({ to: ["x@notexample.go.jp.example.com"] }, settings);
  eq(r.external.length, 1, "external");
});

check("recipients: address-book node is unresolved, not external", () => {
  const r = SGPolicy.collectRecipients({ to: [{ nodeId: "abc", type: "contact" }] }, settings);
  eq(r.unresolved.length, 1, "unresolved");
  eq(r.external.length, 0, "external");
});

check("recipients: default org domain", () => {
  eq(settings.orgDomains, ["example.go.jp"], "orgDomains");
});

/* ---------- policy ---------- */

function attachment(over) {
  return Object.assign(
    { name: "a.docx", kind: "office", rank: "general", labelName: "C1-General", labelled: true, readable: true, oversize: false },
    over
  );
}

function run(attachments, recipients, extra = {}) {
  return SGPolicy.evaluate({
    settings: extra.settings || settings,
    recipients: SGPolicy.collectRecipients(recipients, settings),
    attachments,
    message: extra.message || null,
  });
}

check("policy: unlabeled office blocks even internally", () => {
  const v = run([attachment({ labelled: false, labelName: null, rank: "none" })], { to: ["a@example.go.jp"] });
  eq(v.status, "block", "status");
  eq(v.blocks.map((b) => b.code), ["unlabeledAttachment"], "codes");
});

check("policy: general label passes internally", () => {
  const v = run([attachment({})], { to: ["a@example.go.jp"] });
  eq(v.status, "pass", "status");
});

check("policy: general label passes externally", () => {
  const v = run([attachment({})], { to: ["a@example.com"] });
  eq(v.status, "pass", "status");
});

check("policy: internal label to external blocks", () => {
  const v = run(
    [attachment({ rank: "internal", labelName: "C2-Internal" })],
    { to: ["a@example.go.jp", "b@example.com"] }
  );
  eq(v.status, "block", "status");
  eq(v.blocks[0].code, "internalToExternal", "code");
  eq(v.blocks[0].params.domains, "example.com", "domains");
});

check("policy: internal label internally passes", () => {
  const v = run([attachment({ rank: "internal", labelName: "C2-Internal" })], { to: ["a@example.go.jp"] });
  eq(v.status, "pass", "status");
});

check("policy: secret blocks anywhere", () => {
  const v = run([attachment({ rank: "secret", labelName: "極秘" })], { to: ["a@example.go.jp"] });
  eq(v.status, "block", "status");
  eq(v.blocks[0].code, "secretAttachment", "code");
});

check("policy: legacy format blocks", () => {
  const v = run([attachment({ name: "old.doc", kind: "legacy", labelled: false, rank: "none" })], { to: ["a@example.go.jp"] });
  eq(v.blocks.map((b) => b.code), ["legacyAttachment"], "codes");
});

check("policy: unreadable office blocks by default", () => {
  const v = run([attachment({ readable: false })], { to: ["a@example.go.jp"] });
  eq(v.blocks.map((b) => b.code), ["unreadableAttachment"], "codes");
});

check("policy: oversize is a warning, not a block", () => {
  const v = run([attachment({ oversize: true })], { to: ["a@example.go.jp"] });
  eq(v.status, "pass", "status");
  eq(v.warns.map((w) => w.code), ["oversizeAttachment"], "warns");
});

check("policy: non-office attachment is ignored", () => {
  const v = run([attachment({ name: "data.csv", kind: "other", labelled: false, rank: "none" })], { to: ["a@example.go.jp"] });
  eq(v.status, "pass", "status");
});

check("policy: unknown label warns only", () => {
  const v = run([attachment({ rank: "unknown", labelName: "Project Falcon" })], { to: ["a@example.go.jp"] });
  eq(v.status, "pass", "status");
  eq(v.warns[0].code, "unknownLabel", "code");
});

check("policy: message label from header blocks", () => {
  const v = run([], { to: ["a@example.go.jp"] }, { message: { labelled: true, rank: "secret", labelName: "極秘" } });
  eq(v.blocks.map((b) => b.code), ["secretMessage"], "codes");
});

check("policy: rules can be relaxed to warnings", () => {
  const relaxed = SGPolicy.mergeSettings({
    orgDomains: ["example.go.jp"],
    rules: { blockSecret: false, blockInternalToExternal: false },
  });
  const v = run([attachment({ rank: "secret", labelName: "極秘" })], { to: ["a@example.com"] }, { settings: relaxed });
  eq(v.status, "pass", "status");
  eq(v.warns[0].level, "warn", "level");
});

check("policy: unresolved recipient only warns", () => {
  const v = run([attachment({})], { to: [{ nodeId: "x", type: "contact" }] });
  eq(v.status, "pass", "status");
  eq(v.warns.map((w) => w.code), ["unresolvedRecipient"], "warns");
});

check("policy: several attachments produce several reasons", () => {
  const v = run(
    [
      attachment({ name: "a.docx" }),
      attachment({ name: "b.pdf", kind: "pdf", labelled: false, labelName: null, rank: "none" }),
      attachment({ name: "c.docx", rank: "secret", labelName: "極秘" }),
    ],
    { to: ["a@example.go.jp"] }
  );
  eq(v.blocks.map((b) => b.code), ["unlabeledAttachment", "secretAttachment"], "codes");
});

/* ---------- package integrity ---------- */

const manifest = JSON.parse(fs.readFileSync(path.join(ROOT, "manifest.json"), "utf8"));
const htmlPages = ["src/report.html", "src/options.html", "src/popup.html"];

check("manifest: v3 with an explicit id", () => {
  eq(manifest.manifest_version, 3, "manifest_version");
  if (!manifest.browser_specific_settings?.gecko?.id) throw new Error("missing gecko id");
  return true;
});

check("manifest: every script exists", () => {
  const missing = manifest.background.scripts.filter((p) => !fs.existsSync(path.join(ROOT, p)));
  eq(missing, [], "missing scripts");
});

check("manifest: every page referenced by html exists", () => {
  const missing = [];
  for (const page of htmlPages) {
    const html = fs.readFileSync(path.join(ROOT, page), "utf8");
    for (const m of html.matchAll(/<script src="([^"]+)"/g)) {
      const rel = path.posix.join(path.posix.dirname(page), m[1]);
      if (!fs.existsSync(path.join(ROOT, rel))) missing.push(rel);
    }
    for (const m of html.matchAll(/<link rel="stylesheet" href="([^"]+)"/g)) {
      const rel = path.posix.join(path.posix.dirname(page), m[1]);
      if (!fs.existsSync(path.join(ROOT, rel))) missing.push(rel);
    }
  }
  eq(missing, [], "missing assets");
});

check("i18n: every policy code has a string in both languages", () => {
  const src = fs.readFileSync(path.join(ROOT, "src/lib/i18n.js"), "utf8");
  const codes = [
    "secretAttachment", "unlabeledAttachment", "unreadableAttachment", "legacyAttachment",
    "internalToExternal", "secretMessage", "oversizeAttachment", "externalRecipients",
    "unresolvedRecipient", "unknownLabel",
  ];
  const missing = [];
  for (const code of codes) {
    const hits = src.split(`code_${code}:`).length - 1;
    if (hits < 2) missing.push(code);
  }
  eq(missing, [], "missing translations");
});

/* ---------- report ---------- */

console.log(`\n${passed} passed, ${failures.length} failed`);
if (failures.length) {
  for (const f of failures) console.log(`  FAIL  ${f.name}\n        ${f.error}`);
  process.exit(1);
}
