# Sensitivity Label Guard

A Thunderbird add-on that reads Microsoft Purview sensitivity labels — on the
message and on every attachment — and stops the send when the combination
breaks your organization's mail policy.

**English** | [日本語](README.ja.md)

## Why this exists

Thunderbird has no native sensitivity-label support, and no add-on on
[addons.thunderbird.net](https://addons.thunderbird.net/) implements the
`MSIP_Labels` header. On a Microsoft 365 tenant whose DLP blocks unlabelled
Office/PDF attachments or Confidential mail, a Thunderbird user finds out only
afterwards: the message looks sent, a *Message Blocked* notice arrives later.

This add-on moves that verdict in front of the Send button.

## What it checks

- **Recipients** — every To/Cc/Bcc address is classified as internal (your
  domains, subdomains included) or external.
- **Attachments** — each Office (docx/xlsx/pptx …) and PDF file is opened as
  metadata only and its label is read. Nothing is decrypted.
- **Message label** — an `MSIP_Labels` header already on the draft is read too.

It stops the send when, by default:

- an attachment or the message carries **Confidential or Secret** (秘 / 極秘)
- an Office/PDF attachment carries **no label** (the rule that bites in practice)
- an **Internal-only** label (社外秘) goes to an **external** recipient
- an Office/PDF label cannot be read at all
- a **legacy** format (doc/xls/ppt) is attached

Every rule can be turned off or downgraded to a warning in the options page.

## What it does not do

- It does not encrypt, decrypt, or apply labels other than the one General
  label you configure. It reads them, and (optionally) writes that one.
- The written label is **self-declared metadata**. It is not issued by Purview,
  and it is not proof that the content is General. Only use it on files you know
  are General.
- It does not bypass server-side DLP. If Exchange blocks the message, you still
  get *Message Blocked*. The report window says so, and the override only skips
  this client-side warning.
- It cannot read Purview-encrypted (`rpmsg`) mail; Thunderbird can't open those.
- It is not affiliated with Microsoft, Mozilla, or any employer. The default
  domain is an example; set your own.

## Install

1. Download or build an XPI (see *Build*).
2. Thunderbird → **Add-ons and Themes** → gear menu → **Install Add-on From File…**
3. Pick the XPI. Unsigned installs need `xpinstall.signatures.required = false`
   in the Config Editor, or load it temporarily from `about:debugging`.

## Configure

Options are in **Add-ons and Themes → Sensitivity Label Guard → Options**.

- **Organization domains** — one per line. `example.go.jp` also matches
  `sub.example.go.jp`.
- **Rules** — the six checks above, each on/off.
- **Label name map** — optional JSON, for labels whose names carry no clue:
  `{"Project Falcon": "secret"}`. Values are
  `secret` / `confidential` / `internal` / `general`. Org-specific internal
  markings belong here too: if your internal-only label is a word the default
  table does not list, map it to `internal`. Without a map, the name is
  matched against 極秘 / 社外秘 / 秘 / 一般 and their English equivalents,
  plus `C1`/`C2`/`C3` tokens.

The compose toolbar button runs the same check on demand and shows the verdict
without cancelling anything.

## Writing the General label (optional)

When a send is stopped because an Office attachment has no label, the block
window can offer **“Write General and replace”**. Fill in three fields in
Options to enable it: the label GUID, its internal name (`C1-General`), and
the tenant SiteId.

What it actually does:

1. Reads the attachment bytes out of the composer.
2. Adds `MSIP_Label_<GUID>_*` to `docProps/custom.xml`, creating the part and its
   `[Content_Types].xml` / `_rels/.rels` registrations when absent.
3. Rebuilds the ZIP, swaps the attachment with `compose.updateAttachment()`,
   renames it to `<name>_(一般)<ext>`, and reads it back to confirm the label is
   there.

The file on disk is not touched: the composer keeps its own copy, so editing the
original would change nothing about what gets sent.

PDF takes a different route, because its label is XMP. The add-on appends an
incremental update instead of rewriting the document: a new version of the
metadata stream, a new Info dictionary carrying the same `MSIP_Label_*` keys, a
cross-reference table, and a trailer that points back at the previous one. Pages,
fonts and content streams are never re-encoded. If the PDF has no XMP at all
(LibreOffice and many LaTeX outputs), a metadata part is created and the catalog
is pointed at it.

Guardrails, on purpose:

- **Only the configured label, and only General.** Nothing above General is
  implemented, so the add-on cannot upgrade its own authority.
- **Never a downgrade.** A file that already carries any label is refused;
  rewriting 社外秘 down to 一般 is exactly the accident this tool must not
  make easy.
- **Encrypted PDFs are refused.** Writing plain objects into an encrypted file
  would corrupt it.
- **PDFs whose metadata sits in an object stream are refused** with a message
  pointing at Acrobat. That case does not appear in Office, LibreOffice or
  browser output, but it does exist.
- Each click covers one file, and every write is logged with a timestamp.
- The rename is the receipt: the level is in the attachment name, a suffix that
  is already there is replaced, and running it twice does not stack them.

Three details are load-bearing. `_ActionId` must be present, `_Enabled` and
`_ContentBits` must be `vt:lpwstr` (not `vt:bool` / `vt:i4`), and `_SetDate`
uses second-precision UTC. Without them the official labeller reports
`IsLabeled=false` even though the document opens fine.

## How labels are read

| Where | What | Form |
| --- | --- | --- |
| Office | `docProps/custom.xml` | `MSIP_Label_<GUID>_Name` = `<vt:lpwstr>…</vt:lpwstr>` |
| PDF | info dictionary / XMP | `/MSIP_Label_<GUID>_Name (…)`, `<hex>`, `="…"`, `<pdfx:…_Name>…</…>` |
| Mail | header | `MSIP_Labels: MSIP_Label_<GUID>_Enabled=true; …_Name=…;` |

`_Enabled=false` counts as unlabelled. A label name that matches nothing is
reported as “unknown” and only warns.

## Verified

- 77 unit tests (`node test/run-tests.mjs`): ZIP reading and writing, Office
  labels, four PDF metadata forms including Shift-JIS and UTF-16BE values,
  header parsing, recipient classification, label writing, and every policy
  branch.
- Real files: the PDF and PPTX paths were checked against genuinely labelled
  documents (an Office-exported PDF carrying `C1-General` in XMP, and a
  PPTX whose label name is just `C1`); both resolve to *general*, and an
  unlabelled PDF resolves to *none*.
- Label writing was checked on a copy of a real 26 KB docx: the paragraph text
  and all 9 tables survived, LibreOffice converted the result to PDF, and
  `Get-AIPFileStatus` from the official Purview client reported
  **`IsLabeled: True`** — the same as a file labeled by `Set-AIPFileLabel`, while
  the untouched original reported `False`.
- PDF writing was checked on three real files: a 30-page Word export with XMP, a
  15-page LibreOffice export with none, and a 1.1 MB Word export. Page counts
  survived, `pdftotext -layout` output was byte-identical, pages 1-2 rendered to
  PNG were byte-identical, and `Get-AIPFileStatus` reported `IsLabeled: True` for
  all three while the originals reported `False`.
- 77 unit tests cover the PDF path as well: existing XMP merged without losing
  `dc:title`, the original bytes kept as an unchanged prefix, a readable new
  cross-reference section, a created `/Metadata` part for a file that had none,
  and refusals for encrypted, already-labelled and non-PDF input.
- The API surface was checked against the schema shipped with Thunderbird 161:
  `MSIP_Labels` is an allowed custom header, `onBeforeSend` may return
  `{ cancel: true }`, and `compose.getAttachmentFile()` / `updateAttachment()`
  exist.

Not verified: the send path inside a live compose window on a Microsoft 365
tenant, whether Exchange's DLP accepts a client-written label on an attachment,
and whether Exchange accepts a client-written `MSIP_Labels` header (this version
writes none). Treat the first real send as a test.

## Build

```bash
./build.sh          # writes dist/sensitivity-label-guard-<version>.xpi
node test/run-tests.mjs
```

## Licence

MIT. See [LICENSE](LICENSE).
