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

- It does not encrypt, decrypt, or apply labels. It reads them.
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
  `secret` / `confidential` / `internal` / `general`. Without a map, the name is
  matched against 極秘 / 社外秘 / 秘 / 一般 and their English equivalents,
  plus `C1`/`C2`/`C3` tokens.

The compose toolbar button runs the same check on demand and shows the verdict
without cancelling anything.

## How labels are read

| Where | What | Form |
| --- | --- | --- |
| Office | `docProps/custom.xml` | `MSIP_Label_<GUID>_Name` = `<vt:lpwstr>…</vt:lpwstr>` |
| PDF | info dictionary / XMP | `/MSIP_Label_<GUID>_Name (…)`, `<hex>`, `="…"`, `<pdfx:…_Name>…</…>` |
| Mail | header | `MSIP_Labels: MSIP_Label_<GUID>_Enabled=true; …_Name=…;` |

`_Enabled=false` counts as unlabelled. A label name that matches nothing is
reported as “unknown” and only warns.

## Verified

- 51 unit tests (`node test/run-tests.mjs`): ZIP reader on stored and deflated
  entries, Office labels, four PDF metadata forms including Shift-JIS and
  UTF-16BE values, header parsing, recipient classification, and every policy
  branch.
- Real files: the PDF and PPTX paths were checked against genuinely labelled
  documents (an Office-exported PDF carrying `C1-General` in XMP, and a
  PPTX whose label name is just `C1`); both resolve to *general*, and an
  unlabelled PDF resolves to *none*.
- The API surface was checked against the schema shipped with Thunderbird 161:
  `MSIP_Labels` is an allowed custom header, `onBeforeSend` may return
  `{ cancel: true }`, and `compose.getAttachmentFile()` exists.

Not verified: the send path inside a live compose window on a Microsoft 365
tenant, and whether Exchange accepts a client-written `MSIP_Labels` header
(this version writes none). Treat the first real send as a test.

## Build

```bash
./build.sh          # writes dist/sensitivity-label-guard-<version>.xpi
node test/run-tests.mjs
```

## Licence

MIT. See [LICENSE](LICENSE).
