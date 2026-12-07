/*
 * Turning a compose window into plain data for the policy.
 *
 * Attachment reads are the only expensive part: each file is fetched whole
 * (the ZIP central directory sits at the end) and capped at MAX_BYTES.
 */
var SGAttachments = (function () {
  const MAX_BYTES = 64 * 1024 * 1024;

  async function inspectOne(attachment, settings) {
    const name = attachment.name || "(no name)";
    const kind = SGPolicy.kindOf(name);
    const item = {
      id: attachment.id,
      name,
      size: attachment.size || 0,
      kind,
      labelName: null,
      labelled: false,
      rank: "none",
      readable: true,
      oversize: false,
    };

    if (kind !== "office" && kind !== "pdf") return item;

    if (item.size > MAX_BYTES) {
      item.oversize = true;
      return item;
    }

    let bytes;
    try {
      const file = await browser.compose.getAttachmentFile(attachment.id);
      bytes = new Uint8Array(await file.arrayBuffer());
    } catch (e) {
      console.error("Sensitivity Guard: cannot read attachment", name, e);
      item.readable = false;
      return item;
    }

    try {
      const raw = kind === "office"
        ? await SGLabels.fromOfficeBytes(bytes)
        : SGLabels.fromPdfBytes(bytes);
      const described = SGLabels.describe(raw, settings.labelNameMap);
      return Object.assign(item, described);
    } catch (e) {
      console.error("Sensitivity Guard: cannot parse attachment", name, e);
      item.readable = false;
      return item;
    }
  }

  // Reads the MSIP_Labels header, when the draft already carries one
  // (for example a reply kept from an Outlook-originated thread).
  function messageLabelFrom(details, settings) {
    const headers = (details && details.customHeaders) || [];
    for (const h of headers) {
      const name = String(h && h.name ? h.name : "").toLowerCase();
      if (name === "msip_labels" || name === "msip-labels") {
        return SGLabels.describe(SGLabels.fromHeaderValue(h.value), settings.labelNameMap);
      }
    }
    return null;
  }

  async function inspectCompose(tabId, details, settings) {
    const attachments = await browser.compose.listAttachments(tabId);
    const items = [];
    for (const a of attachments) {
      items.push(await inspectOne(a, settings));
    }
    const recipients = SGPolicy.collectRecipients(details, settings);
    const message = messageLabelFrom(details, settings);
    const verdict = SGPolicy.evaluate({ settings, recipients, attachments: items, message });
    return { verdict, attachments: items, recipients, message };
  }

  return { MAX_BYTES, inspectOne, inspectCompose, messageLabelFrom };
})();

if (typeof globalThis !== "undefined") globalThis.SGAttachments = SGAttachments;
