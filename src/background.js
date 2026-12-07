/*
 * Entry point: run the check every time a message is sent.
 *
 * The listener is the only place that can stop a send: returning
 * { cancel: true } keeps the compose window open, so the user can fix the
 * attachment label and press Send again.
 */
const REPORT_PAGE = "src/report.html";
const OVERRIDE_TTL_MS = 5 * 60 * 1000;

function encodePayload(object) {
  const bytes = new TextEncoder().encode(JSON.stringify(object));
  let binary = "";
  const CHUNK = 0x8000;
  for (let i = 0; i < bytes.length; i += CHUNK) {
    binary += String.fromCharCode.apply(null, bytes.subarray(i, i + CHUNK));
  }
  return btoa(binary).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
}

async function getSettings() {
  const stored = await browser.storage.local.get("settings");
  return SGPolicy.mergeSettings(stored.settings);
}

async function openReport(payload) {
  const url = browser.runtime.getURL(REPORT_PAGE) + "#" + encodePayload(payload);
  try {
    await browser.windows.create({ url, type: "popup", width: 760, height: 680 });
  } catch (e) {
    console.warn("Sensitivity Guard: window.create failed, opening a tab", e);
    await browser.tabs.create({ url });
  }
}

async function consumeOverride(tabId) {
  const stored = await browser.storage.local.get("overrides");
  const overrides = stored.overrides || {};
  const entry = overrides[tabId];
  if (!entry || !entry.exp || entry.exp < Date.now()) {
    if (entry) {
      delete overrides[tabId];
      await browser.storage.local.set({ overrides });
    }
    return false;
  }
  delete overrides[tabId];
  await browser.storage.local.set({ overrides });
  return true;
}

function summarize(verdict, attachments, recipients, message, tabId, details) {
  return {
    tabId,
    status: verdict.status,
    blocks: verdict.blocks,
    warns: verdict.warns,
    recipients: {
      internal: verdict.recipientSummary.internal,
      external: verdict.recipientSummary.external,
      unresolved: recipients.unresolved.map((u) => u.raw),
    },
    attachments: attachments.map((a) => ({
      id: a.id,
      name: a.name,
      kind: a.kind,
      rank: a.rank,
      labelName: a.labelName,
      labelled: a.labelled,
      readable: a.readable,
      oversize: a.oversize,
    })),
    message: message ? { rank: message.rank, labelName: message.labelName, labelled: message.labelled } : null,
    subject: (details && details.subject) || "",
    to: ((details && details.to) || []).map((r) => (typeof r === "string" ? r : "")).filter(Boolean),
    when: new Date().toISOString(),
  };
}

browser.compose.onBeforeSend.addListener(async (tab, details) => {
  try {
    const settings = await getSettings();
    const result = await SGAttachments.inspectCompose(tab.id, details, settings);

    if (result.verdict.status !== "block") return {};

    if (await consumeOverride(tab.id)) {
      console.info("Sensitivity Guard: overriding once for tab", tab.id);
      return {};
    }

    await openReport(summarize(result.verdict, result.attachments, result.recipients, result.message, tab.id, details));
    return { cancel: true };
  } catch (e) {
    // Fail open: a broken guard must not make the mailbox unusable. The
    // compose-action popup reports the same error to the user.
    console.error("Sensitivity Guard: check failed, allowing the send", e);
    await browser.storage.local.set({
      lastError: { t: new Date().toISOString(), message: String(e && e.message ? e.message : e) },
    });
    return {};
  }
});

browser.runtime.onMessage.addListener(async (message) => {
  if (!message || typeof message !== "object") return;

  if (message.type === "sg:override") {
    const reason = String(message.reason || "").trim();
    if (!reason) return { ok: false, error: "reasonRequired" };

    const stored = await browser.storage.local.get("overrides");
    const overrides = stored.overrides || {};
    overrides[message.tabId] = { exp: Date.now() + OVERRIDE_TTL_MS, reason };
    await browser.storage.local.set({ overrides });

    const logStored = await browser.storage.local.get("overrideLog");
    const log = logStored.overrideLog || [];
    log.unshift({
      t: new Date().toISOString(),
      tabId: message.tabId,
      subject: String(message.subject || ""),
      to: Array.isArray(message.to) ? message.to : [],
      reason,
    });
    await browser.storage.local.set({ overrideLog: log.slice(0, 200) });
    return { ok: true };
  }

  if (message.type === "sg:settings") {
    return { settings: await getSettings() };
  }

  if (message.type === "sg:apply-general") {
    return applyGeneral(message);
  }
});

/*
 * Writes the configured General label into one Office attachment and swaps the
 * attachment in the compose window. The file on disk is never touched, because
 * the composer holds its own copy: only replacing the attachment changes what
 * would actually be sent.
 */
async function applyGeneral(message) {
  const tabId = message.tabId;
  const attachmentId = message.attachmentId;
  if (typeof tabId !== "number" || typeof attachmentId !== "number") {
    return { ok: false, error: "badRequest" };
  }

  const settings = await getSettings();
  const write = settings.labelWrite;
  if (!/^[0-9a-fA-F-]{36}$/.test(write.guid) || !write.name) {
    return { ok: false, error: "notConfigured" };
  }

  const attachments = await browser.compose.listAttachments(tabId);
  const attachment = attachments.find((a) => a.id === attachmentId);
  if (!attachment) return { ok: false, error: "attachmentMissing" };

  const kind = SGPolicy.kindOf(attachment.name);
  if (kind !== "office" && kind !== "pdf") return { ok: false, error: "unsupported" };

  let result;
  let newName = attachment.name;
  try {
    const file = await browser.compose.getAttachmentFile(attachmentId);
    const bytes = new Uint8Array(await file.arrayBuffer());
    result = kind === "office"
      ? await SGLabelsWrite.applyLabel(bytes, write)
      : await SGPDFWrite.applyLabel(bytes, write);
    if (!result.changed) return { ok: false, error: result.reason || "writeFailed" };

    newName = SGPolicy.withLevelSuffix(attachment.name, SGI18n.rankWord("general"));
    const replacement = new File([result.bytes], newName, { type: file.type || "" });
    await browser.compose.updateAttachment(tabId, attachmentId, { file: replacement, name: newName });
  } catch (e) {
    console.error("Sensitivity Guard: label write failed", e);
    return { ok: false, error: "writeFailed", message: String(e && e.message ? e.message : e) };
  }

  // Read the attachment back: the composer's copy is what will be sent.
  let verified = false;
  try {
    const again = await browser.compose.getAttachmentFile(attachmentId);
    const raw = new Uint8Array(await again.arrayBuffer());
    const parsed = SGLabels.describe(
      kind === "office" ? await SGLabels.fromOfficeBytes(raw) : SGLabels.fromPdfBytes(raw)
    );
    verified = parsed.labelled && parsed.rank === "general";
  } catch (e) {
    console.warn("Sensitivity Guard: could not verify the rewritten attachment", e);
  }

  const stored = await browser.storage.local.get("labelLog");
  const log = stored.labelLog || [];
  log.unshift({
    t: new Date().toISOString(),
    tabId,
    name: attachment.name,
    renamed: newName,
    label: result.labelName,
    guid: write.guid,
    verified,
  });
  await browser.storage.local.set({ labelLog: log.slice(0, 200) });

  return { ok: true, label: result.labelName, name: newName, verified };
}
