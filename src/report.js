/* Report window: what was found, and the deliberate one-off override. */

function decodePayload() {
  const raw = location.hash.replace(/^#/, "");
  if (!raw) return null;
  const b64 = raw.replace(/-/g, "+").replace(/_/g, "/");
  const padded = b64 + "=".repeat((4 - (b64.length % 4)) % 4);
  const binary = atob(padded);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
  return JSON.parse(new TextDecoder().decode(bytes));
}

function el(id) {
  return document.getElementById(id);
}

function renderFinding(finding) {
  const li = document.createElement("li");
  li.className = finding.level === "block" ? "block" : "warn";
  li.textContent = SGI18n.t("code_" + finding.code, finding.params || {});
  return li;
}

function rankText(item) {
  if (!item.labelled) return SGI18n.t("unlabeled");
  if (item.rank === "unknown") return item.labelName || SGI18n.t("unknownLabelShort");
  return SGI18n.rankWord(item.rank) + (item.labelName ? " (" + item.labelName + ")" : "");
}

function render(payload) {
  const blocked = payload.status === "block";

  document.title = SGI18n.t("title");
  el("headline").textContent = blocked ? SGI18n.t("blockedTitle") : SGI18n.t("passTitle");
  el("badge").textContent = blocked ? "!" : "✓";
  el("badge").className = "badge" + (blocked ? "" : " pass");

  const metaBits = [];
  if (payload.subject) metaBits.push(payload.subject);
  if (payload.when) metaBits.push(new Date(payload.when).toLocaleString());
  el("meta").textContent = metaBits.join("  ·  ");

  el("blocksHeading").textContent = SGI18n.t("blocksHeading");
  el("warnsHeading").textContent = SGI18n.t("warnsHeading");
  el("recipientsHeading").textContent = SGI18n.t("recipientsHeading");
  el("attachmentsHeading").textContent = SGI18n.t("attachmentsHeading");
  el("messageHeading").textContent = SGI18n.t("messageHeading");

  for (const f of payload.blocks || []) el("blocks").appendChild(renderFinding(f));
  if (!(payload.blocks || []).length) el("blocksSection").hidden = true;

  for (const f of payload.warns || []) el("warns").appendChild(renderFinding(f));
  if (!(payload.warns || []).length) el("warnsSection").hidden = true;

  const internal = (payload.recipients && payload.recipients.internal) || [];
  const external = (payload.recipients && payload.recipients.external) || [];
  const parts = [];
  if (internal.length) parts.push(SGI18n.t("internalWord") + ": " + internal.join(", "));
  if (external.length) parts.push(SGI18n.t("externalWord") + ": " + external.join(", "));
  el("recipients").textContent = parts.join("  /  ") || "—";

  const attachments = payload.attachments || [];
  if (!attachments.length) {
    const li = document.createElement("li");
    li.textContent = SGI18n.t("noAttachments");
    el("attachments").appendChild(li);
  }
  for (const a of attachments) {
    const li = document.createElement("li");
    li.dataset.attachmentId = String(a.id);
    const name = document.createElement("span");
    name.className = "name";
    name.textContent = a.name;
    const rank = document.createElement("span");
    rank.className = "rank";
    rank.textContent = "  —  " + rankText(a);
    li.appendChild(name);
    li.appendChild(rank);
    el("attachments").appendChild(li);
  }

  if (payload.message && payload.message.labelled) {
    el("messageLabel").textContent = rankText(payload.message);
  } else {
    el("messageSection").hidden = true;
  }

  el("closeButton").textContent = SGI18n.t("close");
  el("overrideButton").textContent = SGI18n.t("override");
  el("overrideHint").textContent = SGI18n.t("overrideHint");
  el("reason").placeholder = SGI18n.t("overridePlaceholder");
  el("fixHeading").textContent = SGI18n.t("fixHeading");
  el("fixHint").textContent = SGI18n.t("fixHint");

  el("closeButton").addEventListener("click", () => window.close());

  el("overrideButton").addEventListener("click", async () => {
    const status = el("overrideStatus");
    const reason = el("reason").value.trim();
    if (!reason) {
      status.className = "status error";
      status.textContent = SGI18n.t("reasonRequired");
      return;
    }
    const response = await browser.runtime.sendMessage({
      type: "sg:override",
      tabId: payload.tabId,
      reason,
      subject: payload.subject,
      to: payload.to || [],
    });
    if (response && response.ok) {
      status.className = "status ok";
      status.textContent = SGI18n.t("overrideDone");
      el("overrideButton").disabled = true;
      el("reason").disabled = true;
    } else {
      status.className = "status error";
      status.textContent = SGI18n.t((response && response.error) || "reasonRequired");
    }
  });
}

const payload = decodePayload();
if (payload) render(payload);
if (payload) setupFix(payload);

/*
 * Offers to write the General label into unlabelled Office attachments and
 * replace them in the composer. Only files that are readable and carry no
 * label are listed: a labelled file is never rewritten.
 */
const ERROR_KEYS = {
  "already-labeled": "err_alreadyLabeled",
  unsupported: "err_unsupported",
  writeFailed: "err_writeFailed",
  attachmentMissing: "err_attachmentMissing",
  notConfigured: "err_notConfigured",
  badRequest: "err_badRequest",
  "pdf-encrypted": "err_pdfEncrypted",
  "pdf-xmp-compressed": "err_pdfCompressed",
};

async function setupFix(current) {
  const candidates = (current.attachments || []).filter(
    (a) => (a.kind === "office" || a.kind === "pdf") && !a.labelled && a.readable && !a.oversize
  );
  if (!candidates.length) return;

  el("fixSection").hidden = false;

  let configured = false;
  try {
    const response = await browser.runtime.sendMessage({ type: "sg:settings" });
    const write = (response && response.settings && response.settings.labelWrite) || {};
    configured = Boolean(write.guid && write.name);
  } catch (e) {
    console.error("Sensitivity Guard: settings unavailable", e);
  }

  if (!configured) {
    const li = document.createElement("li");
    li.textContent = SGI18n.t("fixNotConfigured");
    el("fix").appendChild(li);
    return;
  }

  for (const attachment of candidates) {
    const li = document.createElement("li");

    const name = document.createElement("span");
    name.className = "name";
    name.textContent = attachment.name;

    const status = document.createElement("span");
    status.className = "status";

    const button = document.createElement("button");
    button.className = "small";
    button.textContent = SGI18n.t("fixButton");
    button.addEventListener("click", async () => {
      button.disabled = true;
      status.className = "status";
      status.textContent = SGI18n.t("fixRunning");

      const response = await browser.runtime.sendMessage({
        type: "sg:apply-general",
        tabId: current.tabId,
        attachmentId: attachment.id,
      });

      if (response && response.ok) {
        const renamed = response.name || attachment.name;
        name.textContent = renamed;
        status.textContent = "";
        button.remove();

        // Keep the attachment list in step: new name, and the level now shown.
        const row = document.querySelector(
          '#attachments li[data-attachment-id="' + attachment.id + '"]'
        );
        if (row) {
          const rowName = row.querySelector(".name");
          const rowRank = row.querySelector(".rank");
          if (rowName) rowName.textContent = renamed;
          if (rowRank) {
            rowRank.textContent = "  —  " + SGI18n.rankWord("general") + " (" + response.label + ")";
          }
        }
      } else {
        const code = (response && response.error) || "writeFailed";
        status.className = "status error";
        status.textContent = SGI18n.t("fixFailed", {
          error: SGI18n.t(ERROR_KEYS[code] || "err_writeFailed"),
        });
        button.disabled = false;
      }
    });

    li.appendChild(name);
    li.appendChild(status);
    li.appendChild(button);
    el("fix").appendChild(li);
  }
}

