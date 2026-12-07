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
    const name = document.createElement("span");
    name.className = "name";
    name.textContent = a.name;
    li.appendChild(name);
    li.appendChild(document.createTextNode("  —  " + rankText(a)));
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
