/* Popup on the compose toolbar: the same check, on demand, before Send. */

function el(id) {
  return document.getElementById(id);
}

function show(text, kind) {
  el("headline").textContent = text;
  el("headline").className = kind || "";
}

function addFinding(finding) {
  const li = document.createElement("li");
  li.className = finding.level === "block" ? "block" : "warn";
  li.textContent = SGI18n.t("code_" + finding.code, finding.params || {});
  el("findings").appendChild(li);
}

async function run() {
  show(SGI18n.t("checking"));

  let tab = null;
  try {
    const tabs = await browser.tabs.query({ active: true, currentWindow: true });
    tab = tabs && tabs[0];
  } catch (e) {
    console.error(e);
  }
  if (!tab || typeof tab.id !== "number") {
    show(SGI18n.t("noVerdict"));
    return;
  }

  try {
    const response = await browser.runtime.sendMessage({ type: "sg:settings" });
    const settings = SGPolicy.mergeSettings(response && response.settings);
    const details = await browser.compose.getComposeDetails(tab.id);
    const result = await SGAttachments.inspectCompose(tab.id, details, settings);

    const blocked = result.verdict.status === "block";
    show(blocked ? SGI18n.t("blockedTitle") : SGI18n.t("passTitle"), blocked ? "block" : "pass");
    for (const f of result.verdict.blocks) addFinding(f);
    for (const f of result.verdict.warns) addFinding(f);
    if (!result.verdict.blocks.length && !result.verdict.warns.length) {
      el("hint").textContent = SGI18n.t("attachmentsHeading") + ": " + result.attachments.length;
    }
  } catch (e) {
    console.error("Sensitivity Guard: popup check failed", e);
    show(SGI18n.t("noVerdict"), "block");
    el("hint").textContent = String(e && e.message ? e.message : e);
  }
}

run();
