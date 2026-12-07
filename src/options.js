/* Options page: settings live in storage.local under "settings". */

const RULE_KEYS = [
  "blockSecret",
  "blockUnlabeledOffice",
  "blockInternalToExternal",
  "blockUnreadableOffice",
  "blockLegacyFormats",
  "warnExternalRecipients",
];

function el(id) {
  return document.getElementById(id);
}

function label(key) {
  return SGI18n.t(key);
}

function localize() {
  document.title = label("optionsTitle");
  el("title").textContent = label("optionsTitle");
  el("orgDomainsLabel").textContent = label("orgDomainsLabel");
  el("orgDomainsHelp").textContent = label("orgDomainsHelp");
  el("rulesHeading").textContent = label("rulesHeading");
  el("mapHeading").textContent = label("mapHeading");
  el("mapHelp").textContent = label("mapHelp");
  el("labelWriteHeading").textContent = label("labelWriteHeading");
  el("labelWriteHelp").textContent = label("labelWriteHelp");
  el("labelGuidLabel").textContent = label("labelGuidLabel");
  el("labelNameLabel").textContent = label("labelNameLabel");
  el("labelSiteIdLabel").textContent = label("labelSiteIdLabel");
  el("labelWriteWarning").textContent = label("labelWriteWarning");
  el("saveButton").textContent = label("save");
  el("resetButton").textContent = label("reset");

  const names = {
    blockSecret: "ruleBlockSecret",
    blockUnlabeledOffice: "ruleBlockUnlabeled",
    blockInternalToExternal: "ruleBlockInternal",
    blockUnreadableOffice: "ruleBlockUnreadable",
    blockLegacyFormats: "ruleBlockLegacy",
    warnExternalRecipients: "ruleWarnExternal",
  };
  for (const key of RULE_KEYS) {
    const input = el("rule_" + key);
    input.parentElement.querySelector("span").textContent = label(names[key]);
  }
}

async function load() {
  const stored = await browser.storage.local.get("settings");
  const settings = SGPolicy.mergeSettings(stored.settings);

  el("orgDomains").value = settings.orgDomains.join("\n");
  for (const key of RULE_KEYS) {
    el("rule_" + key).checked = Boolean(settings.rules[key]);
  }
  el("labelNameMap").value = Object.keys(settings.labelNameMap).length
    ? JSON.stringify(settings.labelNameMap, null, 2)
    : "";
  el("labelGuid").value = settings.labelWrite.guid;
  el("labelName").value = settings.labelWrite.name;
  el("labelSiteId").value = settings.labelWrite.siteId;
}

function status(text, kind) {
  const node = el("status");
  node.textContent = text;
  node.className = "status" + (kind ? " " + kind : "");
}

async function save() {
  let map = {};
  const raw = el("labelNameMap").value.trim();
  if (raw) {
    try {
      map = JSON.parse(raw);
      if (typeof map !== "object" || Array.isArray(map)) throw new Error("not an object");
    } catch (e) {
      status(label("mapInvalid"), "error");
      return;
    }
  }

  const domains = el("orgDomains")
    .value.split(/[\s,;]+/)
    .map((d) => d.trim().toLowerCase().replace(/^@/, ""))
    .filter(Boolean);

  const rules = {};
  for (const key of RULE_KEYS) rules[key] = el("rule_" + key).checked;

  const labelWrite = {
    guid: el("labelGuid").value.trim(),
    name: el("labelName").value.trim(),
    siteId: el("labelSiteId").value.trim(),
  };

  await browser.storage.local.set({ settings: { orgDomains: domains, rules, labelNameMap: map, labelWrite } });
  status(label("saved"), "ok");
}

el("saveButton").addEventListener("click", save);
el("resetButton").addEventListener("click", async () => {
  await browser.storage.local.remove("settings");
  await load();
  status(label("saved"), "ok");
});

localize();
load();
