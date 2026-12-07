/*
 * The policy: which recipients count as "inside", and which combination of
 * label and recipient has to stop the send.
 *
 * Everything here is pure: it takes plain data and returns findings with
 * message codes, so the UI decides the wording and the tests can assert on
 * the codes without touching a browser.
 */
var SGPolicy = (function () {
  const OFFICE_EXT = [
    "docx", "docm", "dotx", "dotm",
    "xlsx", "xlsm", "xltx", "xltm",
    "pptx", "pptm", "potx", "potm",
  ];
  const LEGACY_EXT = ["doc", "xls", "ppt", "rtf"];
  const PDF_EXT = ["pdf"];

  const DEFAULTS = {
    orgDomains: ["example.go.jp"],
    rules: {
      blockSecret: true,
      blockUnlabeledOffice: true,
      blockInternalToExternal: true,
      blockUnreadableOffice: true,
      blockLegacyFormats: true,
      warnExternalRecipients: false,
    },
    labelNameMap: {},
    // Writing a label is opt-in and limited to one label, the General one.
    labelWrite: { guid: "", name: "", siteId: "" },
  };

  function mergeSettings(stored) {
    const s = stored || {};
    const write = s.labelWrite && typeof s.labelWrite === "object" ? s.labelWrite : {};
    return {
      orgDomains: Array.isArray(s.orgDomains) && s.orgDomains.length
        ? s.orgDomains.map((d) => String(d).trim().toLowerCase()).filter(Boolean)
        : DEFAULTS.orgDomains.slice(),
      rules: Object.assign({}, DEFAULTS.rules, s.rules || {}),
      labelNameMap: s.labelNameMap && typeof s.labelNameMap === "object"
        ? s.labelNameMap
        : {},
      labelWrite: {
        guid: String(write.guid || "").trim(),
        name: String(write.name || "").trim(),
        siteId: String(write.siteId || "").trim(),
      },
    };
  }

  function extensionOf(name) {
    const m = /\.([A-Za-z0-9]{1,8})$/.exec(String(name || "").trim());
    return m ? m[1].toLowerCase() : "";
  }

  function kindOf(name) {
    const ext = extensionOf(name);
    if (OFFICE_EXT.includes(ext)) return "office";
    if (PDF_EXT.includes(ext)) return "pdf";
    if (LEGACY_EXT.includes(ext)) return "legacy";
    return "other";
  }

  function addressOf(recipient) {
    if (recipient && typeof recipient === "object") {
      if (typeof recipient.email === "string") return recipient.email.trim();
      if (typeof recipient.address === "string") return recipient.address.trim();
      return null; // address-book node: no address without another permission
    }
    const raw = String(recipient || "");
    const angled = /<\s*([^<>@\s]+@[^<>\s]+)\s*>/.exec(raw);
    if (angled) return angled[1].trim();
    const bare = /([^<>@\s,;]+@[^<>@\s,;]+)/.exec(raw);
    return bare ? bare[1].trim() : null;
  }

  function domainOf(address) {
    const at = String(address || "").lastIndexOf("@");
    if (at < 0) return "";
    return String(address).slice(at + 1).toLowerCase().replace(/\.$/, "");
  }

  function isInternalDomain(domain, orgDomains) {
    if (!domain) return false;
    return orgDomains.some((d) => domain === d || domain.endsWith("." + d));
  }

  // Flattens to/cc/bcc into one classified list.
  function collectRecipients(details, settings) {
    const lists = [
      ["to", (details && details.to) || []],
      ["cc", (details && details.cc) || []],
      ["bcc", (details && details.bcc) || []],
    ];
    const all = [];
    const unresolved = [];
    for (const [field, list] of lists) {
      for (const item of list) {
        const address = addressOf(item);
        if (!address) {
          unresolved.push({ field, raw: typeof item === "string" ? item : JSON.stringify(item) });
          continue;
        }
        const domain = domainOf(address);
        all.push({
          field,
          address,
          domain,
          internal: isInternalDomain(domain, settings.orgDomains),
        });
      }
    }
    return {
      all,
      unresolved,
      internal: all.filter((r) => r.internal),
      external: all.filter((r) => !r.internal),
    };
  }

  function domainList(recipients) {
    const seen = [];
    for (const r of recipients) {
      if (!seen.includes(r.domain)) seen.push(r.domain);
    }
    return seen.join(", ");
  }

  function finding(code, level, params) {
    return { code, level, params: params || {} };
  }

  /*
   * attachments: [{ name, kind, rank, labelName, labelled, readable, oversize }]
   * message:     { rank, labelName, labelled } or null
   */
  function evaluate(input) {
    const settings = mergeSettings(input.settings);
    const rules = settings.rules;
    const recipients = input.recipients || { all: [], external: [], internal: [], unresolved: [] };
    const attachments = input.attachments || [];
    const message = input.message || null;
    const blocks = [];
    const warns = [];

    const externalPresent = recipients.external.length > 0;

    for (const a of attachments) {
      const params = { name: a.name, label: a.labelName || "", kind: a.kind };

      if (a.oversize) {
        warns.push(finding("oversizeAttachment", "warn", params));
        continue;
      }

      if (a.kind === "legacy") {
        if (rules.blockLegacyFormats) blocks.push(finding("legacyAttachment", "block", params));
        else warns.push(finding("legacyAttachment", "warn", params));
        continue;
      }

      if (a.kind !== "office" && a.kind !== "pdf") continue;

      if (!a.readable) {
        const f = finding("unreadableAttachment", rules.blockUnreadableOffice ? "block" : "warn", params);
        (f.level === "block" ? blocks : warns).push(f);
        continue;
      }

      if (!a.labelled) {
        if (rules.blockUnlabeledOffice) blocks.push(finding("unlabeledAttachment", "block", params));
        else warns.push(finding("unlabeledAttachment", "warn", params));
        continue;
      }

      if (a.rank === "unknown") {
        warns.push(finding("unknownLabel", "warn", params));
        continue;
      }

      if (a.rank === "secret" || a.rank === "confidential") {
        if (rules.blockSecret) blocks.push(finding("secretAttachment", "block", params));
        else warns.push(finding("secretAttachment", "warn", params));
        continue;
      }

      if (a.rank === "internal" && externalPresent) {
        if (rules.blockInternalToExternal) {
          blocks.push(
            finding("internalToExternal", "block", Object.assign({}, params, {
              domains: domainList(recipients.external),
            }))
          );
        } else {
          warns.push(
            finding("internalToExternal", "warn", Object.assign({}, params, {
              domains: domainList(recipients.external),
            }))
          );
        }
      }
    }

    if (message && message.labelled) {
      if (message.rank === "secret" || message.rank === "confidential") {
        const f = finding("secretMessage", rules.blockSecret ? "block" : "warn", {
          label: message.labelName || "",
        });
        (f.level === "block" ? blocks : warns).push(f);
      } else if (message.rank === "unknown") {
        warns.push(finding("unknownLabel", "warn", { name: "", label: message.labelName || "" }));
      }
    }

    if (externalPresent && rules.warnExternalRecipients) {
      warns.push(
        finding("externalRecipients", "warn", { domains: domainList(recipients.external) })
      );
    }

    for (const u of recipients.unresolved) {
      warns.push(finding("unresolvedRecipient", "warn", { raw: u.raw }));
    }

    return {
      status: blocks.length ? "block" : "pass",
      blocks,
      warns,
      recipientSummary: {
        internal: recipients.internal.map((r) => r.domain).filter(uniq),
        external: recipients.external.map((r) => r.domain).filter(uniq),
      },
    };
  }

  function uniq(value, index, self) {
    return self.indexOf(value) === index;
  }

  // A level suffix already on the name, in either language. As a literal so
  // the backslashes cannot be lost when the pattern is built from a string.
  const LEVEL_SUFFIX = /_\((?:一般|社外秘|秘|極秘|General|Internal|Confidential|Secret)\)$/;

  /*
   * Appends the level to a file name the way the guard shows it:
   *   report.docx -> report_(一般).docx
   * A level suffix that is already there is replaced, so re-running the
   * operation cannot stack them.
   */
  function withLevelSuffix(filename, word) {
    const name = String(filename || "");
    const dot = name.lastIndexOf(".");
    const base = dot > 0 ? name.slice(0, dot) : name;
    const extension = dot > 0 ? name.slice(dot) : "";
    return base.replace(LEVEL_SUFFIX, "") + "_(" + word + ")" + extension;
  }

  return {
    DEFAULTS,
    mergeSettings,
    kindOf,
    extensionOf,
    addressOf,
    domainOf,
    isInternalDomain,
    collectRecipients,
    evaluate,
    withLevelSuffix,
  };
})();

if (typeof globalThis !== "undefined") globalThis.SGPolicy = SGPolicy;
