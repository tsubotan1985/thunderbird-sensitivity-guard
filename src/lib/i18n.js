/*
 * Two languages, one dictionary. Japanese when the UI language is Japanese,
 * English otherwise. Message codes come from SGPolicy.
 */
var SGI18n = (function () {
  const STRINGS = {
    ja: {
      title: "感度ラベル ガード",
      blockedTitle: "送信を止めました",
      passTitle: "送信できます",
      blocksHeading: "止めた理由",
      warnsHeading: "確認してください",
      recipientsHeading: "宛先",
      internalWord: "組織内",
      externalWord: "組織外",
      messageHeading: "メール本文のラベル",
      attachmentsHeading: "添付ファイル",
      noAttachments: "添付なし",
      unlabeled: "ラベルなし",
      unknownLabelShort: "判定不能",
      close: "閉じる",
      override: "理由を書いて、今回だけ送信する",
      overridePlaceholder: "例: 送信先は組織内の委託先。内容は一般公開済み。",
      overrideHint: "これはサーバ側DLPの代わりではありません。ここで通しても、サーバで止められた場合は Message Blocked が返ります。",
      overrideDone: "記録しました。このウィンドウを閉じて、作成画面で送信ボタンをもう一度押してください。",
      reasonRequired: "理由を入力してください。",
      fixHeading: "ラベルを付けて直す",
      fixHint: "「一般」をこのファイルに書き込み、作成中の添付を差し替えます。Office と PDF が対象です。内容が一般でない場合は使わないでください。ディスク上の元ファイルは変わりません。",
      fixButton: "一般を付けて差し替える",
      fixRunning: "書き込み中…",
      fixNotConfigured: "設定画面で一般ラベルの GUID と内部名を入れると、この操作が使えます。",
      fixFailed: "失敗しました（{error}）。",
      err_alreadyLabeled: "既にラベルが付いています。下げる操作はしません。",
      err_unsupported: "Office と PDF だけに対応しています。",
      err_pdfEncrypted: "暗号化された PDF には書き込めません。Acrobat で付けてください。",
      err_pdfCompressed: "この PDF のメタデータを読めませんでした。Acrobat か Set-AIPFileLabel で付けてください。",
      err_writeFailed: "書き込みに失敗しました。",
      err_attachmentMissing: "添付が見つかりません。作成画面を開き直してください。",
      err_notConfigured: "一般ラベルが未設定です。",
      err_badRequest: "要求の形式が不正です。",
      checking: "チェック中…",
      checkNow: "この下書きを確認",
      noVerdict: "下書きが見つかりません。作成画面を開いたまま実行してください。",
      optionsTitle: "感度ラベル ガード 設定",
      orgDomainsLabel: "自組織のドメイン（1行に1つ）",
      orgDomainsHelp: "このドメイン宛を「組織内」とみなします。サブドメインも含みます。",
      rulesHeading: "判定ルール",
      ruleBlockSecret: "秘・極秘が付いた添付・本文は送信を止める",
      ruleBlockUnlabeled: "ラベルの無い Office / PDF 添付は送信を止める",
      ruleBlockInternal: "社外秘を組織外の宛先へ送るのは止める",
      ruleBlockUnreadable: "ラベルを読めない Office / PDF は止める",
      ruleBlockLegacy: "旧形式（doc/xls/ppt）は止める",
      ruleWarnExternal: "組織外の宛先があれば必ず警告する",
      mapHeading: "ラベル名の対応表（JSON）",
      mapHelp: "ラベル名の一部 → secret / confidential / internal / general。空なら名前から推定します。",
      labelWriteHeading: "一般ラベルの書き込み（任意）",
      labelWriteHelp: "この3つを入れると、差し止め画面に「一般を付けて差し替える」が出ます。空なら無効です。",
      labelGuidLabel: "一般ラベルの GUID",
      labelNameLabel: "内部名（例: C1-General）",
      labelSiteIdLabel: "SiteId（テナントID）",
      labelWriteWarning: "書き込めるのは一般だけです。社外秘以上は書きません。付けるのは自己申告なので、内容が一般であることを確認してから押してください。",
      save: "保存",
      reset: "既定に戻す",
      saved: "保存しました",
      mapInvalid: "JSONとして読めません。",
      rankGeneral: "一般",
      rankInternal: "社外秘",
      rankConfidential: "秘",
      rankSecret: "極秘",
      code_secretAttachment: "「{name}」に「{label}」が付いています。秘・極秘は送信できません。",
      code_unlabeledAttachment: "「{name}」に秘密度ラベルがありません。Office / PDF はラベルが必要です。",
      code_unreadableAttachment: "「{name}」のラベルを読めませんでした。壊れているか、暗号化されています。",
      code_legacyAttachment: "「{name}」は旧形式です。docx / xlsx / pptx で保存し直してください。",
      code_internalToExternal: "「{name}」は「{label}」ですが、組織外の宛先が含まれます（{domains}）。",
      code_secretMessage: "メール本文に「{label}」が付いています。秘・極秘は送信できません。",
      code_oversizeAttachment: "「{name}」は大きすぎてラベルを確認できませんでした。",
      code_externalRecipients: "組織外の宛先が含まれます（{domains}）。",
      code_unresolvedRecipient: "宛先「{raw}」のアドレスを解決できませんでした。",
      code_unknownLabel: "「{name}」のラベル「{label}」を区分に割り当てできませんでした。",
    },
    en: {
      title: "Sensitivity Label Guard",
      blockedTitle: "Send stopped",
      passTitle: "Ready to send",
      blocksHeading: "Blocked because",
      warnsHeading: "Please check",
      recipientsHeading: "Recipients",
      internalWord: "internal",
      externalWord: "external",
      messageHeading: "Message label",
      attachmentsHeading: "Attachments",
      noAttachments: "No attachments",
      unlabeled: "unlabeled",
      unknownLabelShort: "unknown",
      close: "Close",
      override: "Send this once, with a reason",
      overridePlaceholder: "e.g. Recipient is a contracted partner; content is already public.",
      overrideHint: "This does not replace server-side DLP. If the server rejects the message you will still get a Message Blocked notice.",
      overrideDone: "Recorded. Close this window and press Send again in the compose window.",
      reasonRequired: "Please enter a reason.",
      fixHeading: "Fix the label",
      fixHint: "Writes the General label into this file and replaces the attachment being composed. Office and PDF are supported. Do not use it when the content is not General. The file on disk is not changed.",
      fixButton: "Write General and replace",
      fixRunning: "Writing…",
      fixNotConfigured: "Set the General label GUID and internal name in Options to enable this.",
      fixFailed: "Failed ({error}).",
      err_alreadyLabeled: "It already carries a label. This add-on never downgrades.",
      err_unsupported: "Only Office and PDF are supported.",
      err_pdfEncrypted: "Encrypted PDFs cannot be written. Use Acrobat.",
      err_pdfCompressed: "The PDF metadata could not be read. Use Acrobat or Set-AIPFileLabel.",
      err_writeFailed: "The write failed.",
      err_attachmentMissing: "The attachment is gone. Reopen the compose window.",
      err_notConfigured: "No General label is configured.",
      err_badRequest: "Malformed request.",
      checking: "Checking…",
      checkNow: "Check this draft",
      noVerdict: "No compose window found. Run this from an open compose window.",
      optionsTitle: "Sensitivity Label Guard options",
      orgDomainsLabel: "Your organization's domains (one per line)",
      orgDomainsHelp: "Recipients in these domains count as internal. Subdomains included.",
      rulesHeading: "Rules",
      ruleBlockSecret: "Block attachments or messages labelled Confidential or Secret",
      ruleBlockUnlabeled: "Block Office / PDF attachments without a label",
      ruleBlockInternal: "Block Internal-only labels sent to external recipients",
      ruleBlockUnreadable: "Block Office / PDF whose label cannot be read",
      ruleBlockLegacy: "Block legacy formats (doc/xls/ppt)",
      ruleWarnExternal: "Always warn when external recipients are present",
      mapHeading: "Label name map (JSON)",
      mapHelp: "Part of a label name → secret / confidential / internal / general. Empty means infer from the name.",
      labelWriteHeading: "Writing the General label (optional)",
      labelWriteHelp: "Fill these three in and the block window offers \"Write General and replace\". Empty means disabled.",
      labelGuidLabel: "General label GUID",
      labelNameLabel: "Internal name (e.g. C1-General)",
      labelSiteIdLabel: "SiteId (tenant ID)",
      labelWriteWarning: "Only the General label can be written. Nothing above General is offered. The label is self-declared, so confirm the content really is General before pressing.",
      save: "Save",
      reset: "Reset to defaults",
      saved: "Saved",
      mapInvalid: "Not valid JSON.",
      rankGeneral: "General",
      rankInternal: "Internal",
      rankConfidential: "Confidential",
      rankSecret: "Secret",
      code_secretAttachment: "\"{name}\" is labelled \"{label}\". Confidential and Secret cannot be sent.",
      code_unlabeledAttachment: "\"{name}\" has no sensitivity label. Office / PDF attachments need one.",
      code_unreadableAttachment: "Could not read the label of \"{name}\". It is corrupt or encrypted.",
      code_legacyAttachment: "\"{name}\" is a legacy format. Save it as docx / xlsx / pptx.",
      code_internalToExternal: "\"{name}\" is \"{label}\" but external recipients are present ({domains}).",
      code_secretMessage: "The message is labelled \"{label}\". Confidential and Secret cannot be sent.",
      code_oversizeAttachment: "\"{name}\" is too large to inspect.",
      code_externalRecipients: "External recipients are present ({domains}).",
      code_unresolvedRecipient: "Could not resolve the address of \"{raw}\".",
      code_unknownLabel: "The label \"{label}\" of \"{name}\" is not mapped to a rank.",
    },
  };

  let lang = null;

  function detect() {
    if (lang) return lang;
    let tag = "";
    try {
      tag = browser.i18n.getUILanguage() || "";
    } catch (e) {
      tag = (typeof navigator !== "undefined" && navigator.language) || "";
    }
    lang = /^ja/i.test(tag) ? "ja" : "en";
    return lang;
  }

  function t(key, params) {
    const table = STRINGS[detect()] || STRINGS.en;
    let s = table[key];
    if (s === undefined) s = (STRINGS.en[key] !== undefined ? STRINGS.en[key] : key);
    if (params) {
      s = s.replace(/\{(\w+)\}/g, (m, k) => (params[k] !== undefined ? String(params[k]) : m));
    }
    return s;
  }

  function rankWord(rank) {
    const key = "rank" + rank.charAt(0).toUpperCase() + rank.slice(1);
    return t(key);
  }

  return { t, rankWord, detect };
})();

if (typeof globalThis !== "undefined") globalThis.SGI18n = SGI18n;
