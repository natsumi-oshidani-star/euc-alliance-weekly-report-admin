// =========================================================================
// 週報アプリ - 管理者ダッシュボード
// =========================================================================
// 入力アプリの統合データを直接読み込む（IMPORTRANGEは使用しない）
const SPREADSHEET_ID = "1ekHa01ymZOHDeGuAHpBSojlpRVPy9_v6P82dwh5-lLk";
const MEMBER_MASTER_SHEET_NAME = "メンバー管理";
const MEMBER_MASTER_INACTIVE_STATUSES = ["休職", "異動", "退職", "利用開始前", "テスト要員"];
let activeTeamsConfigRuntimeCache_ = null;
/**
 * メンバー管理シートのうち、現在の集計対象者だけを返します。
 * 休職・異動・退職・利用開始前は、チェックが残っていても必ず除外します。
 */
function loadActiveTeamsConfig_() {
  if (activeTeamsConfigRuntimeCache_) return activeTeamsConfigRuntimeCache_;
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(MEMBER_MASTER_SHEET_NAME);
  if (!sheet || sheet.getLastRow() <= 1) {
    throw new Error("メンバー管理シートを確認できないため、誤通知防止のため処理を中止しました。");
  }
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 16).getValues();
  const teams = {};
  const today = new Date();
  today.setHours(0, 0, 0, 0);

  rows.forEach(function(row) {
    const teamKey = String(row[0] || "").trim().toLowerCase();
    const name = String(row[2] || "").trim();
    if (!teamKey || !name) return;
    if (!teams[teamKey]) teams[teamKey] = [];
    const status = String(row[5] || "稼働中").trim();
    const inactive = MEMBER_MASTER_INACTIVE_STATUSES.indexOf(status) >= 0;
    const startDate = asDate_(row[8]);
    const endDate = asDate_(row[9]);
    const outsideUsagePeriod =
      (startDate && startDate.getTime() > today.getTime()) ||
      (endDate && endDate.getTime() < today.getTime());
    const aggregate =
      memberMasterFlag_(row[6], status === "稼働中") &&
      !inactive &&
      !outsideUsagePeriod;
    if (!aggregate) return;
    const notify =
      memberMasterFlag_(row[7], true) &&
      !inactive &&
      !outsideUsagePeriod;

    teams[teamKey].push({
      name: name,
      email: String(row[3] || "").trim().toLowerCase(),
      slack_id: String(row[4] || "").trim(),
      status: status,
      notify: notify,
      sfUserId: String(row[15] || "").trim()
    });
  });

  if (Object.keys(teams).length === 0) {
    throw new Error("メンバー管理シートに有効なチャネルがないため、処理を中止しました。");
  }
  activeTeamsConfigRuntimeCache_ = teams;
  return activeTeamsConfigRuntimeCache_;
}

/**
 * 活動データの集計可否を、メンバー管理シートの現在の設定で判定します。
 * 過去に入力されたテスト要員・退職者・異動者のデータも総計から除外します。
 */
function buildActiveMemberLookup_(teamsConfig) {
  const lookup = {};
  Object.keys(teamsConfig || {}).forEach(function(teamKey) {
    (teamsConfig[teamKey] || []).forEach(function(member) {
      const normalizedTeam = String(teamKey || "").trim().toLowerCase();
      const name = String(member.name || "").trim();
      const email = String(member.email || "").trim().toLowerCase();
      if (name) lookup[normalizedTeam + "::name::" + name] = true;
      if (email) lookup[normalizedTeam + "::email::" + email] = true;
    });
  });
  return lookup;
}
function isActiveAggregateMember_(lookup, teamKey, name, email) {
  if (!lookup) return true;
  const team = String(teamKey || "").trim().toLowerCase();
  const n = String(name || "").trim();
  const e = String(email || "").trim().toLowerCase();
  return Boolean((n && lookup[team + "::name::" + n]) || (e && lookup[team + "::email::" + e]));
}
/**
 * メンバー管理シートのSFユーザーID（P列）から、メール→SFIDの直接マップを作ります。
 * 同じメールに別のSFID、同じSFIDが複数人、の場合は conflicts に入れ、出力しません。
 */
function buildMemberMasterSfIdLookup_() {
  const byEmail = {};
  const conflicts = {};
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(MEMBER_MASTER_SHEET_NAME);
  if (!sheet || sheet.getLastRow() <= 1) return { byEmail: byEmail, conflicts: conflicts };
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 16).getValues();
  rows.forEach(function(row) {
    const status = String(row[5] || "").trim(); // F列: 在籍状況
    // テスト要員・退職・休職・異動などはSFIDマップから除外
    if (MEMBER_MASTER_INACTIVE_STATUSES.indexOf(status) >= 0) return;
    const email = normalizeSfExportKey_(row[3]); // D列: メールアドレス
    const sfUserId = String(row[15] || "").trim(); // P列: SFユーザーID
    if (!email || !sfUserId) return;
    if (byEmail[email] && byEmail[email] !== sfUserId) conflicts[email] = "メンバー管理で同じメールに別のSFID";
    byEmail[email] = sfUserId;
  });
  const emailBySfId = {};
  Object.keys(byEmail).forEach(function(email) {
    const idKey = byEmail[email].slice(0, 15);
    if (emailBySfId[idKey] && emailBySfId[idKey] !== email) {
      conflicts[email] = conflicts[emailBySfId[idKey]] = "メンバー管理で同じSFIDが複数人に設定";
    } else {
      emailBySfId[idKey] = email;
    }
  });
  return { byEmail: byEmail, conflicts: conflicts };
}
function memberMasterFlag_(value, fallbackValue) {
  if (typeof value === "boolean") return value;
  const text = String(value == null ? "" : value).trim().toLowerCase();
  if (!text) return Boolean(fallbackValue);
  return ["true", "1", "yes", "on", "対象", "有効"].indexOf(text) >= 0;
}

function doGet() {
  return HtmlService.createTemplateFromFile('index').evaluate()
    .setTitle('週報 - 管理者ダッシュボード')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}
function safeString(val) {
  if (val instanceof Date) return Utilities.formatDate(val, "JST", "MM/dd");
  return String(val || "");
}
const EXCLUDED_ACTIVITY_TITLE_PATTERN = /【\s*(AE同席|AE商談|Sync)/i;
function isExcludedActivityTitle_(title) {
  return EXCLUDED_ACTIVITY_TITLE_PATTERN.test(String(title || ""));
}
const SF_ACTIVITY_EXPORT = {
  TEMPLATE_SPREADSHEET_ID: "1o3YgyTIR1QHasZEcUme-kIslvK4xvXopbEkQ_LnCJsg",
  TEMPLATE_SHEET_NAME: "インポート用",
  ASSIGNEE_SPREADSHEET_ID: "19lmIjll01XiVPLzPHIODq3B9KpyRLkPGKEIU4Vh2kNs",
  ASSIGNEE_SHEET_NAME: "メンバー一覧",
  ROSTER_SHEET_NAME: "名簿(大船団あり) _20260804",
  OUTPUT_FOLDER_ID: "1oI9UX_3S7x6zRxoK3Ki0xw8W3u8f9BRq",
  LOG_SHEET_NAME: "SF活歴エクスポート履歴",
  MINIMUM_COUNT: 1,
  ACTIVITY_TYPES: {
    "今週の帯同": "【セールス活動】帯同訪問",
    "今週の勉強会": "【セールス活動】勉強会実施",
    "今週の打合せ": "【セールス活動】打合せ＿施策合意"
  }
};

// 2026-11-06：SF活歴の一括インポート用ファイルは、月に1回（毎月第1火曜日）だけ作る（以前は10/13起点の2週間ごと）。
// トリガーは今までどおり毎週火曜11時に動き、第1火曜日のときだけ出力する（setupBiWeeklyExportTrigger を実行し直す必要はない）。
// 出力するのは「実行した週の月曜より前」の活動（報告がそろった週の分）。月末の週で間に合わなかった分は、翌月に出る（出力済みにならないので漏れない）。
function isSfExportDay_(date) {
  const targetDate = date || new Date();
  return targetDate.getDay() === 2 && targetDate.getDate() <= 7;   // 火曜日で、1〜7日
}

function normalizeSfExportKey_(value) {
  let text = String(value == null ? "" : value).normalize("NFKC").replace(/[-‍﻿]/g, "").replace(/[\s ]+/g, " ").trim().toLowerCase();
  // ドメインの表記ゆれを吸収（c-fo.com を freee.co.jp に変換して照合する）
  text = text.replace("@c-fo.com", "@freee.co.jp");
  return text;
}
function getSfExportHeaderMap_(headers) {
  const map = {};
  (headers || []).forEach(function(value, index) {
    const key = String(value || "").trim();
    if (key) map[key] = index;
  });
  return map;
}
function ensureSfActivityExportLogSheet_(ss) {
  let sheet = ss.getSheetByName(SF_ACTIVITY_EXPORT.LOG_SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SF_ACTIVITY_EXPORT.LOG_SHEET_NAME);
  const headers = ["出力日時","バッチID","活動ID","回答ID","ファイルID","ファイルURL","活動区分","回答者","件名"];
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}
function getExportedSfActivityIds_(logSheet) {
  if (!logSheet || logSheet.getLastRow() < 2) return {};
  const values = logSheet.getRange(2, 3, logSheet.getLastRow() - 1, 1).getDisplayValues();
  return values.reduce(function(result, row) {
    const id = String(row[0] || "").trim();
    if (id) result[id] = true;
    return result;
  }, {});
}
function getSfAssigneeIdByEmail_() {
  const ss = SpreadsheetApp.openById(SF_ACTIVITY_EXPORT.ASSIGNEE_SPREADSHEET_ID);
  const memberSheet = ss.getSheetByName(SF_ACTIVITY_EXPORT.ASSIGNEE_SHEET_NAME);
  const rosterSheet = ss.getSheetByName(SF_ACTIVITY_EXPORT.ROSTER_SHEET_NAME);
  if (!memberSheet || !rosterSheet) throw new Error("SF割り当て先の名簿を確認できませんでした。");
  const memberRows = memberSheet.getLastRow() >= 3
    ? memberSheet.getRange(3, 1, memberSheet.getLastRow() - 2, 2).getDisplayValues()
    : [];
  const sfIdByEnglishName = {};
  memberRows.forEach(function(row) {
    const name = normalizeSfExportKey_(row[0]);
    const id = String(row[1] || "").trim();
    if (name && id && !sfIdByEnglishName[name]) sfIdByEnglishName[name] = id;
  });
  if (rosterSheet.getLastRow() < 3) return {};
  const rosterWidth = Math.max(rosterSheet.getLastColumn(), 12);
  const rosterHeaders = rosterSheet.getRange(2, 1, 1, rosterWidth).getDisplayValues()[0];
  const map = getSfExportHeaderMap_(rosterHeaders);
  const firstIndex = map["First Name"];
  const lastIndex = map["Last Name"];
  const emailIndex = map["メールアドレス(freee)"];
  if (firstIndex === undefined || lastIndex === undefined || emailIndex === undefined) {
    throw new Error("SF割り当て先名簿の列構成を確認できませんでした。");
  }
  const rows = rosterSheet.getRange(3, 1, rosterSheet.getLastRow() - 2, rosterWidth).getDisplayValues();
  const result = {};
  rows.forEach(function(row) {
    const email = normalizeSfExportKey_(row[emailIndex]);
    const englishName = normalizeSfExportKey_([row[lastIndex], row[firstIndex]].filter(Boolean).join(" "));
    const sfId = sfIdByEnglishName[englishName] || "";
    if (email && sfId) result[email] = sfId;
  });
  return result;
}
function cleanSfExportSubject_(value) {
  return String(value || "").replace(/^\[[^\]]+\]\s*/, "").trim();
}
const SF_USER_ID_PATTERN = /^005[0-9A-Za-z]{12}([0-9A-Za-z]{3})?$/;
const SF_EXHIBITION_ACTIVITY_TYPE = "【セールス活動】展示会・セミナー実施";
// 件名が【展示会】で始まる活動は、活動区分にかかわらず「展示会・セミナー実施」にする
function sfPartnerActivityTypeOf_(item) {
  if (/^【\s*展示会/.test(item.subject)) return SF_EXHIBITION_ACTIVITY_TYPE;
  return SF_ACTIVITY_EXPORT.ACTIVITY_TYPES[item.type];
}
function collectPendingSfActivities_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName("活動報告データ_v2");
  if (!sheet || sheet.getLastRow() < 2) {
    return {eligible:[], excluded:[], minimum:SF_ACTIVITY_EXPORT.MINIMUM_COUNT};
  }
  const width = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, width).getDisplayValues()[0];
  const map = getSfExportHeaderMap_(headers);
  const required = ["回答ID","回答者","活動区分","予定名","回答者メール","活動ID","SF取引先ID","予定開始日時","予定終了日時", "予定日", "所属チーム"];
  const missing = required.filter(function(header) { return map[header] === undefined; });
  if (missing.length) {
    return {eligible:[], excluded:[], minimum:SF_ACTIVITY_EXPORT.MINIMUM_COUNT, setupRequired:true, message:"入力アプリ反映後に新しい回答を保存すると、SF連携列が作成されます。未作成列：" + missing.join("、")};
  }
  // 週報アプリ（v2）と SMBC船週報（活動報告データ_smbc・同じ見出し）の両方を、同じ条件で出力対象にする
  const sources = [{ source: "v2", map: map, rows: sheet.getRange(2, 1, sheet.getLastRow() - 1, width).getDisplayValues() }];
  let smbcMessage = "";
  try {
    const smbcTable = readSmbcActivityDisplayTable_();
    const smbcMap = getSfExportHeaderMap_(smbcTable.headers);
    const smbcMissing = required.filter(function(header) { return smbcMap[header] === undefined; });
    if (smbcMissing.length) smbcMessage = "SMBC船週報の見出しが足りないため、SMBCは今回の対象外です：" + smbcMissing.join("、");
    else sources.push({ source: "smbc", map: smbcMap, rows: smbcTable.rows });
  } catch (error) {
    // SMBCを読めなくてもほかのチームは出力する（SMBCの活動は出力済みにならないので、次回に出る）
    smbcMessage = "SMBC船週報を読めないため、SMBCは今回の対象外です：" + error.message;
  }
  const logSheet = ensureSfActivityExportLogSheet_(ss);

  const exported = getExportedSfActivityIds_(logSheet);
  const directAssignee = buildMemberMasterSfIdLookup_();
  const rosterAssigneeByEmail = getSfAssigneeIdByEmail_();
  const eligible = [];
  const excluded = [];

  // ★ 10月1日を起点カットオフ（これより前は除外）
  const cutoffMs = new Date("2026/10/01 00:00:00").getTime();

  // ★ 実行日当週のデータや未来の予定が混ざらないよう、直前の金曜日23:59:59を上限とする
  const now = new Date();
  const currentMonday = getMonday_(now); // 今週月曜日
  const maxAllowedMs = currentMonday ? currentMonday.getTime() : now.getTime(); // 今週月曜0時より前＝先週金曜まで

  sources.forEach(function(table) {
    const map = table.map;
    table.rows.forEach(function(row, index) {
      const type = String(row[map["活動区分"]] || "").trim();
      if (!SF_ACTIVITY_EXPORT.ACTIVITY_TYPES[type]) return;
      // ★ カットオフ日（10/1）より前、または先週金曜より未来のデータは対象外
      const rawDate = row[map["予定日"]];
      const activityDate = (rawDate instanceof Date) ? rawDate : new Date(rawDate);
      if (!isNaN(activityDate.getTime())) {
        if (activityDate.getTime() < cutoffMs || activityDate.getTime() >= maxAllowedMs) {
          return;
        }
      }
      // ★ 新規・コニカの「今週の帯同」を除外
      const team = map["所属チーム"] !== undefined ? String(row[map["所属チーム"]] || "").replace(/\s/g, "").toLowerCase() : "";
      if (type === "今週の帯同" && (team === "shinki" || team === "konica")) {
        return;
      }
      if (isExcludedActivityTitle_(row[map["予定名"]])) return;
      const activityId = String(row[map["活動ID"]] || "").trim();
      if (!activityId || exported[activityId]) return;
      const email = normalizeSfExportKey_(row[map["回答者メール"]]);
      const sfAccountId = String(row[map["SF取引先ID"]] || "").trim();
      const startAt = String(row[map["予定開始日時"]] || "").trim();
      const endAt = String(row[map["予定終了日時"]] || "").trim();

      const directId = directAssignee.byEmail[email] || "";
      const rosterId = rosterAssigneeByEmail[email] || "";
      const assigneeId = directId || rosterId;
      const item = {
        source:table.source,
        rowNumber:index + 2,
        activityDate:isNaN(activityDate.getTime()) ? null : activityDate,
        responseId:String(row[map["回答ID"]] || "").trim(),
        activityId:activityId,
        name:String(row[map["回答者"]] || "").trim(),
        email:email,
        type:type,
        subject:cleanSfExportSubject_(row[map["予定名"]]),
        assigneeId:assigneeId,
        sfAccountId:sfAccountId,
        startAt:startAt,
        endAt:endAt
      };

      const reasons = [];
      if (!item.subject) reasons.push("件名なし");
      // SFID形式（005から始まる15/18桁英数字）でない場合は安全に停止
      if (!SF_USER_ID_PATTERN.test(assigneeId)) reasons.push("割り当て先SFIDなし");
      if (directAssignee.conflicts[email]) reasons.push(directAssignee.conflicts[email]);
      if (SF_USER_ID_PATTERN.test(directId) && SF_USER_ID_PATTERN.test(rosterId) &&
          directId.slice(0, 15) !== rosterId.slice(0, 15)) {
        reasons.push("SFIDがメンバー管理と名簿で不一致");
      }

      if (reasons.length) {
        item.reasons = reasons;
        excluded.push(item);
      } else {
        eligible.push(item); // 空白があっても出力対象へ
      }
    });
  });

  return {eligible:eligible, excluded:excluded, minimum:SF_ACTIVITY_EXPORT.MINIMUM_COUNT, message:smbcMessage};
}
function getSfActivityExportStatus() {
  const data = collectPendingSfActivities_();
  const reasonCounts = {};
  (data.excluded || []).forEach(function(item) {
    (item.reasons || []).forEach(function(reason) { reasonCounts[reason] = (reasonCounts[reason] || 0) + 1; });
  });
  const eligibleCount = (data.eligible || []).length;
  const minimum = data.minimum || SF_ACTIVITY_EXPORT.MINIMUM_COUNT;

  // ★ 対象データの最小日付と最大日付を取得して期間文字列を作る（v2・SMBCの両方。予定日は collectPendingSfActivities_ で読んだもの）
  let periodText = "";
  const dates = (data.eligible || []).map(function(item) { return item.activityDate; }).filter(Boolean);
  if (dates.length > 0) {
    dates.sort(function(a, b) { return a.getTime() - b.getTime(); });
    const minDateStr = Utilities.formatDate(dates[0], "Asia/Tokyo", "M/d");
    const maxDateStr = Utilities.formatDate(dates[dates.length - 1], "Asia/Tokyo", "M/d");
    periodText = minDateStr === maxDateStr ? minDateStr : minDateStr + "〜" + maxDateStr;
  }

  return {
    pendingCount: eligibleCount,
    excludedCount: (data.excluded || []).length,
    minimum: minimum,
    canExport: eligibleCount >= minimum,
    canTestExport: eligibleCount > 0 && !data.setupRequired,
    setupRequired: Boolean(data.setupRequired),
    message: data.message || "",
    periodText: periodText, // ← 画面に渡す期間（例: "9/7〜9/20"）
    reasonCounts: reasonCounts,
    outputFolderUrl: "https://drive.google.com/drive/folders/" + SF_ACTIVITY_EXPORT.OUTPUT_FOLDER_ID
  };
}

/**
 * 本番のSF活歴エクスポート完了後、@oshidaniへデータリンクを自動通知します。
 * - テスト出力では通知しません。
 * - バッチID単位で二重通知を防ぎます。
 * - SF_EXPORT_NOTIFY_SLACK_USER_ID が未設定の場合は、既存のoshidani Slack IDを使用します。
 */
function notifySfActivityExportToSlack_(exportResult) {
  if (!exportResult || !exportResult.ok || exportResult.testMode) {
    return { ok: false, skipped: true, reason: "NOT_PRODUCTION_EXPORT" };
  }

  const properties = PropertiesService.getScriptProperties();
  const notifyUserId = String(
    properties.getProperty("SF_EXPORT_NOTIFY_SLACK_USER_ID") || "U05QQ5NR2NL"
  ).trim();
  if (!/^U[A-Z0-9]+$/.test(notifyUserId)) {
    throw new Error("SF_EXPORT_NOTIFY_SLACK_USER_IDに正しいSlackユーザーIDを設定してください。");
  }

  const sentKey = "SF_EXPORT_SLACK_SENT_" + exportResult.batchId;
  const previousSentAt = properties.getProperty(sentKey);
  if (previousSentAt) {
    return { ok: true, skipped: true, sentAt: previousSentAt };
  }

  const message = [
    "<@" + notifyUserId + ">",
    "SF活歴インポート用のファイルが出来上がったぜよ！JIRAの起票、よろしく頼むぜよ！",
    "・件数：" + Number(exportResult.exportedCount || 0) + "件",
    "・ファイル名：" + String(exportResult.fileName || ""),
    "・バッチID：" + String(exportResult.batchId || ""),
    "・データ：" + String(exportResult.fileUrl || ""),
    Number(exportResult.excludedCount || 0) > 0
      ? "・対象外：" + Number(exportResult.excludedCount || 0) + "件"
      : ""
  ].filter(Boolean).join("\n");

  const slackResult = sendSlackMessage_(message);
  const sentAt = Utilities.formatDate(
    new Date(),
    SLACK_AUTOMATION_TIMEZONE,
    "yyyy-MM-dd HH:mm:ss"
  );
  properties.setProperty(sentKey, sentAt);
  return {
    ok: true,
    skipped: false,
    sentAt: sentAt,
    channel: slackResult.channel,
    ts: slackResult.ts
  };
}

function createSfActivityImportFile_(testMode) {
  const isTest = testMode === true;
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    const data = collectPendingSfActivities_();
    if (data.setupRequired) return Object.assign({ok:false, code:"SETUP_REQUIRED"}, getSfActivityExportStatus());
    if (!data.eligible.length) {
      return Object.assign({ok:false, code:"NO_DATA"}, getSfActivityExportStatus());
    }
    if (!isTest && data.eligible.length < SF_ACTIVITY_EXPORT.MINIMUM_COUNT) {
      return Object.assign({ok:false, code:"BELOW_MINIMUM"}, getSfActivityExportStatus());
    }
    const now = new Date();
    const batchId = (isTest ? "SF-TEST-" : "SF-") + Utilities.formatDate(now, SLACK_AUTOMATION_TIMEZONE, "yyyyMMdd-HHmmss");
    const fileName = (isTest ? "【テスト】" : "") + "SF活歴インポート_" + Utilities.formatDate(now, SLACK_AUTOMATION_TIMEZONE, "yyyyMMdd_HHmm") + "_" + data.eligible.length + "件";
    const folder = DriveApp.getFolderById(SF_ACTIVITY_EXPORT.OUTPUT_FOLDER_ID);
    const copy = DriveApp.getFileById(SF_ACTIVITY_EXPORT.TEMPLATE_SPREADSHEET_ID).makeCopy(fileName, folder);
    const output = SpreadsheetApp.openById(copy.getId());
    const sheet = output.getSheetByName(SF_ACTIVITY_EXPORT.TEMPLATE_SHEET_NAME);
    if (!sheet) throw new Error("出力テンプレートの「" + SF_ACTIVITY_EXPORT.TEMPLATE_SHEET_NAME + "」シートが見つかりません。");
    if (sheet.getLastRow() > 1) sheet.getRange(2, 1, sheet.getLastRow() - 1, Math.max(sheet.getLastColumn(), 6)).clearContent();
    const values = data.eligible.map(function(item) {
    return [
      item.assigneeId,
      item.subject,
      item.startAt,
      item.endAt,
      sfPartnerActivityTypeOf_(item), // ← 末尾に _ を追加
      item.sfAccountId
    ];
  });
    sheet.getRange(2, 1, values.length, 6).setValues(values);
    SpreadsheetApp.flush();
    const fileUrl = "https://docs.google.com/spreadsheets/d/" + copy.getId() + "/edit";
    if (!isTest) {
      const mainSs = SpreadsheetApp.openById(SPREADSHEET_ID);
      const logSheet = ensureSfActivityExportLogSheet_(mainSs);
      const logRows = data.eligible.map(function(item) {
        return [now,batchId,item.activityId,item.responseId,copy.getId(),fileUrl,item.type,item.name,item.subject];
      });
      logSheet.getRange(logSheet.getLastRow() + 1, 1, logRows.length, 9).setValues(logRows);
    }

    const result = {
      ok:true,
      testMode:isTest,
      batchId:batchId,
      exportedCount:values.length,
      excludedCount:data.excluded.length,
      fileId:copy.getId(),
      fileUrl:fileUrl,
      fileName:fileName,
      pendingCount:isTest ? data.eligible.length : 0,
      minimum:SF_ACTIVITY_EXPORT.MINIMUM_COUNT
    };

    if (!isTest) {
      try {
        result.slackNotification = notifySfActivityExportToSlack_(result);
      } catch (error) {
        result.slackNotification = {
          ok: false,
          skipped: false,
          error: String(error && error.message ? error.message : error)
        };
      }
    }
    return result;
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

// =========================================================================
// exportSfActivitiesToImportTemplate と setupBiWeeklyExportTrigger のログ修正
// =========================================================================

function exportSfActivitiesToImportTemplate() {
  if (!isSfExportDay_(new Date())) {
    console.log("本日はSFエクスポート対象日ではありません（毎月第1火曜日だけ出力）。");
    return "SKIPPED_NOT_EXPORT_DAY";
  }
  return createSfActivityImportFile_(false);
}

function setupBiWeeklyExportTrigger() {
  ScriptApp.getProjectTriggers().forEach(function(trigger) {
    if (trigger.getHandlerFunction() === "exportSfActivitiesToImportTemplate") {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  // 毎週火曜日の午前11時に実行（isSfExportDay_ により、毎月第1火曜日だけ本番出力される）
  ScriptApp.newTrigger("exportSfActivitiesToImportTemplate")
    .timeBased()
    .everyWeeks(1)
    .onWeekDay(ScriptApp.WeekDay.TUESDAY)
    .atHour(11)
    .inTimezone(SLACK_AUTOMATION_TIMEZONE)
    .create();

  console.log("毎週火曜11時に起動し、毎月第1火曜日だけエクスポート＆通知するトリガーを設定しました！");
}

// データ取得のメイン関数（活動報告データ_v2: A～S列）
function getDashboardData() {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const dataSheet = ss.getSheetByName("活動報告データ_v2");
    if (!dataSheet) return { error: "入力アプリのスプレッドシートに「活動報告データ_v2」が見つかりません。" };
    const currentMonday = getMonday_(new Date());
    const currentMondayTime = currentMonday.getTime();
    const lastMondayTime = currentMondayTime - 7 * 24 * 60 * 60 * 1000;
    const previousMondayTime = currentMondayTime - 14 * 24 * 60 * 60 * 1000;
    const grouped = { current: {}, last: {}, previous: {} };
    const groupedDaily = { current: {}, last: {}, previous: {} };
    const activeMemberLookup = buildActiveMemberLookup_(loadActiveTeamsConfig_());
    // 集計対象者に限定した全期間のSAL進捗は、活動IDごとの最新状態だけを集計します。
    const channelSalLatestByActivity = {};
    // SMBC船週報（活動報告データ_smbc・同じ51列）の直近3週分を後ろにつなげる
    // 52列目以降（週報アプリで増えた列）も読む。画面の「その他の項目」に自動で出る
    const v2Width = Math.max(51, dataSheet.getLastColumn());
    const v2Rows = dataSheet.getLastRow() > 1
      ? dataSheet.getRange(2, 1, dataSheet.getLastRow() - 1, v2Width).getValues()
      : [];
    const v2Headers = dataSheet.getRange(1, 1, 1, v2Width).getDisplayValues()[0];   // 活動報告データ_smbc も1〜51列目は同じ見出し・同じ並び
    const smbcRows = readSmbcActivityValues_(new Date(previousMondayTime), 3);
    if (v2Rows.length || smbcRows.length) {
      const rows = v2Rows.concat(smbcRows);
      rows.forEach((row, rowIndex) => {
        const responseId = safeString(row[1]);
        const submittedAt = asDate_(row[2]);
        const weekStart = getMonday_(asDate_(row[3]) || submittedAt);
        const name = safeString(row[4]);
        const storedTeam = safeString(row[18]).trim().toLowerCase();
        if (!responseId || !submittedAt || !weekStart || !name) return;
        const respondentEmail = safeString(row[17]).trim().toLowerCase();
        if (!isActiveAggregateMember_(activeMemberLookup, storedTeam, name, respondentEmail)) return;
        const channelActivityType = safeString(row[5]);
        const channelActivityId = safeString(row[24]);
        const channelStatus = safeString(row[22]).trim();
        if (channelActivityType === "今週の帯同" && !isExcludedActivityTitle_(row[7]) && !isSmbcTeam_(storedTeam)) {   // 2026-10-13：AE同席・AE商談はSAL進捗に数えない／SMBCはSAL進捗がないので除く

          const channelKey = channelActivityId || [
            storedTeam,
            name,
            safeString(row[6]),
            safeString(row[7])
          ].join("\u0001");
          const channelUpdatedAt = asDate_(row[23]) || submittedAt;
          const channelUpdatedTime = channelUpdatedAt.getTime();
          const existingChannelItem = channelSalLatestByActivity[channelKey];
          if (
            !existingChannelItem ||
            channelUpdatedTime >= existingChannelItem.updatedAtTime
          ) {
            channelSalLatestByActivity[channelKey] = {
              activityId: channelActivityId,
              status: channelStatus,
              teamKey: storedTeam,
              owner: name,
              activityDate: safeString(row[6]),
              title: safeString(row[7]),
              updatedAtText: safeString(row[23]) || safeString(submittedAt),
              updatedAtTime: channelUpdatedTime
            };
          }
        }
        const weekTime = weekStart.getTime();
        const period = weekTime === currentMondayTime ? "current"
          : weekTime === lastMondayTime ? "last"
          : weekTime === previousMondayTime ? "previous"
          : null;
        if (!period) return;
        const groupKey = [storedTeam, name, responseId].join("\u0001");
        let response = grouped[period][groupKey];
        if (!response) {
          response = grouped[period][groupKey] = {
            responseId: responseId,
            submittedTime: 0,
            timestamp: "",
            issues: "",
            actionSubmitted: false,
            teamKey: storedTeam,
            name: name,
            lastRowIndex: -1,
            detailsByKey: {}
          };
        }
        const submittedTime = submittedAt.getTime();
        if (submittedTime >= response.submittedTime) {
          response.submittedTime = submittedTime;
          response.timestamp = Utilities.formatDate(submittedAt, "JST", "MM/dd HH:mm");
        }
        response.lastRowIndex = Math.max(response.lastRowIndex, rowIndex);
        if (row[16]) response.issues = safeString(row[16]);
        const type = safeString(row[5]);
        if (type === "来週の打ち手") response.actionSubmitted = true;
        if (!type || type === "報告のみ") return;
        if (isExcludedActivityTitle_(row[7])) return;

        const activityId = safeString(row[24]);
        const detailKey = activityId || [type, safeString(row[6]), safeString(row[7])].join("\u0001");
        response.detailsByKey[detailKey] = {
          planId: "PLAN-" + shortDigest_(
            [responseId, activityId || detailKey].join("|")
          ).toUpperCase(),
          activityId: activityId,
          date: safeString(row[6]),
          title: safeString(row[7]),
          type: type,
          salFlag: toBoolean_(row[8]),
          accompanimentProposal: safeString(row[9]),
          agreement: safeString(row[10]),
          meetingDetails: safeString(row[11]),
          tools: safeString(row[12]),
          plannedMeasure: safeString(row[13]),
          proposal: safeString(row[14]),
          area: safeString(row[15]),
          participants: safeString(row[19]),
          studyContent: safeString(row[20]),
          nextAction: safeString(row[21]),
          salStatus: safeString(row[22]),
          salUpdatedAt: safeString(row[23]),
          studyMaterialUrl: safeString(row[26]),
          studyProduct: safeString(row[27]),
          reviewTargetAction: safeString(row[28]),
          actionReviewStatus: safeString(row[29]),
          actionReviewReason: safeString(row[30]),
          createdTaido: smbcCreatedNumber_(row[38]),   // SMBC：来週の打ち手の行に週次trackingの帯同数
          createdSal: smbcCreatedNumber_(row[39]),     // SMBC：同じく SAL数（合意件数＋SAL件数）
          createdAgree: row.smbcAgree === undefined ? null : row.smbcAgree,   // 2026-11-17：SMBC：合意件数だけ（ランキング用）
          weeklyReview: safeString(row[41]),
          monthlyReview: safeString(row[49]),
          sfName: safeString(row[31]),                 // SF拠点名（SMBCの明細に表示）
          fields: buildAdminFields_(v2Headers, row)    // 全入力項目（画面はこれで明細を表示する）
        };
      });
    }
    const dailySheet = ss.getSheetByName("日次提出状況");
    if (dailySheet && dailySheet.getLastRow() > 1) {
      const dailyRows = dailySheet
        .getRange(2, 1, dailySheet.getLastRow() - 1, 8)
        .getValues();
      dailyRows.forEach(function(row) {
        const targetDate = asDate_(row[0]);
        const weekStart = getMonday_(asDate_(row[1]) || targetDate);
        const email = safeString(row[2]).trim().toLowerCase();
        const name = safeString(row[3]).trim();
        const storedTeam = safeString(row[4]).trim().toLowerCase();
        const status = safeString(row[5]).trim();
        const updatedAt = asDate_(row[6]) || targetDate;
        if (
          !targetDate ||
          !weekStart ||
          !storedTeam ||
          !status ||
          (!name && !email)
        ) return;
        const weekTime = weekStart.getTime();
        const period = weekTime === currentMondayTime ? "current"
          : weekTime === lastMondayTime ? "last"
          : weekTime === previousMondayTime ? "previous"
          : null;
        if (!period) return;
        const memberKeys = [];
        if (name) memberKeys.push(storedTeam + "\u0001" + name);
        if (email) memberKeys.push(storedTeam + "\u0001" + email);
        const dateKey = Utilities.formatDate(targetDate, "JST", "yyyy-MM-dd");
        const updatedAtTime = updatedAt ? updatedAt.getTime() : 0;
        memberKeys.forEach(function(memberKey) {
          if (!groupedDaily[period][memberKey]) {
            groupedDaily[period][memberKey] = { days: {} };
          }
          const existing = groupedDaily[period][memberKey].days[dateKey];
          if (!existing || updatedAtTime >= existing.updatedAtTime) {
            groupedDaily[period][memberKey].days[dateKey] = {
              status: status,
              updatedAtTime: updatedAtTime
            };
          }
        });
      });
    }
    const responses = { current: {}, last: {}, previous: {} };
    ["current", "last", "previous"].forEach(period => {
      Object.keys(grouped[period]).forEach(groupKey => {
        const response = grouped[period][groupKey];
        response.details = Object.keys(response.detailsByKey).map(key => response.detailsByKey[key]);
        delete response.detailsByKey;
        const memberKey = response.teamKey
          ? response.teamKey + "\u0001" + response.name
          : response.name;
        const existing = responses[period][memberKey];
        if (
          !existing ||
          response.submittedTime > existing.submittedTime ||
          (
            response.submittedTime === existing.submittedTime &&
            response.lastRowIndex > existing.lastRowIndex
          )
        ) {
          responses[period][memberKey] = response;
        }
      });
    });
    const dataModel = { currentWeek: {}, lastWeek: {}, previousWeek: {} };
    for (const team in loadActiveTeamsConfig_()) {
      dataModel.currentWeek[team] = buildTeamDataV2_(team, responses.current, groupedDaily.current, currentMondayTime < new Date(2026, 7, 17).getTime(), currentMondayTime);
      dataModel.lastWeek[team] = buildTeamDataV2_(team, responses.last, groupedDaily.last, lastMondayTime < new Date(2026, 7, 17).getTime(), lastMondayTime);
      dataModel.previousWeek[team] = buildTeamDataV2_(team, responses.previous, groupedDaily.previous, previousMondayTime < new Date(2026, 7, 17).getTime(), previousMondayTime);
    }
    dataModel.channelSal = buildChannelSalSummary_(
      channelSalLatestByActivity
    );
    return dataModel;
  } catch (e) {
    return { error: "バックエンドエラー: " + e.message };
  }
}
// チャネルSAL進捗：日程調整中のまま、この日数以上たったらアラート
const CHANNEL_SAL_STALE_ALERT_DAYS = 10;

function buildChannelSalSummary_(latestByActivity) {
  const nowMs = Date.now();
  const scheduledStatus = "AE商談の日程調整済み";
  const schedulingStatus = "AE商談の日程調整中";
  const closedStatus = "帯同訪問にて終了";

  const items = Object.keys(latestByActivity || {}).map(function(key) {
    return latestByActivity[key];
  });

  const normalizedItems = items.sort(function(a, b) {
    return b.updatedAtTime - a.updatedAtTime ||
      String(a.activityDate).localeCompare(String(b.activityDate));
  }).map(function(item) {
    const isScheduling = item.status === schedulingStatus;
    return {
      activityId: item.activityId,
      status: item.status,
      teamKey: item.teamKey,
      owner: item.owner,
      activityDate: item.activityDate,
      title: item.title,
      updatedAtText: item.updatedAtText,
      // 日程調整中のものだけ、経過日数を出す
      daysInStatus: isScheduling && item.updatedAtTime
        ? Math.floor((nowMs - item.updatedAtTime) / 86400000)
        : null
    };
  });

  const byStatus = function(status) {
    return normalizedItems.filter(function(item) { return item.status === status; });
  };
  const schedulingItems = byStatus(schedulingStatus);
  const staleItems = schedulingItems.filter(function(item) {
    return item.daysInStatus !== null && item.daysInStatus >= CHANNEL_SAL_STALE_ALERT_DAYS;
  }).sort(function(a, b) { return b.daysInStatus - a.daysInStatus; });

  return {
    scopeLabel: "全チーム・全期間／活動IDごとの最新状態",
    counts: {
      scheduled: byStatus(scheduledStatus).length,
      scheduling: schedulingItems.length,
      closed: byStatus(closedStatus).length
    },
    items: normalizedItems,
    schedulingItems: schedulingItems,
    // ▼ 追加
    alertDays: CHANNEL_SAL_STALE_ALERT_DAYS,
    staleCount: staleItems.length,
    staleItems: staleItems
  };
}
/**
 * HTML Serviceとのデータ受け渡しを安定させるため、JSON文字列で返す。
 * 画面側でJSON.parseして使用する。
 */
function getDashboardDataJson() {
  return JSON.stringify(getDashboardData());
}
function testAdminDataLoad() {
  const startedAt = Date.now();
  const data = getDashboardData();
  const result = {
    ok: Boolean(data && !data.error),
    elapsedMs: Date.now() - startedAt,
    error: data && data.error ? data.error : "",
    teamCount: data && data.currentWeek ? Object.keys(data.currentWeek).length : 0
  };
  console.log(JSON.stringify(result));
  return result;
}
// ---- 日本の祝日（週報アプリの server_main・js_common と同じもの）（2026-11-06。祝日法のルールで計算する。外のカレンダーは読まない） ----
// 決まった日付の祝日・ハッピーマンデー・春分/秋分の日（計算式。2099年まで）・振替休日・国民の休日。
// 祝日の法律が変わったとき（新しい祝日など）は、ここを直す。返す値は { 'yyyy-MM-dd': '祝日名' }
var JP_HOLIDAY_CACHE_ = {};
function jpHolidaysOfYear_(year) {
  if (JP_HOLIDAY_CACHE_[year]) return JP_HOLIDAY_CACHE_[year];
  var map = {};
  var key = function(m, d) { return year + '-' + ('0' + m).slice(-2) + '-' + ('0' + d).slice(-2); };
  var nthMonday = function(m, n) {
    var first = new Date(year, m - 1, 1).getDay();
    return 1 + ((8 - first) % 7) + (n - 1) * 7;
  };
  var add = function(m, d, name) { map[key(m, d)] = name; };
  add(1, 1, '元日');
  add(1, nthMonday(1, 2), '成人の日');
  add(2, 11, '建国記念の日');
  add(2, 23, '天皇誕生日');
  add(3, Math.floor(20.8431 + 0.242194 * (year - 1980) - Math.floor((year - 1980) / 4)), '春分の日');
  add(4, 29, '昭和の日');
  add(5, 3, '憲法記念日');
  add(5, 4, 'みどりの日');
  add(5, 5, 'こどもの日');
  add(7, nthMonday(7, 3), '海の日');
  add(8, 11, '山の日');
  add(9, nthMonday(9, 3), '敬老の日');
  add(9, Math.floor(23.2488 + 0.242194 * (year - 1980) - Math.floor((year - 1980) / 4)), '秋分の日');
  add(10, nthMonday(10, 2), 'スポーツの日');
  add(11, 3, '文化の日');
  add(11, 23, '勤労感謝の日');
  var toKey = function(date) { return date.getFullYear() + '-' + ('0' + (date.getMonth() + 1)).slice(-2) + '-' + ('0' + date.getDate()).slice(-2); };
  // 国民の休日：前後の日が祝日に挟まれた平日（9月の敬老の日と秋分の日の間など）
  Object.keys(map).forEach(function(k) {
    var p = k.split('-').map(Number);
    var next = new Date(p[0], p[1] - 1, p[2] + 2);
    var middle = new Date(p[0], p[1] - 1, p[2] + 1);
    if (map[toKey(next)] && !map[toKey(middle)] && middle.getDay() !== 0) map[toKey(middle)] = '国民の休日';
  });
  // 振替休日：祝日が日曜なら、その後の最初の祝日でない日
  Object.keys(map).sort().forEach(function(k) {
    var p = k.split('-').map(Number);
    var date = new Date(p[0], p[1] - 1, p[2]);
    if (date.getDay() !== 0) return;
    var sub = new Date(p[0], p[1] - 1, p[2] + 1);
    while (map[toKey(sub)]) sub.setDate(sub.getDate() + 1);
    if (sub.getFullYear() === year) map[toKey(sub)] = '振替休日';
  });
  JP_HOLIDAY_CACHE_[year] = map;
  return map;
}
// dateKey（yyyy-MM-dd）が祝日なら祝日名、そうでなければ空
function jpHolidayName_(dateKey) {
  var year = Number(String(dateKey || '').slice(0, 4));
  if (!year) return '';
  return jpHolidaysOfYear_(year)[String(dateKey).slice(0, 10)] || '';
}

// 2026-11-10：その週の「入力が必要な日」（月〜金のうち祝日を除く）の yyyy-MM-dd。有休の日は入力（有休で登録）が必要なので含める
function requiredDailyKeysOfWeek_(weekMondayTime) {
  const keys = [];
  if (!weekMondayTime) return keys;
  for (let offset = 0; offset < 5; offset++) {
    const date = new Date(weekMondayTime);
    date.setDate(date.getDate() + offset);
    const key = Utilities.formatDate(date, "JST", "yyyy-MM-dd");
    if (!jpHolidayName_(key)) keys.push(key);
  }
  return keys;
}

function buildTeamDataV2_(teamKey, responses, dailyByMember, useLegacyCompletion, weekMondayTime) {
  const requiredDayKeys = requiredDailyKeysOfWeek_(weekMondayTime);
  const requiredDayCount = weekMondayTime ? requiredDayKeys.length : 5;
  const validDailyStatuses = ["提出済み", "活動なし", "休暇・非稼働"];
  const stats = {
    total: loadActiveTeamsConfig_()[teamKey].length,
    submitted: 0,
    dailyComplete: 0,
    actionSubmitted: 0,
    inProgress: 0,
    taidoCount: 0,
    salCount: 0,
    proposalCount: 0,
    agreementCount: 0,
    agreementIndividualCount: 0,
    agreementPendingCount: 0,
    agreementConsideringCount: 0,
    agreementDeclinedCount: 0,
    agreementUnansweredCount: 0
  };
  const members = loadActiveTeamsConfig_()[teamKey].map(member => {
    const response =
      responses[teamKey + "\u0001" + member.name] ||
      responses[member.name] ||
      null;
    const details = response ? response.details : [];
    const dailyNameKey = teamKey + "\u0001" + member.name;
    const dailyEmailKey = member.email
      ? teamKey + "\u0001" + String(member.email).trim().toLowerCase()
      : "";
    const dailyRecord = dailyByMember && (
      dailyByMember[dailyNameKey] ||
      (dailyEmailKey && dailyByMember[dailyEmailKey])
    )
      ? (
        dailyByMember[dailyNameKey] ||
        dailyByMember[dailyEmailKey]
      )
      : { days: {} };
    const dailyStatuses = dailyRecord.days || {};
    const completedDayKeys = Object.keys(dailyStatuses).filter(function(dateKey) {
      if (weekMondayTime && requiredDayKeys.indexOf(dateKey) < 0) return false;   // 祝日に入力した日は数えない（必要な日数にも入れていない）
      return validDailyStatuses.indexOf(
        String(dailyStatuses[dateKey].status || "").trim()
      ) >= 0;
    });
    const dailySubmittedCount = Math.min(requiredDayCount, completedDayKeys.length);
    const dailyComplete = dailySubmittedCount >= requiredDayCount;   // 祝日を除いた日数がそろえば完了
    const actionSubmitted = Boolean(response && response.actionSubmitted);
    const legacySubmitted = Boolean(response && response.submittedTime > 0);
    // SMBCは日次報告がないので、「来週の打ち手」（振り返りと打ち手の両方）の保存で完了
    const smbcMode = isSmbcTeam_(teamKey);
    const weeklyComplete = useLegacyCompletion
      ? legacySubmitted
      : smbcMode ? actionSubmitted : dailyComplete && actionSubmitted;
    if (dailyComplete) stats.dailyComplete++;
    if (actionSubmitted) stats.actionSubmitted++;
    if (weeklyComplete) stats.submitted++;
    else if (response || dailySubmittedCount > 0) stats.inProgress++;

    const currentApproaches = [];
    const futurePlans = [];
    let taidoCount = 0;
    let salCount = 0;
    let smbcAgreeCount = 0;   // 2026-11-17：SMBCの合意件数（ランキングの帯同toSALに使う）
    let meetingCount = 0;
    let proposalCount = 0;
    let agreementCount = 0;
    let agreementIndividualCount = 0;
    let agreementPendingCount = 0;
    let agreementConsideringCount = 0;
    let agreementDeclinedCount = 0;
    let agreementUnansweredCount = 0;
    details.forEach(detail => {
      if (detail.type === "来週のパートナーへのアプローチ計画" || detail.type === "来週の打診予定") {
        futurePlans.push(detail);
      } else {
        currentApproaches.push(detail);
      }
      if (detail.type === "今週の帯同") {
        taidoCount++;
        if (detail.salFlag) salCount++;
      }
      if (detail.type === "今週の打合せ" || detail.type === "今週の勉強会") {
        meetingCount++;
      }
      if ((detail.type === "今週の打合せ" || detail.type === "今週の勉強会") && detail.accompanimentProposal === "提案した") {
        proposalCount++;
        if (detail.agreement === "個社・スケジュールまで合意" || detail.agreement === "帯同先の個社まで合意") {
          agreementIndividualCount++;
          agreementCount++;
        } else if (detail.agreement === "実施方針には合意" || detail.agreement === "帯同の実施は合意したが、詳細はこれから") {
          agreementPendingCount++;
          agreementCount++;
        } else if (detail.agreement === "継続検討") {
          agreementConsideringCount++;
        } else if (detail.agreement === "検討見送り" || detail.agreement === "合意に至らず") {
          agreementDeclinedCount++;
        } else {
          agreementUnansweredCount++;
        }
      }
    });
    // SMBCの帯同数・SAL数は、週次trackingの数字（来週の打ち手の行の 創出帯同数・創出SAL数）
    if (smbcMode) {
      const smbcCounts = smbcWeeklyCountsFromDetails_(details);
      if (smbcCounts) {
        taidoCount = smbcCounts.taido;
        salCount = smbcCounts.sal;
        smbcAgreeCount = smbcCounts.agree;
      }
    }
    stats.taidoCount += taidoCount;
    stats.salCount += salCount;
    stats.proposalCount += proposalCount;
    stats.agreementCount += agreementCount;
    stats.agreementIndividualCount += agreementIndividualCount;
    stats.agreementPendingCount += agreementPendingCount;
    stats.agreementConsideringCount += agreementConsideringCount;
    stats.agreementDeclinedCount += agreementDeclinedCount;
    stats.agreementUnansweredCount += agreementUnansweredCount;
    return {
      name: member.name,
      slack_id: member.slack_id,
      notificationEnabled: member.notify !== false,
      submitted: weeklyComplete,
      weeklyComplete: weeklyComplete,
      dailyComplete: dailyComplete,
      dailySubmittedCount: dailySubmittedCount,
      dailyTotal: requiredDayCount,
      actionSubmitted: actionSubmitted,
      submissionStatus: {
        dailySubmittedCount: dailySubmittedCount,
        dailyTotal: requiredDayCount,
        dailyComplete: dailyComplete,
        actionSubmitted: actionSubmitted,
        weeklyComplete: weeklyComplete,
        legacyCompletionMode: Boolean(useLegacyCompletion),
        dailyNotRequired: smbcMode
      },
      summary: response ? { timestamp: response.timestamp, issues: response.issues } : null,
      details: currentApproaches,
      futurePlans: futurePlans,
      metrics: {
        taidoCount: taidoCount,
        salCount: salCount,
        smbcAgreeCount: smbcAgreeCount,
        meetingCount: meetingCount,
        salRate: taidoCount > 0 ? Math.round(salCount / taidoCount * 100) : 0,
        proposalCount: proposalCount,
        agreementCount: agreementCount,
        agreementIndividualCount: agreementIndividualCount,
        agreementPendingCount: agreementPendingCount,
        agreementConsideringCount: agreementConsideringCount,
        agreementDeclinedCount: agreementDeclinedCount,
        agreementUnansweredCount: agreementUnansweredCount
      }
    };
  });
  stats.salRate = stats.taidoCount > 0 ? Math.round(stats.salCount / stats.taidoCount * 100) : 0;
  stats.agreementRate = stats.proposalCount > 0 ? Math.round(stats.agreementCount / stats.proposalCount * 100) : 0;
  return {
    stats: stats,
    members: members,
    legacyCompletionMode: Boolean(useLegacyCompletion)
  };
}
function asDate_(value) {
  if (!value) return null;
  const date = value instanceof Date ? new Date(value) : new Date(value);
  return isNaN(date.getTime()) ? null : date;
}
function getMonday_(value) {
  const date = asDate_(value);
  if (!date) return null;
  date.setHours(0, 0, 0, 0);
  date.setDate(date.getDate() - (date.getDay() === 0 ? 6 : date.getDay() - 1));
  return date;
}
function toBoolean_(value) {
  return value === true || String(value).toUpperCase() === "TRUE";
}
// 画面には出さない、システム用の列（見出し名）
const ADMIN_HIDDEN_FIELD_HEADERS = [
  "スキーマバージョン", "回答ID", "回答日時", "報告対象週開始日", "回答者", "活動区分",
  "回答者メール", "所属チーム", "活動ID", "SF取引先ID", "最終更新日時", "きっかけ活動ID"
];
/**
 * 1行の入力項目を {見出し名: 表示用の文字} にまとめる（空の項目は入れない）。
 * 列の位置ではなく見出し名で渡すので、週報アプリに列が増えても画面の「その他の項目」に自動で出る。
 */
function buildAdminFields_(headers, row) {
  const fields = {};
  (headers || []).forEach(function(header, index) {
    const name = String(header || "").trim();
    if (!name || ADMIN_HIDDEN_FIELD_HEADERS.indexOf(name) >= 0) return;
    const value = row[index];
    let text = "";
    if (value instanceof Date) {
      const hasTime = value.getHours() !== 0 || value.getMinutes() !== 0;
      text = name.indexOf("対象月") >= 0
        ? Utilities.formatDate(value, SLACK_AUTOMATION_TIMEZONE, "yyyy年M月")
        : Utilities.formatDate(value, SLACK_AUTOMATION_TIMEZONE, hasTime ? "yyyy/MM/dd HH:mm" : "yyyy/MM/dd");
    } else if (value === true || value === false || /^(TRUE|FALSE)$/i.test(String(value))) {
      text = toBoolean_(value) ? "はい" : "";
    } else {
      text = String(value == null ? "" : value).trim();
    }
    if (text) fields[name] = text;
  });
  return fields;
}
// =========================================================================
// 管理者向け 履歴・比較（タブを開いたときだけ遅延読み込み）
// =========================================================================
/**
 * 現在Qの履歴を、チーム全体または指定メンバー単位で返す。
 * 同じメンバーが同じ週に再提出した場合は、最新の回答だけを採用する。
 */
function getAdminReportHistory(teamKey, memberName, forceRefresh) {
  const normalizedTeam = String(teamKey || "").trim().toLowerCase();
  const normalizedMember = String(memberName || "").trim();
  if (!loadActiveTeamsConfig_()[normalizedTeam]) {
    throw new Error("履歴を表示するチームを確認できませんでした。");
  }
  if (
    normalizedMember &&
    !loadActiveTeamsConfig_()[normalizedTeam].some(member => member.name === normalizedMember)
  ) {
    throw new Error("履歴を表示するメンバーを確認できませんでした。");
  }
  const now = new Date();
  const period = buildAdminHistoryPeriod_(now);
  const scopeKey = normalizedMember ? shortDigest_(normalizedMember) : "team";
  const cacheKey = [
    "adminHistory:v5",
    normalizedTeam,
    scopeKey,
    period.quarterStartKey
  ].join(":");
  const cache = CacheService.getScriptCache();
  const cached = forceRefresh ? null : cache.get(cacheKey);
  if (cached) {
    try {
      return JSON.parse(cached);
    } catch (error) {
      cache.remove(cacheKey);
    }
  }
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName("活動報告データ_v2");
  if (!sheet) {
    throw new Error("「活動報告データ_v2」シートが見つかりません。");
  }
  const readStartDate = new Date(Math.min(
    period.quarterStart.getTime(),
    period.previousMonthStart.getTime(),
    period.previousTwoWeeksStart.getTime()
  ));
  const firstRow = findFirstAdminHistoryRow_(sheet, readStartDate);
  const lastRow = sheet.getLastRow();
  const v2Width = Math.max(51, sheet.getLastColumn());   // 52列目以降も読む（画面の「その他の項目」に出る）
  let rows = firstRow <= lastRow
    ? sheet.getRange(firstRow, 1, lastRow - firstRow + 1, v2Width).getValues()
    : [];
  const v2Headers = sheet.getRange(1, 1, 1, v2Width).getDisplayValues()[0];
  // SMBCは SMBC船週報（活動報告データ_smbc）も読む（回答日時が readStartDate 以降の行）
  if (isSmbcTeam_(normalizedTeam)) {
    rows = rows.concat(readSmbcActivityValues_(readStartDate, 2));
  }
  const teamsByName = {};
  Object.keys(loadActiveTeamsConfig_()).forEach(key => {
    loadActiveTeamsConfig_()[key].forEach(member => {
      if (!teamsByName[member.name]) teamsByName[member.name] = [];
      teamsByName[member.name].push(key);
    });
  });
  const responses = {};
  let ambiguousLegacyRows = 0;
  rows.forEach((row, index) => {
    const storedName = String(row[4] || "").trim();
    const storedTeam = String(row[18] || "").trim().toLowerCase();
    const possibleTeams = teamsByName[storedName] || [];
    const isActiveMemberOfTeam = possibleTeams.includes(normalizedTeam);
    const belongsToTeam = storedTeam
     ? storedTeam === normalizedTeam && isActiveMemberOfTeam
     : possibleTeams.length === 1 && possibleTeams[0] === normalizedTeam;
    if (!storedTeam && possibleTeams.length > 1 && possibleTeams.includes(normalizedTeam)) {
      ambiguousLegacyRows++;
    }
    if (!belongsToTeam) return;
    if (normalizedMember && storedName !== normalizedMember) return;
    const responseId = String(row[1] || ("legacy-" + (firstRow + index)));
    const responseKey = storedName + "\u0001" + responseId;
    const submittedAt = asDate_(row[2]) || new Date(0);
    const weekStart = asDate_(row[3]) || getMonday_(submittedAt || now);
    let response = responses[responseKey];
    if (!response) {
      response = responses[responseKey] = {
        responseId: responseId,
        submittedAt: submittedAt,
        weekStart: weekStart,
        name: storedName,
        teamKey: storedTeam,
        lastRowIndex: index,
        issues: "",
        itemMap: {}
      };
    }
    if (submittedAt.getTime() >= response.submittedAt.getTime()) {
      response.submittedAt = submittedAt;
    }
    response.lastRowIndex = Math.max(response.lastRowIndex, index);
    if (!response.weekStart && weekStart) response.weekStart = weekStart;
    if (row[16]) response.issues = String(row[16]);
    const type = String(row[5] || "");
    if (!type || type === "報告のみ") return;
    if (isExcludedActivityTitle_(row[7])) return;
    const activityId = String(row[24] || "").trim();
    const itemKey = activityId || [
      type,
      formatAdminHistoryDate_(row[6], "yyyy-MM-dd HH:mm"),
      String(row[7] || "")
    ].join("\u0001");
    response.itemMap[itemKey] = {
      type: type,
      dateText: formatAdminHistoryDate_(row[6], "M/d"),
      scheduleName: String(row[7] || ""),
      salFlag: toBoolean_(row[8]),
      dashinStatus: String(row[9] || ""),
      agreementStatus: String(row[10] || ""),
      meetingContent: String(row[11] || ""),
      tools: String(row[12] || ""),
      plannedMeasure: String(row[13] || ""),
      plannedDetail: String(row[14] || ""),
      plannedArea: String(row[15] || ""),
      participants: String(row[19] || ""),
      studyContent: String(row[20] || ""),
      nextAction: String(row[21] || ""),
      salStatus: String(row[22] || ""),
      salUpdatedAtText: formatAdminHistoryDate_(row[23], "M/d HH:mm"),
      activityId: activityId,
      studyMaterialUrl: String(row[26] || ""),
      studyProduct: String(row[27] || ""),
      reviewTargetAction: String(row[28] || ""),
      actionReviewStatus: String(row[29] || ""),
      actionReviewReason: String(row[30] || ""),
      createdTaido: smbcCreatedNumber_(row[38]),
      createdSal: smbcCreatedNumber_(row[39]),
      weeklyReview: String(row[41] || ""),
      monthlyReview: String(row[49] || ""),
      sfName: String(row[31] || ""),
      fields: buildAdminFields_(v2Headers, row)
    };
  });
  const responseList = Object.keys(responses)
    .map(key => {
      const response = responses[key];
      response.items = Object.keys(response.itemMap).map(itemKey => response.itemMap[itemKey]);
      delete response.itemMap;
      return response;
    })
    .filter(response => response.weekStart)
    .sort((a, b) => {
      const weekDiff = b.weekStart.getTime() - a.weekStart.getTime();
      const timeDiff = b.submittedAt.getTime() - a.submittedAt.getTime();
      return weekDiff || timeDiff || b.lastRowIndex - a.lastRowIndex;
    });
  const latestByMemberWeek = {};
  responseList.forEach(response => {
    const weekKey = formatAdminHistoryDate_(response.weekStart, "yyyy-MM-dd");
    const key = response.name + "\u0001" + weekKey;
    if (!latestByMemberWeek[key]) latestByMemberWeek[key] = response;
  });
  const relevantStartKey = formatAdminHistoryDate_(readStartDate, "yyyy-MM-dd");
  const reports = Object.keys(latestByMemberWeek)
    .map(key => {
      const response = latestByMemberWeek[key];
      return buildAdminHistoryReport_(
        response,
        formatAdminHistoryDate_(response.weekStart, "yyyy-MM-dd")
      );
    })
    .filter(report => report.weekKey >= relevantStartKey)
    .sort((a, b) => {
      const weekDiff = b.weekKey.localeCompare(a.weekKey);
      return weekDiff || a.name.localeCompare(b.name, "ja");
    });
  const quarterReports = reports.filter(report =>
    report.weekKey >= period.quarterStartKey &&
    report.weekKey <= period.quarterEndKey
  );
  const result = {
    scope: {
      teamKey: normalizedTeam,
      memberName: normalizedMember,
      label: normalizedMember || normalizedTeam.toUpperCase() + " TEAM"
    },
    summary: summarizeAdminHistoryReports_(quarterReports),
    comparison: {
      currentWeek: summarizeAdminHistoryReports_(
        reports.filter(report => report.weekKey === period.currentWeekKey)
      ),
      previousWeek: summarizeAdminHistoryReports_(
        reports.filter(report => report.weekKey === period.previousWeekKey)
      ),
      currentMonth: summarizeAdminHistoryReports_(
        reports.filter(report => report.monthKey === period.currentMonthKey)
      ),
      previousMonth: summarizeAdminHistoryReports_(
        reports.filter(report => report.monthKey === period.previousMonthKey)
      )
    },
    period: serializeAdminHistoryPeriod_(period),
    reports: reports,
    legacyNotice: ambiguousLegacyRows > 0
      ? "所属チームが保存されていない同姓同名の過去データは、誤表示防止のため除外しています。"
      : ""
  };
  const serialized = JSON.stringify(result);
  if (serialized.length < 90000) cache.put(cacheKey, serialized, 300);
  return result;
}
function buildAdminHistoryPeriod_(now) {
  const quarterStartMonth = Math.floor(now.getMonth() / 3) * 3;
  const quarterStart = new Date(now.getFullYear(), quarterStartMonth, 1);
  const quarterEnd = new Date(
    now.getFullYear(),
    quarterStartMonth + 3,
    0,
    23,
    59,
    59,
    999
  );
  const currentMonthStart = new Date(now.getFullYear(), now.getMonth(), 1);
  const previousMonthStart = new Date(now.getFullYear(), now.getMonth() - 1, 1);
  const currentWeekStart = getMonday_(now);
  const previousWeekStart = new Date(
    currentWeekStart.getTime() - 7 * 24 * 60 * 60 * 1000
  );
  const previousTwoWeeksStart = new Date(
    currentWeekStart.getTime() - 14 * 24 * 60 * 60 * 1000
  );
  return {
    quarterStart: quarterStart,
    quarterEnd: quarterEnd,
    previousMonthStart: previousMonthStart,
    previousTwoWeeksStart: previousTwoWeeksStart,
    quarterStartKey: formatAdminHistoryDate_(quarterStart, "yyyy-MM-dd"),
    quarterEndKey: formatAdminHistoryDate_(quarterEnd, "yyyy-MM-dd"),
    currentWeekKey: formatAdminHistoryDate_(currentWeekStart, "yyyy-MM-dd"),
    previousWeekKey: formatAdminHistoryDate_(previousWeekStart, "yyyy-MM-dd"),
    previousTwoWeeksKey: formatAdminHistoryDate_(
      previousTwoWeeksStart,
      "yyyy-MM-dd"
    ),
    currentMonthKey: formatAdminHistoryDate_(currentMonthStart, "yyyy-MM"),
    previousMonthKey: formatAdminHistoryDate_(previousMonthStart, "yyyy-MM")
  };
}
function serializeAdminHistoryPeriod_(period) {
  const now = new Date();
  const months = [];
  for (
    let month = period.quarterStart.getMonth();
    month <= Math.min(period.quarterEnd.getMonth(), now.getMonth());
    month++
  ) {
    const date = new Date(period.quarterStart.getFullYear(), month, 1);
    months.push({
      key: formatAdminHistoryDate_(date, "yyyy-MM"),
      label: formatAdminHistoryDate_(date, "yyyy年M月")
    });
  }
  const compareMonths = months.slice();
  if (!compareMonths.some(item => item.key === period.previousMonthKey)) {
    compareMonths.unshift({
      key: period.previousMonthKey,
      label: formatAdminHistoryDate_(period.previousMonthStart, "yyyy年M月")
    });
  }
  const weeks = [];
  let cursor = getMonday_(period.quarterStart);
  if (cursor < period.quarterStart) {
    cursor = new Date(cursor.getTime() + 7 * 24 * 60 * 60 * 1000);
  }
  const currentWeek = getMonday_(now);
  while (cursor <= currentWeek && cursor <= period.quarterEnd) {
    weeks.push({
      key: formatAdminHistoryDate_(cursor, "yyyy-MM-dd"),
      label: formatAdminHistoryDate_(cursor, "M/dの週")
    });
    cursor = new Date(cursor.getTime() + 7 * 24 * 60 * 60 * 1000);
  }
  [0, 1, 2].forEach(offset => {
    const date = new Date(currentWeek.getTime() - offset * 7 * 24 * 60 * 60 * 1000);
    const key = formatAdminHistoryDate_(date, "yyyy-MM-dd");
    if (!weeks.some(item => item.key === key)) {
      weeks.push({ key: key, label: formatAdminHistoryDate_(date, "M/dの週") });
    }
  });
  weeks.sort((a, b) => b.key.localeCompare(a.key));
  return {
    quarterStartKey: period.quarterStartKey,
    quarterEndKey: period.quarterEndKey,
    quarterLabel:
      formatAdminHistoryDate_(period.quarterStart, "yyyy年M月") +
      "〜" +
      formatAdminHistoryDate_(period.quarterEnd, "M月"),
    currentWeekKey: period.currentWeekKey,
    previousWeekKey: period.previousWeekKey,
    previousTwoWeeksKey: period.previousTwoWeeksKey,
    currentMonthKey: period.currentMonthKey,
    previousMonthKey: period.previousMonthKey,
    months: months,
    compareMonths: compareMonths,
    weeks: weeks
  };
}
function summarizeAdminHistoryReports_(reports) {
  const summary = reports.reduce((result, report) => {
    result.taido += report.counts.taido;
    result.sal += report.counts.sal;
    result.study += report.counts.study;
    result.mtg += report.counts.mtg;
    result.future += report.counts.future;
    result.submittedReports++;
    return result;
  }, {
    taido: 0,
    sal: 0,
    study: 0,
    mtg: 0,
    future: 0,
    submittedReports: 0
  });
  summary.salRate = summary.taido > 0
    ? Math.round(summary.sal / summary.taido * 100)
    : 0;
  return summary;
}
function buildAdminHistoryReport_(response, weekKey) {
  const counts = response.items.reduce((result, item) => {
    if (item.type === "今週の帯同") {
      result.taido++;
      if (item.salFlag) result.sal++;
    } else if (item.type === "今週の勉強会") {
      result.study++;
    } else if (item.type === "今週の打合せ") {
      result.mtg++;
    } else if (
      item.type === "来週のパートナーへのアプローチ計画" ||
      item.type === "来週の打診予定"
    ) {
      result.future++;
    }
    return result;
  }, { taido: 0, sal: 0, study: 0, mtg: 0, future: 0 });
  // SMBCの帯同数・SAL数は、週次trackingの数字（来週の打ち手の行の 創出帯同数・創出SAL数）
  if (isSmbcTeam_(response.teamKey)) {
    const smbcCounts = smbcWeeklyCountsFromDetails_(response.items);
    if (smbcCounts) {
      counts.taido = smbcCounts.taido;
      counts.sal = smbcCounts.sal;
    }
  }
  return {
    responseId: response.responseId,
    name: response.name,
    weekKey: weekKey,
    monthKey: formatAdminHistoryDate_(response.weekStart, "yyyy-MM"),
    weekLabel: formatAdminHistoryDate_(response.weekStart, "yyyy年M月d日の週"),
    submittedAtText: formatAdminHistoryDate_(response.submittedAt, "M月d日 HH:mm"),
    counts: counts,
    issues: response.issues,
    items: response.items
  };
}
function findFirstAdminHistoryRow_(sheet, threshold) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return 2;
  let low = 2;
  let high = lastRow;
  let answer = lastRow + 1;
  while (low <= high) {
    const middle = Math.floor((low + high) / 2);
    const submittedAt = asDate_(sheet.getRange(middle, 3).getValue());
    if (!submittedAt || submittedAt.getTime() >= threshold.getTime()) {
      answer = middle;
      high = middle - 1;
    } else {
      low = middle + 1;
    }
  }
  return answer;
}
function formatAdminHistoryDate_(value, pattern) {
  const date = asDate_(value);
  return date
    ? Utilities.formatDate(date, SLACK_AUTOMATION_TIMEZONE, pattern)
    : String(value || "");
}
// =========================================================================
// スライド作成依頼 管理（受付 → ROVO → スライド → Slack）
// =========================================================================
const SLIDE_REQUEST_APP = {
  REQUEST_SPREADSHEET_ID: "1WZ35QAvwoiy8Ffzve6dgUFgegEtjlrXTT1R_yTUNIuI",
  REQUEST_SHEET_NAME: "依頼一覧",
  TEMPLATE_ID: "11ZSwfubqXZSRlGjQco4-KfrpDb5ngxDtJaNMMd2Ib38",
  OUTPUT_FOLDER_ID: "1rlVjtWs2hrZ4uM2GF9OdvMjiSuF0DN5s",
  DEFAULT_SLACK_CHANNEL_ID: "C0BMDQWSXDW",
  ROVO_URL: "https://home.atlassian.com/o/38bcc686-dad1-4440-8627-f8faf1689ab9/people/agent/011901c6-e09b-46b2-b3ce-bc1fcb523cc2?cloudId=fe3df197-8634-4f4a-bf12-7f05fb290df5&rovoChatCloudId=fe3df197-8634-4f4a-bf12-7f05fb290df5",
  STATUSES: ["未着手", "ROVO作成中", "スライド確認待ち", "完了", "差し戻し"]
};
function getSlideRequestAdminData(filters) {
  filters = filters || {};
  const sheet = getSlideRequestSheet_();
  const lastRow = sheet.getLastRow();
  const lastColumn = Math.max(sheet.getLastColumn(), 17);
  const rows = sheet.getRange(1, 1, Math.max(lastRow, 1), lastColumn).getDisplayValues();
  const headerMap = makeHeaderMap_(rows[0] || []);
  const all = rows.slice(1).map(function(row, index) {
    return slideRequestRowToObject_(row, index + 2, headerMap);
  }).filter(function(item) { return item.requestId; });
  const statusFilter = String(filters.status || "").trim();
  const keyword = String(filters.keyword || "").trim().toLowerCase();
  const requests = all.filter(function(item) {
    if (statusFilter && statusFilter !== "すべて" && item.status !== statusFilter) return false;
    if (!keyword) return true;
    return [
      item.requestId, item.requesterName, item.requesterEmail, item.bankName,
      item.area, item.meetingDate
    ].join(" ").toLowerCase().indexOf(keyword) !== -1;
  }).sort(function(a, b) {
    return String(b.requestedAt).localeCompare(String(a.requestedAt), "ja");
  });
  const counts = { total: all.length };
  SLIDE_REQUEST_APP.STATUSES.forEach(function(status) {
    counts[status] = all.filter(function(item) { return item.status === status; }).length;
  });
  const properties = PropertiesService.getScriptProperties();
  return {
    requests: requests,
    counts: counts,
    statuses: SLIDE_REQUEST_APP.STATUSES.slice(),
    rovoUrl: properties.getProperty("ROVO_AGENT_URL") || SLIDE_REQUEST_APP.ROVO_URL,
    outputFolderUrl: "https://drive.google.com/drive/folders/" +
      (properties.getProperty("SLIDE_OUTPUT_FOLDER_ID") || SLIDE_REQUEST_APP.OUTPUT_FOLDER_ID),
    slackReady: Boolean(properties.getProperty("SLACK_BOT_TOKEN")),
    slackChannelId: properties.getProperty("SLACK_CHANNEL_ID") ||
      SLIDE_REQUEST_APP.DEFAULT_SLACK_CHANNEL_ID
  };
}
function getSlideRequestSheet_() {
  const ss = SpreadsheetApp.openById(SLIDE_REQUEST_APP.REQUEST_SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SLIDE_REQUEST_APP.REQUEST_SHEET_NAME);
  if (!sheet) {
    throw new Error("スライド作成依頼のシート「" + SLIDE_REQUEST_APP.REQUEST_SHEET_NAME + "」が見つかりません。");
  }
  return sheet;
}
function makeHeaderMap_(headers) {
  const map = {};
  headers.forEach(function(value, index) {
    const key = String(value || "").trim();
    if (key) map[key] = index;
  });
  return map;
}
function getHeaderValue_(row, map, names) {
  for (let i = 0; i < names.length; i++) {
    if (map[names[i]] !== undefined) return String(row[map[names[i]]] || "");
  }
  return "";
}
function slideRequestRowToObject_(row, rowNumber, map) {
  return {
    rowNumber: rowNumber,
    requestId: getHeaderValue_(row, map, ["依頼ID", "申請ID"]),
    batchId: getHeaderValue_(row, map, ["一括依頼ID", "バッチID"]),
    requestedAt: getHeaderValue_(row, map, ["申請日時", "依頼日時"]),
    requesterName: getHeaderValue_(row, map, ["申請者名", "依頼者名"]),
    requesterEmail: getHeaderValue_(row, map, ["申請者メール", "依頼者メール"]),
    bankName: getHeaderValue_(row, map, ["銀行・支店名", "金融機関・支店名"]),
    area: getHeaderValue_(row, map, ["対象エリア", "エリア"]),
    meetingDate: getHeaderValue_(row, map, ["打合せ日", "打ち合わせ日"]),
    dueDate: getHeaderValue_(row, map, ["希望納期", "納期"]),
    status: getHeaderValue_(row, map, ["ステータス"]) || "未着手",
    adminOwner: getHeaderValue_(row, map, ["営業事務担当", "管理担当"]),
    hasRovoAnswer: Boolean(getHeaderValue_(row, map, ["ROVO回答"])),
    slideUrl: getHeaderValue_(row, map, ["完成スライドURL", "スライドURL"]),
    completedAt: getHeaderValue_(row, map, ["完成日時"]),
    slackSharedAt: getHeaderValue_(row, map, ["Slack共有日時"]),
    updatedAt: getHeaderValue_(row, map, ["更新日時"])
  };
}
function findSlideRequest_(requestId) {
  const sheet = getSlideRequestSheet_();
  const values = sheet.getDataRange().getDisplayValues();
  const headers = values[0] || [];
  const map = makeHeaderMap_(headers);
  for (let i = 1; i < values.length; i++) {
    const item = slideRequestRowToObject_(values[i], i + 1, map);
    if (item.requestId === String(requestId || "").trim()) {
      return { sheet: sheet, headerMap: map, item: item };
    }
  }
  throw new Error("依頼ID「" + requestId + "」が見つかりません。");
}
function updateSlideRequestCells_(found, updates) {
  if (found.headerMap["更新日時"] !== undefined && updates["更新日時"] === undefined) {
    updates["更新日時"] = formatSlideAdminDate_(new Date());
  }
  Object.keys(updates).forEach(function(header) {
    const index = found.headerMap[header];
    if (index !== undefined) {
      found.sheet.getRange(found.item.rowNumber, index + 1).setValue(updates[header]);
    }
  });
}
function getSlideRequestRovoPrompt(requestId) {
  const found = findSlideRequest_(requestId);
  const item = found.item;
  if (!item.bankName) throw new Error("銀行・支店名が未入力です。");
  if (!item.area) throw new Error("対象エリアが未入力です。");
  const payload = {
    mode: "area_strategy_slide",
    request_id: item.requestId,
    bank_name: item.bankName,
    area: item.area,
    meeting_date: normalizeDateForRovo_(item.meetingDate),
    partner_type: inferPartnerType_(item.bankName)
  };
  const prompt = JSON.stringify(payload, null, 2);
  updateSlideRequestCells_(found, {
    "ステータス": "ROVO作成中",
    "営業事務担当": getSlideAdminUser_(),
    "ROVO用指示": prompt
  });
  return { requestId: item.requestId, promptText: prompt };
}
function normalizeDateForRovo_(value) {
  const match = String(value || "").match(/(\d{4})[\/.-](\d{1,2})[\/.-](\d{1,2})/);
  if (!match) return "";
  return match[1] + "-" + String(Number(match[2])).padStart(2, "0") +
    "-" + String(Number(match[3])).padStart(2, "0");
}
function inferPartnerType_(bankName) {
  const text = String(bankName || "");
  if (/信用金庫|信金/.test(text)) return "信用金庫";
  if (/信用組合|信組/.test(text)) return "信用組合";
  if (/銀行/.test(text)) return "地方銀行";
  return "地域金融機関";
}
function getSlideAdminUser_() {
  return Session.getActiveUser().getEmail() ||
    Session.getEffectiveUser().getEmail() || "管理者";
}
function formatSlideAdminDate_(date) {
  return Utilities.formatDate(date, "Asia/Tokyo", "yyyy/MM/dd HH:mm");
}
function parseSlideRovoJson_(value) {
  let text = String(value || "").trim();
  text = text.replace(/^\x60\x60\x60(?:json)?\s*/i, "")
    .replace(/\s*\x60\x60\x60$/i, "").trim();
  const first = text.indexOf("{");
  const last = text.lastIndexOf("}");
  if (first < 0 || last <= first) {
    throw new Error("ROVOが出力したJSONを、省略せず貼り付けてください。");
  }
  try {
    return JSON.parse(text.slice(first, last + 1));
  } catch (error) {
    throw new Error("ROVO回答をJSONとして読み取れません。説明文や欠落がないか確認してください。");
  }
}
function validateSlideRovoData_(data) {
  const missing = [];
  if (!data || typeof data !== "object") return ["JSON全体"];
  if (String(data.schema_version || "") !== "3.1") missing.push("schema_version 3.1");
  if (String(data.mode || "") !== "area_strategy_slide_result") missing.push("mode");
  if (!data.slides) return missing.concat(["slides"]);
  [
    "cover", "industry_characteristics", "reasons", "business_issues",
    "bank_significance", "visit_overview", "effects", "scenarios",
    "monthly_plan", "roles", "kpi_schedule", "next_actions"
  ].forEach(function(key) {
    if (data.slides[key] == null) missing.push("slides." + key);
  });
  if (!Array.isArray(data.slides.scenarios) || data.slides.scenarios.length < 3) {
    missing.push("攻略シナリオ3件");
  }
  const industries = data.slides.industry_characteristics &&
    data.slides.industry_characteristics.industry_top3;
  if (!Array.isArray(industries) || industries.length < 3) {
    missing.push("主要業種TOP3");
  }
  return missing;
}
function validateSlideRequestRovoJson(requestId, rovoJsonText) {
  const found = findSlideRequest_(requestId);
  const data = parseSlideRovoJson_(rovoJsonText);
  const missing = validateSlideRovoData_(data);
  if (missing.length) throw new Error("ROVO回答に不足があります：" + missing.join("、"));
  const warnings = Array.isArray(data.warnings) ? data.warnings.slice() : [];
  if (data.area && normalizeSlideCompare_(data.area) !== normalizeSlideCompare_(found.item.area)) {
    warnings.push("依頼エリア「" + found.item.area + "」とROVO回答「" + data.area + "」が異なります。");
  }
  if (data.bank_name && normalizeSlideCompare_(data.bank_name) !== normalizeSlideCompare_(found.item.bankName)) {
    warnings.push("依頼先「" + found.item.bankName + "」とROVO回答「" + data.bank_name + "」が異なります。");
  }
  return {
    valid: true,
    requestId: requestId,
    schemaVersion: data.schema_version,
    scenarioCount: data.slides.scenarios.length,
    sourceCount: Array.isArray(data.sources) ? data.sources.length : 0,
    warnings: warnings
  };
}
function normalizeSlideCompare_(value) {
  return String(value || "").replace(/\s+/g, "").toLowerCase();
}
function createSlideFromRequest(requestId, rovoJsonText, forceCreate) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const found = findSlideRequest_(requestId);
    if (found.item.slideUrl && !forceCreate) {
      return { requestId: requestId, url: found.item.slideUrl, title: "既存の完成スライド", reused: true };
    }
    const data = parseSlideRovoJson_(rovoJsonText);
    const missing = validateSlideRovoData_(data);
    if (missing.length) throw new Error("ROVO回答に不足があります：" + missing.join("、"));
    const properties = PropertiesService.getScriptProperties();
    const templateId = properties.getProperty("SLIDE_TEMPLATE_ID") ||
      SLIDE_REQUEST_APP.TEMPLATE_ID;
    const outputFolderId = properties.getProperty("SLIDE_OUTPUT_FOLDER_ID") ||
      SLIDE_REQUEST_APP.OUTPUT_FOLDER_ID;
    const title = buildSlideFileTitle_(found.item);
    const copied = DriveApp.getFileById(templateId)
      .makeCopy(title, DriveApp.getFolderById(outputFolderId));
    const presentation = SlidesApp.openById(copied.getId());
    const replacements = buildSlideReplacements_(found.item, data);
    Object.keys(replacements).forEach(function(placeholder) {
      presentation.replaceAllText(placeholder, replacements[placeholder]);
    });
    presentation.saveAndClose();
    const url = "https://docs.google.com/presentation/d/" + copied.getId() + "/edit";
    updateSlideRequestCells_(found, {
      "ステータス": "スライド確認待ち",
      "営業事務担当": getSlideAdminUser_(),
      "ROVO回答": JSON.stringify(data, null, 2),
      "完成スライドURL": url,
      "完成日時": formatSlideAdminDate_(new Date())
    });
    return { requestId: requestId, id: copied.getId(), url: url, title: title, reused: false };
  } finally {
    lock.releaseLock();
  }
}
function buildSlideFileTitle_(item) {
  return "【" + safeSlideFileName_(item.bankName) + "】" +
    safeSlideFileName_(item.area) + "_ディスカッション資料_" +
    Utilities.formatDate(new Date(), "Asia/Tokyo", "yyyyMMdd");
}
function safeSlideFileName_(value) {
  return String(value || "").replace(/[\\/:*?"<>|]/g, " ")
    .replace(/\s+/g, " ").trim();
}
function buildSlideReplacements_(item, data) {
  const slides = data.slides || {};
  const industry = slides.industry_characteristics || {};
  const industries = slideList_(industry.industry_top3);
  const trends = slideList_(industry.regional_trends);
  const issues = slideList_((slides.business_issues || {}).items);
  const scenarios = slideList_(slides.scenarios);
  const bank = slides.bank_significance || {};
  const next = slides.next_actions || {};
  const map = {
    "{{BANK_NAME}}": clipSlideText_(item.bankName || data.bank_name, 70),
    "{{DATE}}": displaySlideDate_(item.meetingDate || data.meeting_date),
    "{{AREA}}": clipSlideText_(item.area || data.area, 40),
    "{{AREA_IMAGE}}": clipSlideText_("画像候補：" + (industry.area_image_query || ""), 90),
    "{{ISSUE_HEADLINE}}": clipSlideText_((slides.business_issues || {}).headline || "", 100),
    "{{BANK_MERITS}}": formatSlideItems_(bank.bank_merits, 3, 280),
    "{{STAFF_DEVELOPMENT}}": formatSlideItems_(slides.effects, 3, 280),
    "{{NEXT_ACTIONS}}": formatSlideNextActions_(next)
  };
  for (let i = 0; i < 3; i++) {
    const no = i + 1;
    const ind = industries[i] || {};
    const issue = issues[i] || {};
    const scenario = scenarios[i] || {};
    map["{{INDUSTRY_" + no + "NAME}}"] = clipSlideText_(ind.name || "", 35);
    map["{{INDUSTRY_" + no + "DETAIL}}"] = clipSlideText_(ind.detail || "", 100);
    map["{{TREND_" + no + "}}"] = clipSlideText_(trends[i] || "", 115);
    map["{{ISSUE_" + no + "TITLE}}"] = clipSlideText_(issue.title || "", 40);
    map["{{ISSUE_" + no + "DETAIL}}"] = clipSlideText_(issue.detail || "", 125);
    map["{{SCENARIO_" + no + "_TITLE}}"] = clipSlideText_(scenario.title || "", 65);
    map["{{SCENARIO_" + no + "_TARGET}}"] = clipSlideText_([
      scenario.industry ? "対象業種：" + scenario.industry : "",
      scenario.target ? "企業像：" + scenario.target : "",
      scenario.issue ? "想定課題：" + scenario.issue : ""
    ].filter(Boolean).join("\n"), 250);
    map["{{SCENARIO_" + no + "_VISIT_PURPOSE}}"] = clipSlideText_(scenario.visit_reason || "", 150);
    map["{{SCENARIO_" + no + "_BANK_MERIT}}"] = clipSlideText_(scenario.bank_merit || "", 150);
    map["{{SCENARIO_" + no + "_TALK}}"] = clipSlideText_(
      scenario.talk_example || scenario.proposal_story || "", 200
    );
    map["{{SCENARIO_" + no + "_GOAL}}"] = clipSlideText_(scenario.first_goal || "", 120);
  }
  return map;
}
function displaySlideDate_(value) {
  const match = String(value || "").match(/(\d{4})[\/.-](\d{1,2})[\/.-](\d{1,2})/);
  return match ? match[1] + "年" + Number(match[2]) + "月" + Number(match[3]) + "日" : String(value || "");
}
function slideList_(value) {
  if (Array.isArray(value)) return value;
  return value == null || value === "" ? [] : [value];
}
function formatSlideItems_(items, limit, maxChars) {
  const text = slideList_(items).slice(0, limit).map(function(item) {
    if (typeof item === "string") return "・" + item;
    return "・" + [item.title, item.detail].filter(Boolean).join("：");
  }).join("\n");
  return clipSlideText_(text, maxChars);
}
function formatSlideNextActions_(data) {
  const lines = [];
  slideList_(data.discussion_points).slice(0, 3).forEach(function(v) { lines.push("相談：" + v); });
  slideList_(data.manager_requests).slice(0, 3).forEach(function(v) { lines.push("依頼：" + v); });
  slideList_(data.actions).slice(0, 3).forEach(function(v) {
    lines.push(typeof v === "string" ? v : [v.owner, v.action, v.deadline].filter(Boolean).join("｜"));
  });
  return clipSlideText_(lines.map(function(v) { return "・" + v; }).join("\n"), 480);
}
function clipSlideText_(value, maxChars) {
  const text = String(value || "").replace(/\r/g, "").trim();
  return text.length <= maxChars ? text : text.slice(0, maxChars - 1).trim() + "…";
}
function updateSlideRequestStatus(requestId, status) {
  if (SLIDE_REQUEST_APP.STATUSES.indexOf(status) === -1) {
    throw new Error("ステータスを確認してください。");
  }
  const found = findSlideRequest_(requestId);
  updateSlideRequestCells_(found, {
    "ステータス": status,
    "営業事務担当": getSlideAdminUser_()
  });
  return { requestId: requestId, status: status };
}
function sendCompletedSlideToSlack(requestId) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const found = findSlideRequest_(requestId);
    const item = found.item;
    if (!item.slideUrl) throw new Error("完成スライドURLがありません。");
    if (item.slackSharedAt) {
      return { requestId: requestId, skipped: true, sharedAt: item.slackSharedAt };
    }
    const message = [
      resolveSlideRequesterMention_(item),
      "エリア攻略ディスカッション資料が完成しました。",
      "・金融機関：" + item.bankName,
      "・対象エリア：" + item.area,
      item.meetingDate ? "・打合せ日：" + item.meetingDate : "",
      "・スライド：" + item.slideUrl
    ].filter(Boolean).join("\n");
    sendSlackMessage_(message);
    const now = formatSlideAdminDate_(new Date());
    updateSlideRequestCells_(found, {
      "ステータス": "完了",
      "Slack共有日時": now,
      "営業事務担当": getSlideAdminUser_()
    });
    return { requestId: requestId, skipped: false, sharedAt: now };
  } finally {
    lock.releaseLock();
  }
}
function resolveSlideRequesterMention_(item) {
  const properties = PropertiesService.getScriptProperties();
  let map = {};
  try { map = JSON.parse(properties.getProperty("SLIDE_REQUEST_SLACK_MAP") || "{}"); }
  catch (error) { map = {}; }
  const email = String(item.requesterEmail || "").trim().toLowerCase();
  const name = String(item.requesterName || "").trim();
  const id = map[email] || map[name] ||
    (email === "natsumi-oshidani@c-fo.com" ? "U05QQ5NR2NL" : "");
  return id ? "<@" + id + ">" : (name ? name + "さん" : "");
}
// =========================================================================
// Slack Bot API（chat:write）自動通知
// =========================================================================

const DEFAULT_SLACK_TARGET_TEAM = "chigin";
const DEFAULT_WEEKLY_REPORT_URL = "https://script.google.com/a/macros/c-fo.com/s/AKfycbxts9-Ar9jU36jFn5urQ7s7u913GZSoxsd8HF1h_qLeh6ULm4YsMzvaPIIJJx1JQRRXHA/exec";
const SLACK_AUTOMATION_TIMEZONE = "Asia/Tokyo";
const DEFAULT_SCENARIO_FOLDER_URL =
  "https://drive.google.com/drive/folders/1ZrXIh50zH_51sQbBsX6ML1EV39AuNTnq?usp=drive_link";

/**
 * 1. 金曜18時：週報案内
 * 週報とともに週末を連れてきた坂本龍馬
 */
function sendWeeklyInputReminder() {
  // ★追加：休止日判定
  if (shouldSkipNotification('案内')) {
    console.log("本日は休止日のため週報案内をスキップしました。");
    return "SKIPPED_HOLIDAY";
  }
  const reportUrl = getWeeklyReportUrl_();
  const weekKey = formatWeekKey_(getMonday_(new Date()));

  const lines = [
    "<!channel>",
    "今週も一週間、まっことお疲れさんじゃった！🍻✨",
    "「月〜金の活動報告」と「今週の振り返り＆来週の打ち手」をサクッと入力して、晴れやかに週末を迎えてつかあさい！",
    "これさえ出せば、今週の仕事は無事に手仕舞いぜよ。",
    "最高のお休みを楽しんで過ごしてや！",
    "",
    "📱 <" + reportUrl + "|週報アプリを開く>"
  ];
  if (smbcAppLinkLine_()) lines.push(smbcAppLinkLine_());   // SMBCチームは SMBC船週報で入力する
  const message = lines.join("\n");

  return sendSlackMessageOnce_(
    message,
    "weekly-input-all-" + weekKey,
    "週報とともに週末を連れてきた坂本龍馬"
  );
}

/**
 * 2. 翌週月曜9時＆18時：未提出者へ督促
 * 9時：週報の提出をうながす坂本龍馬／18時：週報の最終確認に来た坂本龍馬
 */
function sendMondayUnsubmittedReminder() {
  return sendMondayUnsubmittedReminder_(false);
}

function sendMondayEveningUnsubmittedReminder() {
  return sendMondayUnsubmittedReminder_(true);
}

function sendMondayUnsubmittedReminder_(isEvening) {
  // ★追加：休止日チェック
  if (shouldSkipNotification('催促')) {
    console.log("本日は休止日のため、督促通知をスキップしました。");
    return "SKIPPED_HOLIDAY";
  }
  const dashboardData = getDashboardData();
  if (!dashboardData || dashboardData.error) {
    throw new Error(
      "提出状況を取得できないため、誤通知防止のため送信を中止しました。" +
      (dashboardData && dashboardData.error ? " " + dashboardData.error : "")
    );
  }

  const lastWeek = dashboardData.lastWeek || {};
  let unsubmittedMembers = [];
  let hasSmbcMember = false;
  Object.keys(lastWeek).forEach(function(teamKey) {
    const teamData = lastWeek[teamKey];
    if (!teamData || !Array.isArray(teamData.members)) return;
    const teamUnsubmitted = teamData.members.filter(function(member) {
      return !member.weeklyComplete && member.notificationEnabled !== false;
    });
    if (isSmbcTeam_(teamKey) && teamUnsubmitted.length) hasSmbcMember = true;
    unsubmittedMembers = unsubmittedMembers.concat(teamUnsubmitted);
  });

  if (unsubmittedMembers.length === 0) {
    return "SKIPPED_ALL_SUBMITTED";
  }

  const mentionInfo = buildSlackMentionInfo_(unsubmittedMembers);
  if (!mentionInfo.mentionLine) {
    throw new Error("未完了者のSlack IDがメンバー管理シートにないため、送信を中止しました。");
  }

  const reportUrl = getWeeklyReportUrl_();
  const reminderWeekStart = getMonday_(new Date());
  reminderWeekStart.setDate(reminderWeekStart.getDate() - 7);
  const weekKey = formatWeekKey_(reminderWeekStart);

  // 2026-11-06：口調を見直し（責めすぎず、軽すぎず）。18時は「今日中の提出は必須」をはっきり伝える（文頭の【最終のお知らせ】は 2026-11-10 に外した）。
  // 項目名も「今週の振り返り＆来週の打ち手」に。送り主の名前も9時・18時で分ける（下の sendSlackMessageOnce_）
  const messageText = isEvening
    ? "先週の報告が、まだ残っちゅうぜよ。\n今日中の提出は必須じゃき、今日の業務が終わるまでに「月〜金の活動報告」と「今週の振り返り＆来週の打ち手」を仕上げてつかあさい。\n明日に持ち越さんよう、頼んだぜよ！"
    : "先週の報告に、まだ未提出が残っちゅうようです。\n「月〜金の活動報告」と「今週の振り返り＆来週の打ち手」を確かめて、今日の午前中に仕上げてつかあさい。\nみんなの報告がそろってこそ、次の一手が見えてくるぜよ。";

  const message = [
    mentionInfo.mentionLine,
    messageText,
    "📱 <" + reportUrl + "|週報アプリを開く>",
    hasSmbcMember ? smbcAppLinkLine_() : "",
    formatMissingSlackIdNotice_(mentionInfo.missingNames)
  ].filter(Boolean).join("\n");

  const lockKey = (isEvening ? "monday-evening-unsubmitted-" : "monday-unsubmitted-") + "all-" + weekKey;

  // 送り主の名前：9時はやさしめ、18時は最終確認（アイコンは同じ）
  return sendSlackMessageOnce_(
    message,
    lockKey,
    isEvening ? "週報の最終確認に来た坂本龍馬" : "週報の提出をうながす坂本龍馬",
    ":ryoma_saisoku:" // ←Slackに登録した激怒画像の絵文字コードを指定
  );
}

function sendFridayUnsubmittedReminder() {
  return "SKIPPED_DEPRECATED_TRIGGER";
}

function sendScenarioNotification() {
  throw new Error("旧シナリオ共有は廃止しました。スライド作成管理から完成資料を共有してください。");
}

/**
 * 手動再通知（管理者画面用）
 * targetNames（任意）：送る相手の氏名の配列。SMBCのボードで、チェックを付けた人だけに送るときに渡す。
 *   渡さないときは、今までどおり未提出者全員に送る。渡しても、提出済みの人には送らない（送る直前に提出状況を確かめる）。
 */
// 2026-11-10：管理者画面から手で送る催促の送り主（自動の催促＝坂本龍馬と見分けるため）
//   icon は Slack の絵文字（:freee-anime: など）か、画像のURL
const MANUAL_REMINDER_SENDER = {
  username: "JMからの週報リマインド",
  icon: ":freee-anime:"   // Slackに登録済みの freee の動く絵文字
};

// 管理者画面を開いている人の名前（メンバー管理シートにメールがある人だけ。見つからなければ空＝名前は出さない）
function manualReminderSenderName_() {
  try {
    const email = String(Session.getActiveUser().getEmail() || "").trim().toLowerCase();
    if (!email) return "";
    const teams = loadActiveTeamsConfig_();
    let found = "";
    Object.keys(teams).some(function(teamKey) {
      return (teams[teamKey] || []).some(function(member) {
        if (String(member.email || "").trim().toLowerCase() !== email) return false;
        found = String(member.name || "").trim();
        return Boolean(found);
      });
    });
    return found ? found + "さん" : "";
  } catch (error) {
    return "";
  }
}

function sendManualUnsubmittedReminder(teamKey, period, customMessage, targetNames) {
  const normalizedTeam = String(teamKey || "").trim().toLowerCase();
  const normalizedPeriod = period === "last" ? "last" : "current";
  if (!loadActiveTeamsConfig_()[normalizedTeam]) {
    throw new Error("通知対象チームを確認できませんでした。");
  }
  const dashboardData = getDashboardData();
  if (!dashboardData || dashboardData.error) {
    throw new Error(
      "提出状況を取得できないため、誤通知防止のため送信を中止しました。" +
      (dashboardData && dashboardData.error ? " " + dashboardData.error : "")
    );
  }
  const dataGroup = normalizedPeriod === "last"
    ? dashboardData.lastWeek
    : dashboardData.currentWeek;
  const teamData = dataGroup && dataGroup[normalizedTeam];
  if (!teamData || !Array.isArray(teamData.members)) {
    throw new Error("選択中の提出状況を確認できませんでした。");
  }
  let unsubmittedMembers = teamData.members.filter(function(member) {
    return !member.submitted && member.notificationEnabled !== false;
  });
  // 送る相手を選んだときは、その人だけに絞る
  if (Array.isArray(targetNames) && targetNames.length) {
    const picked = {};
    targetNames.forEach(function(name) { picked[String(name || "").trim()] = true; });
    unsubmittedMembers = unsubmittedMembers.filter(function(member) { return picked[member.name]; });
  }
  if (unsubmittedMembers.length === 0) {
    return {
      ok: true,
      skipped: true,
      reason: "ALL_SUBMITTED",
      unsubmittedCount: 0,
      sentCount: 0,
      missingNames: []
    };
  }
  const mentionInfo = buildSlackMentionInfo_(unsubmittedMembers);
  if (!mentionInfo.mentionLine) {
    throw new Error("未提出者のSlack IDが登録されていないため、メンションを送信できません。");
  }
  const weekStart = getMonday_(new Date());
  if (normalizedPeriod === "last") {
    weekStart.setDate(weekStart.getDate() - 7);
  }
  const weekEnd = new Date(weekStart);
  weekEnd.setDate(weekEnd.getDate() + 4);
  const timezone = SLACK_AUTOMATION_TIMEZONE;
  const weekLabel =
    Utilities.formatDate(weekStart, timezone, "M/d") + "〜" +
    Utilities.formatDate(weekEnd, timezone, "M/d");
  const periodLabel = normalizedPeriod === "last" ? "先週分" : "今週分";
  const reportUrl = getWeeklyReportUrl_();
  const smbcMode = isSmbcTeam_(normalizedTeam);
  // 2026-11-10：手動の催促は「JMから」と分かるように、坂本龍馬の口調ではなく普通の言葉に（自動の催促は坂本龍馬のまま）
  const defaultMessage = [
    "週報の未完了が残っています。",
    smbcMode
      ? "「今週の活動」と「今週の振り返り＆来週の打ち手」を確認して、提出を完了してください。"
      : "月〜金の日別報告と「今週の振り返り＆来週の打ち手」を確認して、入力を完了してください。",
    "よろしくお願いします！"
  ].join("\n");
  const editableMessage = String(
    customMessage == null ? defaultMessage : customMessage
  ).trim();

  const message = [
    mentionInfo.mentionLine,
    "【JMより：週報の提出のお願い】",   // 2026-11-10：送った人の名前・対象週は出さない（出すなら periodLabel・weekLabel・manualReminderSenderName_ を足す）
    editableMessage,
    smbcMode && smbcAppLinkLine_() ? smbcAppLinkLine_() : "📱 <" + reportUrl + "|週報アプリを開く>",
    formatMissingSlackIdNotice_(mentionInfo.missingNames)
  ].filter(Boolean).join("\n");

  const properties = PropertiesService.getScriptProperties();
  const throttleKey =
    "SLACK_MANUAL_LAST_" + normalizedTeam + "_" +
    normalizedPeriod + "_" + formatWeekKey_(weekStart);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const lastSentAt = Number(properties.getProperty(throttleKey) || 0);
    if (lastSentAt && Date.now() - lastSentAt < 3 * 60 * 1000) {
      return {
        ok: true,
        skipped: true,
        reason: "RECENTLY_SENT",
        unsubmittedCount: unsubmittedMembers.length,
        sentCount: 0,
        missingNames: mentionInfo.missingNames
      };
    }
    // 送り主は「JMから」（自動の催促＝坂本龍馬と区別する。名前・アイコンは MANUAL_REMINDER_SENDER で変える）
    const slackResult = sendSlackMessage_(
      message,
      MANUAL_REMINDER_SENDER.username,
      MANUAL_REMINDER_SENDER.icon
    );
    properties.setProperty(throttleKey, String(Date.now()));
    return {
      ok: true,
      skipped: false,
      unsubmittedCount: unsubmittedMembers.length,
      sentCount: unsubmittedMembers.length - mentionInfo.missingNames.length,
      missingNames: mentionInfo.missingNames,
      channel: slackResult.channel,
      ts: slackResult.ts
    };
  } finally {
    lock.releaseLock();
  }
}

function sendSlackConnectionTest() {
  return sendSlackMessage_(
    "<@U05QQ5NR2NL> 週報アプリからのSlack自動通知テストです。"
  );
}

function sendSlackTestToMe() {
  return sendSlackConnectionTest();
}

/**
 * 自動通知トリガーを登録する。
 */
function installSlackNotificationTriggers() {
  const handlers = [
    "sendWeeklyInputReminder",
    "sendFridayUnsubmittedReminder",
    "sendMondayUnsubmittedReminder",
    "sendMondayEveningUnsubmittedReminder",
    "sendScenarioNotification",
    "sendMondayRankingNotification" // ←追加
  ];
  ScriptApp.getProjectTriggers().forEach(function(trigger) {
    if (handlers.indexOf(trigger.getHandlerFunction()) !== -1) {
      ScriptApp.deleteTrigger(trigger);
    }
  });
  createWeeklySlackTrigger_("sendWeeklyInputReminder", "FRIDAY", 18, 0);
  createWeeklySlackTrigger_("sendMondayUnsubmittedReminder", "MONDAY", 9, 0);
  createWeeklySlackTrigger_("sendMondayEveningUnsubmittedReminder", "MONDAY", 18, 0);
  createWeeklySlackTrigger_("sendMondayRankingNotification", "MONDAY", 17, 0); // ←追加(月曜17時)

  return "自動通知トリガーを再登録しました（金曜18時案内 / 月曜9時・18時督促 / 月曜17時ランキング）";
}

function checkSlackAutomationSettings() {
  const properties = PropertiesService.getScriptProperties();
  const requiredKeys = ["SLACK_BOT_TOKEN"];
  const missing = requiredKeys.filter(key => !properties.getProperty(key));
  const teamsConfig = loadActiveTeamsConfig_();
  const missingSlackIds = [];
  Object.keys(teamsConfig).forEach(function(teamKey) {
    (teamsConfig[teamKey] || [])
      .filter(member => member.notify !== false && !member.slack_id)
      .forEach(member => missingSlackIds.push(teamKey + "：" + member.name));
  });
  return {
    ready: missing.length === 0,
    missingProperties: missing,
    targetTeams: Object.keys(teamsConfig),
    missingSlackIds: missingSlackIds
  };
}

/**
 * 重複送信防止送信関数
 */
function sendSlackMessageOnce_(message, lockKey, customUsername, customIconEmojiOrUrl, customChannel) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const properties = PropertiesService.getScriptProperties();
    const sentKey = "SLACK_SENT_" + lockKey;
    if (properties.getProperty(sentKey)) {
      return "SKIPPED_DUPLICATE";
    }
    const result = sendSlackMessage_(message, customUsername, customIconEmojiOrUrl, customChannel);
    properties.setProperty(
      sentKey,
      Utilities.formatDate(new Date(), SLACK_AUTOMATION_TIMEZONE, "yyyy-MM-dd HH:mm:ss")
    );
    return result;
  } finally {
    lock.releaseLock();
  }
}

/**
 * Slackへのメッセージ送信メイン関数（名前・アイコン上書き対応）
 */
function sendSlackMessage_(message, customUsername, customIconEmojiOrUrl, customChannel) {
  const properties = PropertiesService.getScriptProperties();
  const token = getRequiredScriptProperty_("SLACK_BOT_TOKEN").trim();
  const targetChannel = customChannel || properties.getProperty("SLACK_CHANNEL_ID") || SLIDE_REQUEST_APP.DEFAULT_SLACK_CHANNEL_ID;

  if (!/^xoxb-/.test(token)) {
    throw new Error("SLACK_BOT_TOKENは xoxb- から始まるBot User OAuth Tokenを設定してください。");
  }

  const payload = {
    channel: targetChannel,
    text: String(message || ""),
    username: customUsername || "坂本龍馬"
  };

  // アイコン画像または絵文字が指定されている場合の処理
  if (customIconEmojiOrUrl) {
    if (customIconEmojiOrUrl.indexOf("http") === 0) {
      payload.icon_url = customIconEmojiOrUrl;
    } else {
      payload.icon_emoji = customIconEmojiOrUrl;
    }
  }

  const response = UrlFetchApp.fetch("https://slack.com/api/chat.postMessage", {
    method: "post",
    contentType: "application/json; charset=utf-8",
    headers: { Authorization: "Bearer " + token },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });

  const responseCode = response.getResponseCode();
  let body = {};
  try { body = JSON.parse(response.getContentText() || "{}"); }
  catch (error) { body = { ok: false, error: response.getContentText() }; }

  if (responseCode < 200 || responseCode >= 300 || !body.ok) {
    throw new Error("Slackへの送信に失敗しました：" + (body.error || ("HTTP " + responseCode)));
  }
  return { ok: true, channel: body.channel, ts: body.ts };
}

function getSlackTargetTeamKey_() {
  const teamKey =
    PropertiesService.getScriptProperties().getProperty("SLACK_TARGET_TEAM") ||
    DEFAULT_SLACK_TARGET_TEAM;
  if (!loadActiveTeamsConfig_()[teamKey]) {
    throw new Error("SLACK_TARGET_TEAMに存在しないチームが設定されています。");
  }
  return teamKey;
}

function buildSlackMentionInfo_(members) {
  const validMembers = (Array.isArray(members) ? members : [])
    .filter(function(member) {
      return member.notificationEnabled !== false;
    });
  return {
    mentionLine: validMembers
      .filter(member => member.slack_id)
      .map(member => "<@" + member.slack_id + ">")
      .join(" "),
    missingNames: validMembers
      .filter(member => !member.slack_id)
      .map(member => member.name)
  };
}

function formatMissingSlackIdNotice_(names) {
  return names && names.length > 0
    ? "※Slack ID未設定のためメンションできない方：" + names.join("、")
    : "";
}

function getWeeklyReportUrl_() {
  return String(
    PropertiesService.getScriptProperties().getProperty("WEEKLY_REPORT_URL") ||
    DEFAULT_WEEKLY_REPORT_URL
  ).trim();
}

function getRequiredScriptProperty_(key) {
  const value = PropertiesService.getScriptProperties().getProperty(key);
  if (!value) {
    throw new Error(
      "スクリプトプロパティ「" + key + "」が設定されていません。"
    );
  }
  return value;
}

function createWeeklySlackTrigger_(handlerFunction, weekdayText, hourValue, minuteValue) {
  const weekday = getScriptWeekday_(weekdayText);
  const hour = Number(hourValue);
  if (!Number.isInteger(hour) || hour < 0 || hour > 23) {
    throw new Error(handlerFunction + "の通知時刻は0～23で設定してください。");
  }
  ScriptApp.newTrigger(handlerFunction)
    .timeBased()
    .onWeekDay(weekday)
    .atHour(hour)
    .nearMinute(Number(minuteValue == null ? 0 : minuteValue))
    .inTimezone(SLACK_AUTOMATION_TIMEZONE)
    .create();
}

function getScriptWeekday_(weekdayText) {
  const weekdays = {
    MONDAY: ScriptApp.WeekDay.MONDAY,
    TUESDAY: ScriptApp.WeekDay.TUESDAY,
    WEDNESDAY: ScriptApp.WeekDay.WEDNESDAY,
    THURSDAY: ScriptApp.WeekDay.THURSDAY,
    FRIDAY: ScriptApp.WeekDay.FRIDAY,
    SATURDAY: ScriptApp.WeekDay.SATURDAY,
    SUNDAY: ScriptApp.WeekDay.SUNDAY
  };
  const key = String(weekdayText || "").trim().toUpperCase();
  if (!weekdays[key]) {
    throw new Error("曜日はMONDAY～SUNDAYの英字で設定してください。");
  }
  return weekdays[key];
}

function formatWeekKey_(date) {
  return Utilities.formatDate(
    date,
    SLACK_AUTOMATION_TIMEZONE,
    "yyyyMMdd"
  );
}

function shortDigest_(text) {
  return Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    text,
    Utilities.Charset.UTF_8
  )
    .slice(0, 8)
    .map(value => ("0" + (value & 0xff).toString(16)).slice(-2))
    .join("");
}

function createUnmatchedReport() {
  const ss = SpreadsheetApp.openById("1ekHa01ymZOHDeGuAHpBSojlpRVPy9_v6P82dwh5-lLk");
  let reportSheet = ss.getSheetByName("SFID調査用");
  if (!reportSheet) {
    reportSheet = ss.insertSheet("SFID調査用");
  }
  reportSheet.clear();

  const data = collectPendingSfActivities_();
  const unlinkedItems = data.excluded.filter(function(item) {
    return item.reasons.indexOf("割り当て先SFIDなし") !== -1;
  });

  const summary = {};
  unlinkedItems.forEach(function(item) {
    if (!summary[item.email]) {
      summary[item.email] = { name: item.name, count: 0 };
    }
    summary[item.email].count++;
  });

  const rows = [["氏名（活動報告側）", "メールアドレス（活動報告側）", "エラー件数", "確認事項"]];
  Object.keys(summary).forEach(function(email) {
    const info = summary[email];
    rows.push([
      info.name,
      email,
      info.count,
      "メンバー管理シートのD列とメールが完全一致するか、P列が空欄でないか確認"
    ]);
  });

  if (rows.length > 1) {
    reportSheet.getRange(1, 1, rows.length, 4).setValues(rows);
  } else {
    reportSheet.getRange(1, 1).setValue("SFIDなしのエラーはありません。");
  }
  console.log("「SFID調査用」シートに出力しました。");
}

/**
 * 休止日設定シートを参照し、指定された通知をスキップすべきか判定する関数
 * @param {string} notifyType '案内' | '催促' | 'ランキング'
 * @return {boolean} スキップする場合は true
 */
function shouldSkipNotification(notifyType) {
  const columnByType = { '案内': 1, '催促': 2, 'ランキング': 3 };
  const col = columnByType[notifyType];
  if (col === undefined) {
    console.error("休止日判定: 不明な通知種別 " + notifyType);
    return false;
  }
  try {
    const ss = (typeof SPREADSHEET_ID !== 'undefined')
      ? SpreadsheetApp.openById(SPREADSHEET_ID)
      : SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) return false;

    const sheet = ss.getSheetByName('休止日設定');
    if (!sheet || sheet.getLastRow() <= 1) return false;

    const timezone = (typeof SLACK_AUTOMATION_TIMEZONE !== 'undefined') ? SLACK_AUTOMATION_TIMEZONE : 'Asia/Tokyo';
    const todayStr = Utilities.formatDate(new Date(), timezone, 'yyyy/MM/dd');
    const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 4).getValues();

    return data.some(function(row) {
      const d = asDate_(row[0]);
      if (!d) return false;
      const dateStr = Utilities.formatDate(d, timezone, 'yyyy/MM/dd');
      return dateStr === todayStr && toBoolean_(row[col]);
    });
  } catch (e) {
    console.error("休止日判定エラー: " + e.message);
    return false;
  }
}

// ランキングでSMBCの人が載ったときに、番付の下に付ける注記（2026-11-04）
const SMBC_RANKING_NOTE = "※SMBCチームの帯同toSALは、「合意件数」で算出しています。";   // 2026-11-17：合意件数だけに変更

/**
 * 月曜17時に前週の帯同toSALランキングを発表する（★独自SAL集計版）
 */
function sendMondayRankingNotification() {
  // 休止日判定
  if (shouldSkipNotification('ランキング')) {
    console.log("本日は休止日のためランキング通知をスキップしました。");
    return "SKIPPED_HOLIDAY";
  }

  const dashboardData = getDashboardData();
  if (!dashboardData || dashboardData.error) {
    throw new Error("データ取得エラー：" + (dashboardData ? dashboardData.error : ""));
  }

  const lastWeekData = dashboardData.lastWeek || {};
  let allMembers = [];
  const teamNameMap = {
    chigin: "地銀", otsuka: "大塚商会", shinki: "新規",
    konica: "コニカ", mizuho: "みずほ", smbc: "SMBC", fbj: "FBJ"
  };

  Object.keys(lastWeekData).forEach(function(teamKey) {
    const team = lastWeekData[teamKey];
    const displayTeamName = teamNameMap[teamKey] || teamKey;

    (team.members || []).forEach(function(member) {
      // ★ランキング独自の集計ロジック（日程調整中もSALとしてカウントする。SMBCは週次trackingの合意件数）
      const rankingCounts = rankingCountsOfMember_(teamKey, member);
      const taidoCount = rankingCounts.taido;
      const rankingSalCount = rankingCounts.sal;

      const rankingSalRate = taidoCount > 0 ? Math.round(rankingSalCount / taidoCount * 100) : 0;

      if (rankingSalCount > 0) {
        allMembers.push({
          name: member.name,
          slackId: member.slack_id,
          teamName: displayTeamName,
          isSmbc: isSmbcTeam_(teamKey),
          salCount: rankingSalCount,
          taidoCount: taidoCount,
          salRate: rankingSalRate
        });
      }
    });
  });

  // ランキングソート: 1. SAL件数(降順) → 2. SAL率(降順) → 3. 帯同数(降順)
  allMembers.sort(function(a, b) {
    if (b.salCount !== a.salCount) return b.salCount - a.salCount;
    if (b.salRate !== a.salRate) return b.salRate - a.salRate;
    return b.taidoCount - a.taidoCount;
  });

  // 「3人」ではなく「3位まで」のメンバーを抽出する
  let topMembers = [];
  let currentRank = 1;
  let prevScore = "";
  for (let i = 0; i < allMembers.length; i++) {
    const m = allMembers[i];
    const score = m.salCount + "_" + m.salRate + "_" + m.taidoCount;

    if (i === 0) {
      prevScore = score;
    } else if (score !== prevScore) {
      currentRank++; // 前の人とスコアが違えば順位を下げる
      prevScore = score;
    }

    if (currentRank > 3) {
      break; // 4位以下になったら終了
    }

    m.rankIndex = currentRank - 1; // 0=1位, 1=2位, 2=3位
    topMembers.push(m);
  }

  if (topMembers.length === 0) {
    console.log("先週の帯同toSAL対象者が0件のためスキップしました。");
    return "SKIPPED_NO_RANKING_DATA";
  }

  // メッセージの組み立て
  const medals = ["🥇 _第1位_", "🥈 _第2位_", "🥉 _第3位_"];
  let rankingTextLines = [];
  topMembers.forEach(function(m) {
    const mention = m.slackId ? "<@" + m.slackId + ">" : m.name;
    const isTie = topMembers.filter(function(x) { return x.rankIndex === m.rankIndex; }).length > 1;

    let rankLabel = medals[m.rankIndex];
    if (isTie) {
      rankLabel += "（同率）";
    }

    rankingTextLines.push(rankLabel + "：" + mention + " さん（" + m.teamName + "）");
    rankingTextLines.push("・帯同toSAL：*" + m.salCount + "件*");
    rankingTextLines.push("・帯同数：" + m.taidoCount + "件 （SAL転換率：" + m.salRate + "％）");
    rankingTextLines.push("");
  });

  const top1Mentions = topMembers
    .filter(function(m) { return m.rankIndex === 0; })
    .map(function(m) { return m.slackId ? "<@" + m.slackId + ">" : m.name; })
    .join(" さん、");

  const message = [
    "<!subteam^S091WT2FM45> <!subteam^S09E0Q9PQ78> <!subteam^S09BLKXB7F1> <!subteam^S0AF53MUJT1> <!subteam^S08AQT0QF0E> <!subteam^S09E4P4SQBE>",
    "",
    "先週も一週間、あっぱれな手柄を立てた猛者たちの番付を発表するぜよ！🏆✨",
    "",
    "👑 先週の帯同toSAL 功名者番付 👑",
    "",
    // SMBCの人が載ったときだけ、番付の下に注記を付ける
    rankingTextLines.join("\n").trim() +
      (topMembers.some(function(m) { return m.isSmbc; }) ? "\n\n" + SMBC_RANKING_NOTE : ""),
    "",
    "成果を上げた者、現場で汗を流した者、みんなぁの毎日の挑戦がこの船を前に進めているぜよ！",
    "先週の健闘を称え、今週も勢いよく進むために、スタンプでガツンと称えてつかあさい👍",
    "",
    "1位の " + top1Mentions + " さん、先週のSAL創出で意識した点や工夫があれば、",
    "ぜひスレッドでみんなぁにあえ共してやってつかあさい！"
  ].join("\n");

  const weekKey = formatWeekKey_(getMonday_(new Date()));
  const lockKey = "monday-ranking-" + weekKey;
  const properties = PropertiesService.getScriptProperties();
  const rankingChannelId = properties.getProperty("SLACK_RANKING_CHANNEL_ID") || properties.getProperty("SLACK_CHANNEL_ID");

  return sendSlackMessageOnce_(
    message,
    lockKey,
    "功名者の戦果を称える坂本龍馬",
    ":ryoma_rankingu:",
    rankingChannelId
  );
}

/**
 * ★テスト送信：押谷さん（U05QQ5NR2NL）のSlack DMに直接ランキングを送信
 */
function testSendMondayRankingToMe() {
  // 押谷さんのSlackメンバーID
  const targetSlackId = "U05QQ5NR2NL";

  const dashboardData = getDashboardData();
  const lastWeekData = (dashboardData && dashboardData.lastWeek) || {};
  let allMembers = [];
  const teamNameMap = {
    chigin: "地銀", otsuka: "大塚商会", shinki: "新規",
    konica: "コニカ", mizuho: "みずほ", smbc: "SMBC", fbj: "FBJ"
  };

  Object.keys(lastWeekData).forEach(function(teamKey) {
    const team = lastWeekData[teamKey];
    const displayTeamName = teamNameMap[teamKey] || teamKey;

    (team.members || []).forEach(function(member) {
      const rankingCounts = rankingCountsOfMember_(teamKey, member);   // SMBCは週次trackingの合意件数
      const taidoCount = rankingCounts.taido;
      const rankingSalCount = rankingCounts.sal;

      const rankingSalRate = taidoCount > 0 ? Math.round(rankingSalCount / taidoCount * 100) : 0;

      if (rankingSalCount > 0) {
        allMembers.push({
          name: member.name,
          slackId: member.slack_id,
          teamName: displayTeamName,
          isSmbc: isSmbcTeam_(teamKey),
          salCount: rankingSalCount,
          taidoCount: taidoCount,
          salRate: rankingSalRate
        });
      }
    });
  });

  allMembers.sort(function(a, b) {
    if (b.salCount !== a.salCount) return b.salCount - a.salCount;
    if (b.salRate !== a.salRate) return b.salRate - a.salRate;
    return b.taidoCount - a.taidoCount;
  });

  const top3 = allMembers.slice(0, 3);
  if (top3.length === 0) {
    return sendSlackMessage_(
      "【テスト】先週の帯同toSAL獲得者が0件でした。（※直近の週報データに対象の帯同SALが未入力、またはQ跨ぎのためデータがありません）",
      "功名者の戦果を称える坂本龍馬",
      ":ryoma_rankingu:",
      targetSlackId
    );
  }

  const medals = ["🥇 _第1位_", "🥈 _第2位_", "🥉 _第3位_"];
  let rankingTextLines = [];
  top3.forEach(function(m, i) {
    const mention = m.slackId ? "<@" + m.slackId + ">" : m.name;
    rankingTextLines.push(medals[i] + "：" + mention + " さん（" + m.teamName + "）");
    rankingTextLines.push("・帯同toSAL：*" + m.salCount + "件*");
    rankingTextLines.push("・帯同数：" + m.taidoCount + "件 （SAL転換率：" + m.salRate + "％）");
    rankingTextLines.push("");
  });

  const top1Mention = top3[0].slackId ? "<@" + top3[0].slackId + ">" : top3[0].name;
  const message = [
    "<@" + targetSlackId + "> 【テスト送信（DM）】",
    "",
    "先週も一週間、あっぱれな手柄を立てた猛者たちの番付を発表するぜよ！🏆✨",
    "",
    "👑 先週の帯同toSAL 功名者番付 👑",
    "",
    // SMBCの人が載ったときだけ、番付の下に注記を付ける
    rankingTextLines.join("\n").trim() +
      (top3.some(function(m) { return m.isSmbc; }) ? "\n\n" + SMBC_RANKING_NOTE : ""),
    "",
    "成果を上げた者、現場で汗を流した者、みんなぁの毎日の挑戦がこの船を前に進めているぜよ！",
    "先週の健闘を称え、今週も勢いよく進むために、スタンプでガツンと称えてつかあさい👍",
    "",
    "1位の " + top1Mention + " さん、先週のSAL創出で意識した点や工夫があれば、",
    "ぜひスレッドでみんなぁにあえ共してやってつかあさい！"
  ].join("\n");

  return sendSlackMessage_(
    message,
    "功名者の戦果を称える坂本龍馬",
    ":ryoma_rankingu:",
    targetSlackId
  );
}


// =========================================================================
// ■ SMBC連携（以前は別ファイル smbc_連携.gs。ファイルを減らすため、コード.gs の最後にまとめた）
// =========================================================================
// SMBCチームは「SMBC船週報」アプリで入力し、データはアプリ用スプシの「活動報告データ_smbc」に保存される。
// このシートは週報アプリの「活動報告データ_v2」と同じ51列（同じ見出し・同じ並び）＋ SMBCだけの52列目「創出合意数」。
// 管理者アプリでは、52列目を使って 創出SAL数 を「合意＋SAL」に直してから、先頭51列だけを v2 の行の後ろにつなげて読む
// （ダッシュボード・履歴・SF一括インポート・ランキング）。なので、ほかのファイルは今までどおりでよい。
//
// SMBCだけ違うところ
//   ・日次報告はない。提出完了＝「来週の打ち手」の行がある（2026-11-06 から、SMBC船週報は「今週の振り返り＆来週の打ち手」1つで保存できる）
//   ・帯同数・SAL数は、「来週の打ち手」の行の 創出帯同数・創出SAL数（週次trackingの数字。SAL＝合意件数＋SAL件数）を使う
//     ※ 2026-11-04 から、SMBC船週報は 創出SAL数＝SAL件数だけ、創出合意数（52列目）＝合意件数 で保存する。
//       ここで読むときに「創出SAL数＋創出合意数」に直すので、管理者アプリのSAL数の意味は今までと同じ（合意＋SAL）。
//       それより前の行は 創出合意数 が空で、創出SAL数 がもともと合意＋SAL なので、そのまま使う。
//   ・予定名はタグだけ（【帯同】【勉強会】【打ち合わせ】、管理職面談は【打ち合わせ】【管理職面談】）。顧客名は入っていない
//     管理職面談も活動区分は「今週の打合せ」なので、SF一括インポートでは打合せとして出る
//   ・SAL進捗ステータスはないので、全チームのSAL進捗（channelSal）には入れない
//
// 前提：このスクリプトを実行するアカウント（管理者アプリのオーナー）が、SMBCのアプリ用スプシを閲覧できること。
// 設定・読み取りの確認は checkSmbcIntegration をエディタで実行する。
// =========================================================================

var SMBC_FUNE_LINK = {   // var にしているのは、同じ定義が2回読み込まれてもエラーにしないため
  SPREADSHEET_ID: "1E8Q4YyDaojsjcEHnM0NvKLfxOO5jo5Eq0f7tuQjpyO0",   // SMBC船週報のアプリ用スプシ
  SHEET_NAME: "活動報告データ_smbc",
  TEAM_KEY: "smbc",
  WIDTH: 51,                            // v2 と同じ列数。管理者アプリにはこの幅で渡す
  CREATED_SAL_HEADER: "創出SAL数",
  CREATED_AGREE_HEADER: "創出合意数",   // SMBCだけの52列目（2026-11-04〜）
  URL_PROPERTY: "SMBC_WEEKLY_APP_URL"   // スクリプトプロパティ：SMBC船週報のURL（Slackの案内・督促に出す。未設定なら出さない）
};

function isSmbcTeam_(teamKey) {
  return String(teamKey || "").trim().toLowerCase() === SMBC_FUNE_LINK.TEAM_KEY;
}

function openSmbcActivitySheet_() {
  let sheet = null;
  try {
    sheet = SpreadsheetApp.openById(SMBC_FUNE_LINK.SPREADSHEET_ID).getSheetByName(SMBC_FUNE_LINK.SHEET_NAME);
  } catch (error) {
    throw new Error("SMBC船週報のスプシを開けません（管理者アプリのオーナーに閲覧権限があるか確認）：" + error.message);
  }
  if (!sheet) throw new Error("SMBC船週報のスプシに「" + SMBC_FUNE_LINK.SHEET_NAME + "」が見つかりません。");
  return sheet;
}

// 見出しから 創出SAL数・創出合意数 の列（0始まり）を探す。創出合意数の列がまだなければ -1
function smbcCreatedColumns_(headers) {
  const find = function(label) {
    for (let i = 0; i < headers.length; i++) {
      if (String(headers[i] || "").trim() === label) return i;
    }
    return -1;
  };
  return { sal: find(SMBC_FUNE_LINK.CREATED_SAL_HEADER), agree: find(SMBC_FUNE_LINK.CREATED_AGREE_HEADER) };
}

// 1行を v2 と同じ51列にする。創出合意数が入っている行（2026-11-04〜）は、創出SAL数を「SAL＋合意」に直す
function toV2CompatibleSmbcRow_(row, cols) {
  const out = row.slice(0, SMBC_FUNE_LINK.WIDTH);
  // 2026-11-17：ランキング用に「合意件数」だけを別に持っておく（列ではなく行のおまけ。画面の「その他の項目」には出ない）
  if (cols.agree >= 0) {
    const agreeRaw = row[cols.agree];
    out.smbcAgree = (agreeRaw === "" || agreeRaw === null || agreeRaw === undefined || !isFinite(Number(agreeRaw))) ? null : Number(agreeRaw);
  }
  if (cols.sal >= 0 && cols.sal < SMBC_FUNE_LINK.WIDTH && cols.agree >= 0) {
    const agree = row[cols.agree];
    if (agree !== "" && agree !== null && agree !== undefined) {
      const salNumber = Number(row[cols.sal]);
      const agreeNumber = Number(agree);
      if (isFinite(salNumber) && isFinite(agreeNumber)) out[cols.sal] = salNumber + agreeNumber;
    }
  }
  return out;
}

/**
 * 活動報告データ_smbc の行（v2 と同じ51列、getValues。創出SAL数は合意＋SAL）。
 * since を渡すと、その日以降の行だけ返す（dateIndex：2＝回答日時、3＝報告対象週開始日）。
 * 読めないときは止める（提出状況を誤って「未提出」と判定して通知しないため）。
 */
function readSmbcActivityValues_(since, dateIndex) {
  const sheet = openSmbcActivitySheet_();
  if (sheet.getLastRow() < 2) return [];
  const width = Math.max(sheet.getLastColumn(), SMBC_FUNE_LINK.WIDTH);
  const values = sheet.getRange(1, 1, sheet.getLastRow(), width).getValues();
  const cols = smbcCreatedColumns_(values[0]);
  const rows = values.slice(1).map(function(row) { return toV2CompatibleSmbcRow_(row, cols); });
  if (!since) return rows;
  const sinceTime = since.getTime();
  const index = dateIndex === undefined ? 2 : dateIndex;
  return rows.filter(function(row) {
    const date = asDate_(row[index]);
    return date && date.getTime() >= sinceTime;
  });
}

/**
 * SF一括インポート用：見出しと表示値（v2 と同じく getDisplayValues。v2 と同じ51列にそろえる）。
 */
function readSmbcActivityDisplayTable_() {
  const sheet = openSmbcActivitySheet_();
  const width = Math.max(sheet.getLastColumn(), SMBC_FUNE_LINK.WIDTH);
  const values = sheet.getRange(1, 1, Math.max(sheet.getLastRow(), 1), width).getDisplayValues();
  const allHeaders = values[0];
  const cols = smbcCreatedColumns_(allHeaders);
  const rows = values.slice(1).map(function(row) {
    return toV2CompatibleSmbcRow_(row, cols).map(function(value) { return String(value); });
  });
  return { headers: allHeaders.slice(0, SMBC_FUNE_LINK.WIDTH), rows: rows };
}

// 「来週の打ち手」の行の 創出帯同数・創出SAL数（空欄は null）
function smbcCreatedNumber_(value) {
  if (value === "" || value === null || value === undefined) return null;
  const number = Number(value);
  return isFinite(number) ? number : null;
}

// SMBCの人の週の帯同数・SAL数。「来週の打ち手」の行に数字があればそれを使う（なければ null）
// createdSal は readSmbcActivityValues_ で「合意＋SAL」に直してある
function smbcWeeklyCountsFromDetails_(details) {
  const action = (details || []).filter(function(detail) {
    return detail.type === "来週の打ち手" && detail.createdTaido !== null && detail.createdTaido !== undefined;
  })[0];
  if (!action) return null;
  return {
    taido: action.createdTaido,
    sal: action.createdSal === null || action.createdSal === undefined ? 0 : action.createdSal,
    agree: action.createdAgree === null || action.createdAgree === undefined ? 0 : action.createdAgree   // 2026-11-17：合意件数だけ（ランキング用）
  };
}

// ランキング用の帯同数・SAL数。SMBCは週次trackingの数字、ほかのチームはSAL進捗ステータス（日程調整済み・調整中）で数える
// 2026-11-17：SMBCの帯同toSALは「合意件数」だけにした（以前は合意件数＋SAL件数で、帯同数より多くなることがあった）
function rankingCountsOfMember_(teamKey, member) {
  if (isSmbcTeam_(teamKey)) {
    const metrics = member.metrics || {};
    return { taido: Number(metrics.taidoCount) || 0, sal: Number(metrics.smbcAgreeCount) || 0 };
  }
  let taido = 0;
  let sal = 0;
  (member.details || []).forEach(function(detail) {
    if (detail.type === "今週の帯同") {
      taido++;
      if (detail.salStatus === "AE商談の日程調整済み" || detail.salStatus === "AE商談の日程調整中") sal++;
    }
  });
  return { taido: taido, sal: sal };
}

// Slack の案内・督促に足す1行（URL が未設定なら空）
function smbcAppLinkLine_() {
  const url = String(PropertiesService.getScriptProperties().getProperty(SMBC_FUNE_LINK.URL_PROPERTY) || "").trim();
  return url ? "📱 <" + url + "|SMBC船週報を開く>" : "";   // 2026-11-10：「SMBCチームは」を外して、週報アプリの行とそろえた
}

/**
 * 【確認用】エディタで実行 → ログに結果が出る。SMBC船週報のシートを読めるか・見出しが v2 と同じかを確かめる。
 */
function checkSmbcIntegration() {
  const lines = [];
  const ok = function(cond, label, detail) { lines.push((cond ? "OK   " : "NG   ") + label + (detail ? " … " + detail : "")); };
  try {
    const smbc = openSmbcActivitySheet_();
    const width = Math.max(smbc.getLastColumn(), SMBC_FUNE_LINK.WIDTH);
    const smbcHeaders = smbc.getRange(1, 1, 1, width).getDisplayValues()[0];
    ok(true, SMBC_FUNE_LINK.SHEET_NAME, (smbc.getLastRow() - 1) + "行");
    const v2 = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName("活動報告データ_v2");
    const v2Headers = v2.getRange(1, 1, 1, SMBC_FUNE_LINK.WIDTH).getDisplayValues()[0];
    const diff = [];
    for (let i = 0; i < SMBC_FUNE_LINK.WIDTH; i++) {
      if (String(v2Headers[i]).trim() !== String(smbcHeaders[i]).trim()) diff.push((i + 1) + "列目「" + v2Headers[i] + "」⇔「" + smbcHeaders[i] + "」");
    }
    ok(diff.length === 0, "先頭" + SMBC_FUNE_LINK.WIDTH + "列の見出しが活動報告データ_v2と同じ", diff.join("、"));
    const cols = smbcCreatedColumns_(smbcHeaders);
    ok(cols.sal >= 0, "「" + SMBC_FUNE_LINK.CREATED_SAL_HEADER + "」の列", cols.sal >= 0 ? (cols.sal + 1) + "列目" : "見つかりません");
    lines.push((cols.agree >= 0 ? "OK   " : "注意 ") + "「" + SMBC_FUNE_LINK.CREATED_AGREE_HEADER + "」の列 … " +
      (cols.agree >= 0 ? (cols.agree + 1) + "列目（創出SAL数に足して、合意＋SALとして読む）" : "まだありません（SMBC船週報を新しいバージョンにすると増える）"));
  } catch (error) {
    ok(false, "SMBC船週報のシートを読む", error.message);
  }
  try {
    const members = loadActiveTeamsConfig_()[SMBC_FUNE_LINK.TEAM_KEY] || [];
    ok(members.length > 0, "メンバー管理のSMBC（集計対象）", members.length + "人");
  } catch (error) {
    ok(false, "メンバー管理を読む", error.message);
  }
  ok(Boolean(smbcAppLinkLine_()), "スクリプトプロパティ " + SMBC_FUNE_LINK.URL_PROPERTY, smbcAppLinkLine_() ? "設定済み" : "未設定（Slackの案内にSMBC船週報のURLが出ない）");
  const text = lines.join("\n");
  console.log(text);
  return text;
}

/**
 * 【診断・手動強制エクスポート】
 * GASエディタでこの関数を選択して「実行」ボタンを押してください。
 */
function debugAndForceRunSfExport() {
  console.log("=== 1. 現在のステータス診断 ===");
  const status = getSfActivityExportStatus();
  console.log("・出力可能件数 (pendingCount): " + status.pendingCount + " 件");
  console.log("・除外件数 (excludedCount): " + status.excludedCount + " 件");
  console.log("・除外理由の内訳: " + JSON.stringify(status.reasonCounts));
  console.log("・初期設定が必要か (setupRequired): " + status.setupRequired);
  console.log("・メッセージ: " + status.message);
  if (status.pendingCount === 0) {
    console.log("⚠️ 出力対象（eligible）が0件のため、ファイル作成が行われませんでした。");
    console.log("※「SFID調査用」シートを作成して除外理由を確認します...");
    createUnmatchedReport();
    return;
  }
  console.log("=== 2. エクスポート実行 ===");
  // false = 本番モード（スプシ作成 + 履歴書き込み + Slack通知）
  const result = createSfActivityImportFile_(false);
  console.log("実行結果: " + JSON.stringify(result));
  if (result.ok) {
    console.log("🎉 ファイル作成成功！ URL: " + result.fileUrl);
    console.log("Slack通知ステータス: " + JSON.stringify(result.slackNotification));
  } else {
    console.log("❌ 作成失敗。エラーコード: " + result.code);
  }
}
