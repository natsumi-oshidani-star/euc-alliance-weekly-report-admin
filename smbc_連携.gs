// =========================================================================
// ファイル: smbc_連携.gs（管理者アプリに新しく追加するファイル）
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
  return { taido: action.createdTaido, sal: action.createdSal === null || action.createdSal === undefined ? 0 : action.createdSal };
}

// ランキング用の帯同数・SAL数。SMBCは週次trackingの数字、ほかのチームはSAL進捗ステータス（日程調整済み・調整中）で数える
function rankingCountsOfMember_(teamKey, member) {
  if (isSmbcTeam_(teamKey)) {
    const metrics = member.metrics || {};
    return { taido: Number(metrics.taidoCount) || 0, sal: Number(metrics.salCount) || 0 };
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
  return url ? "📱 SMBCチームは <" + url + "|SMBC船週報を開く>" : "";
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
