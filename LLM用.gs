// =========================================================================
// ■ 週報レポート自動配信：①集計と「LLM連携」シートへの書き出し
// =========================================================================
// 週報データ（活動報告データ_v2＋SMBC船週報）から、対象週の数字・SAL・停滞案件・振り返りをコードで確定し、
// LLM_LINK.OUTPUT_SPREADSHEET_ID のスプレッドシートの「LLM連携」シートに書き出す。要約プロンプト（担当A）はこのシートを入力にする。
//
// 列：週開始日 / 週終了日 / チーム / 区分 / メンバー / 項目 / 値 / 本文
// 区分：定義 / 指標 / SAL不成立理由 / SAL不成立理由(詳細) / 提案プロダクト / 勉強会 / 停滞案件 / 振り返り・打ち手
//
// 前提：コード.gs 側の既存関数・定数を使う（同じGASプロジェクトに置くこと）
//   SPREADSHEET_ID, SLACK_AUTOMATION_TIMEZONE, CHANNEL_SAL_STALE_ALERT_DAYS,
//   loadActiveTeamsConfig_, buildActiveMemberLookup_, isActiveAggregateMember_,
//   readSmbcActivityValues_, smbcCreatedNumber_, isSmbcTeam_, isExcludedActivityTitle_,
//   cleanSfExportSubject_, asDate_, getMonday_
//
// 使い方（エディタで実行）
//   buildLlmRenkeiSheetForLastWeek()    … 先週分を書き出す（火曜の配信で使う想定）
//   buildLlmRenkeiSheetForCurrentWeek() … 今週分を書き出す（途中経過の確認用）
//   buildLlmRenkeiSheet("2026/11/02")   … 任意の週（その週のどの日でもよい）
//   getLlmRenkeiTsvByTeam()             … 書き出したシートを、チームごとのタブ区切りテキストにして返す（LLMに渡す用）
// =========================================================================

var LLM_LINK = {
  SHEET_NAME: "LLM連携",
  SOURCE_SHEET_NAME: "活動報告データ_v2",
  // 「LLM連携」シートの書き出し先（読み込み元の入力アプリのスプシ SPREADSHEET_ID とは別）
  OUTPUT_SPREADSHEET_ID: "1GVxoSixA20sE6dMfQ3q906o5MzPsFv4-bR1LKmfr4OM",
  HEADERS: ["週開始日", "週終了日", "チーム", "区分", "メンバー", "項目", "値", "本文"],
  OVERALL_LABEL: "全体",
  MAX_TEXT_CHARS: 4000,   // 1セルの本文の上限（超えたら末尾を「…」で切る）
  STATUS_CONFIRMED: "AE商談の日程調整済み",
  STATUS_ADJUSTING: "AE商談の日程調整中"
};

// ---- 入口 ----------------------------------------------------------------
function buildLlmRenkeiSheetForLastWeek() {
  const monday = getMonday_(new Date());
  monday.setDate(monday.getDate() - 7);
  return buildLlmRenkeiSheet(monday);
}

function buildLlmRenkeiSheetForCurrentWeek() {
  return buildLlmRenkeiSheet(getMonday_(new Date()));
}

/**
 * 対象週のデータを集計して「LLM連携」シートに書き出す（シートは毎回作り直す）。
 * @param {Date|string} weekInput 対象週のどこかの日（省略時は先週）
 */
function buildLlmRenkeiSheet(weekInput) {
  const weekStart = weekInput ? getMonday_(weekInput) : (function() {
    const m = getMonday_(new Date());
    m.setDate(m.getDate() - 7);
    return m;
  })();
  if (!weekStart) throw new Error("対象週を読み取れませんでした。");
  const weekEnd = new Date(weekStart);
  weekEnd.setDate(weekEnd.getDate() + 4);   // 金曜日
  const weekStartText = llmFormatDate_(weekStart, "yyyy/MM/dd");
  const weekEndText = llmFormatDate_(weekEnd, "yyyy/MM/dd");

  const source = llmLoadSource_(weekStart);
  const teamsConfig = loadActiveTeamsConfig_();
  const teamKeys = Object.keys(teamsConfig);
  const lookup = buildActiveMemberLookup_(teamsConfig);

  const allRecs = source.rows.map(function(row, i) { return llmToRec_(row, source.idx, i); });
  const weekRecsByTeam = llmPickLatestResponses_(allRecs, weekStart.getTime(), lookup);
  const staleByTeam = llmFindStaleItems_(allRecs, lookup);

  const stats = {};
  teamKeys.forEach(function(teamKey) {
    stats[teamKey] = llmComputeTeam_(
      teamKey,
      weekRecsByTeam[teamKey] || [],
      (teamsConfig[teamKey] || []).length,
      staleByTeam[teamKey] || []
    );
  });
  const overall = llmComputeOverall_(teamKeys.map(function(k) { return stats[k]; }));

  const out = [];
  const emit = function(team, category, member, item, value, text) {
    out.push([
      weekStartText, weekEndText, team, category,
      member || "", item || "",
      value === undefined ? "" : value,
      llmClip_(text || "")
    ]);
  };

  llmEmitTeam_(emit, LLM_LINK.OVERALL_LABEL, overall, true);
  teamKeys.forEach(function(teamKey) { llmEmitTeam_(emit, teamKey, stats[teamKey], false); });
  if (source.smbcNote) emit(LLM_LINK.OVERALL_LABEL, "定義", "", "注意", "", source.smbcNote);

  llmWriteSheet_(out);
  const summary = {
    weekStart: weekStartText,
    rowCount: out.length,
    teams: teamKeys,
    note: source.smbcNote || ""
  };
  console.log(JSON.stringify(summary));
  return summary;
}

// ---- 読み込み ------------------------------------------------------------
function llmLoadSource_(weekStart) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(LLM_LINK.SOURCE_SHEET_NAME);
  if (!sheet) throw new Error("「" + LLM_LINK.SOURCE_SHEET_NAME + "」シートが見つかりません。");
  const width = Math.max(51, sheet.getLastColumn());   // 52列目以降（管理職の参加・RMなど）も読む
  const headers = sheet.getRange(1, 1, 1, width).getDisplayValues()[0];
  const idx = {};
  headers.forEach(function(header, i) {
    const key = String(header || "").trim();
    if (key && idx[key] === undefined) idx[key] = i;
  });
  const rows = sheet.getLastRow() > 1
    ? sheet.getRange(2, 1, sheet.getLastRow() - 1, width).getValues()
    : [];
  // SMBC船週報（先頭51列は v2 と同じ並び。創出SAL数は「合意＋SAL」に直済み）
  let smbcRows = [];
  let smbcNote = "";
  try {
    smbcRows = readSmbcActivityValues_(weekStart, 3);
  } catch (error) {
    smbcNote = "SMBC船週報を読めなかったため、SMBCは今回の集計に含まれていません：" + error.message;
  }
  return { idx: idx, rows: rows.concat(smbcRows), smbcNote: smbcNote };
}

function llmToRec_(row, idx, rowIndex) {
  const raw = function(name) {
    return idx[name] !== undefined && idx[name] < row.length ? row[idx[name]] : "";
  };
  const text = function(name) {
    const value = raw(name);
    if (value instanceof Date) return llmFormatDate_(value, "yyyy/MM/dd");
    return String(value == null ? "" : value).trim();
  };
  const submittedAt = asDate_(raw("回答日時"));
  return {
    rowIndex: rowIndex,
    responseId: text("回答ID"),
    submittedAt: submittedAt,
    weekStart: getMonday_(asDate_(raw("報告対象週開始日")) || submittedAt),
    name: text("回答者"),
    email: text("回答者メール").toLowerCase(),
    team: text("所属チーム").toLowerCase(),
    type: text("活動区分"),
    title: text("予定名"),
    activityId: text("活動ID"),
    salStatus: text("SAL進捗ステータス"),
    salUpdatedAt: asDate_(raw("SAL進捗更新日時")),
    failReason: text("SAL不成立理由"),
    failDetail: text("SAL不成立理由詳細"),
    product: text("提案プロダクト"),
    productOther: text("提案プロダクト（その他）"),
    studyProduct: text("勉強会プロダクト"),
    studyProductOther: text("勉強会プロダクト（その他）"),
    studyContent: text("勉強会内容"),
    nextAction: text("来週の打ち手"),
    weeklyReview: text("今週の振り返り"),
    reviewTarget: text("振り返り対象の打ち手"),
    reviewStatus: text("前週の打ち手実施状況"),
    reviewReason: text("未実施理由"),
    createdTaido: smbcCreatedNumber_(raw("創出帯同数")),
    createdSal: smbcCreatedNumber_(raw("創出SAL数"))
    // ※「JMへの共有・相談事項」は個人的な事情が書かれることがあるため、意図的に読み込まない
  };
}

/**
 * 対象週について、メンバーごとに「最新の回答」だけを採用して、チーム別に返す。
 * 集計対象外（休職・退職・テスト要員など）のメンバーは除く。
 */
function llmPickLatestResponses_(allRecs, weekTime, lookup) {
  const best = {};
  const weekRecs = allRecs.filter(function(rec) {
    if (!rec.responseId || !rec.submittedAt || !rec.weekStart || !rec.name) return false;
    if (rec.weekStart.getTime() !== weekTime) return false;
    return isActiveAggregateMember_(lookup, rec.team, rec.name, rec.email);
  });
  weekRecs.forEach(function(rec) {
    const key = rec.team + "\u0001" + rec.name;
    const time = rec.submittedAt.getTime();
    const current = best[key];
    if (!current || time > current.time || (time === current.time && rec.rowIndex >= current.rowIndex)) {
      best[key] = { responseId: rec.responseId, time: time, rowIndex: rec.rowIndex };
    }
  });
  const byTeam = {};
  weekRecs.forEach(function(rec) {
    const picked = best[rec.team + "\u0001" + rec.name];
    if (!picked || picked.responseId !== rec.responseId) return;
    if (rec.type && rec.type !== "報告のみ" && rec.type !== "来週の打ち手" && isExcludedActivityTitle_(rec.title)) return;
    if (!byTeam[rec.team]) byTeam[rec.team] = [];
    byTeam[rec.team].push(rec);
  });
  return byTeam;
}

/**
 * 停滞案件：全期間のうち「日程調整中」のまま CHANNEL_SAL_STALE_ALERT_DAYS 日以上たった帯同。
 * （管理者ダッシュボードのチャネルSAL進捗と同じ定義。SMBCはSAL進捗ステータスがないので対象外）
 */
function llmFindStaleItems_(allRecs, lookup) {
  const nowMs = Date.now();
  const latest = {};
  allRecs.forEach(function(rec) {
    if (rec.type !== "今週の帯同") return;
    if (isSmbcTeam_(rec.team)) return;
    if (isExcludedActivityTitle_(rec.title)) return;
    if (!rec.name || !isActiveAggregateMember_(lookup, rec.team, rec.name, rec.email)) return;
    const updatedAt = rec.salUpdatedAt || rec.submittedAt;
    if (!updatedAt) return;
    const key = rec.activityId || [rec.team, rec.name, rec.title].join("\u0001");
    const existing = latest[key];
    if (!existing || updatedAt.getTime() >= existing.updatedAt.getTime()) {
      latest[key] = { rec: rec, updatedAt: updatedAt };
    }
  });
  const byTeam = {};
  Object.keys(latest).forEach(function(key) {
    const item = latest[key];
    if (item.rec.salStatus !== LLM_LINK.STATUS_ADJUSTING) return;
    const days = Math.floor((nowMs - item.updatedAt.getTime()) / 86400000);
    if (days < CHANNEL_SAL_STALE_ALERT_DAYS) return;
    if (!byTeam[item.rec.team]) byTeam[item.rec.team] = [];
    byTeam[item.rec.team].push({
      owner: item.rec.name,
      title: cleanSfExportSubject_(item.rec.title),
      days: days,
      status: item.rec.salStatus,
      reportWeek: item.rec.weekStart ? llmFormatDate_(item.rec.weekStart, "M/d") : "",
      updatedAt: llmFormatDate_(item.updatedAt, "M/d")
    });
  });
  Object.keys(byTeam).forEach(function(team) {
    byTeam[team].sort(function(a, b) { return b.days - a.days; });
  });
  return byTeam;
}

// ---- 集計 ----------------------------------------------------------------
function llmCount_(map, key, n) {
  if (!key) return;
  map[key] = (map[key] || 0) + (n === undefined ? 1 : n);
}

function llmSplitList_(value) {
  return String(value || "").split(/\s*,\s*/).map(function(v) { return v.trim(); }).filter(Boolean);
}

function llmComputeTeam_(teamKey, recs, memberCount, staleItems) {
  const smbc = isSmbcTeam_(teamKey);
  const stat = {
    team: teamKey,
    smbc: smbc,
    targetCount: memberCount,
    submittedNames: {},
    taido: 0, confirmed: 0, adjusting: 0, inbound: 0,
    failReasons: {}, failDetails: [],
    products: {}, productOthers: {},
    studyCount: 0, studyProducts: {}, studyOthers: {}, studyContents: [],
    reviews: [],
    staleItems: staleItems
  };
  recs.forEach(function(rec) {
    if (rec.type === "来週の打ち手") {
      stat.submittedNames[rec.name] = true;
      if (smbc) {
        // SMBCの帯同数・SAL数は、週次trackingの数字（創出SAL数は合意＋SAL）
        if (rec.createdTaido !== null) stat.taido += rec.createdTaido;
        if (rec.createdSal !== null) stat.confirmed += rec.createdSal;   // SMBCはSAL合計数にだけ入れる（下で調整）
      }
      if (rec.nextAction) stat.reviews.push({ member: rec.name, item: "来週の打ち手", text: rec.nextAction });
      if (rec.weeklyReview) stat.reviews.push({ member: rec.name, item: "今週の振り返り", text: rec.weeklyReview });
      if (rec.reviewTarget || rec.reviewStatus || rec.reviewReason) {
        stat.reviews.push({
          member: rec.name,
          item: "前週の打ち手の実施状況",
          text: [
            rec.reviewTarget ? "対象の打ち手：" + rec.reviewTarget : "",
            rec.reviewStatus ? "実施状況：" + rec.reviewStatus : "",
            rec.reviewReason ? "未実施理由：" + rec.reviewReason : ""
          ].filter(Boolean).join("\n")
        });
      }
      return;
    }
    if (rec.type === "今週の帯同" && !smbc) {
      stat.taido++;
      if (rec.salStatus === LLM_LINK.STATUS_CONFIRMED) stat.confirmed++;
      else if (rec.salStatus === LLM_LINK.STATUS_ADJUSTING) stat.adjusting++;
    }
    if (rec.type === "インバウンドSAL") stat.inbound++;
    if (rec.type === "今週の帯同" || rec.type === "今週の打合せ") {
      if (rec.failReason) {
        llmCount_(stat.failReasons, rec.failReason);
        if (rec.failDetail) stat.failDetails.push({ member: rec.name, reason: rec.failReason, text: rec.failDetail });
      }
      llmSplitList_(rec.product).forEach(function(product) {
        llmCount_(stat.products, product);
        if (product === "その他" && rec.productOther) llmCount_(stat.productOthers, rec.productOther);
      });
    }
    if (rec.type === "今週の勉強会") {
      stat.studyCount++;
      llmSplitList_(rec.studyProduct).forEach(function(product) {
        llmCount_(stat.studyProducts, product);
        if (product === "その他" && rec.studyProductOther) llmCount_(stat.studyOthers, rec.studyProductOther);
      });
      if (rec.studyContent) stat.studyContents.push({ member: rec.name, text: rec.studyContent });
    }
  });
  if (smbc) {
    stat.smbcSalTotal = stat.confirmed;
    stat.confirmed = 0;
  }
  stat.submitted = Object.keys(stat.submittedNames).length;
  return stat;
}

function llmComputeOverall_(statList) {
  const overall = {
    team: LLM_LINK.OVERALL_LABEL, smbc: false, isOverall: true,
    targetCount: 0, submitted: 0,
    taido: 0, confirmed: 0, adjusting: 0, inbound: 0,
    failReasons: {}, failDetails: [], products: {}, productOthers: {},
    studyCount: 0, studyProducts: {}, studyOthers: {}, studyContents: [],
    reviews: [], staleItems: []
  };
  statList.forEach(function(stat) {
    overall.targetCount += stat.targetCount;
    overall.submitted += stat.submitted;
    overall.inbound += stat.inbound;
    overall.studyCount += stat.studyCount;
    overall.staleItems = overall.staleItems.concat(stat.staleItems);
    ["failReasons", "products", "productOthers", "studyProducts", "studyOthers"].forEach(function(key) {
      Object.keys(stat[key]).forEach(function(k) { llmCount_(overall[key], k, stat[key][k]); });
    });
    // SAL関連の数字は、SAL進捗ステータスがあるチームだけで合算する（SMBCは定義が違うので含めない）
    if (!stat.smbc) {
      overall.taido += stat.taido;
      overall.confirmed += stat.confirmed;
      overall.adjusting += stat.adjusting;
    }
  });
  return overall;
}

// ---- 書き出し行の組み立て --------------------------------------------------
function llmRate_(numerator, denominator) {
  return denominator > 0 ? Math.round(numerator / denominator * 1000) / 10 : "";
}

function llmSortedEntries_(map) {
  return Object.keys(map).map(function(key) { return [key, map[key]]; })
    .sort(function(a, b) { return b[1] - a[1] || String(a[0]).localeCompare(String(b[0]), "ja"); });
}

function llmEmitTeam_(emit, team, stat, isOverall) {
  // 定義
  emit(team, "定義", "", "SAL確定", "", "帯同のうち、SAL進捗ステータスが「" + LLM_LINK.STATUS_CONFIRMED + "」のもの（日程調整済み）");
  emit(team, "定義", "", "SAL調整中", "", "帯同のうち、SAL進捗ステータスが「" + LLM_LINK.STATUS_ADJUSTING + "」のもの（日程調整中）");
  emit(team, "定義", "", "SAL確定率", "", "SAL確定数÷帯同数×100（%）。帯同の行だけで計算する。SAL調整中率も同じ（分子が調整中数）");
  emit(team, "定義", "", "停滞案件", "", "日程調整中のまま" + CHANNEL_SAL_STALE_ALERT_DAYS + "日以上更新がない帯同（全期間の最新状態。対象週以前の案件も含む）");
  if (isOverall) {
    emit(team, "定義", "", "全体の集計範囲", "", "SAL関連の数字（帯同数・SAL確定/調整中・率）は、SAL進捗ステータスのあるチームの合算で、SMBCは含まない。提出人数・勉強会・プロダクト・不成立理由・停滞件数は全チーム");
  }
  if (stat.smbc) {
    emit(team, "定義", "", "SMBCの数字", "", "SMBCはSAL進捗ステータスがなく、帯同数・SAL合計数は週次trackingの創出帯同数・創出SAL数（SAL合計数＝合意件数＋SAL件数）。SAL確定・調整中・停滞案件は出さない");
  }

  // 指標
  emit(team, "指標", "", "対象人数", stat.targetCount);
  emit(team, "指標", "", "提出人数", stat.submitted);
  emit(team, "指標", "", "帯同数", stat.taido);
  if (stat.smbc) {
    emit(team, "指標", "", "SAL合計数", stat.smbcSalTotal);
    emit(team, "指標", "", "SAL合計率(%)", llmRate_(stat.smbcSalTotal, stat.taido));
  } else {
    const total = stat.confirmed + stat.adjusting;
    emit(team, "指標", "", "SAL確定数(日程調整済み)", stat.confirmed);
    emit(team, "指標", "", "SAL調整中数(日程調整中)", stat.adjusting);
    emit(team, "指標", "", "SAL合計数", total);
    emit(team, "指標", "", "SAL確定率(%)", llmRate_(stat.confirmed, stat.taido));
    emit(team, "指標", "", "SAL調整中率(%)", llmRate_(stat.adjusting, stat.taido));
    emit(team, "指標", "", "SAL合計率(%)", llmRate_(total, stat.taido));
    emit(team, "指標", "", "他経路SAL(参考)", stat.inbound, "インバウンドSALとして報告された件数（帯同の率には含めない）");
    emit(team, "指標", "", "停滞件数", stat.staleItems.length);
  }

  // SAL不成立理由
  llmSortedEntries_(stat.failReasons).forEach(function(entry) {
    emit(team, "SAL不成立理由", "", entry[0], entry[1]);
  });
  if (!isOverall) {
    stat.failDetails.forEach(function(detail) {
      emit(team, "SAL不成立理由(詳細)", detail.member, detail.reason + "（" + detail.member + "）", "", detail.text);
    });
  }

  // 提案プロダクト
  llmSortedEntries_(stat.products).forEach(function(entry) {
    emit(team, "提案プロダクト", "", entry[0], entry[1]);
  });
  llmSortedEntries_(stat.productOthers).forEach(function(entry) {
    emit(team, "提案プロダクト", "", "その他の内容", entry[1], entry[0]);
  });

  // 勉強会
  emit(team, "勉強会", "", "開催数", stat.studyCount);
  llmSortedEntries_(stat.studyProducts).forEach(function(entry) {
    emit(team, "勉強会", "", "プロダクト名：" + entry[0], entry[1]);
  });
  llmSortedEntries_(stat.studyOthers).forEach(function(entry) {
    emit(team, "勉強会", "", "プロダクト名：その他の内容", entry[1], entry[0]);
  });
  if (!isOverall) {
    stat.studyContents.forEach(function(content) {
      emit(team, "勉強会", content.member, "内容（" + content.member + "）", "", content.text);
    });
  }

  // 停滞案件・振り返り・打ち手はチーム別だけ（全体は数字のみ）
  if (!isOverall) {
    stat.staleItems.forEach(function(item) {
      emit(
        team, "停滞案件", item.owner,
        item.title + "（" + item.owner + "）", item.days,
        "ステータス：" + item.status + " / 報告週：" + item.reportWeek + " / 最終更新：" + item.updatedAt
      );
    });
    stat.reviews.forEach(function(review) {
      emit(team, "振り返り・打ち手", review.member, review.item + "（" + review.member + "）", "", review.text);
    });
  }
}

// ---- シート書き込み・読み出し ---------------------------------------------
function llmClip_(value) {
  const text = String(value == null ? "" : value).replace(/\r/g, "").trim();
  return text.length <= LLM_LINK.MAX_TEXT_CHARS ? text : text.slice(0, LLM_LINK.MAX_TEXT_CHARS - 1) + "…";
}

function llmFormatDate_(date, pattern) {
  return Utilities.formatDate(date, SLACK_AUTOMATION_TIMEZONE, pattern);
}

function llmWriteSheet_(rows) {
  const ss = SpreadsheetApp.openById(LLM_LINK.OUTPUT_SPREADSHEET_ID);
  let sheet = ss.getSheetByName(LLM_LINK.SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(LLM_LINK.SHEET_NAME);
  sheet.clear();
  const width = LLM_LINK.HEADERS.length;
  sheet.getRange(1, 1, 1, width).setValues([LLM_LINK.HEADERS]).setFontWeight("bold");
  sheet.setFrozenRows(1);
  if (rows.length) {
    sheet.getRange(2, 1, rows.length, 2).setNumberFormat("@");   // 日付を文字のまま保つ
    sheet.getRange(2, 1, rows.length, width).setValues(rows);
    sheet.getRange(2, 8, rows.length, 1).setWrap(true);
  }
  SpreadsheetApp.flush();
}

/**
 * 「LLM連携」シートを、チームごとのタブ区切りテキストにして返す（要約プロンプトの入力用）。
 * セル内の改行・タブは、表が崩れないよう置き換える。戻り値：{ "全体": "...", "chigin": "...", ... }
 */
function getLlmRenkeiTsvByTeam() {
  const sheet = SpreadsheetApp.openById(LLM_LINK.OUTPUT_SPREADSHEET_ID).getSheetByName(LLM_LINK.SHEET_NAME);
  if (!sheet || sheet.getLastRow() < 2) throw new Error("「" + LLM_LINK.SHEET_NAME + "」シートにデータがありません。");
  const values = sheet.getRange(1, 1, sheet.getLastRow(), LLM_LINK.HEADERS.length).getDisplayValues();
  const clean = function(value) { return String(value).replace(/\t/g, " ").replace(/\r?\n/g, " ⏎ "); };
  const header = values[0].map(clean).join("\t");
  const byTeam = {};
  values.slice(1).forEach(function(row) {
    const team = row[2];
    if (!team) return;
    if (!byTeam[team]) byTeam[team] = [header];
    byTeam[team].push(row.map(clean).join("\t"));
  });
  const result = {};
  Object.keys(byTeam).forEach(function(team) { result[team] = byTeam[team].join("\n"); });
  return result;
}

/** 【確認用】エディタで実行 → チームごとの行数・文字数がログに出る */
function checkLlmRenkeiTsv() {
  const tsv = getLlmRenkeiTsvByTeam();
  const lines = Object.keys(tsv).map(function(team) {
    return team + "：" + (tsv[team].split("\n").length - 1) + "行 / " + tsv[team].length + "文字";
  });
  console.log(lines.join("\n"));
  return lines.join("\n");
}
