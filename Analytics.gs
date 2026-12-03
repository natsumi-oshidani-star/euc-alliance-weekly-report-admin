// =========================================================================
// 週報アプリ - 管理者向け分析機能（追加ファイル）
//  1. 帯同SAL分析（失注分析 / 滞留アラート） : getSalAnalysis
//  2. 打ち手・振り返りビュー                  : getReflections
// 既存コード（SPREADSHEET_ID, loadActiveTeamsConfig_, asDate_, getMonday_ など）を利用します。
// 列は「ヘッダー名」で参照するため、列が増えても壊れません。
// =========================================================================

const ANALYTICS = {
  V2_SHEET: "活動報告データ_v2",
  HISTORY_SHEET: "分析_SAL状態履歴",  
  STATUS_SCHEDULING: "AE商談の日程調整中",
  STATUS_SCHEDULED: "AE商談の日程調整済み",
  STATUS_CLOSED: "帯同訪問にて終了",
  STALE_WARN_DAYS: 3,      // 日程調整中のまま、この日数以上更新なし → 停滞
  STALE_DANGER_DAYS: 14,   // この日数以上 → 長期停滞（赤表示）
  REFLECTION_LOOKBACK_WEEKS: 16,
  CACHE_SECONDS: 300
};

// ---------------------------------------------------------------- 共通ヘルパー
function analyticsText_(value) {
  if (value instanceof Date) {
    return Utilities.formatDate(value, SLACK_AUTOMATION_TIMEZONE, "yyyy/MM/dd HH:mm");
  }
  return String(value == null ? "" : value).trim();
}

function analyticsDateKey_(value, pattern) {
  const date = asDate_(value);
  return date
    ? Utilities.formatDate(date, SLACK_AUTOMATION_TIMEZONE, pattern || "yyyy-MM-dd")
    : "";
}

function analyticsCached_(key, forceRefresh, producer) {
  const cache = CacheService.getScriptCache();
  if (!forceRefresh) {
    const hit = cache.get(key);
    if (hit) {
      try { return JSON.parse(hit); } catch (error) { cache.remove(key); }
    }
  }
  const result = producer();
  try {
    const serialized = JSON.stringify(result);
    if (serialized.length < 90000) cache.put(key, serialized, ANALYTICS.CACHE_SECONDS);
  } catch (error) { /* キャッシュできなくても処理は続行 */ }
  return result;
}

// includeSmbc：SMBC船週報（活動報告データ_smbc）の行も、v2 の列の並びに直してつなげる（見出し名で対応づけ）
function analyticsLoadV2_(includeSmbc) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(ANALYTICS.V2_SHEET);
  if (!sheet || sheet.getLastRow() < 2) {
    throw new Error("「" + ANALYTICS.V2_SHEET + "」にデータがありません。");
  }
  const values = sheet.getRange(1, 1, sheet.getLastRow(), sheet.getLastColumn()).getValues();
  const map = getSfExportHeaderMap_(values[0]);
  const teams = loadActiveTeamsConfig_();
  let rows = values.slice(1);
  if (includeSmbc) {
    const smbcSheet = openSmbcActivitySheet_();
    if (smbcSheet.getLastRow() >= 2) {
      const smbcValues = smbcSheet.getRange(1, 1, smbcSheet.getLastRow(), smbcSheet.getLastColumn()).getValues();
      const smbcMap = getSfExportHeaderMap_(smbcValues[0]);
      const width = values[0].length;
      rows = rows.concat(smbcValues.slice(1).map(function(smbcRow) {
        const row = new Array(width).fill("");
        Object.keys(map).forEach(function(name) {
          if (smbcMap[name] !== undefined) row[map[name]] = smbcRow[smbcMap[name]];
        });
        return row;
      }));
    }
  }
  return {
    rows: rows,
    map: map,
    teams: teams,
    lookup: buildActiveMemberLookup_(teams),
    get: function(row, name) {
      const index = map[name];
      return index === undefined ? "" : row[index];
    }
  };
}

// 集計対象メンバーの行だけ {team, name, email} を返す
function analyticsRowOwner_(ctx, row) {
  const team = analyticsText_(ctx.get(row, "所属チーム")).toLowerCase();
  const name = analyticsText_(ctx.get(row, "回答者"));
  const email = analyticsText_(ctx.get(row, "回答者メール")).toLowerCase();
  if (!team || !name) return null;
  if (!isActiveAggregateMember_(ctx.lookup, team, name, email)) return null;
  return { team: team, name: name, email: email };
}

function analyticsTeamMatch_(teamKey, team) {
  return String(teamKey || "").trim().toLowerCase() === team;
}

// チャネル単位の表示に限定：チームキーが空・存在しない場合は処理を中止する（全チーム表示は不可）
function analyticsRequireTeam_(teamKey) {
  const key = String(teamKey || "").trim().toLowerCase();
  if (!key || !loadActiveTeamsConfig_()[key]) {
    throw new Error("表示するチャネルを確認できませんでした。");
  }
  return key;
}

function analyticsPeriod_(now) {
  const y = now.getFullYear();
  const m = now.getMonth();
  const qm = Math.floor(m / 3) * 3;
  return {
    quarterStart: new Date(y, qm, 1),
    quarterEnd: new Date(y, qm + 3, 0, 23, 59, 59, 999),
    monthStart: new Date(y, m, 1),
    monthEnd: new Date(y, m + 1, 0, 23, 59, 59, 999)
  };
}
// 「分析_SAL状態履歴」から、次の3条件が全て揃う行を返す（活動IDごとに発生日時が最新の1行）
//   変更前 = AE商談の日程調整中 / 変更後 = 帯同訪問にて終了 / 発生区分 = マイ週報
function analyticsLoadFadedHistory_(teamKey) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(ANALYTICS.HISTORY_SHEET);
  if (!sheet) {
    throw new Error("「" + ANALYTICS.HISTORY_SHEET + "」シートが見つかりません。");
  }
  if (sheet.getLastRow() < 2) return [];
  const values = sheet.getRange(1, 1, sheet.getLastRow(), sheet.getLastColumn()).getValues();
  const map = getSfExportHeaderMap_(values[0]);
  ["変更前", "変更後", "発生区分", "チーム", "活動日"].forEach(function(name) {
    if (map[name] === undefined) {
      throw new Error("「" + ANALYTICS.HISTORY_SHEET + "」に見出し「" + name + "」がありません。");
    }
  });
  const get = function(row, name) {
    return map[name] === undefined ? "" : row[map[name]];
  };
  const byKey = {};
  values.slice(1).forEach(function(row) {
    if (analyticsText_(get(row, "変更前")).indexOf(ANALYTICS.STATUS_SCHEDULING) < 0) return;
    if (analyticsText_(get(row, "変更後")).indexOf(ANALYTICS.STATUS_CLOSED) < 0) return;
    if (analyticsText_(get(row, "発生区分")).indexOf("マイ週報") < 0) return;
    const team = analyticsText_(get(row, "チーム")).toLowerCase();
    if (!analyticsTeamMatch_(teamKey, team)) return;
    const activityDate = asDate_(get(row, "活動日"));
    const occurredAt = asDate_(get(row, "発生日時"));
    const id = analyticsText_(get(row, "活動ID"));
    const owner = analyticsText_(get(row, "回答者"));
    const title = analyticsText_(get(row, "予定名(整形)"));
    const key = id || [team, owner, analyticsDateKey_(activityDate), title].join("\u0001");
    const t = occurredAt ? occurredAt.getTime() : 0;
    if (byKey[key] && t < byKey[key].occurredTime) return;
    byKey[key] = {
      activityId: id,
      teamKey: team,
      owner: owner,
      activityDate: activityDate,
      title: title,
      customer: analyticsText_(get(row, "顧客名")),
      occurredAt: occurredAt,
      occurredTime: t,
      lossReason: analyticsText_(get(row, "終了理由")),
      lossDetail: analyticsText_(get(row, "終了理由詳細"))
    };
  });
  return Object.keys(byKey).map(function(k) { return byKey[k]; });
}
// ---------------------------------------------------------------- 帯同（活動IDごとの最新状態）
function analyticsLatestTaido_(ctx) {
  const latest = {};
  ctx.rows.forEach(function(row) {
    if (analyticsText_(ctx.get(row, "活動区分")) !== "今週の帯同") return;
    const owner = analyticsRowOwner_(ctx, row);
    if (!owner) return;
    const submittedAt = asDate_(ctx.get(row, "回答日時"));
    const updatedAt =
      asDate_(ctx.get(row, "SAL進捗更新日時")) ||
      asDate_(ctx.get(row, "最終更新日時")) ||
      submittedAt;
    const activityDate = asDate_(ctx.get(row, "予定日"));
    const title = analyticsText_(ctx.get(row, "予定名"));
    const activityId = analyticsText_(ctx.get(row, "活動ID"));
    const key = activityId || [owner.team, owner.name, analyticsDateKey_(activityDate), title].join("\u0001");
    const updatedTime = updatedAt ? updatedAt.getTime() : 0;
    // 帯同時（週報入力時）に「SAL化＝日程調整に合意」とされたか。マイ週報での進捗変更では上書きされない列。
    const agreedAtVisit = toBoolean_(ctx.get(row, "SAL化"));
    const existing = latest[key];
    if (existing && updatedTime < existing.updatedTime) {
      existing.agreedAtVisit = existing.agreedAtVisit || agreedAtVisit;
      return;
    }
    const status = analyticsText_(ctx.get(row, "SAL進捗ステータス"));
    const lossReason = analyticsText_(ctx.get(row, "SAL不成立理由"));
    latest[key] = {
      activityId: activityId,
      teamKey: owner.team,
      owner: owner.name,
      activityDate: activityDate,
      title: title,
      customer: analyticsText_(ctx.get(row, "顧客名")),
      site: analyticsText_(ctx.get(row, "SF拠点名")),
      product: analyticsText_(ctx.get(row, "提案プロダクト")),
      status: status,
      updatedAt: updatedAt,
      updatedTime: updatedTime,
      lossReason: lossReason,
      lossDetail: analyticsText_(ctx.get(row, "SAL不成立理由詳細")),
      isLost: Boolean(lossReason) || /不成立|失注/.test(status),
      agreedAtVisit: agreedAtVisit || Boolean(existing && existing.agreedAtVisit)
    };
  });
  return Object.keys(latest).map(function(key) { return latest[key]; });
}

function analyticsFormatTaido_(item) {
  return {
    activityId: item.activityId,
    teamKey: item.teamKey,
    owner: item.owner,
    date: analyticsDateKey_(item.activityDate, "M/d"),
    title: item.title,
    customer: item.customer,
    site: item.site,
    product: item.product,
    status: item.status,
    updatedAt: analyticsDateKey_(item.updatedAt, "M/d HH:mm"),
    lossReason: item.lossReason,
    lossDetail: item.lossDetail
  };
}

function analyticsSortByDateDesc_(a, b) {
  const at = a.activityDate ? a.activityDate.getTime() : 0;
  const bt = b.activityDate ? b.activityDate.getTime() : 0;
  return bt - at;
}

function analyticsBreakdown_(list, keyFn, emptyLabel) {
  const map = {};
  list.forEach(function(item) {
    const key = keyFn(item) || emptyLabel;
    map[key] = (map[key] || 0) + 1;
  });
  const total = list.length;
  return Object.keys(map).map(function(key) {
    return { label: key, count: map[key], pct: total > 0 ? Math.round(map[key] / total * 100) : 0 };
  }).sort(function(a, b) { return b.count - a.count; });
}

// ================================================================= 1. SAL分析
/**
 * @param {string} teamKey  チームキー。空文字 or "all" で全チーム
 * @param {string} rangeKey "month" | "quarter" | "all"（失注分析の対象期間。滞留アラートは常に全期間）
 */
function getSalAnalysis(teamKey, rangeKey, forceRefresh) {
  teamKey = analyticsRequireTeam_(teamKey);
  const range = ["month", "quarter", "all"].indexOf(rangeKey) >= 0 ? rangeKey : "quarter";
  const key = ["analytics:sal:v4", String(teamKey || "all"), range].join(":");
  return analyticsCached_(key, forceRefresh, function() {
    return buildSalAnalysis_(teamKey, range);
  });
}

function buildSalAnalysis_(teamKey, range) {
  const ctx = analyticsLoadV2_();
  const now = new Date();
  const period = analyticsPeriod_(now);
  const items = analyticsLatestTaido_(ctx).filter(function(item) {
    return analyticsTeamMatch_(teamKey, item.teamKey);
  });

  const start = range === "month" ? period.monthStart : period.quarterStart;
  const end = range === "month" ? period.monthEnd : period.quarterEnd;
  const inRange = items.filter(function(item) {
    if (range === "all") return true;
    if (!item.activityDate) return false;
    const t = item.activityDate.getTime();
    return t >= start.getTime() && t <= end.getTime();
  });

  const lost = inRange.filter(function(item) { return item.isLost; }).sort(analyticsSortByDateDesc_);
  // 追客で立ち消え＝履歴シートで「日程調整中→帯同訪問にて終了」かつ「マイ週報」起因の案件
  const fadedAll = analyticsLoadFadedHistory_(teamKey);
  const faded = fadedAll.filter(function(item) {
    if (range === "all") return true;
    if (!item.activityDate) return false;
    const t = item.activityDate.getTime();
    return t >= start.getTime() && t <= end.getTime();
  }).sort(analyticsSortByDateDesc_);
  // 立ち消え案件の活動IDは、帯同時点の不成立集計から除く
  const fadedIds = {};
  faded.forEach(function(item) { if (item.activityId) fadedIds[item.activityId] = true; });
  const lostAtVisit = lost.filter(function(item) { return !fadedIds[item.activityId]; });
  const count = function(status) {
    return inRange.filter(function(item) { return item.status === status; }).length;
  };
  const counts = {
    taido: inRange.length,
    scheduled: count(ANALYTICS.STATUS_SCHEDULED),
    scheduling: count(ANALYTICS.STATUS_SCHEDULING),
    closed: count(ANALYTICS.STATUS_CLOSED),
    lost: lost.length,
    lossRate: inRange.length > 0 ? Math.round(lost.length / inRange.length * 100) : 0
  };
  // SAL成立率 ＝「AE商談の日程調整済み」÷ 帯同件数
  counts.successRate = inRange.length > 0 ? Math.round(counts.scheduled / inRange.length * 100) : 0;

  // 提案プロダクト別
  const productMap = {};
  inRange.forEach(function(item) {
    const p = item.product || "未入力";
    if (!productMap[p]) productMap[p] = { product: p, taido: 0, lost: 0, scheduled: 0 };
    productMap[p].taido++;
    if (item.isLost) productMap[p].lost++;
    if (item.status === ANALYTICS.STATUS_SCHEDULED) productMap[p].scheduled++;
  });
  const byProduct = Object.keys(productMap).map(function(k) {
    const p = productMap[k];
    return {
      product: p.product,
      taido: p.taido,
      scheduled: p.scheduled,
      lost: p.lost,
      salRate: p.taido > 0 ? Math.round(p.scheduled / p.taido * 100) : 0,
      lossRate: p.taido > 0 ? Math.round(p.lost / p.taido * 100) : 0
    };
  }).sort(function(a, b) { return b.taido - a.taido; });

  // 滞留アラート（全期間・日程調整中のまま更新なし）
  const nowMs = now.getTime();
  const schedulingAll = items.filter(function(item) { return item.status === ANALYTICS.STATUS_SCHEDULING; });
  const stale = schedulingAll.map(function(item) {
    const row = analyticsFormatTaido_(item);
    row.days = item.updatedAt ? Math.floor((nowMs - item.updatedAt.getTime()) / 86400000) : 0;
    return row;
  }).filter(function(row) {
    return row.days >= ANALYTICS.STALE_WARN_DAYS;
  }).sort(function(a, b) { return b.days - a.days; });

  // 理由内訳（「その他」には、入力された詳細を添付する）
  const reasons = analyticsBreakdown_(lostAtVisit, function(i) { return i.lossReason; }, "理由未入力");
  reasons.forEach(function(r) {
    if (r.label.indexOf("その他") < 0) return;
    r.details = lostAtVisit.filter(function(i) { return (i.lossReason || "理由未入力") === r.label; })
      .map(function(i) {
        return {
          owner: i.owner,
          date: analyticsDateKey_(i.activityDate, "M/d"),
          title: i.title,
          detail: i.lossDetail
        };
      });
  });
return {
    scopeLabel: (String(teamKey || "").trim() ? String(teamKey).toUpperCase() + " TEAM" : "全チーム") +
      "／" + (range === "month" ? "今月" : range === "quarter" ? "今Q" : "全期間"),
    counts: counts,
    reasons: reasons,
    byProduct: byProduct,
    lostAtVisitCount: lostAtVisit.length,
    fadedItems: faded.slice(0, 200).map(function(item) {
      return {
        activityId: item.activityId,
        teamKey: item.teamKey,
        owner: item.owner,
        date: analyticsDateKey_(item.activityDate, "M/d"),
        title: item.title,
        customer: item.customer,
        updatedAt: analyticsDateKey_(item.occurredAt, "M/d HH:mm"),
        lossReason: item.lossReason,
        lossDetail: item.lossDetail
      };
    }),
    fadedCount: faded.length,
    stale: {
      warnDays: ANALYTICS.STALE_WARN_DAYS,
      dangerDays: ANALYTICS.STALE_DANGER_DAYS,
      schedulingTotal: schedulingAll.length,
      staleCount: stale.length,
      items: stale.slice(0, 200)
    }
  };
}

// ================================================================= 2. 打ち手・振り返りビュー
function getReflections(teamKey, forceRefresh) {
  teamKey = analyticsRequireTeam_(teamKey);
  const key = ["analytics:reflection:v2", teamKey].join(":");
  return analyticsCached_(key, forceRefresh, function() {
    return buildReflections_(teamKey);
  });
}

function analyticsMonthLabel_(value) {
  if (value instanceof Date) {
    return Utilities.formatDate(value, SLACK_AUTOMATION_TIMEZONE, "yyyy年M月");
  }
  return String(value == null ? "" : value).trim();
}

function buildReflections_(teamKey) {
  const ctx = analyticsLoadV2_(isSmbcTeam_(teamKey));   // SMBCは SMBC船週報の振り返り・打ち手も読む
  const cutoff = getMonday_(new Date());
  cutoff.setDate(cutoff.getDate() - 7 * (ANALYTICS.REFLECTION_LOOKBACK_WEEKS - 1));
  const fields = [
    ["weekly", "今週の振り返り"],
    ["monthEnd", "月末の振り返り"],
    ["monthTarget", "月末の振り返り対象月"],
    ["issues", "JMへの共有・相談事項"],
    ["nextAction", "来週の打ち手"],
    ["reviewAction", "振り返り対象の打ち手"],
    ["reviewStatus", "前週の打ち手実施状況"],
    ["reviewReason", "未実施理由"]
  ];
  const entries = {};

  ctx.rows.forEach(function(row) {
    const owner = analyticsRowOwner_(ctx, row);
    if (!owner || !analyticsTeamMatch_(teamKey, owner.team)) return;
    const submittedAt = asDate_(ctx.get(row, "回答日時"));
    const weekStart = getMonday_(asDate_(ctx.get(row, "報告対象週開始日")) || submittedAt);
    if (!weekStart || weekStart.getTime() < cutoff.getTime()) return;
    const weekKey = analyticsDateKey_(weekStart);
    const key = [owner.team, owner.name, weekKey].join("\u0001");
    if (!entries[key]) {
      entries[key] = { teamKey: owner.team, name: owner.name, weekKey: weekKey, submittedT: 0, f: {} };
    }
    const entry = entries[key];
    const t = submittedAt ? submittedAt.getTime() : 0;
    if (t >= entry.submittedT) entry.submittedT = t;
    fields.forEach(function(pair) {
      const raw = ctx.get(row, pair[1]);
      const value = pair[0] === "monthTarget" ? analyticsMonthLabel_(raw) : analyticsText_(raw);
      if (!value) return;
      const current = entry.f[pair[0]];
      if (!current || t >= current.t) entry.f[pair[0]] = { v: value, t: t };
    });
  });

  const list = Object.keys(entries).map(function(k) {
    const e = entries[k];
    const get = function(name) { return e.f[name] ? e.f[name].v : ""; };
    return {
      teamKey: e.teamKey,
      name: e.name,
      weekKey: e.weekKey,
      submittedAt: e.submittedT
        ? Utilities.formatDate(new Date(e.submittedT), SLACK_AUTOMATION_TIMEZONE, "M/d HH:mm")
        : "",
      weekly: get("weekly"),
      monthEnd: get("monthEnd"),
      monthTarget: get("monthTarget"),
      issues: get("issues"),
      nextAction: get("nextAction"),
      reviewAction: get("reviewAction"),
      reviewStatus: get("reviewStatus"),
      reviewReason: get("reviewReason")
    };
  }).filter(function(e) {
    return e.weekly || e.monthEnd || e.issues || e.nextAction;
  }).sort(function(a, b) {
    return b.weekKey.localeCompare(a.weekKey) || a.name.localeCompare(b.name, "ja");
  }).slice(0, 400);

  return {
    scopeLabel: String(teamKey || "").trim() ? String(teamKey).toUpperCase() + " TEAM" : "全チーム",
    lookbackWeeks: ANALYTICS.REFLECTION_LOOKBACK_WEEKS,
    entries: list
  };
}

// ================================================================= 既存UIが呼んでいるが未定義だった関数
// 「テスト出力」ボタン（index.html の exportSfActivitiesTest）が呼び出します。
function exportSfActivitiesToImportTemplateForTest() {
  return createSfActivityImportFile_(true);
}
