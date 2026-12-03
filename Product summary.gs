// =========================================================================
// 提案プロダクト集計／SF拠点別集計（帯同）
// 読み取り：活動報告データ_v2 の「今週の帯同」行
// SAL化の定義：週報確認と同じ「SAL化」フラグ（帯同時にSAL化）
// =========================================================================

/**
 * 集計対象の帯同行を読み込む（2つの集計で共通）。
 * チーム・メンバー・期間（予定日）で絞り、活動IDごとに最新の1行だけを返す。
 */
// 2026-11-10：SAL は「SAL進捗ステータス」の最新で数える（日程調整済み・日程調整中）
const SUMMARY_SAL_SCHEDULED = "AE商談の日程調整済み";
const SUMMARY_SAL_SCHEDULING = "AE商談の日程調整中";

/**
 * 集計対象の帯同行を読み込む（2つの集計で共通）。
 * チーム・メンバー・期間（予定日）で絞り、活動IDごとに最新（SAL進捗の更新が新しい）1行だけを返す。
 */
function loadSummaryRows_(teamKey, rangeKey, memberName) {
  const team = String(teamKey || "all").trim().toLowerCase();
  const range = ["quarter", "month", "all"].indexOf(rangeKey) >= 0 ? rangeKey : "quarter";
  const member = String(memberName || "").trim();
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName("活動報告データ_v2");
  if (!sheet || sheet.getLastRow() < 2) throw new Error("「活動報告データ_v2」が見つかりません。");

  const width = sheet.getLastColumn();
  const headers = sheet.getRange(1, 1, 1, width).getDisplayValues()[0];
  const map = getSfExportHeaderMap_(headers);
  const required = ["活動区分", "提案プロダクト", "SAL化", "所属チーム", "予定日", "回答者", "回答者メール", "活動ID", "予定名"];
  const missing = required.filter(function(h) { return map[h] === undefined; });
  if (missing.length) throw new Error("見出しが見つかりません：" + missing.join("、"));

  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, width).getValues();
  const lookup = buildActiveMemberLookup_(loadActiveTeamsConfig_());
  const cell = function(row, name) { return map[name] === undefined ? "" : row[map[name]]; };

  const now = new Date();
  let from = null;
  let rangeLabel = "全期間";
  if (range === "quarter") {
    from = new Date(now.getFullYear(), Math.floor(now.getMonth() / 3) * 3, 1);
    rangeLabel = "今Q（" + Utilities.formatDate(from, SLACK_AUTOMATION_TIMEZONE, "M/d") + "〜）";
  } else if (range === "month") {
    from = new Date(now.getFullYear(), now.getMonth(), 1);
    rangeLabel = "今月";
  }

  const latest = {};
  rows.forEach(function(row, i) {
    if (String(cell(row, "活動区分") || "").trim() !== "今週の帯同") return;
    const rowTeam = String(cell(row, "所属チーム") || "").trim().toLowerCase();
    if (!rowTeam || isSmbcTeam_(rowTeam)) return;
    if (team !== "all" && rowTeam !== team) return;
    if (!isActiveAggregateMember_(lookup, rowTeam, cell(row, "回答者"), cell(row, "回答者メール"))) return;
    if (member && String(cell(row, "回答者") || "").trim() !== member) return;
    if (isExcludedActivityTitle_(cell(row, "予定名"))) return;
    const date = asDate_(cell(row, "予定日"));
    if (from && (!date || date.getTime() < from.getTime())) return;
    const id = String(cell(row, "活動ID") || "").trim() || ("row" + i);
    // 同じ帯同が何行かあるときは、SAL進捗の更新が新しい行を使う（同じなら下の行）
    const updatedAt = asDate_(cell(row, "SAL進捗更新日時")) || asDate_(cell(row, "回答日時"));
    const t = updatedAt ? updatedAt.getTime() : 0;
    if (latest[id] && t < latest[id].t) return;
    latest[id] = { row: row, t: t };
  });

  const items = Object.keys(latest).map(function(id) {
    const row = latest[id].row;
    // 複数選択（カンマ・読点区切り）。同じものは1つにする
    const products = [];
    String(cell(row, "提案プロダクト") || "").split(/[,、，]/).forEach(function(p) {
      p = p.trim();
      if (p && products.indexOf(p) < 0) products.push(p);
    });
    const status = String(cell(row, "SAL進捗ステータス") || "").trim();
    return {
      sal: toBoolean_(cell(row, "SAL化")),   // SF拠点別で使う（今までどおり）
      salStatus: status === SUMMARY_SAL_SCHEDULED ? "scheduled" : status === SUMMARY_SAL_SCHEDULING ? "scheduling" : "",
      products: products.length ? products : ["未入力"],
      // セット：並び順に関係なく同じ組み合わせを1つにまとめる（例：会計 ＋ 人事労務）
      productSet: products.length
        ? products.slice().sort(function(a, b) { return a.localeCompare(b, "ja"); }).join(" ＋ ")
        : "未入力",
      site: String(cell(row, "SF拠点名") || "").trim(),
      who: String(cell(row, "回答者") || "").trim(),
      teamKey: String(cell(row, "所属チーム") || "").trim().toLowerCase()
    };
  });

  return {
    items: items,
    rangeLabel: rangeLabel,
    scopeLabel: (team === "all" ? "全チーム（SMBC除く）" : team.toUpperCase()) + (member ? "／" + member : "") + "／" + rangeLabel
  };
}

function summaryRate_(sal, count) {
  return count > 0 ? Math.round(sal / count * 1000) / 10 : 0;
}

/** 提案プロダクト集計（プロダクトのセット別・メンバー別）。SAL＝日程調整済み＋日程調整中 */
function getProductSummary(teamKey, rangeKey, forceRefresh, memberName) {
  const data = loadSummaryRows_(teamKey, rangeKey, memberName);
  const newCounter = function() { return { count: 0, scheduled: 0, scheduling: 0 }; };
  const add = function(c, it) {
    c.count++;
    if (it.salStatus === "scheduled") c.scheduled++;
    if (it.salStatus === "scheduling") c.scheduling++;
  };
  const finish = function(c) {
    c.sal = c.scheduled + c.scheduling;
    c.salRate = summaryRate_(c.sal, c.count);
    return c;
  };
  const totals = newCounter();
  const stats = {};
  const memberStats = {};
  data.items.forEach(function(it) {
    add(totals, it);
    const key = it.productSet;
    if (!stats[key]) stats[key] = Object.assign({ product: key, isSet: it.products.length > 1 }, newCounter());
    add(stats[key], it);
    const memberKey = it.teamKey + "\u0001" + it.who;
    if (!memberStats[memberKey]) memberStats[memberKey] = Object.assign({ name: it.who, teamKey: it.teamKey, products: {} }, newCounter());
    const ms = memberStats[memberKey];
    add(ms, it);
    if (!ms.products[key]) ms.products[key] = newCounter();
    add(ms.products[key], it);
  });
  finish(totals);
  const items = Object.keys(stats).map(function(k) { return finish(stats[k]); })
    .sort(function(a, b) { return b.count - a.count || b.sal - a.sal; });
  const members = Object.keys(memberStats).map(function(k) {
    const m = finish(memberStats[k]);
    Object.keys(m.products).forEach(function(p) { finish(m.products[p]); });
    m.total = m.count;
    return m;
  }).sort(function(a, b) { return b.count - a.count || a.name.localeCompare(b.name, "ja"); });
  return {
    scopeLabel: data.scopeLabel,
    total: totals.count,
    scheduledTotal: totals.scheduled,
    schedulingTotal: totals.scheduling,
    salTotal: totals.sal,
    salRate: totals.salRate,
    items: items,
    members: members
  };
}

/**
 * SF拠点別集計。
 * productName：指定すると、そのプロダクトを提案した帯同だけで集計
 * splitByProduct：true なら「拠点×プロダクト」ごとに行を分ける
 */
function getSiteSummary(teamKey, rangeKey, forceRefresh, memberName, productName, splitByProduct) {
  const data = loadSummaryRows_(teamKey, rangeKey, memberName);
  const product = String(productName || "").trim();
  const split = splitByProduct === true || splitByProduct === "true";
  const productOptions = {};
  data.items.forEach(function(it) { it.products.forEach(function(p) { productOptions[p] = (productOptions[p] || 0) + 1; }); });

  const stats = {};
  let total = 0;
  let salTotal = 0;
  data.items.forEach(function(it) {
    if (product && it.products.indexOf(product) < 0) return;
    total++;
    if (it.sal) salTotal++;
    const site = it.site || "（拠点未入力）";
    // 拠点別：1帯同＝1件（プロダクトが複数でも二重に数えない）／拠点×プロダクト：プロダクトごとに数える
    const keys = split
      ? it.products.filter(function(p) { return !product || p === product; }).map(function(p) { return { key: site + "\u0001" + p, product: p }; })
      : [{ key: site, product: product }];
    keys.forEach(function(k) {
      if (!stats[k.key]) stats[k.key] = { site: site, product: split ? k.product : "", count: 0, sal: 0 };
      stats[k.key].count++;
      if (it.sal) stats[k.key].sal++;
    });
  });

  const sites = Object.keys(stats).map(function(k) {
    stats[k].salRate = summaryRate_(stats[k].sal, stats[k].count);
    return stats[k];
  }).sort(function(a, b) {
    return b.count - a.count || b.sal - a.sal || a.site.localeCompare(b.site, "ja") || a.product.localeCompare(b.product, "ja");
  });

  return {
    scopeLabel: data.scopeLabel + (product ? "／" + product : ""),
    total: total,
    salTotal: salTotal,
    salRate: summaryRate_(salTotal, total),
    split: split,
    productOptions: Object.keys(productOptions).sort(function(a, b) { return productOptions[b] - productOptions[a]; }),
    sites: sites
  };
}
