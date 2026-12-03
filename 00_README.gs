// ============================================================================
// ファイル: 00_README.gs（説明だけ。コードは入っていません）
// 週報アプリ - 管理者ダッシュボード
// ============================================================================
//
// ■ このアプリは何か
//   推進（営業）チームの生産性を上げるための管理者向け Web アプリ（PC で使う前提）。
//   ・メンバーの振り返り・打ち手（今週の振り返り／来週の打ち手／月末の振り返り）を見る
//   ・提出状況の確認と、Slack の案内・督促・ランキング
//   ・SF 活歴の一括インポート用ファイル作成
//   ・帯同SAL分析、打ち手・振り返りの一覧と検索
//   今後：活動ログはデータポータルで見る運用にし、このアプリは振り返り・打ち手・AI評価に使う。
//         データポータルが完成するまでは、活動の入力項目もすべてここで見られるようにしている。
//
// ■ ファイル（この6つだけ。名前を付けるときは .gs / .html を付けない＝自動で付く）
//   appsscript.json   … 実行方式・権限
//   00_README.gs      … この説明
//   コード.gs          … サーバー側のメイン（ダッシュボード・履歴・SF一括インポート・Slack通知・スライド依頼・SMBC連携）
//   Analytics.gs      … 帯同SAL分析・打ち手と振り返りの一覧（getSalAnalysis / getReflections）
//   index.html        … 画面（週報確認・履歴・SF活歴エクスポート・スライド依頼）
//   analytics_ui.html … 画面（帯同SAL分析・打ち手と振り返り）。index.html から読み込む
//   ※ どこか1つのファイルに構文エラーがあると、画面もトリガー（Slack通知など）も全部止まる。
//     貼り替えたら、エディタで関数を1つ実行してエラーが出ないことを確かめる。
//
// ■ 読むデータ
//   週報スプシ（SPREADSHEET_ID）
//     活動報告データ_v2 … 週報アプリの入力（列は見出し名で読む。列が増えても画面の「その他の項目」に自動で出る）
//     メンバー管理 / 日次提出状況 / SF活歴エクスポート履歴 / 休止日設定 / 分析_SAL状態履歴
//   SMBC船週報のスプシ（コード.gs 最後の SMBC_FUNE_LINK.SPREADSHEET_ID）
//     活動報告データ_smbc … SMBCチームの入力（v2 と同じ51列）。v2 の後ろにつなげて読む
//
// ■ SMBCチームだけ違うところ（コード.gs の最後「SMBC連携」）
//   ・入力は「SMBC船週報」。日次報告はなく、振り返り・打ち手の提出で完了
//   ・帯同数・SAL数は週次trackingの数字（来週の打ち手の行の 創出帯同数・創出SAL数）。ランキングも同じ
//   ・SAL進捗はないので、チャネルSAL進捗・帯同SAL分析の対象外
//   ・予定名はタグだけ、顧客名は入っていない
//   ・SMBC船週報のスプシを読めないと、ダッシュボードと督促は止まる（誤って未提出と判定して通知しないため）
//
// ■ スクリプトプロパティ（値はここに書かない。SLACK_BOT_TOKEN はシークレット）
//   SLACK_BOT_TOKEN                Slack 送信用（必須・シークレット）
//   SLACK_CHANNEL_ID               通知先チャンネル
//   SLACK_RANKING_CHANNEL_ID       ランキングの通知先（なければ SLACK_CHANNEL_ID）
//   SLACK_TARGET_TEAM              通知対象チームの指定
//   WEEKLY_REPORT_URL              週報アプリのURL（Slack に出す）
//   SMBC_WEEKLY_APP_URL            SMBC船週報のURL（Slack に出す。未設定なら出さない）
//   SF_EXPORT_NOTIFY_SLACK_USER_ID SF活歴ファイル作成の通知先（Slack ユーザーID）
//   SLIDE_TEMPLATE_ID / SLIDE_OUTPUT_FOLDER_ID / SLIDE_REQUEST_SLACK_MAP / ROVO_AGENT_URL … スライド作成依頼
//
// ■ トリガー（作った人のアカウントで動く。引き継いだら新しい担当者が作り直す）
//   installSlackNotificationTriggers を実行 → 次の4つを作る
//     金曜18時 sendWeeklyInputReminder（案内）
//     月曜9時 sendMondayUnsubmittedReminder ／ 月曜18時 sendMondayEveningUnsubmittedReminder（督促）
//     月曜17時 sendMondayRankingNotification（ランキング）
//   setupBiWeeklyExportTrigger を実行 → 毎週火曜11時（10/13 起点の2週間ごとの日だけ SF活歴ファイルを作成）
//   ※ 同じ週に2回は送らない（送った記録をスクリプトプロパティ SLACK_SENT_… に残す）
//   ※ 「休止日設定」シートで、日ごとに案内・催促・ランキングを止められる
//
// ■ 手動で実行する関数
//   checkSmbcIntegration            SMBC船週報のシートを読めるか・見出しが v2 と同じか
//   checkSlackAutomationSettings    Slack の設定と、Slack ID がない人
//   sendWeeklyInputReminder         金曜の案内を今すぐ送る（本番チャンネルに @channel。今週すでに送っていれば送らない）
//   sendSlackTestToMe / testSendMondayRankingToMe  自分あてにテスト送信
//   testAdminDataLoad               ダッシュボードのデータを読めるか・かかった時間
//
// ■ 引き継ぎ手順
//   1. 後任が、週報スプシ・SMBC船週報のスプシ・SF関連のスプシ/フォルダを開けることを確かめる
//   2. 後任が installSlackNotificationTriggers と setupBiWeeklyExportTrigger を実行（前任のトリガーは前任が消す）
//   3. 後任が checkSmbcIntegration と checkSlackAutomationSettings を実行して確かめる
//   4. 「デプロイを管理」→ 既存のデプロイを編集 →「新しいバージョン」で再デプロイ（URLは変わらない）
//
// ■ 変更履歴
//   2026-11-10  管理者画面から手で送る催促（再通知）を「JMから」と分かるように。送り主の名前は「JMからの週報リマインド」・アイコン :freee-anime:
//               （MANUAL_REMINDER_SENDER で変える）。見出しは【JMより：週報の提出のお願い】。本文の初期値は普通の言葉に。
//               月曜9時・18時・金曜の自動の催促は坂本龍馬のまま。
//               Slackのリンクの行を「📱 週報アプリを開く」「📱 SMBC船週報を開く」にそろえた（smbcAppLinkLine_）（コード / index / 00_README）
//   2026-11-10  週報アプリの「日別」の完了を、月〜金のうち祝日を除いた日数で判定（requiredDailyKeysOfWeek_・jpHolidayName_）。「日別 4/4」のように出る。
//               週報アプリの52列目「管理職の参加」を、明細の勉強会・打合せに表示（コード / index / 00_README）
//   2026-11-06  週報アプリ・SMBC船週報が「今週の振り返り」と「来週の打ち手」を1つにまとめた（「来週の打ち手」の列に入る。「今週の振り返り」の列は今後は空）のに合わせて、表示だけ直した。
//               「今週の振り返り」が空で「来週の打ち手」がある行は、見出しを「今週の振り返り＆来週の打ち手」に（週報確認の明細・履歴・SMBC専用ボード・打ち手と振り返り）。
//               SMBC専用ボードは、②③を1つの広い欄にする。前週の打ち手は、前週のGeminiの出力から【来週の打ち手】の「✅」の行だけを出す（adminCommittedActionsOf_）。
//               提出の判定・督促・ランキング・SF一括インポートは「来週の打ち手」の行があるかで見ているので、変更なし（index / analytics_ui / 00_README） 
//   2026-10-23  SMBC船週報（活動報告データ_smbc）を、ダッシュボード・履歴・SF一括インポート・ランキング・Slack通知・打ち手と振り返りに追加
//   2026-10-23  メンバー詳細と履歴で、週報の入力項目をすべて表示（振り返り・打ち手を上に。列が増えたら「その他の項目」に自動で出る）
//   2026-10-23  画面に出す文字をすべて escapeAdminHtml に通すよう修正
//   2026-10-23  smbc_連携.gs を コード.gs の最後にまとめた（ファイルは6つ）
//   2026-11-04  SMBC専用ボード（提出状況・選んで催促・振り返り/打ち手カード）。ランキングにSMBCの注記。SMBCのSAL数は「合意＋SAL」で読む
