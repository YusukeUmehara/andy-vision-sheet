/**
 * ビジョン構築シート — 提出の受け取り用（Google Apps Script）
 *
 * 提出は2つのスプレッドシートに振り分けます（送られてきた kind で判定）。
 *   - メンバー（kind なし）   →「＆Y ビジョン構築シート 提出一覧」（スクリプトプロパティ SHEET_ID）
 *   - 採用候補者（kind=candidate）→「＆Y ビジョン構築シート 提出一覧（採用候補者）」（SHEET_ID_CANDIDATE）
 *
 * はじめて使うとき：関数「setup」（メンバー用）と「setupCandidate」（候補者用）を一度ずつ実行。
 *   まだシートがなければ新しく作り、実行ログにURLが出ます（何度実行しても大丈夫）。
 * 更新したとき：「デプロイ」→「デプロイを管理」→ 編集 → バージョン「新バージョン」→ デプロイ（URLは変わらない）。
 *
 * 同じ「チーム（候補者は応募のきっかけ）＋名前＋版」で出し直すと、その行を上書きします（送信回数は残る）。
 */
const RED = '#E60012';
const CONFIGS = {
  member: {
    prop: 'SHEET_ID', title: '＆Y ビジョン構築シート 提出一覧', tab: '提出一覧', color: RED,
    ids: ["name", "team", "boss", "joined", "ver", "s1_free", "s1_last", "s2_left", "s2_regret", "s2_gain", "s2_means", "s2_clash", "s3_angles", "s3_scene", "s3_why", "s4_one", "s4_desc", "s4_self", "s4_check", "s5_1", "s5_2", "s5_3", "s5_4", "s5_5", "s5_6", "s5_7", "s6_overlap", "s6_why_andy", "s6_contrib", "s6_values", "s6_value", "s6_gap", "s7_state", "s7_replace", "s8_word", "s8_give", "s9_goal", "s9_team", "s9_quarter", "s9_gap", "s10_q1", "s10_q2", "s10_q3", "s10_q4", "s10_measure", "s11_points", "s11_pin", "res_score", "coach_note"],
    headers: ["最終更新", "名前", "チーム", "上司", "入社日", "版", "S1 ①制限がなかったら", "S1 ②最後の1日なら", "S2 残ったもの・消えたもの", "S2 やり残し", "S2 叶ったとき自分が得るもの", "S2 欲しいものは手段か", "S2 欲と価値観のぶつかり", "S3 選んだ角度", "S3 場面", "S3 なぜ自分か", "S4 ビジョン（一言）", "S4 ビジョン（説明）", "S4 自分用（追加分）", "S4 4つのチェック", "S5 叶った場面", "S5 感情", "S5 体", "S5 心のセリフ", "S5 消えたもの", "S5 その後の行動", "S5 次の欲", "S6 ＆Yと重なる言葉", "S6 ＆Yだからこそやる理由", "S6 100人100事業への貢献", "S6 Valueの体現と課題", "S6 My Value is", "S6 共感しきれないところ", "S7 1年後の状態", "S7 置き換えたもの", "S8 売上とつながる言葉", "S8 売上で渡せるもの", "S9 1年後のゴールの数字", "S9 1チームの完成形", "S9 四半期ごとの数字", "S9 今との差と集め方", "S10 Q1の青写真", "S10 Q2の青写真", "S10 Q3の青写真", "S10 Q4の青写真", "S10 測り方", "S11 判断点と切り替え", "S11 センターピン", "解像度スコア", "Claudeの所見", "送信回数", "key"],
    widths: [140, 120, 120, 120, 120, 120, 280, 280, 280, 280, 280, 280, 280, 160, 280, 280, 280, 280, 280, 160, 280, 280, 280, 280, 280, 280, 280, 280, 280, 280, 280, 160, 280, 280, 280, 280, 280, 280, 280, 280, 280, 280, 280, 280, 280, 280, 280, 280, 200, 320, 70, 60]
  },
  candidate: {
    prop: 'SHEET_ID_CANDIDATE', title: '＆Y ビジョン構築シート 提出一覧（採用候補者）', tab: '提出一覧（採用候補者）', color: '#2F2422',
    ids: ["name", "team", "boss", "joined", "ver", "s1_free", "s1_last", "s2_left", "s2_regret", "s2_gain", "s2_means", "s2_clash", "s3_angles", "s3_scene", "s3_why", "s4_one", "s4_desc", "s4_self", "s4_check", "s5_1", "s5_2", "s5_3", "s5_4", "s5_5", "s5_6", "s5_7", "s6_overlap", "s6_why_andy", "s6_contrib", "s6_values", "s6_value", "s6_gap", "res_score", "coach_note"],
    headers: ["最終更新", "名前", "応募のきっかけ", "面談担当", "面談日", "版", "S1 ①制限がなかったら", "S1 ②最後の1日なら", "S2 残ったもの・消えたもの", "S2 やり残し", "S2 叶ったとき自分が得るもの", "S2 欲しいものは手段か", "S2 欲と価値観のぶつかり", "S3 選んだ角度", "S3 場面", "S3 なぜ自分か", "S4 ビジョン（一言）", "S4 ビジョン（説明）", "S4 自分用（追加分）", "S4 一文のチェック", "S5 叶った場面", "S5 感情", "S5 体", "S5 心のセリフ", "S5 消えたもの", "S5 その後の行動", "S5 次の欲", "S6 ＆Yと重なる言葉", "S6 ＆Yで働きたい理由", "S6 やってみたい事業・役割", "S6 Valueの経験と課題", "S6 My Value is", "S6 入社前に確かめたいこと", "解像度スコア", "AIの所見", "送信回数", "key"],
    widths: [140, 120, 120, 120, 120, 120, 280, 280, 280, 280, 280, 280, 280, 160, 280, 280, 280, 280, 280, 160, 280, 280, 280, 280, 280, 280, 280, 280, 280, 280, 280, 160, 280, 200, 320, 70, 60]
  }
};
function cfg_(kind) { return CONFIGS[kind === 'candidate' ? 'candidate' : 'member']; }

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const d = JSON.parse(e.postData.contents);
    const c = cfg_(d.kind), N = c.headers.length;
    const name = str_(d.name, 40), team = str_(d.team, 40), ver = str_(d.ver, 40);
    if (!name || !team || !ver || !str_(d.s4_one, 10)) return json_({ ok: false, error: 'missing required fields' });
    const sh = tab_(c);
    const key = team + '|' + name.replace(/[\s　]/g, '') + '|' + ver;
    const last = sh.getLastRow();
    let row = 0, count = 1;
    if (last > 1) {
      const keys = sh.getRange(2, N, last - 1, 1).getValues().flat();
      const i = keys.indexOf(key);
      if (i !== -1) { row = i + 2; count = Number(sh.getRange(row, N - 1).getValue() || 1) + 1; }
    }
    const values = [[new Date()].concat(c.ids.map(function (id) { return safe_(str_(d[id], 5000)); })).concat([count, key])];
    if (row) sh.getRange(row, 1, 1, N).setValues(values);
    else sh.getRange(last + 1, 1, 1, N).setValues(values);
    return json_({ ok: true, updated: !!row });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function doGet() { return json_({ ok: true, service: 'andy-vision-sheet' }); }

/** メンバー用のシートを整える（何度実行しても大丈夫） */
function setup() { setupFor_(CONFIGS.member); }
/** 採用候補者用のシートを作る・整える（何度実行しても大丈夫） */
function setupCandidate() { setupFor_(CONFIGS.candidate); }

function setupFor_(c) {
  const sh = tab_(c), N = c.headers.length;
  if (sh.getMaxColumns() < N) sh.insertColumnsAfter(sh.getMaxColumns(), N - sh.getMaxColumns());
  sh.setTabColor(c.color);
  sh.getRange(1, 1, 1, N).setValues([c.headers])
    .setBackground(c.color).setFontColor('#FFFFFF').setFontWeight('bold').setWrap(true).setVerticalAlignment('middle');
  sh.setRowHeight(1, 44);
  sh.setFrozenRows(1);
  sh.setFrozenColumns(3);
  c.widths.forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  sh.getRange(2, 1, Math.max(sh.getMaxRows() - 1, 1), N).setWrap(true).setVerticalAlignment('top').setFontFamily('Noto Sans JP').setFontSize(10);
  sh.getRange(2, 1, Math.max(sh.getMaxRows() - 1, 1), 1).setNumberFormat('yyyy/mm/dd hh:mm');
  sh.showColumns(1, N - 1);
  sh.hideColumns(N);
  Logger.log(c.title + '：' + sh.getParent().getUrl());
}

function book_(c) {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty(c.prop);
  if (id) return SpreadsheetApp.openById(id);
  const ss = SpreadsheetApp.create(c.title);
  props.setProperty(c.prop, ss.getId());
  return ss;
}
function tab_(c) {
  const ss = book_(c);
  let sh = ss.getSheetByName(c.tab);
  if (!sh) {
    const first = ss.getSheets()[0];
    if (ss.getSheets().length === 1 && first.getLastRow() === 0) { first.setName(c.tab); sh = first; }
    else sh = ss.insertSheet(c.tab, 0);
  }
  return sh;
}
function str_(v, max) { return (v == null ? '' : String(v)).trim().slice(0, max); }
function safe_(s) { return /^[=+\-@]/.test(s) ? "'" + s : s; }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
