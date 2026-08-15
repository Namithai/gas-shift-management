/**
 * シフト管理アプリ（GAS + スプレッドシート版）
 * ─ kintone実践教材「シフト管理編」を Google Apps Script の Webアプリで再現したもの ─
 *
 * データは Google スプレッドシートに保存します。初回に自動でスプレッドシートと
 * 3つのシート（スタッフマスタ / シフト希望確定 / 勤怠実績）を作り、サンプルを入れます。
 *
 * 使い方：
 *   1) 「デプロイ」→「新しいデプロイ」→ 種類「ウェブアプリ」で公開
 *   2) 初回だけ、関数一覧から setup を選んで実行（権限承認 → データ準備）
 */

// ===== 設定 =====
var SS_PROP_KEY = 'SHIFT_APP_SS_ID';           // スプレッドシートIDの保存キー
var SHEET_STAFF = 'スタッフマスタ';
var SHEET_SHIFT = 'シフト希望確定';
var SHEET_KINTAI = '勤怠実績';

// ステータス（プロセス管理の代わり）
var ST_KIBOU   = '希望中';
var ST_SHOUNIN = '承認済';
var ST_KAKUTEI = '確定';
var ST_SASHIMODOSHI = '差戻';

// ===== Webアプリのエントリポイント =====
function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('シフト管理アプリ')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
}

// ===== 初期セットアップ（初回に1回だけ実行）=====
function setup() {
  var ss = getSS_();
  return 'セットアップ完了：' + ss.getUrl();
}

// ===== スプレッドシートを取得（無ければ作成）=====
function getSS_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty(SS_PROP_KEY);
  if (id) {
    try { return SpreadsheetApp.openById(id); } catch (e) { /* 再作成へ */ }
  }
  var ss = SpreadsheetApp.create('シフト管理データ');
  props.setProperty(SS_PROP_KEY, ss.getId());
  buildSheets_(ss);
  return ss;
}

function buildSheets_(ss) {
  // 1) スタッフマスタ
  var staff = ss.getSheets()[0];
  staff.setName(SHEET_STAFF);
  staff.getRange(1, 1, 1, 11).setValues([[
    'スタッフNo', '氏名', 'スタッフランク', '店舗', '雇用形態', '時給',
    '稼働可能曜日', 'メールアドレス', 'メモ', '電話番号', 'ログイン名'
  ]]);
  var staffData = [
    [1, '田中 陽菜', 'メンバー', '渋谷店', 'アルバイト', 1150, '月,火,水', 'hina@example.com', '', '090-1111-0001', 'hina.tanaka'],
    [2, '高橋 大輝', '新人',   '渋谷店', 'アルバイト', 1150, '木,金,土', 'daiki@example.com', '', '090-1111-0002', 'daiki.takahashi'],
    [3, '山本 結衣', 'メンバー', '渋谷店', 'パート',   1200, '月,水,金', 'yui@example.com', '', '090-1111-0003', 'yui.yamamoto'],
    [4, '渋谷 太郎', 'リーダー', '渋谷店', '契約社員', 1600, '月,火,水,木,金', 'shibuya@example.com', '店長', '090-2222-0001', 'shibuya.manager'],
    [5, '佐藤 美咲', 'メンバー', '新宿店', 'アルバイト', 1180, '火,木,土', 'misaki@example.com', '', '090-1111-0004', 'misaki.sato'],
    [6, '鈴木 健太', '新人',   '新宿店', 'アルバイト', 1150, '水,金,日', 'kenta@example.com', '', '090-1111-0005', 'kenta.suzuki'],
    [7, '新宿 花子', 'リーダー', '新宿店', '契約社員', 1600, '月,火,水,木,金', 'shinjuku@example.com', '店長', '090-2222-0002', 'shinjuku.manager'],
    [8, '伊藤 蓮',   'メンバー', '池袋店', 'アルバイト', 1150, '土,日', 'ren@example.com', '', '090-1111-0006', 'ren.ito'],
    [9, '池袋 次郎', 'リーダー', '池袋店', '契約社員', 1600, '月,火,水,木,金', 'ikebukuro@example.com', '店長', '090-2222-0003', 'ikebukuro.manager']
  ];
  staff.getRange(2, 1, staffData.length, 11).setValues(staffData);
  staff.setFrozenRows(1);

  // 2) シフト希望確定
  var shift = ss.insertSheet(SHEET_SHIFT);
  shift.getRange(1, 1, 1, 11).setValues([[
    'シフトNo', 'スタッフNo', '氏名', '勤務日', '希望開始', '希望終了',
    '確定開始', '確定終了', '店舗', '備考', 'ステータス'
  ]]);
  shift.setFrozenRows(1);

  // 3) 勤怠実績
  var kintai = ss.insertSheet(SHEET_KINTAI);
  kintai.getRange(1, 1, 1, 12).setValues([[
    '実績No', 'スタッフNo', '氏名', 'シフトNo', '勤務日', '出勤時刻',
    '退勤時刻', '休憩分', '実働時間(時間)', '遅刻早退区分', '承認者', 'コメント'
  ]]);
  kintai.setFrozenRows(1);
}

// ===== 共通ヘルパー =====
function sheetToObjects_(sheet) {
  var values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  var header = values[0];
  var rows = [];
  for (var i = 1; i < values.length; i++) {
    if (values[i].join('') === '') continue;
    var obj = {};
    for (var c = 0; c < header.length; c++) obj[header[c]] = values[i][c];
    obj._row = i + 1;
    rows.push(obj);
  }
  return rows;
}

function nextNo_(sheet) {
  var last = sheet.getLastRow();
  if (last < 2) return 1;
  var nos = sheet.getRange(2, 1, last - 1, 1).getValues();
  var max = 0;
  for (var i = 0; i < nos.length; i++) {
    var n = Number(nos[i][0]);
    if (!isNaN(n) && n > max) max = n;
  }
  return max + 1;
}

// ===== フロントから呼ぶ関数（google.script.run） =====

// スタッフ一覧を返す
function getStaffList() {
  var ss = getSS_();
  return sheetToObjects_(ss.getSheetByName(SHEET_STAFF));
}

// シフト一覧を返す（役割で絞り込み）
// role: 'リーダー'（店長：全件） / それ以外（本人のみ）
function getShiftList(staffNo, role) {
  var ss = getSS_();
  var all = sheetToObjects_(ss.getSheetByName(SHEET_SHIFT));
  if (role === 'リーダー') return all;
  return all.filter(function (s) { return String(s['スタッフNo']) === String(staffNo); });
}

// シフト希望を登録
function addShiftRequest(data) {
  var ss = getSS_();
  var sh = ss.getSheetByName(SHEET_SHIFT);
  var no = nextNo_(sh);
  sh.appendRow([
    no, data.staffNo, data.name, data.date,
    data.startWish, data.endWish, '', '',
    data.store, data.note || '', ST_KIBOU
  ]);
  // 店長へ通知（メール）
  notifyManager_(data.store, '新しいシフト希望', data.name + ' さんが ' + data.date + ' のシフト希望を出しました。');
  return { ok: true, no: no };
}

// シフト希望を承認 → 確定時刻を入れて確定
function approveShift(shiftNo, startFix, endFix, approverName) {
  var ss = getSS_();
  var sh = ss.getSheetByName(SHEET_SHIFT);
  var rows = sheetToObjects_(sh);
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i]['シフトNo']) === String(shiftNo)) {
      var r = rows[i]._row;
      sh.getRange(r, 7).setValue(startFix);   // 確定開始
      sh.getRange(r, 8).setValue(endFix);     // 確定終了
      sh.getRange(r, 11).setValue(ST_KAKUTEI); // ステータス
      return { ok: true };
    }
  }
  return { ok: false, msg: '対象のシフトが見つかりません' };
}

// シフト希望を差戻
function rejectShift(shiftNo, reason) {
  var ss = getSS_();
  var sh = ss.getSheetByName(SHEET_SHIFT);
  var rows = sheetToObjects_(sh);
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i]['シフトNo']) === String(shiftNo)) {
      var r = rows[i]._row;
      sh.getRange(r, 11).setValue(ST_SASHIMODOSHI);
      if (reason) sh.getRange(r, 10).setValue('【差戻理由】' + reason);
      // 本人へ通知
      notifyStaff_(rows[i]['スタッフNo'], 'シフト希望が差し戻されました',
        rows[i]['勤務日'] + ' のシフト希望が差し戻されました。' + (reason ? '理由：' + reason : ''));
      return { ok: true };
    }
  }
  return { ok: false, msg: '対象のシフトが見つかりません' };
}

// 勤怠実績を登録（実働時間を自動計算）
function addKintai(data) {
  var ss = getSS_();
  var sh = ss.getSheetByName(SHEET_KINTAI);
  var no = nextNo_(sh);
  var work = calcWorkHours_(data.inTime, data.outTime, Number(data.breakMin) || 0);
  sh.appendRow([
    no, data.staffNo, data.name, data.shiftNo || '', data.date,
    data.inTime, data.outTime, Number(data.breakMin) || 0, work,
    data.lateType || 'なし', data.approver || '', data.comment || ''
  ]);
  return { ok: true, work: work };
}

// 実働時間（時間・小数）= (退勤 - 出勤) - 休憩(分)
function calcWorkHours_(inTime, outTime, breakMin) {
  var a = toMinutes_(inTime);
  var b = toMinutes_(outTime);
  if (a === null || b === null) return '';
  var diff = b - a - breakMin;
  if (diff < 0) diff = 0;
  return Math.round((diff / 60) * 100) / 100; // 時間、小数第2位
}

function toMinutes_(hhmm) {
  if (!hhmm) return null;
  var m = String(hhmm).match(/(\d{1,2}):(\d{2})/);
  if (!m) return null;
  return Number(m[1]) * 60 + Number(m[2]);
}

// 店舗別集計（確定シフトの人数・平均時給・延べ実働時間）
function getSummary() {
  var ss = getSS_();
  var staff = sheetToObjects_(ss.getSheetByName(SHEET_STAFF));
  var kintai = sheetToObjects_(ss.getSheetByName(SHEET_KINTAI));

  // 店舗ごとの在籍人数・平均時給（スタッフマスタから）
  var byStore = {};
  staff.forEach(function (s) {
    var st = s['店舗'] || '未設定';
    if (!byStore[st]) byStore[st] = { count: 0, wageSum: 0, workSum: 0 };
    byStore[st].count++;
    byStore[st].wageSum += Number(s['時給']) || 0;
  });
  // 店舗ごとの延べ実働時間（勤怠実績×スタッフの店舗）
  var staffStore = {};
  staff.forEach(function (s) { staffStore[String(s['スタッフNo'])] = s['店舗']; });
  kintai.forEach(function (k) {
    var st = staffStore[String(k['スタッフNo'])] || '未設定';
    if (!byStore[st]) byStore[st] = { count: 0, wageSum: 0, workSum: 0 };
    byStore[st].workSum += Number(k['実働時間(時間)']) || 0;
  });

  var result = [];
  Object.keys(byStore).forEach(function (st) {
    var v = byStore[st];
    result.push({
      店舗: st,
      人数: v.count,
      平均時給: v.count ? Math.round(v.wageSum / v.count) : 0,
      延べ実働時間: Math.round(v.workSum * 100) / 100
    });
  });
  return result;
}

// ===== 通知（メール） =====
function notifyManager_(store, subject, body) {
  try {
    var ss = getSS_();
    var staff = sheetToObjects_(ss.getSheetByName(SHEET_STAFF));
    var managers = staff.filter(function (s) {
      return s['店舗'] === store && s['スタッフランク'] === 'リーダー' && s['メールアドレス'];
    });
    managers.forEach(function (m) {
      MailApp.sendEmail(m['メールアドレス'], '[シフト管理] ' + subject, body);
    });
  } catch (e) { /* 通知失敗は無視（メール権限が無い場合など） */ }
}

function notifyStaff_(staffNo, subject, body) {
  try {
    var ss = getSS_();
    var staff = sheetToObjects_(ss.getSheetByName(SHEET_STAFF));
    var target = staff.filter(function (s) { return String(s['スタッフNo']) === String(staffNo) && s['メールアドレス']; });
    target.forEach(function (t) {
      MailApp.sendEmail(t['メールアドレス'], '[シフト管理] ' + subject, body);
    });
  } catch (e) { /* 無視 */ }
}

// データのスプレッドシートを開くためのURL（管理用）
function getDataUrl() {
  return getSS_().getUrl();
}
