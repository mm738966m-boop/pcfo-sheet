/**
 * パーソナルCFO 事前シート 受信エンドポイント
 *
 * 事前シート（GitHub Pages）から送られてきた回答を
 *   1. Googleスプレッドシート（控え・必ず保存）
 *   2. Notionデータベース（トークンが設定されていれば）
 * の順に書き込みます。
 *
 * スクリプトプロパティ
 *   NOTION_TOKEN … Notionインテグレーションのトークン（ntn_ ではじまる文字列）
 *   NOTIFY_EMAIL … 受信のお知らせを送る先（省略可）
 */

var NOTION_DB_ID   = '2c3de3c3-d197-41f3-82b9-de07c65aa155';
var NOTION_VERSION = '2022-06-28';
var SHEET_NAME     = '回答';

/* ========== 受信 ========== */

function doPost(e) {
  var res = { ok: false };
  try {
    var payload = JSON.parse(e.postData.contents);
    saveToSheet_(payload);
    res.notion = sendToNotion_(payload);
    notify_(payload);
    res.ok = true;
  } catch (err) {
    res.error = String(err && err.message ? err.message : err);
    console.error(res.error);
  }
  return json_(res);
}

function doGet() {
  return json_({ ok: true, message: 'パーソナルCFO 事前シート 受信エンドポイント' });
}

function json_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ========== スプレッドシートへの控え ========== */

function saveToSheet_(payload) {
  var ss = SpreadsheetApp.openById(sheetId_());
  var sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
  var a = payload.answers || {};

  if (sh.getLastRow() === 0) {
    sh.appendRow(['受信日時', 'お名前', '連絡先', '記入率(%)', '全文']);
    sh.getRange(1, 1, 1, 5).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  sh.appendRow([
    new Date(),
    a.f_name || '',
    a.f_contact || '',
    payload.pct || 0,
    payload.text || ''
  ]);
}

function sheetId_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('SHEET_ID');
  if (id) return id;
  var ss = SpreadsheetApp.create('パーソナルCFO 事前シート 回答控え');
  props.setProperty('SHEET_ID', ss.getId());
  return ss.getId();
}

/* ========== Notionへの書き込み ========== */

function sendToNotion_(payload) {
  var token = PropertiesService.getScriptProperties().getProperty('NOTION_TOKEN');
  if (!token) return 'skipped（NOTION_TOKENが未設定です）';

  var a = payload.answers || {};
  var props = {};

  put_(props, 'お名前',   title_(a.f_name || '（お名前の記入なし）'));
  put_(props, '受付日',   { date: { start: today_() } });
  put_(props, '対応状況', { select: { name: '未対応' } });
  put_(props, '連絡先',   text_(a.f_contact));
  put_(props, '面談のご希望', text_(a.f_when));
  put_(props, '生年月日', date_(a.f_birth));
  put_(props, '性別',     select_(a.f_sex));
  put_(props, '都道府県', text_(a.f_pref));
  put_(props, '家族構成', select_(a.f_family));
  put_(props, 'お子さま', text_(kidsSummary_(a)));
  put_(props, '関心・暮らし', multi_(a.f_topic_life));
  put_(props, '関心・もしも', multi_(a.f_topic_risk));
  put_(props, '職業',     select_(a.f_job));
  put_(props, '年金の種類', select_(a.f_pension_type));
  put_(props, '年収（万円）', num_(a.f_income));
  put_(props, '配偶者年収（万円）', num_(a.f_p_income));
  put_(props, '退職予定年齢', num_(a.f_retire_age));
  put_(props, '退職金見込み（万円）', num_(a.f_taishoku));
  put_(props, '生活費（万円／月）', num_(a.f_living));
  put_(props, '住まい',   select_(a.f_housing));
  put_(props, '住居費（万円／月）', num_(a.f_rent || a.f_loan_m));
  put_(props, 'ローン残高（万円）', num_(a.f_loan_bal));
  put_(props, '備え（円／月）', num_(a.f_kotei));
  put_(props, '貯蓄・積立（万円／月）', num_(a.f_tsumitate));
  put_(props, '預貯金（万円）', num_(a.f_cash));
  put_(props, '運用資産（万円）', num_(a.f_invest));
  put_(props, '毎月の積立（円／月）', num_(a.f_invest_m));
  put_(props, '使っている制度', multi_(a.f_seido));
  put_(props, '住宅以外の借入（万円）', num_(a.f_debt));
  put_(props, '退職後の必要額（万円／月）', num_(a.f_after));
  put_(props, '記入率（％）', num_(payload.pct));

  var body = {
    parent: { database_id: NOTION_DB_ID },
    icon: { emoji: '🧭' },
    properties: props,
    children: blocks_(payload.text || '')
  };

  var r = UrlFetchApp.fetch('https://api.notion.com/v1/pages', {
    method: 'post',
    contentType: 'application/json',
    headers: {
      'Authorization': 'Bearer ' + token,
      'Notion-Version': NOTION_VERSION
    },
    payload: JSON.stringify(body),
    muteHttpExceptions: true
  });

  var code = r.getResponseCode();
  if (code >= 200 && code < 300) return 'created';
  throw new Error('Notion ' + code + ': ' + r.getContentText().slice(0, 300));
}

/* ========== Notionの値をつくる小さな部品 ========== */

function put_(o, key, value) { if (value !== null) o[key] = value; }

function title_(v)  { return { title: [{ text: { content: String(v).slice(0, 200) } }] }; }
function text_(v)   { return v ? { rich_text: [{ text: { content: String(v).slice(0, 1800) } }] } : null; }
function select_(v) { return v ? { select: { name: String(v) } } : null; }
function date_(v)   { return /^\d{4}-\d{2}-\d{2}$/.test(v || '') ? { date: { start: v } } : null; }

function num_(v) {
  if (v === '' || v === null || v === undefined) return null;
  var n = Number(v);
  return isNaN(n) ? null : { number: n };
}

function multi_(arr) {
  if (!arr || !arr.length) return null;
  return { multi_select: arr.map(function (v) { return { name: String(v) }; }) };
}

function kidsSummary_(a) {
  if (!a.f_kids) return '';
  var parts = [a.f_kids];
  for (var i = 1; i <= 5; i++) {
    var name = a['f_kid' + i + '_name'];
    var birth = a['f_kid' + i + '_birth'];
    if (name || birth) parts.push((name || '（お名前なし）') + ' ' + (birth || ''));
  }
  return parts.join(' / ');
}

/** 全文を2000字ごとの段落ブロックに割る（Notionの上限対策） */
function blocks_(text) {
  var out = [];
  var chunks = String(text).match(/[\s\S]{1,1800}/g) || [];
  for (var i = 0; i < chunks.length && i < 90; i++) {
    out.push({
      object: 'block',
      type: 'paragraph',
      paragraph: { rich_text: [{ type: 'text', text: { content: chunks[i] } }] }
    });
  }
  return out;
}

function today_() {
  return Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd');
}

/* ========== 受信のお知らせ ========== */

function notify_(payload) {
  var to = PropertiesService.getScriptProperties().getProperty('NOTIFY_EMAIL');
  if (!to) return;
  var a = payload.answers || {};
  MailApp.sendEmail({
    to: to,
    subject: '【事前シート】' + (a.f_name || 'お名前の記入なし') + ' さんから届きました',
    body: '記入率 ' + (payload.pct || 0) + '%\n連絡先 ' + (a.f_contact || '—') +
          '\n面談のご希望 ' + (a.f_when || '—') +
          '\n\n' + (payload.text || '')
  });
}

/* ========== 動作確認用 ========== */

function testPost() {
  var sample = {
    pct: 88,
    text: 'テスト送信です。',
    answers: {
      f_name: 'テスト太郎',
      f_contact: 'test@example.com',
      f_birth: '1985-12-23',
      f_sex: '男性',
      f_family: 'ご夫婦・パートナーとお子さま',
      f_kids: '2人',
      f_job: '会社員',
      f_pension_type: '厚生年金',
      f_income: '520',
      f_housing: '賃貸',
      f_rent: '11',
      f_topic_life: ['教育費', '老後のお金'],
      f_topic_risk: ['みらいのお金をふやすこと']
    }
  };
  var out = doPost({ postData: { contents: JSON.stringify(sample) } });
  console.log(out.getContent());
}
