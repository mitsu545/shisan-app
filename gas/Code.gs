/**
 * 預金の予報 — Gmail から入出金を読み取り、アプリに渡す Google Apps Script
 *
 * 読むメール（読むだけ。送信・削除・ラベル付けはしない）
 *   1. 楽天カード「お支払予定金額のご案内」 … 今月の引き落とし額と日（カード①）
 *   2. 楽天カード「カード利用のお知らせ（速報版）」 … 月ごとの利用額（カード①の見込み）
 *   2b. 楽天カード「カード利用のお知らせ（確定版）」 … 支払月つきの明細。速報と照らし合わせて、
 *       来月の請求の「明細が来た分」「お知らせだけの分」「お知らせが来ない毎月の分（投信・ガス等）」を出す
 *   3. 三井住友「ご利用のお知らせ」 … 月ごとの利用額（カード②の見込み）
 *   3b. 三井住友「お支払い金額のお知らせ」 … 今月の引き落とし額と日（カード②）
 *   4. マネーフォワードME「入金／出金のお知らせ」 … 楽天銀行の入出金（1万円以上）
 *
 * しくみ：4時間ごとに、結果をスクリプトの中に保存しておく。アプリが開いたときは、保存した結果をすぐ返す。
 *
 * 設定：①スクリプトプロパティに TOKEN（合言葉）を入れる ②エディタで setup を1回実行（毎日の自動更新が始まる）
 *
 * スプシへの記録（任意）：アプリが開くたびに、預金と総資産・株をスプシの「預金db」タブに書く（doPost）
 *   スクリプトプロパティに SHEET_ID（スプシのURLの /d/ と /edit の間）を入れる。1か月＝1行で、同じ月は上書き
 */

var DAYS_BILL = 230;  // 請求のご案内：何日前まで読むか（請求額÷利用額の比を出すのに使う）
var DAYS_HIST = 230;  // 利用額・入出金：何日前まで読むか（半年分の傾向に使う）
var DAYS_R1 = 80;     // 楽天の確定版：何日前まで読むか（支払月ごとの合計に使う）
var DAYS_PEND = 45;   // 確定版がまだ来ていない速報：何日前の利用まで数えるか（古いものは取消などとみなす）
var MAX_AGE_HOURS = 26; // 保存した結果が、これより古ければ読み直す（時間）

function doGet(e) {
  var props = PropertiesService.getScriptProperties();
  var token = props.getProperty('TOKEN');
  if (!token || !e || !e.parameter || e.parameter.token !== token) {
    return json_({ error: '合言葉が違います' });
  }
  var cached = props.getProperty('CACHE');
  if (cached) {
    try {
      var c = JSON.parse(cached);
      if (Date.now() - new Date(c.at).getTime() < MAX_AGE_HOURS * 3600000) return json_(c);
    } catch (err) { /* 読み直す */ }
  }
  return json_(refresh());
}

/* ---------- スプシ「預金db」への記録 ---------- */
var SHEET_NAME = '預金db';
var SHEET_HEAD = ['月', '預金（今日の時点）', '預金（月末）', '月末の種類', '総資産', '株', '更新日時', '楽天（今月末に残りそう）'];

/* アプリから届く：{ token, rows: [{ month:'2026-12', now, end, kind, total, stock, rakuten }] }
 * null の項目は書かない（前の値を残す） */
function doPost(e) {
  var props = PropertiesService.getScriptProperties();
  var token = props.getProperty('TOKEN'), body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return json_({ error: '送られた形が違います' }); }
  if (!token || !body || body.token !== token) return json_({ error: '合言葉が違います' });
  var id = props.getProperty('SHEET_ID');
  if (!id) return json_({ error: 'GASのスクリプトプロパティに SHEET_ID がありません' });
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return json_({ error: 'ほかの記録の途中です。少しあとで開き直してください' });
  try {
    var n = writeRows_(SpreadsheetApp.openById(id), body.rows || []);
    return json_({ ok: true, rows: n });
  } catch (err) {
    return json_({ error: String(err.message || err) });
  } finally { lock.releaseLock(); }
}

function writeRows_(ss, rows) {
  var sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) throw new Error('「' + SHEET_NAME + '」タブが見つかりません');
  sh.getRange(1, 1, 1, SHEET_HEAD.length).setValues([SHEET_HEAD]).setFontWeight('bold');   // 見出しはいつも最新の形に
  sh.getRange('A:A').setNumberFormat('@');   // 「2026-12」を日付に変えさせない
  var at = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm'), n = 0;
  rows.forEach(function (r) {
    if (!r || !/^\d{4}-\d{2}$/.test(String(r.month))) return;
    var last = sh.getLastRow(), months = last > 1 ? sh.getRange(2, 1, last - 1, 1).getDisplayValues() : [], row = -1;
    for (var i = 0; i < months.length; i++) if (months[i][0] === r.month) { row = i + 2; break; }
    if (row < 0) row = last + 1;
    var cur = row <= last ? sh.getRange(row, 1, 1, SHEET_HEAD.length).getValues()[0] : SHEET_HEAD.map(function () { return ''; });
    var val = [r.month, r.now, r.end, r.kind, r.total, r.stock, at, r.rakuten];
    for (var k = 1; k < val.length; k++) if (val[k] === null || val[k] === undefined || val[k] === '') val[k] = cur[k];
    sh.getRange(row, 1, 1, val.length).setValues([val]);
    n++;
  });
  /* 月の順に並べる（見出しの行は動かさない） */
  if (sh.getLastRow() > 2) sh.getRange(2, 1, sh.getLastRow() - 1, SHEET_HEAD.length).sort(1);
  return n;
}

/* エディタで実行して、スプシを開けるか確かめる用（読むだけ。書かない）。初回はここでスプシの許可を出す */
function testSheet() {
  var id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  var ss = SpreadsheetApp.openById(id), sh = ss.getSheetByName(SHEET_NAME);
  Logger.log(sh ? '「' + SHEET_NAME + '」タブが見つかりました（いま ' + sh.getLastRow() + ' 行）' : '「' + SHEET_NAME + '」タブがありません');
}

/* スプシ「MF_残高」タブ（Muse が毎朝マネーフォワードから書く）の、いちばん新しい日付の残高をまとめる。
 * dep＝預金・現金・電子マネー・ポイント（MFの「預金・現金」＋ポイント）、stock＝投資信託＋年金、bank＝楽天銀行 */
function readMf_() {
  try {
    var id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
    var sh = id && SpreadsheetApp.openById(id).getSheetByName('MF_残高');
    if (!sh || sh.getLastRow() < 2) return null;
    var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues(), last = '';
    var ymd = function (v) { return v instanceof Date ? Utilities.formatDate(v, 'Asia/Tokyo', 'yyyy-MM-dd') : String(v); };
    rows.forEach(function (r) { if (ymd(r[0]) > last) last = ymd(r[0]); });
    var o = { date: last, bank: null, dep: 0, stock: 0, total: 0 };
    rows.forEach(function (r) {
      if (ymd(r[0]) !== last) return;
      var kind = String(r[2]), v = Number(r[3]) || 0;
      o.total += v;
      if (kind === '投資信託' || kind === '年金') o.stock += v;
      else if (kind !== 'カード') o.dep += v;
      if (String(r[1]) === '楽天銀行') o.bank = v;
    });
    return o.bank == null ? null : o;
  } catch (e) { return null; }   /* 読めなくても、ほかの取り込みは止めない */
}

/* 支出ペース用：月ごとに「今日の日付まで（u）」と「15日まで（f）」の利用額を足す */
var PACE1 = {}, PACE2 = {};
function addDay_(o, y, m, d, a) {
  var k = y + '-' + pad_(m), today = Number(Utilities.formatDate(new Date(), 'Asia/Tokyo', 'd'));
  o[k] = o[k] || { u: 0, f: 0 };
  if (Number(d) <= today) o[k].u += a;
  if (Number(d) <= 15) o[k].f += a;
}

/* 家計簿_DB「記録」タブ：今月と来月の「去年の同じ月」に、いつもより1万円以上多かった費目（固定費は除く） */
var KB_SKIP = ['住まい', 'サブスク', '水道・光熱', '通信'];
function readKakeibo_() {
  try {
    var id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
    var sh = id && SpreadsheetApp.openById(id).getSheetByName('記録');
    if (!sh || sh.getLastRow() < 2) return null;
    var now = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM'), by = {}, months = {};
    var addM = function (ym, n) { var d = new Date(Number(ym.slice(0, 4)), Number(ym.slice(5)) - 1 + n, 1); return d.getFullYear() + '-' + pad_(d.getMonth() + 1); };
    var from = addM(now, -12);
    sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues().forEach(function (r) {
      var ym = (r[0] instanceof Date ? Utilities.formatDate(r[0], 'Asia/Tokyo', 'yyyy-MM') : String(r[0]).slice(0, 7));
      if (r[1] !== '支出' || KB_SKIP.indexOf(r[2]) >= 0 || ym < from || ym >= now) return;
      months[ym] = 1; by[r[2]] = by[r[2]] || {}; by[r[2]][ym] = (by[r[2]][ym] || 0) + (Number(r[4]) || 0);
    });
    var n = Object.keys(months).length || 1, out = {};
    [addM(now, -12), addM(now, -11)].forEach(function (ly) {
      out[addM(ly, 12)] = Object.keys(by).map(function (c) {
        var tot = 0; Object.keys(by[c]).forEach(function (k) { tot += by[c][k]; });
        return { c: c, a: by[c][ly] || 0, avg: Math.round(tot / n) };
      }).filter(function (x) { return x.a - x.avg >= 10000; }).sort(function (a, b) { return (b.a - b.avg) - (a.a - a.avg); }).slice(0, 3);
    });
    return out;   /* 例：{"2027-01":[{c:"旅行",a:61000,avg:12000}], "2027-02":[]} */
  } catch (e) { return null; }
}

/** 読み直して保存する（毎日自動で動く） */
function refresh() {
  PACE1 = {}; PACE2 = {};
  var rk = readRakuten_(), c2 = readSmbcUsage_();
  var out = {
    bills: readBills_(),
    usage: { card1: rk.usage, card2: c2 },
    r1: rk.r1,
    moves: readMoves_(),
    mf: readMf_(),
    pace: { card1: PACE1, card2: PACE2 },
    kb: readKakeibo_(),
    since: new Date(Date.now() - DAYS_HIST * 86400000).toISOString().slice(0, 10),
    at: new Date().toISOString()
  };
  ['card1', 'card2'].forEach(function (c) {   /* ペースは直近4か月分だけ残す（保存できる大きさに限りがある） */
    Object.keys(out.pace[c]).sort().reverse().slice(4).forEach(function (k) { delete out.pace[c][k]; });
  });
  var text = JSON.stringify(out);
  /* スクリプトプロパティは1つ約9KBまで。超えたら古い入出金から減らす */
  while (text.length > 8500 && out.moves.length > 10) {
    out.moves.sort(function (a, b) { return a.date < b.date ? 1 : -1; }).pop();
    text = JSON.stringify(out);
  }
  PropertiesService.getScriptProperties().setProperty('CACHE', text);
  return out;
}

/** 最初に1回だけ実行：毎日の自動更新を作る */
function setup() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'refresh') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('refresh').timeBased().everyHours(4).create();
  Logger.log(JSON.stringify(refresh(), null, 1));
}

/* 1. 楽天カードの請求額：「2026年11月合計お支払予定金額 369907円 お支払日 2026/11/27」 */
function readBills_() {
  var out = [];
  eachMessage_('from:info@mail.rakuten-card.co.jp subject:お支払予定金額', DAYS_BILL, function (body) {
    var a = body.match(/合計お支払予定金額\D*?([\d,]+)\s*円/);
    var d = body.match(/お支払日\D*?(\d{4})\/(\d{1,2})\/(\d{1,2})/);
    if (a && d) out.push({ card: 'card1', amount: num_(a[1]), due: ymd_(d[1], d[2], d[3]) });
  });
  /* 三井住友：「支払日 12月28日 今月の『…』のお支払い金額 14,331円」。年はメールの日付から */
  eachMessage_('from:statement@vpass.ne.jp subject:お支払い金額のお知らせ', DAYS_BILL, function (body, msg) {
    var m = body.match(/支払日\s*(\d{1,2})月(\d{1,2})日[\s\S]*?お支払い金額\s*([\d,]+)\s*円/);
    if (!m) return;
    var sent = msg.getDate(), y = sent.getFullYear();
    if (+m[1] < sent.getMonth() + 1) y++;   // 12月に届いた1月払い
    out.push({ card: 'card2', amount: num_(m[3]), due: ymd_(y, m[1], m[2]) });
  });
  return out;
}

/* 2. 楽天カード
 *   速報版：「■利用日: 2026/11/02 … ■利用金額: 1,234 円」→ 月ごとの利用額
 *   確定版：「■利用日 … ■利用金額: 5,634 円 ■支払月: 2026/11」→ 支払月ごとの合計
 *   同じ金額で利用日が4日以内なら同じ買い物とみなし、照らし合わせる
 *     conf[支払月] … 確定版の合計（明細が来た分）
 *     fix[支払月]  … 速報が来なかった確定版の合計（投信積立・ガス・水道など毎月の自動払い）
 *     pend         … 確定版がまだ来ていない速報 [{d:利用日, a:金額}] */
function readRakuten_() {
  var usage = {}, quick = [], limit = Date.now() - (DAYS_R1 + 20) * 86400000;
  eachMessage_('from:info@mail.rakuten-card.co.jp subject:速報版', DAYS_HIST, function (body, msg) {
    var re = /■利用日[\s:：]*(\d{4})\/(\d{1,2})\/(\d{1,2})[\s\S]*?■利用金額[\s:：]*([\d,]+)/g, m;
    while ((m = re.exec(body)) !== null) {
      add_(usage, m[1], m[2], num_(m[4]));
      addDay_(PACE1, m[1], m[2], m[3], num_(m[4]));
      if (msg.getDate().getTime() > limit) quick.push({ d: ymd_(m[1], m[2], m[3]), a: num_(m[4]) });
    }
  });
  var conf = {}, fix = {}, used = [];
  eachMessage_('from:info@mail.rakuten-card.co.jp subject:本人ご利用分 -subject:速報版', DAYS_R1, function (body) {
    var re = /■利用日[\s:：]*(\d{4})\/(\d{1,2})\/(\d{1,2})[\s\S]*?■利用金額[\s:：]*([\d,]+)\s*円[\s\S]*?■支払月[\s:：]*(\d{4})\/(\d{1,2})/g, m;
    while ((m = re.exec(body)) !== null) {
      var d = ymd_(m[1], m[2], m[3]), a = num_(m[4]), pay = m[5] + '-' + pad_(m[6]);
      conf[pay] = (conf[pay] || 0) + a;
      var hit = -1;
      for (var i = 0; i < quick.length; i++) {
        if (!used[i] && quick[i].a === a && Math.abs(days_(quick[i].d) - days_(d)) <= 4) { hit = i; break; }
      }
      if (hit >= 0) used[hit] = true; else fix[pay] = (fix[pay] || 0) + a;
    }
  });
  var from = new Date(Date.now() - DAYS_PEND * 86400000).toISOString().slice(0, 10);
  var pend = quick.filter(function (q, i) { return !used[i] && q.d >= from; });
  return { usage: usage, r1: { conf: conf, fix: fix, pend: pend } };
}

/* 3. 三井住友の利用通知：「◇利用日：2026/11/14 13:41 … ◇利用金額：4,175円」を月ごとに合計 */
function readSmbcUsage_() {
  var sum = {};
  eachMessage_('from:statement@vpass.ne.jp subject:ご利用のお知らせ', DAYS_HIST, function (body) {
    var m = body.match(/利用日時?[\s:：]*(\d{4})\/(\d{1,2})\/(\d{1,2})[\s\S]*?([\d,]+)\s*円/);
    if (m) { add_(sum, m[1], m[2], num_(m[4])); addDay_(PACE2, m[1], m[2], m[3], num_(m[4])); }
  });
  return sum;
}

/* 4. マネーフォワードの通知：「金融機関 楽天銀行 入金日 2026年11月13日 入金額 322890円」 */
function readMoves_() {
  var out = [];
  eachMessage_('subject:"Money Forward ME" (入金のお知らせ OR 出金のお知らせ)', DAYS_HIST, function (body, msg) {
    var m = body.match(/金融機関\s*(\S+)\s*(入金|出金)日\s*(\d{4})年(\d{1,2})月(\d{1,2})日\s*(?:入金|出金)額\s*([\d,]+)\s*円/);
    if (m && m[1] === '楽天銀行') {
      out.push({ id: msg.getId(), dir: m[2] === '入金' ? 1 : -1, date: ymd_(m[3], m[4], m[5]), amount: num_(m[6]) });
    }
  }, true);
  return out;
}

/* ---------- 共通 ---------- */
/* html を true にすると、HTMLメールの本文（タグを除いた文字）で読む */
function eachMessage_(query, days, fn, html) {
  var q = query + ' newer_than:' + days + 'd';
  for (var start = 0; start < 500; start += 100) {
    var threads = GmailApp.search(q, start, 100);
    if (!threads.length) break;
    threads.forEach(function (th) {
      th.getMessages().forEach(function (msg) { fn(html ? htmlText_(msg.getBody()) : msg.getPlainBody().replace(/\s+/g, ' '), msg); });
    });
    if (threads.length < 100) break;
  }
}
function htmlText_(h) {
  return String(h).replace(/<(style|script)[\s\S]*?<\/\1>/gi, ' ').replace(/<[^>]*>/g, ' ')
    .replace(/&nbsp;/g, ' ').replace(/&yen;/g, '円').replace(/&amp;/g, '&').replace(/\s+/g, ' ');
}
function add_(sum, y, mo, v) { var k = y + '-' + pad_(mo); sum[k] = (sum[k] || 0) + v; }
function num_(s) { return parseInt(String(s).replace(/,/g, ''), 10) || 0; }
function pad_(n) { n = +n; return (n < 10 ? '0' : '') + n; }
function ymd_(y, m, d) { return y + '-' + pad_(m) + '-' + pad_(d); }
function days_(ymd) { var p = ymd.split('-'); return Date.UTC(+p[0], +p[1] - 1, +p[2]) / 86400000; }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* エディタで実行して、ログで読み取り結果を確かめる用（保存はしない） */
function test() {
  var rk = readRakuten_();
  Logger.log(JSON.stringify({ bills: readBills_(), usage: { card1: rk.usage, card2: readSmbcUsage_() }, r1: rk.r1, moves: readMoves_(), mf: readMf_(), pace: { card1: PACE1, card2: PACE2 }, kb: readKakeibo_() }, null, 1));
}
