/**
 * Roomit スコア（独立アプリ）
 * Roomit の「客室清掃 打刻データ」を開くたびに読み、スタッフごとの
 * 1時間あたり部屋数（アウト換算）を計算して表示する。
 *
 * 設定は Config.gs（リポジトリには入れない）の CONFIG で渡す。
 * スクリプト プロパティ SHEET_ID / EXCLUDE があればそちらを優先する。
 *   SHEET_ID … 打刻データのスプレッドシートID
 *   EXCLUDE  … 評価から外す人（カンマ区切り）
 */

var RULES = {
  stdOut: 50,          // アウト清掃 1室の基準分
  stdStay: 30,         // ステイ清掃 1室の基準分
  stdBed: 16,          // ベッド（アウトのみ）1室の基準分
  stdCheck: 7,         // チェック（アウトのみ）1室の基準分
  basePerHour: 1.2,    // 基準ペース＝アウト50分 → 1時間に1.2室
  breakOverMin: 360,   // この分数を超える日は休憩を引く
  breakMin: 60,
  minDays: 5,          // これ未満の出勤日数は「参考」
  inactiveDays: 14,    // 最後の出勤からこの日数を超えたら「最近出勤なし」
  firstDate: '2026-10-22', // 本格稼働日（これより前はテスト打刻）
  cleanValid: [10, 75],    // スピード計算に使う清掃分の範囲
  bedValid: [3, 40]
};

function doGet() {
  return HtmlService.createTemplateFromFile('index').evaluate()
    .setTitle('Roomit スコア')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** 画面から呼ばれる。period: 'all' | '30' | 'month' */
function getScores(period) {
  var cache = CacheService.getScriptCache();
  var key = 'scores_' + period;
  var hit = cache.get(key);
  if (hit) return JSON.parse(hit);
  var result = computeScores_(period || '30');
  try { cache.put(key, JSON.stringify(result), 120); } catch (e) {} // 2分だけ使い回す
  return result;
}

function computeScores_(period) {
  var props = PropertiesService.getScriptProperties();
  var cfg = (typeof CONFIG !== 'undefined') ? CONFIG : {};
  var sheetId = props.getProperty('SHEET_ID') || cfg.SHEET_ID;
  if (!sheetId) throw new Error('打刻データのスプレッドシートIDが設定されていません（Config.gs）');
  var ss = SpreadsheetApp.openById(sheetId);
  var exclude = (props.getProperty('EXCLUDE') || cfg.EXCLUDE || '').split(',').map(norm_).filter(String)
    .concat(['Gs', 'てすと', 'テスト']); // テスト打刻

  // 在籍状況（退職者はランキングから外す）
  var status = {};
  var staffSheet = ss.getSheetByName('スタッフ');
  if (staffSheet) {
    staffSheet.getDataRange().getValues().slice(1).forEach(function (r) {
      if (r[0]) status[norm_(r[0])] = String(r[1] || '');
    });
  }

  var values = ss.getSheetByName('打刻ログ').getDataRange().getValues();
  var head = values[0].map(String);
  var c = function (name) { var i = head.indexOf(name); if (i < 0) throw new Error('打刻ログに「' + name + '」列がありません'); return i; };
  var C = {
    date: c('日付'), kubun: c('区分'),
    bedBy: c('ベッド担当'), bedS: c('ベッド開始'), bedE: c('ベッド完了'), bedMin: c('ベッド分'),
    clBy: c('清掃担当'), clS: c('清掃開始'), clE: c('清掃完了'), clMin: c('清掃分'),
    chkBy: c('チェック者'), chkAt: c('チェック時刻')
  };

  var today = new Date();
  var todayStr = ymd_(today);
  var from = RULES.firstDate;
  if (period === '30') from = maxStr_(from, ymd_(new Date(today.getTime() - 29 * 864e5)));
  if (period === 'month') from = maxStr_(from, todayStr.slice(0, 8) + '01');

  var days = {}; // name|date -> 1日分
  var display = {};
  function day(name, d) {
    var n = norm_(name);
    if (!display[n]) display[n] = String(name).replace(/\s+/g, ' ').trim();
    var k = n + '|' + d;
    if (!days[k]) days[k] = {name: n, date: d, first: null, last: null, std: 0, stdv: 0, act: 0, chk: 0, clean: 0, out: 0, bed: 0, check: 0};
    return days[k];
  }
  function span(p, t) {
    if (!(t instanceof Date)) return;
    var m = t.getHours() * 60 + t.getMinutes();
    p.first = p.first == null ? m : Math.min(p.first, m);
    p.last = p.last == null ? m : Math.max(p.last, m);
  }

  for (var i = 1; i < values.length; i++) {
    var r = values[i];
    if (!(r[C.date] instanceof Date)) continue;
    var d = ymd_(r[C.date]);
    if (d < from || d > todayStr) continue;
    var kb = String(r[C.kubun]);
    if (kb !== 'D' && kb !== 'S') continue;

    // ベッド：ステイは基本エコなので数えない
    if (r[C.bedBy] && r[C.bedMin] !== '' && kb === 'D') {
      var pb = day(r[C.bedBy], d), mb = Number(r[C.bedMin]);
      pb.bed++; pb.std += RULES.stdBed;
      if (mb >= RULES.bedValid[0] && mb <= RULES.bedValid[1]) { pb.act += mb; pb.stdv += RULES.stdBed; }
      span(pb, r[C.bedS]); span(pb, r[C.bedE]);
    }
    // 清掃
    if (r[C.clBy] && r[C.clMin] !== '') {
      var pc = day(r[C.clBy], d), mc = Number(r[C.clMin]);
      var s = kb === 'D' ? RULES.stdOut : RULES.stdStay;
      pc.clean++; if (kb === 'D') pc.out++; pc.std += s;
      if (mc >= RULES.cleanValid[0] && mc <= RULES.cleanValid[1]) { pc.act += mc; pc.stdv += s; }
      span(pc, r[C.clS]); span(pc, r[C.clE]);
    }
  }
  // チェック：アウトだけ数える。時刻はステイ分も勤務時間の範囲に入れる
  for (var j = 1; j < values.length; j++) {
    var q = values[j];
    if (!(q[C.date] instanceof Date) || !q[C.chkBy] || !(q[C.chkAt] instanceof Date)) continue;
    var dq = ymd_(q[C.date]);
    if (dq < from || dq > todayStr) continue;
    var kq = String(q[C.kubun]);
    if (kq !== 'D' && kq !== 'S') continue;
    var pq = day(q[C.chkBy], dq), mq = q[C.chkAt].getHours() * 60 + q[C.chkAt].getMinutes();
    pq.first = pq.first == null ? mq - RULES.stdCheck : Math.min(pq.first, mq - RULES.stdCheck);
    pq.last = pq.last == null ? mq : Math.max(pq.last, mq);
    if (kq === 'D') { pq.check++; pq.chk += RULES.stdCheck; }
  }

  // 人ごとに合計
  var people = {};
  Object.keys(days).forEach(function (k) {
    var p = days[k];
    if (p.first == null) return;
    var spanMin = p.last - p.first;
    var work = Math.max(spanMin - (spanMin > RULES.breakOverMin ? RULES.breakMin : 0), 30);
    var a = people[p.name] || (people[p.name] = {key: p.name, days: 0, work: 0, std: 0, stdv: 0, act: 0, chk: 0, clean: 0, out: 0, bed: 0, check: 0, lastDate: ''});
    a.days++; a.work += work; a.std += p.std; a.stdv += p.stdv; a.act += p.act; a.chk += p.chk;
    a.clean += p.clean; a.out += p.out; a.bed += p.bed; a.check += p.check;
    if (p.date > a.lastDate) a.lastDate = p.date;
  });

  var cutoff = ymd_(new Date(today.getTime() - RULES.inactiveDays * 864e5));
  var rows = Object.keys(people).filter(function (k) { return exclude.indexOf(k) < 0; }).map(function (k) {
    var a = people[k], hours = a.work / 60, equiv = (a.std + a.chk) / RULES.stdOut;
    var st = status[k] || '';
    var role = '評価対象';
    if (st === '退職') role = '退職';
    else if (a.lastDate < cutoff) role = '最近出勤なし';
    else if (a.days < RULES.minDays) role = '参考（' + (RULES.minDays - 1) + '日以下）';
    return {
      name: display[k] || k,
      perHour: round_(equiv / hours, 2),
      rate: Math.round(equiv / hours / RULES.basePerHour * 100),
      days: a.days, hours: round_(hours, 1),
      avgHours: round_(hours / a.days, 1), avgRooms: round_(equiv / a.days, 1),
      equiv: round_(equiv, 1),
      clean: a.clean, out: a.out, bed: a.bed, check: a.check,
      speed: a.act > 0 ? Math.round(a.stdv / a.act * 100) : null,
      lastDate: a.lastDate, role: role, ranked: role === '評価対象'
    };
  });
  rows.sort(function (x, y) { return (y.ranked - x.ranked) || (y.perHour - x.perHour); });

  var rk = rows.filter(function (r) { return r.ranked; });
  var sumEq = 0, sumH = 0;
  rk.forEach(function (r) { sumEq += r.equiv; sumH += r.hours; });
  return {
    updatedAt: Utilities.formatDate(today, Session.getScriptTimeZone(), 'M/d HH:mm'),
    from: from, to: todayStr, period: period,
    base: RULES.basePerHour,
    rules: RULES,
    team: {perHour: sumH ? round_(sumEq / sumH, 2) : null, ranked: rk.length, aboveBase: rk.filter(function (r) { return r.perHour >= RULES.basePerHour; }).length},
    rows: rows
  };
}

function norm_(s) { return String(s || '').split('\n')[0].replace(/[\s　]/g, ''); }
function ymd_(d) { return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd'); }
function round_(x, n) { var f = Math.pow(10, n); return Math.round(x * f) / f; }
function maxStr_(a, b) { return a > b ? a : b; }

/** エディタで実行して動作確認する用（ログに上位5人を出す） */
function testScores() {
  var r = computeScores_('all');
  Logger.log('チーム平均 ' + r.team.perHour + '室/時間  対象 ' + r.team.ranked + '人');
  r.rows.slice(0, 5).forEach(function (x) { Logger.log(x.name + ' ' + x.perHour + ' (' + x.days + '日)'); });
}
