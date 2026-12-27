/**
 * Floralway 線上預約系統 — Google Apps Script 後端（第 2 版，2026-12-28）
 *
 * 綁定在「【勿刪除】Floralway預約系統_資料庫」試算表。新舊兩個預約頁共用同一個網址。
 *
 * 指令碼屬性（專案設定 > 指令碼屬性）：
 *   LINE_CHANNEL_ACCESS_TOKEN、CALENDAR_ID、PAYMENT_BANK_NAME、PAYMENT_BANK_ACCOUNT（原本就有）
 *   OWNER_LINE_ID、APP_SECRET（執行一次 setupV2 會自動產生）
 * 帳號、權杖只放在指令碼屬性，不要寫進這個檔案，也不要上傳到公開的 GitHub。
 */

// ===================== 設定 =====================

var SHEET_NAMES = { SERVICES: '服務設定', BOOKINGS: '預約紀錄', NOTIFICATIONS: '通知記錄' };
var PAGE_URL = 'https://floralway.github.io/floralway-booking/new/';
var API_URL = 'https://script.google.com/macros/s/AKfycby_d8CbhHDwuHblWqkVnzvVUyzlN4g3bxHoKcnj5Fm_IrpoiEIczcxETIkx6j9dUU7d/exec';
var IMG_URL = PAGE_URL + 'line/';
var IMG_VER = '?v=1';
var TZ = 'Asia/Taipei';
var START_TIMES = ['10:00', '11:30', '13:30', '15:00', '16:30', '18:00'];
var LATEST_END = 21 * 60 + 30;          // 服務最晚 21:30 結束
var MIN_DAYS = 3, MAX_DAYS = 60;        // 最早約 3 天後，最晚約 60 天後
var BUFFER = 30, HOME_BUFFER = 60;      // 前後緩衝（分鐘）；到府 60 分鐘
var AWAY_DAY = ['09:00', '21:30'];      // 外縣市：整天保留
var HOLD_HOURS = 24;
var HOME_PREFIX = '到府：', STUDIO = '台中工作室';
var EAST = /宜蘭|花蓮|[台臺]東|東部/;
var EXTRA_COLUMNS = ['Email', '行程邀請Email', '陪購表單', '穿搭困擾', '想了解的方案', '車馬費', '提醒_成立已發送', '提醒_對帳已通知'];

function getSS_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function getSheet_(name) {
  var sh = getSS_().getSheetByName(name);
  if (!sh) throw new Error('找不到分頁：' + name);
  return sh;
}
function prop_(key) { return PropertiesService.getScriptProperties().getProperty(key) || ''; }

/** 只需執行一次：補上新欄位、產生安全碼、記住 Evelyn 的 LINE */
function setupV2() {
  var sh = getSheet_(SHEET_NAMES.BOOKINGS);
  ensureColumns_(sh);
  var p = PropertiesService.getScriptProperties();
  if (!p.getProperty('APP_SECRET')) p.setProperty('APP_SECRET', Utilities.getUuid() + Utilities.getUuid());
  if (!p.getProperty('OWNER_LINE_ID')) {
    var t = readTable_(sh);
    for (var i = 0; i < t.rows.length; i++) {
      if (t.rows[i]['LINE顯示名稱'] === 'Evelyn H.' && t.rows[i]['LINE_userId']) {
        p.setProperty('OWNER_LINE_ID', t.rows[i]['LINE_userId']);
        break;
      }
    }
  }
  Logger.log('安全碼：' + (prop_('APP_SECRET') ? '好了' : '沒有') + '｜Evelyn LINE：' + (prop_('OWNER_LINE_ID') ? '好了' : '沒有') +
    '｜LINE 權杖：' + (prop_('LINE_CHANNEL_ACCESS_TOKEN') ? '有' : '沒有') + '｜檢查的行事曆：' + busyCalendars_().map(function (c) { return c.getName(); }).join('、') +
    '｜預約寫入：' + getCalendar_().getName());
}

function ensureColumns_(sh) {
  var header = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0];
  EXTRA_COLUMNS.forEach(function (c) {
    if (header.indexOf(c) === -1) { header.push(c); sh.getRange(1, header.length).setValue(c); }
  });
}

/** 讀成物件陣列；一律讀「顯示文字」，日期與時段才不會被試算表轉掉 */
function readTable_(sh) {
  var v = sh.getDataRange().getDisplayValues(), header = v[0], rows = [];
  for (var r = 1; r < v.length; r++) {
    var o = { _row: r + 1 };
    header.forEach(function (h, i) { if (h) o[h] = v[r][i]; });
    rows.push(o);
  }
  return { header: header, rows: rows };
}
function setCell_(sh, header, row, col, value) {
  var i = header.indexOf(col);
  if (i === -1) throw new Error('找不到欄位：' + col);
  sh.getRange(row, i + 1).setValue(value);
}
function findBooking_(id) {
  var sh = getSheet_(SHEET_NAMES.BOOKINGS), t = readTable_(sh);
  for (var i = 0; i < t.rows.length; i++) if (t.rows[i]['預約編號'] === id) return { sh: sh, header: t.header, b: t.rows[i] };
  return null;
}
/** 客人自己打的字：避免被當成公式，也保留開頭的 0 */
function text_(s, max) {
  s = String(s === undefined || s === null ? '' : s).replace(/[\u0000-\u0009\u000b-\u001f]/g, ' ').trim().slice(0, max || 200);
  return s ? "'" + s : '';
}

function token_(id, role) {
  var secret = prop_('APP_SECRET');
  if (!secret) throw new Error('尚未執行 setupV2');
  var sig = Utilities.computeHmacSha256Signature(role + '|' + id, secret);
  return Utilities.base64EncodeWebSafe(sig).replace(/=+$/, '').slice(0, 24);
}
function checkToken_(id, role, k) { return !!id && !!k && token_(id, role) === k; }
function manageUrl_(id) { return PAGE_URL + '?b=' + encodeURIComponent(id) + '&k=' + token_(id, 'c'); }

// ===================== HTTP 進入點 =====================

function doGet(e) {
  var q = e.parameter;
  if (q.action === 'owner') return ownerPage_(q.b, q.k, q.do);
  try {
    switch (q.action) {
      case 'services': return json_(getActiveServices_());
      case 'busyslots': return json_(getBusySlots_(q.start, q.end));
      case 'paymentinfo': return json_({ bankName: prop_('PAYMENT_BANK_NAME'), bankAccount: prop_('PAYMENT_BANK_ACCOUNT') });
      case 'avail': return json_(getAvail_(q.svc, q.city, q.month));
      case 'booking': return json_(getBooking_(q.b, q.k));
      default: return json_({ error: '未知的 action：' + (q.action || '') });
    }
  } catch (err) { return json_({ error: String(err) }); }
}

function doPost(e) {
  try {
    var body = JSON.parse(e.postData.contents);
    switch (body.action || 'submit') {
      case 'submit': return json_(submitBooking_(body));
      case 'last5': return json_(saveLast5_(body));
      case 'prep': return json_(savePrep_(body));
      case 'sync': return json_(saveSync_(body));
      default: return json_({ success: false, error: '未知的 action：' + body.action });
    }
  } catch (err) { return json_({ success: false, error: String(err) }); }
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

// ===================== 服務設定 =====================

function getActiveServices_() {
  var v = getSheet_(SHEET_NAMES.SERVICES).getDataRange().getValues(), h = v[0], list = [];
  for (var r = 1; r < v.length; r++) {
    var o = {};
    h.forEach(function (x, i) { o[x] = v[r][i]; });
    if (!o['服務代碼'] || String(o['是否上架']).toUpperCase() !== 'TRUE') continue;
    list.push({
      code: o['服務代碼'], name: o['服務名稱'], desc: o['說明文字'] || '', price: o['服務價格'] || '',
      deposit: Number(o['訂金金額']) || 0, durationMinutes: Number(o['服務時長（分鐘）']) || 0,
      regions: o['可服務區域'] || '', requires: o['必選搭配服務代碼'] || ''
    });
  }
  return { services: list };
}
function serviceMap_() {
  var m = {};
  getActiveServices_().services.forEach(function (s) { m[s.code] = s; });
  return m;
}
function serviceNames_(codes, m) {
  return String(codes || '').split('、').filter(String).map(function (c) { return m[c] ? m[c].name : c; }).join('、');
}
function duration_(codes, m) {
  return String(codes || '').split('、').reduce(function (n, c) { return n + (m[c] ? m[c].durationMinutes : 0); }, 0) || 90;
}

// ===================== 日期時間 =====================

function at_(date, time) { return new Date(date + 'T' + time + ':00+08:00'); }
function ymd_(d) { return Utilities.formatDate(d, TZ, 'yyyy-MM-dd'); }
function normDate_(s) {
  var m = String(s || '').match(/(\d{4})\D(\d{1,2})\D(\d{1,2})/);
  return m ? m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2) : '';
}
function normTime_(s) {
  var m = String(s || '').match(/(\d{1,2}):(\d{2})/);
  return m ? ('0' + m[1]).slice(-2) + ':' + m[2] : '';
}
function weekday_(date) { return new Date(date + 'T00:00:00Z').getUTCDay(); }
function showDate_(s) {
  var d = normDate_(s);
  return d ? Number(d.slice(5, 7)) + ' 月 ' + Number(d.slice(8)) + ' 日（' + '日一二三四五六'.charAt(weekday_(d)) + '）' : '';
}
function showTime_(s, min) {
  var t = normTime_(s);
  if (!t) return '';
  var e = Number(t.slice(0, 2)) * 60 + Number(t.slice(3)) + min;
  return t + ' – ' + ('0' + Math.floor(e / 60)).slice(-2) + ':' + ('0' + e % 60).slice(-2);
}
function daysFromToday_(date) { return Math.round((at_(date, '00:00') - at_(ymd_(new Date()), '00:00')) / 864e5); }

// ===================== 行事曆與可預約時段 =====================

function getCalendar_() {
  var id = prop_('CALENDAR_ID'), cal = id ? CalendarApp.getCalendarById(id) : null;
  return cal || CalendarApp.getDefaultCalendar();
}
function busyCalendars_() {
  var own = getCalendar_(), seen = {}, list = [];
  [own].concat(CalendarApp.getAllCalendars()).forEach(function (c) {
    var id = c.getId();
    if (seen[id] || /#(holiday|contacts)@|addressbook/.test(id)) return;
    seen[id] = 1; list.push(c);
  });
  return list;
}
/** 整天行程標「有空」通常不擋；但服務／陪跑／講座／帶狀課程這幾本的整天行程一律當作有事 */
function busyEvents_(from, to) {
  var out = [];
  busyCalendars_().forEach(function (c) {
    var work = /服務|陪跑|講座|課程/.test(c.getName());
    c.getEvents(from, to).forEach(function (ev) {
      var free = false;
      try { free = ev.getTransparency() === CalendarApp.EventTransparency.TRANSPARENT; } catch (err) {}
      var allDay = ev.isAllDayEvent();
      if (free && !(work && allDay)) return;
      try { if (ev.getMyStatus() === CalendarApp.GuestStatus.NO) return; } catch (err) {}
      out.push({ s: (allDay ? ev.getAllDayStartDate() : ev.getStartTime()).getTime(), e: (allDay ? ev.getAllDayEndDate() : ev.getEndTime()).getTime() });
    });
  });
  return out;
}
function isAway_(city) {
  city = String(city || '');
  if (!city || city === STUDIO) return false;
  return !/^(到府：)?[台臺]中/.test(city);
}
/** 這個服務在這個時間，需要整段空著的範圍 */
function neededRange_(date, time, city, min) {
  if (isAway_(city)) return { s: at_(date, AWAY_DAY[0]).getTime(), e: at_(date, AWAY_DAY[1]).getTime() };
  var b = String(city || '').indexOf(HOME_PREFIX) === 0 ? HOME_BUFFER : BUFFER, s = at_(date, time).getTime();
  return { s: s - b * 6e4, e: s + (min + b) * 6e4 };
}
function isFree_(range, busy) { return !busy.some(function (x) { return range.s < x.e && range.e > x.s; }); }
function slotOk_(date, time, min) {
  var n = daysFromToday_(date), m = Number(time.slice(0, 2)) * 60 + Number(time.slice(3)) + min;
  return n >= MIN_DAYS && n <= MAX_DAYS && weekday_(date) !== 0 && START_TIMES.indexOf(time) !== -1 && m <= LATEST_END;
}

function getAvail_(code, city, month) {
  var s = serviceMap_()[code];
  if (!s || !s.durationMinutes) return { error: '找不到服務：' + code };
  if (!/^\d{4}-\d{2}$/.test(month || '')) return { error: 'month 格式錯誤' };
  city = String(city || '').slice(0, 60);
  var y = Number(month.slice(0, 4)), mo = Number(month.slice(5)), last = new Date(Date.UTC(y, mo, 0)).getUTCDate();
  var from = at_(month + '-01', '00:00'), busy = busyEvents_(from, new Date(from.getTime() + last * 864e5)), days = {};
  for (var d = 1; d <= last; d++) {
    var date = month + '-' + ('0' + d).slice(-2);
    var ok = START_TIMES.filter(function (t) { return slotOk_(date, t, s.durationMinutes) && isFree_(neededRange_(date, t, city, s.durationMinutes), busy); });
    if (ok.length) days[date] = ok;
  }
  return { days: days };
}

/** 舊預約頁用 */
function getBusySlots_(start, end) {
  if (!start || !end) return { error: '缺少 start 或 end 參數' };
  var from = at_(start, '00:00'), to = new Date(at_(end, '00:00').getTime() + 864e5);
  var busy = busyEvents_(from, to).map(function (b) { return { start: new Date(b.s).toISOString(), end: new Date(b.e).toISOString(), allDay: false }; });
  for (var t = from.getTime(); t < to.getTime(); t += 864e5) {
    if (weekday_(ymd_(new Date(t))) === 0) busy.push({ start: new Date(t).toISOString(), end: new Date(t + 864e5 - 1).toISOString(), allDay: true });
  }
  return { busy: busy };
}

/** 保留時段：行程寫實際服務時間；外縣市另外加一筆擋住整天。回傳事件 ID（多筆用空格分開） */
function createHold_(name, svcName, date, time, city, min) {
  var cal = getCalendar_(), s = at_(date, time);
  var ids = [cal.createEvent('[保留] ' + name + '－' + svcName, s, new Date(s.getTime() + min * 6e4), { location: city || '' }).getId()];
  if (isAway_(city)) ids.push(cal.createEvent('[外縣市整天] ' + name + '－' + city, at_(date, AWAY_DAY[0]), at_(date, AWAY_DAY[1])).getId());
  return ids.join(' ');
}
function eachEvent_(ids, fn) {
  var cal = getCalendar_();
  String(ids || '').split(' ').filter(String).forEach(function (id, i) {
    try { var ev = cal.getEventById(id); if (ev) fn(ev, i); } catch (err) { Logger.log('行事曆：' + err); }
  });
}

// ===================== 預約送出（新舊兩版共用） =====================

function submitBooking_(body) {
  var v2 = body.v === 2, m = serviceMap_(), codes = (body.services || []).map(String);
  if (!body.name || !codes.length) return { success: false, error: '缺少必要欄位（稱呼／服務）' };
  if (!body.phone && !body.email) return { success: false, error: '請留下手機或 Email' };
  for (var i = 0; i < codes.length; i++) {
    if (!m[codes[i]]) return { success: false, error: '找不到服務：' + codes[i] };
    if (!v2 && m[codes[i]].requires && codes.indexOf(m[codes[i]].requires) === -1) return { success: false, error: '選擇「' + m[codes[i]].name + '」時，必須同時選擇預諮詢' };
  }
  var deposit = codes.reduce(function (n, c) { return n + m[c].deposit; }, 0), joined = codes.join('、');
  var city = v2 ? String(body.city || '') : (body.regions || []).join('、');
  var min = duration_(joined, m), names = serviceNames_(joined, m), last5 = /^\d{5}$/.test(body.last5Digits || '') ? body.last5Digits : '';
  var date = normDate_(body.date), time = normTime_(body.time);
  if (deposit > 0 && (!date || !time || !city)) return { success: false, error: '請選擇地點、日期和時段' };

  var id = 'B' + Utilities.formatDate(new Date(), TZ, 'yyMMddHHmmss') + Math.floor(Math.random() * 90 + 10);
  var saved = withLock_(function () {
    var eventId = '';
    if (deposit > 0) {
      if (weekday_(date) === 0) return { error: '週日無法預約，請選擇其他日期' };
      if (v2 && !slotOk_(date, time, min)) return { error: '這個時段不能約了，換一個時間好嗎', taken: true };
      var r = neededRange_(date, time, city, min);
      if (!isFree_(r, busyEvents_(new Date(r.s), new Date(r.e)))) return { error: '這個時段剛剛被約走了，換一個時間好嗎', taken: true };
      eventId = createHold_(String(body.name).slice(0, 30), names, date, time, city, min);
    }
    var fee = '';
    if (codes[0] === 'SHOPPING' && isAway_(city)) fee = EAST.test(city) ? '東部另外報價' : '3000';
    if (codes[0] === 'CLOSET' && city.indexOf(HOME_PREFIX) === 0) fee = '另外核算';
    var row = {
      '預約編號': id, '姓名': text_(body.name, 30), '電話': text_(body.phone, 20), 'Email': text_(body.email, 80),
      '生日': text_(normDate_(body.birthday)), '服務區域': text_(city, 60), '服務項目': joined, '訂金金額': deposit,
      '預約日期': text_(date), '預約時段': text_(time), '付款方式': deposit > 0 ? '轉帳' : '', '匯款後五碼': text_(last5),
      'LINE_userId': /^U[0-9a-f]{32}$/.test(body.lineUserId || '') ? body.lineUserId : '', 'LINE顯示名稱': text_(body.lineDisplayName, 40),
      '填單時間': new Date(), '狀態': last5 ? '待對帳' : '待確認', '日曆事件ID': eventId, '備註': text_(body.note, 300),
      '穿搭困擾': text_(body.worry, 100), '想了解的方案': text_(body.interest, 40), '車馬費': fee
    };
    var sh = getSheet_(SHEET_NAMES.BOOKINGS);
    ensureColumns_(sh);
    var header = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0];
    sh.appendRow(header.map(function (h) { return row[h] === undefined ? '' : row[h]; }));
    SpreadsheetApp.flush();
    return {};
  });
  if (saved.error) return { success: false, error: saved.error, taken: !!saved.taken };

  if (deposit > 0) {
    try {
      var f = findBooking_(id);
      if (last5) notifyOwner_(f, m); else sendCard_(f.b, 'received', m, '收到預約（保留 24 小時）');
    } catch (err) { Logger.log('通知失敗：' + err); }
  }
  return { success: true, bookingId: id, totalDeposit: deposit, k: token_(id, 'c'), linked: !!body.lineUserId };
}

// ===================== 客人之後補填：後五碼、陪購表單、行程邀請 =====================

function clientBooking_(body) {
  if (!checkToken_(body.b, 'c', body.k)) return { error: '連結不完整，請從 LINE 的提醒重新打開' };
  return findBooking_(body.b) || { error: '找不到這筆預約' };
}
function getBooking_(id, k) {
  var f = clientBooking_({ b: id, k: k });
  if (f.error) return f;
  var b = f.b, m = serviceMap_(), prep = null;
  try { prep = b['陪購表單'] ? JSON.parse(b['陪購表單'].slice(b['陪購表單'].indexOf('{'))) : null; } catch (err) {}
  return { booking: {
    id: id, status: b['狀態'], name: b['姓名'], svc: b['服務項目'], svcName: serviceNames_(b['服務項目'], m), city: b['服務區域'],
    date: normDate_(b['預約日期']), time: normTime_(b['預約時段']), min: duration_(b['服務項目'], m), deposit: Number(b['訂金金額'].replace(/,/g, '')) || 0,
    fee: b['車馬費'], hasLast5: !!b['匯款後五碼'], sync: b['行程邀請Email'], prep: prep
  } };
}
function saveLast5_(body) {
  if (!/^\d{5}$/.test(body.last5 || '')) return { success: false, error: '要填五個數字喔' };
  return withLock_(function () {
    var f = clientBooking_(body);
    if (f.error) return { success: false, error: f.error };
    if (f.b['狀態'] === '已釋出') return { success: false, error: '保留時間已經過了，請直接在官方 LINE 跟我說' };
    if (f.b['狀態'] === '已確認') return { success: true, done: true };
    if (f.b['匯款後五碼'] === body.last5) return { success: true };
    setCell_(f.sh, f.header, f.b._row, '匯款後五碼', "'" + body.last5);
    setCell_(f.sh, f.header, f.b._row, '狀態', '待對帳');
    SpreadsheetApp.flush();
    f.b['匯款後五碼'] = body.last5;
    try { notifyOwner_(f, serviceMap_()); } catch (err) { Logger.log(err); }
    return { success: true };
  });
}
function savePrep_(body) {
  var p = body.prep || {}, s = function (x, n) { return String(x || '').slice(0, n); };
  var arr = function (x) { return (Array.isArray(x) ? x : []).slice(0, 8).map(function (v) { return s(v, 20); }); };
  var d = {}; Object.keys(p.d || {}).slice(0, 8).forEach(function (k) { var n = Math.min(20, Math.max(0, Number(p.d[k]) || 0)); if (n) d[s(k, 10)] = n; });
  var c = { am: s(p.am, 10), a: s(p.a, 80), b: s(p.b, 300), c: arr(p.c), ct: s(p.ct, 80), d: d, dt: s(p.dt, 80), e: arr(p.e), et: s(p.et, 80), r: arr(p.r) };
  var extra = (c.e.length > 1 ? c.r : c.e).map(function (v, i) { return (c.e.length > 1 ? (i + 1) + '. ' : '') + (v === '其他配件' && c.et ? c.et : v); }).join(' ');
  var rows = [['預算', c.am + ' ' + c.a], ['品牌', c.b || '沒有特別偏好'], ['目的', c.c.concat(c.ct || []).join('、')],
    ['品項', Object.keys(d).map(function (k) { return k + ' ' + d[k] + (k === '完整穿搭' ? ' 套' : ' 件'); }).concat(c.dt || []).join('、')], ['其他', extra || '沒有']];
  var txt = rows.map(function (r) { return r.join('：'); }).join('\n');
  return withLock_(function () {
    var f = clientBooking_(body);
    if (f.error) return { success: false, error: f.error };
    var old = f.b['陪購表單'], cell = txt.replace(/[{}]/g, ' ') + '\n\n（系統用）' + JSON.stringify(c);
    if (old === cell) return { success: true };                 // 內容沒變就不重複通知
    setCell_(f.sh, f.header, f.b._row, '陪購表單', text_(cell, 4000));
    try {
      f.b._prep = rows;
      var to = prop_('OWNER_LINE_ID'), ok = to ? push_(to, card_(f.b, old ? 'prepEdit' : 'prep', serviceMap_())) : false;
      logNotification_(f.b['預約編號'], f.b['姓名'], to, old ? '通知 Evelyn 陪購表單（更新）' : '通知 Evelyn 陪購表單', ok, ok ? '' : '發送失敗');
    } catch (err) { Logger.log('陪購表單通知：' + err); }
    return { success: true };
  });
}
function saveSync_(body) {
  var mail = String(body.email || '').trim();
  if (mail && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(mail)) return { success: false, error: 'Email 好像不完整，再看一下' };
  return withLock_(function () {
    var f = clientBooking_(body);
    if (f.error) return { success: false, error: f.error };
    setCell_(f.sh, f.header, f.b._row, '行程邀請Email', text_(mail, 80));
    if (mail && f.b['狀態'] === '已確認' && f.b['行程邀請Email'] !== mail) {
      f.b['行程邀請Email'] = mail;
      SpreadsheetApp.flush();
      finalizeEvent_(f, serviceMap_());
    }
    return { success: true };
  });
}

// ===================== 確認到帳 → 預約成立 =====================

/** 行程改成正式；客人要同步行事曆的話，重建一筆並寄出邀請 */
function finalizeEvent_(f, m) {
  var b = f.b, name = b['姓名'], svc = serviceNames_(b['服務項目'], m), mail = b['行程邀請Email'], date = normDate_(b['預約日期']), time = normTime_(b['預約時段']);
  if (!mail || !date || !time) {
    eachEvent_(b['日曆事件ID'], function (ev, i) { if (i === 0) ev.setTitle(name + '－' + svc); });
    return;
  }
  var s = at_(date, time), ev = getCalendar_().createEvent('質穎形象顏究室®｜' + svc + '（' + name + '）', s, new Date(s.getTime() + duration_(b['服務項目'], m) * 6e4),
    { location: b['服務區域'], guests: mail, sendInvites: true, description: '需要改期或有任何問題，請在官方 LINE @599orvei 跟我說。' });
  var ids = String(b['日曆事件ID'] || '').split(' ').filter(String);
  if (ids[0]) eachEvent_(ids[0], function (old) { old.deleteEvent(); });
  ids[0] = ev.getId();
  setCell_(f.sh, f.header, b._row, '日曆事件ID', ids.join(' '));
}

function confirmBooking_(id) {
  return withLock_(function () {
    var f = findBooking_(id), m = serviceMap_();
    if (!f) return { error: '找不到這筆預約' };
    if (f.b['提醒_成立已發送']) return { already: true, b: f.b };
    if (f.b['狀態'] === '已釋出' && !String(f.b['日曆事件ID'] || '')) {
      f.b['日曆事件ID'] = createHold_(f.b['姓名'], serviceNames_(f.b['服務項目'], m), normDate_(f.b['預約日期']), normTime_(f.b['預約時段']), f.b['服務區域'], duration_(f.b['服務項目'], m));
      setCell_(f.sh, f.header, f.b._row, '日曆事件ID', f.b['日曆事件ID']);
    }
    if (f.b['狀態'] !== '已確認') setCell_(f.sh, f.header, f.b._row, '狀態', '已確認');
    if (!f.b['確認到帳時間']) setCell_(f.sh, f.header, f.b._row, '確認到帳時間', new Date());
    setCell_(f.sh, f.header, f.b._row, '提醒_成立已發送', new Date());
    SpreadsheetApp.flush();
    try { finalizeEvent_(f, m); } catch (err) { Logger.log('行程更新失敗：' + err); }
    var sent = sendCard_(f.b, 'confirmed', m, '預約成立');
    return { ok: true, sent: sent, b: f.b };
  });
}

/** 安裝式觸發條件（編輯文件時）：在試算表填「確認到帳時間」，或把狀態改成「已確認」 */
function onDepositTimeEdit(e) {
  try {
    var sh = e.range.getSheet(), row = e.range.getRow();
    if (sh.getName() !== SHEET_NAMES.BOOKINGS || row === 1) return;
    var header = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0], col = header[e.range.getColumn() - 1], v = e.range.getDisplayValue();
    if ((col === '確認到帳時間' && v) || (col === '狀態' && v === '已確認')) confirmBooking_(sh.getRange(row, header.indexOf('預約編號') + 1).getDisplayValue());
  } catch (err) { Logger.log('onDepositTimeEdit：' + err); }
}
function confirmSelectedBooking() {
  var ui = SpreadsheetApp.getUi(), row = SpreadsheetApp.getActiveRange().getRow(), sh = getSheet_(SHEET_NAMES.BOOKINGS);
  if (row === 1 || SpreadsheetApp.getActiveSheet().getName() !== SHEET_NAMES.BOOKINGS) { ui.alert('請先在「預約紀錄」選取一筆預約'); return; }
  var t = readTable_(sh).rows[row - 2], r = t && confirmBooking_(t['預約編號']);
  ui.alert(!r || r.error ? '找不到這筆預約' : r.already ? '這筆之前已經確認過了' : r.sent ? '已確認，LINE 通知已送出' : '已確認，但客人沒有綁定 LINE，請自行聯絡');
}

// ===================== Evelyn 的對帳頁（從 LINE 卡片打開） =====================

function ownerPage_(id, k, what) {
  var f = null;
  try { f = checkToken_(id, 'o', k) ? findBooking_(id) : null; } catch (err) {}
  var esc = function (s) { return String(s || '').replace(/[&<>"']/g, function (c) { return '&#' + c.charCodeAt(0) + ';'; }); };
  var body;
  if (!f) body = '<h1>連結不完整</h1><p>請從 LINE 的對帳通知重新打開</p>';
  else {
    var b = f.b, m = serviceMap_();
    body = '<h1>' + esc(b['姓名']) + ' 的訂金</h1><dl>' + [['後五碼', b['匯款後五碼']], ['訂金', '$' + b['訂金金額']], ['服務', serviceNames_(b['服務項目'], m)], ['日期', showDate_(b['預約日期'])], ['時間', normTime_(b['預約時段'])], ['目前狀態', b['狀態']]]
      .map(function (r) { return '<div><dt>' + r[0] + '</dt><dd>' + esc(r[1]) + '</dd></div>'; }).join('') + '</dl><div id="a">' +
      (b['提醒_成立已發送'] ? '<p>這筆已經確認過了</p>' : (what === 'no' ? '<button class="p" onclick="go(\'no\')">還沒收到，先繼續保留</button><button onclick="go(\'paid\')">已到帳</button>' : '<button class="p" onclick="go(\'paid\')">確認已到帳</button><button onclick="go(\'no\')">還沒收到</button>')) + '</div>';
  }
  return HtmlService.createHtmlOutput('<style>body{margin:0;background:#f6e3d3;color:#4a3329;font:18px/1.6 "PingFang TC","Noto Sans TC",sans-serif}main{max-width:440px;margin:0 auto;padding:28px 18px}section{background:#fffaf4;border:2px solid #6b4433;border-radius:26px;padding:22px}h1{font-size:25px;margin:0 0 12px}dl{margin:0}dl div{display:grid;grid-template-columns:5em 1fr;padding:8px 0;border-bottom:1px solid #f0ddcd}dt{color:#7a6053}dd{margin:0}button{display:block;width:100%;min-height:56px;margin-top:14px;border:2px solid #6b4433;border-radius:28px;background:#fff;color:#3a241b;font:inherit}.p{background:#ee7948}#a p{margin:16px 0 0}</style><main><section>' + body +
    '</section></main><script>function go(w){var a=document.getElementById("a");a.innerHTML="<p>處理中…</p>";google.script.run.withSuccessHandler(function(t){a.innerHTML="";var p=document.createElement("p");p.textContent=t;a.appendChild(p)}).withFailureHandler(function(){a.innerHTML="<p>沒有成功，請重新打開再試一次</p>"}).ownerAction(' + JSON.stringify(String(id || '').replace(/[^A-Za-z0-9]/g, '')) + ',' + JSON.stringify(String(k || '').replace(/[^\w-]/g, '')) + ',w)}</script>')
    .setTitle('對帳').addMetaTag('viewport', 'width=device-width,initial-scale=1');
}
/** 給對帳頁呼叫；沒有正確的安全碼不會執行 */
function ownerAction(id, k, what) {
  if (!checkToken_(id, 'o', k)) return '連結不完整，請從 LINE 重新打開';
  if (what === 'paid') {
    var r = confirmBooking_(id);
    return r.error ? r.error : r.already ? '這筆之前已經確認過了' : r.sent ? '好了，預約成立的通知已經傳給客人' : '已確認。客人沒有綁定 LINE，記得自己跟他說一聲';
  }
  var f = findBooking_(id);
  if (f) setCell_(f.sh, f.header, f.b._row, '狀態', '待對帳（未入帳）');
  return '好，時段會繼續保留，不會自動釋出。需要的話再聯絡客人';
}

// ===================== 每小時檢查：保留、釋出、行前提醒 =====================

function processReservationHolds() {
  var sh = getSheet_(SHEET_NAMES.BOOKINGS), t = readTable_(sh), m = serviceMap_(), now = new Date();
  var fill = t.header.indexOf('填單時間'), notified = t.header.indexOf('提醒_對帳已通知'), raw = sh.getDataRange().getValues();
  var hour = Number(Utilities.formatDate(now, TZ, 'H')), day = hour >= 9 && hour < 21;
  t.rows.forEach(function (b) {
    try {
      var st = b['狀態'], f = { sh: sh, header: t.header, b: b };
      if (!b['預約編號'] || !(Number(b['訂金金額'].replace(/,/g, '')) > 0) || st === '已釋出' || st === '已取消') return;
      var date = normDate_(b['預約日期']), left = date ? daysFromToday_(date) : -1;

      if (st === '已確認' || b['確認到帳時間']) {               // 行前 7 天、3 天
        if (!day || left < 1) return;
        if (left <= 3 && !b['提醒_行前3天']) {
          setCell_(sh, t.header, b._row, '提醒_行前3天', now);
          if (left === 3) sendCard_(b, 'day3', m, '行前 3 天提醒');
        } else if (left > 3 && left <= 7 && !b['提醒_行前7天']) {
          setCell_(sh, t.header, b._row, '提醒_行前7天', now);
          if (left === 7) sendCard_(b, 'day7', m, '行前 7 天提醒');
        }
        return;
      }
      if (b['匯款後五碼']) {                                    // 已填後五碼：不釋出，隔天再提醒 Evelyn 一次
        var n = notified > -1 ? raw[b._row - 1][notified] : '';
        if (day && !b['提醒_未完成2'] && st !== '待對帳（未入帳）' && n instanceof Date && ymd_(n) !== ymd_(now)) {
          setCell_(sh, t.header, b._row, '提醒_未完成2', now);
          notifyOwner_(f, m, true);
        }
        return;
      }
      var filled = raw[b._row - 1][fill];
      if (!(filled instanceof Date)) return;
      var hrs = (now - filled) / 36e5;
      if (hrs >= HOLD_HOURS) withLock_(function () {
        var f2 = findBooking_(b['預約編號']);                   // 重新讀一次，避免客人剛好在這時填後五碼
        if (!f2 || f2.b['匯款後五碼'] || f2.b['狀態'] === '已確認') return;
        eachEvent_(f2.b['日曆事件ID'], function (ev) { ev.deleteEvent(); });
        setCell_(sh, f2.header, f2.b._row, '狀態', '已釋出');
        setCell_(sh, f2.header, f2.b._row, '日曆事件ID', '');
        sendCard_(f2.b, 'released', m, '保留到期，時段釋出');
      });
      else if (hrs >= 12 && day && !b['提醒_保留中已發送']) {
        setCell_(sh, t.header, b._row, '提醒_保留中已發送', now);
        b._deadline = new Date(filled.getTime() + HOLD_HOURS * 36e5);
        sendCard_(b, 'holding', m, '保留中提醒（滿 12 小時）');
      }
    } catch (err) { Logger.log(b['預約編號'] + '：' + err); }
  });
}
function setupReservationHoldTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'processReservationHolds') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('processReservationHolds').timeBased().everyHours(1).create();
}

// ===================== LINE 卡片 =====================

function sendCard_(b, type, m, label) {
  var to = b['LINE_userId'], ok = false, err = '客戶未綁定LINE';
  if (to) { ok = push_(to, card_(b, type, m)); err = ok ? '' : '發送失敗'; }
  logNotification_(b['預約編號'], b['姓名'], to, label, ok, err);
  return ok;
}
function notifyOwner_(f, m, again) {
  var to = prop_('OWNER_LINE_ID'), ok = to ? push_(to, card_(f.b, 'owner', m)) : false;
  if (!again) setCell_(f.sh, f.header, f.b._row, '提醒_對帳已通知', new Date());
  logNotification_(f.b['預約編號'], f.b['姓名'], to, again ? '通知 Evelyn 對帳（第 2 次）' : '通知 Evelyn 對帳', ok, ok ? '' : '發送失敗');
}

function card_(b, type, m) {
  var id = b['預約編號'], name = b['姓名'], svc = serviceNames_(b['服務項目'], m), min = duration_(b['服務項目'], m);
  var date = showDate_(b['預約日期']), time = showTime_(b['預約時段'], min), t0 = normTime_(b['預約時段']), dep = '$' + Number(String(b['訂金金額']).replace(/,/g, '')).toLocaleString('en-US');
  var base = [['服務', svc], ['日期', date], ['時間', time], ['地點', b['服務區域']]];
  var short = date.replace(/ /g, '') + ' ' + t0 + ' ' + svc;
  var deadline = Utilities.formatDate(b._deadline || new Date(Date.now() + HOLD_HOURS * 36e5), TZ, 'M/d HH:mm');
  var bank = [['銀行', prop_('PAYMENT_BANK_NAME')], ['帳號', prop_('PAYMENT_BANK_ACCOUNT')]];
  var reply = function (label, text) { return { type: 'message', label: label, text: text }; };
  var link = function (label, uri) { return { type: 'uri', label: label, uri: uri }; };
  var pay = link('填帳號後五碼', manageUrl_(id));
  var owner = function (w) { return API_URL + '?action=owner&b=' + id + '&k=' + token_(id, 'o') + '&do=' + w; };
  var C = {
    received: { img: 1, alt: '收到你的預約了', p: name + '，時段先幫你留著\n完成訂金就正式成立', rows: base.concat([['訂金', dep], ['保留到', deadline]]), box: bank, btn: [pay] },
    holding: { img: 2, alt: '時段還幫你留著', p: name + '，保留時間快到了\n手邊忙完記得完成訂金喔', rows: base.concat([['訂金', dep], ['保留到', deadline]]), box: bank, btn: [pay] },
    confirmed: { img: 3, alt: '預約成立，到時見', p: name + '，訂金收到了，這個時段是你的了', rows: base.concat([['訂金', dep + ' 已收到']]), btn: [link('加入行事曆', calendarLink_(b, svc, min))] },
    day7: { img: 4, alt: '再 7 天就見面了', p: name + '，先提醒你一下，把這天留給自己', rows: base, btn: [reply('已留下', '已留下：' + short), reply('要改期', '我想改期：' + short)] },
    day3: { img: 5, alt: '再 3 天就見面了', p: name + '，再確認一次時間和地點\n期待見到你', rows: base, btn: [reply('期待見面', '期待見面：' + short), reply('要改期', '我想改期：' + short)] },
    released: { img: 6, alt: '時段先釋出了，再約喔', p: name + '，保留時間到了，時段先釋出囉\n想約的時候隨時回來', rows: [['服務', svc], ['原本時間', date + t0]], btn: [link('重新挑時段', PAGE_URL)] },
    owner: { img: 7, alt: name + ' 填了後五碼，等你對帳', p: name + '填了後五碼，時段先鎖住\n你確認前不會自動釋出', rows: [['後五碼', b['匯款後五碼']], ['訂金', dep], ['客人', name], ['服務', svc], ['時間', date + t0]].concat(b['服務項目'] === 'SHOPPING' ? [['陪購表單', b['陪購表單'] ? '已填' : '還沒填']] : []), btn: [link('已到帳', owner('paid')), link('還沒收到', owner('no'))] }
  };
  var prep = [['客人', name], ['時間', date + t0], ['地點', b['服務區域']]].concat(b._prep || []), sheet = [link('打開試算表', getSS_().getUrl())];
  C.prep = { img: 8, alt: name + ' 的陪購表單填好了', p: name + '填好陪購表單了', rows: prep, btn: sheet };
  C.prepEdit = { img: 9, alt: '更新：' + name + ' 改了陪購表單', p: '更新：' + name + '改了陪購表單\n以這張為準', rows: prep, btn: sheet };
  C = C[type];
  if (type === 'confirmed' && b['服務項目'] === 'SHOPPING') C.btn.push(link(b['陪購表單'] ? '看陪購表單' : '填陪購表單', manageUrl_(id)));
  if (type === 'day7' && b['服務項目'] === 'SHOPPING' && !b['陪購表單']) { C.p += '\n陪購表單還沒填，填好我才能先幫你挑'; C.btn[0] = link('填陪購表單', manageUrl_(id)); }
  var ink = '#4A3329', soft = '#7A6053';
  var line = function (r, small) {
    return { type: 'box', layout: 'baseline', spacing: 'md', contents: [
      { type: 'text', text: r[0], size: 'sm', color: soft, flex: 3 }, { type: 'text', text: String(r[1] || '—'), size: small ? 'sm' : 'md', color: ink, flex: 7, wrap: true }] };
  };
  var body = [{ type: 'text', text: C.p, wrap: true, size: 'md', color: ink }, { type: 'separator', color: '#F0DDCD', margin: 'lg' },
    { type: 'box', layout: 'vertical', spacing: 'md', margin: 'lg', contents: C.rows.map(function (r) { return line(r); }) }];
  if (C.box && C.box[1][1]) body.push({ type: 'box', layout: 'vertical', spacing: 'sm', margin: 'lg', backgroundColor: '#FDEEE0', cornerRadius: '10px', paddingAll: '12px', contents: C.box.map(function (r) { return line(r, true); }) });
  var btns = C.btn.map(function (a, i) {
    return { type: 'box', layout: 'vertical', action: a, backgroundColor: i ? '#FFFFFF' : '#EE7948', borderColor: i ? '#6B4433' : '#EE7948', borderWidth: '1px', cornerRadius: '12px', paddingAll: '12px',
      contents: [{ type: 'text', text: a.label, align: 'center', size: 'md', weight: 'bold', color: '#3A241B' }] };
  });
  return { type: 'flex', altText: C.alt, contents: { type: 'bubble',
    hero: { type: 'image', url: IMG_URL + C.img + '.png' + IMG_VER, size: 'full', aspectRatio: '20:13', aspectMode: 'cover' },
    body: { type: 'box', layout: 'vertical', backgroundColor: '#FFFAF4', paddingAll: '18px', contents: body },
    footer: { type: 'box', layout: 'horizontal', spacing: 'md', backgroundColor: '#FFFAF4', paddingAll: '18px', paddingTop: '4px', contents: btns } } };
}
function calendarLink_(b, svc, min) {
  var s = at_(normDate_(b['預約日期']), normTime_(b['預約時段'])), z = function (d) { return Utilities.formatDate(d, 'GMT', "yyyyMMdd'T'HHmmss'Z'"); };
  return 'https://calendar.google.com/calendar/render?action=TEMPLATE&text=' + encodeURIComponent('質穎形象顏究室®｜' + svc) + '&dates=' + z(s) + '/' + z(new Date(s.getTime() + min * 6e4)) + '&location=' + encodeURIComponent(b['服務區域']);
}
function push_(to, message) {
  var token = prop_('LINE_CHANNEL_ACCESS_TOKEN');
  if (!token) { Logger.log('尚未設定 LINE_CHANNEL_ACCESS_TOKEN'); return false; }
  var r = UrlFetchApp.fetch('https://api.line.me/v2/bot/message/push', { method: 'post', contentType: 'application/json', headers: { Authorization: 'Bearer ' + token }, payload: JSON.stringify({ to: to, messages: [message] }), muteHttpExceptions: true });
  if (r.getResponseCode() !== 200) { Logger.log('LINE 推播失敗：' + r.getContentText()); return false; }
  return true;
}
function logNotification_(id, name, to, type, ok, err) {
  getSheet_(SHEET_NAMES.NOTIFICATIONS).appendRow([new Date(), id, text_(name), to, type, new Date(), ok, err || '']);
}

/** 測試用：把 7 張卡片傳給 Evelyn 自己（會用掉 2 則訊息額度），不會寫進預約紀錄 */
function sendTestCardsToOwner() {
  var m = serviceMap_(), d = ymd_(new Date(Date.now() + 7 * 864e5));
  var b = { '預約編號': 'TEST', '姓名': '小花', '服務項目': 'FULL3', '服務區域': '台中', '預約日期': d, '預約時段': '13:30', '訂金金額': '6800', '匯款後五碼': '12345' };
  var all = ['received', 'holding', 'confirmed', 'day7', 'day3', 'released', 'owner'].map(function (t) { return card_(b, t, m).contents; });
  Logger.log(push_(prop_('OWNER_LINE_ID'), { type: 'flex', altText: '預約提醒卡測試', contents: { type: 'carousel', contents: all } }) ? '已送出' : '失敗');
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Floralway工具').addItem('確認選取的預約（發送LINE通知）', 'confirmSelectedBooking').addToUi();
}
