/**
 * 電訪區席次登記系統 — Google Apps Script 後端
 *
 * 部署方式：
 * 1. 開啟試算表「電訪區席次登記系統資料庫」→ 擴充功能 → Apps Script
 * 2. 把本檔全部內容貼上（取代預設的 Code.gs）
 * 3. 部署 → 新增部署作業 → 類型選「網頁應用程式」
 *    - 執行身分：我（試算表擁有者）
 *    - 誰可以存取：任何人
 * 4. 複製產生的網頁應用程式網址，填入前端 config.js 的 API_URL
 *    （或開啟前端時在引導畫面貼上）
 *
 * API：POST JSON { action, token, data } → 回 JSON { ok, ... }
 * 前端 fetch 以 text/plain 送出，避免 CORS preflight。
 */

var TZ = 'Asia/Taipei';
var SHIFTS = ['早班', '午班', '晚班'];
var SEATS = [
  'A1','A2','A3','A4','A5','A6',
  'B1','B2','B3','B4','B5','B6',
  'C1','C2','C3','C4','C5','C6',
  'D1','D2','D3','D4','D5','D6',
  'E1','E2','E3','E4','E5',
  'F1','F2','F3','F4',
  'G1','G2','G3','G4',
  'H1','H2','H3','H4'
];
var DEFAULT_SHIFT_TIMES = { '早班': '10:00-12:00', '午班': '13:00-17:00', '晚班': '18:00-22:00' };
var SHEET = {
  settings: '設定',
  supervisors: '督導',
  interviewers: '訪員',
  openSeats: '開放席次',
  bookings: '登記',
  disabled: '停用席次',
  audit: '操作紀錄'
};
var SESSION_DAYS = 7;

/* ============ 入口 ============ */

function doGet() {
  return jsonOut({ ok: true, message: '電訪區席次登記系統 API 運作中', version: '2026-12-31-seats41-reports' });
}

function doPost(e) {
  try {
    var body = JSON.parse(e.postData.contents || '{}');
    var action = body.action || '';
    var token = body.token || '';
    var data = body.data || {};
    var result = dispatch(action, token, data);
    return jsonOut(result);
  } catch (err) {
    return jsonOut({ ok: false, error: String(err && err.message ? err.message : err) });
  }
}

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function dispatch(action, token, data) {
  // 不需登入
  switch (action) {
    case 'getConfig': return getConfig();
    case 'setupAdmin': return setupAdmin(data);
    case 'adminLogin': return adminLogin(data);
    case 'interviewerLogin': return interviewerLogin(data);
  }
  var user = requireAuth(token);
  switch (action) {
    case 'me': return { ok: true, user: user, config: configData() };
    case 'logout': return logout(token);
    // 訪員（管理員也可呼叫唯讀類）
    case 'getCalendar': return getCalendar(data);
    case 'getSeats': return getSeats(user, data);
    case 'book': requireRole(user, 'interviewer'); return book(user, data, false);
    case 'cancelBooking': requireRole(user, 'interviewer'); return cancelBooking(user, data);
    case 'myBookings': requireRole(user, 'interviewer'); return myBookings(user);
    case 'checkIn': requireRole(user, 'interviewer'); return checkIn(user, data);
    case 'myStats': requireRole(user, 'interviewer'); return myStats(user, data);
  }
  // 管理員專用
  requireRole(user, 'admin');
  switch (action) {
    case 'dashboard': return dashboard();
    case 'getOpenSeats': return getOpenSeats(data);
    case 'setOpenSeats': return setOpenSeats(user, data);
    case 'listSupervisors': return listSupervisors();
    case 'addSupervisor': return addSupervisor(user, data);
    case 'updateSupervisor': return updateSupervisor(user, data);
    case 'deleteSupervisor': return deleteSupervisor(user, data);
    case 'listInterviewers': return listInterviewers();
    case 'addInterviewer': return addInterviewer(user, data);
    case 'updateInterviewer': return updateInterviewer(user, data);
    case 'deleteInterviewer': return deleteInterviewer(user, data);
    case 'importInterviewers': return importInterviewers(user, data);
    case 'proxyBook': return proxyBook(user, data);
    case 'roster': return roster(data);
    case 'adminCancel': return adminCancel(user, data);
    case 'setCheckinStatus': return setCheckinStatus(user, data);
    case 'stats': return stats(data);
    case 'weeklySchedule': return weeklySchedule(data);
    case 'payrollReport': return payrollReport(data);
    case 'getSettings': return { ok: true, settings: settingsData() };
    case 'saveSettings': return saveSettings(user, data);
    case 'getDisabledSeats': return { ok: true, disabled: disabledSeatList() };
    case 'setDisabledSeats': return setDisabledSeats(user, data);
    case 'auditLog': return auditLog(data);
  }
  throw new Error('未知操作：' + action);
}

/* ============ 試算表工具 ============ */

function ss() { return SpreadsheetApp.getActiveSpreadsheet(); }
function sheet(name) {
  var sh = ss().getSheetByName(name);
  if (!sh) throw new Error('找不到工作表：' + name);
  return sh;
}

/** 讀整張表，回傳物件陣列（_row 為試算表列號，資料從第 2 列開始） */
function readTable(name) {
  var values = sheet(name).getDataRange().getValues();
  if (values.length < 1) return [];
  var headers = values[0].map(function (h) { return String(h).trim(); });
  var rows = [];
  for (var i = 1; i < values.length; i++) {
    var obj = { _row: i + 1 };
    var empty = true;
    for (var j = 0; j < headers.length; j++) {
      var v = values[i][j];
      obj[headers[j]] = v;
      if (v !== '' && v !== null && v !== undefined) empty = false;
    }
    if (!empty) rows.push(obj);
  }
  return rows;
}

function appendRow(name, values) {
  sheet(name).appendRow(values);
}

function deleteRow(name, rowNumber) {
  sheet(name).deleteRow(rowNumber);
}

/** 依列號由大到小刪除，避免列號位移 */
function deleteRows(name, rowNumbers) {
  var sorted = rowNumbers.slice().sort(function (a, b) { return b - a; });
  var sh = sheet(name);
  sorted.forEach(function (r) { sh.deleteRow(r); });
}

function setCell(name, row, col, value) {
  sheet(name).getRange(row, col).setValue(value);
}

/* ============ 格式工具 ============ */

/** 日期值（Date 物件或字串）→ yyyy-MM-dd */
function dateStr(v) {
  if (v === '' || v === null || v === undefined) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') {
    return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  }
  var s = String(v).trim();
  var m = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
  if (m) return m[1] + '-' + pad2(m[2]) + '-' + pad2(m[3]);
  return s;
}

function pad2(n) { n = String(n); return n.length < 2 ? '0' + n : n; }

function todayStr() {
  return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
}

function nowStr() {
  return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
}

function addDays(dateString, days) {
  var p = dateString.split('-');
  var d = new Date(Date.UTC(+p[0], +p[1] - 1, +p[2] + days));
  return d.getUTCFullYear() + '-' + pad2(d.getUTCMonth() + 1) + '-' + pad2(d.getUTCDate());
}

/** yyyy-MM-dd + HH:mm → 該時刻的 Date（台北時間） */
function dateTimeOf(dateString, hhmm) {
  var p = dateString.split('-');
  var t = (hhmm || '00:00').split(':');
  // 台北為 UTC+8（無日光節約），以 UTC 換算
  return new Date(Date.UTC(+p[0], +p[1] - 1, +p[2], (+t[0] || 0) - 8, +t[1] || 0, 0));
}

function normalizePhone(v) {
  return String(v === null || v === undefined ? '' : v).replace(/[\s\-()]/g, '');
}

function numVal(v) {
  if (v === '' || v === null || v === undefined) return 0;
  var n = parseFloat(String(v).replace(/[,\s]/g, ''));
  return isNaN(n) ? 0 : n;
}

function sha256(text) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(text), Utilities.Charset.UTF_8);
  return bytes.map(function (b) {
    var hex = (b < 0 ? b + 256 : b).toString(16);
    return hex.length < 2 ? '0' + hex : hex;
  }).join('');
}

function validDate(s) { return /^\d{4}-\d{2}-\d{2}$/.test(String(s || '')); }
function validShift(s) { return SHIFTS.indexOf(s) >= 0; }
function validSeat(s) { return SEATS.indexOf(s) >= 0; }

function requireFields(data, fields) {
  fields.forEach(function (f) {
    if (data[f] === undefined || data[f] === null || String(data[f]).trim() === '') {
      throw new Error('缺少必填欄位：' + f);
    }
  });
}

/* ============ 設定 ============ */

function getSettingsMap() {
  var map = {};
  readTable(SHEET.settings).forEach(function (r) {
    map[String(r['項目']).trim()] = r['值'];
  });
  return map;
}

function setSetting(key, value) {
  var rows = readTable(SHEET.settings);
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i]['項目']).trim() === key) {
      setCell(SHEET.settings, rows[i]._row, 2, value);
      return;
    }
  }
  appendRow(SHEET.settings, [key, value]);
}

function parseDeadline(raw) {
  var def = { enabled: false, daysBefore: 1, time: '18:00' };
  if (!raw) return def;
  try {
    var obj = JSON.parse(String(raw));
    return {
      enabled: !!obj.enabled,
      daysBefore: Math.max(0, parseInt(obj.daysBefore, 10) || 0),
      time: /^\d{1,2}:\d{2}$/.test(obj.time || '') ? obj.time : '18:00'
    };
  } catch (e) { return def; }
}

function shiftTimesOf(map) {
  return {
    '早班': String(map['早班時間'] || ''),
    '午班': String(map['午班時間'] || ''),
    '晚班': String(map['晚班時間'] || '')
  };
}

/** 督導名單 rows；「督導」工作表不存在時回傳 []（舊試算表相容） */
function supervisorRows() {
  if (!ss().getSheetByName(SHEET.supervisors)) return [];
  return readTable(SHEET.supervisors);
}

function findSupervisor(account) {
  var rows = supervisorRows();
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i]['帳號']).trim() === String(account).trim()) return rows[i];
  }
  return null;
}

function hasActiveSupervisor() {
  return supervisorRows().some(function (r) {
    return String(r['帳號'] || '').trim() &&
      String(r['狀態'] || '啟用').trim() !== '停用';
  });
}

function configData() {
  var map = getSettingsMap();
  return {
    hasAdmin: !!String(map['管理員帳號'] || '').trim() || hasActiveSupervisor(),
    announcement: String(map['公告'] || ''),
    shiftTimes: shiftTimesOf(map),
    deadline: parseDeadline(map['截止設定'])
  };
}

function getConfig() {
  return { ok: true, config: configData() };
}

function settingsData() {
  var cfg = configData();
  return {
    announcement: cfg.announcement,
    shiftTimes: cfg.shiftTimes,
    deadline: cfg.deadline,
    disabled: disabledSeatList()
  };
}

/** 班別時間 "09:00-12:00" → 時數（無法解析回 0） */
function shiftHours(timeRange) {
  var m = String(timeRange || '').match(/^(\d{1,2}):(\d{2})\s*-\s*(\d{1,2}):(\d{2})$/);
  if (!m) return 0;
  var start = (+m[1]) * 60 + (+m[2]);
  var end = (+m[3]) * 60 + (+m[4]);
  if (end <= start) end += 24 * 60;
  return Math.round((end - start) / 60 * 100) / 100;
}

function shiftStartTime(timeRange) {
  var m = String(timeRange || '').match(/^(\d{1,2}):(\d{2})/);
  return m ? pad2(m[1]) + ':' + m[2] : '';
}

/** 檢查訪員登記/取消是否已過截止；已截止丟出錯誤 */
function checkDeadline(dateString) {
  var deadline = parseDeadline(getSettingsMap()['截止設定']);
  if (!deadline.enabled) return;
  var deadlineDate = addDays(dateString, -deadline.daysBefore);
  var limit = dateTimeOf(deadlineDate, deadline.time);
  if (new Date() > limit) {
    throw new Error('已超過登記截止時間（' + deadlineDate + ' ' + deadline.time + '），請聯絡督導處理');
  }
}

/* ============ 操作紀錄 ============ */

function logAudit(operator, action, content) {
  try {
    appendRow(SHEET.audit, [nowStr(), operator, action, content]);
  } catch (e) { /* 紀錄失敗不影響主操作 */ }
}

function auditLog(data) {
  var limit = Math.min(500, Math.max(1, parseInt(data.limit, 10) || 100));
  var rows = readTable(SHEET.audit).slice(-limit).reverse().map(function (r) {
    return {
      time: r['時間'] instanceof Date
        ? Utilities.formatDate(r['時間'], TZ, 'yyyy-MM-dd HH:mm:ss')
        : String(r['時間'] || ''),
      operator: String(r['操作者'] || ''),
      action: String(r['動作'] || ''),
      content: String(r['內容'] || '')
    };
  });
  return { ok: true, logs: rows };
}

/* ============ 登入 / Session ============ */

function createSession(user) {
  var token = Utilities.getUuid();
  var record = {
    role: user.role,
    account: user.account,
    name: user.name,
    expires: Date.now() + SESSION_DAYS * 24 * 60 * 60 * 1000
  };
  PropertiesService.getScriptProperties().setProperty('sess_' + token, JSON.stringify(record));
  return token;
}

function requireAuth(token) {
  if (!token) throw new Error('尚未登入，請先登入');
  var props = PropertiesService.getScriptProperties();
  var raw = props.getProperty('sess_' + token);
  if (!raw) throw new Error('登入已失效，請重新登入');
  var record = JSON.parse(raw);
  if (Date.now() > record.expires) {
    props.deleteProperty('sess_' + token);
    throw new Error('登入已過期，請重新登入');
  }
  return { role: record.role, account: record.account, name: record.name };
}

function requireRole(user, role) {
  if (user.role !== role) throw new Error('權限不足');
}

function logout(token) {
  PropertiesService.getScriptProperties().deleteProperty('sess_' + token);
  return { ok: true };
}

function setupAdmin(data) {
  requireFields(data, ['account', 'password']);
  if (configData().hasAdmin) {
    throw new Error('督導帳號已建立，請直接登入');
  }
  var account = String(data.account).trim();
  if (String(data.password).length < 4) throw new Error('密碼至少 4 個字元');
  setSetting('管理員帳號', account);
  setSetting('管理員密碼雜湊', sha256(data.password));
  logAudit(account, '建立管理員', '首次建立督導管理員帳號');
  var user = { role: 'admin', account: account, name: '督導' };
  return { ok: true, token: createSession(user), user: user, config: configData() };
}

function adminLogin(data) {
  requireFields(data, ['account', 'password']);
  var account = String(data.account).trim();
  // 1) 先查督導名單（帳號＝手機號碼、密碼＝手機號碼，比照訪員）
  var sup = findSupervisor(account);
  if (sup) {
    if (normalizePhone(sup['手機']) !== normalizePhone(data.password)) {
      throw new Error('帳號或密碼（手機號碼）錯誤');
    }
    if (String(sup['狀態'] || '啟用').trim() === '停用') {
      throw new Error('此督導帳號已停用，請聯絡管理員');
    }
    var supUser = {
      role: 'admin',
      account: String(sup['帳號']).trim(),
      name: String(sup['姓名'] || '').trim() || '督導'
    };
    logAudit(supUser.name + '（' + supUser.account + '）', '督導登入', '');
    return { ok: true, token: createSession(supUser), user: supUser, config: configData() };
  }
  // 2) 再走設定表的單一管理員（舊方式，相容既有部署）
  var map = getSettingsMap();
  var adminAccount = String(map['管理員帳號'] || '').trim();
  if (!adminAccount) {
    if (supervisorRows().length) throw new Error('帳號或密碼（手機號碼）錯誤');
    throw new Error('尚未建立管理員帳號，請先建立');
  }
  if (account !== adminAccount ||
      sha256(data.password) !== String(map['管理員密碼雜湊'] || '')) {
    throw new Error('帳號或密碼錯誤');
  }
  var user = { role: 'admin', account: adminAccount, name: '督導' };
  logAudit(adminAccount, '督導登入', '');
  return { ok: true, token: createSession(user), user: user, config: configData() };
}

function findInterviewer(account) {
  var rows = readTable(SHEET.interviewers);
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i]['帳號']).trim() === String(account).trim()) return rows[i];
  }
  return null;
}

function interviewerLogin(data) {
  requireFields(data, ['account', 'password']);
  var row = findInterviewer(data.account);
  if (!row) {
    // 相容：帳號欄與姓名不同時，也可用姓名登入
    var rows = readTable(SHEET.interviewers);
    for (var i = 0; i < rows.length; i++) {
      if (String(rows[i]['姓名'] || '').trim() === String(data.account).trim()) { row = rows[i]; break; }
    }
  }
  var passwordOk = false;
  if (row) {
    var stored = row['密碼'];
    if (stored !== '' && stored !== null && stored !== undefined && String(stored).trim() !== '') {
      passwordOk = String(stored).trim() === String(data.password).trim();
    } else {
      // 舊資料相容：密碼欄空時以手機號碼比對
      passwordOk = normalizePhone(row['手機']) === normalizePhone(data.password) &&
        normalizePhone(data.password) !== '';
    }
  }
  if (!row || !passwordOk) {
    throw new Error('帳號或密碼錯誤（帳號請輸入姓名，密碼預設 1234）');
  }
  if (String(row['狀態'] || '啟用').trim() === '停用') {
    throw new Error('此帳號已停用，請聯絡督導');
  }
  var user = {
    role: 'interviewer',
    account: String(row['帳號'] || row['姓名'] || '').trim(),
    name: String(row['姓名'] || '').trim()
  };
  return { ok: true, token: createSession(user), user: user, config: configData() };
}

/* ============ 開放席次 / 登記資料讀取 ============ */

function disabledSeatList() {
  return readTable(SHEET.disabled).map(function (r) {
    return { seat: String(r['席次']).trim(), note: String(r['備註'] || '') };
  }).filter(function (d) { return validSeat(d.seat); });
}

function disabledSeatSet() {
  var set = {};
  disabledSeatList().forEach(function (d) { set[d.seat] = true; });
  return set;
}

/** 開放席次 rows（可選日期/班別過濾） */
function openSeatRows(dateString, shift) {
  return readTable(SHEET.openSeats).filter(function (r) {
    if (dateString && dateStr(r['日期']) !== dateString) return false;
    if (shift && String(r['班別']).trim() !== shift) return false;
    return validSeat(String(r['席次']).trim());
  });
}

function bookingRows(dateString, shift) {
  return readTable(SHEET.bookings).filter(function (r) {
    if (dateString && dateStr(r['日期']) !== dateString) return false;
    if (shift && String(r['班別']).trim() !== shift) return false;
    return true;
  });
}

function bookingToObj(r, myAccount) {
  return {
    id: String(r['編號'] || ''),
    date: dateStr(r['日期']),
    shift: String(r['班別'] || '').trim(),
    seat: String(r['席次'] || '').trim(),
    account: String(r['訪員帳號'] || '').trim(),
    name: String(r['訪員姓名'] || '').trim(),
    method: String(r['登記方式'] || '').trim(),
    checkinStatus: String(r['簽到狀態'] || '未簽到').trim() || '未簽到',
    checkinTime: r['簽到時間'] instanceof Date
      ? Utilities.formatDate(r['簽到時間'], TZ, 'yyyy-MM-dd HH:mm:ss')
      : String(r['簽到時間'] || ''),
    createdAt: r['建立時間'] instanceof Date
      ? Utilities.formatDate(r['建立時間'], TZ, 'yyyy-MM-dd HH:mm:ss')
      : String(r['建立時間'] || ''),
    mine: myAccount ? String(r['訪員帳號'] || '').trim() === myAccount : false
  };
}

/* ============ 訪員功能 ============ */

function getCalendar(data) {
  var month = String(data.month || todayStr().slice(0, 7));
  if (!/^\d{4}-\d{2}$/.test(month)) throw new Error('月份格式錯誤');
  var days = {};
  openSeatRows().forEach(function (r) {
    var d = dateStr(r['日期']);
    if (d.slice(0, 7) !== month) return;
    var shift = String(r['班別']).trim();
    if (!validShift(shift)) return;
    if (!days[d]) days[d] = {};
    if (!days[d][shift]) days[d][shift] = { open: 0, booked: 0, remaining: 0 };
    days[d][shift].open++;
  });
  bookingRows().forEach(function (r) {
    var d = dateStr(r['日期']);
    if (d.slice(0, 7) !== month) return;
    var shift = String(r['班別']).trim();
    if (days[d] && days[d][shift]) days[d][shift].booked++;
  });
  Object.keys(days).forEach(function (d) {
    SHIFTS.forEach(function (shift) {
      var s = days[d][shift];
      if (s) s.remaining = Math.max(0, s.open - s.booked);
    });
  });
  return { ok: true, month: month, days: days, today: todayStr() };
}

function getSeats(user, data) {
  requireFields(data, ['date', 'shift']);
  if (!validDate(data.date)) throw new Error('日期格式錯誤');
  if (!validShift(data.shift)) throw new Error('班別錯誤');
  var openSet = {};
  openSeatRows(data.date, data.shift).forEach(function (r) {
    openSet[String(r['席次']).trim()] = true;
  });
  var bookedMap = {};
  bookingRows(data.date, data.shift).forEach(function (r) {
    bookedMap[String(r['席次']).trim()] = bookingToObj(r, user.account);
  });
  var disabled = disabledSeatSet();
  var seats = SEATS.map(function (seat) {
    var status;
    if (bookedMap[seat] && bookedMap[seat].mine) status = 'mine';
    else if (bookedMap[seat]) status = 'booked';
    else if (openSet[seat]) status = 'available';
    else if (disabled[seat]) status = 'disabled';
    else status = 'closed';
    return {
      seat: seat,
      status: status,
      bookedBy: bookedMap[seat] ? bookedMap[seat].name : ''
    };
  });
  var myBooking = null;
  Object.keys(bookedMap).forEach(function (seat) {
    if (bookedMap[seat].mine) myBooking = bookedMap[seat];
  });
  return {
    ok: true,
    date: data.date,
    shift: data.shift,
    seats: seats,
    openCount: Object.keys(openSet).length,
    bookedCount: Object.keys(bookedMap).length,
    myBooking: myBooking
  };
}

/**
 * 登記核心（訪員本人 / 管理員代登記共用）
 * target: { account, name }；isProxy=true 時不檢查截止
 */
function doBook(operator, target, dateString, shift, seat, isProxy) {
  if (!validDate(dateString)) throw new Error('日期格式錯誤');
  if (!validShift(shift)) throw new Error('班別錯誤');
  if (!validSeat(seat)) throw new Error('席次錯誤');
  if (dateString < todayStr()) throw new Error('不能登記過去的日期');
  if (!isProxy) checkDeadline(dateString);

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var open = openSeatRows(dateString, shift).some(function (r) {
      return String(r['席次']).trim() === seat;
    });
    if (!open) throw new Error('此席次未開放登記');
    var existing = bookingRows(dateString, shift);
    for (var i = 0; i < existing.length; i++) {
      if (String(existing[i]['席次']).trim() === seat) {
        throw new Error('此席次已被登記，請選其他席次');
      }
      if (String(existing[i]['訪員帳號']).trim() === target.account) {
        throw new Error(target.name + ' 在此班別已登記 ' +
          String(existing[i]['席次']).trim() + '，同一班別只能登記一個席次');
      }
    }
    var id = Utilities.getUuid().slice(0, 8);
    appendRow(SHEET.bookings, [
      id, dateString, shift, seat, target.account, target.name,
      isProxy ? '代登記' : '本人', '未簽到', '', nowStr()
    ]);
    logAudit(operator, isProxy ? '代登記' : '登記',
      target.name + '（' + target.account + '）' + dateString + ' ' + shift + ' ' + seat);
    return {
      ok: true,
      booking: {
        id: id, date: dateString, shift: shift, seat: seat,
        account: target.account, name: target.name
      }
    };
  } finally {
    lock.releaseLock();
  }
}

function book(user, data) {
  requireFields(data, ['date', 'shift', 'seat']);
  // 登記前確認帳號仍啟用
  var row = findInterviewer(user.account);
  if (!row) throw new Error('找不到訪員資料，請聯絡督導');
  if (String(row['狀態'] || '啟用').trim() === '停用') throw new Error('此帳號已停用，請聯絡督導');
  return doBook(user.name + '（' + user.account + '）',
    { account: user.account, name: String(row['姓名'] || user.name).trim() },
    String(data.date), String(data.shift), String(data.seat), false);
}

function findBookingById(id) {
  var rows = readTable(SHEET.bookings);
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i]['編號']) === String(id)) return rows[i];
  }
  return null;
}

function cancelBooking(user, data) {
  requireFields(data, ['id']);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var row = findBookingById(data.id);
    if (!row) throw new Error('找不到此登記');
    if (String(row['訪員帳號']).trim() !== user.account) throw new Error('只能取消自己的登記');
    var status = String(row['簽到狀態'] || '未簽到').trim();
    if (status === '已簽到' || status === '遲到') throw new Error('已簽到，不能取消');
    checkDeadline(dateStr(row['日期']));
    var desc = dateStr(row['日期']) + ' ' + row['班別'] + ' ' + row['席次'];
    deleteRow(SHEET.bookings, row._row);
    logAudit(user.name + '（' + user.account + '）', '取消登記', desc);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

function myBookings(user) {
  var list = bookingRows()
    .filter(function (r) { return String(r['訪員帳號']).trim() === user.account; })
    .map(function (r) { return bookingToObj(r, user.account); })
    .sort(function (a, b) {
      var ka = a.date + SHIFTS.indexOf(a.shift);
      var kb = b.date + SHIFTS.indexOf(b.shift);
      return ka < kb ? -1 : ka > kb ? 1 : 0;
    });
  return { ok: true, bookings: list, today: todayStr() };
}

function checkIn(user, data) {
  requireFields(data, ['id']);
  var row = findBookingById(data.id);
  if (!row) throw new Error('找不到此登記');
  if (String(row['訪員帳號']).trim() !== user.account) throw new Error('只能簽到自己的班次');
  var dateString = dateStr(row['日期']);
  if (dateString !== todayStr()) throw new Error('只能在登記當天簽到');
  var status = String(row['簽到狀態'] || '未簽到').trim();
  if (status === '已簽到' || status === '遲到') throw new Error('已經簽到過了');
  if (status === '請假') throw new Error('此班次已標記請假，請聯絡督導');

  var shift = String(row['班別']).trim();
  var start = shiftStartTime(shiftTimesOf(getSettingsMap())[shift]);
  var isLate = false;
  if (start) isLate = new Date() > dateTimeOf(dateString, start);
  var newStatus = isLate ? '遲到' : '已簽到';
  setCell(SHEET.bookings, row._row, 8, newStatus);   // 簽到狀態
  setCell(SHEET.bookings, row._row, 9, nowStr());    // 簽到時間
  logAudit(user.name + '（' + user.account + '）', '到班簽到',
    dateString + ' ' + shift + ' ' + row['席次'] + '（' + newStatus + '）');
  return { ok: true, status: newStatus, checkinTime: nowStr() };
}

function myStats(user, data) {
  var month = String(data.month || todayStr().slice(0, 7));
  var times = shiftTimesOf(getSettingsMap());
  var result = { month: month, booked: 0, attended: 0, absent: 0, leave: 0, hours: 0,
                 byShift: { '早班': 0, '午班': 0, '晚班': 0 } };
  bookingRows().forEach(function (r) {
    if (String(r['訪員帳號']).trim() !== user.account) return;
    if (dateStr(r['日期']).slice(0, 7) !== month) return;
    var shift = String(r['班別']).trim();
    var status = String(r['簽到狀態'] || '未簽到').trim();
    result.booked++;
    if (result.byShift[shift] !== undefined) result.byShift[shift]++;
    if (status === '已簽到' || status === '遲到') {
      result.attended++;
      result.hours += shiftHours(times[shift]);
    } else if (status === '未到') result.absent++;
    else if (status === '請假') result.leave++;
  });
  result.hours = Math.round(result.hours * 100) / 100;
  return { ok: true, stats: result };
}

/* ============ 管理員功能 ============ */

function dashboard() {
  var today = todayStr();
  var openRows = openSeatRows();
  var bookings = bookingRows();
  var days = [];
  for (var i = 0; i < 7; i++) {
    var d = addDays(today, i);
    var shifts = {};
    SHIFTS.forEach(function (shift) {
      var open = openRows.filter(function (r) {
        return dateStr(r['日期']) === d && String(r['班別']).trim() === shift;
      }).length;
      var booked = bookings.filter(function (r) {
        return dateStr(r['日期']) === d && String(r['班別']).trim() === shift;
      }).length;
      shifts[shift] = { open: open, booked: booked, remaining: Math.max(0, open - booked) };
    });
    days.push({ date: d, shifts: shifts });
  }
  return { ok: true, today: today, days: days };
}

function getOpenSeats(data) {
  requireFields(data, ['date', 'shift']);
  var open = openSeatRows(String(data.date), String(data.shift)).map(function (r) {
    return String(r['席次']).trim();
  });
  var booked = bookingRows(String(data.date), String(data.shift)).map(function (r) {
    return { seat: String(r['席次']).trim(), name: String(r['訪員姓名'] || '').trim() };
  });
  return { ok: true, date: data.date, shift: data.shift, open: open, booked: booked,
           disabled: disabledSeatList() };
}

/**
 * 設定開放席次
 * data: { date, shift, seats[], copyToShifts[], dateFrom, dateTo }
 * - copyToShifts：同日一併套用到其他班別
 * - dateFrom/dateTo：批次套用到日期區間（含起訖，最多 62 天）
 * 已被登記的席次會自動保留開放，不會遺失登記。
 */
function setOpenSeats(user, data) {
  requireFields(data, ['date', 'shift']);
  if (!validDate(data.date)) throw new Error('日期格式錯誤');
  if (!validShift(data.shift)) throw new Error('班別錯誤');
  var seats = (data.seats || []).filter(validSeat);
  var disabled = disabledSeatSet();
  var skippedDisabled = seats.filter(function (s) { return disabled[s]; });
  seats = seats.filter(function (s) { return !disabled[s]; });

  var dates = [String(data.date)];
  if (data.dateFrom && data.dateTo) {
    if (!validDate(data.dateFrom) || !validDate(data.dateTo)) throw new Error('批次日期格式錯誤');
    if (data.dateTo < data.dateFrom) throw new Error('批次結束日期不能早於開始日期');
    dates = [];
    var cur = String(data.dateFrom);
    var guard = 0;
    while (cur <= String(data.dateTo) && guard < 62) {
      dates.push(cur);
      cur = addDays(cur, 1);
      guard++;
    }
    if (cur <= String(data.dateTo)) throw new Error('批次套用最多 62 天');
  }
  var shifts = [String(data.shift)];
  (data.copyToShifts || []).forEach(function (s) {
    if (validShift(s) && shifts.indexOf(s) < 0) shifts.push(s);
  });

  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var retainedTotal = 0;
    dates.forEach(function (dateString) {
      shifts.forEach(function (shift) {
        // 已登記席次必須保留
        var bookedSeats = bookingRows(dateString, shift).map(function (r) {
          return String(r['席次']).trim();
        });
        var finalSeats = seats.slice();
        bookedSeats.forEach(function (s) {
          if (finalSeats.indexOf(s) < 0) { finalSeats.push(s); retainedTotal++; }
        });
        // 刪除該日該班舊的開放設定
        var oldRows = openSeatRows(dateString, shift).map(function (r) { return r._row; });
        deleteRows(SHEET.openSeats, oldRows);
        // 寫入新的（依 SEATS 順序）
        SEATS.forEach(function (seat) {
          if (finalSeats.indexOf(seat) >= 0) {
            appendRow(SHEET.openSeats, [dateString, shift, seat]);
          }
        });
      });
    });
    logAudit(user.account, '設定開放席次',
      dates[0] + (dates.length > 1 ? '～' + dates[dates.length - 1] : '') +
      ' ' + shifts.join('/') + ' 共 ' + seats.length + ' 席' +
      (retainedTotal ? '（保留已登記 ' + retainedTotal + ' 席）' : ''));
    return {
      ok: true,
      appliedDates: dates.length,
      appliedShifts: shifts,
      seatCount: seats.length,
      retainedBooked: retainedTotal,
      skippedDisabled: skippedDisabled
    };
  } finally {
    lock.releaseLock();
  }
}

/* ---- 訪員名單 ---- */

function interviewerToObj(r) {
  return {
    account: String(r['帳號'] || '').trim(),
    name: String(r['姓名'] || '').trim(),
    password: r['密碼'] === null || r['密碼'] === undefined ? '' : String(r['密碼']).trim(),
    phone: normalizePhone(r['手機']),
    code: r['訪編'] === null || r['訪編'] === undefined ? '' : String(r['訪編']).trim(),
    level: String(r['等級'] || '').trim(),
    rateWeekday: numVal(r['時薪平']),
    rateHoliday: numVal(r['時薪假']),
    expected: r['應排'] === '' || r['應排'] === null || r['應排'] === undefined ? '' : numVal(r['應排']),
    language: String(r['語言'] || '').trim(),
    performance: String(r['績效'] || '').trim(),
    quality: String(r['品質'] || '').trim(),
    openEnded: String(r['開放題'] || '').trim(),
    note: String(r['狀況'] || '').trim(),
    status: String(r['狀態'] || '啟用').trim() || '啟用',
    createdAt: r['建立時間'] instanceof Date
      ? Utilities.formatDate(r['建立時間'], TZ, 'yyyy-MM-dd HH:mm:ss')
      : String(r['建立時間'] || '')
  };
}

function sortInterviewers(list) {
  return list.sort(function (a, b) {
    var ca = a.code || '', cb = b.code || '';
    if (ca && cb && ca !== cb) return ca < cb ? -1 : 1;
    if (ca && !cb) return -1;
    if (!ca && cb) return 1;
    return a.name < b.name ? -1 : a.name > b.name ? 1 : 0;
  });
}

function listInterviewers() {
  var list = sortInterviewers(readTable(SHEET.interviewers).map(interviewerToObj));
  return { ok: true, interviewers: list };
}

/** 訪員列值（欄位順序與試算表「訪員」一致） */
function interviewerRowValues(data, account) {
  return [
    account,
    String(data.name || '').trim(),
    data.password === undefined || data.password === null || String(data.password).trim() === ''
      ? '1234' : String(data.password).trim(),
    normalizePhone(data.phone || ''),
    data.code === undefined || data.code === null ? '' : String(data.code).trim(),
    String(data.level || '').trim(),
    data.rateWeekday === undefined || data.rateWeekday === '' ? '' : numVal(data.rateWeekday),
    data.rateHoliday === undefined || data.rateHoliday === '' ? '' : numVal(data.rateHoliday),
    data.expected === undefined || data.expected === '' ? '' : numVal(data.expected),
    String(data.language || '').trim(),
    String(data.performance || '').trim(),
    String(data.quality || '').trim(),
    String(data.openEnded || '').trim(),
    String(data.note || '').trim(),
    '啟用',
    nowStr()
  ];
}

function addInterviewer(user, data) {
  requireFields(data, ['name']);
  var name = String(data.name).trim();
  var account = data.account ? String(data.account).trim() : name;
  if (findInterviewer(account)) throw new Error('帳號 ' + account + ' 已存在');
  appendRow(SHEET.interviewers, interviewerRowValues(data, account));
  logAudit(user.account, '新增訪員', name + '（' + account + '）');
  return { ok: true };
}

function updateInterviewer(user, data) {
  requireFields(data, ['account']);
  var row = findInterviewer(data.account);
  if (!row) throw new Error('找不到訪員：' + data.account);
  var newAccount = data.newAccount ? String(data.newAccount).trim() : String(row['帳號']).trim();
  if (newAccount !== String(row['帳號']).trim() && findInterviewer(newAccount)) {
    throw new Error('帳號 ' + newAccount + ' 已存在');
  }
  if (data.status !== undefined && ['啟用', '停用'].indexOf(data.status) < 0) {
    throw new Error('狀態錯誤');
  }
  // 欄位：1帳號 2姓名 3密碼 4手機 5訪編 6等級 7時薪平 8時薪假 9應排
  //       10語言 11績效 12品質 13開放題 14狀況 15狀態 16建立時間
  var colMap = [
    ['name', 2, function (v) { return String(v).trim(); }],
    ['password', 3, function (v) { return String(v).trim(); }],
    ['phone', 4, function (v) { return normalizePhone(v); }],
    ['code', 5, function (v) { return String(v).trim(); }],
    ['level', 6, function (v) { return String(v).trim(); }],
    ['rateWeekday', 7, function (v) { return v === '' ? '' : numVal(v); }],
    ['rateHoliday', 8, function (v) { return v === '' ? '' : numVal(v); }],
    ['expected', 9, function (v) { return v === '' ? '' : numVal(v); }],
    ['language', 10, function (v) { return String(v).trim(); }],
    ['performance', 11, function (v) { return String(v).trim(); }],
    ['quality', 12, function (v) { return String(v).trim(); }],
    ['openEnded', 13, function (v) { return String(v).trim(); }],
    ['note', 14, function (v) { return String(v).trim(); }],
    ['status', 15, function (v) { return v; }]
  ];
  colMap.forEach(function (m) {
    if (data[m[0]] !== undefined) setCell(SHEET.interviewers, row._row, m[1], m[2](data[m[0]]));
  });
  if (newAccount !== String(row['帳號']).trim()) {
    setCell(SHEET.interviewers, row._row, 1, newAccount);
    bookingRows().forEach(function (r) {
      if (String(r['訪員帳號']).trim() === String(row['帳號']).trim()) {
        setCell(SHEET.bookings, r._row, 5, newAccount);
      }
    });
  }
  logAudit(user.account, '編輯訪員', newAccount);
  return { ok: true };
}

function deleteInterviewer(user, data) {
  requireFields(data, ['account']);
  var row = findInterviewer(data.account);
  if (!row) throw new Error('找不到訪員：' + data.account);
  var name = String(row['姓名'] || '');
  deleteRow(SHEET.interviewers, row._row);
  logAudit(user.account, '刪除訪員', name + '（' + data.account + '）');
  return { ok: true };
}

/**
 * 批次匯入：每行一位，格式「姓名,密碼,訪編,等級」
 * 密碼/訪編/等級可省略（只寫姓名也可以），密碼省略預設 1234，帳號＝姓名。
 * 逗號或 Tab 分隔；標題列（姓名…）自動跳過。
 */
function importInterviewers(user, data) {
  requireFields(data, ['text']);
  var lines = String(data.text).split(/\r?\n/);
  var added = 0, skipped = [];
  var existing = {};
  readTable(SHEET.interviewers).forEach(function (r) {
    existing[String(r['帳號']).trim()] = true;
  });
  lines.forEach(function (line, idx) {
    var trimmed = line.trim();
    if (!trimmed) return;
    var parts = trimmed.split(/[,\t，]/).map(function (p) { return p.trim(); });
    if (parts[0] === '姓名') return; // 標題列
    var name = parts[0];
    if (!name) {
      skipped.push('第 ' + (idx + 1) + ' 行格式錯誤：' + trimmed);
      return;
    }
    if (existing[name]) {
      skipped.push('帳號 ' + name + ' 已存在，跳過');
      return;
    }
    appendRow(SHEET.interviewers, interviewerRowValues({
      name: name,
      password: parts[1] || '1234',
      code: parts[2] || '',
      level: parts[3] || ''
    }, name));
    existing[name] = true;
    added++;
  });
  logAudit(user.account, '批次匯入訪員', '新增 ' + added + ' 人，跳過 ' + skipped.length + ' 筆');
  return { ok: true, added: added, skipped: skipped };
}

/* ---- 督導名單 ---- */

function supervisorToObj(r) {
  return {
    account: String(r['帳號'] || '').trim(),
    name: String(r['姓名'] || '').trim(),
    phone: normalizePhone(r['手機']),
    title: String(r['職稱'] || '').trim(),
    status: String(r['狀態'] || '啟用').trim() || '啟用',
    createdAt: r['建立時間'] instanceof Date
      ? Utilities.formatDate(r['建立時間'], TZ, 'yyyy-MM-dd HH:mm:ss')
      : String(r['建立時間'] || '')
  };
}

function listSupervisors() {
  var list = supervisorRows().map(supervisorToObj)
    .sort(function (a, b) { return a.account < b.account ? -1 : 1; });
  return { ok: true, supervisors: list };
}

/** 新增督導：data { name, phone, title?, account? }，帳號預設＝手機號碼 */
function addSupervisor(user, data) {
  requireFields(data, ['name', 'phone']);
  var phone = normalizePhone(data.phone);
  var account = data.account ? String(data.account).trim() : phone;
  if (!account) throw new Error('缺少必填欄位：account');
  if (findSupervisor(account)) throw new Error('督導帳號 ' + account + ' 已存在');
  appendRow(SHEET.supervisors, [
    account, String(data.name).trim(), phone,
    String(data.title || '').trim(), '啟用', nowStr()
  ]);
  logAudit(user.account, '新增督導', data.name + '（' + account + '）');
  return { ok: true };
}

/** 編輯督導：data { account, name?, phone?, title?, status?, newAccount? } */
function updateSupervisor(user, data) {
  requireFields(data, ['account']);
  var row = findSupervisor(data.account);
  if (!row) throw new Error('找不到督導：' + data.account);
  var newAccount = data.newAccount ? String(data.newAccount).trim() : String(row['帳號']).trim();
  if (newAccount !== String(row['帳號']).trim() && findSupervisor(newAccount)) {
    throw new Error('督導帳號 ' + newAccount + ' 已存在');
  }
  if (data.status !== undefined) {
    if (['啟用', '停用'].indexOf(data.status) < 0) throw new Error('狀態錯誤');
    if (data.status === '停用' && String(row['帳號']).trim() === user.account) {
      throw new Error('不能停用自己的督導帳號');
    }
  }
  if (data.name !== undefined) setCell(SHEET.supervisors, row._row, 2, String(data.name).trim());
  if (data.phone !== undefined) setCell(SHEET.supervisors, row._row, 3, normalizePhone(data.phone));
  if (data.title !== undefined) setCell(SHEET.supervisors, row._row, 4, String(data.title).trim());
  if (data.status !== undefined) setCell(SHEET.supervisors, row._row, 5, data.status);
  if (newAccount !== String(row['帳號']).trim()) {
    setCell(SHEET.supervisors, row._row, 1, newAccount);
  }
  logAudit(user.account, '編輯督導', newAccount);
  return { ok: true };
}

function deleteSupervisor(user, data) {
  requireFields(data, ['account']);
  var row = findSupervisor(data.account);
  if (!row) throw new Error('找不到督導：' + data.account);
  if (String(row['帳號']).trim() === user.account) {
    throw new Error('不能刪除自己的督導帳號');
  }
  var name = String(row['姓名'] || '');
  deleteRow(SHEET.supervisors, row._row);
  logAudit(user.account, '刪除督導', name + '（' + data.account + '）');
  return { ok: true };
}

/* ---- 代登記 / 名單 / 簽到管理 ---- */

function proxyBook(user, data) {
  requireFields(data, ['account', 'date', 'shift', 'seat']);
  var row = findInterviewer(data.account);
  if (!row) throw new Error('找不到訪員：' + data.account);
  if (String(row['狀態'] || '啟用').trim() === '停用') throw new Error('此訪員已停用');
  return doBook(user.account,
    { account: String(row['帳號']).trim(), name: String(row['姓名'] || '').trim() },
    String(data.date), String(data.shift), String(data.seat), true);
}

function roster(data) {
  requireFields(data, ['date', 'shift']);
  var list = bookingRows(String(data.date), String(data.shift))
    .map(function (r) { return bookingToObj(r, null); })
    .sort(function (a, b) { return SEATS.indexOf(a.seat) - SEATS.indexOf(b.seat); });
  var openCount = openSeatRows(String(data.date), String(data.shift)).length;
  return { ok: true, date: data.date, shift: data.shift, openCount: openCount, roster: list };
}

function adminCancel(user, data) {
  requireFields(data, ['id']);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var row = findBookingById(data.id);
    if (!row) throw new Error('找不到此登記');
    var desc = row['訪員姓名'] + ' ' + dateStr(row['日期']) + ' ' + row['班別'] + ' ' + row['席次'];
    deleteRow(SHEET.bookings, row._row);
    logAudit(user.account, '取消登記（管理員）', desc);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

function setCheckinStatus(user, data) {
  requireFields(data, ['id', 'status']);
  var allowed = ['未簽到', '已簽到', '遲到', '未到', '請假'];
  if (allowed.indexOf(data.status) < 0) throw new Error('簽到狀態錯誤');
  var row = findBookingById(data.id);
  if (!row) throw new Error('找不到此登記');
  setCell(SHEET.bookings, row._row, 8, data.status);
  if (data.status === '已簽到' || data.status === '遲到') {
    if (!String(row['簽到時間'] || '').trim()) setCell(SHEET.bookings, row._row, 9, nowStr());
  } else if (data.status === '未簽到') {
    setCell(SHEET.bookings, row._row, 9, '');
  }
  logAudit(user.account, '設定簽到狀態',
    row['訪員姓名'] + ' ' + dateStr(row['日期']) + ' ' + row['班別'] + ' ' + row['席次'] +
    ' → ' + data.status);
  return { ok: true };
}

/* ---- 統計 ---- */

/** data: { month: 'yyyy-MM' } 或 { from: 'yyyy-MM-dd', to: 'yyyy-MM-dd' } */
function stats(data) {
  var from, to, label;
  if (data.from && data.to) {
    from = String(data.from); to = String(data.to); label = from + '～' + to;
  } else {
    var month = String(data.month || todayStr().slice(0, 7));
    from = month + '-01';
    var p = month.split('-');
    var lastDay = new Date(Date.UTC(+p[0], +p[1], 0)).getUTCDate();
    to = month + '-' + pad2(lastDay);
    label = month;
  }
  var times = shiftTimesOf(getSettingsMap());
  var byAccount = {};
  readTable(SHEET.interviewers).forEach(function (r) {
    var account = String(r['帳號']).trim();
    byAccount[account] = blankStat(account, String(r['姓名'] || '').trim());
    byAccount[account].code = r['訪編'] === null || r['訪編'] === undefined ? '' : String(r['訪編']).trim();
    byAccount[account].level = String(r['等級'] || '').trim();
  });
  bookingRows().forEach(function (r) {
    var d = dateStr(r['日期']);
    if (d < from || d > to) return;
    var account = String(r['訪員帳號']).trim();
    if (!byAccount[account]) {
      byAccount[account] = blankStat(account, String(r['訪員姓名'] || '').trim());
    }
    var s = byAccount[account];
    var shift = String(r['班別']).trim();
    var status = String(r['簽到狀態'] || '未簽到').trim();
    s.booked++;
    if (s.byShift[shift] !== undefined) s.byShift[shift]++;
    if (status === '已簽到' || status === '遲到') {
      s.attended++;
      if (status === '遲到') s.late++;
      s.hours += shiftHours(times[shift]);
    } else if (status === '未到') s.absent++;
    else if (status === '請假') s.leave++;
  });
  var list = Object.keys(byAccount).map(function (k) {
    var s = byAccount[k];
    s.hours = Math.round(s.hours * 100) / 100;
    var denom = s.attended + s.absent;
    s.attendanceRate = denom > 0 ? Math.round(s.attended / denom * 1000) / 10 : null;
    return s;
  }).sort(function (a, b) { return b.booked - a.booked || (a.account < b.account ? -1 : 1); });
  return { ok: true, label: label, from: from, to: to, stats: list };
}

function blankStat(account, name) {
  return {
    account: account, name: name, code: '', level: '', booked: 0, attended: 0, late: 0,
    absent: 0, leave: 0, hours: 0, attendanceRate: null,
    byShift: { '早班': 0, '午班': 0, '晚班': 0 }
  };
}


/* ---- 報表：週排班表 / 薪資成本 ---- */

function isWeekend(dateString) {
  var p = dateString.split('-');
  var dow = new Date(Date.UTC(+p[0], +p[1] - 1, +p[2])).getUTCDay();
  return dow === 0 || dow === 6;
}

function effectiveShiftTimes() {
  var times = shiftTimesOf(getSettingsMap());
  SHIFTS.forEach(function (shift) {
    if (!times[shift]) times[shift] = DEFAULT_SHIFT_TIMES[shift];
  });
  return times;
}

/**
 * 週排班表 data: { startDate: 'yyyy-MM-dd' }（往後 7 天）
 * 回傳每位訪員每天三班的登記席次、列總計、應排與差異，及每班欄總計。
 */
function weeklySchedule(data) {
  var startDate = String(data.startDate || data.date || todayStr());
  if (!validDate(startDate)) throw new Error('起始日期格式錯誤');
  var dates = [];
  for (var i = 0; i < 7; i++) dates.push(addDays(startDate, i));
  var inWeek = {};
  dates.forEach(function (d) { inWeek[d] = true; });

  var people = {};
  var order = [];
  sortInterviewers(readTable(SHEET.interviewers).map(interviewerToObj)).forEach(function (iv) {
    people[iv.account] = {
      account: iv.account, name: iv.name, code: iv.code, level: iv.level,
      expected: iv.expected, cells: {}, total: 0
    };
    order.push(iv.account);
  });
  var totals = {};
  dates.forEach(function (d) {
    totals[d] = { '早班': 0, '午班': 0, '晚班': 0 };
  });
  bookingRows().forEach(function (r) {
    var d = dateStr(r['日期']);
    if (!inWeek[d]) return;
    var shift = String(r['班別']).trim();
    if (!validShift(shift)) return;
    var account = String(r['訪員帳號']).trim();
    if (!people[account]) {
      people[account] = {
        account: account, name: String(r['訪員姓名'] || '').trim(),
        code: '', level: '', expected: '', cells: {}, total: 0
      };
      order.push(account);
    }
    if (!people[account].cells[d]) people[account].cells[d] = {};
    people[account].cells[d][shift] = String(r['席次'] || '').trim();
    people[account].total++;
    totals[d][shift]++;
  });
  var rows = order.map(function (account) {
    var person = people[account];
    person.diff = person.expected === '' || person.expected === null || person.expected === undefined
      ? null : person.total - numVal(person.expected);
    return person;
  });
  return {
    ok: true, startDate: startDate, endDate: dates[6],
    dates: dates, shifts: SHIFTS, rows: rows, totals: totals
  };
}

/**
 * 薪資成本報表 data: { month: 'yyyy-MM' }
 * 以到班簽到（已簽到/遲到）班次計薪；平日/假日（週六日）分開，
 * 時數依班別時間（未設定用預設早10-12、午13-17、晚18-22），
 * 金額＝時數 × 該訪員時薪平/時薪假。未簽到不計薪，未到另列。
 */
function payrollReport(data) {
  var month = String(data.month || todayStr().slice(0, 7));
  if (!/^\d{4}-\d{2}$/.test(month)) throw new Error('月份格式錯誤');
  var times = effectiveShiftTimes();
  var people = {};
  var order = [];
  sortInterviewers(readTable(SHEET.interviewers).map(interviewerToObj)).forEach(function (iv) {
    people[iv.account] = {
      account: iv.account, name: iv.name, code: iv.code, level: iv.level,
      rateWeekday: iv.rateWeekday, rateHoliday: iv.rateHoliday,
      weekdayShifts: 0, weekdayHours: 0, weekdayPay: 0,
      holidayShifts: 0, holidayHours: 0, holidayPay: 0,
      booked: 0, attended: 0, absent: 0, leave: 0, totalPay: 0
    };
    order.push(iv.account);
  });
  bookingRows().forEach(function (r) {
    var d = dateStr(r['日期']);
    if (d.slice(0, 7) !== month) return;
    var account = String(r['訪員帳號']).trim();
    if (!people[account]) {
      people[account] = {
        account: account, name: String(r['訪員姓名'] || '').trim(), code: '', level: '',
        rateWeekday: 0, rateHoliday: 0,
        weekdayShifts: 0, weekdayHours: 0, weekdayPay: 0,
        holidayShifts: 0, holidayHours: 0, holidayPay: 0,
        booked: 0, attended: 0, absent: 0, leave: 0, totalPay: 0
      };
      order.push(account);
    }
    var person = people[account];
    var shift = String(r['班別']).trim();
    var status = String(r['簽到狀態'] || '未簽到').trim();
    person.booked++;
    if (status === '已簽到' || status === '遲到') {
      person.attended++;
      var hours = shiftHours(times[shift]);
      if (isWeekend(d)) {
        person.holidayShifts++;
        person.holidayHours += hours;
        person.holidayPay += hours * person.rateHoliday;
      } else {
        person.weekdayShifts++;
        person.weekdayHours += hours;
        person.weekdayPay += hours * person.rateWeekday;
      }
    } else if (status === '未到') person.absent++;
    else if (status === '請假') person.leave++;
  });
  var grand = { weekdayShifts: 0, weekdayHours: 0, weekdayPay: 0,
                holidayShifts: 0, holidayHours: 0, holidayPay: 0,
                booked: 0, attended: 0, absent: 0, leave: 0, totalPay: 0 };
  var rows = order.map(function (account) {
    var person = people[account];
    person.weekdayHours = Math.round(person.weekdayHours * 100) / 100;
    person.holidayHours = Math.round(person.holidayHours * 100) / 100;
    person.weekdayPay = Math.round(person.weekdayPay);
    person.holidayPay = Math.round(person.holidayPay);
    person.totalPay = person.weekdayPay + person.holidayPay;
    Object.keys(grand).forEach(function (k) { grand[k] += person[k] || 0; });
    return person;
  });
  grand.weekdayHours = Math.round(grand.weekdayHours * 100) / 100;
  grand.holidayHours = Math.round(grand.holidayHours * 100) / 100;
  return { ok: true, month: month, shiftTimes: times, rows: rows, grand: grand };
}

/* ---- 系統設定 ---- */

function saveSettings(user, data) {
  if (data.shiftTimes) {
    SHIFTS.forEach(function (shift) {
      var v = String(data.shiftTimes[shift] || '').trim();
      if (v && !/^\d{1,2}:\d{2}-\d{1,2}:\d{2}$/.test(v)) {
        throw new Error(shift + '時間格式錯誤，請用 09:00-12:00');
      }
      setSetting(shift + '時間', v);
    });
  }
  if (data.deadline) {
    var d = parseDeadline(JSON.stringify(data.deadline));
    setSetting('截止設定', JSON.stringify(d));
  }
  if (data.announcement !== undefined) {
    setSetting('公告', String(data.announcement || ''));
  }
  logAudit(user.account, '更新系統設定', '');
  return { ok: true, settings: settingsData(), config: configData() };
}

function setDisabledSeats(user, data) {
  var seats = (data.seats || []).filter(validSeat);
  var oldNotes = {};
  disabledSeatList().forEach(function (d) { oldNotes[d.seat] = d.note; });
  var sh = sheet(SHEET.disabled);
  var lastRow = sh.getLastRow();
  if (lastRow > 1) sh.deleteRows(2, lastRow - 1);
  SEATS.forEach(function (seat) {
    if (seats.indexOf(seat) >= 0) {
      appendRow(SHEET.disabled, [seat, oldNotes[seat] || '']);
    }
  });
  logAudit(user.account, '設定停用席次', seats.join(',') || '（無）');
  return { ok: true, disabled: disabledSeatList() };
}
