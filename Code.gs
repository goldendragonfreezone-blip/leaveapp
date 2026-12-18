/** ระบบลาออนไลน์ผ่าน LINE : ส่วนหลังบ้าน (Google Apps Script ผูกกับ Google Sheets) */

var SHEETS = {
  emp:   { name: 'Employees', head: ['empId','name','company','dept','startDate','approver1','approver2','canRequest','workDays','regCode','lineUserId','active'] },
  types: { name: 'LeaveTypes', head: ['typeId','name','quota','paidDays','period','halfDay','countHolidays','needFile','active'] },
  hol:   { name: 'Holidays', head: ['date','name'] },
  req:   { name: 'Requests', head: ['reqId','createdAt','empId','typeId','startDate','endDate','portion','days','paidDays','unpaidDays','reason','fileId','status','step','approver1','approver2','decided1By','decided1At','decided2By','decided2At','note'] },
  set:   { name: 'Settings', head: ['key','value'] },
  log:   { name: 'Log', head: ['time','to','status','detail'] }
};

// quota ว่าง = ตามใบรับรองแพทย์ (ไม่จำกัด) | period: year = ต่อปีปฏิทิน, event = ต่อครั้ง (นับย้อนหลัง 365 วัน)
var DEFAULT_TYPES = [
  ['SICK','ลาป่วย',30,30,'year','Y','N','N','Y'],
  ['PERSONAL','ลากิจ',3,3,'year','Y','N','N','Y'],
  ['VACATION','ลาพักร้อน',6,6,'year','Y','N','N','Y'],
  ['MATERNITY','ลาคลอด',120,60,'event','N','Y','Y','Y'],
  ['SPOUSE','ลาช่วยเหลือคู่สมรสคลอดบุตร',15,15,'event','N','N','Y','Y'],
  ['STERIL','ลาเพื่อทำหมัน','','','event','N','N','Y','Y'],
  ['MILITARY','ลาเพื่อรับราชการทหาร',60,60,'year','N','N','Y','Y'],
  ['ORDAIN','ลาเพื่ออุปสมบท',15,15,'event','N','N','N','Y'],
  ['SPECIAL','ลากิจพิเศษ',5,5,'year','N','N','N','Y'],
  ['CHILDCARE','ลาเพื่อดูแลบุตร (ต่อจากลาคลอด)',15,15,'event','N','Y','Y','Y']
];

// VACATION_MODE: PRORATA = ปีที่ครบ 365 วันได้ตามสัดส่วน, FULL = ครบแล้วได้เต็มทันที
var DEFAULT_SETTINGS = [
  ['VACATION_MODE','PRORATA'],
  ['HR_EMP_IDS',''],
  ['LIFF_ID',''],
  ['LOGIN_CHANNEL_ID',''],
  ['FILE_FOLDER_ID','']
];

/* ---------- ติดตั้ง (รันครั้งเดียว) ---------- */
function setup() {
  var ss = SpreadsheetApp.getActive();
  Object.keys(SHEETS).forEach(function (k) {
    var d = SHEETS[k], sh = ss.getSheetByName(d.name) || ss.insertSheet(d.name);
    sh.getRange(1, 1, sh.getMaxRows(), d.head.length).setNumberFormat('@'); // เก็บเป็นข้อความ กันวันที่และรหัสเพี้ยน
    if (sh.getLastRow() === 0) sh.appendRow(d.head);
    sh.setFrozenRows(1);
  });
  if (rows_('types').length === 0) DEFAULT_TYPES.forEach(function (r) { append_('types', r); });
  if (rows_('set').length === 0) DEFAULT_SETTINGS.forEach(function (r) { append_('set', r); });
  if (rows_('emp').length === 0) importEmployees_();
  if (!setting_('FILE_FOLDER_ID')) {
    setSetting_('FILE_FOLDER_ID', DriveApp.createFolder('ระบบลา - เอกสารแนบ').getId());
  }
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('ระบบลา')
    .addItem('ติดตั้งครั้งแรก', 'setup')
    .addItem('สร้างรายงานรายเดือน', 'askReport')
    .addSeparator()
    .addItem('ตรวจการแจ้งเตือน LINE', 'checkNotify')
    .addItem('ส่งข้อความทดสอบหาพนักงาน', 'askTestPush')
    .addItem('ตั้งเวลาแจ้งเตือนรายวัน (ประมาณ 17:00)', 'installDailyReminder')
    .addItem('ส่งแจ้งเตือนของพรุ่งนี้ตอนนี้ (ทดสอบ)', 'dailyReminder')
    .addToUi();
}

/* ---------- ตัวช่วยอ่านเขียนชีต ---------- */
function sheet_(k) { return SpreadsheetApp.getActive().getSheetByName(SHEETS[k].name); }
function text_(v) {
  if (v === null || v === undefined) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') return Utilities.formatDate(v, 'Asia/Bangkok', 'yyyy-MM-dd');
  return String(v).replace(/^'/, '').trim();
}
var MEMO_ = {}; // อ่านแต่ละชีตครั้งเดียวต่อคำขอ (ลดเวลาอ่าน Google Sheets ซ้ำ ๆ)
function rows_(k) {
  if (MEMO_[k]) return MEMO_[k];
  var v = sheet_(k).getDataRange().getValues(), head = SHEETS[k].head;
  return MEMO_[k] = v.slice(1).map(function (r, i) {
    var o = { _row: i + 2 };
    head.forEach(function (h, j) { o[h] = text_(r[j]); });
    return o;
  }).filter(function (o) { return o[head[0]] !== ''; });
}
function safe_(v) { v = String(v === undefined || v === null ? '' : v); return /^[=+\-@]/.test(v) ? "'" + v : v; } // กันสูตรแฝง
function append_(k, arr) {
  delete MEMO_[k];
  var sh = sheet_(k);
  sh.getRange(sh.getLastRow() + 1, 1, 1, arr.length).setNumberFormat('@').setValues([arr.map(safe_)]);
}
function update_(k, row, patch) {
  delete MEMO_[k];
  var head = SHEETS[k].head, sh = sheet_(k);
  Object.keys(patch).forEach(function (key) {
    sh.getRange(row, head.indexOf(key) + 1).setNumberFormat('@').setValue(safe_(patch[key]));
  });
}
function setting_(key) { var r = rows_('set').filter(function (x) { return x.key === key; })[0]; return r ? r.value : ''; }
function setSetting_(key, value) {
  var r = rows_('set').filter(function (x) { return x.key === key; })[0];
  if (r) update_('set', r._row, { value: value }); else append_('set', [key, value]);
}

/* ---------- วันที่และสิทธิ ---------- */
function ymd_(d) { return d.toISOString().slice(0, 10); }
function date_(s) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(s)) throw new Error('วันที่ไม่ถูกต้อง');
  var d = new Date(s + 'T00:00:00Z');
  if (isNaN(d.getTime()) || ymd_(d) !== s) throw new Error('วันที่ไม่ถูกต้อง');
  return d;
}
function addDays_(d, n) { return new Date(d.getTime() + n * 86400000); }
function today_() { return Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd'); }

/** สิทธิพักร้อน ณ วันที่จะลา */
function vacationQuota_(emp, onDate, full, mode) {
  if (!emp.startDate) return 0;
  var anniv = addDays_(date_(emp.startDate), 365), d = date_(onDate);
  if (d < anniv) return 0;
  if (mode === 'FULL' || d.getUTCFullYear() > anniv.getUTCFullYear()) return full;
  var yearEnd = date_(anniv.getUTCFullYear() + '-12-31');
  var remain = (yearEnd - anniv) / 86400000 + 1;
  return Math.round(full * remain / 365 * 2) / 2; // ปัดเป็นครึ่งวัน
}

function countDays_(emp, type, start, end, portion) {
  var s = date_(start), e = date_(end);
  if (e < s) throw new Error('วันสิ้นสุดอยู่ก่อนวันเริ่ม');
  if ((e - s) / 86400000 > 200) throw new Error('ช่วงวันลายาวเกินไป');
  var work = (emp.workDays || '1,2,3,4,5,6').split(',').map(Number); // 0=อาทิตย์ ... 6=เสาร์
  var hol = {};
  rows_('hol').forEach(function (h) { hol[h.date] = true; });
  var n = 0;
  for (var d = s; d <= e; d = addDays_(d, 1)) {
    if (type.countHolidays === 'Y' || (work.indexOf(d.getUTCDay()) >= 0 && !hol[ymd_(d)])) n++;
  }
  if (n === 0) throw new Error('ช่วงที่เลือกเป็นวันหยุดทั้งหมด');
  if (portion !== 'FULL') {
    if (type.halfDay !== 'Y') throw new Error('การลาประเภทนี้ลาครึ่งวันไม่ได้');
    if (start !== end) throw new Error('ลาครึ่งวันต้องเลือกวันเดียว');
    n = 0.5;
  }
  return n;
}

/** สรุปสิทธิ: quota/paid = null หมายถึงไม่จำกัด ใบที่รออนุมัตินับเป็นใช้แล้ว */
function balance_(emp, type, onDate, requests) {
  var quota = type.quota === '' ? null : Number(type.quota);
  var paid = type.paidDays === '' ? null : Number(type.paidDays);
  if (type.typeId === 'VACATION') {
    quota = vacationQuota_(emp, onDate, quota, setting_('VACATION_MODE'));
    paid = quota;
  }
  var from = ymd_(addDays_(date_(onDate), -365));
  var used = 0, usedPaid = 0;
  requests.forEach(function (r) {
    if (r.empId !== emp.empId || r.typeId !== type.typeId) return;
    if (r.status !== 'PENDING' && r.status !== 'APPROVED') return;
    var inPeriod = type.period === 'year' ? r.startDate.slice(0, 4) === onDate.slice(0, 4) : r.startDate > from;
    if (inPeriod) { used += Number(r.days); usedPaid += Number(r.paidDays); }
  });
  return { quota: quota, used: used, left: quota === null ? null : Math.max(0, quota - used),
           paidLeft: paid === null ? null : Math.max(0, paid - usedPaid) };
}

/* ---------- ตรวจตัวตนจาก LINE ---------- */
function lineUserId_(idToken) {
  if (!idToken) throw new Error('กรุณาเปิดผ่าน LINE');
  var cache = CacheService.getScriptCache(), key = 'tok_' + String(idToken).slice(-120);
  var hit = cache.get(key);
  if (hit) return hit; // เคยตรวจกับ LINE แล้วและโทเคนยังไม่หมดอายุ ไม่ต้องเรียก LINE ซ้ำทุกครั้ง
  var res = UrlFetchApp.fetch('https://api.line.me/oauth2/v2.1/verify', {
    method: 'post', muteHttpExceptions: true,
    payload: { id_token: idToken, client_id: setting_('LOGIN_CHANNEL_ID') }
  });
  if (res.getResponseCode() !== 200) throw new Error('AUTH');
  var info = JSON.parse(res.getContentText());
  var ttl = Math.min(1200, Number(info.exp) - Math.floor(Date.now() / 1000) - 30); // เก็บไม่เกิน 20 นาที และไม่เกินอายุโทเคน
  if (info.sub && ttl > 0) cache.put(key, info.sub, ttl);
  return info.sub;
}

/* ---------- จุดรับคำสั่งจากหน้าเว็บ ---------- */
function doGet() { return json_({ ok: true, data: 'leave api' }); }

function doPost(e) {
  MEMO_ = {};
  try {
    var body = JSON.parse(e.postData.contents);
    var uid = lineUserId_(body.idToken);
    var lock = LockService.getScriptLock();
    lock.waitLock(20000);
    var out, outbox = [];
    try {
      out = route_(uid, body.action, body.data || {}, outbox);
      SpreadsheetApp.flush();
    } finally { lock.releaseLock(); }
    pushMany_(outbox);
    return json_({ ok: true, data: out });
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  }
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function route_(uid, action, d, outbox) {
  if (action === 'register') return register_(uid, d);
  var emps = rows_('emp');
  var me = emps.filter(function (x) { return x.lineUserId === uid && x.active !== 'N'; })[0];
  if (!me) return { registered: false };
  if (action === 'home') return home_(me, emps);
  if (action === 'preview') return preview_(me, d);
  if (action === 'create') return create_(me, emps, d, outbox);
  if (action === 'decide') return decide_(me, emps, d, outbox);
  if (action === 'cancel') return cancel_(me, emps, d, outbox);
  if (action === 'team') return team_(me, emps).map(function (e) { return { empId: e.empId, name: e.name, dept: e.dept }; });
  if (action === 'history') return history_(me, emps, d);
  if (action === 'calendar') return calendar_(me, emps, d);
  throw new Error('คำสั่งไม่ถูกต้อง');
}

function register_(uid, d) {
  var cache = CacheService.getScriptCache(), key = 'try_' + uid, tries = Number(cache.get(key) || 0);
  if (tries >= 5) throw new Error('ใส่รหัสผิดหลายครั้ง กรุณาลองใหม่ภายหลัง');
  var emps = rows_('emp');
  if (emps.some(function (x) { return x.lineUserId === uid; })) return { registered: true };
  var emp = emps.filter(function (x) {
    return x.empId === String(d.empId || '').trim().toUpperCase() && x.regCode !== '' && x.regCode === String(d.code || '').trim() && x.active !== 'N';
  })[0];
  if (!emp) { cache.put(key, String(tries + 1), 3600); throw new Error('รหัสพนักงานหรือรหัสลงทะเบียนไม่ถูกต้อง'); }
  if (emp.lineUserId) throw new Error('รหัสพนักงานนี้ผูก LINE แล้ว กรุณาติดต่อ HR');
  update_('emp', emp._row, { lineUserId: uid, regCode: '' });
  return { registered: true };
}

function view_(r, types, emps) {
  var t = types.filter(function (x) { return x.typeId === r.typeId; })[0];
  var p = emps.filter(function (x) { return x.empId === r.empId; })[0] || {};
  return { reqId: r.reqId, empId: r.empId, name: p.name, dept: p.dept, type: t ? t.name : r.typeId, startDate: r.startDate, endDate: r.endDate,
           portion: r.portion, days: Number(r.days), unpaidDays: Number(r.unpaidDays), reason: r.reason,
           hasFile: r.fileId !== '', status: r.status, step: Number(r.step), twoSteps: r.approver2 !== '', note: r.note };
}
function currentApprover_(r) { return r.status !== 'PENDING' ? '' : (r.step === '2' ? r.approver2 : r.approver1); }

function home_(me, emps) {
  var types = rows_('types').filter(function (t) { return t.active === 'Y'; });
  var reqs = rows_('req'), today = today_();
  var mine = reqs.filter(function (r) { return r.empId === me.empId; }).reverse().slice(0, 20);
  var todo = reqs.filter(function (r) { return currentApprover_(r) === me.empId; });
  return {
    registered: true, name: me.name, dept: me.dept, company: me.company, canRequest: me.canRequest === 'Y', today: today,
    isApprover: team_(me, emps).length > 0,
    types: types.map(function (t) {
      var b = balance_(me, t, today, reqs);
      return { typeId: t.typeId, name: t.name, halfDay: t.halfDay === 'Y', needFile: t.needFile === 'Y', quota: b.quota, left: b.left };
    }),
    mine: mine.map(function (r) { return view_(r, types, emps); }),
    todo: todo.map(function (r) {
      var v = view_(r, types, emps);
      v.sameDays = reqs.filter(function (x) {
        var p = emps.filter(function (y) { return y.empId === x.empId; })[0] || {};
        return x.reqId !== r.reqId && x.empId !== r.empId && p.dept === v.dept && x.status !== 'REJECTED' && x.status !== 'CANCELLED' &&
               x.startDate <= r.endDate && x.endDate >= r.startDate;
      }).map(function (x) { return view_(x, types, emps).name; });
      return v;
    })
  };
}


/* ---------- ทีมของผู้อนุมัติ ประวัติ ปฏิทิน ---------- */
function isHr_(me) { return setting_('HR_EMP_IDS').split(',').map(function (x) { return x.trim(); }).indexOf(me.empId) >= 0; }
/** คนที่ผู้ใช้นี้มีสิทธิ์ดูข้อมูล: ลูกทีมที่ตนเป็นผู้อนุมัติ (HR เห็นทุกคน) */
function team_(me, emps) {
  var hr = isHr_(me);
  return emps.filter(function (e) {
    return e.active !== 'N' && e.canRequest === 'Y' && e.empId !== me.empId && (hr || e.approver1 === me.empId || e.approver2 === me.empId);
  });
}
function holMap_() { var h = {}; rows_('hol').forEach(function (x) { h[x.date] = x.name; }); return h; }
/** วันนี้ (ymd) นับเป็นวันที่พนักงานคนนี้หยุดงานตามใบลานี้หรือไม่ */
function isLeaveDay_(emp, type, ymd, hol) {
  if (type && type.countHolidays === 'Y') return true;
  var work = (emp.workDays || '1,2,3,4,5,6').split(',').map(Number);
  return work.indexOf(date_(ymd).getUTCDay()) >= 0 && !hol[ymd];
}
function publicType_(t) { return t && t.typeId === 'STERIL' ? 'ลา' : (t ? t.name : ''); } // ประเภทที่อ่อนไหว ไม่โชว์บนปฏิทิน

function history_(me, emps, d) {
  var emp = team_(me, emps).filter(function (e) { return e.empId === String(d.empId || ''); })[0];
  if (!emp) throw new Error('ไม่มีสิทธิ์ดูประวัติของพนักงานคนนี้');
  var types = rows_('types').filter(function (t) { return t.active === 'Y'; }), reqs = rows_('req'), today = today_();
  var mine = reqs.filter(function (r) { return r.empId === emp.empId; });
  var main = ['VACATION', 'PERSONAL', 'SPECIAL', 'SICK'];
  var tiles = [];
  types.forEach(function (t) {
    var b = balance_(emp, t, today, reqs);
    if (main.indexOf(t.typeId) >= 0 || b.used > 0) tiles.push({ name: t.name, used: b.used, left: b.left, quota: b.quota });
  });
  return { empId: emp.empId, name: emp.name, dept: emp.dept, tiles: tiles,
           requests: mine.reverse().slice(0, 50).map(function (r) { return view_(r, types, emps); }) };
}

function calendar_(me, emps, d) {
  var month = String(d.month || today_().slice(0, 7));
  if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(month)) throw new Error('เดือนไม่ถูกต้อง');
  var first = month + '-01';
  var last = ymd_(new Date(Date.UTC(Number(month.slice(0, 4)), Number(month.slice(5)), 0))); // วันสุดท้ายของเดือน
  var team = team_(me, emps), types = rows_('types'), hol = holMap_(), items = [];
  rows_('req').forEach(function (r) {
    if (r.status !== 'PENDING' && r.status !== 'APPROVED') return;
    if (r.startDate > last || r.endDate < first) return;
    var emp = team.filter(function (e) { return e.empId === r.empId; })[0];
    if (!emp) return;
    var t = types.filter(function (x) { return x.typeId === r.typeId; })[0];
    var days = [], from = r.startDate > first ? r.startDate : first, to = r.endDate < last ? r.endDate : last;
    for (var x = date_(from); ymd_(x) <= to; x = addDays_(x, 1)) { if (isLeaveDay_(emp, t, ymd_(x), hol)) days.push(ymd_(x)); }
    if (days.length) items.push({ name: emp.name, dept: emp.dept, type: publicType_(t), portion: r.portion, status: r.status, days: days });
  });
  var holidays = [];
  Object.keys(hol).forEach(function (k) { if (k >= first && k <= last) holidays.push({ date: k, name: hol[k] }); });
  return { month: month, holidays: holidays, items: items };
}

/** แจ้งผู้อนุมัติล่วงหน้า 1 วันว่าพรุ่งนี้ใครลา (ตั้งให้รันทุกวันด้วย installDailyReminder) */
function dailyReminder() {
  MEMO_ = {};
  var tomorrow = ymd_(addDays_(date_(today_()), 1));
  var emps = rows_('emp'), types = rows_('types'), hol = holMap_();
  var leaves = rows_('req').filter(function (r) { return r.status === 'APPROVED' && r.startDate <= tomorrow && r.endDate >= tomorrow; })
    .map(function (r) {
      var e = emps.filter(function (x) { return x.empId === r.empId; })[0];
      var t = types.filter(function (x) { return x.typeId === r.typeId; })[0];
      return e && isLeaveDay_(e, t, tomorrow, hol) ? { empId: e.empId, name: e.name, type: publicType_(t), portion: r.portion } : null;
    }).filter(Boolean);
  if (!leaves.length) return 0;
  var hrIds = setting_('HR_EMP_IDS').split(',').map(function (x) { return x.trim(); }), ids = {};
  emps.forEach(function (e) {
    if (e.active === 'N' || e.canRequest !== 'Y') return;
    [e.approver1, e.approver2].forEach(function (a) { if (a) ids[a] = true; });
  });
  hrIds.forEach(function (h) { if (h) ids[h] = true; });
  var sent = 0;
  Object.keys(ids).forEach(function (id) {
    var boss = emps.filter(function (x) { return x.empId === id; })[0];
    if (!boss || boss.active === 'N') return;
    var all = hrIds.indexOf(id) >= 0;
    var mine = leaves.filter(function (l) {
      var e = emps.filter(function (x) { return x.empId === l.empId; })[0];
      return all || e.approver1 === id || e.approver2 === id;
    });
    if (!mine.length) return;
    var text = 'พรุ่งนี้ (' + thai_(tomorrow) + ') มีผู้ลา ' + mine.length + ' คน\n' + mine.map(function (l) {
      return '• ' + l.name + ' (' + l.type + (l.portion === 'AM' ? ' ครึ่งเช้า' : l.portion === 'PM' ? ' ครึ่งบ่าย' : '') + ')';
    }).join('\n') + link_();
    push_(boss.lineUserId, text, id); sent++;
  });
  return sent;
}

function installDailyReminder() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'dailyReminder') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('dailyReminder').timeBased().everyDays(1).atHour(17).inTimezone('Asia/Bangkok').create();
  SpreadsheetApp.getUi().alert('ตั้งเวลาแล้ว ระบบจะแจ้งผู้อนุมัติทุกวันช่วง 17:00-18:00 ว่าพรุ่งนี้ใครลา (ถ้าไม่มีใครลาจะไม่ส่ง)');
}

/** ตรวจว่าทำไมแจ้งเตือนไม่ออก: โทเคน, LIFF ID, ผู้อนุมัติลงทะเบียนหรือยัง */
function checkNotify() {
  var emps = rows_('emp'), lines = [];
  lines.push('LINE_TOKEN: ' + (PropertiesService.getScriptProperties().getProperty('LINE_TOKEN') ? 'มี' : 'ไม่มี  <-- ต้องใส่ใน Project Settings > Script properties'));
  lines.push('LIFF_ID ในชีต Settings: ' + (setting_('LIFF_ID') ? 'มี' : 'ว่าง (ข้อความจะไม่มีลิงก์)'));
  var ids = {};
  emps.forEach(function (e) { if (e.canRequest === 'Y') [e.approver1, e.approver2].forEach(function (a) { if (a) ids[a] = true; }); });
  lines.push('ผู้อนุมัติ:');
  Object.keys(ids).forEach(function (id) {
    var p = emps.filter(function (x) { return x.empId === id; })[0];
    lines.push(' - ' + id + ' ' + (p ? p.name : '(ไม่พบ)') + ': ' + (p && p.lineUserId ? 'ลงทะเบียนแล้ว' : 'ยังไม่ลงทะเบียน  <-- จะไม่ได้รับข้อความ'));
  });
  lines.push('ดูผลการส่งล่าสุดได้ที่ชีต Log');
  SpreadsheetApp.getUi().alert(lines.join('\n'));
}
function askTestPush() {
  var ui = SpreadsheetApp.getUi();
  var a = ui.prompt('รหัสพนักงานที่จะส่งข้อความทดสอบหา', ui.ButtonSet.OK_CANCEL);
  if (a.getSelectedButton() !== ui.Button.OK) return;
  var id = a.getResponseText().trim().toUpperCase();
  var p = rows_('emp').filter(function (x) { return x.empId === id; })[0];
  if (!p || !p.lineUserId) return ui.alert('ไม่พบรหัสนี้ หรือยังไม่ได้ลงทะเบียน LINE');
  var code = push_(p.lineUserId, 'ทดสอบการแจ้งเตือนจากระบบลา', id);
  ui.alert(code === 200 ? 'ส่งแล้ว ให้ตรวจที่ LINE ของ ' + p.name : 'ส่งไม่สำเร็จ (รหัส ' + code + ') ดูรายละเอียดในชีต Log');
}


/** คำนวณวันลาและส่วนที่ไม่ได้รับค่าจ้าง */
function calc_(me, d) {
  if (me.canRequest !== 'Y') throw new Error('บัญชีนี้ใช้สำหรับอนุมัติ ไม่ต้องยื่นลาในระบบ');
  var type = rows_('types').filter(function (t) { return t.typeId === d.typeId && t.active === 'Y'; })[0];
  if (!type) throw new Error('กรุณาเลือกประเภทการลา');
  var portion = ['FULL', 'AM', 'PM'].indexOf(d.portion) >= 0 ? d.portion : 'FULL';
  var days = countDays_(me, type, d.startDate, d.endDate, portion);
  if (type.period === 'year' && d.startDate.slice(0, 4) !== d.endDate.slice(0, 4)) throw new Error('ลาข้ามปี กรุณาแยกเป็น 2 ใบ');
  var reqs = rows_('req');
  var clash = reqs.some(function (r) {
    if (r.empId !== me.empId || (r.status !== 'PENDING' && r.status !== 'APPROVED')) return false;
    if (r.startDate > d.endDate || r.endDate < d.startDate) return false;
    return portion === 'FULL' || r.portion === 'FULL' || r.portion === portion; // เช้ากับบ่ายวันเดียวกันได้
  });
  if (clash) throw new Error('มีใบลาช่วงนี้อยู่แล้ว');
  var b = balance_(me, type, d.startDate, reqs);
  var paid = b.paidLeft === null ? days : Math.min(days, b.paidLeft);
  return { type: type, portion: portion, days: days, paidDays: paid, unpaidDays: days - paid };
}
function preview_(me, d) { var c = calc_(me, d); return { days: c.days, unpaidDays: c.unpaidDays }; }

function create_(me, emps, d, outbox) {
  var c = calc_(me, d);
  if (!me.approver1) throw new Error('ยังไม่ได้กำหนดผู้อนุมัติ กรุณาติดต่อ HR');
  var reason = String(d.reason || '').trim().slice(0, 500);
  if (!reason) throw new Error('กรุณาใส่เหตุผล');
  if (c.type.needFile === 'Y' && !d.file) throw new Error('การลาประเภทนี้ต้องแนบเอกสาร');
  var fileId = d.file ? saveFile_(me, d.file) : '';
  var reqId = 'L' + Utilities.getUuid().slice(0, 8).toUpperCase();
  append_('req', [reqId, new Date().toISOString(), me.empId, c.type.typeId, d.startDate, d.endDate, c.portion, c.days, c.paidDays, c.unpaidDays,
                  reason, fileId, 'PENDING', '1', me.approver1, me.approver2, '', '', '', '', '']);
  notify_(outbox, emps, me.approver1, 'มีใบลารออนุมัติ\n' + me.name + '\n' + c.type.name + ' ' + range_(d.startDate, d.endDate) + ' (' + c.days + ' วัน)' + link_());
  return { reqId: reqId };
}

function saveFile_(me, f) {
  var okTypes = ['image/jpeg', 'image/png', 'application/pdf'];
  if (okTypes.indexOf(f.type) < 0) throw new Error('แนบได้เฉพาะ JPG, PNG หรือ PDF');
  var bytes = Utilities.base64Decode(f.base64);
  if (bytes.length > 5 * 1024 * 1024) throw new Error('ไฟล์ใหญ่เกิน 5 MB');
  var ext = f.type === 'application/pdf' ? '.pdf' : f.type === 'image/png' ? '.png' : '.jpg';
  var blob = Utilities.newBlob(bytes, f.type, me.empId + '_' + today_() + ext);
  return DriveApp.getFolderById(setting_('FILE_FOLDER_ID')).createFile(blob).getId();
}

function find_(reqId) {
  var r = rows_('req').filter(function (x) { return x.reqId === reqId; })[0];
  if (!r) throw new Error('ไม่พบใบลา');
  return r;
}

function decide_(me, emps, d, outbox) {
  var r = find_(d.reqId);
  if (currentApprover_(r) !== me.empId) throw new Error('ใบลานี้ไม่ได้รอคุณอนุมัติ หรือดำเนินการไปแล้ว');
  var note = String(d.note || '').trim().slice(0, 300);
  var now = new Date().toISOString(), patch = { note: note };
  patch['decided' + r.step + 'By'] = me.empId;
  patch['decided' + r.step + 'At'] = now;
  var owner = emps.filter(function (x) { return x.empId === r.empId; })[0];
  var t = rows_('types').filter(function (x) { return x.typeId === r.typeId; })[0];
  var what = owner.name + '\n' + t.name + ' ' + range_(r.startDate, r.endDate) + ' (' + r.days + ' วัน)';
  if (d.approve !== true) {
    patch.status = 'REJECTED';
    notify_(outbox, emps, r.empId, 'ใบลาไม่ได้รับอนุมัติ\n' + what + (note ? '\nหมายเหตุ: ' + note : '') + link_());
  } else if (r.step === '1' && r.approver2) {
    patch.step = '2';
    notify_(outbox, emps, r.approver2, 'มีใบลารออนุมัติ (ผ่านหัวหน้าแล้ว)\n' + what + link_());
  } else {
    patch.status = 'APPROVED';
    notify_(outbox, emps, r.empId, 'ใบลาได้รับอนุมัติแล้ว\n' + what + link_());
    setting_('HR_EMP_IDS').split(',').forEach(function (id) { notify_(outbox, emps, id.trim(), 'ใบลาอนุมัติแล้ว (แจ้ง HR)\n' + what); });
  }
  update_('req', r._row, patch);
  return { status: patch.status || 'PENDING' };
}

function cancel_(me, emps, d, outbox) {
  var r = find_(d.reqId);
  if (r.empId !== me.empId || r.status !== 'PENDING') throw new Error('ยกเลิกได้เฉพาะใบลาของตัวเองที่ยังรออนุมัติ');
  update_('req', r._row, { status: 'CANCELLED' });
  notify_(outbox, emps, currentApprover_(r), me.name + ' ยกเลิกใบลา ' + range_(r.startDate, r.endDate));
  return { status: 'CANCELLED' };
}

/* ---------- แจ้งเตือน ---------- */
function thai_(s) { var p = s.split('-'); return Number(p[2]) + '/' + Number(p[1]) + '/' + (Number(p[0]) + 543); }
function range_(a, b) { return a === b ? thai_(a) : thai_(a) + ' - ' + thai_(b); }
function link_() { var id = setting_('LIFF_ID'); return id ? '\nเปิดดู: https://liff.line.me/' + id : ''; }
function notify_(outbox, emps, empId, text) {
  var p = emps.filter(function (x) { return x.empId === empId; })[0];
  if (p && p.lineUserId) outbox.push({ to: p.lineUserId, text: text, who: empId });
  else if (empId) log_(empId, 'ข้าม', 'ยังไม่ได้ลงทะเบียน LINE');
}
function log_(who, status, detail) {
  try { // ไม่เก็บเนื้อหาข้อความ เก็บแค่ผลการส่ง
    var sh = sheet_('log') || SpreadsheetApp.getActive().insertSheet(SHEETS.log.name);
    if (sh.getLastRow() === 0) sh.appendRow(SHEETS.log.head);
    sh.getRange(sh.getLastRow() + 1, 1, 1, 4).setNumberFormat('@').setValues([[new Date().toISOString(), safe_(who), safe_(status), safe_(String(detail || '').slice(0, 200))]]);
  } catch (err) { console.warn(err); }
}
/** ส่งหลายข้อความพร้อมกัน (เร็วกว่าส่งทีละข้อความ) */
function pushMany_(list) {
  if (!list.length) return;
  var token = PropertiesService.getScriptProperties().getProperty('LINE_TOKEN');
  if (!token) { list.forEach(function (m) { log_(m.who || m.to, 'ล้มเหลว', 'ยังไม่ได้ตั้ง LINE_TOKEN'); }); return; }
  var reqs = list.map(function (m) {
    return { url: 'https://api.line.me/v2/bot/message/push', method: 'post', contentType: 'application/json', muteHttpExceptions: true,
             headers: { Authorization: 'Bearer ' + token }, payload: JSON.stringify({ to: m.to, messages: [{ type: 'text', text: m.text }] }) };
  });
  try {
    UrlFetchApp.fetchAll(reqs).forEach(function (res, i) {
      var code = res.getResponseCode();
      log_(list[i].who || list[i].to, code === 200 ? 'สำเร็จ' : 'ล้มเหลว', code === 200 ? '' : code + ' ' + res.getContentText());
    });
  } catch (err) { log_('-', 'ล้มเหลว', String(err)); }
}
/** ส่งข้อความ LINE คืนรหัสตอบกลับ (200 = สำเร็จ) */
function push_(to, text, who) {
  var token = PropertiesService.getScriptProperties().getProperty('LINE_TOKEN');
  if (!token) { log_(who || to, 'ล้มเหลว', 'ยังไม่ได้ตั้ง LINE_TOKEN'); return 0; }
  try {
    var res = UrlFetchApp.fetch('https://api.line.me/v2/bot/message/push', {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      headers: { Authorization: 'Bearer ' + token },
      payload: JSON.stringify({ to: to, messages: [{ type: 'text', text: text }] })
    });
    var code = res.getResponseCode();
    log_(who || to, code === 200 ? 'สำเร็จ' : 'ล้มเหลว', code === 200 ? '' : code + ' ' + res.getContentText());
    return code;
  } catch (err) { log_(who || to, 'ล้มเหลว', String(err)); return -1; } // บันทึกใบลาแล้ว แจ้งเตือนพลาดไม่ควรทำให้ล้ม
}

/* ---------- รายงาน HR ---------- */
function askReport() {
  var ui = SpreadsheetApp.getUi();
  var a = ui.prompt('เดือนที่ต้องการ (ปี ค.ศ.-เดือน เช่น 2027-01) เว้นว่าง = เดือนนี้', ui.ButtonSet.OK_CANCEL);
  if (a.getSelectedButton() === ui.Button.OK) buildReport(a.getResponseText().trim() || undefined);
}
function buildReport(month) {
  month = typeof month === 'string' ? month : today_().slice(0, 7);
  var emps = rows_('emp'), types = rows_('types');
  var out = [['รหัส', 'ชื่อ', 'บริษัท', 'ฝ่าย', 'ประเภท', 'เริ่ม', 'สิ้นสุด', 'จำนวนวัน', 'ไม่รับค่าจ้าง', 'สถานะ']];
  rows_('req').filter(function (r) { return r.startDate.slice(0, 7) === month && r.status !== 'CANCELLED'; }).forEach(function (r) {
    var p = emps.filter(function (x) { return x.empId === r.empId; })[0] || {};
    var t = types.filter(function (x) { return x.typeId === r.typeId; })[0] || {};
    var st = { PENDING: 'รออนุมัติ', APPROVED: 'อนุมัติ', REJECTED: 'ไม่อนุมัติ' }[r.status];
    out.push([r.empId, p.name, p.company, p.dept, t.name, r.startDate, r.endDate, Number(r.days), Number(r.unpaidDays), st]);
  });
  var ss = SpreadsheetApp.getActive(), name = 'Report ' + month;
  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  sh.clear();
  sh.getRange(1, 1, out.length, out[0].length).setValues(out);
  sh.setFrozenRows(1);
}
