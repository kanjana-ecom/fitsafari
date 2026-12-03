/**
 * FitSafari — backend (Google Apps Script + Google Sheets + Google Drive)
 *
 * วิธีใช้: ดูคู่มือใน README.md
 * 1) วางไฟล์นี้ใน Apps Script ของ Google Sheet ใหม่ (แยกจากแอปนั่งสมาธิ)
 * 2) กด Run ฟังก์ชัน setup() หนึ่งครั้ง (จะสร้างแท็บ และโฟลเดอร์เก็บรูปใน Google Drive)
 * 3) ใส่ LINE_CHANNEL_ID ในแท็บ Settings
 * 4) Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone)
 */

var TZ = 'Asia/Bangkok';
var SHEETS = {
  members: { name: 'Members', headers: ['userId', 'nickname', 'joinedAt', 'lineName', 'picture', 'goalWeight'] },
  activities: { name: 'Activities', headers: ['id', 'at', 'userId', 'date', 'type', 'fileId', 'weight', 'fat', 'water', 'note'] },
  likes: { name: 'Likes', headers: ['at', 'userId', 'activityId'] },
  boxes: { name: 'Boxes', headers: ['at', 'userId', 'date', 'prize', 'value'] },
  settings: { name: 'Settings', headers: ['key', 'value', 'note'] }
};
var DEFAULT_SETTINGS = [
  ['LINE_CHANNEL_ID', '', 'Channel ID ของ LINE Login channel (ตัวเลข)'],
  ['PHOTO_FOLDER_ID', '', 'โฟลเดอร์ Google Drive ที่เก็บรูป (setup() สร้างให้เอง)'],
  ['WINDOW_DAYS', 28, 'คะแนนนับย้อนหลังกี่วัน (rolling 4 สัปดาห์)'],
  ['LV1_POINTS', 21, 'กระต่าย · 1 เหรียญ (≈ ทำครบ 1 สัปดาห์)'],
  ['LV2_POINTS', 42, 'หมาป่า · 2 เหรียญ (≈ ทำครบ 2 สัปดาห์)'],
  ['LV3_POINTS', 63, 'กระทิง · 3 เหรียญ (≈ ทำครบ 3 สัปดาห์)'],
  ['LV4_POINTS', 84, 'สิงโต · ถ้วย (≈ ทำครบ 4 สัปดาห์)'],
  ['LV5_POINTS', 168, 'อีเกิล · มงกุฎ: คะแนนใน LV5_WINDOW_DAYS วัน'],
  ['LV5_WINDOW_DAYS', 56, 'อีเกิล นับย้อนหลังกี่วัน (8 สัปดาห์)'],
  ['STREAK_MIN_POINTS', 3, 'ไฟวันติด: วันไหนได้คะแนนถึงเท่านี้ถึงนับเป็นไฟ (3 = ต้องทำครบ 3/3)'],
  ['MAINTAIN_BAND_KG', 1, 'โหมดรักษาน้ำหนัก: น้ำหนักเฉลี่ย 7 วันเกินเป้าได้ไม่เกินกี่กิโล']
];
var TYPES = ['meal', 'exercise', 'body'];

/* ------------------------------------------------------------------ */
/* Setup                                                               */
/* ------------------------------------------------------------------ */

function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(SHEETS).forEach(function (k) {
    var def = SHEETS[k];
    var sh = ss.getSheetByName(def.name) || ss.insertSheet(def.name);
    if (sh.getLastRow() > 0 && sh.getLastColumn() < def.headers.length) {
      sh.getRange(1, 1, 1, def.headers.length).setValues([def.headers]).setFontWeight('bold');
    }
    if (sh.getLastRow() === 0) {
      sh.appendRow(def.headers);
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, def.headers.length).setFontWeight('bold');
    }
  });
  var st = ss.getSheetByName(SHEETS.settings.name);
  var have = {};
  if (st.getLastRow() > 1) {
    st.getRange(2, 1, st.getLastRow() - 1, 1).getValues().forEach(function (r) { have[r[0]] = true; });
  }
  DEFAULT_SETTINGS.forEach(function (row) { if (!have[row[0]]) st.appendRow(row); });
  SETTINGS_ = null;
  if (!String(setting_('PHOTO_FOLDER_ID') || '').trim()) {
    var folder = DriveApp.createFolder('FitSafari Photos');
    setSetting_('PHOTO_FOLDER_ID', folder.getId());
  }
  ss.getSheetByName(SHEETS.activities.name).getRange('B:B').setNumberFormat('yyyy-mm-dd hh:mm:ss');
  ss.getSheetByName(SHEETS.likes.name).getRange('A:A').setNumberFormat('yyyy-mm-dd hh:mm:ss');
  ss.getSheetByName(SHEETS.members.name).getRange('C:C').setNumberFormat('yyyy-mm-dd hh:mm');
  var s1 = ss.getSheetByName('Sheet1') || ss.getSheetByName('ชีต1');
  if (s1 && s1.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s1);
  // ขอสิทธิ์ Drive + UrlFetch ให้ครบในการ Run ครั้งแรก
  UrlFetchApp.getRequest('https://api.line.me/');
}

/* ------------------------------------------------------------------ */
/* HTTP                                                                */
/* ------------------------------------------------------------------ */

function doGet() {
  return json_({ ok: true, service: 'FitSafari API' });
}

function doPost(e) {
  try {
    var req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    var action = req.action;
    if (action === 'auth') return json_(apiAuth_(req));
    var userId = sessionUser_(req.token);
    if (!userId) return json_({ ok: false, error: 'SESSION_EXPIRED' });
    if (action === 'register') return json_(apiRegister_(userId, req));
    if (!findMember_(userId)) return json_({ ok: false, error: 'NOT_REGISTERED' });
    if (action === 'state') return json_({ ok: true, state: buildState_(userId) });
    if (action === 'submit') return json_(apiSubmit_(userId, req));
    if (action === 'like') return json_(apiLike_(userId, req));
    if (action === 'openBox') return json_(apiOpenBox_(userId));
    if (action === 'profile') return json_(apiProfile_(userId, req));
    if (action === 'settings') return json_(apiSettings_(userId, req));
    return json_({ ok: false, error: 'UNKNOWN_ACTION' });
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: 'SERVER_ERROR', detail: String(err && err.message || err) });
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/* ------------------------------------------------------------------ */
/* Auth: verify LINE ID token on the server, then issue our own token  */
/* ------------------------------------------------------------------ */

function apiAuth_(req) {
  var channelId = String(setting_('LINE_CHANNEL_ID') || '').trim();
  if (!channelId) return { ok: false, error: 'NO_CHANNEL_ID' };
  if (!req.idToken) return { ok: false, error: 'NO_ID_TOKEN' };
  var res = UrlFetchApp.fetch('https://api.line.me/oauth2/v2.1/verify', {
    method: 'post',
    payload: { id_token: req.idToken, client_id: channelId },
    muteHttpExceptions: true
  });
  if (res.getResponseCode() !== 200) return { ok: false, error: 'BAD_ID_TOKEN' };
  var info = JSON.parse(res.getContentText());
  var userId = info.sub;
  var token = Utilities.getUuid();
  var cache = CacheService.getScriptCache();
  cache.put('sess_' + token, userId, 21600);
  cache.put('prof_' + userId, JSON.stringify({ name: info.name || '', picture: info.picture || '' }), 21600);
  var me = findMember_(userId);
  if (me) sheet_('members').getRange(me.row, 4, 1, 2).setValues([[info.name || '', info.picture || '']]);
  return { ok: true, token: token, registered: !!me, lineName: info.name || '', state: me ? buildState_(userId) : null };
}

function sessionUser_(token) {
  if (!token) return null;
  return CacheService.getScriptCache().get('sess_' + token);
}

/* ------------------------------------------------------------------ */
/* Register / settings                                                 */
/* ------------------------------------------------------------------ */

function apiRegister_(userId, req) {
  var nickname = String(req.nickname || '').replace(/\s+/g, ' ').trim().slice(0, 20);
  if (!nickname) return { ok: false, error: 'NO_NICKNAME' };
  var goal = parseNum_(req.goalWeight, 25, 300);
  var prof = {};
  try { prof = JSON.parse(CacheService.getScriptCache().get('prof_' + userId) || '{}'); } catch (e) {}
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sh = sheet_('members');
    var me = findMember_(userId);
    if (me) {
      sh.getRange(me.row, 2).setValue(nickname);
      if (goal != null) sh.getRange(me.row, 6).setValue(goal);
    } else {
      sh.appendRow([userId, nickname, new Date(), prof.name || '', prof.picture || '', goal == null ? '' : goal]);
    }
  } finally {
    lock.releaseLock();
  }
  return { ok: true, state: buildState_(userId) };
}

function apiSettings_(userId, req) {
  var me = findMember_(userId);
  var sh = sheet_('members');
  if (req.hasOwnProperty('goalWeight')) {
    var goal = parseNum_(req.goalWeight, 25, 300);
    sh.getRange(me.row, 6).setValue(goal == null ? '' : goal);
  }
  if (req.hasOwnProperty('nickname')) {
    var nick = String(req.nickname || '').replace(/\s+/g, ' ').trim().slice(0, 20);
    if (nick) sh.getRange(me.row, 2).setValue(nick);
  }
  return { ok: true, state: buildState_(userId) };
}

function parseNum_(v, lo, hi) {
  if (v === '' || v == null) return null;
  var n = Math.round(parseFloat(String(v).replace(',', '.')) * 10) / 10;
  if (!(n >= lo && n <= hi)) return null;
  return n;
}

/* ------------------------------------------------------------------ */
/* Submit an activity (append-only: rows are never edited or deleted)  */
/* ------------------------------------------------------------------ */

function apiSubmit_(userId, req) {
  var type = String(req.type || '');
  if (TYPES.indexOf(type) < 0) return { ok: false, error: 'BAD_TYPE' };
  var row = { fileId: '', weight: '', fat: '', water: '' };
  var note = String(req.note || '').replace(/\s+/g, ' ').trim().slice(0, 100);
  if (type === 'body') {
    var w = parseNum_(req.weight, 25, 300);
    if (w == null) return { ok: false, error: 'BAD_WEIGHT' };
    row.weight = w;
    row.fat = orBlank_(parseNum_(req.fat, 2, 75));
    row.water = orBlank_(parseNum_(req.water, 20, 80));
  } else {
    var b64 = String(req.image || '').replace(/^data:image\/\w+;base64,/, '');
    if (!b64 || b64.length > 4 * 1024 * 1024) return { ok: false, error: 'BAD_IMAGE' };
    var blob = Utilities.newBlob(Utilities.base64Decode(b64), 'image/jpeg',
      todayStr_() + '_' + type + '_' + userId.slice(-6) + '.jpg');
    var folder = DriveApp.getFolderById(String(setting_('PHOTO_FOLDER_ID')).trim());
    var file = folder.createFile(blob);
    try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) { console.warn('setSharing failed', e); }
    row.fileId = file.getId();
  }
  var before = buildState_(userId).me;
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    sheet_('activities').appendRow([Utilities.getUuid().slice(0, 8), new Date(), userId, todayStr_(), type,
      row.fileId, row.weight, row.fat, row.water, note]);
  } finally {
    lock.releaseLock();
  }
  return { ok: true, before: before, state: buildState_(userId) };
}
function orBlank_(v) { return v == null ? '' : v; }

function apiLike_(userId, req) {
  var id = String(req.activityId || '').slice(0, 20);
  if (!id) return { ok: false, error: 'BAD_ID' };
  var likes = readLikes_();
  var mine = likes.filter(function (l) { return l.userId === userId && l.activityId === id; }).length;
  // กดซ้ำ = เอาหัวใจออก (นับจำนวนแถวคู่/คี่) ไม่ลบแถวเดิม
  sheet_('likes').appendRow([new Date(), userId, id]);
  return { ok: true, liked: mine % 2 === 0, state: buildState_(userId) };
}

/* กล่องสุ่มประจำวัน: ทำครบ 3 ภารกิจ เปิดได้วันละ 1 กล่อง (สุ่มฝั่งเซิร์ฟเวอร์) */
function apiOpenBox_(userId) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var d = loadAll_(), today = todayStr_();
    var st = computeState(d.members, d.acts, d.likes, today, Date.now(), userId, rules_(), d.boxes);
    if (!st.me || !st.me.box || !st.me.box.canOpen) return { ok: false, error: 'NO_BOX', state: st };
    var got = drawPrize(Math.random);
    sheet_('boxes').appendRow([new Date(), userId, today, got.prize, got.value]);
  } finally {
    lock.releaseLock();
  }
  return { ok: true, prize: got, state: buildState_(userId) };
}

function apiProfile_(userId, req) {
  var data = loadAll_();
  var p = computeProfile(data.members, data.acts, data.likes, todayStr_(), userId, String(req.pk || ''), rules_(), data.boxes);
  if (!p) return { ok: false, error: 'NOT_FOUND' };
  return { ok: true, profile: p };
}

/* ------------------------------------------------------------------ */
/* State                                                               */
/* ------------------------------------------------------------------ */

function rules_() {
  var R = {};
  [['windowDays', 'WINDOW_DAYS'], ['lv1', 'LV1_POINTS'], ['lv2', 'LV2_POINTS'], ['lv3', 'LV3_POINTS'], ['lv4', 'LV4_POINTS'],
   ['lv5', 'LV5_POINTS'], ['lv5Window', 'LV5_WINDOW_DAYS'], ['band', 'MAINTAIN_BAND_KG'], ['streakMin', 'STREAK_MIN_POINTS']].forEach(function (x) { R[x[0]] = setting_(x[1]); });
  return R;
}

function loadAll_() {
  return { members: readMembers_(), acts: readActivities_(), likes: readLikes_(), boxes: readBoxes_() };
}

function buildState_(userId) {
  var d = loadAll_();
  return computeState(d.members, d.acts, d.likes, todayStr_(), Date.now(), userId, rules_(), d.boxes);
}

function readMembers_() {
  var sh = sheet_('members');
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues()
    .filter(function (r) { return r[0] && r[1]; })
    .map(function (r) {
      var pic = String(r[4] || '');
      return {
        userId: String(r[0]), pk: pk_(String(r[0])), nickname: String(r[1]), joined: dateCell_(r[2]) || '2000-01-01',
        picture: pic.indexOf('https://') === 0 ? pic : '',
        goal: r[5] === '' || r[5] == null ? null : Number(r[5])
      };
    });
}

function readActivities_() {
  var sh = sheet_('activities');
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 10).getValues()
    .filter(function (r) { return r[2] && TYPES.indexOf(String(r[4])) >= 0; })
    .map(function (r) {
      var at = r[1] instanceof Date ? r[1].getTime() : new Date(r[1]).getTime();
      return {
        id: String(r[0]), at: at, userId: String(r[2]), date: dateCell_(r[3]), type: String(r[4]),
        photo: r[5] ? 'https://drive.google.com/thumbnail?id=' + encodeURIComponent(String(r[5])) + '&sz=w1000' : '',
        weight: num_(r[6]), fat: num_(r[7]), water: num_(r[8]), note: String(r[9] || '')
      };
    });
}
function num_(v) { return v === '' || v == null || isNaN(Number(v)) ? null : Number(v); }

function readLikes_() {
  var sh = sheet_('likes');
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues()
    .filter(function (r) { return r[1] && r[2]; })
    .map(function (r) { return { userId: String(r[1]), activityId: String(r[2]) }; });
}

function readBoxes_() {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.boxes.name);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues()
    .filter(function (r) { return r[1] && r[3]; })
    .map(function (r) {
      var at = r[0] instanceof Date ? r[0].getTime() : new Date(r[0]).getTime();
      return { at: at, userId: String(r[1]), date: dateCell_(r[2]), prize: String(r[3]), value: Number(r[4]) || 0 };
    });
}

function pk_(userId) {
  var d = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, 'fs:' + userId);
  return d.slice(0, 6).map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('');
}

function findMember_(userId) {
  var sh = sheet_('members');
  if (sh.getLastRow() < 2) return null;
  var ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === userId) return { row: i + 2 };
  return null;
}

function sheet_(key) {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), def = SHEETS[key];
  var sh = ss.getSheetByName(def.name);
  if (!sh && key === 'boxes') { // แท็บใหม่ สร้างให้เองครั้งแรก
    sh = ss.insertSheet(def.name);
    sh.appendRow(def.headers); sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, def.headers.length).setFontWeight('bold');
    sh.getRange('A:A').setNumberFormat('yyyy-mm-dd hh:mm:ss');
  }
  if (!sh) throw new Error('Missing sheet ' + def.name + ' — run setup()');
  return sh;
}

var SETTINGS_ = null;
function setting_(key) {
  if (!SETTINGS_) {
    SETTINGS_ = {};
    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.settings.name);
    if (sh && sh.getLastRow() >= 2) {
      sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) { if (r[0]) SETTINGS_[r[0]] = r[1]; });
    }
  }
  return SETTINGS_.hasOwnProperty(key) ? SETTINGS_[key] : null;
}
function setSetting_(key, value) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.settings.name);
  var keys = sh.getRange(2, 1, Math.max(1, sh.getLastRow() - 1), 1).getValues();
  for (var i = 0; i < keys.length; i++) if (keys[i][0] === key) { sh.getRange(i + 2, 2).setValue(value); SETTINGS_ = null; return; }
  sh.appendRow([key, value, '']);
  SETTINGS_ = null;
}

function todayStr_() {
  return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
}

function dateCell_(v) {
  if (!v) return '';
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  return String(v).slice(0, 10);
}

/* ================================================================== */
/* LOGIC-START — pure logic (no Google services), copied into mock.js  */
/* ================================================================== */

function ymd_(d) { return [+d.slice(0, 4), +d.slice(5, 7) - 1, +d.slice(8, 10)]; }
function addDays(d, n) {
  var p = ymd_(d);
  return new Date(Date.UTC(p[0], p[1], p[2]) + n * 86400000).toISOString().slice(0, 10);
}
function dayOfWeek(d) { // 0 = Monday … 6 = Sunday
  var p = ymd_(d);
  return (new Date(Date.UTC(p[0], p[1], p[2])).getUTCDay() + 6) % 7;
}
function daysBetween(a, b) { // b - a in days
  var x = ymd_(a), y = ymd_(b);
  return Math.round((Date.UTC(y[0], y[1], y[2]) - Date.UTC(x[0], x[1], x[2])) / 86400000);
}
var DEFAULT_RULES = { windowDays: 28, lv1: 21, lv2: 42, lv3: 63, lv4: 84, lv5: 168, lv5Window: 56, band: 1, streakMin: 3 };
var KINDS = ['none', 'rabbit', 'wolf', 'bull', 'lion', 'eagle'];

function rulesOf(rules) {
  var R = {};
  Object.keys(DEFAULT_RULES).forEach(function (k) { R[k] = (rules && rules[k] != null && rules[k] !== '') ? Number(rules[k]) : DEFAULT_RULES[k]; });
  return R;
}

/** index per user: types done per day, latest body numbers per day, latest activity per (day,type) */
function indexActs(acts) {
  var I = {};
  acts.forEach(function (a) {
    var u = I[a.userId] || (I[a.userId] = { days: {}, body: {}, latest: {}, first: a.date });
    if (a.date < u.first) u.first = a.date;
    var t = u.days[a.date] || (u.days[a.date] = {});
    t[a.type] = true;
    var key = a.date + '|' + a.type;
    if (!u.latest[key] || u.latest[key].at <= a.at) u.latest[key] = a;
    if (a.type === 'body' && a.weight != null && (!u.body[a.date] || u.body[a.date].at <= a.at)) u.body[a.date] = a;
  });
  return I;
}

/** กล่องสุ่ม: ของในกล่อง (w = น้ำหนักโอกาส) */
var BOX_PRIZES = [
  { k: 'bonus', w: 50 }, { k: 'double', w: 22 }, { k: 'shield', w: 14 },
  { k: 'warp', w: 9 }, { k: 'fang', w: 4 }, { k: 'feather', w: 1 }
];
function drawPrize(rand) {
  var t = 0; BOX_PRIZES.forEach(function (p) { t += p.w; });
  var r = rand() * t;
  for (var i = 0; i < BOX_PRIZES.length; i++) {
    r -= BOX_PRIZES[i].w;
    if (r < 0 || i === BOX_PRIZES.length - 1) {
      var k = BOX_PRIZES[i].k;
      return { prize: k, value: k === 'bonus' ? 1 + Math.floor(rand() * 3) : k === 'warp' ? 10 : 0 };
    }
  }
}
/** ผลของกล่อง: แต้มเพิ่ม · ไฟเบิ้ล (พรุ่งนี้ ×2) · เขี้ยวสิงโต (พรุ่งนี้ทั้งฝูง ×2) · ขนนกอินทรี (วันนั้น ×3) · โล่ */
function indexBoxes(I, boxes) {
  I.__fang = {};
  (boxes || []).forEach(function (b) {
    var u = I[b.userId] || (I[b.userId] = { days: {}, body: {}, latest: {}, first: b.date });
    u.box = u.box || {}; u.flat = u.flat || {}; u.dbl = u.dbl || {}; u.gold = u.gold || {}; u.shields = u.shields || [];
    if (u.box[b.date]) return; // วันละกล่องเดียว
    u.box[b.date] = b;
    if (b.prize === 'bonus' || b.prize === 'warp') u.flat[b.date] = (u.flat[b.date] || 0) + (b.value || 0);
    else if (b.prize === 'double') u.dbl[addDays(b.date, 1)] = true;
    else if (b.prize === 'fang') I.__fang[addDays(b.date, 1)] = b.userId;
    else if (b.prize === 'feather') u.gold[b.date] = true;
    else if (b.prize === 'shield') u.shields.push(b.date);
  });
  return I;
}

/** หัวใจ: กดซ้ำ = เอาออก (นับคู่/คี่ต่อคน) */
function likeCounts(likes, meId) {
  var toggles = {}, count = {}, mine = {};
  likes.forEach(function (l) { var k = l.userId + '|' + l.activityId; toggles[k] = !toggles[k]; });
  Object.keys(toggles).forEach(function (k) {
    if (!toggles[k]) return;
    var i = k.indexOf('|'), who = k.slice(0, i), id = k.slice(i + 1);
    count[id] = (count[id] || 0) + 1;
    if (who === meId) mine[id] = true;
  });
  return { count: count, mine: mine };
}

function userStats(I, userId, today, R, joined) {
  var u = I[userId] || { days: {}, body: {}, latest: {}, first: today };
  var fang = I.__fang || {}, flat = u.flat || {}, dbl = u.dbl || {}, gold = u.gold || {};
  function pts(d) { var t = u.days[d]; return t ? (t.meal ? 1 : 0) + (t.exercise ? 1 : 0) + (t.body ? 1 : 0) : 0; }
  function mult(d) { return 1 + (dbl[d] ? 1 : 0) + (fang[d] ? 1 : 0) + (gold[d] ? 2 : 0); }
  function val(d) { return pts(d) * mult(d) + (flat[d] || 0); } // คะแนนจริงรวมของจากกล่อง
  function sum(from, to) { var s = 0, d = from; while (d <= to) { s += val(d); d = addDays(d, 1); } return s; }
  function rankAt(d) {
    var s = sum(addDays(d, -(R.windowDays - 1)), d);
    var r = s >= R.lv4 ? 4 : s >= R.lv3 ? 3 : s >= R.lv2 ? 2 : s >= R.lv1 ? 1 : 0;
    if (sum(addDays(d, -(R.lv5Window - 1)), d) >= R.lv5) r = 5;
    return r;
  }
  var score = sum(addDays(today, -(R.windowDays - 1)), today);
  var score8 = sum(addDays(today, -(R.lv5Window - 1)), today);
  var rank = rankAt(today);
  var ever = rank >= 1;
  // เคยได้กระต่ายมาก่อนไหม (ถ้าเคยแล้วหลุด = ม้าแกลบ) + ไฟยาวสุด
  var run = 0, window = [], best = 0, cur = 0, d = u.first;
  while (d <= today) {
    var p = pts(d);
    if (!ever && d < today) {
      window.push(p); run += p;
      if (window.length > R.windowDays) run -= window.shift();
      if (run >= R.lv1) ever = true;
    }
    if (p >= R.streakMin) { cur++; if (cur > best) best = cur; } else if (d < today) cur = 0;
    d = addDays(d, 1);
  }
  // ไฟวันติด: นับวันที่ทำครบติดกัน วันนี้ยังไม่ครบก็ยังไม่ดับ (นับถึงเมื่อวาน)
  var streak = 0, s0 = pts(today) >= R.streakMin ? today : addDays(today, -1);
  while (pts(s0) >= R.streakMin) { streak++; s0 = addDays(s0, -1); }
  // ม้าแกลบ: หายไป 3 วันติด (ไม่ทำภารกิจเลย) กลายร่างเป็นม้าแกลบ · วันนี้ทำครบ 3 ภารกิจ ได้ร่างเดิมคืน
  var since = joined && joined !== '2000-01-01' && joined < u.first ? joined : u.first;
  var away = R.ponyDays || 3, absent = daysBetween(since, today) >= away;
  for (var ai = 1; absent && ai <= away; ai++) if (pts(addDays(today, -ai)) > 0) absent = false;
  // โล่กันไฟดับ: แต่ละอันกันการหายไปได้ 1 รอบ (ต้องได้โล่ก่อนวันที่จะกลายร่าง)
  var shields = (u.shields || []).slice().sort(), si = 0, guarded = {}, runStart = null, runLen = 0;
  for (var dd = since; dd < today; dd = addDays(dd, 1)) {
    if (pts(dd) === 0) {
      if (runStart === null) { runStart = dd; runLen = 0; }
      runLen++;
      if (runLen === away && si < shields.length && shields[si] < addDays(runStart, away)) { guarded[runStart] = true; si++; }
    } else runStart = null;
  }
  var shieldOn = absent && runStart !== null && !!guarded[runStart];
  var pony = absent && !shieldOn && pts(today) < 3;
  var kind = pony ? 'pony' : rank > 0 ? KINDS[rank] : 'none';
  var t = u.days[today] || {};

  // ---- weight ----
  var bodyDates = Object.keys(u.body).sort();
  function avg7(d) {
    var s = 0, n = 0;
    for (var i = 0; i < 7; i++) { var b = u.body[addDays(d, -i)]; if (b) { s += b.weight; n++; } }
    return n ? s / n : null;
  }
  var w = null;
  if (bodyDates.length) {
    var startW = u.body[bodyDates[0]].weight;
    var curW = avg7(today);
    if (curW == null) curW = u.body[bodyDates[bodyDates.length - 1]].weight;
    curW = Math.round(curW * 100) / 100;
    var nextKg = Math.ceil(curW - 1e-9) - 1;
    var remain = Math.round((curW - nextKg) * 100) / 100;
    w = {
      start: startW, current: Math.round(curW * 10) / 10, days: bodyDates.length,
      lostKg: Math.round((startW - curW) * 10) / 10,
      lostPct: Math.round((startW - curW) / startW * 1000) / 10,
      nextKg: nextKg, remain: Math.round(remain * 10) / 10,
      progress: Math.max(0, Math.min(100, Math.round((1 - remain) * 100)))
    };
    var wk = avg7(addDays(today, -7)); // ลดได้สัปดาห์นี้ (+ = ลด, − = เพิ่ม) เทียบค่าเฉลี่ย 7 วันก่อนหน้า
    w.weekChange = wk == null ? null : Math.round((wk - curW) * 10) / 10;
  }
  var prev = null; // ตัวเลขครั้งก่อน (ก่อนวันนี้) ไว้โชว์ใต้ช่องกรอก
  for (var i = bodyDates.length - 1; i >= 0; i--) if (bodyDates[i] < today) { prev = u.body[bodyDates[i]]; break; }
  return { score: score, score8: score8, rank: rank, ever: ever, kind: kind, pts: pts, avg7: avg7, u: u, weight: w,
    streak: streak, bestStreak: best,
    box: u.box && u.box[today] || null, shieldsLeft: shields.length - si, shieldOn: shieldOn,
    boost: { double: !!dbl[today], fang: !!fang[today], gold: !!gold[today], flat: flat[today] || 0, mult: mult(today) },
    prevBody: prev ? { date: prev.date, weight: prev.weight, fat: prev.fat, water: prev.water } : null,
    today: { meal: !!t.meal, exercise: !!t.exercise, body: !!t.body, n: pts(today) } };
}

function withGoal(w, goal, st, today, R) {
  if (!w) return w;
  w = JSON.parse(JSON.stringify(w));
  if (goal == null) return w;
  w.goal = goal;
  w.toGoal = Math.round((w.current - goal) * 10) / 10;
  w.reached = w.current <= goal + 0.05;
  var days = 0;
  if (w.reached) {
    var d = today;
    while (days < 3650) {
      var a = st.avg7(d);
      if (a == null || a > goal + R.band) break;
      days++; d = addDays(d, -1);
    }
  }
  w.maintainDays = days;
  return w;
}

function nextGoal(st, R) {
  if (st.rank >= 5) return null;
  if (st.rank === 4) return { kind: 'eagle', points: Math.max(1, R.lv5 - st.score8), eight: true };
  var goals = [R.lv1, R.lv2, R.lv3, R.lv4];
  return { kind: KINDS[st.rank + 1], points: Math.max(1, goals[st.rank] - st.score) };
}

function computeState(members, acts, likes, today, nowMs, meId, rules, boxes) {
  var R = rulesOf(rules);
  var I = indexBoxes(indexActs(acts), boxes);
  var byId = {}, stats = {};
  members.forEach(function (m) { byId[m.userId] = m; stats[m.userId] = userStats(I, m.userId, today, R, m.joined); });
  var L = likeCounts(likes, meId);

  var feed = acts
    .filter(function (a) {
      if (!byId[a.userId] || nowMs - a.at > 24 * 3600 * 1000 || a.at > nowMs + 60000) return false;
      return I[a.userId].latest[a.date + '|' + a.type] === a;
    })
    .sort(function (a, b) { return b.at - a.at; })
    .slice(0, 15)
    .map(function (a) {
      var m = byId[a.userId], st = stats[a.userId];
      return {
        id: a.id, at: a.at, type: a.type, nickname: m.nickname, picture: m.picture || '', pk: m.pk, kind: st.kind,
        me: a.userId === meId, photo: a.photo || '', weight: a.type === 'body' ? a.weight : null, note: a.note || '',
        lossPct: a.type === 'body' && st.weight && st.weight.lostPct > 0 ? st.weight.lostPct : null,
        lostKg: a.type === 'body' && st.weight && st.weight.lostKg > 0 ? st.weight.lostKg : null,
        hearts: L.count[a.id] || 0, liked: !!L.mine[a.id], gold: st.boost.gold
      };
    });
  (boxes || []).forEach(function (b) { // เปิดกล่องได้อะไร ให้ฝูงเห็น
    var m = byId[b.userId];
    if (!m || nowMs - b.at > 24 * 3600 * 1000 || b.at > nowMs + 60000 || I[b.userId].box[b.date] !== b) return;
    var st = stats[b.userId];
    feed.push({ id: 'box' + b.at + m.pk, at: b.at, type: 'box', prize: b.prize, value: b.value, nickname: m.nickname, picture: m.picture || '', pk: m.pk,
      kind: st.kind, me: b.userId === meId, photo: '', note: '', hearts: 0, liked: false, gold: st.boost.gold });
  });
  feed = feed.sort(function (a, b) { return b.at - a.at; }).slice(0, 15);

  var ranking = members.map(function (m) {
    var st = stats[m.userId];
    return {
      pk: m.pk, nickname: m.nickname, picture: m.picture || '', kind: st.kind, me: m.userId === meId,
      score: st.score, todayN: st.today.n, streak: st.streak, gold: st.boost.gold,
      lossPct: st.weight && st.weight.days >= 2 ? st.weight.lostPct : null
    };
  });

  var done = members.filter(function (m) { return stats[m.userId].today.n >= 3; })
    .map(function (m) {
      var last = 0, u = I[m.userId];
      ['meal', 'exercise', 'body'].forEach(function (t) { var a = u.latest[today + '|' + t]; if (a && a.at > last) last = a.at; });
      return { pk: m.pk, nickname: m.nickname, picture: m.picture || '', me: m.userId === meId, at: last };
    })
    .sort(function (a, b) { return a.at - b.at; }); // คนที่ครบก่อนขึ้นก่อน

  var out = {
    today: today, rules: R,
    totalMembers: members.length,
    doneToday: done.length, doneList: done,
    feed: feed, ranking: ranking
  };

  var me = byId[meId];
  if (me) {
    var st = stats[meId];
    var last7 = [];
    for (var i = 6; i >= 0; i--) { var d = addDays(today, -i); last7.push({ date: d, dow: dayOfWeek(d), n: st.pts(d) }); }
    out.me = {
      pk: me.pk, nickname: me.nickname, picture: me.picture || '',
      kind: st.kind, rank: st.rank, score: st.score, score8: st.score8,
      today: st.today, next: nextGoal(st, R), last7: last7,
      streak: st.streak, bestStreak: st.bestStreak, prevBody: st.prevBody,
      weight: withGoal(st.weight, me.goal, st, today, R),
      goal: me.goal,
      box: { canOpen: st.today.n >= 3 && !st.box, got: st.box ? { prize: st.box.prize, value: st.box.value } : null },
      shields: st.shieldsLeft, shieldOn: st.shieldOn, boost: st.boost
    };
  }
  return out;
}

/** รายงาน: ตาราง 30 วัน + อัลบั้มรูป — เพื่อนในฝูงเห็นตัวเลขจริงเหมือนกัน */
function computeProfile(members, acts, likes, today, meId, pk, rules, boxes) {
  var R = rulesOf(rules);
  var m = null;
  members.forEach(function (x) { if (x.pk === pk || (!pk && x.userId === meId)) m = x; });
  if (!m) return null;
  var I = indexBoxes(indexActs(acts), boxes);
  var st = userStats(I, m.userId, today, R, m.joined);
  var L = likeCounts(likes, meId);
  var joined = m.joined && m.joined <= today ? m.joined : (st.u.first < today ? st.u.first : today);
  var out = {
    pk: m.pk, nickname: m.nickname, picture: m.picture || '', self: m.userId === meId, kind: st.kind, score: st.score,
    streak: st.streak, bestStreak: st.bestStreak, joined: joined, daysIn: daysBetween(joined, today) + 1,
    weight: withGoal(st.weight, m.goal, st, today, R), goal: m.goal,
    table: [], photos: []
  };
  var bodyDates = Object.keys(st.u.body).sort();
  if (bodyDates.length) {
    var from = addDays(today, -29);
    if (bodyDates[0] > from) from = bodyDates[0];
    for (var d = from; d <= today; d = addDays(d, 1)) {
      var b = st.u.body[d];
      out.table.push({ date: d, weight: b ? b.weight : null, fat: b ? b.fat : null, water: b ? b.water : null });
    }
  }
  var latest = st.u.latest;
  out.photos = Object.keys(latest).map(function (k) { return latest[k]; })
    .filter(function (a) { return a.type !== 'body' && a.photo; })
    .sort(function (a, b) { return b.at - a.at; })
    .slice(0, 120)
    .map(function (a) { return { id: a.id, type: a.type, date: a.date, photo: a.photo, note: a.note || '', hearts: L.count[a.id] || 0, liked: !!L.mine[a.id] }; });
  return out;
}

/* LOGIC-END */

// Node test hook (ignored by Apps Script)
if (typeof module !== 'undefined') {
  module.exports = { computeState: computeState, computeProfile: computeProfile, addDays: addDays, likeCounts: likeCounts };
}
