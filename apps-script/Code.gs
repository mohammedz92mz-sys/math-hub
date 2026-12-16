/**
 * منظومة طاقم الرياضيات | ثانوية أورط الهواشلة
 * واجهة البيانات (Apps Script) — تقرأ وتكتب في ملف Google Sheet هذا.
 *
 * التركيب مرة واحدة:
 *   1) من القائمة أعلاه اختر الدالة setup واضغط "تشغيل" (Run) ووافق على الصلاحيات.
 *   2) نشر (Deploy) ← نشر جديد (New deployment) ← النوع: تطبيق ويب (Web app)
 *        تنفيذ باسم (Execute as): أنا (Me)
 *        من يمكنه الوصول (Who has access): أي شخص (Anyone)
 *   3) انسخ رابط تطبيق الويب وضعه في index.html في السطر: const API_URL = '...';
 *
 * كلمات المرور لا تُحفظ إلا مشفّرة (passwordHash). لإعطاء معلم كلمة مرور:
 *   اكتب رقمًا في عمود tempPassword في ورقة users، أو استخدم لوحة الإدارة في الموقع.
 *   عند أول دخول بها تُشفَّر ويُمسح العمود تلقائيًا.
 */

const COLLECTIONS = ['users', 'directMessages', 'examRadarLogs', 'bagrutReadiness', 'announcements',
  'protocols', 'actionItems', 'examItems', 'bankItems', 'mobilityRecords', 'commonErrors',
  'syllabusProgress'];
const SETTINGS_KEYS = ['urgentBanner', 'weeklyPlans', 'fileLinks', 'milestones'];
const DICT_SETTINGS = ['weeklyPlans', 'fileLinks'];        // تُدمج حسب المفتاح بدل الاستبدال الكامل
const COORD_ONLY_SETTINGS = ['urgentBanner', 'milestones'];
const SETTINGS_SHEET = 'settings';
const USER_HEADERS = ['id', 'username', 'name', 'role', 'active', 'tempPassword', 'title', 'classes',
  'tracks', 'privateNote', 'lastLogin', 'passwordHash', 'salt'];
const USER_SECRET = ['passwordHash', 'salt', 'tempPassword'];
const TOKEN_SECONDS = 6 * 3600;   // مدة الجلسة (الحد الأقصى في Apps Script)
const MAX_UPLOAD_MB = 15;
const HASH_ROUNDS = 300;
const CACHE_KEY = 'alldata_v1';
const CACHE_SECONDS = 600;   // تُحدَّث عند كل حفظ وكل تعديل يدوي (onEdit)، وتُجدَّد كل 10 دقائق على الأكثر

// ==================== نقاط الدخول ====================

function doGet(e) {
  return handle_((e && e.parameter) || {});
}

function doPost(e) {
  let body = {};
  try {
    body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
  } catch (err) {
    return out_({ ok: false, error: 'bad_json' });
  }
  return handle_(body);
}

function handle_(req) {
  try {
    const action = String(req.action || 'state');
    if (action === 'ping') return out_({ ok: true });
    if (action === 'login') return out_(login_(req));

    const me = userFromToken_(req.token);
    if (action === 'state') {
      if (me) recordVisit_(me, false);
      return out_(getState_(me));
    }
    if (!me) return out_({ ok: false, error: 'auth' });

    if (action === 'logout') {
      CacheService.getScriptCache().remove('tok_' + req.token);
      return out_({ ok: true });
    }
    if (action === 'sync') return out_(withLock_(() => sync_(me, req)));
    if (action === 'changePassword') return out_(withLock_(() => changePassword_(me, req)));
    if (action === 'upload') return out_(upload_(me, req));
    if (action === 'stats') {
      if (!canViewStats_(me)) return out_({ ok: false, error: 'forbidden' });
      return out_(staffStats_());
    }
    if (action === 'admin') {
      if (me.role !== 'coordinator') return out_({ ok: false, error: 'forbidden' });
      return out_(withLock_(() => admin_(me, req)));
    }
    return out_({ ok: false, error: 'unknown_action' });
  } catch (err) {
    return out_({ ok: false, error: String((err && err.message) || err) });
  }
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

// ==================== تخزين القيم في الخلايا ====================
// النصوص العادية تُكتب كما هي ليسهل تعديلها يدويًا، وكل ما عداها (أرقام، قوائم، كائنات) بصيغة JSON.

function looksJson_(s) {
  const c = String(s).trim().charAt(0);
  if (!c || '[{"-0123456789tfn'.indexOf(c) < 0) return false;
  try {
    JSON.parse(s);
    return true;
  } catch (e) {
    return false;
  }
}

function enc_(v) {
  if (v === undefined) return '';
  if (typeof v === 'string') return (v === '' || looksJson_(v)) ? JSON.stringify(v) : v;
  return JSON.stringify(v);
}

function dec_(c) {
  if (c === '' || c === null || c === undefined) return undefined;
  if (c instanceof Date) return Utilities.formatDate(c, tz_(), 'dd/MM/yyyy');
  if (typeof c !== 'string') return c;
  return looksJson_(c) ? JSON.parse(c) : c;
}

function tz_() {
  return SpreadsheetApp.getActive().getSpreadsheetTimeZone() || 'Asia/Jerusalem';
}

function sheet_(name) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).setNumberFormat('@');
  }
  return sh;
}

function readTable_(name) {
  const sh = sheet_(name);
  const vals = sh.getDataRange().getValues();
  const headers = (vals[0] || []).map(h => String(h).trim());
  const rows = [];
  for (let r = 1; r < vals.length; r++) {
    const row = vals[r];
    if (row.every(c => c === '' || c === null)) continue;
    const o = {};
    headers.forEach((h, i) => {
      if (!h) return;
      const v = dec_(row[i]);
      if (v !== undefined) o[h] = v;
    });
    if (o.id !== undefined) o.id = String(o.id);
    rows.push(o);
  }
  return { sh, headers, rows };
}

function writeTable_(t, rows) {
  const headers = t.headers.filter(Boolean).slice();
  rows.forEach(r => Object.keys(r).forEach(k => {
    if (headers.indexOf(k) < 0) headers.push(k);
  }));
  const sh = t.sh;
  if (sh.getMaxColumns() < headers.length) sh.insertColumnsAfter(sh.getMaxColumns(), headers.length - sh.getMaxColumns());
  if (sh.getMaxRows() < rows.length + 1) sh.insertRowsAfter(sh.getMaxRows(), rows.length + 1 - sh.getMaxRows());
  const lastRow = Math.max(sh.getLastRow(), 1);
  const lastCol = Math.max(sh.getLastColumn(), headers.length);
  if (lastRow > 1) sh.getRange(2, 1, lastRow - 1, lastCol).clearContent();
  const values = [headers].concat(rows.map(r => headers.map(h => enc_(r[h]))));
  const range = sh.getRange(1, 1, values.length, headers.length);
  range.setNumberFormat('@');
  range.setValues(values);
  t.headers = headers;
  patchCache_(sh.getName(), rows);
}

// ==================== نسخة مخزنة من البيانات (للسرعة) ====================

// حد الخانة الواحدة في ذاكرة جوجل 100KB، فنقسّم البيانات إلى أجزاء صغيرة
const CACHE_CHUNK = 30000;

function cacheRead_() {
  const cache = CacheService.getScriptCache();
  const head = cache.get(CACHE_KEY);
  if (!head) return null;
  const parts = head.split(':');
  const stamp = parts[0];
  const n = Number(parts[1]);
  if (!stamp || !(n > 0)) return null;
  const keys = [];
  for (let i = 0; i < n; i++) keys.push(CACHE_KEY + '_' + stamp + '_' + i);
  const got = cache.getAll(keys);
  let json = '';
  for (let i = 0; i < n; i++) {
    const v = got[keys[i]];
    if (v === undefined || v === null) return null;
    json += v;
  }
  try {
    return JSON.parse(json);
  } catch (e) {
    return null;
  }
}

function cacheWrite_(data) {
  const cache = CacheService.getScriptCache();
  try {
    const json = JSON.stringify(data);
    const stamp = String(Date.now()) + Math.floor(Math.random() * 1000);
    const map = {};
    let n = 0;
    for (let i = 0; i < json.length; i += CACHE_CHUNK) {
      map[CACHE_KEY + '_' + stamp + '_' + n] = json.slice(i, i + CACHE_CHUNK);
      n++;
    }
    cache.putAll(map, CACHE_SECONDS + 60);
    cache.put(CACHE_KEY, stamp + ':' + n, CACHE_SECONDS);
  } catch (e) {
    cache.remove(CACHE_KEY);
  }
}

function getAllData_() {
  const hit = cacheRead_();
  if (hit) return hit;
  const data = {};
  COLLECTIONS.forEach(c => { data[c] = readTable_(c).rows; });
  data.settings = readSettings_();
  cacheWrite_(data);
  return data;
}

function patchCache_(name, rows) {
  const d = cacheRead_();
  if (!d) return;
  try {
    if (name === SETTINGS_SHEET) {
      const s = {};
      rows.forEach(r => { if (r.key !== undefined) s[String(r.key)] = r.value; });
      d.settings = s;
    } else if (COLLECTIONS.indexOf(name) >= 0) {
      d[name] = rows;
    } else {
      return;
    }
    cacheWrite_(d);
  } catch (e) {
    CacheService.getScriptCache().remove(CACHE_KEY);
  }
}

/** تعديل يدوي في الجدول: نلغي النسخة المخزنة ليظهر التعديل في الموقع فورًا. */
function onEdit(e) {
  CacheService.getScriptCache().remove(CACHE_KEY);
}

function readSettings_() {
  const t = readTable_(SETTINGS_SHEET);
  const s = {};
  t.rows.forEach(r => {
    if (r.key !== undefined) s[String(r.key)] = r.value;
  });
  return s;
}

function writeSetting_(key, value) {
  const t = readTable_(SETTINGS_SHEET);
  if (!t.headers.length) t.headers = ['key', 'value'];
  const rows = t.rows;
  const row = rows.find(r => String(r.key) === key);
  if (row) row.value = value;
  else rows.push({ key: key, value: value });
  writeTable_(t, rows);
}

// ==================== المستخدمون والدخول ====================

function isActive_(u) {
  const a = u.active;
  return !(a === false || a === 0 || String(a).toLowerCase() === 'false' || String(a) === '0' || String(a) === 'لا');
}

function publicUser_(u, me) {
  const o = {};
  Object.keys(u).forEach(k => {
    if (USER_SECRET.indexOf(k) < 0) o[k] = u[k];
  });
  if (!me || me.id !== u.id) delete o.privateNote;
  if (!me) {
    delete o.username;
    delete o.lastLogin;
  }
  return o;
}

function hash_(salt, password) {
  let h = salt + '|' + password;
  for (let i = 0; i < HASH_ROUNDS; i++) {
    h = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h + '|' + salt, Utilities.Charset.UTF_8));
  }
  return h;
}

function setPasswordOn_(u, password) {
  u.salt = Utilities.getUuid();
  u.passwordHash = hash_(u.salt, String(password));
  delete u.tempPassword;
}

function randomPin_() {
  return 100000 + Math.floor(Math.random() * 900000);   // رقم من 6 خانات
}

function userFromToken_(token) {
  if (!token) return null;
  const cache = CacheService.getScriptCache();
  const id = cache.get('tok_' + token);
  if (!id) return null;
  const u = (getAllData_().users || []).find(x => x.id === id);
  if (!u || !isActive_(u)) return null;
  cache.put('tok_' + token, id, TOKEN_SECONDS);
  return u;
}

function login_(req) {
  const uname = String(req.username || '').trim().toLowerCase();
  const pass = String(req.password || '');
  if (!uname || !pass) return { ok: false, error: 'bad_login' };
  const cache = CacheService.getScriptCache();
  const failKey = 'fail_' + uname;
  const fails = Number(cache.get(failKey) || 0);
  if (fails >= 8) return { ok: false, error: 'locked' };

  // التحقق من النسخة المخزنة (سريع)؛ لا نكتب في الجدول إلا عند أول دخول بكلمة مؤقتة
  const found = (getAllData_().users || []).find(x => String(x.username || '').toLowerCase() === uname && isActive_(x));
  let ok = false;
  let firstLogin = false;
  if (found) {
    if (found.passwordHash && found.salt) ok = hash_(String(found.salt), pass) === String(found.passwordHash);
    if (!ok && found.tempPassword !== undefined && String(found.tempPassword).trim() === pass) {
      ok = true;
      firstLogin = true;
    }
  }
  if (!ok) {
    cache.put(failKey, String(fails + 1), 900);
    return { ok: false, error: 'bad_login' };
  }
  cache.remove(failKey);
  let u = found;
  if (firstLogin) {
    u = withLock_(() => {
      const t = readTable_('users');
      const row = t.rows.find(x => x.id === found.id);
      setPasswordOn_(row, pass);
      writeTable_(t, t.rows);
      return row;
    });
  }
  PropertiesService.getScriptProperties().setProperty('lastLogin_' + u.id, Utilities.formatDate(new Date(), tz_(), 'dd/MM/yyyy HH:mm'));
  recordVisit_(u, true);
  const token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  cache.put('tok_' + token, u.id, TOKEN_SECONDS);
  return { ok: true, token: token, user: publicUser_(u, u), state: getState_(u) };
}

function changePassword_(me, req) {
  const t = readTable_('users');
  const u = t.rows.find(x => x.id === me.id);
  const oldP = String(req.oldPassword || '');
  const newP = String(req.newPassword || '');
  if (!u || !u.passwordHash || hash_(String(u.salt), oldP) !== String(u.passwordHash)) return { ok: false, error: 'wrong_password' };
  if (newP.length < 6) return { ok: false, error: 'too_short' };
  setPasswordOn_(u, newP);
  writeTable_(t, t.rows);
  return { ok: true };
}

// ==================== قراءة الحالة ====================

function getState_(me) {
  const all = getAllData_();
  const data = {};
  COLLECTIONS.forEach(c => {
    let items = (all[c] || []).slice();
    if (c === 'users') items = items.filter(isActive_).map(u => publicUser_(u, me));
    if (c === 'directMessages') items = me ? items.filter(m => m.fromId === me.id || m.toId === me.id) : [];
    if (c === 'mobilityRecords' && !me) items = [];   // بيانات طلاب — للمعلمين فقط
    if (c === 'syllabusProgress') {
      // הספק חומר: المعلم يرى صفوفه فقط، والمركز يرى الكل، والزائر لا يرى شيئًا
      if (!me) items = [];
      else if (me.role !== 'coordinator') items = items.filter(r => String(r.teacherId || '') === me.id);
    }
    data[c] = items;
  });
  data.settings = all.settings || {};
  const res = { ok: true, user: me ? publicUser_(me, me) : null, data: data };
  if (me && me.role === 'coordinator') res.sheetUrl = SpreadsheetApp.getActive().getUrl();
  return res;
}

// ==================== زيارات الطاقم (للمركز ولمطوّر الموقع فقط) ====================

const STATS_VIEWERS = ['u-mhammedz92'];   // إضافة إلى المركز
const VISIT_GAP_MS = 30 * 60 * 1000;      // زيارة جديدة بعد غياب 30 دقيقة
const VISIT_WRITE_MS = 5 * 60 * 1000;     // لا نكتب أكثر من مرة كل 5 دقائق أثناء التصفح

function canViewStats_(me) {
  return !!me && (me.role === 'coordinator' || STATS_VIEWERS.indexOf(me.id) >= 0);
}

function recordVisit_(u, isLogin) {
  try {
    const props = PropertiesService.getScriptProperties();
    const key = 'stats_' + u.id;
    let st = {};
    try { st = JSON.parse(props.getProperty(key) || '{}'); } catch (e) { st = {}; }
    const now = Date.now();
    const last = Number(st.lastSeen || 0);
    if (!isLogin && now - last < VISIT_WRITE_MS) return;
    if (isLogin) st.logins = (st.logins || 0) + 1;
    if (isLogin || now - last >= VISIT_GAP_MS) st.visits = (st.visits || 0) + 1;
    st.lastSeen = now;
    const day = Utilities.formatDate(new Date(now), tz_(), 'yyyy-MM-dd');
    const days = st.days || {};
    days[day] = 1;
    const cutoff = Utilities.formatDate(new Date(now - 30 * 86400000), tz_(), 'yyyy-MM-dd');
    Object.keys(days).forEach(d => { if (d < cutoff) delete days[d]; });
    st.days = days;
    if (!st.since) st.since = now;
    props.setProperty(key, JSON.stringify(st));
  } catch (e) {}
}

function staffStats_() {
  const props = PropertiesService.getScriptProperties();
  const users = (getAllData_().users || []).filter(isActive_);
  const fmt = ms => ms ? Utilities.formatDate(new Date(ms), tz_(), 'dd/MM/yyyy HH:mm') : '';
  const rows = users.map(u => {
    let st = {};
    try { st = JSON.parse(props.getProperty('stats_' + u.id) || '{}'); } catch (e) { st = {}; }
    return {
      id: u.id,
      name: u.name,
      role: u.role,
      logins: st.logins || 0,
      visits: st.visits || 0,
      activeDays30: Object.keys(st.days || {}).length,
      lastSeen: fmt(st.lastSeen) || String(props.getProperty('lastLogin_' + u.id) || u.lastLogin || ''),
      since: fmt(st.since)
    };
  });
  return { ok: true, rows: rows };
}

// ==================== الحفظ والصلاحيات ====================

// معرّفات ومفاتيح لا يحتاج أي منها الرموز < > " ' ` & — رفضها يمنع حقن الكود في الصفحة
const KEY_FIELDS = ['id', 'weekId', 'monthKey', 'week', 'fromId', 'toId', 'ownerId', 'teacherId', 'uploaderId', 'grade'];
const NUM_FIELDS = ['syllabusPct', 'magenAvg', 'expectedBagrut', 'students', 'avg', 'passPct', 'needHelpCount', 'pct'];
const MAX_ITEM_CHARS = 60000;

function unsafeKey_(v) {
  return /[<>"'`&]/.test(String(v));
}

function validItem_(item) {
  if (!item || typeof item !== 'object') return false;
  if (KEY_FIELDS.some(k => k in item && item[k] !== null && item[k] !== undefined && unsafeKey_(item[k]))) return false;
  if (Array.isArray(item.attachments) && item.attachments.some(a => a && unsafeKey_(a.id))) return false;
  if (JSON.stringify(item).length > MAX_ITEM_CHARS) return false;   // حماية الملف من نصوص ضخمة
  return true;
}

function clean_(item) {
  const o = {};
  Object.keys(item || {}).forEach(k => {
    if (USER_SECRET.indexOf(k) < 0 && k !== 'password' && k !== 'lastLogin') o[k] = item[k];
  });
  if (o.id !== undefined) o.id = String(o.id);
  return o;
}

function mergeOwnAck_(curList, newList, myId) {
  const out = (curList || []).filter(x => x !== myId);
  if ((newList || []).indexOf(myId) >= 0) out.push(myId);
  return out;
}

// الأقسام المشتركة: كل معلم يضيف، ويعدّل ويحذف ما أضافه هو، والمركز يعدّل كل شيء
const OWNED_COLLECTIONS = ['actionItems', 'examRadarLogs', 'bagrutReadiness', 'commonErrors', 'mobilityRecords'];

function isOwner_(cur, me) {
  return !!cur && String(cur.createdBy || '') === me.id;
}

function keepOwner_(item, cur) {
  const next = Object.assign({}, item);
  if (cur && cur.createdBy) {
    next.createdBy = cur.createdBy;
    next.createdByName = cur.createdByName;
  } else {
    delete next.createdBy;
    delete next.createdByName;
  }
  return next;
}

// مرفقات بروتوكول لا يملكه المعلم: يضيف ملفاته ويحذفها فقط، وملفات غيره تبقى كما هي
function mergeOwnAttachments_(curList, newList, me) {
  curList = Array.isArray(curList) ? curList : [];
  newList = Array.isArray(newList) ? newList : [];
  const byId = {};
  curList.forEach(a => { if (a && a.id !== undefined) byId[String(a.id)] = a; });
  const out = [];
  const used = {};
  newList.forEach(a => {
    if (!a || a.id === undefined) return;
    const id = String(a.id);
    const old = byId[id];
    if (old && String(old.uploaderId || '') !== me.id) { out.push(old); used[id] = 1; return; }
    out.push(Object.assign({}, a, { uploaderId: me.id, uploaderName: me.name }));
    used[id] = 1;
  });
  curList.forEach(a => {
    if (!a || a.id === undefined) return;
    const id = String(a.id);
    if (!used[id] && String(a.uploaderId || '') !== me.id) out.push(a);
  });
  return out;
}

// هل يعلّم المعلم صفًا في هذه الطبقة وهذا المسار؟ (من قائمة صفوفه في حسابه)
function teachesLevel_(me, grade, track) {
  const classes = Array.isArray(me.classes) ? me.classes : [];
  const g = String(grade || '');
  const units = (String(track || '').match(/(\d)\s*وحدات/) || [])[1];
  return classes.some(c => {
    const s = String(c || '');
    const code = (s.match(/(?:^|\D)(9\d\d|1[0-2]\d\d)(?:\D|$)/) || [])[1];
    if (!code) return false;
    const cg = code.length === 3 ? '9' : code.slice(0, 2);
    if (cg !== g) return false;
    if (g === '9') return true;
    const cu = (s.match(/\((\d)\s*وحدات\)/) || [])[1];
    return !!units && cu === units;
  });
}

function canPlan_(me, plan) {
  if (!plan) return false;
  return String(plan.teacherId || '') === me.id || teachesLevel_(me, plan.grade, plan.track || plan.levelKey);
}

// الخطة الأسبوعية: كل معلم يعدّل خطط الطبقات والمسارات التي يعلّمها فقط
function mergeWeeklyPlans_(curDict, incoming, me) {
  curDict = (curDict && typeof curDict === 'object') ? curDict : {};
  const out = {};
  Object.keys(incoming || {}).forEach(week => {
    const curList = Array.isArray(curDict[week]) ? curDict[week] : [];
    const inList = Array.isArray(incoming[week]) ? incoming[week] : [];
    const result = curList.map(cp => {
      const np = inList.find(p => p && String(p.id) === String(cp.id));
      if (!np || !canPlan_(me, cp)) return cp;
      return Object.assign({}, np, { id: cp.id, grade: cp.grade, track: cp.track, levelKey: cp.levelKey, teacherId: cp.teacherId });
    });
    inList.forEach(np => {
      if (!np || curList.some(cp => String(cp.id) === String(np.id))) return;
      if (teachesLevel_(me, np.grade, np.track || np.levelKey)) result.push(Object.assign({}, np, { teacherId: me.id }));
    });
    out[week] = result;
  });
  return out;
}

/** يعيد الصف الجديد بعد تطبيق الصلاحيات، أو null إذا كان التعديل غير مسموح. */
function applyRule_(c, me, isC, cur, raw) {
  const item = clean_(raw);
  if (c === 'users') {
    if (!isC && item.id !== me.id) return null;
    if (!cur && !isC) return null;
    const next = Object.assign({}, cur || { id: item.id, active: true });
    // الاسم واللقب والصفوف والمسار بيانات رسمية يحددها المركز؛ المعلم يغيّر كلمة مروره ومفكرته فقط
    const fields = isC ? ['username', 'name', 'title', 'role', 'classes', 'tracks', 'active'] : [];
    fields.forEach(k => {
      if (k in item) next[k] = item[k];
    });
    if (item.id === me.id) {
      if ('privateNote' in item) next.privateNote = item.privateNote;
      next.role = cur ? cur.role : next.role;       // لا يغيّر أحد دوره بنفسه
      next.active = true;
    }
    if (next.username) next.username = String(next.username).trim().toLowerCase();
    if (['teacher', 'coordinator'].indexOf(next.role) < 0) next.role = 'teacher';
    if (raw.password && (isC || item.id === me.id)) setPasswordOn_(next, raw.password);
    return next;
  }
  if (c === 'announcements') {
    if (isC) return item;
    if (!cur) return null;
    const next = Object.assign({}, cur);
    next.ackedBy = mergeOwnAck_(cur.ackedBy, item.ackedBy, me.id);
    return next;
  }
  if (c === 'protocols') {
    // من كتب البروتوكول يعدّله (ومعه الحضور)، والمركز؛ الباقون يؤكدون الاطلاع ويرفقون ملفاتهم فقط
    if (!cur) return Object.assign({}, item, { createdBy: me.id, createdByName: me.name });
    if (isC || isOwner_(cur, me)) return keepOwner_(item, cur);
    const next = Object.assign({}, cur);
    next.ackedBy = mergeOwnAck_(cur.ackedBy, item.ackedBy, me.id);
    next.attachments = mergeOwnAttachments_(cur.attachments, item.attachments, me);
    return next;
  }
  if (c === 'syllabusProgress') {
    // הספק חומר: ما تم تعليمه كل أسبوع؛ كل معلم يسجّل لصفوفه المسجّلة في حسابه فقط، والمركز للكل
    const classLabel = String(item.classLabel || '');
    const week = String(item.week || '');
    if (!classLabel || !week) return null;
    if (!isC) {
      const mine = Array.isArray(me.classes) ? me.classes.map(String) : [];
      if (mine.indexOf(classLabel) < 0) return null;
      if (cur && String(cur.teacherId || '') !== me.id) return null;
      if (String(item.id) !== me.id + '|' + classLabel + '|' + week) return null;
    }
    const pct = Math.max(0, Math.min(100, Math.round(Number(item.pct) || 0)));
    return {
      id: String(item.id),
      classLabel: classLabel,
      week: week,
      weekLabel: String(item.weekLabel || '').slice(0, 60),
      teacherId: isC && cur ? cur.teacherId : (isC ? String(item.teacherId || me.id) : me.id),
      teacherName: isC && cur ? cur.teacherName : (isC ? String(item.teacherName || me.name) : me.name),
      text: String(item.text || '').slice(0, 300),
      pct: pct,
      updatedAt: String(item.updatedAt || ''),
      updatedBy: me.name
    };
  }
  if (OWNED_COLLECTIONS.indexOf(c) >= 0) {
    if (!cur) {
      const created = Object.assign({}, item, { createdBy: me.id, createdByName: me.name });
      if (c === 'mobilityRecords' && !isC) created.status = 'قيد المتابعة';   // اقتراح ينتظر اعتماد المركز
      return created;
    }
    if (isC) return keepOwner_(item, cur);
    if (c === 'mobilityRecords') return null;
    if (isOwner_(cur, me)) return keepOwner_(item, cur);
    if (c === 'actionItems' && String(cur.ownerId || '') === me.id) {
      const next = Object.assign({}, cur);
      if ('done' in item) next.done = !!item.done;   // المكلَّف بالمهمة يعلّمها منجزة فقط
      return next;
    }
    return null;
  }
  if (c === 'examItems' || c === 'bankItems') {
    // مادة جديدة تُسجَّل باسم من رفعها؛ التعديل لصاحبها أو للمركز، وغيرهما يعتمد المراجعة فقط
    if (!cur) return Object.assign({}, item, { uploaderId: me.id, uploaderName: me.name });
    if (isC || String(cur.uploaderId || '') === me.id) return Object.assign({}, item, { uploaderId: cur.uploaderId, uploaderName: cur.uploaderName });
    if (c === 'examItems') {
      const next = Object.assign({}, cur);
      if ('reviewed' in item) next.reviewed = !!item.reviewed;
      if ('reviewer' in item) next.reviewer = item.reviewer;
      return next;
    }
    return null;
  }
  if (c === 'directMessages') {
    if (!cur) return item.fromId === me.id ? item : null;
    if (cur.fromId === me.id) return Object.assign({}, item, { fromId: cur.fromId, toId: cur.toId });
    if (cur.toId === me.id) return Object.assign({}, cur, { read: !!item.read });
    return null;
  }
  return item;
}

function canDelete_(c, me, isC, cur) {
  if (c === 'users') return isC && cur.id !== me.id;
  if (c === 'announcements' || c === 'protocols') return isC;
  if (c === 'directMessages') return cur.fromId === me.id || cur.toId === me.id;
  if (c === 'examItems' || c === 'bankItems') return isC || String(cur.uploaderId || '') === me.id;
  if (OWNED_COLLECTIONS.indexOf(c) >= 0) return isC || isOwner_(cur, me);
  return isC;
}

function sync_(me, req) {
  const isC = me.role === 'coordinator';
  const changes = req.changes || {};
  const errors = [];
  Object.keys(changes).forEach(c => {
    if (COLLECTIONS.indexOf(c) < 0) return;
    const ch = changes[c] || {};
    const t = readTable_(c);
    if (c === 'users' && !t.headers.length) t.headers = USER_HEADERS.slice();
    let rows = t.rows;
    (ch.upsert || []).forEach(raw => {
      if (!raw || raw.id === undefined || raw.id === null) return;
      const id = String(raw.id);
      if (!validItem_(raw)) {
        errors.push(c + ':' + id);
        return;
      }
      NUM_FIELDS.forEach(k => {
        if (k in raw && raw[k] !== '' && raw[k] !== null) raw[k] = Number(raw[k]) || 0;
      });
      const idx = rows.findIndex(r => r.id === id);
      const cur = idx >= 0 ? rows[idx] : null;
      const next = applyRule_(c, me, isC, cur, raw);
      if (!next) {
        errors.push(c + ':' + id);
        return;
      }
      if (c === 'users' && next.username && rows.some(r => r.id !== id && String(r.username || '').toLowerCase() === next.username)) {
        errors.push('username_taken:' + next.username);
        return;
      }
      if (idx >= 0) rows[idx] = next;
      else rows.push(next);
    });
    (ch.del || []).forEach(id => {
      const cur = rows.find(r => r.id === String(id));
      if (!cur) return;
      if (!canDelete_(c, me, isC, cur)) {
        errors.push(c + ':' + id);
        return;
      }
      rows = rows.filter(r => r !== cur);
    });
    writeTable_(t, rows);
  });

  const settings = req.settings || {};
  Object.keys(settings).forEach(k => {
    if (SETTINGS_KEYS.indexOf(k) < 0) return;
    if (k === 'fileLinks') return;   // روابط الملفات تُكتب فقط عند الرفع الفعلي إلى درايف (upload_)
    if (COORD_ONLY_SETTINGS.indexOf(k) >= 0 && !isC) {
      errors.push(k);
      return;
    }
    let value = settings[k];
    if (k === 'weeklyPlans') {
      // نرفض الأسابيع والخطط ذات المعرّفات غير السليمة
      const safe = {};
      Object.keys(value || {}).forEach(w => {
        if (unsafeKey_(w) || !Array.isArray(value[w])) return;
        safe[w] = value[w].filter(validItem_);
      });
      value = safe;
    }
    if (k === 'weeklyPlans' && !isC) value = mergeWeeklyPlans_(readSettings_()[k], value, me);
    if (DICT_SETTINGS.indexOf(k) >= 0) {
      const cur = readSettings_()[k];
      value = Object.assign({}, (cur && typeof cur === 'object') ? cur : {}, value || {});
    }
    writeSetting_(k, value);
  });
  return { ok: true, errors: errors };
}

// ==================== رفع الملفات إلى درايف ====================

function filesFolder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('filesFolderId');
  if (id) {
    try {
      return DriveApp.getFolderById(id);
    } catch (e) {}
  }
  const ssFile = DriveApp.getFileById(SpreadsheetApp.getActive().getId());
  const parents = ssFile.getParents();
  const parent = parents.hasNext() ? parents.next() : DriveApp.getRootFolder();
  const folder = parent.createFolder('مرفقات المنظومة');
  props.setProperty('filesFolderId', folder.getId());
  return folder;
}

function upload_(me, req) {
  const b64 = String(req.b64 || '');
  if (!b64) return { ok: false, error: 'empty' };
  if (req.id && me.role !== 'coordinator') {
    // ملف لامتحان أو ورقة عمل موجودة: لصاحبها أو للمركز فقط
    const all = getAllData_();
    const owned = (all.examItems || []).concat(all.bankItems || []).find(x => String(x.id) === String(req.id));
    if (owned && String(owned.uploaderId || '') !== me.id) return { ok: false, error: 'forbidden' };
  }
  if (b64.length * 0.75 > MAX_UPLOAD_MB * 1024 * 1024) return { ok: false, error: 'too_large' };
  const name = String(req.name || 'file').replace(/[\\/]/g, '_').slice(0, 150);
  const blob = Utilities.newBlob(Utilities.base64Decode(b64), String(req.mime || 'application/octet-stream'), name);
  const file = filesFolder_().createFile(blob);
  file.setDescription('رفعه: ' + me.name);
  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (e) {}
  const url = 'https://drive.google.com/uc?export=download&id=' + file.getId();
  if (req.id) {
    withLock_(() => {
      const fl = readSettings_().fileLinks;
      const map = (fl && typeof fl === 'object') ? fl : {};
      map[String(req.id)] = url;
      writeSetting_('fileLinks', map);
    });
  }
  return { ok: true, url: url };
}

// ==================== لوحة الإدارة (للمركز فقط) ====================

function admin_(me, req) {
  const op = String(req.op || '');
  const t = readTable_('users');
  const rows = t.rows;
  const find = id => rows.find(r => r.id === String(id));

  if (op === 'users') {
    return {
      ok: true,
      sheetUrl: SpreadsheetApp.getActive().getUrl(),
      users: rows.map(u => ({
        id: u.id, name: u.name, username: u.username, role: u.role, active: isActive_(u),
        lastLogin: PropertiesService.getScriptProperties().getProperty('lastLogin_' + u.id) || u.lastLogin || '', hasPassword: !!u.passwordHash,
        tempPassword: u.tempPassword !== undefined ? String(u.tempPassword) : ''
      }))
    };
  }
  if (op === 'resetPassword') {
    const u = find(req.userId);
    if (!u) return { ok: false, error: 'not_found' };
    delete u.passwordHash;
    delete u.salt;
    u.tempPassword = randomPin_();
    writeTable_(t, rows);
    return { ok: true, tempPassword: u.tempPassword };
  }
  if (op === 'setActive') {
    const u = find(req.userId);
    if (!u) return { ok: false, error: 'not_found' };
    if (u.id === me.id) return { ok: false, error: 'self' };
    u.active = !!req.active;
    writeTable_(t, rows);
    return { ok: true };
  }
  if (op === 'setRole') {
    const u = find(req.userId);
    if (!u) return { ok: false, error: 'not_found' };
    if (u.id === me.id) return { ok: false, error: 'self' };
    u.role = req.role === 'coordinator' ? 'coordinator' : 'teacher';
    writeTable_(t, rows);
    return { ok: true };
  }
  if (op === 'addUser') {
    const username = String(req.username || '').trim().toLowerCase();
    const name = String(req.name || '').trim();
    if (!/^[a-z0-9._-]{3,30}$/.test(username) || !name) return { ok: false, error: 'invalid' };
    if (rows.some(r => String(r.username || '').toLowerCase() === username)) return { ok: false, error: 'username_taken' };
    const u = {
      id: 'u-' + Date.now(), username: username, name: name, role: req.role === 'coordinator' ? 'coordinator' : 'teacher',
      active: true, tempPassword: randomPin_(), title: String(req.title || 'معلم رياضيات — أورط الهواشلة'),
      classes: Array.isArray(req.classes) ? req.classes : [], tracks: [], privateNote: ''
    };
    rows.push(u);
    writeTable_(t, rows);
    return { ok: true, user: publicUser_(u, me), tempPassword: u.tempPassword };
  }
  return { ok: false, error: 'unknown_op' };
}

// ==================== التركيب الأول ====================

function setup() {
  const ss = SpreadsheetApp.getActive();
  const seed = (typeof SEED_DATA !== 'undefined') ? SEED_DATA : seedFromDrive_();
  const pins = [];

  COLLECTIONS.forEach(c => {
    const sh = sheet_(c);
    if (sh.getLastRow() > 1) return;                 // لا نكتب فوق بيانات موجودة
    let items = (seed[c] || []).slice();
    const t = { sh: sh, headers: c === 'users' ? USER_HEADERS.slice() : [], rows: [] };
    if (c === 'users') {
      items = items.map(u => {
        const o = Object.assign({}, u, { active: true, tempPassword: randomPin_() });
        delete o.password;
        pins.push(o.name + ' (' + o.username + '): ' + o.tempPassword);
        return o;
      });
    }
    writeTable_(t, items);
    styleHeader_(sh);
  });

  const st = sheet_(SETTINGS_SHEET);
  if (st.getLastRow() <= 1) {
    const t = { sh: st, headers: ['key', 'value'], rows: [] };
    SETTINGS_KEYS.forEach(k => t.rows.push({ key: k, value: seed[k] !== undefined ? seed[k] : (DICT_SETTINGS.indexOf(k) >= 0 ? {} : '') }));
    writeTable_(t, t.rows);
    styleHeader_(st);
  }

  writeReadme_();
  ss.getSheets().forEach(sh => {
    const n = sh.getName();
    if (COLLECTIONS.indexOf(n) < 0 && n !== SETTINGS_SHEET && n !== 'اقرأني' && sh.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(sh);
  });
  ss.setActiveSheet(ss.getSheetByName('users'));
  filesFolder_();   // يطلب صلاحية درايف وينشئ مجلد المرفقات
  Logger.log('كلمات المرور المؤقتة (موجودة أيضًا في عمود tempPassword):\n' + pins.join('\n'));
}

/** يقرأ البيانات الأولية من ملف seed.json في نفس مجلد الجدول (إن لم يوجد ملف Seed.gs). */
function seedFromDrive_() {
  const parents = DriveApp.getFileById(SpreadsheetApp.getActive().getId()).getParents();
  if (!parents.hasNext()) return {};
  const files = parents.next().getFilesByName('seed.json');
  return files.hasNext() ? JSON.parse(files.next().getBlob().getDataAsString('UTF-8')) : {};
}

function styleHeader_(sh) {
  const cols = Math.max(sh.getLastColumn(), 1);
  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, cols).setFontWeight('bold').setBackground('#0F766E').setFontColor('#FFFFFF');
  sh.setRightToLeft(true);
}

function writeReadme_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName('اقرأني');
  if (!sh) sh = ss.insertSheet('اقرأني', 0);
  sh.clear();
  sh.setRightToLeft(true);
  const lines = [
    ['ملف بيانات منظومة طاقم الرياضيات — ثانوية أورط الهواشلة'],
    ['كل ورقة هنا هي قسم من الموقع. التعديل هنا يظهر في الموقع خلال دقيقة.'],
    [''],
    ['users: المعلمون والمركز. role = teacher أو coordinator. active = false لإيقاف حساب.'],
    ['tempPassword: كلمة مرور مؤقتة. بعد أول دخول بها تُشفَّر ويُمسح العمود. لا تكتب في passwordHash أو salt.'],
    ['announcements: الإعلانات. protocols: محاضر الجلسات. actionItems: المهام.'],
    ['examItems / bankItems: بنك الامتحانات والمواد. examRadarLogs / bagrutReadiness: الرادار والجاهزية.'],
    ['mobilityRecords / commonErrors: المسارات والأخطاء الشائعة. directMessages: الرسائل الخاصة.'],
    ['settings: شريط التنبيه (urgentBanner)، الخطة الأسبوعية (weeklyPlans)، روابط المرفقات (fileLinks)، المحطات (milestones).'],
    [''],
    ['القيم التي تبدأ بـ [ أو { هي قوائم أو بيانات مركّبة: عدّلها بحذر أو من الموقع نفسه.'],
    ['لا تغيّر أسماء الأوراق ولا الصف الأول (أسماء الأعمدة).']
  ];
  sh.getRange(1, 1, lines.length, 1).setValues(lines);
  sh.getRange(1, 1).setFontWeight('bold').setFontSize(14);
  sh.setColumnWidth(1, 900);
}
