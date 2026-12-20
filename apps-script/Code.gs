/**
 * الخادم الخلفي لنموذج "كشف حصر حالة الرخصة المهنية" على Google Sheets.
 * طريقة التركيب (مرة واحدة):
 *  1) افتح جدول Google Sheets ← القائمة "الإضافات" ← Apps Script.
 *  2) احذف أي كود موجود والصق هذا الملف كاملاً، وغيّر رمز الدخول ACCESS_KEY بالأسفل.
 *  3) احفظ، ثم اختر الدالة setup من القائمة أعلى المحرر واضغط "تشغيل" ووافق على الصلاحيات.
 *  4) "نشر" ← "عملية نشر جديدة" ← النوع "تطبيق ويب":
 *       التنفيذ باسم: أنا   |   من يمكنه الوصول: أي شخص
 *  5) انسخ رابط تطبيق الويب (ينتهي بـ /exec) وضعه في إعدادات الصفحة.
 */

// رمز الدخول الذي يُطلب في الصفحة قبل عرض البيانات أو تعديلها. غيّره قبل النشر.
const ACCESS_KEY = 'CHANGE-ME';

// معرّف جدول Google Sheets (من رابطه). يُستخدم إذا لم يكن السكربت مرتبطاً بالجدول مباشرة.
const SHEET_ID = '';
// true: يدخل المعلم برقم الهوية + رمز (عمود "رمز دخول المعلم")، false: برقم الهوية فقط.
const TEACHER_PIN_REQUIRED = false;
function ss_() { return SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActive(); }

const SH_SCHOOL = 'بيانات المدرسة';
const SH_STAFF = 'المنسوبون';
const STAFF_HEADERS = ['المعرف', 'الترتيب', 'الاسم الرباعي', 'رقم الهوية / الإقامة', 'الوظيفة / التخصص', 'الحالة', 'تاريخ الانتهاء / موعد الاختبار', 'سبب عدم التسجيل / ملاحظات', 'آخر تحديث', 'رمز دخول المعلم'];
const STATUS_AR = { licensed: 'حاصل على الرخصة', registered: 'مسجل حالياً', not: 'لم يسجل بعد' };
const STATUS_KEY = { 'حاصل على الرخصة': 'licensed', 'مسجل حالياً': 'registered', 'لم يسجل بعد': 'not' };
const SCHOOL_FIELDS = [
  ['name', 'اسم المدرسة'], ['stage', 'المرحلة التعليمية'], ['principal', 'اسم مدير المدرسة'],
  ['day', 'تاريخ رفع البيان - اليوم'], ['month', 'تاريخ رفع البيان - الشهر'], ['year', 'تاريخ رفع البيان - السنة'],
  ['vice', 'إعداد ومراجعة وكيل المدرسة'], ['sigPrincipal', 'اعتماد مدير المدرسة'], ['principalLinked', 'ربط اسم المدير بالاعتماد'],
  ['updatedAt', 'آخر تحديث'],
];

function setup() {
  const ss = ss_();
  let st = ss.getSheetByName(SH_STAFF) || ss.insertSheet(SH_STAFF);
  if (st.getLastRow() === 0) st.appendRow(STAFF_HEADERS);
  st.getRange(1, 1, 1, STAFF_HEADERS.length).setValues([STAFF_HEADERS]).setFontWeight('bold').setBackground('#1B365D').setFontColor('#FFFFFF').setHorizontalAlignment('center');
  st.setFrozenRows(1); st.setRightToLeft(true);
  st.getRange('D:D').setNumberFormat('@'); // رقم الهوية نص حتى لا تضيع الأصفار
  st.getRange('G:G').setNumberFormat('@');
  st.getRange('I:I').setNumberFormat('@');
  st.getRange('J:J').setNumberFormat('@'); // رمز دخول المعلم (قد يبدأ بصفر) // الطابع الزمني نصاً حتى لا يُعرض بصيغة علمية
  st.hideColumns(1, 2); st.hideColumns(9);
  st.setColumnWidth(3, 240); st.setColumnWidth(4, 140); st.setColumnWidth(5, 170); st.setColumnWidth(6, 130); st.setColumnWidth(7, 170); st.setColumnWidth(8, 260);

  let sc = ss.getSheetByName(SH_SCHOOL) || ss.insertSheet(SH_SCHOOL, 0);
  sc.setRightToLeft(true);
  if (sc.getLastRow() === 0) {
    sc.getRange(1, 1, 1, 3).setValues([['المفتاح', 'الحقل', 'القيمة']]);
    sc.getRange(2, 1, SCHOOL_FIELDS.length, 3).setValues(SCHOOL_FIELDS.map(f => [f[0], f[1], '']));
  }
  sc.getRange(1, 1, 1, 3).setFontWeight('bold').setBackground('#1B365D').setFontColor('#FFFFFF');
  sc.getRange('C:C').setNumberFormat('@');
  sc.hideColumns(1); sc.setColumnWidth(2, 230); sc.setColumnWidth(3, 260);
  // ملخص إحصائي يُحسب داخل الجدول نفسه
  const r0 = SCHOOL_FIELDS.length + 3;
  const s = `'${SH_STAFF}'!`;
  sc.getRange(r0, 2, 6, 2).setValues([
    ['الإحصائيات (تُحسب تلقائياً)', ''],
    ['إجمالي عدد المنسوبين', `=COUNTIF(${s}C2:C,"?*")`],
    ['عدد الحاصلين على الرخصة', `=COUNTIF(${s}F2:F,"${STATUS_AR.licensed}")`],
    ['عدد المسجلين حالياً', `=COUNTIF(${s}F2:F,"${STATUS_AR.registered}")`],
    ['عدد من لم يسجلوا بعد', `=COUNTIF(${s}F2:F,"${STATUS_AR.not}")`],
    ['نسبة الإنجاز (حاصل + مسجل)', `=IFERROR((C${r0 + 2}+C${r0 + 3})/C${r0 + 1},0)`],
  ]);
  sc.getRange(r0, 2, 1, 2).setFontWeight('bold').setBackground('#2C5282').setFontColor('#FFFFFF');
  sc.getRange(r0 + 1, 3, 4, 1).setNumberFormat('0');
  sc.getRange(r0 + 5, 3).setNumberFormat('0%');
  const def = ss.getSheetByName('Sheet1') || ss.getSheetByName('ورقة1') || ss.getSheetByName('الورقة1');
  if (def && def.getLastRow() === 0 && ss.getSheets().length > 2) ss.deleteSheet(def);
  PropertiesService.getScriptProperties().setProperty('version', String(Date.now()));
}

function doGet(e) { return handle_(e && e.parameter ? e.parameter : {}); }
function doPost(e) {
  let body = {};
  try { body = JSON.parse(e.postData.contents); } catch (err) { /* طلب غير صالح */ }
  return handle_(body);
}

function handle_(p) {
  try {
    if (ACCESS_KEY === 'CHANGE-ME') throw new Error('not_configured');
    if (p.action === 'tlogin' || p.action === 'tsave') return json_(teacher_(p));
    if (String(p.key || '') !== ACCESS_KEY) throw new Error('bad_key');
    if (p.action === 'version') return json_({ ok: true, version: version_() });
    if (p.action === 'load') return json_({ ok: true, version: version_(), data: load_() });
    if (p.action === 'save') {
      const lock = LockService.getScriptLock();
      lock.waitLock(20000);
      try { save_(p); bump_(); } finally { lock.releaseLock(); }
      return json_({ ok: true, version: version_() });
    }
    throw new Error('bad_action');
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function version_() { return PropertiesService.getScriptProperties().getProperty('version') || '0'; }
function bump_() { PropertiesService.getScriptProperties().setProperty('version', String(Date.now())); }
function sheet_(name) { const sh = ss_().getSheetByName(name); if (!sh) throw new Error('run_setup'); return sh; }

function load_() {
  const sc = sheet_(SH_SCHOOL), st = sheet_(SH_STAFF);
  const school = {};
  sc.getRange(2, 1, SCHOOL_FIELDS.length, 3).getDisplayValues().forEach(r => { if (r[0]) school[r[0]] = r[2]; });
  const n = st.getLastRow() - 1;
  const rows = n > 0 ? st.getRange(2, 1, n, STAFF_HEADERS.length).getDisplayValues()
    .filter(r => r[0])
    .map(r => ({ id: r[0], ord: Number(r[1]) || 0, name: r[2], idNo: r[3], job: r[4], status: STATUS_KEY[r[5]] || '', date: r[6], notes: r[7], updatedAt: Number(r[8]) || 0, pin: r[9] || '' }))
    .sort((a, b) => a.ord - b.ord) : [];
  return { school, rows };
}

function save_(p) {
  // بيانات المدرسة: يُعتمد الأحدث
  if (p.school) {
    const sc = sheet_(SH_SCHOOL);
    const rng = sc.getRange(2, 1, SCHOOL_FIELDS.length, 3);
    const vals = rng.getValues();
    const cur = Number((vals.find(r => r[0] === 'updatedAt') || [])[2]) || 0;
    if ((Number(p.school.updatedAt) || 0) >= cur) {
      vals.forEach(r => { if (r[0] in p.school) r[2] = String(p.school[r[0]] ?? ''); });
      rng.setValues(vals);
    }
  }
  const st = sheet_(SH_STAFF);
  const n = st.getLastRow() - 1;
  const data = n > 0 ? st.getRange(2, 1, n, STAFF_HEADERS.length).getValues() : [];
  const index = {};
  data.forEach((r, i) => { if (r[0]) index[r[0]] = i; });
  const appends = [];
  (p.rows || []).forEach(row => {
    const out = [row.id, row.ord || 0, row.name || '', row.idNo || '', row.job || '', STATUS_AR[row.status] || '', row.date || '', row.notes || '', String(row.updatedAt || Date.now()), row.pin == null ? '' : String(row.pin)];
    if (row.id in index) {
      const i = index[row.id];
      if (row.pin == null) out[9] = data[i][9]; // الإبقاء على رمز المعلم إن لم يُرسل
      if ((Number(data[i][8]) || 0) <= (Number(row.updatedAt) || 0)) data[i] = out;
    } else appends.push(out);
  });
  const del = new Set(p.deleted || []);
  const kept = data.filter(r => r[0] && !del.has(r[0])).concat(appends.filter(r => !del.has(r[0])));
  if (n > 0) st.getRange(2, 1, n, STAFF_HEADERS.length).clearContent();
  if (kept.length) st.getRange(2, 1, kept.length, STAFF_HEADERS.length).setValues(kept);
}

/* ---------- دخول المعلم: يرى ويعدّل صفه فقط ---------- */
function teacher_(p) {
  const tid = String(p.tid || '').replace(/\D/g, ''), pin = String(p.pin || '').trim();
  if (!tid || (TEACHER_PIN_REQUIRED && !pin)) return { ok: false, error: 'bad_login' };
  const cache = CacheService.getScriptCache(), fk = 'fail_' + tid;
  const fails = Number(cache.get(fk) || 0);
  if (fails >= 5) return { ok: false, error: 'locked' };
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const st = sheet_(SH_STAFF);
    const n = st.getLastRow() - 1;
    const data = n > 0 ? st.getRange(2, 1, n, STAFF_HEADERS.length).getDisplayValues() : [];
    const i = data.findIndex(r => r[0] && String(r[3]).trim() === tid && (!TEACHER_PIN_REQUIRED || (String(r[9]).trim() !== '' && String(r[9]).trim() === pin)));
    if (i < 0) { cache.put(fk, String(fails + 1), 900); return { ok: false, error: 'bad_login' }; }
    cache.remove(fk);
    let r = data[i];
    if (p.action === 'tsave') {
      const m = p.me || {};
      const status = ['licensed', 'registered', 'not', ''].indexOf(m.status) >= 0 ? m.status : '';
      const vals = [String(m.job || '').slice(0, 200), STATUS_AR[status] || '', String(m.date || '').slice(0, 100), String(m.notes || '').slice(0, 500), String(Date.now())];
      st.getRange(i + 2, 5, 1, 5).setValues([vals]);
      bump_();
      r = r.slice(0, 4).concat(vals);
    }
    const school = {};
    sheet_(SH_SCHOOL).getRange(2, 1, SCHOOL_FIELDS.length, 3).getDisplayValues().forEach(x => { if (x[0]) school[x[0]] = x[2]; });
    return { ok: true, school: { name: school.name || '', stage: school.stage || '' },
      me: { name: r[2], idNo: r[3], job: r[4], status: STATUS_KEY[r[5]] || '', date: r[6], notes: r[7] } };
  } finally { lock.releaseLock(); }
}
