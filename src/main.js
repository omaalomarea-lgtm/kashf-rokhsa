import { Packer } from 'docx';
import { saveAs } from 'file-saver';
import * as XLSX from 'xlsx/xlsx.mjs';
import { buildDocument, docxFileName, computeStats, exportRows, rowIsFilled, hijriText } from './docxBuilder.js';

const KEY = 'kashf-rokhsa-mihaniya-v1';
const API_URL = (window.KASHF_API_URL || '').trim();
const KEY_STORE = 'kashf-access-key';
const $ = s => document.querySelector(s);
const uid = () => Math.random().toString(36).slice(2, 10);
const blankRow = (ord = 0) => ({ id: uid() + uid(), ord, name: '', idNo: '', job: '', status: '', date: '', notes: '', updatedAt: 0 });
const nextOrd = () => state.rows.reduce((m, r) => Math.max(m, r.ord || 0), 0) + 1;
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const toLatinDigits = s => String(s).replace(/[٠-٩]/g, d => '٠١٢٣٤٥٦٧٨٩'.indexOf(d)).replace(/[۰-۹]/g, d => '۰۱۲۳۴۵۶۷۸۹'.indexOf(d));

function todayHijri() {
  try {
    const parts = new Intl.DateTimeFormat('en-u-ca-islamic-umalqura-nu-latn', { day: '2-digit', month: '2-digit', year: 'numeric' }).formatToParts(new Date());
    const g = t => (parts.find(p => p.type === t) || {}).value || '';
    return { day: g('day'), month: g('month'), year: g('year').replace(/\D/g, '') || '1448' };
  } catch { return { day: '', month: '', year: '1448' }; }
}

function freshState() {
  return {
    school: { name: '', stage: '', principal: '', hijri: todayHijri() },
    rows: Array.from({ length: 15 }, (_, i) => blankRow(i + 1)),
    schoolUpdatedAt: 0,
    sync: { dirty: [], deleted: [], school: false },
    signatures: { vice: '', principal: '' },
    principalLinked: true,
    opts: { scope: 'all', padTo15: true, font: 'Arial' },
  };
}

function load() {
  try {
    const s = JSON.parse(localStorage.getItem(KEY));
    if (s && Array.isArray(s.rows)) {
      const f = freshState();
      return { ...f, ...s, sync: { ...f.sync, ...s.sync }, school: { ...f.school, ...s.school, hijri: { ...f.school.hijri, ...(s.school || {}).hijri } }, signatures: { ...f.signatures, ...s.signatures }, opts: { ...f.opts, ...s.opts } };
    }
  } catch { /* بيانات تالفة: نبدأ من جديد */ }
  return freshState();
}

let state = load();
state.rows.forEach((r, i) => { if (!r.ord) r.ord = i + 1; });
const CLOUD = !!API_URL;
function persistLocal() { try { localStorage.setItem(KEY, JSON.stringify(state)); } catch { /* المساحة ممتلئة */ } }

/* ---------- تتبّع التغييرات للمزامنة ---------- */
function markRow(r) { r.updatedAt = Date.now(); if (!CLOUD) return save(); if (!state.sync.dirty.includes(r.id)) state.sync.dirty.push(r.id); save(); scheduleSync(); }
function markDeleted(ids) {
  if (!CLOUD) return save();
  ids.forEach(id => { state.sync.dirty = state.sync.dirty.filter(x => x !== id); if (!state.sync.deleted.includes(id)) state.sync.deleted.push(id); });
  save(); scheduleSync();
}
function markSchool() { state.schoolUpdatedAt = Date.now(); if (!CLOUD) return save(); state.sync.school = true; save(); scheduleSync(); }
let filter = 'all', query = '';

/* ---------- الحفظ التلقائي ---------- */
let saveTimer;
function save() {
  if (CLOUD) { persistLocal(); return; }
  $('#saveText').textContent = 'جارٍ الحفظ...';
  clearTimeout(saveTimer);
  saveTimer = setTimeout(() => {
    try { localStorage.setItem(KEY, JSON.stringify(state)); $('#saveText').textContent = 'محفوظ تلقائياً'; }
    catch { $('#saveText').textContent = 'تعذّر الحفظ'; }
  }, 300);
}

function toast(msg) {
  const t = $('#toast'); t.textContent = msg; t.classList.add('show');
  clearTimeout(toast._t); toast._t = setTimeout(() => t.classList.remove('show'), 2600);
}

const getPath = (o, p) => p.split('.').reduce((a, k) => (a == null ? a : a[k]), o);
function setPath(o, p, v) { const ks = p.split('.'); const last = ks.pop(); ks.reduce((a, k) => (a[k] ??= {}), o)[last] = v; }
const effectivePrincipalSig = () => (state.principalLinked ? state.school.principal : state.signatures.principal) || '';

/* ---------- التحقق من رقم الهوية ---------- */
function idProblem(row) {
  const v = row.idNo || '';
  if (!v) return '';
  if (v.length !== 10) return `يجب أن يتكون من 10 أرقام (${v.length}/10)`;
  if (!/^[12]/.test(v)) return 'يبدأ رقم الهوية بـ 1 والإقامة بـ 2';
  if (state.rows.some(r => r !== row && r.idNo === v)) return 'رقم مكرر في الكشف';
  return '';
}

/* ---------- الإحصائيات ---------- */
function updateStats() {
  const s = computeStats(state.rows);
  $('#kTotal').textContent = s.total; $('#kLic').textContent = s.licensed; $('#kReg').textContent = s.registered; $('#kNot').textContent = s.not;
  $('#kPct').textContent = s.pct + '%'; $('#kBar').style.width = s.pct + '%';
  $('#cAll').textContent = state.rows.length; $('#cLic').textContent = s.licensed; $('#cReg').textContent = s.registered; $('#cNot').textContent = s.not;
  $('#rowCount').textContent = `${state.rows.length} صف — ${s.total} معبأ`;
}

/* ---------- الجدول ---------- */
const CHECK = '<svg viewBox="0 0 24 24"><path d="M20 6 9 17l-5-5"/></svg>';
function matches(r) {
  if (filter !== 'all' && r.status !== filter) return false;
  if (!query) return true;
  const q = toLatinDigits(query.trim().toLowerCase());
  return (r.name || '').toLowerCase().includes(q) || (r.idNo || '').includes(q);
}
function rowHTML(r, i) {
  const prob = idProblem(r);
  const radio = (v, cls, label) => `<label class="radio ${cls}" title="${label}"><input type="radio" name="st-${r.id}" value="${v}" ${r.status === v ? 'checked' : ''} aria-label="${label} - صف ${i + 1}">${CHECK}</label>`;
  return `<tr data-id="${r.id}" class="${r.status === 'not' && !(r.notes || '').trim() ? 'need-note' : ''}">
    <td class="num">${i + 1}</td>
    <td><input class="cell" data-k="name" value="${esc(r.name)}" placeholder="الاسم الرباعي"></td>
    <td><input class="cell id ${prob ? 'bad' : ''}" data-k="idNo" value="${esc(r.idNo)}" inputmode="numeric" maxlength="10" placeholder="10 أرقام" title="${esc(prob)}"><span class="id-hint">${esc(prob)}</span></td>
    <td><input class="cell" data-k="job" value="${esc(r.job)}" placeholder="الوظيفة / التخصص"></td>
    <td class="st">${radio('licensed', 'lic', 'حاصل على الرخصة')}</td>
    <td class="st">${radio('registered', 'reg', 'مسجل حالياً')}</td>
    <td class="st">${radio('not', 'not', 'لم يسجل بعد')}</td>
    <td><input class="cell" data-k="date" value="${esc(r.date)}" placeholder="مثال: 15/06/1449" style="text-align:center"></td>
    <td class="notes"><input class="cell" data-k="notes" value="${esc(r.notes)}" placeholder="${r.status === 'not' ? 'يُرجى توضيح السبب' : 'ملاحظات'}"></td>
    <td class="act"><button class="icon-btn" type="button" data-del title="حذف الصف" aria-label="حذف الصف ${i + 1}"><svg class="icon" viewBox="0 0 24 24"><path d="M3 6h18"/><path d="M19 6v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6"/><path d="M8 6V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2"/><path d="M10 11v6"/><path d="M14 11v6"/></svg></button></td>
  </tr>`;
}
function renderTable() {
  const html = state.rows.map((r, i) => (matches(r) ? rowHTML(r, i) : '')).join('');
  $('#tbody').innerHTML = html;
  $('#empty').hidden = !!html;
  updateStats();
}
const rowOf = el => state.rows.find(r => r.id === el.closest('tr')?.dataset.id);
function refreshRowState(tr, r) {
  tr.classList.toggle('need-note', r.status === 'not' && !(r.notes || '').trim());
  tr.querySelector('[data-k="notes"]').placeholder = r.status === 'not' ? 'يُرجى توضيح السبب' : 'ملاحظات';
}
function refreshIdHints() {
  document.querySelectorAll('#tbody tr').forEach(tr => {
    const r = rowOf(tr); if (!r) return;
    const p = idProblem(r), inp = tr.querySelector('[data-k="idNo"]');
    inp.classList.toggle('bad', !!p); inp.title = p; tr.querySelector('.id-hint').textContent = p;
  });
}

$('#tbody').addEventListener('input', e => {
  const el = e.target; const k = el.dataset.k; if (!k) return;
  const r = rowOf(el); if (!r) return;
  if (k === 'idNo') {
    const clean = toLatinDigits(el.value).replace(/\D/g, '').slice(0, 10);
    if (clean !== el.value) el.value = clean;
    r.idNo = clean; refreshIdHints();
  } else r[k] = el.value;
  refreshRowState(el.closest('tr'), r); updateStats(); markRow(r);
});
// اختيار حصري لكل صف مع إمكانية إلغاء التحديد بالنقر مرة أخرى
$('#tbody').addEventListener('click', e => {
  const del = e.target.closest('[data-del]');
  if (del) {
    const r = rowOf(del); state.rows = state.rows.filter(x => x !== r);
    renderTable(); markDeleted([r.id]); toast('تم حذف الصف'); return;
  }
  const inp = e.target.closest('input[type=radio]'); if (!inp) return;
  const r = rowOf(inp);
  if (r.status === inp.value) { inp.checked = false; r.status = ''; } else r.status = inp.value;
  const tr = inp.closest('tr');
  if (filter !== 'all' && r.status !== filter) renderTable(); else { refreshRowState(tr, r); updateStats(); }
  if (r.status === 'not' && !(r.notes || '').trim()) tr.querySelector('[data-k="notes"]')?.focus();
  markRow(r);
});

$('#btnAdd').addEventListener('click', () => {
  const nr = blankRow(nextOrd()); state.rows.push(nr); filter = 'all'; query = ''; $('#q').value = ''; syncChips(); renderTable(); markRow(nr);
  const last = $('#tbody tr:last-child [data-k="name"]'); last?.focus(); last?.scrollIntoView({ block: 'center', behavior: 'smooth' });
});
$('#btnAdd15').addEventListener('click', () => {
  for (let i = 0; i < 15; i++) { const nr = blankRow(nextOrd()); state.rows.push(nr); nr.updatedAt = Date.now(); state.sync.dirty.push(nr.id); }
  filter = 'all'; query = ''; $('#q').value = ''; syncChips(); renderTable(); save(); scheduleSync(); toast('تمت إضافة 15 صفاً');
});
$('#btnTrim').addEventListener('click', () => {
  const before = state.rows.length; const gone = state.rows.filter(r => !rowIsFilled(r)).map(r => r.id);
  state.rows = state.rows.filter(rowIsFilled);
  renderTable(); markDeleted(gone); toast(before - state.rows.length ? `تم حذف ${before - state.rows.length} صف فارغ` : 'لا توجد صفوف فارغة');
});

/* ---------- البحث والتصفية ---------- */
$('#q').addEventListener('input', e => { query = e.target.value; renderTable(); });
function syncChips() { document.querySelectorAll('#chips .chip').forEach(c => c.classList.toggle('on', c.dataset.f === filter)); }
$('#chips').addEventListener('click', e => { const c = e.target.closest('.chip'); if (!c) return; filter = c.dataset.f; syncChips(); renderTable(); });

/* ---------- الحقول المرتبطة ---------- */
function fillBound() {
  document.querySelectorAll('[data-bind]').forEach(el => { el.value = getPath(state, el.dataset.bind) ?? ''; });
  document.querySelectorAll('[data-opt]').forEach(el => {
    const v = state.opts[el.dataset.opt];
    if (el.type === 'radio') el.checked = el.value === v; else if (el.type === 'checkbox') el.checked = !!v; else el.value = v;
  });
  syncPrincipal();
}
function syncPrincipal() {
  $('#sigPrincipal').value = effectivePrincipalSig();
  $('#linkedTag').hidden = !state.principalLinked; $('#btnRelink').hidden = state.principalLinked;
}
document.addEventListener('input', e => {
  const el = e.target;
  if (el.dataset.bind) {
    let v = el.value;
    if (el.dataset.bind.startsWith('school.hijri')) { v = toLatinDigits(v).replace(/\D/g, ''); if (v !== el.value) el.value = v; }
    setPath(state, el.dataset.bind, v);
    if (el.dataset.bind === 'school.principal' && state.principalLinked) syncPrincipal();
    markSchool();
  } else if (el.id === 'sigPrincipal') {
    state.principalLinked = false; state.signatures.principal = el.value;
    $('#linkedTag').hidden = true; $('#btnRelink').hidden = false; markSchool();
  }
});
document.addEventListener('change', e => {
  const el = e.target; const k = el.dataset.opt; if (!k) return;
  state.opts[k] = el.type === 'checkbox' ? el.checked : el.value; save();
});
$('#btnRelink').addEventListener('click', () => { state.principalLinked = true; syncPrincipal(); markSchool(); });
$('#btnToday').addEventListener('click', () => { state.school.hijri = todayHijri(); fillBound(); markSchool(); });

/* ---------- مسح البيانات ---------- */
const modal = $('#modal');
$('#btnReset').addEventListener('click', () => { modal.classList.add('show'); $('#mCancel').focus(); });
$('#mCancel').addEventListener('click', () => modal.classList.remove('show'));
modal.addEventListener('click', e => { if (e.target === modal) modal.classList.remove('show'); });
document.addEventListener('keydown', e => { if (e.key === 'Escape') { modal.classList.remove('show'); $('#pinModal').classList.remove('show'); } });
$('#mOk').addEventListener('click', () => {
  const oldIds = state.rows.map(r => r.id).concat(state.sync.deleted), oldOpts = state.opts;
  localStorage.removeItem(KEY); state = freshState(); state.opts = oldOpts; filter = 'all'; query = ''; $('#q').value = '';
  if (CLOUD) { state.sync.deleted = oldIds; state.rows.forEach(r => { r.updatedAt = Date.now(); state.sync.dirty.push(r.id); }); state.schoolUpdatedAt = Date.now(); state.sync.school = true; }
  syncChips(); fillBound(); renderTable(); modal.classList.remove('show'); save(); scheduleSync(); toast('تم بدء نموذج جديد');
});

/* ---------- تصدير Word ---------- */
function exportState() { return { ...state, signatures: { ...state.signatures, principal: effectivePrincipalSig() } }; }
$('#btnWord').addEventListener('click', async () => {
  const b = $('#btnWord'); b.disabled = true;
  try {
    const blob = await Packer.toBlob(buildDocument(exportState(), state.opts));
    saveAs(blob, docxFileName(state));
    toast('تم إنشاء ملف Word بنجاح');
  } catch (err) { console.error(err); toast('تعذّر إنشاء ملف Word'); }
  finally { b.disabled = false; }
});

/* ---------- قالب الطباعة / PDF ---------- */
function buildPrint() {
  const st = exportState(), s = st.school, k = computeStats(st.rows), rows = exportRows(st.rows, st.opts);
  const dots = '..........................................';
  $('#print-root').innerHTML = `
  <div class="p-head"><h1>كشف حصر حالة الرخصة المهنية لمنسوبي الهيئة التعليمية والإدارية</h1><p>مرفق لتعميم المدير التنفيذي بشأن متابعة التسجيل والحصول على الرخصة المهنية</p></div>
  <table class="p-t"><tr><td class="lb">اسم المدرسة:</td><td>${esc(s.name)}</td><td class="lb">المرحلة التعليمية:</td><td>${esc(s.stage)}</td></tr>
  <tr><td class="lb">اسم مدير المدرسة:</td><td>${esc(s.principal)}</td><td class="lb">تاريخ رفع البيان:</td><td>${esc(hijriText(s.hijri))}</td></tr></table>
  <table class="p-t p-k"><tr><th>إجمالي عدد المنسوبين</th><th>عدد الحاصلين على الرخصة</th><th>عدد المسجلين حالياً</th><th>عدد من لم يسجلوا بعد</th><th>نسبة الإنجاز (حاصل + مسجل)</th></tr>
  <tr><td>${k.total}</td><td>${k.licensed}</td><td>${k.registered}</td><td>${k.not}</td><td class="g">${k.pct}%</td></tr></table>
  <div class="p-note"><b>ملاحظة:</b> يُرجى وضع علامة (✓) في الخانة المناسبة لحالة الرخصة المهنية لكل موظف، مع توضيح سبب عدم التسجيل لمن لم يسجل بعد.</div>
  <table class="p-t p-m"><colgroup><col style="width:4%"><col style="width:21.4%"><col style="width:11.8%"><col style="width:14%"><col style="width:8.1%"><col style="width:8.1%"><col style="width:8.1%"><col style="width:11.1%"><col style="width:13.4%"></colgroup>
  <thead><tr><th>م</th><th>الاسم الرباعي</th><th>رقم الهوية / الإقامة</th><th>الوظيفة / التخصص</th><th>حاصل على الرخصة</th><th>مسجل حالياً</th><th>لم يسجل بعد</th><th>تاريخ الانتهاء / موعد الاختبار</th><th>سبب عدم التسجيل / ملاحظات</th></tr></thead>
  <tbody>${rows.map((r, i) => `<tr><td class="c">${i + 1}</td><td>${esc(r.name)}</td><td class="ltr">${esc(r.idNo)}</td><td>${esc(r.job)}</td>
    <td class="chk">${r.status === 'licensed' ? '✓' : ''}</td><td class="chk">${r.status === 'registered' ? '✓' : ''}</td><td class="chk">${r.status === 'not' ? '✓' : ''}</td>
    <td class="c">${esc(r.date)}</td><td>${esc(r.notes)}</td></tr>`).join('')}</tbody></table>
  <div class="p-sig">
    <div><h4>إعداد ومراجعة وكيل المدرسة</h4><p class="ln"><b>الاسم:</b> ${esc(st.signatures.vice) || dots}</p><p class="ln"><b>التوقيع:</b> ${dots}</p></div>
    <div class="stamp">الختم الرسمي</div>
    <div><h4>اعتماد مدير المدرسة</h4><p class="ln"><b>الاسم:</b> ${esc(st.signatures.principal) || dots}</p><p class="ln"><b>التوقيع:</b> ${dots}</p></div>
  </div>`;
}
window.addEventListener('beforeprint', buildPrint);
$('#btnPdf').addEventListener('click', async () => {
  buildPrint();
  try { await document.fonts.ready; } catch { /* المتصفح لا يدعم fonts API */ }
  const old = document.title;
  document.title = docxFileName(state).replace(/\.docx$/, ''); // اسم ملف PDF المقترح
  window.print();
  setTimeout(() => { document.title = old; }, 1000);
});

/* ---------- المزامنة مع Google Sheets ---------- */
let accessKey = localStorage.getItem(KEY_STORE) || sessionStorage.getItem(KEY_STORE) || '';
let pushing = false, pushAgain = false, pushTimer, pullTimer, lastRemoteSig = '', online = true;
const hasPending = () => state.sync.dirty.length > 0 || state.sync.deleted.length > 0 || state.sync.school;
const ERR = {
  bad_key: 'رمز الدخول غير صحيح', not_configured: 'لم يُضبط رمز الدخول في سكربت الجدول بعد',
  run_setup: 'يجب تشغيل الدالة setup في سكربت الجدول مرة واحدة', network: 'تعذّر الاتصال بالخادم، تحقق من الإنترنت',
  bad_login: 'رقم الهوية غير موجود في كشف المدرسة، راجع إدارة المدرسة', locked: 'أُوقف الدخول مؤقتاً بعد محاولات خاطئة متعددة، حاول بعد 15 دقيقة',
};
function setSync(kind, text) {
  const dot = $('#saveState .dot');
  dot.style.background = { ok: '#34D399', busy: '#FBBF24', off: '#F87171' }[kind] || '#34D399';
  $('#saveText').textContent = text;
}
async function api(body) {
  let res;
  try {
    res = await fetch(API_URL, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ ...body, key: accessKey }), redirect: 'follow' });
  } catch { const e = new Error('network'); e.code = 'network'; throw e; }
  let j; try { j = await res.json(); } catch { const e = new Error('network'); e.code = 'network'; throw e; }
  if (!j.ok) { const e = new Error(j.error); e.code = j.error; throw e; }
  return j;
}
function schoolPayload() {
  const s = state.school;
  return { name: s.name, stage: s.stage, principal: s.principal, day: s.hijri.day, month: s.hijri.month, year: s.hijri.year,
    vice: state.signatures.vice, sigPrincipal: state.signatures.principal, principalLinked: state.principalLinked ? '1' : '0', updatedAt: state.schoolUpdatedAt };
}
function scheduleSync() {
  if (!CLOUD || !accessKey) return;
  setSync('busy', 'بانتظار الحفظ...');
  clearTimeout(pushTimer); pushTimer = setTimeout(push, 1200);
}
async function push() {
  if (!CLOUD || !accessKey) return;
  if (pushing) { pushAgain = true; return; }
  const sy = state.sync;
  if (!hasPending()) { setSync('ok', 'متزامن مع Google Sheets'); return; }
  pushing = true; setSync('busy', 'جارٍ الحفظ في الجدول...');
  const sent = {
    rows: sy.dirty.map(id => state.rows.find(r => r.id === id)).filter(Boolean).map(r => ({ ...r })),
    deleted: sy.deleted.slice(),
    school: sy.school ? schoolPayload() : null,
  };
  try {
    await api({ action: 'save', ...sent });
    sy.dirty = sy.dirty.filter(id => { const r = state.rows.find(x => x.id === id), o = sent.rows.find(x => x.id === id); return r && (!o || r.updatedAt !== o.updatedAt); });
    sy.deleted = sy.deleted.filter(id => !sent.deleted.includes(id));
    if (sent.school && state.schoolUpdatedAt === sent.school.updatedAt) sy.school = false;
    persistLocal(); online = true;
    setSync(hasPending() ? 'busy' : 'ok', hasPending() ? 'جارٍ الحفظ في الجدول...' : 'متزامن مع Google Sheets');
  } catch (e) { onApiError(e); clearTimeout(pushTimer); pushTimer = setTimeout(push, 10000); }
  finally {
    pushing = false;
    if (pushAgain || (online && hasPending())) { pushAgain = false; clearTimeout(pushTimer); pushTimer = setTimeout(push, 400); }
  }
}
function onApiError(e) {
  if (e.code === 'bad_key' || e.code === 'not_configured') { forgetKey(); showLock(ERR[e.code]); return; }
  online = false;
  setSync('off', e.code === 'network' ? 'غير متصل — ستُحفظ التغييرات عند عودة الاتصال' : (ERR[e.code] || 'خطأ في الخادم: ' + e.code));
}
async function pull(force) {
  if (!CLOUD || !accessKey || pushing || hasPending()) return;
  if (!force && document.hidden) return;
  try {
    const j = await api({ action: 'load' });
    online = true;
    if (!hasPending() && !pushing) applyRemote(j.data || {});
    if (!hasPending()) setSync('ok', 'متزامن مع Google Sheets');
  } catch (e) { onApiError(e); }
}
function applyRemote(d) {
  const sig = JSON.stringify(d);
  if (sig === lastRemoteSig) return;
  const first = !lastRemoteSig; lastRemoteSig = sig;
  const s = d.school || {}, rows = Array.isArray(d.rows) ? d.rows : [];
  const remoteEmpty = !rows.length && !Number(s.updatedAt);
  if (first && remoteEmpty) {
    // جدول فارغ: نرفع بيانات هذا الجهاز (أو 15 صفاً فارغاً) كبداية
    state.rows.forEach(r => { r.updatedAt = r.updatedAt || Date.now(); if (!state.sync.dirty.includes(r.id)) state.sync.dirty.push(r.id); });
    state.schoolUpdatedAt = state.schoolUpdatedAt || Date.now(); state.sync.school = true;
    persistLocal(); scheduleSync(); return;
  }
  if (Number(s.updatedAt) >= (state.schoolUpdatedAt || 0)) {
    Object.assign(state.school, { name: s.name || '', stage: s.stage || '', principal: s.principal || '' });
    state.school.hijri = { day: s.day || '', month: s.month || '', year: s.year || '1448' };
    state.signatures = { vice: s.vice || '', principal: s.sigPrincipal || '' };
    state.principalLinked = s.principalLinked !== '0';
    state.schoolUpdatedAt = Number(s.updatedAt) || 0;
  }
  state.rows = rows.map(r => ({ id: r.id, ord: r.ord, name: r.name, idNo: r.idNo, job: r.job, status: r.status, date: r.date, notes: r.notes, updatedAt: r.updatedAt, pin: r.pin || '' }));
  persistLocal();
  // إعادة الرسم مع الإبقاء على موضع المؤشر
  const a = document.activeElement, tr = a?.closest?.('tr'), k = a?.dataset?.k, rid = tr?.dataset?.id, pos = a?.selectionStart;
  fillBound(); renderTable();
  if (rid && k) { const el = document.querySelector(`#tbody tr[data-id="${rid}"] [data-k="${k}"]`); if (el) { el.focus(); try { el.setSelectionRange(pos, pos); } catch { /* */ } } }
}
function forgetKey() { accessKey = ''; localStorage.removeItem(KEY_STORE); sessionStorage.removeItem(KEY_STORE); }
function showLock(msg) {
  $('#lock').classList.add('show'); $('#lockErr').textContent = msg || ''; setTimeout(() => $('#lockKey').focus(), 50);
}
async function unlock(key, remember) {
  accessKey = key; $('#lockBtn').disabled = true; $('#lockErr').textContent = '';
  try {
    const j = await api({ action: 'load' });
    (remember ? localStorage : sessionStorage).setItem(KEY_STORE, key);
    $('#lock').classList.remove('show');
    if (hasPending()) { await push(); lastRemoteSig = ''; await pull(true); } else applyRemote(j.data || {});
    if (!hasPending()) setSync('ok', 'متزامن مع Google Sheets');
    startPolling();
  } catch (e) {
    if (e.code === 'bad_key' || e.code === 'not_configured') { forgetKey(); showLock(ERR[e.code]); }
    else { $('#lockErr').textContent = ERR[e.code] || ('خطأ: ' + e.code); accessKey = ''; }
  } finally { $('#lockBtn').disabled = false; }
}
function startPolling() {
  clearInterval(pullTimer); pullTimer = setInterval(() => pull(false), 20000);
}
document.addEventListener('visibilitychange', () => { if (!document.hidden) pull(false); });
window.addEventListener('online', () => { if (CLOUD && accessKey) push(); });
let lockMode = 'teacher';
function setLockMode(m) {
  lockMode = m;
  document.querySelectorAll('#lockSeg button').forEach(b => b.classList.toggle('on', b.dataset.mode === m));
  $('#lockTid').hidden = m !== 'teacher';
  $('#lockKey').hidden = m === 'teacher';
  $('#lockKey').placeholder = 'رمز الإدارة';
  $('#lockHint').textContent = m === 'teacher'
    ? 'أدخل رقم هويتك (10 أرقام) لتعبئة بياناتك.'
    : 'دخول إدارة المدرسة: عرض جميع البيانات وتعديلها وتصديرها.';
  $('#lockErr').textContent = '';
}
$('#lockSeg').addEventListener('click', e => { const b = e.target.closest('button'); if (b) setLockMode(b.dataset.mode); });
$('#lockTid').addEventListener('input', e => { e.target.value = toLatinDigits(e.target.value).replace(/\D/g, '').slice(0, 10); });
$('#lockForm').addEventListener('submit', e => {
  e.preventDefault();
  const v = toLatinDigits($('#lockKey').value.trim());
  if (lockMode === 'admin') { if (v) unlock(v, $('#lockRemember').checked); return; }
  const tid = $('#lockTid').value.trim();
  if (tid.length !== 10) { $('#lockErr').textContent = 'أدخل رقم الهوية كاملاً (10 أرقام)'; return; }
  teacherLogin(tid, '', $('#lockRemember').checked);
});
$('#btnLogout').addEventListener('click', () => {
  forgetKey(); forgetTeacher(); clearInterval(pullTimer); $('#lockKey').value = ''; $('#lockTid').value = '';
  document.body.classList.remove('teacher'); showLock('');
});

/* ---------- واجهة المعلم ---------- */
const T_STORE = 'kashf-teacher';
let teacher = null; // { tid, pin }
let tSaveTimer;
function forgetTeacher() { teacher = null; localStorage.removeItem(T_STORE); sessionStorage.removeItem(T_STORE); }
async function tapi(action, extra = {}) { return api({ action, tid: teacher.tid, pin: teacher.pin, ...extra }); }
async function teacherLogin(tid, pin, remember) {
  teacher = { tid, pin }; $('#lockBtn').disabled = true; $('#lockErr').textContent = '';
  try {
    const j = await tapi('tlogin');
    (remember ? localStorage : sessionStorage).setItem(T_STORE, JSON.stringify(teacher));
    $('#lock').classList.remove('show'); document.body.classList.add('teacher');
    renderTeacher(j);
    setSync('ok', 'متصل — بياناتك فقط');
  } catch (e) {
    forgetTeacher(); showLock(ERR[e.code] || ('خطأ: ' + e.code));
  } finally { $('#lockBtn').disabled = false; }
}
function renderTeacher(j) {
  const me = j.me || {};
  $('#meName').textContent = me.name || '';
  $('#meAv').textContent = (me.name || 'م').trim().charAt(0);
  $('#meSub').textContent = [j.school?.name, 'رقم الهوية: ' + (me.idNo || '')].filter(Boolean).join(' — ');
  $('#meJob').value = me.job || ''; $('#meNotes').value = me.notes || '';
  calSet(me.date || '');
  document.querySelectorAll('input[name=meSt]').forEach(r => { r.checked = r.value === me.status; });
  refreshTeacherHint();
}
function teacherStatus() { return (document.querySelector('input[name=meSt]:checked') || {}).value || ''; }
function refreshTeacherHint() {
  const not = teacherStatus() === 'not';
  $('#meNotesF').classList.toggle('need', not && !$('#meNotes').value.trim());
  $('#meNotes').placeholder = not ? 'يُرجى توضيح سبب عدم التسجيل' : 'ملاحظات';
}
async function teacherSave() {
  clearTimeout(tSaveTimer);
  if (!teacher) return;
  $('#meSave').disabled = true; $('#meMsg').style.color = ''; $('#meMsg').textContent = 'جارٍ الحفظ...';
  try {
    const j = await tapi('tsave', { me: { job: $('#meJob').value, status: teacherStatus(), date: calValue, notes: $('#meNotes').value } });
    $('#meMsg').textContent = '✓ تم حفظ بياناتك في كشف المدرسة'; setSync('ok', 'تم الحفظ');
    if (!j.me) return;
  } catch (e) {
    if (e.code === 'bad_login' || e.code === 'locked') { forgetTeacher(); document.body.classList.remove('teacher'); showLock(ERR[e.code]); return; }
    $('#meMsg').style.color = 'var(--red)'; $('#meMsg').textContent = ERR[e.code] || 'تعذّر الحفظ، حاول مرة أخرى';
  } finally { $('#meSave').disabled = false; }
}
$('#meSave').addEventListener('click', teacherSave);

/* ---------- تقويم تاريخ الانتهاء (هجري / ميلادي) ---------- */
const H_MONTHS = ['محرم', 'صفر', 'ربيع الأول', 'ربيع الآخر', 'جمادى الأولى', 'جمادى الآخرة', 'رجب', 'شعبان', 'رمضان', 'شوال', 'ذو القعدة', 'ذو الحجة'];
const hFmt = new Intl.DateTimeFormat('en-u-ca-islamic-umalqura-nu-latn', { day: 'numeric', month: 'numeric', year: 'numeric', timeZone: 'UTC' });
const pad = n => String(n).padStart(2, '0');
function toHijri(date) { const p = hFmt.formatToParts(date), g = t => Number(p.find(x => x.type === t).value.replace(/\D/g, '')); return { d: g('day'), m: g('month'), y: g('year') }; }
function fromHijri(y, m, d) {
  // تقدير ثم بحث قريب للعثور على اليوم الميلادي المطابق
  const est = Date.UTC(622, 6, 19) + ((y - 1) * 354.36667 + (m - 1) * 29.5306 + (d - 1)) * 864e5;
  for (let k = 0; k <= 45; k++) for (const sgn of [1, -1]) {
    const dt = new Date(est + sgn * k * 864e5); const h = toHijri(dt);
    if (h.y === y && h.m === m && h.d === d) return new Date(Date.UTC(dt.getUTCFullYear(), dt.getUTCMonth(), dt.getUTCDate()));
  }
  return null;
}
const fmtBoth = g => { const h = toHijri(g); return `${pad(h.d)}/${pad(h.m)}/${h.y}هـ الموافق ${pad(g.getUTCDate())}/${pad(g.getUTCMonth() + 1)}/${g.getUTCFullYear()}م`; };
let calMode = 'h', calValue = '';
(function initCal() {
  const nowH = toHijri(new Date());
  $('#hD').innerHTML = '<option value="">اليوم</option>' + Array.from({ length: 30 }, (_, i) => `<option value="${i + 1}">${i + 1}</option>`).join('');
  $('#hM').innerHTML = '<option value="">الشهر</option>' + H_MONTHS.map((n, i) => `<option value="${i + 1}">${i + 1} - ${n}</option>`).join('');
  $('#hY').innerHTML = '<option value="">السنة</option>' + Array.from({ length: 16 }, (_, i) => nowH.y - 5 + i).map(y => `<option value="${y}">${y}هـ</option>`).join('');
})();
function setCalMode(m) {
  calMode = m;
  document.querySelectorAll('.cal-seg button').forEach(b => b.classList.toggle('on', b.dataset.cal === m));
  $('#calH').hidden = m !== 'h'; $('#calG').hidden = m !== 'g';
}
function calShow(g, err) {
  const out = $('#calOut'); out.parentElement.classList.toggle('err', !!err);
  if (err) { out.textContent = err; return; }
  calValue = g ? fmtBoth(g) : '';
  out.textContent = g ? calValue : 'لم يُحدَّد تاريخ';
}
function syncPickers(g) {
  if (!g) { $('#hD').value = $('#hM').value = $('#hY').value = ''; $('#gDate').value = ''; return; }
  const h = toHijri(g); $('#hD').value = h.d; $('#hM').value = h.m;
  if (![...$('#hY').options].some(o => o.value == h.y)) $('#hY').insertAdjacentHTML('beforeend', `<option value="${h.y}">${h.y}هـ</option>`);
  $('#hY').value = h.y;
  $('#gDate').value = `${g.getUTCFullYear()}-${pad(g.getUTCMonth() + 1)}-${pad(g.getUTCDate())}`;
}
function calSet(str) {
  calValue = str || '';
  const mg = /(\d{1,2})\/(\d{1,2})\/(\d{4})\s*م/.exec(str || ''), mh = /(\d{1,2})\/(\d{1,2})\/(\d{4})/.exec(str || '');
  let g = null;
  if (mg) g = new Date(Date.UTC(+mg[3], +mg[2] - 1, +mg[1]));
  else if (mh && +mh[3] > 1300 && +mh[3] < 1600) g = fromHijri(+mh[3], +mh[2], +mh[1]);
  else if (mh) g = new Date(Date.UTC(+mh[3], +mh[2] - 1, +mh[1]));
  syncPickers(g);
  const out = $('#calOut'); out.parentElement.classList.remove('err');
  out.textContent = g ? fmtBoth(g) : (str || 'لم يُحدَّد تاريخ');
  if (g) calValue = fmtBoth(g);
}
function calChanged() {
  let g = null;
  if (calMode === 'h') {
    const d = +$('#hD').value, m = +$('#hM').value, y = +$('#hY').value;
    if (!d || !m || !y) { calShow(null, 'أكمل اختيار اليوم والشهر والسنة'); return; }
    g = fromHijri(y, m, d);
    if (!g) { calShow(null, `اليوم ${d} غير موجود في شهر ${H_MONTHS[m - 1]} ${y}هـ`); return; }
  } else {
    const v = $('#gDate').value; if (!v) { calShow(null); return; }
    const [y, m, d] = v.split('-').map(Number); g = new Date(Date.UTC(y, m - 1, d));
  }
  syncPickers(g); calShow(g);
}
document.querySelector('.cal-seg').addEventListener('click', e => { const b = e.target.closest('button'); if (b) setCalMode(b.dataset.cal); });
['#hD', '#hM', '#hY', '#gDate'].forEach(sel => $(sel).addEventListener('change', calChanged));
$('#calClear').addEventListener('click', () => { calValue = ''; syncPickers(null); calShow(null); $('#teacherView').dispatchEvent(new Event('input', { bubbles: true })); });
$('#teacherView').addEventListener('input', () => { refreshTeacherHint(); $('#meMsg').style.color = ''; $('#meMsg').textContent = 'تغييرات غير محفوظة...'; clearTimeout(tSaveTimer); tSaveTimer = setTimeout(teacherSave, 2000); });
$('#teacherView').addEventListener('change', e => { if (e.target.name === 'meSt') { refreshTeacherHint(); if (teacherStatus() === 'not' && !$('#meNotes').value.trim()) $('#meNotes').focus(); } });

/* ---------- استيراد المعلمين من ملف نور ---------- */
const digits = v => toLatinDigits(String(v ?? '')).replace(/\D/g, '');
function parseNoor(buf) {
  const wb = XLSX.read(buf, { type: 'array' });
  const out = { school: '', teachers: [] };
  for (const name of wb.SheetNames) {
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, defval: '', raw: false });
    const norm = v => String(v).replace(/\s+/g, ' ').trim().replace('الإسم', 'الاسم');
    const h = rows.findIndex(r => r.some(c => norm(c) === 'الاسم') && r.some(c => norm(c).includes('رقم الهوية')));
    if (h < 0) continue;
    const head = rows[h].map(norm);
    const cName = head.indexOf('الاسم'), cId = head.findIndex(c => c.includes('رقم الهوية'));
    const cMob = head.findIndex(c => c === 'الجوال' || c.includes('جوال'));
    for (const r of rows.slice(0, h)) for (const c of r) {
      const t = norm(c); if (!out.school && /^(ابتدائية|متوسطة|ثانوية|مدرسة|مجمع|روضة|رياض)/.test(t)) out.school = t;
    }
    for (const r of rows.slice(h + 1)) {
      const nm = norm(r[cName] || ''), id = digits(r[cId]);
      if (!nm || id.length < 5) continue;
      const mob = cMob >= 0 ? digits(r[cMob]) : '';
      out.teachers.push({ name: nm, idNo: id, pin: mob.length >= 4 ? mob.slice(-4) : '' });
    }
  }
  return out;
}
function importTeachers(data) {
  let added = 0, updated = 0;
  for (const t of data.teachers) {
    let r = state.rows.find(x => x.idNo === t.idNo);
    if (r) {
      let ch = false;
      if (!r.name) { r.name = t.name; ch = true; }
      if (!r.pin && t.pin) { r.pin = t.pin; ch = true; }
      if (ch) { updated++; markRow(r); }
      continue;
    }
    r = state.rows.find(x => !rowIsFilled(x));
    if (!r) { r = blankRow(nextOrd()); state.rows.push(r); }
    Object.assign(r, { name: t.name, idNo: t.idNo, pin: t.pin });
    added++; markRow(r);
  }
  if (data.school && !state.school.name) { state.school.name = data.school; fillBound(); markSchool(); }
  renderTable();
  return { added, updated };
}
$('#btnImport').addEventListener('click', () => $('#importFile').click());
$('#importFile').addEventListener('change', async e => {
  const f = e.target.files[0]; e.target.value = ''; if (!f) return;
  try {
    const data = parseNoor(await f.arrayBuffer());
    if (!data.teachers.length) { toast('لم أجد أسماء معلمين في الملف (يلزم عمودا الاسم ورقم الهوية)'); return; }
    const { added, updated } = importTeachers(data);
    toast(`تمت إضافة ${added} معلماً${updated ? ` وتحديث ${updated}` : ''}`);
  } catch (err) { console.error(err); toast('تعذّرت قراءة الملف'); }
});

/* ---------- رموز دخول المعلمين ---------- */
function openPins() {
  $('#pinBody').innerHTML = state.rows.filter(r => (r.name || '').trim() && r.idNo).map((r, i) =>
    `<tr data-id="${r.id}"><td>${i + 1}</td><td>${esc(r.name)}</td><td style="direction:ltr;text-align:right">${esc(r.idNo)}</td><td><input class="inp" value="${esc(r.pin || '')}" maxlength="8" inputmode="numeric" aria-label="رمز ${esc(r.name)}"></td></tr>`).join('')
    || '<tr><td colspan="4" style="text-align:center;color:var(--muted)">لا يوجد معلمون بأسماء وأرقام هوية بعد</td></tr>';
  $('#pinModal').classList.add('show');
}
$('#btnPins').addEventListener('click', openPins);
$('#pinClose').addEventListener('click', () => $('#pinModal').classList.remove('show'));
$('#pinBody').addEventListener('input', e => {
  const tr = e.target.closest('tr'); const r = state.rows.find(x => x.id === tr?.dataset.id); if (!r) return;
  e.target.value = toLatinDigits(e.target.value).replace(/\D/g, ''); r.pin = e.target.value; markRow(r);
});

/* ---------- التشغيل ---------- */
fillBound();
renderTable();
if (CLOUD) {
  $('#btnLogout').hidden = false;
  $('#mText').textContent = 'سيتم حذف جميع بيانات المدرسة والمنسوبين من الجدول المشترك (Google Sheets) لجميع المستخدمين، ولا يمكن التراجع عن ذلك.';
  $('#saveHint').textContent = 'تُحفظ البيانات تلقائياً في جدول Google Sheets وتظهر على أي جهاز.';
  
  setSync('busy', 'جارٍ الاتصال...');
  let savedT = null; try { savedT = JSON.parse(localStorage.getItem(T_STORE) || sessionStorage.getItem(T_STORE) || 'null'); } catch { /* */ }
  if (savedT?.tid) { setLockMode('teacher'); teacherLogin(savedT.tid, savedT.pin, !!localStorage.getItem(T_STORE)); }
  else if (accessKey) { setLockMode('admin'); unlock(accessKey, !!localStorage.getItem(KEY_STORE)); }
  else { setLockMode('teacher'); showLock(''); }
} else save();
