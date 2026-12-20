// بناء ملف Word (docx) حقيقي بتنسيق عربي RTL وصفحة A4 أفقية
import {
  Document, Paragraph, TextRun, Table, TableRow, TableCell,
  WidthType, AlignmentType, VerticalAlign, ShadingType, BorderStyle,
  PageOrientation, HeightRule, TableLayoutType,
} from 'docx';

export const STATUS = { licensed: 'حاصل على الرخصة', registered: 'مسجل حالياً', not: 'لم يسجل بعد' };

const C = {
  navy: '1B365D', blue: '2C5282', label: 'EBF3FA', zebra: 'F7FAFC',
  white: 'FFFFFF', text: '1E293B', muted: '64748B', border: 'CBD5E0', sub: 'DBEAFE', green: '047857',
};

// A4 أفقي بوحدة twip
const PAGE_W = 16838, PAGE_H = 11906, MARGIN = 737;
const CONTENT_W = PAGE_W - MARGIN * 2; // 15364

const thin = { style: BorderStyle.SINGLE, size: 4, color: C.border };
const BORDERS = { top: thin, bottom: thin, left: thin, right: thin, insideHorizontal: thin, insideVertical: thin };
const none = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };
const NO_BORDERS = { top: none, bottom: none, left: none, right: none, insideHorizontal: none, insideVertical: none };

function run(text, o = {}, font) {
  const f = o.font || font;
  return new TextRun({
    text: text ?? '',
    bold: !!o.bold,
    boldComplexScript: !!o.bold,
    size: o.size || 20,
    sizeComplexScript: o.size || 20,
    color: o.color || C.text,
    rightToLeft: o.rtl !== false,
    font: { ascii: f, hAnsi: f, cs: f, eastAsia: f },
  });
}

function para(children, o = {}) {
  return new Paragraph({
    bidirectional: true,
    alignment: o.align || AlignmentType.RIGHT,
    spacing: { before: o.before || 0, after: o.after || 0, line: o.line || 260 },
    keepNext: !!o.keepNext,
    children: Array.isArray(children) ? children : [children],
  });
}

function cell(children, o = {}) {
  return new TableCell({
    width: { size: o.width, type: WidthType.DXA },
    columnSpan: o.span,
    verticalAlign: VerticalAlign.CENTER,
    shading: o.fill ? { fill: o.fill, type: ShadingType.CLEAR, color: 'auto' } : undefined,
    margins: { top: o.pad ?? 60, bottom: o.pad ?? 60, left: 100, right: 100 },
    borders: o.borders,
    children: Array.isArray(children) ? children : [children],
  });
}

function table(widths, rows, o = {}) {
  return new Table({
    width: { size: widths.reduce((a, b) => a + b, 0), type: WidthType.DXA },
    columnWidths: widths,
    layout: TableLayoutType.FIXED,
    visuallyRightToLeft: true, // اتجاه الجدول من اليمين لليسار (bidiVisual)
    borders: o.borders || BORDERS,
    rows,
  });
}

const spacer = (pts = 120) => new Paragraph({ bidirectional: true, spacing: { before: 0, after: pts }, children: [] });

export function rowIsFilled(r) {
  return !!((r.name || '').trim() || (r.idNo || '').trim() || (r.job || '').trim() || r.status || (r.date || '').trim() || (r.notes || '').trim());
}

export function computeStats(rows) {
  const filled = rows.filter(rowIsFilled);
  const licensed = filled.filter(r => r.status === 'licensed').length;
  const registered = filled.filter(r => r.status === 'registered').length;
  const not = filled.filter(r => r.status === 'not').length;
  const total = filled.length;
  const pct = total ? Math.round(((licensed + registered) / total) * 100) : 0;
  return { total, licensed, registered, not, pct };
}

// اختيار الصفوف حسب إعدادات التصدير
export function exportRows(rows, opts = {}) {
  let out = opts.scope === 'filled' ? rows.filter(rowIsFilled) : rows.slice();
  if (opts.padTo15) while (out.length < 15) out.push({ name: '', idNo: '', job: '', status: '', date: '', notes: '' });
  return out;
}

export function hijriText(h) {
  const d = (h?.day || '').trim(), m = (h?.month || '').trim(), y = (h?.year || '').trim();
  if (!d && !m && !y) return '      /      / 1448 هـ';
  return `${d || '   '} / ${m || '   '} / ${y || '1448'} هـ`;
}

export function buildDocument(state, opts = {}) {
  const F = opts.font || 'Arial';
  const R = (t, o) => run(t, o, F);
  const CHECK_FONT = 'Segoe UI Symbol';
  const s = state.school || {};
  const stats = computeStats(state.rows || []);
  const rows = exportRows(state.rows || [], opts);

  // 1) الترويسة الرسمية
  const header = table([CONTENT_W], [
    new TableRow({ children: [cell([
      para(R('كشف حصر حالة الرخصة المهنية لمنسوبي الهيئة التعليمية والإدارية', { bold: true, size: 30, color: C.white }), { align: AlignmentType.CENTER, after: 60 }),
      para(R('مرفق لتعميم المدير التنفيذي بشأن متابعة التسجيل والحصول على الرخصة المهنية', { size: 20, color: C.sub }), { align: AlignmentType.CENTER }),
    ], { width: CONTENT_W, fill: C.navy, pad: 140 })] }),
  ], { borders: NO_BORDERS });

  // 2) بيانات المدرسة
  const lw = 2268, vw = 5414;
  const lbl = t => cell(para(R(t, { bold: true, color: C.navy, size: 21 })), { width: lw, fill: C.label });
  const val = t => cell(para(R(t || '', { size: 21 })), { width: vw });
  const school = table([lw, vw, lw, vw], [
    new TableRow({ height: { value: 440, rule: HeightRule.ATLEAST }, children: [lbl('اسم المدرسة:'), val(s.name), lbl('المرحلة التعليمية:'), val(s.stage)] }),
    new TableRow({ height: { value: 440, rule: HeightRule.ATLEAST }, children: [lbl('اسم مدير المدرسة:'), val(s.principal), lbl('تاريخ رفع البيان:'), val(hijriText(s.hijri))] }),
  ]);

  // 3) الإحصائيات
  const kw = CONTENT_W / 5;
  const kpiLabels = ['إجمالي عدد المنسوبين', 'عدد الحاصلين على الرخصة', 'عدد المسجلين حالياً', 'عدد من لم يسجلوا بعد', 'نسبة الإنجاز (حاصل + مسجل)'];
  const kpiVals = [stats.total, stats.licensed, stats.registered, stats.not, `${stats.pct}%`];
  const kpi = table(Array(5).fill(kw), [
    new TableRow({ children: kpiLabels.map(t => cell(para(R(t, { bold: true, color: C.white, size: 20 }), { align: AlignmentType.CENTER }), { width: kw, fill: C.blue })) }),
    new TableRow({ height: { value: 460, rule: HeightRule.ATLEAST }, children: kpiVals.map((v, i) => cell(para(R(String(v), { bold: true, size: 26, color: i === 4 ? C.green : C.navy }), { align: AlignmentType.CENTER }), { width: kw })) }),
  ]);

  // 4) الملاحظة التوجيهية
  const note = para([
    R('ملاحظة: ', { bold: true, color: C.navy, size: 19 }),
    R('يُرجى وضع علامة (✓) في الخانة المناسبة لحالة الرخصة المهنية لكل موظف، مع توضيح سبب عدم التسجيل لمن لم يسجل بعد.', { color: C.muted, size: 19 }),
  ], { after: 100 });

  // 5) الجدول الرئيسي
  const W = [624, 3288, 1814, 2154, 1247, 1247, 1247, 1701, 2042];
  const heads = ['م', 'الاسم الرباعي', 'رقم الهوية / الإقامة', 'الوظيفة / التخصص', STATUS.licensed, STATUS.registered, STATUS.not, 'تاريخ الانتهاء / موعد الاختبار', 'سبب عدم التسجيل / ملاحظات'];
  const headRow = new TableRow({
    tableHeader: true, // تكرار صف الرأس في كل صفحة
    cantSplit: true,
    children: heads.map((h, i) => cell(para(R(h, { bold: true, color: C.white, size: 19 }), { align: AlignmentType.CENTER }), { width: W[i], fill: C.navy, pad: 80 })),
  });
  const checkCell = (on, w, fill) => cell(para(on ? run('✓', { bold: true, size: 24, color: C.green, font: CHECK_FONT, rtl: false }) : R(''), { align: AlignmentType.CENTER }), { width: w, fill });
  const bodyRows = rows.map((r, i) => {
    const fill = i % 2 ? C.zebra : C.white;
    const txt = (t, w, align = AlignmentType.RIGHT) => cell(para(R(t || '', { size: 19 }), { align }), { width: w, fill });
    return new TableRow({
      cantSplit: true, // عدم انقسام الصف بين صفحتين
      height: { value: 400, rule: HeightRule.ATLEAST },
      children: [
        txt(String(i + 1), W[0], AlignmentType.CENTER),
        txt(r.name, W[1]),
        txt(r.idNo, W[2], AlignmentType.CENTER),
        txt(r.job, W[3]),
        checkCell(r.status === 'licensed', W[4], fill),
        checkCell(r.status === 'registered', W[5], fill),
        checkCell(r.status === 'not', W[6], fill),
        txt(r.date, W[7], AlignmentType.CENTER),
        txt(r.notes, W[8]),
      ],
    });
  });
  const main = table(W, [headRow, ...bodyRows]);

  // 6) التوقيعات
  const sw = [5102, 5160, 5102];
  const dots = '.............................................';
  const sigBlock = (title, name) => [
    para(R(title, { bold: true, color: C.navy, size: 21 }), { align: AlignmentType.CENTER, after: 160, keepNext: true }),
    para([R('الاسم: ', { bold: true, size: 20 }), R(name ? name : dots, { size: 20 })], { align: AlignmentType.CENTER, after: 200, keepNext: true }),
    para([R('التوقيع: ', { bold: true, size: 20 }), R(dots, { size: 20, color: C.muted })], { align: AlignmentType.CENTER }),
  ];
  const sig = table(sw, [new TableRow({ cantSplit: true, children: [
    cell(sigBlock('إعداد ومراجعة وكيل المدرسة', (state.signatures?.vice || '').trim()), { width: sw[0], borders: NO_BORDERS }),
    cell([para(R('الختم الرسمي', { color: C.muted, size: 19 }), { align: AlignmentType.CENTER })], { width: sw[1], borders: NO_BORDERS }),
    cell(sigBlock('اعتماد مدير المدرسة', (state.signatures?.principal || '').trim()), { width: sw[2], borders: NO_BORDERS }),
  ] })], { borders: NO_BORDERS });

  return new Document({
    creator: 'كشف حصر الرخصة المهنية',
    title: 'كشف حصر حالة الرخصة المهنية',
    styles: {
      default: {
        document: {
          run: { font: { ascii: F, hAnsi: F, cs: F, eastAsia: F }, size: 20, sizeComplexScript: 20, rightToLeft: true },
          paragraph: { bidirectional: true },
        },
      },
    },
    sections: [{
      properties: {
        page: {
          // مكتبة docx تقلب الأبعاد تلقائياً عند الاتجاه الأفقي
          size: { orientation: PageOrientation.LANDSCAPE, width: PAGE_H, height: PAGE_W },
          margin: { top: MARGIN, right: MARGIN, bottom: MARGIN, left: MARGIN },
        },
      },
      children: [header, spacer(140), school, spacer(140), kpi, spacer(100), note, main, spacer(360), sig],
    }],
  });
}

export function docxFileName(state) {
  const n = (state.school?.name || '').trim().replace(/[\\/:*?"<>|]+/g, '').replace(/\s+/g, '_');
  return `كشف_حصر_الرخصة_المهنية${n ? '_' + n : ''}.docx`;
}
