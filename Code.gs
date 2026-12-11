/**
 * قسمة ⚡ — الخلفية (Google Apps Script)
 * 1) أنشئ Google Sheet جديداً ← Extensions ← Apps Script ← الصق هذا الملف.
 * 2) شغّل الدالة setup مرة واحدة (تنشئ الأوراق والعناوين).
 * 3) Deploy ← New deployment ← Web app ← Execute as: Me ← Who has access: Anyone.
 * 4) انسخ رابط /exec والصقه في إعدادات التطبيق.
 */

const SH = {
  CONFIG: 'الإعدادات',
  OPS: 'العمليات',
  DETAILS: 'التفاصيل',
  READ: 'القراءات'
};

const HEADERS = {
  [SH.CONFIG]: ['المفتاح', 'القيمة'],
  [SH.OPS]: ['المعرف', 'التاريخ', 'الفترة', 'مجموع الفواتير', 'المصاريف الإضافية', 'المجموع المطلوب', 'المجموع المقرب', 'البيانات (JSON)'],
  [SH.DETAILS]: ['المعرف', 'التاريخ', 'الفترة', 'الاسم', 'الاستهلاك kWh', 'مبلغ الاستهلاك', 'حصة المضخات', 'المصاريف الإضافية', 'المجموع', 'المبلغ المقرب'],
  [SH.READ]: ['المعرف', 'التاريخ', 'الفترة', 'العداد العام', 'العداد', 'القراءة السابقة', 'القراءة الحالية', 'الاستهلاك kWh', 'المبلغ']
};

function setup() {
  const ss = SpreadsheetApp.getActive();
  Object.keys(HEADERS).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    sh.setRightToLeft(true);
    sh.getRange(1, 1, 1, HEADERS[name].length)
      .setValues([HEADERS[name]])
      .setFontWeight('bold')
      .setBackground('#15151B')
      .setFontColor('#F5B83D');
    sh.setFrozenRows(1);
  });
  const cfg = ss.getSheetByName(SH.CONFIG);
  if (!cfg.getRange('A2').getValue()) cfg.getRange('A2').setValue('config');
}

function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) || 'getState';
  try {
    if (action === 'getState') return out_({ ok: true, ...getState_() });
    if (action === 'ping') return out_({ ok: true, pong: true });
    return out_({ ok: false, error: 'unknown action' });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const b = JSON.parse(e.postData.contents);
    if (b.action === 'saveConfig') {
      saveConfig_(b.config);
      if (b.renames && b.renames.length) applyRenames_(b.renames);
    } else if (b.action === 'saveOperation') {
      saveOperation_(b.op);
      saveConfig_(b.config);
    } else if (b.action === 'deleteOperation') {
      deleteOperation_(b.id);
      if (b.config) saveConfig_(b.config);
    } else {
      return out_({ ok: false, error: 'unknown action' });
    }
    return out_({ ok: true });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function sheet_(name) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh) { setup(); return SpreadsheetApp.getActive().getSheetByName(name); }
  return sh;
}

function getState_() {
  const raw = sheet_(SH.CONFIG).getRange('B2').getValue();
  const config = raw ? JSON.parse(raw) : null;
  const sh = sheet_(SH.OPS);
  const n = sh.getLastRow() - 1;
  const ops = [];
  if (n > 0) {
    sh.getRange(2, 8, n, 1).getValues().forEach(r => {
      if (r[0]) { try { ops.push(JSON.parse(r[0])); } catch (x) {} }
    });
  }
  return { config, ops };
}

function saveConfig_(config) {
  const sh = sheet_(SH.CONFIG);
  sh.getRange('A2').setValue('config');
  sh.getRange('B2').setValue(JSON.stringify(config));
}

function saveOperation_(op) {
  const rows = op.rows || { details: [], readings: [] };
  const clean = Object.assign({}, op);
  delete clean.rows;
  const r = op.result;
  sheet_(SH.OPS).appendRow([
    op.id, op.date, op.period,
    round2_(r.billsTotal), round2_(r.extrasTotal), round2_(r.sumExact), round2_(r.sumRounded),
    JSON.stringify(clean)
  ]);
  appendRows_(SH.DETAILS, rows.details);
  appendRows_(SH.READ, rows.readings);
}

function appendRows_(name, rows) {
  if (!rows || !rows.length) return;
  const sh = sheet_(name);
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
}

// تحديث الأسماء المكتوبة في أوراق التفاصيل والقراءات عند تغييرها من الإعدادات
function applyRenames_(renames) {
  const targets = [[SH.DETAILS, 4, 1], [SH.READ, 4, 2]]; // [الورقة، أول عمود، عدد الأعمدة]
  targets.forEach(([name, col, n]) => {
    const sh = sheet_(name);
    const rows = sh.getLastRow() - 1;
    if (rows <= 0) return;
    const range = sh.getRange(2, col, rows, n);
    renames.forEach(([from, to]) => {
      if (from && to && from !== to) range.createTextFinder(from).matchEntireCell(true).replaceAllWith(to);
    });
  });
}

function deleteOperation_(id) {
  [SH.OPS, SH.DETAILS, SH.READ].forEach(name => {
    const sh = sheet_(name);
    const n = sh.getLastRow() - 1;
    if (n <= 0) return;
    const ids = sh.getRange(2, 1, n, 1).getValues();
    for (let i = ids.length - 1; i >= 0; i--) {
      if (String(ids[i][0]) === String(id)) sh.deleteRow(i + 2);
    }
  });
}

function round2_(x) { return Math.round((Number(x) || 0) * 100) / 100; }

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
