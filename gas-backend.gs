/**
 * ============================================================
 *  بک‌اند ثبت‌نام رویداد ملی تیمچه — Google Apps Script
 *  داده‌ها در یک Google Sheet ذخیره می‌شود؛ بدون هزینه، بدون سرور.
 *
 *  ═══ راهنمای راه‌اندازی (۵ دقیقه) ═══
 *  ۱) در گوگل‌درایو یک Google Sheet جدید بسازید (مثلاً «ثبت‌نام تیمچه»).
 *  ۲) از منوی گسترش‌ها (Extensions) → Apps Script را باز کنید.
 *  ۳) کل محتوای این فایل را در ادیتور کپی کنید و ذخیره کنید.
 *  ۴) مقدار ADMIN_KEY را به یک عبارت مخفی و اختصاصی تغییر دهید.
 *     (باید دقیقاً با «کلید مدیریتی» در پنل مدیریت → سازنده فرم یکی باشد)
 *  ۵) تابع setup را یک‌بار اجرا کنید (Run ▶) تا ستون‌های صفحه ساخته شود.
 *  ۶) Deploy → New deployment → Web app:
 *       Execute as: Me   |   Who has access: Anyone
 *     آدرس «/exec» را کپی کنید.
 *  ۷) در پنل مدیریت تیمچه → سازنده فرم → «اتصال داده»:
 *       حالت = gas  |  آدرس Web App = آدرس کپی‌شده  |  کلید = ADMIN_KEY
 *     «ذخیره فرم» و سپس «تست اتصال» را بزنید.
 *  ۸) برای انتشار برای همه: «دریافت JSON فرم» → جایگزینی
 *     assets/form-config.json در ریپو گیت‌هاب.
 *
 *  نکته امنیتی: هرکسی که آدرس /exec را داشته باشد می‌تواند ثبت‌نام
 *  بفرستد (این طبیعی فرم عمومی است)؛ اما خواندن لیست کامل و تغییر
 *  وضعیت‌ها فقط با ADMIN_KEY ممکن است. برای امنیت بیشتر، نسخه
 *  تولیدی با بک‌اند اختصاصی مستند در پنل مدیریت را مستقر کنید.
 * ============================================================
 */

const ADMIN_KEY = 'TIMCHEH-CHANGE-ME-1405';

/* ---------- ابزار صفحه (Sheet) ---------- */
function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('registrations');
  if (!sh) { setup(); sh = ss.getSheetByName('registrations'); }
  return sh;
}

/** یک‌بار اجرا کنید: ساخت ستون‌ها */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('registrations');
  if (!sh) sh = ss.insertSheet('registrations');
  if (sh.getLastRow() === 0) {
    sh.appendRow(['ts', 'code', 'status', 'adminNote', 'fname', 'lname', 'nid', 'mobile', 'province', 'city', 'dataJSON']);
    sh.setFrozenRows(1);
    sh.getColumn(1).setNumberFormat('@');
  }
}

function lock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function rowToRec_(row) {
  let data = {};
  try { data = JSON.parse(row[10] || '{}'); } catch (e) { data = {}; }
  return {
    ts: Number(row[0]) || 0,
    code: row[1], status: row[2] || 'pending', adminNote: row[3] || '',
    fname: row[4] || '', lname: row[5] || '', nid: row[6] || '',
    mobile: row[7] || '', province: row[8] || '', city: row[9] || '',
    data: data, demo: false
  };
}

/* ---------- ثبت‌نام (عمومی) ---------- */
function doPost(e) {
  let body = {};
  try { body = JSON.parse(e.postData.contents || '{}'); } catch (err) { return out_({ ok: false, error: 'bad-json' }); }

  if (body.action === 'register') return register_(body.record || {});
  if (body.action === 'status') return setStatus_(body);
  return out_({ ok: false, error: 'unknown-action' });
}

function register_(rec) {
  return lock_(function () {
    const sh = sheet_();
    const codes = sh.getLastRow() > 0 ? sh.getRange(2, 2, sh.getLastRow() - 1, 1).getValues().flat() : [];
    const nids  = sh.getLastRow() > 0 ? sh.getRange(2, 7, sh.getLastRow() - 1, 1).getValues().flat() : [];
    // تولید کد رهگیری یکتا
    let code = rec.code;
    while (!code || codes.includes(code)) code = 'TMCH-' + jy_() + '-' + String(Math.floor(100000 + Math.random() * 900000));
    // جلوگیری از ثبت‌نام تکراری بر اساس کد ملی (فیلد nid در صورت وجود)
    if (rec.data && rec.data.nid && nids.includes(String(rec.data.nid))) {
      return out_({ ok: false, error: 'duplicate-nid' });
    }
    const d = rec.data || {};
    sh.appendRow([
      String(rec.ts || Date.now()), code, rec.status || 'pending', rec.adminNote || '',
      d.fname || '', d.lname || '', String(d.nid || ''), d.mobile || '',
      d.province || '', d.city || '', JSON.stringify(d)
    ]);
    return out_({ ok: true, code: code });
  });
}

/* ---------- تغییر وضعیت (نیازمند کلید) ---------- */
function setStatus_(body) {
  if (!body.key || body.key !== ADMIN_KEY) return out_({ ok: false, error: 'forbidden' });
  return lock_(function () {
    const sh = sheet_();
    const last = sh.getLastRow();
    if (last < 2) return out_({ ok: false, error: 'empty' });
    const codes = sh.getRange(2, 2, last - 1, 1).getValues().flat();
    const idx = codes.indexOf(body.code);
    if (idx < 0) return out_({ ok: false, error: 'not-found' });
    const row = idx + 2;
    if (body.status) sh.getRange(row, 3).setValue(body.status);
    if (body.adminNote !== undefined) sh.getRange(row, 4).setValue(body.adminNote || '');
    return out_({ ok: true });
  });
}

/* ---------- GET: ping / track (عمومی) / list (کلید) ---------- */
function doGet(e) {
  const p = e.parameter || {};
  if (p.action === 'ping') return out_({ ok: true, service: 'timcheh', time: Date.now() });

  if (p.action === 'track') {
    const sh = sheet_();
    const last = sh.getLastRow();
    if (last < 2) return out_({ ok: false });
    const codes = sh.getRange(2, 2, last - 1, 1).getValues().flat();
    const idx = codes.indexOf(String(p.code || '').toUpperCase());
    if (idx < 0) return out_({ ok: false });
    const r = rowToRec_(sh.getRange(idx + 2, 1, 1, 11).getValues()[0]);
    // پاسخ محدود — اطلاعات حساس (کد ملی/موبایل/سایر) در استعلام عمومی برگردانده نمی‌شود
    return out_({ ok: true, record: { code: r.code, fname: r.fname, lname: r.lname, status: r.status, adminNote: r.adminNote, ts: r.ts } });
  }

  if (p.action === 'list') {
    if (!p.key || p.key !== ADMIN_KEY) return out_({ ok: false, error: 'forbidden' });
    const sh = sheet_();
    const last = sh.getLastRow();
    if (last < 2) return out_({ ok: true, records: [] });
    const rows = sh.getRange(2, 1, last - 1, 11).getValues();
    return out_({ ok: true, records: rows.map(rowToRec_) });
  }
  return out_({ ok: false, error: 'unknown-action' });
}

function jy_() {
  // سال شمسی ساده برای پیشوند کد رهگیری
  const d = new Date();
  return 1405; // در صورت نیاز به‌روزرسانی کنید یا از کتابخانه تقویم استفاده کنید
}
