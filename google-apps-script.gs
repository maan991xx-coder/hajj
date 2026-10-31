/**
 * نموذج "سجل معنا للحج" - حملة المشرفون
 * يحفظ كل تسجيل من الموقع كصف جديد في ورقة "التسجيلات".
 * الصقه في: جوجل شيت > الإضافات (Extensions) > Apps Script
 */
const SHEET_NAME = 'التسجيلات';
const HEADERS = ['التاريخ والوقت', 'الاسم', 'رقم الهاتف', 'الحالة', 'ملاحظات', 'المصدر'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const p = (e && e.parameter) || {};
    if (p.website) return json({ ok: true }); // حماية من الروبوتات

    const name = String(p.name || '').trim().slice(0, 80);
    const phone = String(p.phone || '').replace(/[^\d+]/g, '').slice(0, 16);
    if (name.length < 3 || phone.replace(/\D/g, '').length < 8) {
      return json({ ok: false, error: 'invalid' });
    }

    const sheet = getSheet();
    sheet.appendRow([new Date(), name, "'" + phone, 'جديد - لم يتم الاتصال', '', String(p.source || '')]);
    return json({ ok: true });
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return json({ ok: true, message: 'نموذج المشرفون يعمل' });
}

function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold').setBackground('#B8893A').setFontColor('#FFFFFF');
    sheet.setFrozenRows(1);
    sheet.setRightToLeft(true);
  }
  return sheet;
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/** شغّل هذه الدالة مرة وحدة من المحرر للتجربة: تضيف صف تجريبي */
function testRow() {
  doPost({ parameter: { name: 'تجربة المشرفون', phone: '+96890000000', source: 'test' } });
}
