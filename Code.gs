// حط هذا الكود في Google Sheets: Extensions > Apps Script
const SHEET = 'الطلبات';

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.website) return reply(false); // سبام
    if (!d.id || !d.name || !d.phone || !d.wilaya || !d.service || !d.details) return reply(false);

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(SHEET) || ss.insertSheet(SHEET);
    if (sh.getLastRow() === 0) {
      sh.appendRow(['التاريخ', 'رقم الطلب', 'الاسم', 'الهاتف', 'الولاية', 'الخدمة', 'التفاصيل', 'الحالة']);
      sh.setFrozenRows(1);
    }
    // إذا الطلب تسجل من قبل ما نعاودوهش
    if (sh.getRange(1, 2, sh.getLastRow()).getValues().some(r => r[0] === d.id)) return reply(true);

    // الفاصلة العليا تخلي الصفر في الرقم وتمنع المعادلات
    const t = v => "'" + String(v).slice(0, 1500);
    sh.appendRow([new Date(), t(d.id), t(d.name), t(d.phone), t(d.wilaya), t(d.service), t(d.details), 'جديد']);

    try {
      MailApp.sendEmail(Session.getEffectiveUser().getEmail(), 'طلب جديد ' + d.id + ' - ' + d.service,
        'الاسم: ' + d.name + '\nالهاتف: ' + d.phone + '\nالولاية: ' + d.wilaya +
        '\nالخدمة: ' + d.service + '\nالتفاصيل: ' + d.details);
    } catch (mailError) { console.error(mailError); } // الطلب راه مسجل حتى إذا الإيميل ما تبعثش

    return reply(true);
  } finally {
    lock.releaseLock();
  }
}

function reply(ok) {
  return ContentService.createTextOutput(JSON.stringify({ ok: ok })).setMimeType(ContentService.MimeType.JSON);
}
