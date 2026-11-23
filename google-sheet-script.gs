// ===== سكربت جدول المغسلة (Google Apps Script) =====
// 1) غيّر الرمز السري هنا، وضع نفس الرمز في إعدادات التطبيق.
const TOKEN = 'غيّر-هذا-الرمز-123456';

const HEAD = ['id', 'التاريخ', 'النوع', 'المبلغ (ر.ع)', 'حالة الدفع', 'رقم اللوحة', 'الهاتف', 'ملاحظات', 'وقت التسجيل'];
const PAY = { cash: 'كاش', card: 'فيزا', transfer: 'تحويل مؤكد', due: 'لم يدفع', claimed: 'قال إنه حوّل (غير مؤكد)', family: '—' };

function doGet() { return out({ ok: true, msg: 'سكربت المغسلة يعمل' }); }

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.token !== TOKEN) return out({ ok: false, error: 'الرمز السري غير صحيح' });
    lock.waitLock(25000);
    (d.upserts || []).forEach(upsert);
    (d.deletes || []).forEach(removeRow);
    return out({ ok: true });
  } catch (err) {
    return out({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function monthSheet(date) {
  const name = String(date).slice(0, 7); // 2026-11
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (sh) return sh;
  sh = ss.insertSheet(name);
  sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold').setBackground('#d9e8f5');
  sh.setFrozenRows(1);
  sh.setRightToLeft(true);
  sh.getRange('A:A').setNumberFormat('@');
  sh.getRange('F:G').setNumberFormat('@');
  const L = [
    ['إجمالي الشهر المحصّل فعلياً', '=SUMIFS(D:D,C:C,"عميل",E:E,"كاش")+SUMIFS(D:D,C:C,"عميل",E:E,"فيزا")+SUMIFS(D:D,C:C,"عميل",E:E,"تحويل مؤكد")'],
    ['كاش', '=SUMIFS(D:D,C:C,"عميل",E:E,"كاش")'],
    ['فيزا', '=SUMIFS(D:D,C:C,"عميل",E:E,"فيزا")'],
    ['تحويل مؤكد', '=SUMIFS(D:D,C:C,"عميل",E:E,"تحويل مؤكد")'],
    ['لم يدفع / لاحقاً', '=SUMIFS(D:D,C:C,"عميل",E:E,"لم يدفع")'],
    ['قال إنه حوّل (غير مؤكد)', '=SUMIFS(D:D,C:C,"عميل",E:E,"قال إنه حوّل (غير مؤكد)")'],
    ['حساب العائلة (منفصل)', '=SUMIFS(D:D,C:C,"عائلة")'],
    ['عدد سيارات العملاء', '=COUNTIF(C:C,"عميل")']
  ];
  sh.getRange(1, 11, L.length, 2).setValues(L);
  sh.getRange(1, 11, L.length, 1).setFontWeight('bold');
  sh.getRange(1, 12, L.length, 1).setNumberFormat('0.000');
  sh.setColumnWidth(11, 210);
  return sh;
}

function findRow(id) {
  const sheets = SpreadsheetApp.getActiveSpreadsheet().getSheets();
  for (const sh of sheets) {
    if (!/^\d{4}-\d{2}$/.test(sh.getName())) continue;
    const n = sh.getLastRow();
    if (n < 2) continue;
    const ids = sh.getRange(2, 1, n - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return { sh: sh, row: i + 2 };
  }
  return null;
}

function upsert(r) {
  const vals = [String(r.id), r.date, r.account === 'family' ? 'عائلة' : 'عميل', Number(r.price), PAY[r.payment] || r.payment,
    r.plate || '', r.phone || '', r.details || '', new Date(Number(r.created) || Date.now())];
  const target = monthSheet(r.date);
  const found = findRow(r.id);
  if (found && found.sh.getName() === target.getName()) {
    found.sh.getRange(found.row, 1, 1, HEAD.length).setValues([vals]);
  } else {
    if (found) found.sh.deleteRow(found.row); // تغيّر الشهر
    target.appendRow(vals);
  }
}

function removeRow(id) {
  const f = findRow(id);
  if (f) f.sh.deleteRow(f.row);
}
