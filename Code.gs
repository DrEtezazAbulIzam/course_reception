// اختبار الذكاء العاطفي: يحفظ نتيجة كل متدرب كسطر بهالشيت
const AREAS = ['الوعي بالذات', 'إدارة الذات', 'التحفيز الذاتي', 'التعاطف', 'المهارات الاجتماعية'];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName('النتائج') || ss.insertSheet('النتائج');
    if (sh.getLastRow() === 0) {
      const head = ['الوقت', 'الاسم', 'المجموع / 100'].concat(AREAS.map(a => a + ' / 20'));
      for (let i = 1; i <= 10; i++) head.push('جواب الموقف ' + i);
      sh.appendRow(head);
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, head.length).setFontWeight('bold');
      sh.setRightToLeft(true);
    }
    sh.appendRow([new Date(), d.name, d.total].concat(d.areas || [], d.answers || []));
    return ContentService.createTextOutput('ok');
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return ContentService.createTextOutput('شغال ✓');
}
