// این کد را در شیت جدید «نتایج کاربرگ نیرو ششم» داخل Extensions → Apps Script بچسبانید.
function clean(v, maxLen) {
  var limit = maxLen || 1200;
  v = String(v == null ? '' : v).trim().slice(0, limit);
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
    if (sh.getRange(1, 1).getValue() !== 'شناسه') {
      sh.clear();
      sh.setRightToLeft(true);
      sh.getRange('A:A').setNumberFormat('@');
      sh.appendRow([
        'شناسه',
        'آخرین زمان',
        'نام دانش‌آموز',
        'وضعیت',
        'پیشرفت',
        'درست (کل)',
        'درست در تلاش اول',
        'تعداد راهنمایی',
        'خلاصه هر سؤال'
      ]);
      sh.getRange(1, 1, 1, 9).setFontWeight('bold').setBackground('#CCFBF1');
      sh.setFrozenRows(1);
    }

    var d = JSON.parse(e.postData.contents);
    var id = String(d.id || '');
    var last = sh.getLastRow();
    var row = 0;

    if (last > 1) {
      var ids = sh.getRange(2, 1, last - 1, 1).getValues();
      for (var i = 0; i < ids.length; i++) {
        if (String(ids[i][0]) === id) {
          row = i + 2;
          break;
        }
      }
    }

    var done = d.status === 'done';
    var vals = [
      id,
      new Date(),
      clean(d.name, 100),
      done ? 'تکمیل شد' : 'در حال انجام',
      clean(d.progress, 30),
      Number(d.solved) || 0,
      Number(d.firstTry) || 0,
      Number(d.hints) || 0,
      clean(d.summary, 1200)
    ];

    if (row) {
      // Prevent late progress requests from overwriting a completed submission.
      if (sh.getRange(row, 4).getValue() === 'تکمیل شد' && !done) {
        return ContentService.createTextOutput('ok');
      }
      sh.getRange(row, 1, 1, 9).setValues([vals]);
    } else {
      sh.appendRow(vals);
    }

    return ContentService.createTextOutput('ok');
  } finally {
    lock.releaseLock();
  }
}
