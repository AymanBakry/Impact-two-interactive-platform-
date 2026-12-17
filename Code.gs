// غيّر كلمة المرور
const TEACHER_KEY = 'CHANGE_ME';

function setup() {
  const ss = SpreadsheetApp.getActive();
  const s = ss.getSheetByName('Students') || ss.insertSheet('Students');
  if (!ss.getSheetByName('Results')) ss.insertSheet('Results').appendRow(['التاريخ','رقم الجلوس','الاسم','الوحدة','الدرجة من 4']);
  s.getRange('A1:D1').setValues([['رقم الجلوس','الاسم','الرمز السري','النقاط']]);
}

function makePins() {
  const s = SpreadsheetApp.getActive().getSheetByName('Students');
  s.getDataRange().getValues().forEach((r, i) => {
    if (i && r[0] && !r[2]) s.getRange(i + 1, 3).setValue(Math.floor(100000 + Math.random() * 900000));
  });
}

function doGet() { return out({ok: true}); }

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try { return out(handle(JSON.parse(e.postData.contents))); }
  catch (err) { return out({error: 'خطأ في الخادم: ' + err.message}); }
  finally { lock.releaseLock(); }
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function handle(d) {
  const cache = CacheService.getScriptCache();
  const ss = SpreadsheetApp.getActive();
  const seat = String(d.seat).trim();
  const who = d.action === 'report' ? 'teacher' : seat;
  const fails = Number(cache.get(who) || 0);
  if (fails >= 5) return {error: 'محاولات كثيرة، انتظر 10 دقائق'};
  const fail = msg => { cache.put(who, String(fails + 1), 600); return {error: msg}; };

  if (d.action === 'report') {
    if (TEACHER_KEY === 'CHANGE_ME' || d.key !== TEACHER_KEY) return fail('كلمة المرور غير صحيحة');
    return {rows: ss.getSheetByName('Results').getDataRange().getValues().slice(1)};
  }

  const s = ss.getSheetByName('Students');
  const rows = s.getDataRange().getValues();
  const i = rows.findIndex((r, k) => k && String(r[0]).trim() === seat && r[2] && String(r[2]) === String(d.pin).trim());
  if (i < 0) return fail('رقم الجلوس أو الرمز غير صحيح');

  const name = rows[i][1], res = ss.getSheetByName('Results');
  const score = Number(d.score), unit = Number(d.unit);
  if (d.action === 'save' && [0,1,2,3,4].includes(score) && [1,2,3,4,5,6,7,8].includes(unit))
    res.appendRow([new Date(), seat, name, unit, score]);
  const best = {};
  res.getDataRange().getValues().slice(1).forEach(r => {
    if (String(r[1]) === seat) best[r[3]] = Math.max(best[r[3]] || 0, r[4]);
  });
  const points = Object.values(best).reduce((a, b) => a + b * 10, 0);
  s.getRange(i + 1, 4).setValue(points);
  return {name: name, points: points, best: best};
}
