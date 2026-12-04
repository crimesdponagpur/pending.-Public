// LifeOS बॅकअप: हा कोड Google Sheet मध्ये (Extensions > Apps Script) चिकटवा. पायऱ्या: SETUP.md
// खालच्या ओळीत स्वतःचा पासवर्ड लिहा (कोणाला सांगू नका). तोच पासवर्ड app च्या सेटअप कोडमध्ये जातो.
var KEY = 'येथे-स्वतःचा-पासवर्ड-लिहा';

function doGet() { return out({ ok: true, info: 'LifeOS बॅकअप चालू आहे' }); }

function doPost(e) {
  var r;
  try { r = JSON.parse(e.postData.contents); } catch (x) { return out({ ok: false, err: 'bad' }); }
  if (r.key !== KEY) return out({ ok: false, err: 'key' });
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (r.action === 'ping') return out({ ok: true });
  if (r.action === 'pull') return out({ ok: true, data: readData(ss) });
  if (r.action === 'push') {
    var lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      writeData(ss, String(r.data || ''));
      if (r.rows) { writeTable(ss, 'कामे', r.rows.tasks); writeTable(ss, 'नोंद', r.rows.log); }
    } finally { lock.releaseLock(); }
    return out({ ok: true });
  }
  return out({ ok: false, err: 'action' });
}

function getSheet(ss, name) { return ss.getSheetByName(name) || ss.insertSheet(name); }

// मूळ माहिती (JSON) _data पानात ४०००० अक्षरांच्या तुकड्यांत साठते
function writeData(ss, txt) {
  var sh = getSheet(ss, '_data'), parts = [];
  for (var i = 0; i < txt.length; i += 40000) parts.push([txt.substr(i, 40000)]);
  sh.clear();
  if (parts.length) {
    var rg = sh.getRange(1, 1, parts.length, 1);
    rg.setNumberFormat('@');
    rg.setValues(parts);
  }
  try { sh.hideSheet(); } catch (e) {}
}

function readData(ss) {
  var sh = ss.getSheetByName('_data');
  if (!sh || sh.getLastRow() < 1) return '';
  return sh.getRange(1, 1, sh.getLastRow(), 1).getValues().map(function (r) { return r[0]; }).join('');
}

// वाचण्यासाठी सुंदर तक्ते (कामे, नोंद)
function writeTable(ss, name, rows) {
  var sh = getSheet(ss, name);
  sh.clear();
  if (!rows || !rows.length) return;
  var rg = sh.getRange(1, 1, rows.length, rows[0].length);
  rg.setNumberFormat('@');
  rg.setValues(rows);
  sh.getRange(1, 1, 1, rows[0].length).setFontWeight('bold');
  sh.setFrozenRows(1);
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
