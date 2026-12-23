// 크메르어 독음 저장용. 아래 확인 코드를 원하는 값으로 바꾼 뒤 배포하세요.
const CODE = '여기를-바꾸세요';

function doGet() {
  return out_({ ok: true, data: read_() });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const b = JSON.parse(e.postData.contents);
    if (CODE === '여기를-바꾸세요' || String(b.code) !== CODE) return out_({ ok: false, error: 'code' });
    if (!Array.isArray(b.items) || b.items.length > 100) return out_({ ok: false, error: 'items' });
    lock.waitLock(20000);
    const now = sheet_('현재', ['id', '문장', '처음 독음', '현재 독음', '고친 시간']);
    const log = sheet_('기록', ['시간', 'id', '문장', '이전 독음', '바뀐 독음']);
    const ids = now.getDataRange().getValues().map(r => String(r[0]));
    const before = read_();
    const time = new Date();
    b.items.forEach(x => {
      const id = String(x.id), text = String(x.text || '').slice(0, 1000);
      if (!/^fix-[a-z0-9]+-\d+$/.test(id)) return;
      const label = String(x.label || '').slice(0, 50), orig = String(x.orig || '').slice(0, 1000);
      const row = [t_(id), t_(label), t_(orig), t_(text), time];
      const i = ids.indexOf(id);
      if (i > 0) now.getRange(i + 1, 1, 1, 5).setValues([row]);
      else { now.appendRow(row); ids.push(id); }
      log.appendRow([time, t_(id), t_(label), t_(before[id] || orig), t_(text || orig)]);
    });
    SpreadsheetApp.flush();
    return out_({ ok: true, data: read_() });
  } catch (err) {
    return out_({ ok: false, error: 'server' });
  } finally {
    lock.releaseLock();
  }
}

// 앞에 ' 를 붙여 시트가 수식으로 읽지 않게 합니다.
function t_(s) { return "'" + s; }

function sheet_(name, head) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(name);
  if (!s) { s = ss.insertSheet(name); s.appendRow(head); s.setFrozenRows(1); }
  return s;
}

function read_() {
  const s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('현재'), d = {};
  if (s) s.getDataRange().getValues().slice(1).forEach(r => { if (r[3] !== '') d[r[0]] = String(r[3]); });
  return d;
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
