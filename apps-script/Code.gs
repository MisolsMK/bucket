/**
 * 예린과 민국의 버킷리스트 - 구글 시트 저장용 Apps Script
 * 시트 열: A 번호(자동) | B 버킷리스트 | C 완료 | D 추가한 사람 | E 달성일 | F 메모
 */
const SPREADSHEET_ID = '154NYiNL2zAtcMz5Hk2gf5Ei_tJzKzZ5irZl6aPdvt48';
const SHEET_NAME = '버킷리스트';
const FIRST_ROW = 2;

function sheet_() {
  return SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_NAME);
}

// B열에서 마지막으로 글이 있는 행 (A열 ARRAYFORMULA 때문에 getLastRow는 쓰지 않음)
function lastItemRow_(sh) {
  const vals = sh.getRange(FIRST_ROW, 2, sh.getMaxRows() - 1, 1).getValues();
  for (let i = vals.length - 1; i >= 0; i--) {
    if (String(vals[i][0]).trim() !== '') return FIRST_ROW + i;
  }
  return FIRST_ROW - 1;
}

function readItems_() {
  const sh = sheet_();
  const last = lastItemRow_(sh);
  if (last < FIRST_ROW) return [];
  const rows = sh.getRange(FIRST_ROW, 2, last - FIRST_ROW + 1, 5).getValues();
  const tz = Session.getScriptTimeZone();
  const items = [];
  rows.forEach(function (r, i) {
    const text = String(r[0]).trim();
    if (!text) return;
    items.push({
      row: FIRST_ROW + i,
      text: text,
      done: r[1] === true,
      by: String(r[2] || ''),
      date: r[3] instanceof Date ? Utilities.formatDate(r[3], tz, 'yyyy-MM-dd') : String(r[3] || ''),
      memo: String(r[4] || '')
    });
  });
  return items;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return json_({ ok: true, items: readItems_() });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const req = JSON.parse(e.postData.contents || '{}');
    const sh = sheet_();
    const clean = function (s, max) { return String(s || '').replace(/^[=+\-@]/, "'$&").slice(0, max); };

    // 행 번호와 글이 맞는지 확인 (그사이 다른 사람이 줄을 지웠을 때 엉뚱한 줄을 바꾸지 않도록)
    const check = function () {
      const row = Number(req.row);
      if (!(row >= FIRST_ROW)) throw new Error('bad row');
      const cur = String(sh.getRange(row, 2).getValue()).trim();
      if (cur !== String(req.text || '').trim()) throw new Error('changed');
      return row;
    };

    if (req.action === 'add') {
      const text = clean(req.text, 80).trim();
      if (!text) throw new Error('empty');
      const row = lastItemRow_(sh) + 1;
      sh.getRange(row, 2, 1, 3).setValues([[text, false, clean(req.by, 10)]]);
      sh.getRange(row, 3).insertCheckboxes();
    } else if (req.action === 'toggle') {
      const row = check();
      const done = req.done === true;
      sh.getRange(row, 3).setValue(done);
      sh.getRange(row, 5).setValue(done ? new Date() : '');
    } else if (req.action === 'delete') {
      sh.deleteRow(check());
    } else if (req.action === 'edit') {
      const row = check();
      const newText = clean(req.newText, 80).trim();
      if (!newText) throw new Error('empty');
      sh.getRange(row, 2).setValue(newText);
      sh.getRange(row, 6).setValue(clean(req.memo, 200));
    } else {
      throw new Error('unknown action');
    }
    SpreadsheetApp.flush();
    return json_({ ok: true, items: readItems_() });
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err), items: readItems_() });
  } finally {
    lock.releaseLock();
  }
}
