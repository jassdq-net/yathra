const KEY = 'change-this-key'; // your own secret key

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const req = JSON.parse(e.postData.contents);
    if (req.key !== KEY) return out({ ok: false, error: 'Wrong key' });
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName('Data') || ss.insertSheet('Data');
    const rows = sh.getLastRow() ? sh.getDataRange().getValues() : [];
    const at = {};
    rows.forEach((r, i) => at[r[0]] = i);
    let changed = false;
    (req.records || []).forEach(x => {
      const i = at[x.k];
      if (i === undefined) { at[x.k] = rows.length; rows.push([x.k, x.u, x.j]); changed = true; }
      else if (x.u > Number(rows[i][1])) { rows[i] = [x.k, x.u, x.j]; changed = true; }
    });
    if (changed) sh.getRange(1, 1, rows.length, 3).setNumberFormat('@').setValues(rows);
    return out({ ok: true, records: rows.map(r => ({ k: r[0], u: Number(r[1]), j: r[2] })) });
  } finally {
    lock.releaseLock();
  }
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
