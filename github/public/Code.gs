const ADMIN = '9846045401';
const ten = p => String(p || '').replace(/\D/g, '').slice(-10);

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const req = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName('Data') || ss.insertSheet('Data');
    const rows = sh.getLastRow() ? sh.getDataRange().getValues() : [];
    const at = {};
    rows.forEach((r, i) => at[r[0]] = i);
    const phone = ten(req.phone);
    const mine = () => rows.filter(r => r[0].startsWith('m|') && r[2])
      .map(r => ({ trip: r[0].split('|')[1], m: JSON.parse(r[2]) }))
      .filter(x => ten(x.m.phone) === phone);
    const role = () => {
      const list = mine();
      return { admin: phone === ADMIN || list.some(x => x.m.admin), trips: list.map(x => x.trip) };
    };
    let me = role();
    if (phone.length !== 10 || (!me.admin && !me.trips.length)) return out({ ok: false, error: 'Not registered' });
    let changed = false;
    (req.records || []).forEach(x => {
      const p = String(x.k).split('|');
      if (!me.admin && !(p[0] === 'e' && me.trips.includes(p[1]))) return;
      const i = at[x.k];
      if (i === undefined) { at[x.k] = rows.length; rows.push([x.k, x.u, x.j]); changed = true; }
      else if (x.u > Number(rows[i][1])) { rows[i] = [x.k, x.u, x.j]; changed = true; }
    });
    if (changed) sh.getRange(1, 1, rows.length, 3).setNumberFormat('@').setValues(rows);
    me = role();
    const seen = rows.filter(r => me.admin || me.trips.includes(r[0].split('|')[1]));
    return out({ ok: true, admin: me.admin, records: seen.map(r => ({ k: r[0], u: Number(r[1]), j: r[2] })) });
  } finally {
    lock.releaseLock();
  }
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
