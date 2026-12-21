// POWER CUP 2027: lưu dữ liệu trang web vào Google Sheet này.
// Mã BTC nằm ở tab "Cài đặt", ô B2.

function doGet() {
  const v = sheet_('Data').getRange('A2').getValue();
  return out_({ ok: true, state: v ? JSON.parse(v) : null });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const d = JSON.parse(e.postData.contents);
    const pin = String(sheet_('Cài đặt').getRange('B2').getValue()).trim();
    if (!pin || String(d.pin || '').trim() !== pin) return out_({ ok: false, err: 'pin' });
    if (d.check) return out_({ ok: true });

    const data = sheet_('Data');
    const cur = data.getRange('A2').getValue();
    const curVer = cur ? (JSON.parse(cur).ver || 0) : 0;
    if (d.base !== curVer) return out_({ ok: false, err: 'conflict', ver: curVer });

    d.state.ver = curVer + 1;
    data.getRange('A2').setValue(JSON.stringify(d.state));
    table_('Cặp đấu', d.pairs);
    table_('Lịch & tỷ số', d.sched);
    return out_({ ok: true, ver: d.state.ver });
  } finally {
    lock.releaseLock();
  }
}

function sheet_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function table_(name, rows) {
  if (!rows || !rows.length) return;
  const sh = sheet_(name);
  sh.clearContents();
  const w = Math.max.apply(null, rows.map(function (r) { return r.length; }));
  const vals = rows.map(function (r) { r = r.slice(); while (r.length < w) r.push(''); return r; });
  const rg = sh.getRange(1, 1, vals.length, w);
  rg.setNumberFormat('@');
  rg.setValues(vals);
  sh.getRange(1, 1, 1, w).setFontWeight('bold');
  sh.setFrozenRows(1);
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
