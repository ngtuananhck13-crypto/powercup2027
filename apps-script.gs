// POWER CUP 2027: lưu dữ liệu trang web vào Google Sheet này.
// Mã BTC nằm ở tab "Cài đặt", ô B2.

function doGet() {
  const v = sheet_('Data').getRange('A2').getValue();
  return out_({ ok: true, state: v ? JSON.parse(v) : null, votes: votes_() });
}

function votes_() {
  const sh = sheet_('Bình chọn áo');
  const n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, 3).getDisplayValues()
    .filter(function (r) { return r[0]; })
    .map(function (r) { return { name: r[0], picks: r[1] ? r[1].split(',') : [], size: r[2] }; });
}

function vote_(d) {
  const name = String(d.name || '').trim().slice(0, 60);
  if (!name) return out_({ ok: false, err: 'name' });
  const picks = (Array.isArray(d.picks) ? d.picks : []).map(String).filter(function (x) { return /^[a-z0-9-]{1,20}$/.test(x); }).slice(0, 10);
  const size = String(d.size || '').replace(/[^A-Za-z0-9]/g, '').slice(0, 5);
  const sh = sheet_('Bình chọn áo');
  if (sh.getLastRow() < 1) sh.getRange(1, 1, 1, 4).setValues([['Tên', 'Mẫu áo chọn', 'Size', 'Lúc']]).setFontWeight('bold');
  const n = sh.getLastRow();
  const names = n > 1 ? sh.getRange(2, 1, n - 1, 1).getDisplayValues().map(function (r) { return r[0]; }) : [];
  let row = names.indexOf(name) + 2;
  if (row < 2) row = n + 1;
  const rg = sh.getRange(row, 1, 1, 4);
  rg.setNumberFormat('@');
  rg.setValues([[name, picks.join(','), size, new Date().toLocaleString('vi-VN', { timeZone: 'Asia/Ho_Chi_Minh' })]]);
  return out_({ ok: true, votes: votes_() });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.action === 'vote') return vote_(d);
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
