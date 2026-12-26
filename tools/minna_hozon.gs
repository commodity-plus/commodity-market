// 商品市況「みんなの保存」用。スプレッドシートの Apps Script に貼り付けて使う。
// 記録するのは「どの材料が保存されたか」と、名前の入らないランダムな番号だけ。
const SH = () => SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
const out = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);

function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (_) { return out({ ok: false }); }
  const id = String(d.id || ''), u = String(d.u || '');
  if (!id || id.length > 140 || /[\u0000-\u001f]/.test(id) || !/^[a-z0-9]{8,24}$/.test(u)) return out({ ok: false });
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try { SH().appendRow([new Date(), id, d.op === 'del' ? 'del' : 'add', u]); } finally { lock.releaseLock(); }
  return out({ ok: true });
}

function doGet() {
  const rows = SH().getDataRange().getValues();
  const st = {};                       // id -> { user: 保存中か }
  rows.forEach(r => {
    const id = r[1], op = r[2], u = r[3];
    if (!id || !u) return;
    (st[id] = st[id] || {})[u] = op === 'add';
  });
  const c = {};
  Object.keys(st).forEach(id => { const n = Object.values(st[id]).filter(Boolean).length; if (n) c[id] = n; });
  return out(c);
}
