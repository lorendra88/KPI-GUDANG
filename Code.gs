// Server KPI Admin Gudang 21 (Google Sheets + Apps Script).
// 1) Tempel seluruh isi file ini di Extensions > Apps Script, simpan.
// 2) Jalankan fungsi "setup" sekali (izinkan akses). Akan dibuat sheet Users, Log, Pengaturan.
// 3) Deploy > New deployment > Web app, Execute as: Me, Who has access: Anyone. Salin URL-nya.
// User baru: tambah baris di sheet Users (username, pin, peran = admin atau user).
const COLS = ['id','tgl','nama','jenis','ind','urai','tkt','sbr','lolos','cat','oleh','diubah'];
function sheet(name, head){
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(name);
  if (!s){ s = ss.insertSheet(name); s.getRange('A:Z').setNumberFormat('@'); s.appendRow(head); s.setFrozenRows(1); }
  return s;
}
function setup(){
  const u = sheet('Users', ['username','pin','peran']);
  if (u.getLastRow() < 2) u.appendRow(['admin','123456','admin']);
  sheet('Log', COLS); sheet('Pengaturan', ['json','diubah']);
}
function out(o){ return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function doGet(){ return out({ ok: true, msg: 'Server KPI G21 aktif' }); }
function doPost(e){
  try {
    const q = JSON.parse(e.postData.contents);
    const users = sheet('Users', ['username','pin','peran']).getDataRange().getDisplayValues().slice(1);
    const me = users.find(r => r[0] && r[0].trim().toLowerCase() === String(q.user || '').trim().toLowerCase() && r[1].trim() === String(q.pin || '').trim());
    if (!me) return out({ ok: false, auth: true, err: 'Username atau PIN salah' });
    const role = String(me[2] || '').trim().toLowerCase() === 'admin' ? 'admin' : 'user';
    const lock = LockService.getScriptLock(); lock.waitLock(20000);
    try {
      const log = sheet('Log', COLS), cfg = sheet('Pengaturan', ['json','diubah']);
      const now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
      (q.ops || []).forEach(o => {
        if (o.t === 'set'){ if (role === 'admin') cfg.getRange(2, 1, 1, 2).setValues([[JSON.stringify(o.set), now]]); return; }
        const n = log.getLastRow(), ids = n > 1 ? log.getRange(2, 1, n - 1, 1).getDisplayValues().map(r => r[0]) : [];
        const i = ids.indexOf(String(o.t === 'del' ? o.id : o.e.id));
        if (o.t === 'del'){ if (i >= 0) log.deleteRow(i + 2); return; }
        const row = COLS.map(c => c === 'oleh' ? me[0] : c === 'diubah' ? now : String(o.e[c] == null ? '' : o.e[c]));
        if (i >= 0) log.getRange(i + 2, 1, 1, COLS.length).setValues([row]); else log.appendRow(row);
      });
      const n = log.getLastRow(), rows = n > 1 ? log.getRange(2, 1, n - 1, COLS.length).getDisplayValues() : [];
      const js = cfg.getRange(2, 1).getDisplayValue();
      return out({ ok: true, role: role, user: me[0], set: js ? JSON.parse(js) : null,
        log: rows.filter(r => r[0]).map(r => { const x = {}; COLS.forEach((c, k) => x[c] = r[k]); return x; }) });
    } finally { lock.releaseLock(); }
  } catch (err) { return out({ ok: false, err: String(err && err.message || err) }); }
}
