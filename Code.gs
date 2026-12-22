// Server KPI Gudang (Google Sheets + Apps Script), dengan pembagian akses per gudang.
// Pasang ulang: tempel seluruh isi file ini, simpan, Run "setup", lalu
// Deploy > Manage deployments > ikon pensil > Version: New version > Deploy (URL tetap sama).
//
// Sheet Users: username | pin | peran | gudang
//   peran  : admin  = lihat & atur SEMUA gudang, bisa tambah gudang baru
//            kepala = lihat, catat, dan ubah Pengaturan di gudangnya saja
//            user   = lihat dan catat di gudangnya saja
//   gudang : nama gudang, pisahkan koma kalau lebih dari satu (mis. "Gudang 21, Gudang TM"), atau "semua"
const DEFAULT_G = 'Gudang 21';     // data lama (sebelum ada kolom gudang) dianggap milik gudang ini
const COLS = ['id','tgl','nama','jenis','ind','urai','tkt','sbr','lolos','cat','oleh','diubah','gudang'];

function setup(){
  const u = sheet_('Users', ['username','pin','peran','gudang']);
  if (u.getLastRow() < 2) u.appendRow(['admin','123456','admin','semua']);
  migrate_();
}
function sheet_(name, head){
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(name);
  if (!s){ s = ss.insertSheet(name); s.getRange('A:Z').setNumberFormat('@'); s.appendRow(head); s.setFrozenRows(1); }
  return s;
}
function migrate_(){            // menyesuaikan sheet versi lama secara otomatis
  const u = sheet_('Users', ['username','pin','peran','gudang']);
  if (u.getRange(1, 4).getDisplayValue() !== 'gudang') u.getRange(1, 4).setValue('gudang');
  const log = sheet_('Log', COLS);
  if (log.getRange(1, 13).getDisplayValue() !== 'gudang') log.getRange(1, 13).setValue('gudang');
  const cfg = sheet_('Pengaturan', ['gudang','json','diubah']);
  if (cfg.getRange(1, 1).getDisplayValue() === 'json'){
    cfg.insertColumnBefore(1); cfg.getRange('A:A').setNumberFormat('@'); cfg.getRange(1, 1).setValue('gudang');
    if (cfg.getLastRow() > 1) cfg.getRange(2, 1).setValue(DEFAULT_G);
  }
}
function out_(o){ return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function doGet(){ return out_({ ok: true, msg: 'Server KPI Gudang aktif' }); }

function doPost(e){
  try {
    const q = JSON.parse(e.postData.contents);
    const lock = LockService.getScriptLock(); lock.waitLock(20000);
    try {
      migrate_();
      const users = sheet_('Users', []).getDataRange().getDisplayValues().slice(1);
      const me = users.find(r => r[0] && r[0].trim().toLowerCase() === String(q.user || '').trim().toLowerCase() && r[1].trim() === String(q.pin || '').trim());
      if (!me) return out_({ ok: false, auth: true, err: 'Username atau PIN salah' });
      const p = String(me[2] || '').trim().toLowerCase(), role = p === 'admin' ? 'admin' : p === 'kepala' ? 'kepala' : 'user';
      const log = sheet_('Log', COLS), cfg = sheet_('Pengaturan', []);
      const now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
      const norm = g => String(g || '').trim();
      const cfgRows = () => cfg.getLastRow() > 1 ? cfg.getRange(2, 1, cfg.getLastRow() - 1, 3).getDisplayValues() : [];

      // daftar semua gudang yang dikenal
      const all = [];
      const addG = g => { g = norm(g); if (g && g.toLowerCase() !== 'semua' && !all.some(a => a.toLowerCase() === g.toLowerCase())) all.push(g); };
      cfgRows().forEach(r => addG(r[0])); users.forEach(r => String(r[3] || '').split(',').forEach(addG));
      if (!all.length) all.push(DEFAULT_G);
      const canon = g => all.find(a => a.toLowerCase() === norm(g).toLowerCase()) || norm(g);
      const semua = role === 'admin' || /semua/i.test(me[3] || '');
      const mine = semua ? all : String(me[3] || DEFAULT_G).split(',').map(canon).filter(Boolean);
      const can = g => role === 'admin' || mine.indexOf(g) >= 0;

      (q.ops || []).forEach(o => {
        const g = canon(o.g || DEFAULT_G); if (!can(g)) return;
        if (o.t === 'set'){
          if (role === 'user' || !o.set) return;
          const gs = cfgRows().map(r => norm(r[0])), i = gs.indexOf(g), row = [g, JSON.stringify(o.set), now];
          if (i >= 0) cfg.getRange(i + 2, 1, 1, 3).setValues([row]); else { cfg.appendRow(row); addG(g); }
          return;
        }
        const n = log.getLastRow(), rows = n > 1 ? log.getRange(2, 1, n - 1, COLS.length).getDisplayValues() : [];
        const id = String(o.t === 'del' ? o.id : (o.e && o.e.id)), i = rows.findIndex(r => r[0] === id);
        if (i >= 0 && !can(canon(rows[i][12] || DEFAULT_G))) return;         // catatan gudang lain: tidak boleh diubah
        if (o.t === 'del'){ if (i >= 0) log.deleteRow(i + 2); return; }
        const row = COLS.map(c => c === 'oleh' ? me[0] : c === 'diubah' ? now : c === 'gudang' ? g : String(o.e[c] == null ? '' : o.e[c]));
        if (i >= 0) log.getRange(i + 2, 1, 1, COLS.length).setValues([row]); else log.appendRow(row);
      });

      let G = canon(q.gudang || ''); if (mine.indexOf(G) < 0) G = mine[0];
      if (!G) return out_({ ok: false, err: 'Akun ini belum punya akses gudang' });
      const n = log.getLastRow(), rows = n > 1 ? log.getRange(2, 1, n - 1, COLS.length).getDisplayValues() : [];
      const js = (cfgRows().find(r => canon(r[0]) === G) || [])[1];
      return out_({ ok: true, role: role, user: me[0], gudangs: mine, gudang: G, set: js ? JSON.parse(js) : null,
        log: rows.filter(r => r[0] && canon(r[12] || DEFAULT_G) === G).map(r => { const x = {}; COLS.forEach((c, k) => x[c] = r[k]); return x; }) });
    } finally { lock.releaseLock(); }
  } catch (err) { return out_({ ok: false, err: String(err && err.message || err) }); }
}
