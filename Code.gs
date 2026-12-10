// Backend dasbor D.I. Tempel di Spreadsheet: Ekstensi > Apps Script
const H = 'id,grup,tgl,kab,di,pelapor,bagian,kegiatan,uraian,volume,target,satuan,tenaga,alat,progres,pagi,siang,sore,lapangan,jamHilang,kendala,ket,solusi,ketFoto,foto,fotoPagi,fotoSiang,fotoSore,at'.split(',');
const HK = ['kab', 'di', 'tgl', 'rencana', 'realisasi'];
const props = () => PropertiesService.getScriptProperties();

function sheet(name, head) {
  const ss = SpreadsheetApp.getActive();
  const s = ss.getSheetByName(name) || ss.insertSheet(name);
  if (!s.getLastRow()) { s.appendRow(head); s.setFrozenRows(1); }
  return s;
}

// Jalankan SEKALI dari editor
function setup() {
  sheet('laporan', H);
  sheet('kurva', HK);
  if (!props().getProperty('FOTO_FOLDER'))
    props().setProperty('FOTO_FOLDER', DriveApp.createFolder('Foto Laporan D.I.').getId());
}

const out = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
// semua teks disimpan sebagai teks (mencegah rumus dan tanggal berubah otomatis)
const cell = v => Array.isArray(v) ? "'" + v.join(',') : typeof v === 'string' ? "'" + v : v == null ? '' : v;
const date = v => v instanceof Date ? Utilities.formatDate(v, SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'yyyy-MM-dd') : String(v);

function doPost(e) {
  try {
    const q = JSON.parse(e.postData.contents);
    const A = props().getProperty('KODE_ADMIN'), P = props().getProperty('KODE_PELAKSANA');
    const role = A && q.key === A ? 'admin' : P && q.key === P ? 'pelaksana' : null;
    if (!role) return out({ error: 'kode' });
    if (q.action === 'login') return out({ role });
    if (q.action === 'upload') return out(upload(q));
    if (role !== 'admin' && !(q.action === 'set' && q.col === 'laporan')) return out({ error: 'ditolak' });
    if (q.action === 'list') return out({ docs: q.col === 'kurva' ? listKurva() : listLaporan() });
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      if (q.col === 'kurva' && q.action === 'set') setKurva(q.doc);
      else if (q.col === 'laporan') writeLaporan(q, role);
      else return out({ error: 'ditolak' });
    } finally { SpreadsheetApp.flush(); lock.releaseLock(); }
    return out({ ok: true });
  } catch (err) { return out({ error: String(err) }); }
}

function upload(q) {
  if (!/^image\//.test(q.type) || q.data.length > 8e6) throw new Error('foto tidak valid');
  const blob = Utilities.newBlob(Utilities.base64Decode(q.data), q.type, 'foto-' + Date.now() + '.jpg');
  const f = DriveApp.getFolderById(props().getProperty('FOTO_FOLDER')).createFile(blob);
  f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return { id: f.getId() };
}

function writeLaporan(q, role) {
  const s = sheet('laporan', H);
  const ids = s.getRange(1, 1, s.getLastRow(), 1).getValues().map(r => String(r[0]));
  const i = ids.indexOf(String(q.id));
  if (q.action === 'delete') { if (i > 0) s.deleteRow(i + 1); return; }
  if (i > 0 && role !== 'admin') return;
  const row = H.map(k => cell(k === 'id' ? q.id : q.doc[k]));
  s.getRange(i > 0 ? i + 1 : s.getLastRow() + 1, 1, 1, H.length).setValues([row]);
}

function listLaporan() {
  return sheet('laporan', H).getDataRange().getValues().slice(1).filter(r => r[0]).map(r => {
    const d = Object.fromEntries(H.map((k, i) => [k, r[i]]));
    d.tgl = date(d.tgl);
    ['foto', 'fotoPagi', 'fotoSiang', 'fotoSore'].forEach(k => d[k] = d[k] ? String(d[k]).split(',') : []);
    return { id: String(d.id), data: d };
  });
}

function setKurva(c) {
  const s = sheet('kurva', HK);
  const keep = s.getDataRange().getValues().slice(1).filter(r => !(r[0] === c.kab && r[1] === c.di));
  const rows = keep.map(r => [cell(r[0]), cell(r[1]), cell(date(r[2])), r[3], r[4]])
    .concat(c.titik.map(t => [cell(c.kab), cell(c.di), cell(t.d), t.p, t.a == null ? '' : t.a]));
  if (s.getLastRow() > 1) s.getRange(2, 1, s.getLastRow() - 1, HK.length).clearContent();
  if (rows.length) s.getRange(2, 1, rows.length, HK.length).setValues(rows);
}

function listKurva() {
  const g = {};
  sheet('kurva', HK).getDataRange().getValues().slice(1).filter(r => r[0] && r[2]).forEach(r => {
    const id = r[0] + '|' + r[1];
    (g[id] = g[id] || { kab: r[0], di: r[1], titik: [] }).titik.push({ d: date(r[2]), p: Number(r[3]), a: r[4] === '' ? null : Number(r[4]) });
  });
  return Object.keys(g).map(id => ({ id, data: g[id] }));
}
