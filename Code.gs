/**
 * APLIKASI LAPORAN DAERAH IRIGASI
 * Database: Google Sheets yang sudah dimiliki pengguna.
 * Tab aplikasi: Laporan_DI (dibuat otomatis jika belum ada).
 *
 * Jalankan setup() satu kali, lalu setAdminPassword() satu kali.
 */

const CFG = {
  SPREADSHEET_ID: "1jmk2IHRWd2zwNtLIOUFF2B2UIv4t0l1UQ9DMfzVw-p0",
  SHEET_NAME: "Laporan_DI",
  PHOTO_FOLDER: "Dokumentasi_Laporan_DI",
  SESSION_TTL: 21600
};

const HEADERS = [
  "ID Laporan", "Waktu Input", "Tanggal", "Kabupaten", "Daerah Irigasi",
  "Nama Pelapor", "Item Pekerjaan (JSON)", "Alat", "Progres Kumulatif (%)",
  "Cuaca Pagi", "Cuaca Siang", "Cuaca Sore", "Kondisi Lapangan",
  "Jam Kerja Hilang", "Kendala", "Keterangan Kendala", "Tindak Lanjut",
  "Foto Cuaca Pagi (JSON)", "Foto Cuaca Siang (JSON)", "Foto Cuaca Sore (JSON)",
  "Foto Lapangan (JSON)", "Keterangan Foto"
];

function doGet(e) {
  const page = (e && e.parameter && e.parameter.page) || "form";
  const file = page === "admin" ? "Admin" : "Form";
  return HtmlService.createHtmlOutputFromFile(file)
    .setTitle(page === "admin" ? "Dashboard Admin D.I." : "Form Laporan D.I.")
    .addMetaTag("viewport", "width=device-width, initial-scale=1");
}

function setup() {
  const ss = SpreadsheetApp.openById(CFG.SPREADSHEET_ID);
  let sh = ss.getSheetByName(CFG.SHEET_NAME);
  if (!sh) sh = ss.insertSheet(CFG.SHEET_NAME);

  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
  } else {
    const current = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1))
      .getDisplayValues()[0].map(v => String(v).trim());
    if (current[0] !== HEADERS[0]) {
      throw new Error(
        "Tab " + CFG.SHEET_NAME + " sudah berisi data dengan struktur berbeda. " +
        "Tidak ada data yang diubah. Gunakan tab kosong atau sesuaikan nama SHEET_NAME."
      );
    }
  }

  sh.setFrozenRows(1);
  sh.getRange(1, 1, 1, HEADERS.length)
    .setFontWeight("bold").setBackground("#176640").setFontColor("#ffffff");
  sh.autoResizeColumns(1, HEADERS.length);
  return "Setup selesai. Database menggunakan tab " + CFG.SHEET_NAME;
}

function setAdminPassword() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt(
    "Atur Password Admin",
    "Masukkan password admin (minimal 12 karakter).",
    ui.ButtonSet.OK_CANCEL
  );
  if (r.getSelectedButton() !== ui.Button.OK) return "Dibatalkan.";
  const password = r.getResponseText();
  if (!password || password.length < 12) throw new Error("Password minimal 12 karakter.");

  const salt = Utilities.getUuid() + Utilities.getUuid();
  PropertiesService.getScriptProperties().setProperties({
    ADMIN_SALT: salt,
    ADMIN_HASH: hashPassword_(password, salt),
    ADMIN_VERSION: "1"
  });
  return "Password admin berhasil disimpan.";
}

function adminLogin(password) {
  const p = PropertiesService.getScriptProperties();
  const salt = p.getProperty("ADMIN_SALT");
  const expected = p.getProperty("ADMIN_HASH");
  if (!salt || !expected) throw new Error("Password belum diatur. Jalankan setAdminPassword().");
  if (hashPassword_(String(password || ""), salt) !== expected) {
    throw new Error("Password admin salah.");
  }
  const token = Utilities.getUuid().replace(/-/g, "") + Utilities.getUuid().replace(/-/g, "");
  const version = p.getProperty("ADMIN_VERSION") || "1";
  CacheService.getScriptCache().put("DI_ADMIN_" + token, version, CFG.SESSION_TTL);
  return {token: token, expiresIn: CFG.SESSION_TTL};
}

function adminLogout(token) {
  if (token) CacheService.getScriptCache().remove("DI_ADMIN_" + token);
  return true;
}

function requireAdmin_(token) {
  const p = PropertiesService.getScriptProperties();
  const version = p.getProperty("ADMIN_VERSION") || "1";
  if (!token || CacheService.getScriptCache().get("DI_ADMIN_" + token) !== version) {
    throw new Error("Sesi admin berakhir. Silakan login kembali.");
  }
}

function submitReport(data) {
  if (!data || !data.tanggal || !data.kabupaten || !data.di || !data.pelapor) {
    throw new Error("Tanggal, kabupaten, daerah irigasi, dan nama pelapor wajib diisi.");
  }
  const items = Array.isArray(data.items) ? data.items : [];
  if (!items.length) throw new Error("Tambahkan minimal satu item pekerjaan.");

  const id = "DI-" + Utilities.getUuid().slice(0, 8).toUpperCase();
  const row = [
    id, new Date(), String(data.tanggal), clean_(data.kabupaten,120),
    clean_(data.di,180), clean_(data.pelapor,120), JSON.stringify(items),
    clean_(data.alat,500), number_(data.progres,0,100),
    clean_(data.pagi,80), clean_(data.siang,80), clean_(data.sore,80),
    clean_(data.kondisi,80), number_(data.jamHilang,0,10000),
    clean_(data.kendala,300), clean_(data.keteranganKendala,2000),
    clean_(data.tindakLanjut,2000), JSON.stringify(data.fotoPagi || []),
    JSON.stringify(data.fotoSiang || []), JSON.stringify(data.fotoSore || []),
    JSON.stringify(data.fotoLapangan || []), clean_(data.keteranganFoto,500)
  ];
  const sh = getSheet_();
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try { sh.appendRow(row); } finally { lock.releaseLock(); }
  return {ok:true, id:id, message:"Laporan berhasil disimpan."};
}

function uploadPhoto(dataUrl, fileName, mimeType) {
  if (!dataUrl || !/^data:image\/(png|jpeg|jpg|webp);base64,/.test(dataUrl)) {
    throw new Error("Format foto tidak valid.");
  }
  const base64 = dataUrl.split(",")[1];
  if (base64.length > 7 * 1024 * 1024) throw new Error("Ukuran foto terlalu besar (maksimal sekitar 5 MB).");
  const bytes = Utilities.base64Decode(base64);
  const blob = Utilities.newBlob(bytes, mimeType || "image/jpeg", clean_(fileName,120) || "foto.jpg");
  const folder = getPhotoFolder_();
  const file = folder.createFile(blob);
  // File tidak dibuat publik. Admin yang menjalankan aplikasi dengan akun pemilik dapat membukanya.
  return {id:file.getId(), name:file.getName(), url:file.getUrl(), thumb:"https://drive.google.com/thumbnail?id=" + file.getId() + "&sz=w600"};
}

function adminListReports(token) {
  requireAdmin_(token);
  const sh = getSheet_();
  const values = sh.getDataRange().getValues();
  if (values.length < 2) return [];
  return values.slice(1).filter(r => r[0]).map(r => ({
    id:String(r[0]), waktu:r[1] instanceof Date ? r[1].toISOString() : String(r[1]),
    tanggal:String(r[2]), kabupaten:String(r[3]), di:String(r[4]), pelapor:String(r[5]),
    items:parseJson_(r[6],[]), alat:String(r[7]), progres:Number(r[8]||0),
    pagi:String(r[9]), siang:String(r[10]), sore:String(r[11]), kondisi:String(r[12]),
    jamHilang:Number(r[13]||0), kendala:String(r[14]), keteranganKendala:String(r[15]),
    tindakLanjut:String(r[16]), fotoPagi:parseJson_(r[17],[]), fotoSiang:parseJson_(r[18],[]),
    fotoSore:parseJson_(r[19],[]), fotoLapangan:parseJson_(r[20],[]), keteranganFoto:String(r[21])
  })).reverse();
}

function adminDeleteReport(token, id) {
  requireAdmin_(token);
  const sh = getSheet_();
  if (sh.getLastRow() < 2) throw new Error("Belum ada laporan untuk dihapus.");
  const vals = sh.getRange(2,1,sh.getLastRow()-1,1).getDisplayValues();
  for (let i=0; i<vals.length; i++) {
    if (vals[i][0] === id) { sh.deleteRow(i+2); return true; }
  }
  throw new Error("Laporan tidak ditemukan.");
}

function getSheet_() {
  const sh = SpreadsheetApp.openById(CFG.SPREADSHEET_ID).getSheetByName(CFG.SHEET_NAME);
  if (!sh) throw new Error("Tab database belum tersedia. Jalankan setup() terlebih dahulu.");
  return sh;
}

function getPhotoFolder_() {
  const it = DriveApp.getFoldersByName(CFG.PHOTO_FOLDER);
  return it.hasNext() ? it.next() : DriveApp.createFolder(CFG.PHOTO_FOLDER);
}

function parseJson_(v, fallback) {
  try { return JSON.parse(String(v || "")); } catch(e) { return fallback; }
}
function clean_(v, max) {
  return String(v == null ? "" : v).replace(/[\u0000-\u001f]/g," ").trim().slice(0,max);
}
function number_(v, min, max) {
  const n = Number(v || 0);
  if (!isFinite(n)) throw new Error("Angka tidak valid.");
  return Math.max(min, Math.min(max,n));
}
function hashPassword_(password, salt) {
  let v = salt + "|" + password;
  for (let i=0; i<4000; i++) {
    const b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, v + "|" + i, Utilities.Charset.UTF_8);
    v = b.map(x => ("0" + ((x+256)%256).toString(16)).slice(-2)).join("");
  }
  return v;
}
