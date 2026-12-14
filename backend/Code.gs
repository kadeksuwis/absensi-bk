// ===== BACKEND ABSENSI & MONITORING BK (Google Apps Script) =====
// Isi 2 konstanta di bawah, lalu jalankan setupSheets() SEKALI dari editor.
// [UPDATE: SPREADSHEET_ID dan FOLDER_ID sudah diisi]
const SPREADSHEET_ID = '1vEN3w9FpdfdEzksCDhR6oOlReEMl4z3kSyEITi08jpw'; // dari URL Google Sheets: /d/<ID>/edit
const FOLDER_ID      = '1cPcf412aybfcFfyaVfm6C_8XGCzcy7YK'; // dari URL folder Drive: /folders/<ID>
const TZ = 'Asia/Makassar'; // WITA (Bali)

// Membuat 3 tab + header otomatis (jalankan sekali)
function setupSheets() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const def = {
    Data_Siswa: [['NIS','Nama_Siswa','Kelas','No_WA_Ortu']],
    Rekap_Absensi: [['Timestamp','Tanggal','Kelas','NIS','Nama_Siswa','Status','Keterangan','Link_Foto']],
    Pengaturan: [['Parameter','Nilai'],['Batas_Alpha',3]]
  };
  Object.keys(def).forEach(n => {
    const sh = ss.getSheetByName(n) || ss.insertSheet(n);
    if (sh.getLastRow() === 0) sh.getRange(1,1,def[n].length,def[n][0].length).setValues(def[n]);
  });
  // Kolom NIS & No WA sebagai teks agar angka 0 di depan / 628xxx tidak rusak
  ss.getSheetByName('Data_Siswa').getRange('A:A').setNumberFormat('@');
  ss.getSheetByName('Data_Siswa').getRange('D:D').setNumberFormat('@');
}

const json_ = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const ss_ = () => SpreadsheetApp.openById(SPREADSHEET_ID);
// Normalisasi sel (Sheets kadang mengubah teks tanggal jadi objek Date)
const norm_ = v => v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : String(v).trim();

// Baca satu tab jadi array objek berdasarkan header
function readRows_(name) {
  const v = ss_().getSheetByName(name).getDataRange().getValues();
  const h = v.shift();
  return v.filter(r => r[0] !== '' || r[1] !== '').map(r => Object.fromEntries(h.map((k,i) => [k, norm_(r[i])])));
}
function getBatas_() {
  const v = ss_().getSheetByName('Pengaturan').getRange('B2').getValue();
  return Number(v) || 3;
}

// GET: kirim semua data awal (siswa, rekap, batas alpha)
function doGet() {
  try { return json_({ ok: true, siswa: readRows_('Data_Siswa'), rekap: readRows_('Rekap_Absensi'), batas: getBatas_() }); }
  catch (err) { return json_({ ok: false, error: String(err) }); }
}

// POST (text/plain, bebas CORS): simpan absensi batch / simpan pengaturan
function doPost(e) {
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.action === 'saveBatas') {
      ss_().getSheetByName('Pengaturan').getRange('B2').setValue(Number(d.nilai));
      return json_({ ok: true });
    }
    if (d.action === 'saveAbsensi') return json_(saveAbsensi_(d));
    return json_({ ok: false, error: 'Aksi tidak dikenal' });
  } catch (err) { return json_({ ok: false, error: String(err) }); }
  finally { lock.releaseLock(); }
}

function saveAbsensi_(d) {
  const sh = ss_().getSheetByName('Rekap_Absensi');
  const folder = DriveApp.getFolderById(FOLDER_ID);
  const data = sh.getDataRange().getValues();
  const oldLink = {}; // simpan link foto lama agar tidak hilang saat simpan ulang
  // Hapus data lama tanggal+kelas yang sama (dari bawah) -> simpan ulang = menimpa
  for (let i = data.length - 1; i >= 1; i--) {
    if (norm_(data[i][1]) === d.tanggal && norm_(data[i][2]) === d.kelas) {
      oldLink[norm_(data[i][3])] = data[i][7]; sh.deleteRow(i + 1);
    }
  }
  const now = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
  const out = d.rows.map(r => {
    let link = oldLink[r.nis] || '';
    if (r.status === 'H' || r.status === 'A') link = '';
    if (r.foto) { // foto baru: simpan ke Drive + izin "Anyone with the link"
      const blob = Utilities.newBlob(Utilities.base64Decode(r.foto.split(',')[1]), 'image/jpeg', d.tanggal + '_' + r.nis + '_' + r.status + '.jpg');
      const f = folder.createFile(blob);
      f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      link = f.getUrl();
    }
    return [now, d.tanggal, d.kelas, r.nis, r.nama, r.status, r.keterangan || '', link];
  });
  if (out.length) {
    const rg = sh.getRange(sh.getLastRow() + 1, 1, out.length, 8);
    rg.setNumberFormat('@'); rg.setValues(out); // '@' = teks, mencegah konversi tanggal otomatis
  }
  return { ok: true, tersimpan: out.length };
}