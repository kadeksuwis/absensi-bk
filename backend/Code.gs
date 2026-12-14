// ===== BACKEND ABSENSI & MONITORING BK (Google Apps Script) =====
const SPREADSHEET_ID = '1vEN3w9FpdfdEzksCDhR6oOlReEMl4z3kSyEITi08jpw';
const FOLDER_ID      = '1cPcf412aybfcFfyaVfm6C_8XGCzcy7YK';
const TZ = 'Asia/Makassar'; // WITA (Bali)
// [UPDATE: template WhatsApp bawaan, dipakai jika sel Pengaturan!B3 kosong]
const DEF_TPL = 'Yth. Bapak/Ibu orang tua dari {nama} ({kelas}). Kami dari BK sekolah menginformasikan bahwa ananda tercatat Alpha sebanyak {jumlah_alpha} kali (tanggal: {tanggal_alpha}). Mohon kesediaan Bapak/Ibu untuk berkomunikasi dengan kami. Terima kasih.';

// Membuat 3 tab + header (aman dijalankan ulang)
function setupSheets() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const def = {
    Data_Siswa: [['NIS','Nama_Siswa','Kelas','No_WA_Ortu']],
    Rekap_Absensi: [['Timestamp','Tanggal','Kelas','NIS','Nama_Siswa','Status','Keterangan','Link_Foto']],
    Pengaturan: [['Parameter','Nilai'],['Batas_Alpha',3],['Template_WA',DEF_TPL]] // [UPDATE: baris 3 = Template_WA]
  };
  Object.keys(def).forEach(n => {
    const sh = ss.getSheetByName(n) || ss.insertSheet(n);
    if (sh.getLastRow() === 0) sh.getRange(1,1,def[n].length,def[n][0].length).setValues(def[n]);
  });
  const p = ss.getSheetByName('Pengaturan'); // [UPDATE: tambahkan Template_WA jika sheet lama belum punya]
  if (!p.getRange('A3').getValue()) p.getRange('A3:B3').setValues([['Template_WA', DEF_TPL]]);
  ss.getSheetByName('Data_Siswa').getRange('A:A').setNumberFormat('@');
  ss.getSheetByName('Data_Siswa').getRange('D:D').setNumberFormat('@');
}

const json_ = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const ss_ = () => SpreadsheetApp.openById(SPREADSHEET_ID);
const norm_ = v => v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : String(v).trim();

function readRows_(name) {
  const v = ss_().getSheetByName(name).getDataRange().getValues();
  const h = v.shift();
  return v.filter(r => r[0] !== '' || r[1] !== '').map(r => Object.fromEntries(h.map((k,i) => [k, norm_(r[i])])));
}
// [UPDATE: baca batas alpha + template WA]
function getSetting_() {
  const p = ss_().getSheetByName('Pengaturan');
  return { batas: Number(p.getRange('B2').getValue()) || 3, template: String(p.getRange('B3').getValue() || DEF_TPL) };
}
// [UPDATE: cari baris siswa berdasarkan NIS (0 jika tidak ada)]
function findRow_(sh, nis) {
  const v = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), 1).getValues();
  for (let i = 1; i < v.length; i++) if (norm_(v[i][0]) === String(nis).trim()) return i + 1;
  return 0;
}

function doGet() {
  try { const s = getSetting_();
    return json_({ ok: true, siswa: readRows_('Data_Siswa'), rekap: readRows_('Rekap_Absensi'), batas: s.batas, template: s.template }); }
  catch (err) { return json_({ ok: false, error: String(err) }); }
}

function doPost(e) {
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const d = JSON.parse(e.postData.contents);
    // [UPDATE: aksi baru saveSetting, saveSiswa, deleteSiswa, importSiswa]
    if (d.action === 'saveSetting') {
      const p = ss_().getSheetByName('Pengaturan');
      p.getRange('B2').setValue(Number(d.batas)); p.getRange('A3:B3').setValues([['Template_WA', d.template]]);
      return json_({ ok: true });
    }
    if (d.action === 'saveAbsensi') return json_(saveAbsensi_(d));
    if (d.action === 'saveSiswa') return json_(saveSiswa_(d));
    if (d.action === 'deleteSiswa') return json_(deleteSiswa_(d));
    if (d.action === 'importSiswa') return json_(importSiswa_(d));
    return json_({ ok: false, error: 'Aksi tidak dikenal' });
  } catch (err) { return json_({ ok: false, error: String(err) }); }
  finally { lock.releaseLock(); }
}

// [UPDATE: tambah (mode 'add') atau ubah (mode 'edit') satu siswa; NIS tidak boleh diubah saat edit]
function saveSiswa_(d) {
  const sh = ss_().getSheetByName('Data_Siswa'), nis = String(d.nis).trim(), ada = findRow_(sh, nis);
  if (d.mode === 'add' && ada) return { ok: false, error: 'NIS sudah terdaftar' };
  if (d.mode === 'edit' && !ada) return { ok: false, error: 'Siswa tidak ditemukan' };
  const rg = sh.getRange(ada || sh.getLastRow() + 1, 1, 1, 4);
  rg.setNumberFormat('@'); rg.setValues([[nis, d.nama, d.kelas, d.wa]]);
  return { ok: true };
}
// [UPDATE: hapus siswa dari Data_Siswa (riwayat absensi tetap tersimpan)]
function deleteSiswa_(d) {
  const sh = ss_().getSheetByName('Data_Siswa'), r = findRow_(sh, d.nis);
  if (!r) return { ok: false, error: 'Siswa tidak ditemukan' };
  sh.deleteRow(r); return { ok: true };
}
// [UPDATE: import massal, NIS yang sudah ada dilewati]
function importSiswa_(d) {
  const sh = ss_().getSheetByName('Data_Siswa');
  const ada = new Set(readRows_('Data_Siswa').map(s => s.NIS));
  const out = d.rows.filter(r => r.NIS && !ada.has(r.NIS) && ada.add(r.NIS)).map(r => [r.NIS, r.Nama_Siswa, r.Kelas, r.No_WA_Ortu]);
  if (out.length) { const rg = sh.getRange(sh.getLastRow() + 1, 1, out.length, 4); rg.setNumberFormat('@'); rg.setValues(out); }
  return { ok: true, tersimpan: out.length };
}

function saveAbsensi_(d) {
  const sh = ss_().getSheetByName('Rekap_Absensi');
  const folder = DriveApp.getFolderById(FOLDER_ID);
  const data = sh.getDataRange().getValues();
  const oldLink = {};
  for (let i = data.length - 1; i >= 1; i--) {
    if (norm_(data[i][1]) === d.tanggal && norm_(data[i][2]) === d.kelas) { oldLink[norm_(data[i][3])] = data[i][7]; sh.deleteRow(i + 1); }
  }
  const now = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
  const out = d.rows.map(r => {
    let link = oldLink[r.nis] || '';
    if (r.status === 'H' || r.status === 'A') link = '';
    if (r.foto) {
      const blob = Utilities.newBlob(Utilities.base64Decode(r.foto.split(',')[1]), 'image/jpeg', d.tanggal + '_' + r.nis + '_' + r.status + '.jpg');
      const f = folder.createFile(blob);
      f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      link = f.getUrl();
    }
    return [now, d.tanggal, d.kelas, r.nis, r.nama, r.status, r.keterangan || '', link];
  });
  if (out.length) { const rg = sh.getRange(sh.getLastRow() + 1, 1, out.length, 8); rg.setNumberFormat('@'); rg.setValues(out); }
  return { ok: true, tersimpan: out.length };
}
