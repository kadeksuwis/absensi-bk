// ===== FRONTEND ABSENSI & MONITORING BK =====
const API_URL = 'https://script.google.com/macros/s/AKfycbw7DPUSKMIiVxFZ0FD4sGAUui37qjLlaKqvwK2O2zDghyVR6nlv4UigdukLDo41ezKkhw/exec';

const $ = s => document.querySelector(s);
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
let DB = { siswa: [], rekap: [], batas: 3, template: '' };
let entri = {}; // { nis: {s, ket, foto, link} }
let editNis = null; // [UPDATE: NIS yang sedang diedit di form siswa, null = mode tambah]

function toast(m) { const t = $('#toast'); t.textContent = m; t.style.display = 'block'; setTimeout(() => t.style.display = 'none', 2800); }
// [UPDATE: helper POST text/plain (bebas CORS), melempar error jika gagal]
async function post(obj) {
  const r = await (await fetch(API_URL, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify(obj) })).json();
  if (!r.ok) throw new Error(r.error); return r;
}
// [UPDATE: normalisasi kelas (7a -> 7A) dan nomor WA (08.. -> 628..)]
const normKelas = k => String(k ?? '').toUpperCase().replace(/\s+/g, '');
function normWA(n) {
  let d = String(n ?? '').replace(/\D/g, '');
  if (d.startsWith('0')) d = '62' + d.slice(1); else if (d.startsWith('8')) d = '62' + d;
  return d;
}
// [UPDATE: SheetJS dimuat hanya saat dibutuhkan agar halaman utama ringan]
let xlsxP;
const loadXLSX = () => xlsxP || (xlsxP = new Promise((ok, no) => {
  const s = document.createElement('script');
  s.src = 'https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js';
  s.onload = ok; s.onerror = () => { xlsxP = null; no(new Error('Gagal memuat SheetJS')); };
  document.head.appendChild(s);
}));

async function load() {
  try {
    const r = await (await fetch(API_URL)).json();
    if (!r.ok) throw new Error(r.error);
    DB = r;
    DB.siswa.sort((a, b) => a.Nama_Siswa.localeCompare(b.Nama_Siswa, 'id')); // [UPDATE: urut abjad nama]
    const kls = [...new Set(DB.siswa.map(s => s.Kelas))].sort();
    const cur = $('#kelas').value;
    $('#kelas').innerHTML = kls.map(k => `<option>${esc(k)}</option>`).join('');
    if (kls.includes(cur)) $('#kelas').value = cur;
    const ek = $('#eKelas').value;
    $('#eKelas').innerHTML = '<option value="">Semua kelas</option>' + kls.map(k => `<option>${esc(k)}</option>`).join('');
    $('#eKelas').value = ek;
    bangunEntri(); renderPeringatan(); renderSet();
  } catch (e) { toast('Gagal memuat data: ' + e.message); }
}

function bangunEntri() {
  const k = $('#kelas').value, t = $('#tanggal').value;
  entri = {};
  DB.siswa.filter(s => s.Kelas === k).forEach(s => {
    const lama = DB.rekap.find(r => r.Tanggal === t && r.NIS === s.NIS);
    entri[s.NIS] = lama ? { s: lama.Status, ket: lama.Keterangan, link: lama.Link_Foto } : { s: 'H', ket: '' };
  });
  renderDaftar(); renderRiwayat();
}

function barisHTML(s) {
  const e = entri[s.NIS], extra = (e.s === 'S' || e.s === 'I');
  return `<div class="row" data-nis="${esc(s.NIS)}">
    <div class="rowtop"><div><b>${esc(s.Nama_Siswa)}</b><div class="text-xs text-slate-500">${esc(s.NIS)}</div></div>
    <div class="flex gap-1">${['H','S','I','A'].map(x => `<button class="st st-${x} ${e.s === x ? 'on' : ''}" data-s="${x}">${x}</button>`).join('')}</div></div>
    ${extra ? `<div class="extra">
      <input class="inp ket" placeholder="Keterangan singkat" value="${esc(e.ket)}">
      <label class="btn-ghost cursor-pointer">Foto bukti<input type="file" accept="image/*" hidden></label>
      ${e.foto ? `<img class="thumb" src="${e.foto}">` : (e.link ? `<a class="text-sm underline" target="_blank" href="${esc(e.link)}">Foto tersimpan</a>` : '')}
    </div>` : ''}</div>`;
}
// [UPDATE: daftar sudah terurut abjad + mendukung filter nama/NIS]
function renderDaftar() {
  const f = $('#filter').value.trim().toLowerCase();
  const list = DB.siswa.filter(s => s.Kelas === $('#kelas').value && (!f || (s.Nama_Siswa + ' ' + s.NIS).toLowerCase().includes(f)));
  $('#daftar').innerHTML = list.map(barisHTML).join('') || '<p class="py-4 text-slate-500">Tidak ada siswa yang cocok.</p>';
  ringkas();
}
function ringkas() {
  const c = { H: 0, S: 0, I: 0, A: 0 }; Object.values(entri).forEach(e => c[e.s]++);
  $('#ringkas').textContent = `Hadir ${c.H} · Sakit ${c.S} · Izin ${c.I} · Alpha ${c.A}`;
}

// Kompres gambar: lebar maks 800px, JPEG 0.7 (HTML5 Canvas) -> Base64
function kompres(file) {
  return new Promise((ok, gagal) => {
    const rd = new FileReader(); rd.onerror = gagal;
    rd.onload = () => {
      const img = new Image(); img.onerror = gagal;
      img.onload = () => {
        const sk = Math.min(1, 800 / img.width), c = document.createElement('canvas');
        c.width = Math.round(img.width * sk); c.height = Math.round(img.height * sk);
        c.getContext('2d').drawImage(img, 0, 0, c.width, c.height);
        ok(c.toDataURL('image/jpeg', 0.7));
      };
      img.src = rd.result;
    };
    rd.readAsDataURL(file);
  });
}

$('#daftar').addEventListener('click', ev => {
  const b = ev.target.closest('.st'); if (!b) return;
  const row = b.closest('.row'), nis = row.dataset.nis, e = entri[nis];
  e.s = b.dataset.s;
  if (e.s === 'H' || e.s === 'A') { e.ket = ''; delete e.foto; delete e.link; }
  row.outerHTML = barisHTML(DB.siswa.find(s => s.NIS === nis)); ringkas();
});
$('#daftar').addEventListener('input', ev => {
  if (ev.target.classList.contains('ket')) entri[ev.target.closest('.row').dataset.nis].ket = ev.target.value;
});
$('#daftar').addEventListener('change', async ev => {
  if (ev.target.type !== 'file' || !ev.target.files[0]) return;
  const row = ev.target.closest('.row'), nis = row.dataset.nis;
  try { entri[nis].foto = await kompres(ev.target.files[0]); } catch { return toast('Foto tidak bisa dibaca, coba foto lain.'); }
  row.outerHTML = barisHTML(DB.siswa.find(s => s.NIS === nis)); // preview foto kecil
});
$('#btnSemuaH').onclick = () => { Object.values(entri).forEach(e => { e.s = 'H'; e.ket = ''; delete e.foto; delete e.link; }); renderDaftar(); };
$('#filter').oninput = renderDaftar;

// Simpan seluruh kelas (semua siswa, termasuk yang tersaring) dalam satu request
$('#btnSimpan').onclick = async () => {
  const k = $('#kelas').value, t = $('#tanggal').value;
  if (!k || !t) return toast('Pilih kelas dan tanggal dulu.');
  const rows = DB.siswa.filter(s => s.Kelas === k).map(s => {
    const e = entri[s.NIS]; return { nis: s.NIS, nama: s.Nama_Siswa, status: e.s, keterangan: e.ket || '', foto: e.foto || null };
  });
  const btn = $('#btnSimpan'); btn.disabled = true; btn.textContent = 'Menyimpan...';
  try { const r = await post({ action: 'saveAbsensi', tanggal: t, kelas: k, rows }); toast(`Absensi ${k} tersimpan (${r.tersimpan} siswa).`); await load(); }
  catch (e) { toast('Gagal menyimpan: ' + e.message); }
  btn.disabled = false; btn.textContent = 'Simpan absensi kelas';
};

// [UPDATE: isi template WA dengan variabel {nama} {kelas} {jumlah_alpha} {tanggal_alpha}]
const isiTpl = (s, d) => (DB.template || '').replace(/\{nama\}/g, s.Nama_Siswa).replace(/\{kelas\}/g, s.Kelas)
  .replace(/\{jumlah_alpha\}/g, d.length).replace(/\{tanggal_alpha\}/g, d.join(', '));

function renderPeringatan() {
  const per = {};
  DB.rekap.filter(r => r.Status === 'A').forEach(r => (per[r.NIS] ||= []).push(r.Tanggal));
  const hit = Object.entries(per).filter(([, d]) => d.length >= DB.batas).map(([nis, d]) => ({ s: DB.siswa.find(x => x.NIS === nis), d: d.sort() })).filter(x => x.s);
  $('#peringatan').innerHTML = hit.length ? `<div class="alert"><h2 class="font-extrabold" style="color:var(--red)">Perlu panggilan / tindak lanjut BK</h2>
    ${hit.map(({ s, d }) => `<div class="mt-3 pt-3 border-t border-red-200"><b>${esc(s.Nama_Siswa)}</b> · ${esc(s.Kelas)} · Total Alpha: <b>${d.length}</b>
      <div class="text-xs mt-1">${d.map(esc).join(', ')}</div>
      <a class="btn-main inline-block mt-2 text-sm" target="_blank" rel="noopener" href="https://wa.me/${esc(s.No_WA_Ortu)}?text=${encodeURIComponent(isiTpl(s, d))}">Hubungi ortu (WhatsApp)</a></div>`).join('')}</div>` : '';
}

function renderRiwayat() {
  const k = $('#kelas').value, t = $('#tanggal').value;
  const rs = DB.rekap.filter(r => r.Kelas === k && r.Tanggal === t);
  $('#riwayat').innerHTML = rs.length ? '<tr><th>Nama</th><th>Status</th><th>Keterangan</th><th>Foto</th></tr>' +
    rs.map(r => `<tr><td>${esc(r.Nama_Siswa)}</td><td>${esc(r.Status)}</td><td>${esc(r.Keterangan)}</td>
      <td>${r.Link_Foto ? `<a class="underline" target="_blank" href="${esc(r.Link_Foto)}">Lihat foto</a>` : '-'}</td></tr>`).join('')
    : '<tr><td class="text-slate-500">Belum ada absensi tersimpan untuk kelas dan tanggal ini.</td></tr>';
}

// ---------- [UPDATE: pencarian lintas kelas] ----------
$('#cari').oninput = () => {
  const q = $('#cari').value.trim().toLowerCase(), box = $('#hasil');
  if (!q) { box.innerHTML = ''; return; }
  const kq = q.replace(/\s/g, ''), kls = [...new Set(DB.siswa.map(s => s.Kelas))].filter(k => k.toLowerCase() === kq);
  const h = DB.siswa.filter(s => (s.Nama_Siswa + ' ' + s.NIS + ' ' + s.Kelas).toLowerCase().includes(q)).slice(0, 8);
  box.innerHTML = kls.map(k => `<button class="hit" data-kelas="${esc(k)}"><b>Buka kelas ${esc(k)}</b></button>`).join('') +
    (h.map(s => `<button class="hit" data-kelas="${esc(s.Kelas)}" data-nis="${esc(s.NIS)}">${esc(s.Nama_Siswa)}<small>${esc(s.Kelas)} · ${esc(s.NIS)}</small></button>`).join('') || (kls.length ? '' : '<div class="hit">Tidak ditemukan</div>'));
};
// Pindah ke kelas siswa dan sorot barisnya
$('#hasil').onclick = ev => {
  const b = ev.target.closest('.hit'); if (!b || !b.dataset.kelas) return;
  showTab('absensi'); $('#kelas').value = b.dataset.kelas; $('#filter').value = ''; bangunEntri();
  $('#cari').value = ''; $('#hasil').innerHTML = '';
  const r = b.dataset.nis && document.querySelector(`.row[data-nis="${CSS.escape(b.dataset.nis)}"]`);
  if (r) { r.scrollIntoView({ block: 'center', behavior: 'smooth' }); r.classList.add('hl'); setTimeout(() => r.classList.remove('hl'), 2500); }
};

// ---------- [UPDATE: tab Absensi | Pengaturan & Data] ----------
function showTab(t) {
  $('#tabAbsensi').hidden = t !== 'absensi'; $('#tabSet').hidden = t !== 'set';
  document.querySelectorAll('.tab').forEach(b => b.classList.toggle('on', b.dataset.tab === t));
  if (t === 'set') { loadXLSX().catch(() => {}); renderSet(); }
}
document.querySelectorAll('.tab').forEach(b => b.onclick = () => showTab(b.dataset.tab));

function renderSet() {
  if (document.activeElement !== $('#inBatas')) $('#inBatas').value = DB.batas;
  if (document.activeElement !== $('#inTpl')) $('#inTpl').value = DB.template;
  const f = $('#fList').value.trim().toLowerCase();
  const l = DB.siswa.filter(s => !f || (s.Nama_Siswa + s.NIS + s.Kelas).toLowerCase().includes(f));
  $('#tbSiswa').innerHTML = '<tr><th>NIS</th><th>Nama</th><th>Kelas</th><th></th></tr>' + l.map(s =>
    `<tr><td>${esc(s.NIS)}</td><td>${esc(s.Nama_Siswa)}</td><td>${esc(s.Kelas)}</td>
     <td class="whitespace-nowrap"><button class="btn-ghost" data-ed="${esc(s.NIS)}">Edit</button> <button class="btn-ghost" data-del="${esc(s.NIS)}">Hapus</button></td></tr>`).join('');
}
$('#fList').oninput = renderSet;

$('#btnSimpanSet').onclick = async () => {
  const n = Number($('#inBatas').value), tpl = $('#inTpl').value.trim();
  if (!(n >= 1) || !tpl) return toast('Isi batas alpha (minimal 1) dan template pesan.');
  try { await post({ action: 'saveSetting', batas: n, template: tpl }); DB.batas = n; DB.template = tpl; renderPeringatan(); toast('Pengaturan disimpan.'); }
  catch (e) { toast('Gagal menyimpan: ' + e.message); }
};

// ---------- [UPDATE: CRUD siswa manual] ----------
function resetForm() { editNis = null; ['#fNis', '#fNama', '#fKelas', '#fWa'].forEach(i => $(i).value = ''); $('#fNis').readOnly = false;
  $('#fJudul').textContent = 'Tambah siswa'; $('#btnBatalEdit').hidden = true; }
$('#btnBatalEdit').onclick = resetForm;
$('#btnSiswa').onclick = async () => {
  const nis = $('#fNis').value.trim(), nama = $('#fNama').value.trim(), kelas = normKelas($('#fKelas').value);
  if (!nis || !nama || !kelas) return toast('NIS, nama, dan kelas wajib diisi.');
  try { await post({ action: 'saveSiswa', mode: editNis ? 'edit' : 'add', nis, nama, kelas, wa: normWA($('#fWa').value) });
    toast('Data siswa tersimpan.'); resetForm(); await load(); } catch (e) { toast(e.message); }
};
$('#tbSiswa').onclick = async ev => {
  const ed = ev.target.dataset.ed, del = ev.target.dataset.del;
  if (ed) { const s = DB.siswa.find(x => x.NIS === ed); editNis = ed;
    $('#fNis').value = s.NIS; $('#fNis').readOnly = true; // NIS dikunci agar riwayat absensi tetap terhubung
    $('#fNama').value = s.Nama_Siswa; $('#fKelas').value = s.Kelas; $('#fWa').value = s.No_WA_Ortu;
    $('#fJudul').textContent = 'Edit siswa'; $('#btnBatalEdit').hidden = false; $('#fNama').scrollIntoView({ block: 'center' }); }
  if (del && confirm('Hapus siswa ini dari Data_Siswa? Riwayat absensinya tetap tersimpan.')) {
    try { await post({ action: 'deleteSiswa', nis: del }); toast('Siswa dihapus.'); await load(); } catch (e) { toast(e.message); } }
};

// ---------- [UPDATE: template & import Excel dengan pratinjau] ----------
$('#btnTpl').onclick = async () => {
  try { await loadXLSX(); } catch (e) { return toast(e.message); }
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['NIS', 'Nama_Siswa', 'Kelas', 'No_WA_Ortu'], ['1001', 'Contoh Siswa', '7A', '081234567890']]), 'Data_Siswa');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['Petunjuk'], ['1. Isi sheet Data_Siswa mulai baris 2, jangan ubah judul kolom.'], ['2. NIS harus unik. Kelas ditulis seperti 7A (otomatis huruf kapital).'],
    ['3. No_WA_Ortu boleh 08xxx atau 628xxx (otomatis menjadi 628xxx).'], ['4. Hapus baris contoh sebelum import.']]), 'Petunjuk');
  XLSX.writeFile(wb, 'Template_Data_Siswa.xlsx');
};
let impBaru = [];
$('#fileImp').onchange = async ev => {
  const f = ev.target.files[0]; if (!f) return;
  try { await loadXLSX(); } catch (e) { return toast(e.message); }
  const wb = XLSX.read(await f.arrayBuffer()), ws = wb.Sheets['Data_Siswa'] || wb.Sheets[wb.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json(ws, { defval: '', raw: false });
  const ada = new Set(DB.siswa.map(s => s.NIS)); const dup = []; let bad = 0; impBaru = [];
  rows.forEach(r => {
    const s = { NIS: String(r.NIS).trim(), Nama_Siswa: String(r.Nama_Siswa).trim(), Kelas: normKelas(r.Kelas), No_WA_Ortu: normWA(r.No_WA_Ortu) };
    if (!s.NIS || !s.Nama_Siswa || !s.Kelas) { bad++; return; }
    if (ada.has(s.NIS)) { dup.push(s); return; }
    ada.add(s.NIS); impBaru.push(s);
  });
  $('#prevImp').innerHTML = `<p class="text-sm"><b>${impBaru.length}</b> siswa baru · <b>${dup.length}</b> duplikat NIS (dilewati) · <b>${bad}</b> baris tidak lengkap</p>
    <table class="w-full text-sm mt-2"><tr><th>NIS</th><th>Nama</th><th>Kelas</th><th>WA</th></tr>${impBaru.slice(0, 10).map(s => `<tr><td>${esc(s.NIS)}</td><td>${esc(s.Nama_Siswa)}</td><td>${esc(s.Kelas)}</td><td>${esc(s.No_WA_Ortu)}</td></tr>`).join('')}</table>
    ${impBaru.length > 10 ? `<p class="text-xs text-slate-500">...dan ${impBaru.length - 10} lainnya</p>` : ''}
    ${dup.length ? `<p class="text-xs mt-2">Duplikat: ${dup.slice(0, 15).map(s => esc(s.NIS)).join(', ')}${dup.length > 15 ? ', ...' : ''}</p>` : ''}
    ${impBaru.length ? `<button id="btnImp" class="btn-main mt-3">Simpan ${impBaru.length} siswa baru</button>` : ''}`;
};
$('#prevImp').onclick = async ev => {
  if (ev.target.id !== 'btnImp') return; ev.target.disabled = true;
  try { const r = await post({ action: 'importSiswa', rows: impBaru }); toast(`${r.tersimpan} siswa diimpor.`); $('#prevImp').innerHTML = ''; $('#fileImp').value = ''; await load(); }
  catch (e) { toast(e.message); ev.target.disabled = false; }
};

// ---------- [UPDATE: export rekap absensi ke Excel (2 sheet)] ----------
$('#btnExp').onclick = async () => {
  try { await loadXLSX(); } catch (e) { return toast(e.message); }
  const k = $('#eKelas').value, a = $('#eDari').value, b = $('#eSampai').value;
  const rs = DB.rekap.filter(r => (!k || r.Kelas === k) && (!a || r.Tanggal >= a) && (!b || r.Tanggal <= b));
  // Status BK memakai total Alpha pada rentang tanggal yang dipilih
  const rekap = DB.siswa.filter(s => !k || s.Kelas === k).map(s => {
    const m = rs.filter(r => r.NIS === s.NIS), c = x => m.filter(r => r.Status === x).length;
    return { NIS: s.NIS, Nama_Siswa: s.Nama_Siswa, Kelas: s.Kelas, H: c('H'), S: c('S'), I: c('I'), A: c('A'), Status_BK: c('A') >= DB.batas ? 'PERLU TINDAK LANJUT BK' : 'Aman' };
  });
  const log = [...rs].sort((x, y) => x.Tanggal.localeCompare(y.Tanggal) || x.Kelas.localeCompare(y.Kelas) || x.Nama_Siswa.localeCompare(y.Nama_Siswa))
    .map(r => ({ Tanggal: r.Tanggal, Kelas: r.Kelas, NIS: r.NIS, Nama_Siswa: r.Nama_Siswa, Status: r.Status, Keterangan: r.Keterangan, Link_Foto: r.Link_Foto }));
  if (!rs.length) return toast('Tidak ada data absensi pada filter ini.');
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rekap), 'Rekap per Siswa');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(log), 'Log Harian');
  XLSX.writeFile(wb, `Rekap_Absensi_${k || 'Semua'}_${a || 'awal'}_${b || 'akhir'}.xlsx`);
};

$('#kelas').onchange = $('#tanggal').onchange = bangunEntri;
$('#tanggal').value = new Date().toLocaleDateString('sv-SE');
$('#eDari').value = $('#tanggal').value.slice(0, 8) + '01'; // default awal bulan ini
$('#eSampai').value = $('#tanggal').value;
load();
