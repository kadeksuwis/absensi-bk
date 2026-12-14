// ===== FRONTEND ABSENSI & MONITORING BK =====
// Tempel URL Web App hasil deploy Apps Script (berakhiran /exec)
// [UPDATE: API_URL sudah diisi dengan URL Web App Apps Script]
const API_URL = 'https://script.google.com/macros/s/AKfycbw7DPUSKMIiVxFZ0FD4sGAUui37qjLlaKqvwK2O2zDghyVR6nlv4UigdukLDo41ezKkhw/exec';

const $ = s => document.querySelector(s);
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
let DB = { siswa: [], rekap: [], batas: 3 };
let entri = {}; // { nis: {s:'H', ket:'', foto:'dataURL', link:'url lama'} }

// Notifikasi kecil
function toast(m) { const t = $('#toast'); t.textContent = m; t.style.display = 'block'; setTimeout(() => t.style.display = 'none', 2800); }

// Ambil semua data dari backend (GET)
async function load() {
  try {
    const r = await (await fetch(API_URL)).json();
    if (!r.ok) throw new Error(r.error);
    DB = r;
    const daftarKelas = [...new Set(DB.siswa.map(s => s.Kelas))].sort();
    const cur = $('#kelas').value;
    $('#kelas').innerHTML = daftarKelas.map(k => `<option>${esc(k)}</option>`).join('');
    if (daftarKelas.includes(cur)) $('#kelas').value = cur;
    bangunEntri(); renderPeringatan();
  } catch (e) { toast('Gagal memuat data: ' + e.message); }
}

// Siapkan state tiap siswa: default Hadir, atau isi dari data tersimpan (tanggal+kelas sama)
function bangunEntri() {
  const k = $('#kelas').value, t = $('#tanggal').value;
  entri = {};
  DB.siswa.filter(s => s.Kelas === k).forEach(s => {
    const lama = DB.rekap.find(r => r.Tanggal === t && r.NIS === s.NIS);
    entri[s.NIS] = lama ? { s: lama.Status, ket: lama.Keterangan, link: lama.Link_Foto } : { s: 'H', ket: '' };
  });
  renderDaftar(); renderRiwayat();
}

// HTML satu baris siswa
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
function renderDaftar() {
  const list = DB.siswa.filter(s => s.Kelas === $('#kelas').value);
  $('#daftar').innerHTML = list.map(barisHTML).join('') || '<p class="py-4 text-slate-500">Belum ada siswa di kelas ini.</p>';
  ringkas();
}
function ringkas() {
  const c = { H: 0, S: 0, I: 0, A: 0 }; Object.values(entri).forEach(e => c[e.s]++);
  $('#ringkas').textContent = `Hadir ${c.H} · Sakit ${c.S} · Izin ${c.I} · Alpha ${c.A}`;
}

// Kompres gambar: lebar maks 800px, JPEG 0.7 (HTML5 Canvas) -> Base64
function kompres(file) {
  return new Promise((ok, gagal) => {
    const rd = new FileReader();
    rd.onerror = gagal;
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

// Event pada daftar siswa (delegasi): tombol status, ketik keterangan, pilih foto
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
  try { entri[nis].foto = await kompres(ev.target.files[0]); }
  catch { return toast('Foto tidak bisa dibaca, coba foto lain.'); }
  row.outerHTML = barisHTML(DB.siswa.find(s => s.NIS === nis));
});
$('#btnSemuaH').onclick = () => { Object.values(entri).forEach(e => { e.s = 'H'; e.ket = ''; delete e.foto; delete e.link; }); renderDaftar(); };

// Simpan seluruh kelas dalam satu request (POST text/plain agar bebas CORS)
$('#btnSimpan').onclick = async () => {
  const k = $('#kelas').value, t = $('#tanggal').value;
  if (!k || !t) return toast('Pilih kelas dan tanggal dulu.');
  const rows = DB.siswa.filter(s => s.Kelas === k).map(s => {
    const e = entri[s.NIS];
    return { nis: s.NIS, nama: s.Nama_Siswa, status: e.s, keterangan: e.ket || '', foto: e.foto || null };
  });
  const btn = $('#btnSimpan'); btn.disabled = true; btn.textContent = 'Menyimpan...';
  try {
    const r = await (await fetch(API_URL, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' },
      body: JSON.stringify({ action: 'saveAbsensi', tanggal: t, kelas: k, rows }) })).json();
    if (!r.ok) throw new Error(r.error);
    toast(`Absensi ${k} tersimpan (${r.tersimpan} siswa).`); await load();
  } catch (e) { toast('Gagal menyimpan: ' + e.message); }
  btn.disabled = false; btn.textContent = 'Simpan absensi kelas';
};

// Hitung akumulasi Alpha per siswa -> panel peringatan merah
function renderPeringatan() {
  const per = {};
  DB.rekap.filter(r => r.Status === 'A').forEach(r => (per[r.NIS] ||= []).push(r.Tanggal));
  const hit = Object.entries(per).filter(([, d]) => d.length >= DB.batas).map(([nis, d]) => ({ s: DB.siswa.find(x => x.NIS === nis), d: d.sort() })).filter(x => x.s);
  $('#peringatan').innerHTML = hit.length ? `<div class="alert"><h2 class="font-extrabold" style="color:var(--red)">Perlu panggilan / tindak lanjut BK</h2>
    ${hit.map(({ s, d }) => {
      const pesan = `Yth. Bapak/Ibu orang tua dari ${s.Nama_Siswa} (${s.Kelas}). Kami dari BK sekolah menginformasikan bahwa ananda tercatat Alpha sebanyak ${d.length} kali. Mohon kesediaan Bapak/Ibu untuk berkomunikasi dengan kami. Terima kasih.`;
      return `<div class="mt-3 pt-3 border-t border-red-200"><b>${esc(s.Nama_Siswa)}</b> · ${esc(s.Kelas)} · Total Alpha: <b>${d.length}</b>
        <div class="text-xs mt-1">${d.map(esc).join(', ')}</div>
        <a class="btn-main inline-block mt-2 text-sm" target="_blank" rel="noopener" href="https://wa.me/${esc(s.No_WA_Ortu)}?text=${encodeURIComponent(pesan)}">Hubungi ortu (WhatsApp)</a></div>`;
    }).join('')}</div>` : '';
}

// Tabel riwayat sesuai kelas & tanggal terpilih
function renderRiwayat() {
  const k = $('#kelas').value, t = $('#tanggal').value;
  const rs = DB.rekap.filter(r => r.Kelas === k && r.Tanggal === t);
  $('#riwayat').innerHTML = rs.length ? '<tr><th>Nama</th><th>Status</th><th>Keterangan</th><th>Foto</th></tr>' +
    rs.map(r => `<tr><td>${esc(r.Nama_Siswa)}</td><td>${esc(r.Status)}</td><td>${esc(r.Keterangan)}</td>
      <td>${r.Link_Foto ? `<a class="underline" target="_blank" href="${esc(r.Link_Foto)}">Lihat foto</a>` : '-'}</td></tr>`).join('')
    : '<tr><td class="text-slate-500">Belum ada absensi tersimpan untuk kelas dan tanggal ini.</td></tr>';
}

// Modal pengaturan batas alpha
$('#btnSet').onclick = () => { $('#inBatas').value = DB.batas; $('#dlgSet').showModal(); };
$('#btnBatal').onclick = () => $('#dlgSet').close();
$('#btnSimpanSet').onclick = async () => {
  const n = Number($('#inBatas').value); if (!(n >= 1)) return toast('Isi angka minimal 1.');
  try {
    const r = await (await fetch(API_URL, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ action: 'saveBatas', nilai: n }) })).json();
    if (!r.ok) throw new Error(r.error);
    DB.batas = n; renderPeringatan(); $('#dlgSet').close(); toast('Batas Alpha disimpan.');
  } catch (e) { toast('Gagal menyimpan: ' + e.message); }
};

$('#kelas').onchange = $('#tanggal').onchange = bangunEntri;
$('#tanggal').value = new Date().toLocaleDateString('sv-SE'); // tanggal hari ini (yyyy-mm-dd)
load();