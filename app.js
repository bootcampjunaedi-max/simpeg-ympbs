/* ============================================================
   SIMPEG PB Soedirman — app.js (frontend statis: GitHub Pages / Vercel / Netlify / Blogger)
   Backend: Google Apps Script sebagai REST API JSON (skill gas-pro-api) — fetch POST text/plain,
   tanpa iframe & tanpa google.script.run. Token sesi HMAC dikirim di body POST, bukan URL.
   Prinsip instant UX:
   1) SPA: seluruh halaman ada di DOM, navigasi = tampil/sembunyi (0 ms, tanpa server).
   2) Optimistic UI: perubahan langsung tampil, sinkron ke server di latar; rollback bila gagal.
      Cache data di sessionStorage (stale-while-revalidate) → buka ulang tab = instan.
      (sessionStorage dipilih, bukan localStorage, agar data pribadi tidak tertinggal
       di komputer bersama — sesuai prinsip UU PDP. Tema & preferensi UI di localStorage.)
   3) Server: CacheService + 1 panggilan bootstrap untuk semua data.
   4) Batch: persetujuan massal, simpan master sekaligus, import batch.
   Scale turbo: deduplikasi permintaan baca yang sedang berjalan, epoch tulis, polling adaptif,
   telemetri waktu server (res.ms) di footer.
   ============================================================ */
'use strict';

// ════════════════════════ 0. UTILITAS ════════════════════════
const $ = (s, r = document) => r.querySelector(s);
const $$ = (s, r = document) => Array.from(r.querySelectorAll(s));
const esc = (v) => String(v === null || v === undefined ? '' : v).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const BULAN = ['Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'];
const BULAN_PANJANG = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
const pad2 = (n) => String(n).padStart(2, '0');
const isoDate = (d) => `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`;
const todayIso = () => isoDate(new Date());
const addDays = (iso, n) => { const d = new Date(iso + 'T00:00:00'); d.setDate(d.getDate() + n); return isoDate(d); };
const daysBetween = (a, b) => Math.round((new Date(b + 'T00:00:00') - new Date(a + 'T00:00:00')) / 86400000);
/** Format tanggal tampilan seluruh aplikasi: dd/mm/yyyy (data tetap disimpan yyyy-mm-dd). */
function fmtDate(iso) {
  if (!iso) return '-';
  const m = String(iso).match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (!m) return esc(iso);
  return `${m[3]}/${m[2]}/${m[1]}`;
}
function fmtDateTime(s) { if (!s) return '-'; const t = String(s).slice(11, 16); return fmtDate(s) + (t ? ' ' + t : ''); }
const isoToDmy = (v) => { const m = String(v || '').match(/^(\d{4})-(\d{2})-(\d{2})/); return m ? `${m[3]}/${m[2]}/${m[1]}` : ''; };
function dmyToIso(v) {
  const m = String(v || '').trim().match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4})$/); if (!m) return null;
  const d = +m[1], mo = +m[2], y = +m[3], dt = new Date(y, mo - 1, d);
  return dt.getFullYear() === y && dt.getMonth() === mo - 1 && dt.getDate() === d ? `${y}-${pad2(mo)}-${pad2(d)}` : null;
}
/** Nilai tanggal ISO dalam baris ekspor Excel → dd/mm/yyyy (jam ikut bila ada). */
function xlsDmy(rows) {
  return rows.map(o => { const r = {}; Object.keys(o).forEach(k => { const v = o[k]; r[k] = typeof v === 'string' && /^\d{4}-\d{2}-\d{2}( \d{2}:\d{2}(:\d{2})?)?$/.test(v) ? isoToDmy(v) + (v.length > 10 ? ' ' + v.slice(11, 16) : '') : v; }); return r; });
}
const sheetFromJson = (rows) => XLSX.utils.json_to_sheet(xlsDmy(rows));

/**
 * Input tanggal dd/mm/yyyy: setiap <input type="date"> otomatis diberi kolom teks dd/mm/yyyy + tombol kalender.
 * Input asli tetap ada (tersembunyi) sebagai sumber nilai yyyy-mm-dd, sehingga semua kode lama tetap bekerja.
 */
const DATE_VALUE = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value');
function enhanceDateInputs(root) {
  (root || document).querySelectorAll('input[type="date"]:not([data-dmy])').forEach(nat => {
    nat.dataset.dmy = '1';
    const wrap = document.createElement('span'); wrap.className = 'dmy-wrap' + (nat.closest('.row') ? ' in-row' : '');
    nat.parentNode.insertBefore(wrap, nat);
    const txt = document.createElement('input');
    txt.type = 'text'; txt.className = nat.className + ' dmy-text'; txt.placeholder = 'dd/mm/yyyy'; txt.inputMode = 'numeric'; txt.autocomplete = 'off'; txt.maxLength = 10;
    txt.disabled = nat.disabled; if (nat.id) txt.id = nat.id + '__dmy';
    if (nat.id) document.querySelectorAll(`label[for="${nat.id}"]`).forEach(l => l.htmlFor = txt.id);
    const btn = document.createElement('button'); btn.type = 'button'; btn.className = 'dmy-btn'; btn.tabIndex = -1; btn.disabled = nat.disabled;
    btn.innerHTML = '<i class="bi bi-calendar3"></i>'; btn.setAttribute('aria-label', 'Pilih dari kalender');
    wrap.append(txt, btn, nat); nat.classList.add('dmy-native'); nat.tabIndex = -1; nat.setAttribute('aria-hidden', 'true');
    txt.value = isoToDmy(DATE_VALUE.get.call(nat));
    Object.defineProperty(nat, 'value', { configurable: true, get() { return DATE_VALUE.get.call(nat); }, set(v) { DATE_VALUE.set.call(nat, v); txt.value = isoToDmy(v); txt.classList.remove('invalid'); } });
    const push = (iso) => { if (iso !== DATE_VALUE.get.call(nat)) { DATE_VALUE.set.call(nat, iso); nat.dispatchEvent(new Event('input', { bubbles: true })); nat.dispatchEvent(new Event('change', { bubbles: true })); } };
    txt.addEventListener('input', (e) => {
      e.stopPropagation();
      let v = txt.value.replace(/[^\d/]/g, '');
      if (e.inputType !== 'deleteContentBackward') { if (/^\d{2}$/.test(v) || /^\d{2}\/\d{2}$/.test(v)) v += '/'; if (/^\d{3}$/.test(v)) v = v.slice(0, 2) + '/' + v[2]; if (/^\d{2}\/\d{3}$/.test(v)) v = v.slice(0, 5) + '/' + v[5]; }
      if (v !== txt.value) txt.value = v;
      if (!v) { txt.classList.remove('invalid'); push(''); return; }
      const iso = v.length >= 8 ? dmyToIso(v) : null;
      if (!iso) { txt.classList.toggle('invalid', v.length >= 10); return; }
      const keluar = (nat.min && iso < nat.min) || (nat.max && iso > nat.max);
      txt.classList.toggle('invalid', !!keluar); txt.title = keluar ? 'Di luar rentang yang diizinkan' : '';
      push(iso);
    });
    txt.addEventListener('change', (e) => e.stopPropagation());
    txt.addEventListener('keydown', (e) => e.stopPropagation());
    txt.addEventListener('blur', () => { if (txt.value && !dmyToIso(txt.value)) txt.classList.add('invalid'); else if (dmyToIso(txt.value)) txt.value = isoToDmy(dmyToIso(txt.value)); });
    nat.addEventListener('change', () => { txt.value = isoToDmy(DATE_VALUE.get.call(nat)); txt.classList.remove('invalid'); });
    btn.addEventListener('click', () => { try { nat.showPicker(); } catch (e) { nat.focus(); try { nat.click(); } catch (_) { } } });
  });
}
new MutationObserver((muts) => { if (muts.some(m => m.addedNodes.length)) enhanceDateInputs(document); }).observe(document.documentElement, { childList: true, subtree: true });
/** Tahun masuk kerja: data hanya TAHUN. thn("2009-01-01") → "2009"; tmk("2009") → "2009-01-01" (dasar hitung). */
const thn = (v) => { const m = String(v ?? '').match(/(19\d{2}|20\d{2})/); return m ? m[1] : ''; };
const tmk = (v) => thn(v) ? thn(v) + '-01-01' : '';
const thnTampil = (v) => thn(v) || '-';
/** Masa kerja = tahun berjalan − tahun masuk (sama dengan kolom MASKER di daftar yayasan). */
function masaKerja(mulai, per) {
  const y = Number(thn(mulai)); if (!y) return { th: 0, bl: 0, bulan: 0, teks: '-' };
  const th = Math.max(0, Number(String(per || todayIso()).slice(0, 4)) - y);
  return { th, bl: 0, bulan: th * 12, teks: `${th} Thn` };
}
function usia(lahir, per) {
  if (!lahir) return null;
  const a = new Date(lahir + 'T00:00:00'), b = per ? new Date(per + 'T00:00:00') : new Date();
  let u = b.getFullYear() - a.getFullYear();
  if (b.getMonth() < a.getMonth() || (b.getMonth() === a.getMonth() && b.getDate() < a.getDate())) u--;
  return u;
}
/** Tambah n tahun (29 Feb → 28 Feb pada tahun non-kabisat). */
function addYears(iso, n) { const [y, m, d] = iso.split('-').map(Number), Y = y + n, last = new Date(Y, m, 0).getDate(); return `${Y}-${pad2(m)}-${pad2(Math.min(d, last))}`; }
/** Jadwal periodik dari TMT: ke = jumlah yang sudah dilalui; terakhir/berikutnya = tanggal jatuh tempo. */
function jadwal(tmt, interval, per) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(tmt || '')) || !(interval > 0)) return { ke: 0, terakhir: '', berikutnya: '' };
  per = per || todayIso(); let k = 0;
  while (addYears(tmt, (k + 1) * interval) <= per && k < 100) k++;
  return { ke: k, terakhir: k ? addYears(tmt, k * interval) : '', berikutnya: addYears(tmt, (k + 1) * interval) };
}
const initials = (n) => String(n || '?').replace(/^(dr|drs|hj|h|ir|prof)\.?\s+/gi, '').replace(/,.*$/, '').split(/\s+/).filter(Boolean).slice(0, 2).map(w => w[0]).join('').toUpperCase() || '?';
const hashCls = (s) => 'c' + ((String(s).split('').reduce((a, c) => a + c.charCodeAt(0), 0) % 4) + 1);
const debounce = (fn, ms) => { let t; return (...a) => { clearTimeout(t); t = setTimeout(() => fn(...a), ms); }; };
const uid = (p) => p + Date.now().toString(36).toUpperCase() + Math.random().toString(36).slice(2, 6).toUpperCase();
const clone = (o) => JSON.parse(JSON.stringify(o));
const maskNik = (n) => n ? String(n).slice(0, 4) + '••••••••' + String(n).slice(-4) : '-';
const isMasked = (n) => String(n || '').includes('•');
const num = (n) => Number(n || 0).toLocaleString('id-ID');
const fileSize = (b) => b > 1048576 ? (b / 1048576).toFixed(1) + ' MB' : Math.max(1, Math.round(b / 1024)) + ' KB';
const store = {
  get(k, def, session) { try { const v = (session ? sessionStorage : localStorage).getItem(k); return v === null ? def : JSON.parse(v); } catch (e) { return def; } },
  set(k, v, session) { try { (session ? sessionStorage : localStorage).setItem(k, JSON.stringify(v)); } catch (e) { /* kuota/privat */ } },
  del(k, session) { try { (session ? sessionStorage : localStorage).removeItem(k); } catch (e) { } }
};

// ════════════════════════ 1. LAPISAN API (REST JSON ke Apps Script) ════════════════════════
const CFG = window.APP_CONFIG || {};
const GAS_URL = String(CFG.GAS_URL || '').trim();
/** Placeholder ditolak (skill rahasia R1) → aplikasi berjalan dalam mode demo + pesan konfigurasi. */
const API_READY = /^https:\/\/script\.google\.com\/macros\/s\/[\w-]{20,}\/exec$/.test(GAS_URL) && !/GANTI|XXXX/i.test(GAS_URL);
let DEMO = !API_READY;
const READ_RE = /^(get|ping|crmRiwayat)/;   // aksi baca → boleh dideduplikasi
const _inflight = {}; let _writeEpoch = 0;
const API_STAT = { ms: null, v: '' };

function apiFetch_(fn, args) {
  const ctrl = typeof AbortController !== 'undefined' ? new AbortController() : null;
  const timer = ctrl ? setTimeout(() => ctrl.abort(), 120000) : null;
  return fetch(GAS_URL, {
    method: 'POST',
    headers: { 'Content-Type': 'text/plain;charset=utf-8' },   // WAJIB text/plain → tanpa preflight CORS
    body: JSON.stringify({ action: fn, args }),
    redirect: 'follow', signal: ctrl ? ctrl.signal : undefined
  }).then(res => {
    if (!res.ok) throw new Error('Server merespons ' + res.status);
    return res.json();
  }).catch(e => {
    if (e.name === 'AbortError') throw new Error('Server terlalu lama merespons. Coba lagi.');
    if (navigator.onLine === false) throw new Error('Tidak ada koneksi internet.');
    throw new Error(e.message && /JSON/.test(e.message) ? 'Respons server tidak valid — periksa deployment Web App (akses: Anyone).' : 'Gagal menghubungi server: ' + e.message);
  }).finally(() => timer && clearTimeout(timer));
}

/** Semua panggilan server lewat sini → Promise. Respons {success,data,message,code,ms,v}. */
function call(fn, ...args) {
  const done = (r) => {
    if (!r) throw new Error('Server tidak memberi respons.');
    if (r.ms !== undefined) { API_STAT.ms = r.ms; API_STAT.v = r.v || ''; }
    if (!r.success) {
      const e = new Error(r.message || 'Terjadi kesalahan.'); e.code = r.code; e.fields = r.fields;
      if (r.code === 'AUTH') onAuthExpired();
      throw e;
    }
    return r;
  };
  if (DEMO) return new Promise((resolve, reject) => setTimeout(() => { try { resolve(done(Demo.run(fn, args))); } catch (e) { reject(e); } }, 250 + Math.random() * 350));
  const isRead = READ_RE.test(fn);
  if (!isRead) { _writeEpoch++; return apiFetch_(fn, args).then(done); }
  const key = _writeEpoch + '|' + fn + '|' + JSON.stringify(args);
  if (_inflight[key]) return _inflight[key];               // permintaan kembar menumpang promise yang sama
  const p = apiFetch_(fn, args).then(done);
  _inflight[key] = p;
  p.then(() => delete _inflight[key], () => delete _inflight[key]);
  return p;
}

// ════════════════════════ 2. STATE ════════════════════════
const ROLE = { SUPER: 'Super Admin', ADMIN: 'Admin Unit', KEPALA: 'Kepala Unit', PEMBINA: 'Pembina/Pengawas', PEGAWAI: 'Pegawai' };
const S = {
  token: null, data: null, route: { page: null, params: {} }, history: [],
  ui: (u => (u.navV !== 3 && (u.mini = false, u.navV = 3, u.navOpen = { master: true, u: {} }), u))(store.get('simpeg_ui', { unit: 'ALL', pageSize: 20, mini: false, navV: 3, navOpen: { master: true, u: {} } })),
  list: { q: '', unit: '', jabatan: '', status: '', aktif: 'Aktif', jadwal: '', sort: 'Nama_Lengkap', dir: 1, page: 1, selected: new Set() },
  req: { status: 'Menunggu', q: '', unit: '', selected: new Set() },
  form: null, imp2: null, cari: { nama: '', unit: '', kategori: '', status: '', gol: '', mkMin: '', mkMax: '', mk20: '', pensiun: '', berkala: '', kp: '', dari: '', sampai: '', aktif: 'Aktif', sort: 'nama', limit: 50 }, profilTab: 'pribadi', fotos: {}, revealed: new Set(), charts: {}, pending: 0, logs: null,
  lap: { periode: null, unit: 'ALL', jenis: 'rekap', snapId: '', tampilNik: false, perUnit: true, lingkup: 'bulan', bulan: new Date().getMonth() + 1, tahun: new Date().getFullYear() }, masterTab: 'unit', imp: null, notif: { tab: 'antrian', data: null, q: '', st: '', seg: '', wa: '' }
};
const role = () => (S.data && S.data.user.role) || '';
const isSA = () => role() === ROLE.SUPER;
const canEdit = () => role() === ROLE.SUPER || role() === ROLE.ADMIN;
const canVerify = () => role() === ROLE.SUPER || role() === ROLE.KEPALA;
const canReport = () => role() !== ROLE.PEGAWAI;
const canSnapshot = () => canEdit();
const setting = (k) => (S.data.settings || {})[k] || '';
const intBerkala = () => Number(setting('Interval_Berkala')) || 2;
const intPangkat = () => Number(setting('Interval_Pangkat')) || 4;
/** Hanya pegawai tetap (GT & KT, atau status dengan Hak_Berkala = Ya) yang mendapat jadwal berkala & kenaikan pangkat. */
const hakBerkala = (kode) => { const r = S.data.statusKepegawaian.find(s => s.Kode === kode); return r && String(r.Hak_Berkala || '') !== '' ? r.Hak_Berkala === 'Ya' : ['GT', 'KT'].includes(kode); };
const dasarJadwal = (p) => p.TMT_Tetap || p.Tanggal_Mulai_Kerja;
const NA = { ke: 0, terakhir: '', berikutnya: '', na: true };
// ── Golongan: awal dari pendidikan saat diangkat GT/KT, naik 1 tingkat tiap kenaikan pangkat ──
const GOLONGAN = ['I/a', 'I/b', 'I/c', 'I/d', 'II/a', 'II/b', 'II/c', 'II/d', 'III/a', 'III/b', 'III/c', 'III/d', 'IV/a', 'IV/b', 'IV/c', 'IV/d', 'IV/e'];
const PANGKAT = ['Juru Muda', 'Juru Muda Tk. I', 'Juru', 'Juru Tk. I', 'Pengatur Muda', 'Pengatur Muda Tk. I', 'Pengatur', 'Pengatur Tk. I', 'Penata Muda', 'Penata Muda Tk. I', 'Penata', 'Penata Tk. I', 'Pembina', 'Pembina Tk. I', 'Pembina Utama Muda', 'Pembina Utama Madya', 'Pembina Utama'];
const JENJANG = [['SD', 'SD/MI'], ['SMP', 'SMP/MTs'], ['SMA', 'SMA/SMK/MA'], ['D1', 'D1'], ['D2', 'D2'], ['D3', 'D3'], ['D4', 'D4'], ['S1', 'S1'], ['S2', 'S2'], ['S3', 'S3']];
function jenjangOf(v) {
  const s = String(v || '').toUpperCase().replace(/[\s.\-]/g, '');
  if (!s) return '';
  if (/S3|DOKTOR/.test(s)) return 'S3'; if (/S2|MAGISTER|PASCA/.test(s)) return 'S2'; if (/D4|DIV(?!I)/.test(s)) return 'D4';
  if (/S1|SARJANA/.test(s)) return 'S1'; if (/D3|DIII/.test(s)) return 'D3'; if (/D2|DII/.test(s)) return 'D2'; if (/D1|DI/.test(s)) return 'D1';
  if (/SMA|SMK|SLTA|SMU|STM|SMEA|^MA$|MAN/.test(s)) return 'SMA'; if (/SMP|SLTP|MTS/.test(s)) return 'SMP'; if (/SD|^MI$/.test(s)) return 'SD';
  return '';
}
function golOf(v) {
  const m = String(v || '').trim().toUpperCase().replace(/\s+/g, '').match(/^(IV|III|II|I|[1-4])\/?([A-E])$/);
  if (!m) return '';
  const g = ({ 1: 'I', 2: 'II', 3: 'III', 4: 'IV' }[m[1]] || m[1]) + '/' + m[2].toLowerCase();
  return GOLONGAN.includes(g) ? g : '';
}
const golStep = (g, n) => { const i = GOLONGAN.indexOf(g); return i < 0 ? '' : GOLONGAN[Math.max(0, Math.min(GOLONGAN.length - 1, i + n))]; };
const pangkatNama = (g) => PANGKAT[GOLONGAN.indexOf(g)] || '';
function golAwalMap() {
  const map = {};
  String(setting('Golongan_Awal') || 'SD=I/a;SMP=I/a;SMA=II/a;D1=II/a;D2=II/a;D3=II/a;D4=III/a;S1=III/a;S2=IV/a;S3=IV/a').split(/[;,\n]/).forEach(pair => {
    const [k, v] = pair.split('='); if (v) map[jenjangOf(k) || k.trim().toUpperCase()] = golOf(v);
  });
  return map;
}
const golAwal = (p) => golAwalMap()[jenjangOf(p.Jenjang_JP)] || '';
/** { hak, awal, kini, berikutnya, pangkat, manual }. GTT/KTT/PHL: kini = kode status (belum bergolongan). */
function golongan(p, per) {
  if (!hakBerkala(p.Status_Kepegawaian)) return { hak: false, awal: '', kini: p.Status_Kepegawaian || '-', berikutnya: '', pangkat: '', manual: false };
  const awal = golAwal(p), manual = golOf(p.Pangkat_Golongan), ke = jadwal(dasarJadwal(p), intPangkat(), per).ke;
  // Koreksi manual berlaku per TMT_Golongan, lalu tetap naik 1 tingkat di setiap kenaikan pangkat (4 tahunan)
  const jangkar = p.TMT_Golongan || String(p.Diperbarui || '').slice(0, 10) || todayIso();
  const kini = manual ? golStep(manual, ke - jadwal(dasarJadwal(p), intPangkat(), /^\d{4}-\d{2}-\d{2}$/.test(jangkar) ? jangkar : todayIso()).ke) : (awal ? golStep(awal, ke) : '');
  return { hak: true, awal, kini, berikutnya: kini ? golStep(kini, 1) : '', pangkat: pangkatNama(kini), manual: !!manual };
}
/** Guru = jabatan berkategori Guru (termasuk Kepala & Wakil Kepala Sekolah) ATAU berstatus GT/GTT; selain itu karyawan. */
function kategori(p) { const j = S.data.jabatan.find(x => x.ID_Jabatan === p.Jabatan_ID); return (j && /guru/i.test(j.Kategori)) || /^GT/.test(p.Status_Kepegawaian || '') ? 'Guru' : 'Karyawan'; }
/** Pensiun guru 60 th / karyawan 58 th; tanggal pensiun = tanggal & bulan lahir pada tahun mencapai batas usia. */
function pensiun(p) {
  const kat = kategori(p), batas = Number(setting(kat === 'Guru' ? 'Usia_Pensiun_Guru' : 'Usia_Pensiun_Karyawan')) || (kat === 'Guru' ? 60 : 58);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(p.Tanggal_Lahir || '')) return { kategori: kat, batas, tanggal: '', sisa: null };
  const tgl = addYears(p.Tanggal_Lahir, batas);
  return { kategori: kat, batas, tanggal: tgl, sisa: daysBetween(todayIso(), tgl) };
}
function sisaTeks(hari) {
  if (hari === null || hari === undefined) return '-';
  if (hari <= 0) return 'sudah lewat ' + (hari === 0 ? 'hari ini' : Math.floor(-hari / 30.44) + ' bln');
  const bln = Math.floor(hari / 30.44); return bln >= 12 ? `${Math.floor(bln / 12)} th ${bln % 12} bln lagi` : bln >= 1 ? `${bln} bln lagi` : `${hari} hari lagi`;
}
const golText = (g) => g.hak ? (g.kini ? `${g.kini}${g.pangkat ? ' — ' + g.pangkat : ''}` : 'Belum dapat dihitung (isi pendidikan)') : `${g.kini} (belum diangkat tetap)`;
const berkala = (p, per) => hakBerkala(p.Status_Kepegawaian) ? jadwal(dasarJadwal(p), intBerkala(), per) : NA;
const pangkat = (p, per) => hakBerkala(p.Status_Kepegawaian) ? jadwal(dasarJadwal(p), intPangkat(), per) : NA;

const unitById = (id) => S.data.units.find(u => u.ID_Unit === id);
/** Hanya unit aktif (10 unit sekolah + Non-Pendidikan) yang ditampilkan di pilihan, dashboard, dan laporan. */
const activeUnits = () => S.data.units.filter(u => u.Status !== 'Nonaktif');
const unitName = (id) => (unitById(id) || {}).Nama_Unit || id || '-';
const jabName = (id) => (S.data.jabatan.find(j => j.ID_Jabatan === id) || {}).Nama_Jabatan || id || '-';
const statusName = (k) => (S.data.statusKepegawaian.find(s => s.Kode === k) || {}).Nama_Status || k || '-';
const statusKontrak = (k) => (S.data.statusKepegawaian.find(s => s.Kode === k) || {}).Berkontrak === 'Ya';
const pegById = (id) => S.data.pegawai.find(p => p.ID_Pegawai === id);
const myUnits = () => { const u = S.data.user.units || []; return u.includes('ALL') ? activeUnits().map(x => x.ID_Unit) : u; };
const inGlobalUnit = (p) => S.ui.unit === 'ALL' || p.Unit_ID === S.ui.unit;
const activePeg = () => S.data.pegawai.filter(p => p.Status_Aktif === 'Aktif' && inGlobalUnit(p));

function persist() {
  if (!S.data) return;
  store.set('simpeg_cache', { email: S.data.user.email, ts: Date.now(), data: S.data }, true);
}
function saveUi() { store.set('simpeg_ui', S.ui); }

// ════════════════════════ 3. SINKRONISASI & OPTIMISTIC UI ════════════════════════
function syncState(delta, failed) {
  S.pending = Math.max(0, S.pending + delta);
  const chip = $('#syncChip'); if (!chip) return;
  chip.classList.toggle('busy', S.pending > 0); chip.classList.toggle('err', !!failed && S.pending === 0);
  chip.innerHTML = S.pending > 0 ? `<i class="bi bi-arrow-repeat"></i><span>Menyinkronkan ${S.pending}…</span>`
    : failed ? '<i class="bi bi-cloud-slash"></i><span>Sinkronisasi gagal</span>' : '<i class="bi bi-cloud-check"></i><span>Tersinkron</span>';
  $('#footSync').textContent = S.pending > 0 ? 'Menyimpan ke server…' : 'Sinkron terakhir: ' + new Date().toLocaleTimeString('id-ID', { hour: '2-digit', minute: '2-digit' }) + ' WIB' + (API_STAT.ms !== null ? ` • server ${API_STAT.ms} ms • API v${API_STAT.v}` : '');
}

/**
 * Pola optimistic: snapshot → ubah state & render instan → kirim ke server di latar.
 * Gagal → kembalikan snapshot, render ulang, tampilkan alasan.
 */
function optimistic({ keys, apply, request, success, failure, okMsg }) {
  const snap = {}; keys.forEach(k => snap[k] = clone(S.data[k]));
  apply(); persist(); rerender();
  if (okMsg) toast(okMsg, 'ok');
  syncState(1);
  return request().then(r => {
    if (success) success(r);
    persist(); syncState(-1); rerender();
    return r;
  }).catch(err => {
    keys.forEach(k => S.data[k] = snap[k]);
    persist(); syncState(-1, true); rerender();
    toast(err.message || 'Gagal menyimpan ke server. Perubahan dibatalkan.', 'err');
    if (failure) failure(err);
    throw err;
  });
}

/** Muat ulang data dari server tanpa mengganggu pengguna (stale-while-revalidate). */
function refreshData(silent) {
  if (!S.token) return Promise.resolve();
  if (!silent) syncState(1);
  return call('getBootstrap', S.token).then(r => {
    if (S.pending > (silent ? 0 : 1)) { if (!silent) syncState(-1); return; } // jangan timpa perubahan yang sedang dikirim
    S.data = r.data; persist(); applyUser();
    if (!silent) syncState(-1);
    if (!(S.route.page === 'form' && S.form && S.form.dirty)) rerender();
  }).catch(e => { if (!silent) { syncState(-1, true); toast(e.message, 'err'); } });
}

// ════════════════════════ 4. KOMPONEN UI ════════════════════════
function toast(msg, type = 'ok', action) {
  const icon = { ok: 'bi-check-circle-fill', err: 'bi-exclamation-octagon-fill', warn: 'bi-exclamation-triangle-fill', info: 'bi-info-circle-fill' }[type] || 'bi-info-circle-fill';
  const el = document.createElement('div');
  el.className = 'toast ' + type; el.setAttribute('role', type === 'err' ? 'alert' : 'status');
  el.innerHTML = `<i class="bi ${icon}"></i><div>${esc(msg)}</div>`;
  if (action) {
    const a = document.createElement(action.href ? 'a' : 'button');
    a.className = 't-act'; a.textContent = action.label;
    if (action.href) { a.href = action.href; a.target = '_blank'; a.rel = 'noopener'; } else a.onclick = action.onClick;
    el.appendChild(a);
  }
  $('#toastWrap').appendChild(el);
  setTimeout(() => { el.classList.add('out'); setTimeout(() => el.remove(), 250); }, type === 'err' ? 7000 : action ? 8000 : 3200);
}

let modalOnClose = null, lastFocus = null;
function openModal({ title, body, foot = '', wide = false, full = false, onClose = null }) {
  lastFocus = document.activeElement;
  $('#modalTitle').textContent = title;
  $('#modalBody').innerHTML = body;
  $('#modalFoot').innerHTML = foot;
  $('#modal').className = 'modal' + (wide ? ' wide' : '') + (full ? ' full' : '');
  $('#modalBackdrop').hidden = false;
  modalOnClose = onClose;
  setTimeout(() => { const f = $('#modalBody input, #modalBody select, #modalBody textarea, #modalFoot .btn-primary'); if (f) f.focus(); }, 30);
}
function closeModal() {
  if ($('#modalBackdrop').hidden) return;
  $('#modalBackdrop').hidden = true; $('#modalBody').innerHTML = '';
  if (modalOnClose) { const f = modalOnClose; modalOnClose = null; f(); }
  if (lastFocus && lastFocus.focus) lastFocus.focus();
}
function confirmDialog({ title, message, okLabel = 'Ya, lanjutkan', cancelLabel = 'Batal', danger = false, input = null }) {
  return new Promise(resolve => {
    openModal({
      title,
      body: `<p class="muted" style="margin-top:0">${message}</p>` + (input ? `<div class="field"><label for="cfInput">${esc(input.label)}${input.required ? ' <span class="req">*</span>' : ''}</label><textarea id="cfInput" class="input" rows="3" placeholder="${esc(input.placeholder || '')}"></textarea><div class="field-err">Wajib diisi.</div></div>` : ''),
      foot: `<button class="btn btn-outline" data-close-modal>${esc(cancelLabel)}</button><button class="btn ${danger ? 'btn-danger' : 'btn-primary'}" id="cfOk">${esc(okLabel)}</button>`,
      onClose: () => resolve(null)
    });
    $('#cfOk').onclick = () => {
      const v = input ? $('#cfInput').value.trim() : true;
      if (input && input.required && !v) { $('#cfInput').closest('.field').classList.add('invalid'); return; }
      modalOnClose = null; closeModal(); resolve(v);
    };
  });
}
function badgeStatusAktif(s) { return s === 'Aktif' ? '<span class="badge dot b-ok">Aktif</span>' : '<span class="badge dot b-bad">Nonaktif</span>'; }
function badgeStatusKep(k) { return `<span class="badge ${statusKontrak(k) ? 'b-warn' : 'b-info'}" title="${esc(statusName(k))}">${esc(k || '-')}</span>`; }
function avatarHtml(p, cls = '') {
  const foto = S.fotos[p.ID_Pegawai];
  return `<span class="avatar ${cls} ${hashCls(p.Nama_Lengkap)}" data-foto="${esc(p.ID_Pegawai)}">${foto ? `<img src="${foto}" alt="">` : esc(initials(p.Nama_Lengkap))}</span>`;
}
function sensitive(p, field) {
  const v = p[field];
  if (!v) return '<span class="muted-3">-</span>';
  if (field === 'NIK') {
    if (isMasked(v)) return `<span class="sens mono">${esc(v)}</span>`;
    const key = p.ID_Pegawai + ':NIK', on = S.revealed.has(key);
    return `<span class="sens mono">${esc(on ? v : maskNik(v))}<button data-act="reveal" data-id="${esc(p.ID_Pegawai)}" data-f="NIK" aria-label="${on ? 'Sembunyikan' : 'Tampilkan'} NIK"><i class="bi ${on ? 'bi-eye-slash' : 'bi-eye'}"></i></button></span>`;
  }
  return esc(v);
}
function emptyState(icon, title, sub = '') { return `<div class="empty"><i class="bi ${icon}"></i><div style="font-weight:600;color:var(--text)">${esc(title)}</div>${sub ? `<div class="caption mt-sm">${sub}</div>` : ''}</div>`; }
function optionList(items, val, valKey, labelKey, placeholder) {
  return (placeholder ? `<option value="">${esc(placeholder)}</option>` : '') + items.map(i => `<option value="${esc(i[valKey])}" ${String(i[valKey]) === String(val) ? 'selected' : ''}>${esc(i[labelKey])}</option>`).join('');
}
function downloadBase64(b64, mime, name) {
  const bin = atob(b64), arr = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) arr[i] = bin.charCodeAt(i);
  const url = URL.createObjectURL(new Blob([arr], { type: mime }));
  const a = document.createElement('a'); a.href = url; a.download = name; document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 60000);
  return url;
}
function btnBusy(btn, busy, label) {
  if (!btn) return;
  if (busy) { btn.dataset.html = btn.innerHTML; btn.disabled = true; btn.innerHTML = `<span class="spinner"></span> ${esc(label || 'Memproses…')}`; }
  else { btn.disabled = false; if (btn.dataset.html) btn.innerHTML = btn.dataset.html; }
}

// ════════════════════════ 5. AUTENTIKASI & BOOT ════════════════════════
const MODE_DARURAT = () => location.hash === '#darurat';
function showLogin() {
  $('#bootScreen').hidden = true; $('#appShell').hidden = true; $('#viewLogin').hidden = false;
  $('#demoBtn').hidden = !DEMO;
  $('#cfgWarn').hidden = API_READY;
  const d = MODE_DARURAT();
  $('#loginTitle').textContent = d ? 'Akses Darurat' : 'Masuk';
  $('#loginLead').textContent = d ? 'Khusus keadaan darurat. Setiap percobaan tercatat di log; 5× salah → terkunci 15 menit.' : 'Gunakan email dan kata sandi yang diberikan Super Admin.';
  $('#loginEmailLbl').firstChild.textContent = d ? 'Nama pengguna ' : 'Email ';
  $('#loginEmail').type = d ? 'text' : 'email'; $('#loginEmail').placeholder = d ? 'darurat' : 'nama@yayasan.sch.id';
  setTimeout(() => $('#loginEmail').focus(), 50);
}
function onAuthExpired() {
  if (!S.token) return;
  S.token = null; store.del('simpeg_token'); store.del('simpeg_cache', true);
  toast('Sesi berakhir. Silakan masuk kembali.', 'warn');
  showLogin();
}
function doLogin(email, pass) {
  const btn = $('#loginBtn'), err = $('#loginError');
  err.hidden = true; btnBusy(btn, true, 'Memeriksa…');
  call(MODE_DARURAT() ? 'loginDarurat' : 'login', email, pass).then(r => {
    S.token = r.data.token; store.set('simpeg_token', S.token);
    return call('getBootstrap', S.token).then(b => {
      S.data = b.data; persist(); enterApp();
      toast(`Selamat datang, ${S.data.user.nama}.`, 'ok');
      if (r.data.mustChange) setTimeout(() => openChangePassword(true), 400);
      if (r.data.darurat) { history.replaceState(null, '', location.pathname + location.search); toast('Anda masuk dengan akses darurat — segera ganti sandinya di Notifikasi & Keamanan.', 'warn'); }
    });
  }).catch(e => { err.textContent = e.message; err.hidden = false; })
    .finally(() => btnBusy(btn, false));
}
function doLogout(semua) {
  const t = S.token;
  S.token = null; S.data = null; store.del('simpeg_token'); store.del('simpeg_cache', true);
  Object.values(S.charts).forEach(c => c && c.destroy && c.destroy()); S.charts = {};
  if (t) call('logout', t, semua === true).catch(() => { });
  showLogin(); $('#loginPass').value = '';
}
function openChangePassword(force) {
  openModal({
    title: force ? 'Ganti kata sandi sementara' : 'Ganti kata sandi',
    body: `${force ? '<div class="banner gold"><div class="b-ico"><i class="bi bi-key"></i></div><div>Demi keamanan, ganti kata sandi sementara Anda sebelum melanjutkan.</div></div>' : ''}
      <div class="field"><label for="cpOld">Kata sandi saat ini <span class="req">*</span></label><input id="cpOld" type="password" class="input" autocomplete="current-password"></div>
      <div class="field"><label for="cpNew">Kata sandi baru <span class="req">*</span></label><input id="cpNew" type="password" class="input" autocomplete="new-password"><div class="hint">Minimal 8 karakter, memuat huruf dan angka.</div></div>
      <div class="field"><label for="cpNew2">Ulangi kata sandi baru <span class="req">*</span></label><input id="cpNew2" type="password" class="input" autocomplete="new-password"><div class="field-err">Kata sandi tidak sama.</div></div>
      <div class="form-error" id="cpErr" hidden></div>`,
    foot: `${force ? '' : '<button class="btn btn-outline" data-close-modal>Batal</button>'}<button class="btn btn-primary" id="cpSave">Simpan kata sandi</button>`
  });
  $('#cpSave').onclick = () => {
    const o = $('#cpOld').value, n = $('#cpNew').value, n2 = $('#cpNew2').value;
    $('#cpNew2').closest('.field').classList.toggle('invalid', n !== n2);
    if (n !== n2) return;
    btnBusy($('#cpSave'), true);
    call('changePassword', S.token, o, n).then(r => { if (r.data && r.data.token) { S.token = r.data.token; store.set('simpeg_token', S.token); } closeModal(); toast(r.message, 'ok'); })
      .catch(e => { $('#cpErr').textContent = e.message; $('#cpErr').hidden = false; btnBusy($('#cpSave'), false); });
  };
}

function boot() {
  const theme = store.get('simpeg_theme_v', null);
  if (theme) document.documentElement.setAttribute('data-theme', theme);
  updateThemeIcon();
  if (S.ui.mini) document.body.classList.add('nav-mini');
  S.token = store.get('simpeg_token', null);
  const cache = store.get('simpeg_cache', null, true);
  if (S.token && cache && cache.data) {
    // Render instan dari cache sesi, lalu revalidasi di latar
    S.data = cache.data; enterApp(); refreshData(true);
  } else if (S.token) {
    call('getBootstrap', S.token).then(b => { S.data = b.data; persist(); enterApp(); }).catch(() => showLogin());
  } else showLogin();
  // Polling adaptif (scale turbo): 60 dtk saat aktif, 5 mnt saat diam, berhenti saat tab tersembunyi
  let aktif = Date.now(), terakhir = Date.now();
  ['click', 'keydown', 'scroll', 'touchstart'].forEach(ev => document.addEventListener(ev, () => { aktif = Date.now(); }, { passive: true }));
  document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible' && S.token && !DEMO && Date.now() - terakhir > 60000) { terakhir = Date.now(); refreshData(true); } });
  setInterval(() => {
    if (!S.token || DEMO || document.visibilityState !== 'visible' || S.pending > 0) return;
    const jeda = Date.now() - aktif < 120000 ? 60000 : 300000;
    if (Date.now() - terakhir >= jeda) { terakhir = Date.now(); refreshData(true); }
  }, 15000);
}

// ════════════════════════ 6. SHELL, MENU & ROUTER ════════════════════════
function menuFor(r) {
  const m = {
    [ROLE.SUPER]: [['g', 'Menu Utama Kepegawaian'], ['dashboard', 'Dashboard', 'bi-grid-1x2'], ['tree'], ['cari', 'Pencarian Data Pegawai', 'bi-search', ''], ['angkat'], ['laporan', 'Laporan Data Pegawai', 'bi-file-earmark-text'],
      ['g', 'Administrasi Sistem'], ['pengguna', 'Kelola Pengguna', 'bi-shield-check'], ['notif', 'Notifikasi & CRM', 'bi-whatsapp'], ['log', 'Log Aktivitas', 'bi-clock-history'], ['master', 'Master & Pengaturan', 'bi-sliders']],
    [ROLE.ADMIN]: [['g', 'Menu Utama Kepegawaian'], ['dashboard', 'Dashboard', 'bi-grid-1x2'], ['tree'], ['cari', 'Pencarian Data Pegawai', 'bi-search', ''], ['angkat'], ['laporan', 'Laporan Data Pegawai', 'bi-file-earmark-text'], ['g', 'Komunikasi'], ['notif', 'Notifikasi & CRM', 'bi-whatsapp']],
    [ROLE.KEPALA]: [['g', 'Menu Utama Kepegawaian'], ['dashboard', 'Dashboard', 'bi-grid-1x2'], ['tree'], ['cari', 'Pencarian Data Pegawai', 'bi-search', ''], ['angkat'], ['laporan', 'Laporan Data Pegawai', 'bi-file-earmark-text']],
    [ROLE.PEMBINA]: [['g', 'Menu Utama Kepegawaian'], ['dashboard', 'Dashboard', 'bi-grid-1x2'], ['tree'], ['cari', 'Pencarian Data Pegawai', 'bi-search', ''], ['angkat'], ['laporan', 'Laporan Data Pegawai', 'bi-file-earmark-text']],
    [ROLE.PEGAWAI]: [['g', 'Layanan Mandiri'], ['profil', 'Profil Saya', 'bi-person-badge'], ['pengajuan', 'Pengajuan Saya', 'bi-arrow-repeat']]
  };
  return m[r] || [];
}
function landingPage() { return role() === ROLE.PEGAWAI ? ['profil', { id: S.data.user.idPegawai }] : ['dashboard', {}]; }

function applyUser() {
  const u = S.data.user;
  $('#userName').textContent = u.nama; $('#userRole').textContent = u.role; $('#userAvatar').textContent = initials(u.nama);
  $('#ddMyProfile').hidden = !u.idPegawai || role() === ROLE.PEGAWAI;
  // Pemilih unit global
  const units = (isSA() || role() === ROLE.PEMBINA) ? activeUnits() : activeUnits().filter(x => myUnits().includes(x.ID_Unit));
  if (!units.some(x => x.ID_Unit === S.ui.unit)) S.ui.unit = 'ALL';
  $('#globalUnit').innerHTML = `<option value="ALL">${units.length > 1 ? 'Semua Unit' : 'Unit Saya'}</option>` + optionList(units, S.ui.unit, 'ID_Unit', 'Nama_Unit');
  $('#unitPickerWrap').style.display = role() === ROLE.PEGAWAI ? 'none' : '';
  renderNav();
}
function pendingCount() { return S.data.pengajuan.filter(r => r.Status === 'Menunggu' && r.Kategori !== KAT_ANGKAT).length; }
/** Unit terkunci: halaman dibuka dari menu sebuah unit (TK, SD, …) → isi dibatasi hanya unit itu. */
function lockedUnit() { const p = S.route && S.route.params; return p && p.unit ? p.unit : ''; }
const lockBadge = (u) => `<span class="lock-badge" title="Dibatasi hanya untuk unit ini"><i class="bi bi-lock-fill"></i> Khusus unit ${esc(unitName(u))}</span>`;
/** Unit yang tampil di pohon menu Master Data (urut sesuai master unit). */
function navUnits() { return activeUnits().filter(u => isSA() || role() === ROLE.PEMBINA || myUnits().includes(u.ID_Unit)); }
function pendingByUnit() { const m = {}; S.data.pengajuan.forEach(r => { if (r.Status !== 'Menunggu' || r.Kategori === KAT_ANGKAT) return; const p = pegById(r.ID_Pegawai); if (p) m[p.Unit_ID] = (m[p.Unit_ID] || 0) + 1; }); return m; }
/** Sub-menu tiap unit sesuai hak peran. */
function unitSubMenu() {
  const out = [];
  if (canEdit()) out.push(['form', 'Tambah Data Pegawai', 'bi-person-plus'], ['impor', 'Impor Data Pegawai', 'bi-file-earmark-arrow-up']);
  if (canEdit()) out.push(['pengajuan', 'Pengajuan Perubahan Data', 'bi-arrow-repeat']);
  out.push(['cari', 'Pencarian Data', 'bi-search']);
  return out;
}
function navTreeHtml() {
  const NO = S.ui.navOpen || (S.ui.navOpen = { master: true, u: {} }), pend = canEdit() ? pendingByUnit() : {}, totPend = Object.values(pend).reduce((a, b) => a + b, 0);
  const sub = unitSubMenu();
  return `<div class="nav-tree">
    <div class="nav-row"><button class="nav-item nav-parent" data-nav="pegawai" data-unit="" title="Master Data (semua unit)"><i class="bi bi-people"></i><span>Master Data</span>${totPend ? `<b class="count">${totPend}</b>` : ''}</button>
      <button class="nav-caret ${NO.master ? 'open' : ''}" data-tree="master" aria-label="Buka/tutup daftar unit" aria-expanded="${NO.master}"><i class="bi bi-chevron-down"></i></button></div>
    <div class="nav-sub" ${NO.master ? '' : 'hidden'}>${navUnits().map(u => `
      <div class="nav-row"><button class="nav-item nav-unit" data-nav="pegawai" data-unit="${esc(u.ID_Unit)}" title="Data pegawai ${esc(u.Nama_Unit)}"><span class="u-dot"></span><span>${esc(u.Nama_Unit)}</span>${pend[u.ID_Unit] ? `<b class="count">${pend[u.ID_Unit]}</b>` : ''}</button>
        <button class="nav-caret ${NO.u[u.ID_Unit] ? 'open' : ''}" data-tree="${esc(u.ID_Unit)}" aria-label="Menu ${esc(u.Nama_Unit)}" aria-expanded="${!!NO.u[u.ID_Unit]}"><i class="bi bi-chevron-down"></i></button></div>
      <div class="nav-sub2" ${NO.u[u.ID_Unit] ? '' : 'hidden'}>${sub.map(x => `<button class="nav-item nav-leaf" data-nav="${x[0]}" data-unit="${esc(u.ID_Unit)}"><i class="bi ${x[2]}"></i><span>${x[1]}</span>${x[0] === 'pengajuan' && pend[u.ID_Unit] ? `<b class="count">${pend[u.ID_Unit]}</b>` : ''}</button>`).join('')}</div>`).join('')}
    </div></div>`;
}
/** Cabang menu "Pengangkatan GT dan KT" (di bawah Pencarian). */
function angkatNavHtml() {
  const NO = S.ui.navOpen || (S.ui.navOpen = { master: true, u: {} }), open = NO.angkat !== false, n = angkatMenunggu().length;
  const cnt = n ? `<b class="count">${n}</b>` : '';
  return `<div class="nav-tree">
    <div class="nav-row"><button class="nav-item nav-parent ${/^angkat/.test(S.route.page || '') ? 'within' : ''}" data-tree="angkat" title="Pengangkatan GT dan KT" aria-expanded="${open}"><i class="bi bi-award"></i><span>Pengangkatan GT dan KT</span>${open ? '' : cnt}</button>
      <button class="nav-caret ${open ? 'open' : ''}" data-tree="angkat" aria-label="Buka/tutup menu pengangkatan" aria-expanded="${open}"><i class="bi bi-chevron-down"></i></button></div>
    <div class="nav-sub" ${open ? '' : 'hidden'}>
      <button class="nav-item nav-leaf" data-nav="angkatOto" title="Pengangkatan otomatis setelah ${masaAngkat()} tahun"><i class="bi bi-hourglass-split"></i><span>GT dan KT (${masaAngkat()} Tahun)</span></button>
      <button class="nav-item nav-leaf" data-nav="angkatUsul" title="Usulan pengangkatan dari sekolah/unit"><i class="bi bi-send"></i><span>GT dan KT (Pengajuan dari Sekolah)</span>${cnt}</button></div></div>`;
}
/** Warna tetap per status kepegawaian (sama di seluruh aplikasi). */
const STATUS_WARNA = { GT: { bg: '#19B5A1', tx: '#fff' }, GTT: { bg: '#F47B6B', tx: '#fff' }, KT: { bg: '#1F7FC4', tx: '#fff' }, KTT: { bg: '#F5C443', tx: '#4A3500' }, PHL: { bg: '#8B5CC7', tx: '#fff' } };
const STATUS_URUT = ['GT', 'GTT', 'KT', 'KTT', 'PHL'];
const statusWarna = (k) => STATUS_WARNA[k] || { bg: '#64748B', tx: '#fff' };
const statusUrut = (k) => { const i = STATUS_URUT.indexOf(k); return i < 0 ? 99 : i; };
function renderNav() {
  const items = menuFor(role()), cnt = pendingCount();
  $('#sideNav').innerHTML = items.map(i => i[0] === 'g' ? `<div class="nav-group">${esc(i[1])}</div>` : i[0] === 'tree' ? navTreeHtml() : i[0] === 'angkat' ? angkatNavHtml()
    : `<button class="nav-item" data-nav="${i[0]}"${i[3] !== undefined ? ` data-unit="${i[3]}"` : ''} title="${esc(i[1])}"><i class="bi ${i[2]}"></i><span>${esc(i[1])}</span>${i[0] === 'pengajuan' && cnt && canEdit() ? `<b class="count">${cnt}</b>` : ''}</button>`).join('');
  const links = items.flatMap(i => i[0] === 'tree' ? [['pegawai', 'Pegawai', 'bi-people', '']] : i[0] === 'angkat' ? [['angkatOto', 'Pengangkatan', 'bi-award']] : i[0] === 'g' || i[0] === 'form' ? [] : [i]);
  const bottom = links.length > 5 ? links.slice(0, 4).concat([['more', 'Lainnya', 'bi-three-dots']]) : links;
  const short = { 'Pencarian Data Pegawai': 'Pencarian', 'Laporan Data Pegawai': 'Laporan', 'Pengangkatan': 'Angkat' };
  $('#bottomNav').innerHTML = bottom.map(i => `<button data-nav="${i[0]}"${i[3] !== undefined ? ` data-unit="${i[3]}"` : ''}><i class="bi ${i[2]}"></i><span>${esc(short[i[1]] || (i[1].split(' ')[0] === 'Data' ? 'Pegawai' : i[1].split(' ')[0]))}</span>${i[0] === 'pengajuan' && cnt && canEdit() ? `<b class="count">${cnt}</b>` : ''}</button>`).join('');
  markActiveNav();
  const alerts = computeAlerts();
  $('#bellDot').hidden = !(alerts.items.length || (canEdit() && cnt) || (isSA() && angkatMenunggu().length));
}
/** Unit yang sedang "dibuka" dari menu (untuk menandai item aktif di pohon). */
function routeUnit() {
  const r = S.route, pg = r.page;
  if (r.params && r.params.unit !== undefined) return r.params.unit;
  if (pg === 'pegawai' || pg === 'impor') return S.list.unit || '';
  if (pg === 'cari') return S.cari.unit || '';
  if (pg === 'pengajuan') return S.req.unit || '';
  if (pg === 'profil' && r.params && r.params.id) return (pegById(r.params.id) || {}).Unit_ID || '';
  if (pg === 'form' && S.form) return S.form.values.Unit_ID || '';
  return '';
}
function markActiveNav() {
  const p = S.route.page === 'impor' && !lockedUnit() ? 'pegawai' : S.route.page === 'profil' && role() !== ROLE.PEGAWAI ? 'pegawai' : S.route.page === 'form' && S.form && !S.form.isNew ? 'pegawai' : S.route.page;
  const un = routeUnit();
  $$('[data-nav]').forEach(b => {
    const hasU = b.dataset.unit !== undefined;
    let on = b.dataset.nav === p && (!hasU || b.dataset.unit === un || (b.closest('#bottomNav') && true));
    if (on && hasU && b.closest('.nav-tree') && b.classList.contains('nav-unit') && p !== 'pegawai') on = false;
    b.classList.toggle('active', on); if (on) b.setAttribute('aria-current', 'page'); else b.removeAttribute('aria-current');
  });
  // Unit induk ikut disorot ketika sub-menu aktif
  $$('.nav-tree .nav-unit').forEach(b => b.classList.toggle('within', !!un && b.dataset.unit === un && p !== 'pegawai'));
}
/** Buka cabang pohon untuk unit aktif (dipanggil saat navigasi). */
function expandTreeFor(unit) {
  const NO = S.ui.navOpen || (S.ui.navOpen = { master: true, u: {} });
  if (!unit) return false;
  const changed = !NO.master || !NO.u[unit];
  NO.master = true; NO.u[unit] = true;
  return changed;
}
function enterApp() {
  $$('.page').forEach(s => { delete s.dataset.built; s.innerHTML = ''; });
  $('#bootScreen').hidden = true; $('#viewLogin').hidden = true; $('#appShell').hidden = false;
  applyUser();
  const [p, params] = S.route.page ? [S.route.page, S.route.params] : landingPage();
  go(p, params, { noHistory: true });
}

const RENDER = {};
/** Navigasi SPA — tanpa server, tanpa reload, URL tidak pernah berubah. */
function go(page, params = {}, opt = {}) {
  if (!RENDER[page] || !S.data) return;
  if ((page === 'form' && !params.id || page === 'impor') && !canEdit()) return;
  if (/^angkat/.test(page) && role() === ROLE.PEGAWAI) return;
  if (!opt.noHistory && S.route.page && !(S.route.page === page && JSON.stringify(S.route.params) === JSON.stringify(params))) {
    S.history.push(clone(S.route)); if (S.history.length > 30) S.history.shift();
  }
  if (params.unit !== undefined && params.unit !== '' && S.ui.unit !== 'ALL' && S.ui.unit !== params.unit) { S.ui.unit = 'ALL'; const gu = $('#globalUnit'); if (gu) gu.value = 'ALL'; store.set('simpeg_ui', S.ui); }
  if (page === 'form' && (!S.form || S.form.id !== (params.id || null) || params.fresh || (params.unit && S.form.isNew && S.form.values.Unit_ID !== params.unit))) initForm(params.id || null, params.unit);
  if (page === 'pegawai' && params.unit !== undefined) { S.list.unit = params.unit; S.list.page = 1; S.list.selected.clear(); }
  if (page === 'cari' && params.unit !== undefined) S.cari = Object.assign({}, CARI_KOSONG, { unit: params.unit });
  if (page === 'pengajuan') { const nu = params.unit || ''; if (S.req.unit !== nu) S.req.selected.clear(); S.req.unit = nu; }
  if (params.unit && expandTreeFor(params.unit)) renderNav();
  S.route = { page, params };
  $$('.page').forEach(s => s.classList.toggle('active', s.id === 'page-' + page));
  const sec = $('#page-' + page);
  const uTitle = params.unit ? ' — ' + unitName(params.unit) : '';
  const title = (page === 'profil' && role() === ROLE.PEGAWAI ? 'Profil Saya' : page === 'form' ? (S.form && !S.form.isNew ? 'Ubah Data Pegawai' : 'Tambah Data Pegawai') : page === 'cari' && params.unit === '' ? 'Pencarian Data Pegawai' : sec.dataset.title) + uTitle;
  $('#crumbPage').textContent = title; $('#mobileTitle').textContent = title; document.title = title + ' · SIMPEG PB Soedirman';
  markActiveNav(); closeDrawer();
  RENDER[page](sec, params);
  if (!opt.keepScroll) window.scrollTo(0, 0);
  $('#main').focus({ preventScroll: true });
}
function back() { const prev = S.history.pop(); if (prev) go(prev.page, prev.params, { noHistory: true }); else go(...landingPage(), { noHistory: true }); }
function rerender() { if (S.route.page && S.data) { renderNav(); RENDER[S.route.page]($('#page-' + S.route.page), S.route.params); } }
function openDrawer() { $('#sidebar').classList.add('open'); $('#scrim').hidden = false; }
function closeDrawer() { $('#sidebar').classList.remove('open'); $('#scrim').hidden = true; }
function updateThemeIcon() { const dark = document.documentElement.getAttribute('data-theme') === 'dark'; $('#btnTheme').innerHTML = `<i class="bi ${dark ? 'bi-sun' : 'bi-moon-stars'}"></i>`; }
function toggleTheme() {
  const next = document.documentElement.getAttribute('data-theme') === 'dark' ? 'light' : 'dark';
  document.documentElement.setAttribute('data-theme', next);
  store.set('simpeg_theme_v', next); try { localStorage.setItem('simpeg_theme', next); } catch (e) { }
  updateThemeIcon();
  if (S.route.page === 'dashboard') rerender();
}

// ════════════════════════ 7. PERINGATAN (kontrak & dokumen) ════════════════════════
function computeAlerts() {
  const today = todayIso(), hari = Number(setting('Hari_Peringatan')) || 30, limit = addDays(today, hari);
  const wajib = String(setting('Dokumen_Wajib') || '').split(',').map(s => s.trim()).filter(Boolean);
  const peg = activePeg(), items = []; let lengkap = 0;
  peg.forEach(p => {
    if (p.Tanggal_Akhir_Kontrak && p.Tanggal_Akhir_Kontrak <= limit) items.push({ p, jenis: 'Kontrak Kerja', tgl: p.Tanggal_Akhir_Kontrak, sisa: daysBetween(today, p.Tanggal_Akhir_Kontrak), icon: 'bi-file-earmark-text' });
    const bk = berkala(p), kp = pangkat(p);
    if (bk.berikutnya && bk.berikutnya <= limit) items.push({ p, jenis: `Masa Kerja Berkala ke-${bk.ke + 1}`, tgl: bk.berikutnya, sisa: daysBetween(today, bk.berikutnya), icon: 'bi-arrow-up-circle', periodik: 1 });
    if (kp.berikutnya && kp.berikutnya <= limit && golongan(p).kini !== 'IV/e') items.push({ p, jenis: `Kenaikan Pangkat/Gol ke-${kp.ke + 1}`, tgl: kp.berikutnya, sisa: daysBetween(today, kp.berikutnya), icon: 'bi-award', periodik: 1 });
    const ps = pensiun(p);
    if (ps.tanggal && ps.sisa <= 180 && p.Pensiun_Diperpanjang !== 'Ya') items.push({ p, jenis: `Pensiun ${ps.kategori.toLowerCase()} (${ps.batas} th)`, tgl: ps.tanggal, sisa: ps.sisa, icon: 'bi-person-walking' });
    const docs = S.data.dokumen.filter(d => d.ID_Pegawai === p.ID_Pegawai);
    docs.forEach(d => { if (d.Berlaku_Sampai && d.Berlaku_Sampai <= limit) items.push({ p, jenis: d.Jenis, tgl: d.Berlaku_Sampai, sisa: daysBetween(today, d.Berlaku_Sampai), icon: 'bi-patch-check', doc: d }); });
    if (wajib.every(j => docs.some(d => d.Jenis === j))) lengkap++;
  });
  items.sort((a, b) => a.sisa - b.sisa);
  return { items, lengkapPct: peg.length ? Math.round(lengkap / peg.length * 1000) / 10 : 0, wajib };
}
function sisaBadge(s) {
  if (s < 0) return `<span class="badge b-bad">Lewat ${-s} hari</span>`;
  if (s <= 14) return `<span class="badge b-bad">${s} hari lagi</span>`;
  return `<span class="badge b-warn">${s} hari lagi</span>`;
}

// ════════════════════════ 8. DASHBOARD ════════════════════════
function chartColors() {
  const cs = getComputedStyle(document.documentElement);
  const v = (n) => cs.getPropertyValue(n).trim();
  return { primary: v('--slate'), gold: v('--sun-2'), coral: v('--coral'), cyan: v('--cyan'), teal: v('--teal'), text: v('--text-2'), grid: v('--border'), palette: [v('--teal'), v('--coral'), v('--cyan'), v('--sun-2'), v('--slate'), '#8FD3C8', '#F7A99E', '#7FCBD6'] };
}
function makeChart(id, cfg) {
  if (!window.Chart) return;
  if (S.charts[id]) { S.charts[id].destroy(); delete S.charts[id]; }
  const el = document.getElementById(id); if (!el) return;
  const c = chartColors();
  Chart.defaults.font.family = 'Inter, system-ui, sans-serif'; Chart.defaults.color = c.text;
  S.charts[id] = new Chart(el, cfg);
}
RENDER.dashboard = (sec) => {
  const peg = activePeg(), all = S.data.pegawai.filter(inGlobalUnit), al = computeAlerts(), today = todayIso();
  const units = activeUnits().filter(u => S.ui.unit === 'ALL' ? peg.some(p => p.Unit_ID === u.ID_Unit) || myUnits().includes(u.ID_Unit) : u.ID_Unit === S.ui.unit);
  const avgMk = peg.length ? peg.reduce((a, p) => a + masaKerja(p.Tanggal_Mulai_Kerja).bulan, 0) / peg.length / 12 : 0;
  const lama = peg.filter(p => masaKerja(p.Tanggal_Mulai_Kerja).th >= 5).length;
  const baru = peg.filter(p => thn(p.Tanggal_Mulai_Kerja) === today.slice(0, 4)).length;
  const L = peg.filter(p => p.Jenis_Kelamin === 'L').length, P = peg.filter(p => p.Jenis_Kelamin === 'P').length;
  const ages = peg.map(p => usia(p.Tanggal_Lahir)).filter(a => a !== null);
  const g1 = ages.filter(a => a <= 30).length, g2 = ages.filter(a => a > 30 && a <= 45).length, g3 = ages.filter(a => a > 45).length;
  const byStatus = {}; peg.forEach(p => byStatus[p.Status_Kepegawaian] = (byStatus[p.Status_Kepegawaian] || 0) + 1);
  const tetap = peg.filter(p => !statusKontrak(p.Status_Kepegawaian)).length;
  const pct = (a, b) => b ? Math.round(a / b * 1000) / 10 : 0;
  const c = chartColors();

  // Insight otomatis (analisis teks)
  const ins = [];
  if (peg.length) {
    const topUnit = units.map(u => [u.Nama_Unit, peg.filter(p => p.Unit_ID === u.ID_Unit).length]).sort((a, b) => b[1] - a[1])[0];
    if (topUnit && units.length > 1) ins.push(`<b>${esc(topUnit[0])}</b> menyerap ${pct(topUnit[1], peg.length)}% dari total pegawai aktif.`);
    ins.push(`Komposisi ${pct(tetap, peg.length)}% berstatus tetap dan ${pct(peg.length - tetap, peg.length)}% tidak tetap/kontrak.`);
    if (g3 / (ages.length || 1) > .3) ins.push(`${pct(g3, ages.length)}% pegawai berusia di atas 45 tahun — pertimbangkan rencana regenerasi.`);
    const kontrak = al.items.filter(i => i.jenis === 'Kontrak Kerja');
    if (kontrak.length) ins.push(`${kontrak.length} kontrak kerja berakhir dalam ${setting('Hari_Peringatan') || 30} hari — siapkan perpanjangan.`);
    if (al.lengkapPct < 100) ins.push(`Kelengkapan berkas wajib baru ${al.lengkapPct}% (${al.wajib.join(', ')}).`);
  }

  // Jadwal berkala & kenaikan pangkat 12 bulan ke depan
  const until = addYears(today, 1), months = [], jw = { bk: 0, kp: 0, list: [], perBulan: {} };
  for (let i = 0; i < 12; i++) { const d = new Date(); d.setDate(1); d.setMonth(d.getMonth() + i); months.push(isoDate(d).slice(0, 7)); }
  months.forEach(m => jw.perBulan[m] = { bk: 0, kp: 0 });
  peg.forEach(p => {
    [[berkala(p), 0], [pangkat(p), 1]].forEach(([j, isKp]) => {
      if (!j.berikutnya || j.berikutnya > until || (isKp && golongan(p).kini === 'IV/e')) return;
      const m = j.berikutnya.slice(0, 7); if (jw.perBulan[m]) jw.perBulan[m][isKp ? 'kp' : 'bk']++;
      isKp ? jw.kp++ : jw.bk++;
      jw.list.push({ p, kp: isKp, tgl: j.berikutnya, sisa: daysBetween(today, j.berikutnya), label: (isKp ? 'Kenaikan Pangkat/Gol ke-' : 'Berkala ke-') + (j.ke + 1), gol: golongan(p) });
    });
  });
  jw.list.sort((a, b) => a.tgl.localeCompare(b.tgl));
  const stackHtml = units.map(u => {
    const up = peg.filter(p => p.Unit_ID === u.ID_Unit), tot = up.length || 1, cnt = {};
    up.forEach(p => cnt[p.Status_Kepegawaian] = (cnt[p.Status_Kepegawaian] || 0) + 1);
    const keys = Object.keys(cnt).sort((a, b) => statusUrut(a) - statusUrut(b) || cnt[b] - cnt[a]);
    const pc = (k) => Math.round(cnt[k] / tot * 1000) / 10;
    return `<div class="unit-block"><div class="row between"><div class="row"><i class="bi bi-building"></i><b>${esc(u.Nama_Unit)}</b></div><span class="num">${up.length} pegawai <span class="muted">(${pct(up.length, peg.length)}%)</span></span></div>
      <div class="stacked st-full mt-sm" role="img" aria-label="Komposisi status ${esc(u.Nama_Unit)}: ${keys.map(k => `${k} ${cnt[k]} (${pc(k)}%)`).join(', ')}">${keys.map(k => { const w = statusWarna(k); return `<span style="flex:${cnt[k]} 1 0;background:${w.bg};color:${w.tx}" title="${esc(statusName(k))}: ${cnt[k]} pegawai (${pc(k)}%)"><b>${esc(k)}</b>&nbsp;${cnt[k]}&nbsp;·&nbsp;${pc(k)}%</span>`; }).join('') || '<span style="flex:1;background:var(--border);color:var(--text-3)">Belum ada pegawai</span>'}</div>
      <div class="legend">${keys.map(k => `<span><i style="background:${statusWarna(k).bg}"></i>${esc(statusName(k))}: ${cnt[k]} (${pc(k)}%)</span>`).join('')}</div></div>`;
  }).join('');

  sec.innerHTML = `
  <div class="page-head">
    <div><span class="eyebrow">Sistem Pemantauan Terpadu</span><h1 class="h1 mt-sm">Dashboard Kepegawaian</h1>
      <p class="lead">Ringkasan statistik dan pemantauan berkas ${S.ui.unit === 'ALL' ? 'seluruh unit' : esc(unitName(S.ui.unit))} per ${fmtDate(today, true)}.</p></div>
    <div class="actions">${canReport() ? '<button class="btn btn-primary" data-nav="laporan"><i class="bi bi-file-earmark-pdf"></i> Rekap & Ekspor</button>' : ''}</div>
  </div>
  <div class="kpis">
    <div class="card kpi"><div class="k-label">Total Pegawai Aktif</div><div class="k-icon"><i class="bi bi-people"></i></div><div class="k-val">${num(peg.length)}<small>orang</small></div>
      <div class="k-foot">${baru ? `+${baru} bulan ini • ` : ''}${num(all.length - peg.length)} di arsip</div></div>
    <div class="card kpi"><div class="k-label">Unit Kerja</div><div class="k-icon blue"><i class="bi bi-buildings"></i></div><div class="k-val">${units.length}<small>unit</small></div>
      <div class="k-foot truncate">${units.map(u => esc(u.Nama_Unit) + ' (' + peg.filter(p => p.Unit_ID === u.ID_Unit).length + ')').join(' • ')}</div></div>
    <div class="card kpi"><div class="k-label">Rata-rata Masa Kerja</div><div class="k-icon gold"><i class="bi bi-hourglass-split"></i></div><div class="k-val">${avgMk.toFixed(1).replace('.', ',')}<small>tahun</small></div>
      <div class="k-foot">${pct(lama, peg.length)}% bekerja ≥ 5 tahun</div></div>
    <div class="card kpi ${al.items.length ? 'alert' : ''}"><div class="k-label">Peringatan Berkas</div><div class="k-icon red"><i class="bi bi-exclamation-triangle"></i></div><div class="k-val">${al.items.length}<small>item</small></div>
      <div class="k-foot">Kelengkapan berkas ${String(al.lengkapPct).replace('.', ',')}% • <button class="btn-link" data-act="scroll-alerts" style="border:0;background:none;color:var(--bad-tx);padding:0;cursor:pointer;text-decoration:underline">Tinjau</button></div></div>
  </div>
  <div class="dash-grid">
    <div class="card"><div class="card-head"><div><div class="h3">Distribusi Pegawai & Komposisi Status</div><div class="sub">Sebaran pegawai aktif per unit kerja</div></div><span class="badge b-gold"><i class="bi bi-patch-check"></i> ${esc(String(al.lengkapPct).replace('.', ','))}% berkas lengkap</span></div>
      <div class="card-body">${stackHtml || emptyState('bi-building', 'Belum ada data unit')}
        ${ins.length ? `<div class="insight mt-lg"><i class="bi bi-stars"></i><div><b>Analisis otomatis</b><ul>${ins.map(i => `<li>${i}</li>`).join('')}</ul></div></div>` : ''}</div></div>
    <div class="card card-teal"><div class="card-head"><div><div class="h3">Demografi & Usia</div><div class="sub">Rasio jenis kelamin dan kelompok usia</div></div></div>
      <div class="card-body"><div class="chart-box sm"><canvas id="chGender" aria-label="Diagram lingkaran jenis kelamin" role="img"></canvas></div>
        <div class="lbl mt-md" style="text-transform:uppercase;font-size:11px;letter-spacing:.06em">Sebaran kelompok usia</div>
        <div class="age-grid"><div class="age-cell"><span class="caption muted">≤ 30 th</span><b>${pct(g1, ages.length)}%</b><span class="caption muted">${g1} orang</span></div>
          <div class="age-cell"><span class="caption muted">31–45 th</span><b>${pct(g2, ages.length)}%</b><span class="caption muted">${g2} orang</span></div>
          <div class="age-cell"><span class="caption muted">&gt; 45 th</span><b>${pct(g3, ages.length)}%</b><span class="caption muted">${g3} orang</span></div></div></div></div>
  </div>
  <div class="dash-grid">
    <div class="card"><div class="card-head"><div><div class="h3">Jumlah per Jabatan</div><div class="sub">8 jabatan dengan pegawai terbanyak</div></div></div><div class="card-body"><div class="chart-box"><canvas id="chJabatan" role="img" aria-label="Diagram batang jumlah per jabatan"></canvas></div></div></div>
    <div class="card"><div class="card-head"><div><div class="h3">Tren Jumlah Pegawai</div><div class="sub">Dari snapshot rekap per periode</div></div></div><div class="card-body"><div class="chart-box"><canvas id="chTrend" role="img" aria-label="Grafik garis tren jumlah pegawai"></canvas></div><div id="trendEmpty"></div></div></div>
  </div>
  <div class="card mb-md"><div class="card-head"><div><div class="h3">Jadwal Masa Kerja Berkala & Kenaikan Pangkat/Gol</div><div class="sub">12 bulan ke depan • berkala tiap ${intBerkala()} tahun, kenaikan pangkat tiap ${intPangkat()} tahun dari TMT</div></div>
      <div class="row"><span class="badge b-info">${jw.bk} berkala</span><span class="badge b-gold">${jw.kp} kenaikan pangkat</span>${canReport() ? '<button class="btn btn-sm btn-outline" data-act="lap-berkala"><i class="bi bi-file-earmark-text"></i> Laporan jadwal</button>' : ''}</div></div>
    <div class="card-body"><div class="chart-box"><canvas id="chJadwal" role="img" aria-label="Grafik batang jadwal berkala dan kenaikan pangkat per bulan"></canvas></div>
      ${jw.list.length ? `<div class="table-wrap mt-md" style="border:1px solid var(--border);border-radius:var(--r)"><table class="dt responsive"><thead><tr><th>Pegawai</th><th>Unit</th><th>Jenis</th><th>Jatuh tempo</th><th>Pangkat/Gol</th></tr></thead><tbody>
        ${jw.list.slice(0, 6).map(i => `<tr class="clickable" data-act="open-profil" data-id="${esc(i.p.ID_Pegawai)}"><td class="primary-cell"><div class="person">${avatarHtml(i.p, 'sm')}<div><div class="p-name">${esc(i.p.Nama_Lengkap)}</div><div class="p-sub">Masuk ${thnTampil(i.p.Tanggal_Mulai_Kerja)} • ${esc(masaKerja(i.p.Tanggal_Mulai_Kerja).teks)}</div></div></div></td>
          <td data-label="Unit"><span class="badge b-unit">${esc(unitName(i.p.Unit_ID))}</span></td><td data-label="Jenis"><span class="badge ${i.kp ? 'b-gold' : 'b-info'}">${esc(i.label)}</span></td><td data-label="Jatuh tempo" class="num">${fmtDate(i.tgl)} <span class="caption muted">(${i.sisa} hari)</span></td><td data-label="Gol">${i.kp && i.gol.kini ? `${esc(i.gol.kini)} → <b>${esc(i.gol.berikutnya)}</b>` : esc(i.gol.kini || '-')}</td></tr>`).join('')}</tbody></table></div>
        ${jw.list.length > 6 ? `<p class="caption muted mt-sm">+${jw.list.length - 6} jadwal lainnya dalam 12 bulan — lihat menu Laporan › Jadwal Berkala & Pangkat.</p>` : ''}` : ''}</div></div>
  <div class="card" id="alertsCard"><div class="card-head"><div class="row" style="gap:12px"><div class="k-icon gold" style="position:static;width:40px;height:40px;border-radius:10px;display:grid;place-items:center;background:var(--gold-soft);color:var(--gold-text)"><i class="bi bi-bell"></i></div>
      <div><div class="row"><span class="h3">Peringatan Berkas & Kontrak</span>${al.items.length ? `<span class="badge b-bad">${al.items.length} perlu tindakan</span>` : ''}</div><div class="sub">Kontrak, dokumen, masa kerja berkala & kenaikan pangkat yang jatuh tempo dalam ${esc(setting('Hari_Peringatan') || 30)} hari.</div></div></div>
      ${isSA() ? '<button class="btn btn-outline btn-sm" data-act="kirim-notif"><i class="bi bi-envelope"></i> Kirim notifikasi email</button>' : ''}</div>
    ${al.items.length ? `<div class="table-wrap"><table class="dt responsive"><thead><tr><th>Pegawai</th><th>Unit</th><th>Jabatan</th><th>Jenis</th><th>Berakhir</th><th>Sisa</th><th></th></tr></thead><tbody>
      ${al.items.slice(0, 8).map(i => `<tr class="clickable" data-act="open-profil" data-id="${esc(i.p.ID_Pegawai)}">
        <td class="primary-cell"><div class="person">${avatarHtml(i.p, 'sm')}<div class="grow"><div class="p-name truncate">${esc(i.p.Nama_Lengkap)}</div><div class="p-sub">${esc(i.p.NRP_NRK)}</div></div></div></td>
        <td data-label="Unit"><span class="badge b-unit">${esc(unitName(i.p.Unit_ID))}</span></td><td data-label="Jabatan">${esc(jabName(i.p.Jabatan_ID))}</td>
        <td data-label="Jenis"><i class="bi ${i.icon}"></i> ${esc(i.jenis)}</td><td data-label="Berakhir" class="num">${fmtDate(i.tgl)}</td><td data-label="Sisa">${sisaBadge(i.sisa)}</td>
        <td class="act"><button class="btn btn-sm btn-outline" data-act="open-profil" data-id="${esc(i.p.ID_Pegawai)}">Tinjau</button></td></tr>`).join('')}</tbody></table></div>
      <div class="pager"><span>Menampilkan ${Math.min(8, al.items.length)} dari ${al.items.length} peringatan aktif.</span></div>`
      : emptyState('bi-check2-circle', 'Tidak ada kontrak atau dokumen yang akan berakhir', 'Semua aman untuk periode ini.')}
  </div>`;

  // Grafik (dibuat setelah DOM siap; instance lama dihancurkan agar tidak bocor memori)
  makeChart('chGender', { type: 'doughnut', data: { labels: ['Laki-laki', 'Perempuan'], datasets: [{ data: [L, P], backgroundColor: [c.gold, c.coral], borderWidth: 0 }] },
    options: { maintainAspectRatio: false, cutout: '62%', plugins: { legend: { position: 'right', labels: { color: '#fff', font: { weight: '600' } } }, tooltip: { callbacks: { label: (x) => `${x.label}: ${x.raw} (${pct(x.raw, L + P)}%)` } } } } });
  const jc = {}; peg.forEach(p => { const n = jabName(p.Jabatan_ID); jc[n] = (jc[n] || 0) + 1; });
  const jt = Object.entries(jc).sort((a, b) => b[1] - a[1]).slice(0, 8);
  makeChart('chJabatan', { type: 'bar', data: { labels: jt.map(x => x[0]), datasets: [{ label: 'Pegawai', data: jt.map(x => x[1]), backgroundColor: c.teal, borderRadius: 6, maxBarThickness: 22 }] },
    options: { indexAxis: 'y', maintainAspectRatio: false, plugins: { legend: { display: false } }, scales: { x: { grid: { color: c.grid }, ticks: { precision: 0 } }, y: { grid: { display: false } } } } });
  const snaps = S.data.snapshots.filter(s => S.ui.unit === 'ALL' ? s.Unit_ID === 'ALL' : s.Unit_ID === S.ui.unit);
  const byPer = {}; snaps.forEach(s => byPer[s.Periode] = Number(s.Total));
  const per = Object.keys(byPer).sort().slice(-12);
  per.push(today); byPer[today] = peg.length;
  makeChart('chTrend', { type: 'line', data: { labels: per.map(p => p === today ? 'Hari ini' : fmtDate(p).slice(3)), datasets: [{ label: 'Jumlah pegawai', data: per.map(p => byPer[p]), borderColor: c.coral, backgroundColor: c.coral + '1f', fill: true, tension: 0, borderWidth: 2, pointBackgroundColor: '#fff', pointBorderColor: c.coral, pointBorderWidth: 2, pointRadius: 4 }] },
    options: { maintainAspectRatio: false, plugins: { legend: { display: false } }, scales: { y: { beginAtZero: true, grid: { color: c.grid }, ticks: { precision: 0 } }, x: { grid: { display: false } } } } });
  makeChart('chJadwal', { type: 'bar', data: { labels: months.map(m => BULAN[+m.slice(5) - 1] + ' ' + m.slice(2, 4)), datasets: [
      { label: 'Masa kerja berkala', data: months.map(m => jw.perBulan[m].bk), backgroundColor: c.teal, borderRadius: 4, maxBarThickness: 28 },
      { label: 'Kenaikan pangkat/gol', data: months.map(m => jw.perBulan[m].kp), backgroundColor: c.coral, borderRadius: 4, maxBarThickness: 28 }] },
    options: { maintainAspectRatio: false, plugins: { legend: { position: 'bottom' } }, scales: { x: { stacked: true, grid: { display: false } }, y: { stacked: true, beginAtZero: true, ticks: { precision: 0 }, grid: { color: c.grid } } } } });
  if (per.length < 2) $('#trendEmpty').innerHTML = '<p class="caption muted mt-sm">Buat snapshot rekap di menu Laporan setiap periode untuk melihat tren.</p>';
  loadVisibleFotos(sec);
};

// ════════════════════════ 9. DATA PEGAWAI (daftar) ════════════════════════
/** Filter jadwal: 'bk90' / 'kp90' / 'bkTahun' / 'kpTahun' (jatuh tempo ≤ 90 hari atau dalam tahun berjalan). */
function jadwalMatch(p, f) {
  const j = f.startsWith('bk') ? berkala(p) : pangkat(p), t = todayIso();
  if (!j.berikutnya) return false;
  return f.endsWith('90') ? j.berikutnya <= addDays(t, 90) : j.berikutnya.slice(0, 4) === t.slice(0, 4);
}
function filteredPegawai() {
  const L = S.list, q = L.q.trim().toLowerCase();
  let rows = S.data.pegawai.filter(p => inGlobalUnit(p)
    && (!L.unit || p.Unit_ID === L.unit) && (!L.jabatan || p.Jabatan_ID === L.jabatan)
    && (!L.status || p.Status_Kepegawaian === L.status) && (!L.aktif || p.Status_Aktif === L.aktif)
    && (!L.jadwal || jadwalMatch(p, L.jadwal))
    && (!q || [p.Nama_Lengkap, p.NRP_NRK, jabName(p.Jabatan_ID), isMasked(p.NIK) ? '' : p.NIK].join(' ').toLowerCase().includes(q)));
  const key = {
    Nama_Lengkap: p => String(p.Nama_Lengkap).toLowerCase(), NRP_NRK: p => String(p.NRP_NRK), Unit: p => unitName(p.Unit_ID),
    Status: p => p.Status_Kepegawaian, Masa: p => -masaKerja(p.Tanggal_Mulai_Kerja).bulan, Jadwal: p => [berkala(p).berikutnya, pangkat(p).berikutnya].filter(Boolean).sort()[0] || '9999', Usia: p => usia(p.Tanggal_Lahir) || 0
  }[L.sort] || (p => p.Nama_Lengkap);
  rows.sort((a, b) => { const x = key(a), y = key(b); return (x > y ? 1 : x < y ? -1 : 0) * L.dir; });
  return rows;
}
RENDER.pegawai = (sec) => {
  const L = S.list, all = S.data.pegawai.filter(inGlobalUnit).filter(p => !L.unit || p.Unit_ID === L.unit);
  const aktif = all.filter(p => p.Status_Aktif === 'Aktif').length, arsip = all.length - aktif;
  const verif = all.filter(p => p.Diverifikasi_Oleh).length;
  const unitOpts = activeUnits().filter(u => isSA() || role() === ROLE.PEMBINA || myUnits().includes(u.ID_Unit));
  if (!sec.dataset.built) {
    sec.innerHTML = `
    <div class="page-head"><div><span class="eyebrow">Modul Kepegawaian Utama</span><h1 class="h1 mt-sm" id="pgTitle">Data Master Pegawai</h1>
      <p class="lead">Kelola data guru dan karyawan di ${activeUnits().length} unit (10 unit sekolah dan unit Non-Pendidikan) Yayasan Masjid PB. Soedirman. Pencarian dan filter berjalan instan di perangkat Anda.</p></div>
      <div class="actions" id="pgActions">${canReport() ? '<button class="btn btn-outline" data-act="export-list"><i class="bi bi-file-earmark-spreadsheet"></i> Ekspor Excel</button><button class="btn btn-outline" data-nav="laporan"><i class="bi bi-printer"></i> Cetak Rekap PDF</button>' : ''}
        ${canEdit() ? '<button class="btn btn-danger" data-act="hapus-open"><i class="bi bi-trash3"></i> Hapus Pegawai</button><button class="btn btn-outline" data-nav="impor"><i class="bi bi-file-earmark-arrow-up"></i> Impor Data</button><button class="btn btn-primary" data-act="new-pegawai"><i class="bi bi-person-plus"></i> Tambah Pegawai</button>' : ''}</div></div>
    <div id="pgTabs">${canEdit() ? subTabs('pegawai') : ''}</div>
    <div class="kpis" id="pgKpi"></div>
    <div id="pgBanner"></div>
    <div class="card">
      <div class="toolbar">
        <div class="search"><i class="bi bi-search"></i><input class="input" id="pgSearch" type="search" placeholder="Cari nama, NRP/NRK, jabatan${canEdit() ? ', atau NIK' : ''}…" aria-label="Cari pegawai"></div>
        <div class="filters">
          <div><label class="lbl" for="fUnit">Unit kerja</label><select class="select input" id="fUnit" data-filter="unit"></select></div>
          <div><label class="lbl" for="fJab">Jabatan</label><select class="select input" id="fJab" data-filter="jabatan"></select></div>
          <div><label class="lbl" for="fSt">Status kepegawaian</label><select class="select input" id="fSt" data-filter="status"></select></div>
          <div><label class="lbl" for="fAk">Status keaktifan</label><select class="select input" id="fAk" data-filter="aktif"><option value="">Semua</option><option value="Aktif">Aktif</option><option value="Nonaktif">Nonaktif (arsip)</option></select></div>
          <div><label class="lbl" for="fJw">Jadwal berkala / pangkat</label><select class="select input" id="fJw" data-filter="jadwal"><option value="">Semua</option><option value="bk90">Berkala ≤ 90 hari</option><option value="kp90">Kenaikan pangkat ≤ 90 hari</option><option value="bkTahun">Berkala tahun ini</option><option value="kpTahun">Kenaikan pangkat tahun ini</option></select></div>
        </div>
        <div class="row between"><div class="chips" id="pgChips"></div><div class="row" id="pgBulk"></div></div>
      </div>
      <div class="table-wrap"><table class="dt responsive" id="pgTable"><thead></thead><tbody></tbody></table></div>
      <div class="pager" id="pgPager"></div>
    </div>`;
    sec.dataset.built = '1';
    $('.page-head', sec).insertAdjacentHTML('afterend', '<div id="pgUnitBar"></div>');
    $('#pgSearch').addEventListener('input', debounce(e => { L.q = e.target.value; L.page = 1; renderPegawaiTable(); }, 120));
  }
  $('#pgSearch').value = L.q;
  const lk = lockedUnit();
  if (lk) L.unit = lk;
  $('#fUnit').innerHTML = lk ? optionList(unitOpts.filter(u => u.ID_Unit === lk), lk, 'ID_Unit', 'Nama_Unit') : optionList(unitOpts, L.unit, 'ID_Unit', 'Nama_Unit', 'Semua unit');
  $('#fUnit').disabled = !!lk;
  // Halaman unit (dibuka dari menu TK, SD, …): tombol Ekspor Excel, Cetak Rekap PDF, Hapus, Impor & Tambah disembunyikan
  $('#pgActions').hidden = !!lk; $('#pgTabs').hidden = !!lk;
  $('#page-pegawai').classList.toggle('unit-view', !!lk);
  paintUnitBar();
  $('#fJab').innerHTML = optionList(S.data.jabatan.filter(j => j.Status !== 'Nonaktif'), L.jabatan, 'ID_Jabatan', 'Nama_Jabatan', 'Semua jabatan');
  $('#fSt').innerHTML = optionList(S.data.statusKepegawaian.filter(x => x.Status !== 'Nonaktif').map(s => ({ k: s.Kode, n: s.Kode + ' — ' + s.Nama_Status })), L.status, 'k', 'n', 'Semua status');
  $('#fAk').value = L.aktif; $('#fJw').value = L.jadwal;
  const masked = role() === ROLE.KEPALA || role() === ROLE.PEMBINA;
  $('#pgKpi').innerHTML = `
    <div class="card kpi" style="border-left:3px solid var(--primary)"><div class="k-label">Total Terdaftar</div><div class="k-icon"><i class="bi bi-people"></i></div><div class="k-val">${num(all.length)}<small>orang</small></div><div class="k-foot">Aktif & arsip</div></div>
    <div class="card kpi" style="border-left:3px solid #74C69D"><div class="k-label">Pegawai Aktif</div><div class="k-icon"><i class="bi bi-check-circle"></i></div><div class="k-val">${num(aktif)}</div><div class="k-foot">${all.length ? Math.round(aktif / all.length * 1000) / 10 : 0}% operasional</div></div>
    <div class="card kpi" style="border-left:3px solid var(--gold)"><div class="k-label">Nonaktif / Arsip</div><div class="k-icon gold"><i class="bi bi-archive"></i></div><div class="k-val">${num(arsip)}</div><div class="k-foot">Diarsipkan, data tetap tersimpan</div></div>
    <div class="card kpi" style="border-left:3px solid #FCA5A5"><div class="k-label">Terverifikasi Kepala Unit</div><div class="k-icon blue"><i class="bi bi-patch-check"></i></div><div class="k-val">${all.length ? Math.round(verif / all.length * 100) : 0}<small>%</small></div><div class="k-foot">${all.length - verif} menunggu verifikasi</div></div>`;
  $('#pgBanner').innerHTML = `<div class="banner"><div class="b-ico"><i class="bi bi-shield-lock"></i></div><div><b>Mode ${esc(role())}</b> — ${masked ? 'NIK ditampilkan sebagian; nomor telepon & alamat disembunyikan sesuai kewenangan Anda.' : role() === ROLE.SUPER || role() === ROLE.ADMIN ? 'NIK disamarkan secara bawaan. Klik ikon mata untuk membuka — setiap pengungkapan tercatat di log audit.' : ''} <span class="badge b-ok" style="margin-left:4px">UU PDP</span></div></div>`;
  renderPegawaiTable();
};
function renderPegawaiTable() {
  const L = S.list, rows = filteredPegawai(), size = S.ui.pageSize, pages = Math.max(1, Math.ceil(rows.length / size));
  L.page = Math.min(L.page, pages);
  const view = rows.slice((L.page - 1) * size, L.page * size);
  const th = (k, label) => `<th class="sortable ${L.sort === k ? 'sorted' : ''}" data-sort="${k}" aria-sort="${L.sort === k ? (L.dir > 0 ? 'ascending' : 'descending') : 'none'}">${label}<i class="bi ${L.sort === k && L.dir < 0 ? 'bi-sort-down' : 'bi-sort-up'} sort"></i></th>`;
  $('#pgTable thead').innerHTML = `<tr>${canReport() ? '<th style="width:40px"><input type="checkbox" data-act="sel-all" aria-label="Pilih semua di halaman ini"></th>' : ''}${th('NRP_NRK', 'NRP / NRK')}${th('Nama_Lengkap', 'Nama & Jabatan')}${th('Unit', 'Unit Kerja')}${th('Status', 'Status')}${th('Masa', 'Masa Kerja')}${th('Jadwal', 'Berkala / Pangkat')}<th>NIK</th><th>Keaktifan</th><th></th></tr>`;
  $('#pgTable tbody').innerHTML = view.length ? view.map(p => {
    const mk = masaKerja(p.Tanggal_Mulai_Kerja);
    return `<tr class="clickable ${p._pending ? 'pending' : ''}" data-act="open-profil" data-id="${esc(p.ID_Pegawai)}">
      ${canReport() ? `<td class="hide-sm" data-label="Pilih"><input type="checkbox" data-act="sel" data-id="${esc(p.ID_Pegawai)}" ${L.selected.has(p.ID_Pegawai) ? 'checked' : ''} aria-label="Pilih ${esc(p.Nama_Lengkap)}"></td>` : ''}
      <td data-label="NRP/NRK" class="mono">${esc(p.NRP_NRK || '…')}</td>
      <td class="primary-cell"><div class="person">${avatarHtml(p, 'sm')}<div class="grow"><div class="p-name truncate">${esc(p.Nama_Lengkap)} ${p.Diverifikasi_Oleh ? '<i class="bi bi-patch-check-fill verified" title="Terverifikasi"></i>' : ''}</div><div class="p-sub truncate">${esc(jabName(p.Jabatan_ID))}</div></div></div></td>
      <td data-label="Unit"><span class="badge b-unit"><i class="bi bi-building"></i> ${esc(unitName(p.Unit_ID))}</span></td>
      <td data-label="Status">${badgeStatusKep(p.Status_Kepegawaian)}${p.Tanggal_Akhir_Kontrak ? `<div class="caption muted mt-sm">s.d. ${fmtDate(p.Tanggal_Akhir_Kontrak)}</div>` : ''}</td>
      <td data-label="Masa kerja" class="num">${esc(mk.teks)}<div class="caption muted">Masuk ${thnTampil(p.Tanggal_Mulai_Kerja)}</div></td>
      <td data-label="Berkala / KP" class="num">${(() => { const bk = berkala(p), kp = pangkat(p), t = todayIso(), soon = (d) => d && d <= addDays(t, 90);
        if (bk.na) return `<span class="caption muted-3">${esc(p.Status_Kepegawaian || '-')} — belum diangkat tetap</span>`;
        return `<div class="${soon(bk.berikutnya) ? 'due' : ''}"><span class="caption muted">Berkala ke-${bk.ke + 1}:</span> ${fmtDate(bk.berikutnya)}</div><div class="${soon(kp.berikutnya) ? 'due' : ''}"><span class="caption muted">KP ke-${kp.ke + 1}${(() => { const g = golongan(p); return g.kini ? ' (' + esc(g.kini) + ' → ' + esc(g.berikutnya) + ')' : ''; })()}:</span> ${fmtDate(kp.berikutnya)}</div>`; })()}</td>
      <td data-label="NIK">${sensitive(p, 'NIK')}</td>
      <td data-label="Keaktifan">${badgeStatusAktif(p.Status_Aktif)}</td>
      <td class="act">${canEdit() ? `<button class="btn-icon sm" data-act="edit-pegawai" data-id="${esc(p.ID_Pegawai)}" aria-label="Ubah ${esc(p.Nama_Lengkap)}"><i class="bi bi-pencil"></i></button><button class="btn-icon sm danger" data-act="hapus-satu" data-id="${esc(p.ID_Pegawai)}" aria-label="Hapus ${esc(p.Nama_Lengkap)}" title="Hapus pegawai"><i class="bi bi-trash3"></i></button>` : ''}<button class="btn-icon sm" data-act="open-profil" data-id="${esc(p.ID_Pegawai)}" aria-label="Lihat profil"><i class="bi bi-chevron-right"></i></button></td></tr>`;
  }).join('') : `<tr><td colspan="10">${emptyState('bi-search', 'Tidak ada pegawai yang cocok', 'Ubah kata kunci atau reset filter.')}</td></tr>`;
  const chips = [];
  if (L.q) chips.push(['q', `“${L.q}”`]); if (L.unit && !lockedUnit()) chips.push(['unit', unitName(L.unit)]); if (L.jabatan) chips.push(['jabatan', jabName(L.jabatan)]);
  if (L.status) chips.push(['status', L.status]); if (L.aktif) chips.push(['aktif', L.aktif]);
  if (L.jadwal) chips.push(['jadwal', { bk90: 'Berkala ≤ 90 hari', kp90: 'Pangkat ≤ 90 hari', bkTahun: 'Berkala tahun ini', kpTahun: 'Pangkat tahun ini' }[L.jadwal]]);
  $('#pgChips').innerHTML = (lockedUnit() ? lockBadge(lockedUnit()) : '') + chips.map(c => `<button class="chip" data-act="clear-filter" data-k="${c[0]}">${esc(c[1])} <i class="bi bi-x"></i></button>`).join('') + (chips.length ? '<button class="btn btn-ghost btn-sm" data-act="reset-filter">Reset filter</button>' : '');
  $('#pgBulk').innerHTML = L.selected.size ? `<span class="caption muted">${L.selected.size} dipilih</span>${lockedUnit() ? '' : `<button class="btn btn-sm btn-outline" data-act="export-selected"><i class="bi bi-download"></i> Ekspor terpilih</button>${canEdit() ? '<button class="btn btn-sm btn-danger" data-act="hapus-terpilih"><i class="bi bi-trash3"></i> Hapus terpilih</button>' : ''}`}<button class="btn btn-sm btn-ghost" data-act="sel-clear">Batal pilih</button>` : '';
  const pg = [];
  for (let i = 1; i <= pages; i++) if (i === 1 || i === pages || Math.abs(i - L.page) <= 1) pg.push(i); else if (pg[pg.length - 1] !== '…') pg.push('…');
  $('#pgPager').innerHTML = `<span>Menampilkan <b>${rows.length ? (L.page - 1) * size + 1 : 0}–${Math.min(L.page * size, rows.length)}</b> dari <b>${rows.length}</b> pegawai</span>
    <div class="pages"><button data-act="page" data-p="${L.page - 1}" ${L.page <= 1 ? 'disabled' : ''} aria-label="Sebelumnya"><i class="bi bi-chevron-left"></i></button>
    ${pg.map(i => i === '…' ? '<span class="muted">…</span>' : `<button data-act="page" data-p="${i}" class="${i === L.page ? 'on' : ''}" ${i === L.page ? 'aria-current="page"' : ''}>${i}</button>`).join('')}
    <button data-act="page" data-p="${L.page + 1}" ${L.page >= pages ? 'disabled' : ''} aria-label="Berikutnya"><i class="bi bi-chevron-right"></i></button></div>`;
  loadVisibleFotos($('#pgTable'));
}

function subTabs(on) {
  return `<div class="tabs" role="tablist"><button class="tab ${on === 'pegawai' ? 'on' : ''}" data-nav="pegawai" role="tab"><i class="bi bi-list-ul"></i> Daftar Pegawai</button><button class="tab ${on === 'impor' ? 'on' : ''}" data-nav="impor" role="tab"><i class="bi bi-file-earmark-arrow-up"></i> Impor Data (Excel/CSV)</button></div>`;
}

// ════════════════════════ 10b. IMPOR DATA PEGAWAI (Excel/CSV) ════════════════════════
/* Alur: unduh template → isi → unggah → pratinjau & validasi di perangkat (instan)
   → "Periksa di server" (dry-run, tidak menyimpan) → "Impor sekarang" (batch, aman diulang). */
const IMP_COLS = [
  ['NRP_NRK', 'NRP/NRK', 0, 'Kosongkan → dibuat otomatis'], ['Nama_Lengkap', 'Nama Lengkap', 1, 'Beserta gelar'], ['Jenis_Kelamin', 'L/P', 1, 'L atau P'],
  ['NIK', 'NIK', 1, '16 digit, ketik sebagai teks'], ['Email', 'Email', 0, ''], ['Unit_ID', 'Unit Kerja', 1, 'Nama unit persis seperti di sheet Referensi'],
  ['Jabatan_ID', 'Jabatan', 1, 'Nama jabatan seperti di sheet Referensi'], ['Status_Kepegawaian', 'Status Kepegawaian', 1, 'GT, KT, GTT, KTT, atau PHL'],
  ['Tanggal_Mulai_Kerja', 'Tahun Masuk Kerja', 1, 'Tahun saja, 4 digit, contoh 2009'], ['TMT_Tetap', 'TMT Pengangkatan Tetap', 0, 'Khusus GT/KT, tanggal diangkat tetap'],
  ['Tanggal_Akhir_Kontrak', 'Akhir Kontrak', 0, 'Untuk GTT/KTT/PHL'], ['Jenjang_JP', 'Pendidikan (Jenjang)', 1, 'SD, SMP, SMA, D3, S1, S2…'],
  ['Pendidikan_Terakhir', 'Program Studi', 0, 'mis. S1 PGSD — UNJ'], ['Tempat_Lahir', 'Tempat Lahir', 0, ''], ['Tanggal_Lahir', 'Tanggal Lahir', 0, 'Format 1990-01-31'],
  ['Alamat', 'Alamat', 0, ''], ['Telepon', 'Telepon', 0, '08xxxxxxxxxx, ketik sebagai teks'], ['Pangkat_Golongan', 'Golongan (koreksi, opsional)', 0, 'Kosongkan → otomatis dari pendidikan']
];
const IMP_ALIAS = {
  NRP_NRK: ['nrpnrk', 'nrp', 'nrk', 'nopegawai', 'nomorpegawai'], Nama_Lengkap: ['namalengkap', 'nama', 'namapegawai', 'namalengkapdangelar'],
  Jenis_Kelamin: ['jeniskelamin', 'lp', 'jk', 'gender'], NIK: ['nik', 'noktp', 'nomorktp', 'nomorindukkependudukan'], Email: ['email', 'emailgoogle', 'surel'],
  Unit_ID: ['unitkerja', 'unit', 'lembaga'], Jabatan_ID: ['jabatan', 'jabatanfungsional'], Status_Kepegawaian: ['statuskepegawaian', 'status', 'statushubungan', 'statuspegawai'],
  Tanggal_Mulai_Kerja: ['tahunmasukkerja', 'tahunmasuk', 'thnmasuk', 'thmasuk', 'tahunmulaikerja', 'tanggalmulaikerja', 'tmtmulaikerja', 'tmt', 'mulaikerja', 'tglmulai', 'tanggalmasuk'],
  TMT_Tetap: ['tmttetap', 'tmtpengangkatan', 'tanggalpengangkatan', 'tglpengangkatan', 'tanggaldiangkat', 'tmtpengangkatantetap', 'diangkattetap'],
  Tanggal_Akhir_Kontrak: ['tanggalakhirkontrak', 'akhirkontrak', 'kontraksd'], Jenjang_JP: ['jenjangjp', 'jp', 'jenjang', 'pendidikanjenjang', 'jenjangpendidikan', 'pendidikan'],
  Pendidikan_Terakhir: ['pendidikanterakhir', 'programstudi', 'prodi', 'programstudipendidikanterakhir', 'jurusan'], Tempat_Lahir: ['tempatlahir'], Tanggal_Lahir: ['tanggallahir', 'tgllahir'],
  Alamat: ['alamat', 'alamatktp'], Telepon: ['telepon', 'telp', 'nohp', 'nowa', 'whatsapp', 'notelepon'],
  Pangkat_Golongan: ['golongankoreksiopsional', 'golongankoreksi', 'pangkatgolongan', 'golongan', 'gol', 'pangkat', 'pangkatgol', 'golruang']
};
const normKey = (s) => String(s || '').toLowerCase().replace(/[^a-z0-9]/g, '');
function cellStr(v) {
  if (v instanceof Date && !isNaN(v)) return isoDate(new Date(v.getTime() + 43200000)); // +12 jam: hindari geser zona waktu
  if (typeof v === 'number') return Number.isInteger(v) ? v.toLocaleString('fullwide', { useGrouping: false }) : String(v);
  return String(v === null || v === undefined ? '' : v).trim();
}
function impDate(v) {
  v = String(v || '').trim(); if (!v) return '';
  let m = v.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/); if (m) return `${m[1]}-${pad2(m[2])}-${pad2(m[3])}`;
  m = v.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4})$/); if (m) return `${m[3]}-${pad2(m[2])}-${pad2(m[1])}`;
  const b = BULAN_PANJANG.map(x => x.toLowerCase()); m = v.toLowerCase().match(/^(\d{1,2})\s+([a-z]+)\s+(\d{4})$/);
  if (m && b.indexOf(m[2]) > -1) return `${m[3]}-${pad2(b.indexOf(m[2]) + 1)}-${pad2(m[1])}`;
  return null;
}
function buildTemplate() {
  if (!window.XLSX) { toast('Pustaka Excel belum termuat. Periksa koneksi lalu coba lagi.', 'err'); return; }
  const lkT = lockedUnit();
  const units = activeUnits().filter(u => (isSA() || myUnits().includes(u.ID_Unit)) && (!lkT || u.ID_Unit === lkT));
  const u0 = (units[0] || {}).Nama_Unit || 'SD', jabG = (S.data.jabatan.find(j => j.ID_Jabatan === 'JB-GURUKLS') || S.data.jabatan[0] || {}).Nama_Jabatan || 'Guru Kelas';
  const jabK = (S.data.jabatan.find(j => j.ID_Jabatan === 'JB-TU') || S.data.jabatan[0] || {}).Nama_Jabatan || 'Staf Tata Usaha';
  const head = IMP_COLS.map(c => c[1]);
  const ex1 = ['', 'Contoh: Siti Aminah, S.Pd.', 'P', '3175010101900001', 'siti@contoh.sch.id', u0, jabG, 'GT', '2014', '01/07/2016', '', 'S1', 'S1 PGSD — UNJ', 'Jakarta', '01/01/1990', 'Jl. Kalisari No. 1, Jakarta Timur', '081234567890', ''];
  const ex2 = ['', 'Contoh: Ahmad Fauzi', 'L', '3175010101950002', '', u0, jabK, 'KTT', '2023', '', '31/12/2026', 'SMA', 'SMK Akuntansi', 'Bekasi', '02/02/1995', '', '081298765432', ''];
  const ws = XLSX.utils.aoa_to_sheet([head, ex1, ex2]);
  // Kolom teks agar NIK/telepon/tanggal tidak diubah Excel menjadi angka
  const textCols = ['NRP_NRK', 'NIK', 'Telepon', 'Tanggal_Mulai_Kerja', 'TMT_Tetap', 'Tanggal_Akhir_Kontrak', 'Tanggal_Lahir'].map(k => IMP_COLS.findIndex(c => c[0] === k));
  for (let r = 1; r <= 1000; r++) textCols.forEach(c => { const ref = XLSX.utils.encode_cell({ r, c }); const cell = ws[ref] || { t: 's', v: '' }; cell.t = 's'; cell.v = String(cell.v || ''); cell.z = '@'; ws[ref] = cell; });
  ws['!ref'] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: 1000, c: head.length - 1 } });
  ws['!cols'] = [14, 30, 5, 20, 24, 22, 24, 10, 14, 14, 14, 12, 26, 14, 14, 34, 16, 14].map(w => ({ wch: w }));
  ws['!freeze'] = { xSplit: 2, ySplit: 1 };
  const petunjuk = [['PETUNJUK PENGISIAN TEMPLATE IMPOR PEGAWAI — ' + (setting('Nama_Yayasan') || '').toUpperCase()], [''],
    ['1. Isi data mulai baris ke-2 sheet "Pegawai". Baris berawalan "Contoh:" otomatis dilewati — boleh dihapus.'],
    ['2. Jangan mengubah judul kolom. Kolom bertanda (wajib) di bawah harus diisi.'],
    ['3. NIK, telepon, dan tanggal sudah berformat teks. Bila menempel dari berkas lain, gunakan Tempel Khusus → Nilai.'],
    ['4. Tahun Masuk Kerja cukup TAHUN saja (contoh 2009). Tanggal lain ditulis dd/mm/yyyy, contoh 01/07/2018.'],
    ['5. Unit, jabatan, dan status harus sesuai daftar di sheet "Referensi".'],
    ['6. Golongan otomatis untuk GT/KT dari pendidikan saat diangkat tetap (SMP I/a, SMA II/a, S1 III/a, S2 IV/a), naik 1 tingkat tiap ' + intPangkat() + ' tahun. GTT/KTT/PHL belum bergolongan.'],
    ['7. Pegawai yang sudah terdaftar (NIK/NRP sama) dilewati, kecuali opsi "Perbarui data yang sudah ada" dicentang saat impor.'],
    [''], ['KOLOM', 'WAJIB', 'KETERANGAN']].concat(IMP_COLS.map(c => [c[1], c[2] ? 'Wajib' : 'Opsional', c[3]]));
  const wsP = XLSX.utils.aoa_to_sheet(petunjuk); wsP['!cols'] = [{ wch: 32 }, { wch: 10 }, { wch: 60 }];
  const n = Math.max(units.length, S.data.jabatan.length, 10);
  const st = S.data.statusKepegawaian.filter(x => x.Status !== 'Nonaktif'), ga = golAwalMap();
  const ref = [['UNIT KERJA', 'KODE', '', 'JABATAN', '', 'STATUS', 'NAMA STATUS', 'BERKALA & PANGKAT', '', 'PENDIDIKAN', 'GOL. AWAL']];
  const jabs = S.data.jabatan.filter(j => j.Status !== 'Nonaktif');
  for (let i = 0; i < n; i++) ref.push([(units[i] || {}).Nama_Unit || '', (units[i] || {}).Kode_Unit || '', '', (jabs[i] || {}).Nama_Jabatan || '', '', (st[i] || {}).Kode || '', (st[i] || {}).Nama_Status || '', st[i] ? (hakBerkala(st[i].Kode) ? 'Ya' : 'Tidak') : '', '', (JENJANG[i] || [])[0] || '', JENJANG[i] ? (ga[JENJANG[i][0]] || '-') : '']);
  const wsR = XLSX.utils.aoa_to_sheet(ref); wsR['!cols'] = [26, 8, 2, 28, 2, 8, 24, 16, 2, 12, 10].map(w => ({ wch: w }));
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Pegawai'); XLSX.utils.book_append_sheet(wb, wsP, 'Petunjuk'); XLSX.utils.book_append_sheet(wb, wsR, 'Referensi');
  XLSX.writeFile(wb, lkT ? `Template_Impor_Pegawai_${unitName(lkT).replace(/\W+/g, '')}.xlsx` : 'Template_Impor_Pegawai_SIMPEG.xlsx');
  toast('Template diunduh. Isi sheet "Pegawai", lalu unggah di sini.', 'ok');
}
function readImportFile(file) {
  if (!window.XLSX) { toast('Pustaka Excel belum termuat. Periksa koneksi lalu coba lagi.', 'err'); return; }
  if (!/\.(xlsx|xls|csv)$/i.test(file.name)) { toast('Format harus .xlsx, .xls, atau .csv', 'err'); return; }
  if (file.size > 8 * 1024 * 1024) { toast('Ukuran berkas maksimal 8 MB.', 'err'); return; }
  const fr = new FileReader();
  fr.onload = () => {
    try {
      const wb = XLSX.read(new Uint8Array(fr.result), { type: 'array', cellDates: true });
      const name = wb.SheetNames.find(n => /pegawai/i.test(n)) || wb.SheetNames[0];
      const aoa = XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, raw: true, defval: '' }).map(r => r.map(cellStr));
      let hr = aoa.findIndex((r, i) => i < 15 && r.some(c => IMP_ALIAS.Nama_Lengkap.includes(normKey(c))));
      if (hr < 0) { toast('Kolom "Nama Lengkap" tidak ditemukan. Gunakan template yang disediakan.', 'err'); return; }
      const values = aoa.slice(hr).filter((r, i) => i === 0 || r.some(c => c !== ''));
      S.imp2 = { file: file.name, sheet: name, values, overwrite: S.imp2 ? S.imp2.overwrite : false, result: null, unitKunci: lockedUnit() };
      analyzeImport(); RENDER.impor($('#page-impor'));
    } catch (e) { toast('Berkas tidak dapat dibaca: ' + e.message, 'err'); }
  };
  fr.readAsArrayBuffer(file);
}
/** Validasi lokal (instan) sebelum dikirim ke server. */
function analyzeImport() {
  const I = S.imp2, hdr = I.values[0].map(normKey), col = {};
  Object.keys(IMP_ALIAS).forEach(f => { const i = hdr.findIndex(h => IMP_ALIAS[f].includes(h)); if (i > -1) col[f] = i; });
  I.col = col;
  const lk = I.unitKunci || '';
  const allowUnits = activeUnits().filter(u => (isSA() || myUnits().includes(u.ID_Unit)) && (!lk || u.ID_Unit === lk));
  // Impor dari menu unit: kolom unit yang kosong diisi otomatis dengan unit tersebut
  if (lk) {
    let ci = col.Unit_ID; if (ci === undefined) { ci = I.values[0].length; I.values[0].push('Unit Kerja'); col.Unit_ID = ci; }
    I.values.forEach((r, i) => { if (i > 0 && !String(r[ci] || '').trim()) r[ci] = unitName(lk); });
  }
  const findUnit = (v) => allowUnits.find(u => [u.Nama_Unit, u.Kode_Unit, u.ID_Unit].some(x => normKey(x) === normKey(v)));
  const findJab = (v) => S.data.jabatan.find(j => normKey(j.Nama_Jabatan) === normKey(v));
  const findSt = (v) => S.data.statusKepegawaian.find(x => normKey(x.Kode) === normKey(v) || normKey(x.Nama_Status) === normKey(v));
  const today = todayIso(), seen = {};
  I.rows = I.values.slice(1).map((r, i) => {
    const g = (f) => col[f] === undefined ? '' : String(r[col[f]] || '').trim();
    const o = { baris: i + 2, nama: g('Nama_Lengkap'), err: [], warn: [], contoh: /^contoh/i.test(g('Nama_Lengkap')) };
    if (o.contoh) return o;
    if (!o.nama) o.err.push('Nama kosong');
    const jk = g('Jenis_Kelamin').toUpperCase(); if (!['L', 'P', 'LAKI-LAKI', 'PEREMPUAN'].includes(jk)) o.err.push('L/P tidak valid');
    const nik = g('NIK').replace(/\D/g, ''); if (!/^\d{16}$/.test(nik)) o.err.push('NIK harus 16 digit'); else if (seen['n' + nik]) o.err.push('NIK ganda di berkas'); else seen['n' + nik] = 1;
    const u = findUnit(g('Unit_ID')); if (!u) o.err.push(g('Unit_ID') ? (lk ? `Unit "${g('Unit_ID')}" bukan ${unitName(lk)} — impor ini khusus unit ${unitName(lk)}` : `Unit "${g('Unit_ID')}" ${isSA() ? 'tidak dikenal' : 'di luar unit Anda'}`) : 'Unit kosong'); else o.unit = u.Nama_Unit;
    if (!findJab(g('Jabatan_ID'))) o.err.push(g('Jabatan_ID') ? `Jabatan "${g('Jabatan_ID')}" tidak ada di daftar` : 'Jabatan kosong');
    const st = findSt(g('Status_Kepegawaian')); if (!st) o.err.push(g('Status_Kepegawaian') ? `Status "${g('Status_Kepegawaian')}" tidak dikenal` : 'Status kosong'); else o.status = st.Kode;
    const tmtRaw = g('Tanggal_Mulai_Kerja'), tmt = /^\s*\d{4}(\.0+)?\s*$/.test(tmtRaw) ? tmk(tmtRaw) : tmk(impDate(tmtRaw) || ''); if (!tmt) o.err.push('Tahun masuk kerja kosong/tidak valid (contoh 2009)'); else if (tmt > today) o.err.push('Tahun masuk kerja di masa depan');
    const tt = impDate(g('TMT_Tetap')); if (tt === null) o.warn.push('TMT tetap tidak valid'); else if (tt && tmt && tt < tmt) o.warn.push('TMT tetap sebelum tahun masuk kerja');
    if (st && !hakBerkala(st.Kode) && tt) o.warn.push('TMT tetap diabaikan untuk status ' + st.Kode);
    const jj = jenjangOf(g('Jenjang_JP')); if (!jj) o.warn.push('Pendidikan tidak dikenali (golongan tidak dapat dihitung)'); else o.jenjang = jj;
    if (g('Pangkat_Golongan') && !golOf(g('Pangkat_Golongan'))) o.warn.push('Golongan koreksi tidak dikenali');
    if (impDate(g('Tanggal_Lahir')) === null) o.warn.push('Tanggal lahir tidak valid');
    const tel = normPhone(g('Telepon')); if (g('Telepon') && !/^08\d{7,11}$/.test(tel)) o.warn.push('Format telepon');
    if (st && hakBerkala(st.Kode) && jj) { const gg = golongan({ Status_Kepegawaian: st.Kode, Jenjang_JP: jj, Tanggal_Mulai_Kerja: tmt, TMT_Tetap: tt || '', Pangkat_Golongan: g('Pangkat_Golongan') }); o.gol = gg.kini; }
    else if (st) o.gol = st.Kode;
    const ex = S.data.pegawai.find(p => p.NIK === nik || (g('NRP_NRK') && String(p.NRP_NRK).toUpperCase() === g('NRP_NRK').toUpperCase()));
    if (ex) o.ada = ex.NRP_NRK || ex.ID_Pegawai;
    return o;
  });
}
RENDER.impor = (sec) => {
  if (!canEdit()) { sec.innerHTML = emptyState('bi-shield-lock', 'Khusus Super Admin & Admin Unit'); return; }
  const lkI = lockedUnit();
  if (S.imp2 && (S.imp2.unitKunci || '') !== lkI) S.imp2 = null;   // berkas dari unit lain tidak dibawa
  const I = S.imp2;
  const rows = I && I.rows ? I.rows.filter(r => !r.contoh) : [], bad = rows.filter(r => r.err.length), ok = rows.length - bad.length;
  const baru = rows.filter(r => !r.err.length && !r.ada).length, ada = rows.filter(r => !r.err.length && r.ada).length;
  const missing = I && I.col ? IMP_COLS.filter(c => c[2] && I.col[c[0]] === undefined) : [];
  const res = I && I.result;
  sec.innerHTML = `
    <div class="page-head"><div><span class="eyebrow">Modul Kepegawaian Utama</span><h1 class="h1 mt-sm">Impor Data Pegawai${lkI ? ' ' + esc(unitName(lkI)) : ''}</h1>${lkI ? lockBadge(lkI) : ''}
      <p class="lead">Tambahkan banyak pegawai sekaligus dari Excel/CSV. Data diperiksa dulu di perangkat Anda dan di server sebelum disimpan; impor aman diulang tanpa data ganda.${lkI ? ` Semua baris otomatis masuk ke unit <b>${esc(unitName(lkI))}</b>; kolom unit yang kosong diisi otomatis dan baris unit lain ditolak.` : isSA() ? '' : ' Anda hanya dapat mengimpor pegawai untuk unit Anda.'}</p></div></div>
    ${lkI ? '' : subTabs('impor')}
    <div class="grid c2" style="gap:16px">
      <div class="card card-pad"><div class="row mb-md"><span class="sec-no" style="width:30px;height:30px;border-radius:8px;background:var(--primary-deep);color:#fff;display:grid;place-items:center;font-weight:600">1</span><div><b>Unduh template</b><div class="caption muted">Berisi contoh pengisian, petunjuk, dan daftar referensi unit/jabatan/status</div></div></div>
        <ul class="caption muted" style="margin:0 0 12px;padding-left:18px"><li>Sheet <b>Pegawai</b>: ${IMP_COLS.length} kolom, ${IMP_COLS.filter(c => c[2]).length} wajib (2 baris contoh)</li><li>Sheet <b>Petunjuk</b>: aturan pengisian tiap kolom</li><li>Sheet <b>Referensi</b>: nama unit, jabatan, status & golongan awal</li></ul>
        <button class="btn btn-outline btn-block" data-act="imp2-template"><i class="bi bi-file-earmark-spreadsheet"></i> Unduh template Excel (.xlsx)</button></div>
      <div class="card card-pad"><div class="row mb-md"><span style="width:30px;height:30px;border-radius:8px;background:var(--primary-deep);color:#fff;display:grid;place-items:center;font-weight:600">2</span><div><b>Unggah berkas yang sudah diisi</b><div class="caption muted">.xlsx, .xls, atau .csv • maks. 3.000 baris</div></div></div>
        <label class="dropzone" id="impDrop"><i class="bi bi-cloud-arrow-up" style="font-size:28px"></i><div class="mt-sm">${I ? `<b>${esc(I.file)}</b> • sheet ${esc(I.sheet)} — klik untuk ganti` : '<b>Pilih berkas</b> atau seret ke sini'}</div><input type="file" id="impFile" hidden accept=".xlsx,.xls,.csv"></label></div>
    </div>
    ${I && I.rows ? `
    <div class="card mt-lg"><div class="card-head"><div class="row" style="gap:12px"><span style="width:30px;height:30px;border-radius:8px;background:var(--primary-deep);color:#fff;display:grid;place-items:center;font-weight:600">3</span><div><div class="h3">Pratinjau & pemeriksaan</div><div class="sub">Diperiksa di perangkat Anda — belum ada yang disimpan</div></div></div>
        <div class="row"><span class="badge b-info">${rows.length} baris</span><span class="badge b-ok">${baru} baru</span>${ada ? `<span class="badge b-mute">${ada} sudah terdaftar</span>` : ''}${bad.length ? `<span class="badge b-bad">${bad.length} bermasalah</span>` : ''}</div></div>
      <div class="card-body">
        ${missing.length ? `<div class="banner red"><div class="b-ico"><i class="bi bi-exclamation-lg"></i></div><div>Kolom wajib tidak ditemukan: <b>${missing.map(c => esc(c[1])).join(', ')}</b>. Pastikan judul kolom sama dengan template.</div></div>` : ''}
        <div class="chips mb-md">${IMP_COLS.map(c => `<span class="badge ${I.col[c[0]] !== undefined ? 'b-ok' : c[2] ? 'b-bad' : 'b-mute'}">${I.col[c[0]] !== undefined ? '✓' : c[2] ? '✗' : '–'} ${esc(c[1])}</span>`).join('')}</div>
        <div class="table-wrap" style="max-height:420px;overflow:auto;border:1px solid var(--border);border-radius:var(--r)"><table class="dt responsive"><thead><tr><th>Baris</th><th>Nama</th><th>Unit</th><th>Status</th><th>Pend.</th><th>Golongan</th><th>Hasil pemeriksaan</th></tr></thead><tbody>
          ${rows.slice(0, 300).map(r => `<tr><td data-label="Baris" class="num">${r.baris}</td><td class="primary-cell"><b>${esc(r.nama || '—')}</b>${r.ada ? `<div class="caption muted">Sudah terdaftar: ${esc(r.ada)}</div>` : ''}</td><td data-label="Unit">${esc(r.unit || '-')}</td><td data-label="Status">${r.status ? badgeStatusKep(r.status) : '-'}</td><td data-label="Pend.">${esc(r.jenjang || '-')}</td><td data-label="Golongan">${esc(r.gol || '-')}</td>
            <td data-label="Hasil">${r.err.length ? r.err.map(e => `<div style="color:var(--bad-tx)"><i class="bi bi-x-circle"></i> ${esc(e)}</div>`).join('') : `<span class="badge ${r.ada ? 'b-mute' : 'b-ok'}">${r.ada ? (I.overwrite ? 'Akan diperbarui' : 'Dilewati') : 'Siap ditambah'}</span>`}${r.warn.map(w => `<div class="caption" style="color:var(--warn-tx)"><i class="bi bi-exclamation-triangle"></i> ${esc(w)}</div>`).join('')}</td></tr>`).join('')}
        </tbody></table></div>
        ${rows.length > 300 ? `<p class="caption muted mt-sm">Menampilkan 300 dari ${rows.length} baris.</p>` : ''}
        ${bad.length ? `<p class="caption mt-sm" style="color:var(--bad-tx)"><i class="bi bi-info-circle"></i> Baris bermasalah akan dilewati atau disimpan tanpa kolom yang salah. Sebaiknya perbaiki di Excel lalu unggah ulang.</p>` : ''}
        <label class="check mt-md"><input type="checkbox" id="impOver2" ${I.overwrite ? 'checked' : ''}> Perbarui data pegawai yang sudah terdaftar (dicocokkan lewat NIK / NRP). Status aktif tidak diubah.</label>
        <div class="row mt-md" style="justify-content:flex-end"><button class="btn btn-ghost" data-act="imp2-reset">Batal</button><button class="btn btn-outline" data-act="imp2-run" data-dry="1" ${missing.length ? 'disabled' : ''}><i class="bi bi-search"></i> Periksa di server</button><button class="btn btn-primary" data-act="imp2-run" ${missing.length || !ok ? 'disabled' : ''}><i class="bi bi-cloud-upload"></i> Impor ${ok} pegawai</button></div>
      </div></div>` : ''}
    ${res ? `<div class="card mt-lg"><div class="card-head"><div class="h3">${res.dryRun ? 'Hasil pemeriksaan server (belum disimpan)' : 'Hasil impor'}</div>${!res.dryRun ? '<button class="btn btn-sm btn-primary" data-nav="pegawai">Lihat daftar pegawai</button>' : ''}</div><div class="card-body">
      <div class="kpis" style="margin-bottom:12px">${[['Baris dibaca', res.report.source, ''], [res.dryRun ? 'Akan ditambah' : 'Ditambah', res.report.inserted, 'b-ok'], [res.dryRun ? 'Akan diperbarui' : 'Diperbarui', res.report.updated, 'b-info'], ['Dilewati', res.report.skipped, 'b-mute']].map(x => `<div class="card kpi"><div class="k-label">${x[0]}</div><div class="k-val">${x[1]}</div></div>`).join('')}</div>
      ${res.warnings.length ? `<details ${res.warnings.length < 8 ? 'open' : ''}><summary class="lbl" style="cursor:pointer">Peringatan (${res.warnings.length})</summary><ul class="caption">${res.warnings.map(w => `<li>${esc(w)}</li>`).join('')}</ul></details>` : ''}
      ${res.detail && res.detail.length ? `<details><summary class="lbl" style="cursor:pointer">Rincian per baris (${res.detail.length})</summary><div class="table-wrap" style="max-height:320px;overflow:auto"><table class="dt"><thead><tr><th>Baris</th><th>Nama</th><th>Aksi</th><th>Keterangan</th></tr></thead><tbody>${res.detail.map(d => `<tr><td class="num">${d.baris}</td><td>${esc(d.nama)}</td><td><span class="badge ${d.aksi === 'tambah' ? 'b-ok' : d.aksi === 'perbarui' ? 'b-info' : 'b-mute'}">${esc(d.aksi)}</span></td><td class="caption">${esc(d.alasan)}</td></tr>`).join('')}</tbody></table></div></details>` : ''}
    </div></div>` : ''}`;
  const inp = $('#impFile'), dz = $('#impDrop');
  inp.onchange = (e) => e.target.files[0] && readImportFile(e.target.files[0]);
  dz.ondragover = (e) => { e.preventDefault(); dz.classList.add('drag'); }; dz.ondragleave = () => dz.classList.remove('drag');
  dz.ondrop = (e) => { e.preventDefault(); dz.classList.remove('drag'); if (e.dataTransfer.files[0]) readImportFile(e.dataTransfer.files[0]); };
  const ov = $('#impOver2'); if (ov) ov.onchange = (e) => { S.imp2.overwrite = e.target.checked; S.imp2.result = null; RENDER.impor(sec); };
};
async function runImport2(el) {
  const I = S.imp2, dry = !!el.dataset.dry;
  if (!dry && !await confirmDialog({ title: 'Impor data pegawai?', message: `Data dari <b>${esc(I.file)}</b> akan disimpan ke database${I.overwrite ? ', termasuk memperbarui pegawai yang sudah terdaftar' : ''}. Impor aman diulang — data yang sama tidak akan ganda.`, okLabel: 'Impor sekarang' })) return;
  btnBusy(el, true, dry ? 'Memeriksa…' : 'Mengimpor…');
  // Kirim nilai mentah (string) — tanggal dinormalisasi ke yyyy-mm-dd bila dikenali
  const dateCols = ['Tanggal_Mulai_Kerja', 'TMT_Tetap', 'Tanggal_Akhir_Kontrak', 'Tanggal_Lahir'].map(f => I.col[f]).filter(i => i !== undefined);
  const values = I.values.map((r, i) => i === 0 ? r : r.map((c, j) => dateCols.includes(j) ? (impDate(c) || c) : c));
  call('importPegawaiBerkas', S.token, { namaBerkas: I.file, values, dryRun: dry, overwrite: I.overwrite, unitKunci: I.unitKunci || '' })
    .then(r => { I.result = r.data; toast(r.message, 'ok'); if (!dry) { refreshData().then(() => { if (S.route.page === 'impor') RENDER.impor($('#page-impor')); }); } RENDER.impor($('#page-impor')); setTimeout(() => { const c = $$('#page-impor .card'); c.length && c[c.length - 1].scrollIntoView({ behavior: 'smooth' }); }, 60); })
    .catch(e => toast(e.message, 'err')).finally(() => btnBusy(el, false));
}

/** Bilah menu unit di halaman Master Data: Tambah • Pengajuan • Pencarian untuk unit terpilih. */
function paintUnitBar() {
  const box = $('#pgUnitBar'); if (!box) return;
  const L = S.list, t = $('#pgTitle');
  if (t) t.textContent = L.unit ? 'Master Data ' + unitName(L.unit) : 'Master Data — Semua Unit';
  if (!L.unit) { box.innerHTML = ''; return; }
  const peg = S.data.pegawai.filter(p => p.Unit_ID === L.unit), aktif = peg.filter(p => p.Status_Aktif === 'Aktif').length;
  const pend = (pendingByUnit()[L.unit] || 0);
  const sub = unitSubMenu();
  box.innerHTML = `<div class="unit-bar"><div class="ub-name"><span class="ub-badge"><i class="bi bi-building"></i></span><div><b>Unit ${esc(unitName(L.unit))}</b><div class="caption muted">${aktif} pegawai aktif • ${peg.length - aktif} arsip</div></div></div>
    <div class="ub-acts">${sub.map((x, i) => `<button class="ub-btn ub-${i}" data-nav="${x[0]}" data-unit="${esc(L.unit)}"><i class="bi ${x[2]}"></i><span>${x[1]}</span>${x[0] === 'pengajuan' && pend && canEdit() ? `<b class="count">${pend}</b>` : ''}</button>`).join('')}
    <button class="ub-btn ub-all" data-nav="pegawai" data-unit=""><i class="bi bi-grid"></i><span>Semua unit</span></button></div></div>`;
}

// ════════════════════════ 10b. HAPUS PEGAWAI (per nama, per unit, semua unit, hasil filter) ══════════════
let HP = null;
const HP_MODE = [['nama', 'Berdasarkan nama', 'bi-person'], ['unit', 'Per unit / semua unit', 'bi-buildings'], ['filter', 'Hasil pencarian & filter', 'bi-funnel']];
function hpUnits() { const lk = S.route.page === 'pegawai' ? lockedUnit() : ''; return activeUnits().filter(u => (isSA() || myUnits().includes(u.ID_Unit)) && (!lk || u.ID_Unit === lk)); }
const hpScope = (p) => { const lk = S.route.page === 'pegawai' ? lockedUnit() : ''; return !lk || p.Unit_ID === lk; };
function hpCandidates() {
  const all = S.data.pegawai.filter(hpScope);
  if (HP.mode === 'pilih') return all.filter(p => HP.fixed.includes(p.ID_Pegawai));
  if (HP.mode === 'filter') return filteredPegawai();
  if (HP.mode === 'unit') return all.filter(p => (HP.unit === 'ALL' ? hpUnits().some(u => u.ID_Unit === p.Unit_ID) || isSA() : p.Unit_ID === HP.unit) && (!HP.aktif || p.Status_Aktif === HP.aktif) && (!HP.status || p.Status_Kepegawaian === HP.status));
  return all.filter(p => HP.sel.has(p.ID_Pegawai));
}
const hpTarget = () => hpCandidates().filter(p => !HP.ex.has(p.ID_Pegawai));
function openHapus(mode, ids) {
  HP = { mode, fixed: ids || [], q: '', unit: hpUnits().length === 1 ? hpUnits()[0].ID_Unit : S.ui.unit !== 'ALL' ? S.ui.unit : (isSA() ? 'ALL' : (hpUnits()[0] || {}).ID_Unit || 'ALL'), aktif: '', status: '', sel: new Set(), ex: new Set() };
  openModal({ title: 'Hapus Pegawai (permanen)', wide: true, body: '<div id="hpBody"></div>',
    foot: `<button class="btn btn-outline" data-close-modal>Batal</button><button class="btn btn-danger" id="hpGo" disabled><i class="bi bi-trash3"></i> Hapus permanen</button>`, onClose: () => { HP = null; } });
  $('#hpGo').onclick = doHapus;
  paintHapus();
}
function paintHapus() {
  const box = $('#hpBody'); if (!box || !HP) return;
  const cand = hpCandidates(), tg = hpTarget();
  const perUnit = {}; tg.forEach(p => perUnit[unitName(p.Unit_ID)] = (perUnit[unitName(p.Unit_ID)] || 0) + 1);
  let crit = '';
  if (HP.mode === 'nama') {
    const q = HP.q.toLowerCase().trim();
    const hits = q.length >= 2 ? S.data.pegawai.filter(hpScope).filter(p => [p.Nama_Lengkap, p.NRP_NRK, p.NIK].join(' ').toLowerCase().includes(q)).slice(0, 30) : [];
    crit = `<div class="field"><label for="hpQ">Cari nama / NRP / NIK</label><div class="search"><i class="bi bi-search"></i><input id="hpQ" class="input" value="${esc(HP.q)}" placeholder="Ketik minimal 2 huruf…" autocomplete="off"></div><div class="hint">Klik nama untuk menambah/menghapus dari daftar yang akan dihapus.</div></div>
      ${q.length >= 2 ? `<div class="hp-hits">${hits.length ? hits.map(p => `<label class="hp-row"><input type="checkbox" data-hpsel="${esc(p.ID_Pegawai)}" ${HP.sel.has(p.ID_Pegawai) ? 'checked' : ''}> ${avatarHtml(p, 'sm')}<span class="grow"><b>${esc(p.Nama_Lengkap)}</b><span class="caption muted"> • ${esc(p.NRP_NRK)} • ${esc(unitName(p.Unit_ID))} • ${esc(p.Status_Kepegawaian)}</span></span>${badgeStatusAktif(p.Status_Aktif)}</label>`).join('') : '<div class="caption muted">Tidak ditemukan.</div>'}</div>` : ''}`;
  } else if (HP.mode === 'unit') {
    crit = `<div class="grid c3"><div class="field"><label for="hpUnit">Unit</label><select id="hpUnit" class="select input">${hpUnits().length > 1 ? `<option value="ALL" ${HP.unit === 'ALL' ? 'selected' : ''}>${isSA() ? 'Semua unit (' + activeUnits().length + ' unit)' : 'Semua unit saya'}</option>` : ''}${optionList(hpUnits(), HP.unit, 'ID_Unit', 'Nama_Unit')}</select></div>
      <div class="field"><label for="hpAktif">Keaktifan</label><select id="hpAktif" class="select input">${[['', 'Semua (aktif & arsip)'], ['Nonaktif', 'Hanya arsip (nonaktif)'], ['Aktif', 'Hanya aktif']].map(o => `<option value="${o[0]}" ${HP.aktif === o[0] ? 'selected' : ''}>${o[1]}</option>`).join('')}</select></div>
      <div class="field"><label for="hpStatus">Status kepegawaian</label><select id="hpStatus" class="select input"><option value="">Semua status</option>${S.data.statusKepegawaian.map(x => `<option ${HP.status === x.Kode ? 'selected' : ''}>${esc(x.Kode)}</option>`).join('')}</select></div></div>`;
  } else if (HP.mode === 'filter') {
    crit = `<div class="banner"><div class="b-ico"><i class="bi bi-funnel"></i></div><div>Memakai kata kunci & filter yang sedang aktif di tabel Data Pegawai${S.list.q ? ` (“${esc(S.list.q)}”)` : ''}${S.list.unit ? ' • unit ' + esc(unitName(S.list.unit)) : ''}${S.ui.unit !== 'ALL' ? ' • unit global ' + esc(unitName(S.ui.unit)) : ''}. Tutup jendela ini untuk mengubah filter.</div></div>`;
  }
  box.innerHTML = `
    <div class="banner red"><div class="b-ico"><i class="bi bi-exclamation-octagon"></i></div><div><b>Penghapusan permanen tidak dapat dibatalkan.</b> Data pegawai, riwayat jabatan, daftar dokumen, pengajuan, dan kontak CRM ikut terhapus; akun login pegawai dinonaktifkan; folder berkas Drive dipindah ke Sampah (bisa dipulihkan 30 hari). Rekap/snapshot periode lama tetap utuh. Untuk pegawai yang keluar/pensiun, sebaiknya gunakan <b>Arsip (nonaktifkan)</b>.</div></div>
    ${HP.mode !== 'pilih' ? `<div class="tabs" role="tablist">${HP_MODE.map(m => `<button class="tab ${HP.mode === m[0] ? 'on' : ''}" data-hpmode="${m[0]}" type="button"><i class="bi ${m[2]}"></i>${m[1]}</button>`).join('')}</div>` : ''}
    ${crit}
    <div class="card mt-md"><div class="card-head"><div><div class="h3">${tg.length} pegawai akan dihapus</div><div class="sub">${Object.keys(perUnit).map(k => `${esc(k)}: ${perUnit[k]}`).join(' • ') || 'Belum ada yang dipilih'}${HP.ex.size ? ` • ${HP.ex.size} dikecualikan` : ''}</div></div>
      ${cand.length && HP.mode !== 'nama' ? `<label class="check"><input type="checkbox" id="hpAll" ${HP.ex.size ? '' : 'checked'}> Pilih semua</label>` : ''}</div>
      <div class="hp-list">${cand.slice(0, 200).map(p => `<label class="hp-row"><input type="checkbox" data-hpex="${esc(p.ID_Pegawai)}" ${HP.ex.has(p.ID_Pegawai) ? '' : 'checked'}><span class="grow"><b>${esc(p.Nama_Lengkap)}</b> <span class="caption muted">${esc(p.NRP_NRK)} • ${esc(unitName(p.Unit_ID))} • ${esc(p.Status_Kepegawaian)}</span></span>${badgeStatusAktif(p.Status_Aktif)}</label>`).join('') || `<div class="card-pad caption muted">Tidak ada pegawai.</div>`}
      ${cand.length > 200 ? `<div class="card-pad caption muted">… dan ${cand.length - 200} lainnya (ikut dihapus).</div>` : ''}</div></div>
    <div class="grid c2 mt-md"><div class="field"><label for="hpAlasan">Alasan penghapusan <span class="req">*</span></label><input id="hpAlasan" class="input" value="${esc(HP.alasan || '')}" placeholder="mis. data ganda / salah input saat impor"></div>
      <div class="field"><label for="hpKonf">Ketik <b class="mono">HAPUS</b> untuk konfirmasi <span class="req">*</span></label><input id="hpKonf" class="input mono" value="${esc(HP.konf || '')}" autocomplete="off" placeholder="HAPUS"></div></div>`;
  const q = $('#hpQ'); if (q) { q.oninput = debounce(() => { HP.q = q.value; paintHapus(); const x = $('#hpQ'); x.focus(); x.setSelectionRange(x.value.length, x.value.length); }, 200); }
  $$('[data-hpmode]', box).forEach(b => b.onclick = () => { HP.mode = b.dataset.hpmode; HP.ex.clear(); paintHapus(); });
  $$('[data-hpsel]', box).forEach(c => c.onchange = () => { c.checked ? HP.sel.add(c.dataset.hpsel) : HP.sel.delete(c.dataset.hpsel); HP.ex.delete(c.dataset.hpsel); paintHapus(); });
  $$('[data-hpex]', box).forEach(c => c.onchange = () => { if (HP.mode === 'nama' && !c.checked) HP.sel.delete(c.dataset.hpex); else c.checked ? HP.ex.delete(c.dataset.hpex) : HP.ex.add(c.dataset.hpex); paintHapus(); });
  const all = $('#hpAll'); if (all) all.onchange = () => { HP.ex = all.checked ? new Set() : new Set(cand.map(p => p.ID_Pegawai)); paintHapus(); };
  [['hpUnit', 'unit'], ['hpAktif', 'aktif'], ['hpStatus', 'status']].forEach(([id, k]) => { const el = $('#' + id); if (el) el.onchange = () => { HP[k] = el.value; HP.ex.clear(); paintHapus(); }; });
  const cek = () => { HP.alasan = $('#hpAlasan').value; HP.konf = $('#hpKonf').value; $('#hpGo').disabled = !(hpTarget().length && HP.alasan.trim().length >= 5 && HP.konf.trim().toUpperCase() === 'HAPUS'); $('#hpGo').innerHTML = `<i class="bi bi-trash3"></i> Hapus permanen ${hpTarget().length} pegawai`; };
  $('#hpAlasan').oninput = cek; $('#hpKonf').oninput = cek; cek();
}
function doHapus() {
  const tg = hpTarget(), ids = tg.map(p => p.ID_Pegawai), set = new Set(ids), opsi = { alasan: HP.alasan.trim(), konfirmasi: HP.konf.trim() };
  if (!ids.length) return;
  modalOnClose = null; closeModal(); HP = null;
  const keys = ['pegawai', 'riwayat', 'dokumen', 'pengajuan'].filter(k => Array.isArray(S.data[k]));
  optimistic({ keys, apply: () => { keys.forEach(k => { S.data[k] = S.data[k].filter(x => !set.has(x.ID_Pegawai)); }); ids.forEach(id => S.list.selected.delete(id)); },
    request: () => call('hapusPegawai', S.token, ids, opsi), success: (r) => toast(r.message, 'ok') }).then(() => { if (S.route.page === 'profil' && set.has((S.route.params || {}).id)) go('pegawai'); }).catch(() => { });
}

// ════════════════════════ 10c. PENCARIAN DATA PEGAWAI ════════════════════════
/* Semua kriteria dihitung di perangkat (instan, tanpa server): unit, nama, golongan/pangkat,
   lama kerja, pensiun (guru 60 / karyawan 58), naik berkala, naik pangkat. */
function inPeriode(d, mode, dari, sampai) {
  if (!d) return false;
  const t = todayIso(), y = +t.slice(0, 4), addM = (n) => { const x = new Date(); x.setMonth(x.getMonth() + n); return isoDate(x); };
  switch (mode) {
    case 'sudah': return d <= t;
    case 'bulanIni': return d.slice(0, 7) === t.slice(0, 7);
    case 'bulanDepan': return d.slice(0, 7) === addM(1).slice(0, 7);
    case '3': return d >= t && d <= addM(3);
    case '6': return d >= t && d <= addM(6);
    case '12': return d >= t && d <= addM(12);
    case 'tahunIni': return +d.slice(0, 4) === y;
    case 'tahunDepan': return +d.slice(0, 4) === y + 1;
    case '5th': return d >= t && d <= addYears(t, 5);
    case 'rentang': return (!dari || d >= dari) && (!sampai || d <= sampai);
    default: return true;
  }
}
const PERIODE_OPS = (extra) => `<option value="">Semua</option>${extra || ''}<option value="bulanIni">Bulan ini</option><option value="bulanDepan">Bulan depan</option><option value="3">≤ 3 bulan ke depan</option><option value="6">≤ 6 bulan ke depan</option><option value="12">≤ 12 bulan ke depan</option><option value="tahunIni">Tahun ini (${todayIso().slice(0, 4)})</option><option value="tahunDepan">Tahun depan (${+todayIso().slice(0, 4) + 1})</option><option value="rentang">Rentang tanggal…</option>`;
/** Masa kerja 20 tahun dihitung dari TAHUN masuk kerja: genap pada tahun (tahun TMT + 20). */
const mkTarget = () => Number(setting('Masa_Kerja_Penghargaan')) || 20;
function mk20(p) {
  const t = String(p.Tanggal_Mulai_Kerja || '');
  if (!/^\d{4}/.test(t)) return { tahun: null, tanggal: '', lamaTahun: null, sudah: false };
  const n = mkTarget(), th = +t.slice(0, 4) + n, now = +todayIso().slice(0, 4);
  return { tahun: th, tanggal: /^\d{4}-\d{2}-\d{2}$/.test(t) ? addYears(t, n) : '', lamaTahun: now - +t.slice(0, 4), sudah: now >= th };
}
function cariRows() {
  const C = S.cari, q = C.nama.trim().toLowerCase();
  const lkR = S.route.page === 'cari' ? lockedUnit() : '';
  const rows = S.data.pegawai.filter(p => (!C.aktif || p.Status_Aktif === C.aktif) && inGlobalUnit(p) && (!lkR || p.Unit_ID === lkR)).map(p => {
    const g = golongan(p), mk = masaKerja(p.Tanggal_Mulai_Kerja), ps = pensiun(p), bk = berkala(p), kp = pangkat(p);
    return { p, g, mk, ps, bk, kp, kat: ps.kategori, us: usia(p.Tanggal_Lahir), m20: mk20(p) };
  }).filter(r => {
    const p = r.p;
    if (q && ![p.Nama_Lengkap, p.NRP_NRK].join(' ').toLowerCase().includes(q)) return false;
    if (C.unit && p.Unit_ID !== C.unit) return false;
    if (C.kategori && r.kat !== C.kategori) return false;
    if (C.status && p.Status_Kepegawaian !== C.status) return false;
    if (C.gol === '__belum' && r.g.hak) return false;
    if (C.gol && C.gol !== '__belum' && (C.gol.length <= 3 && !C.gol.includes('/') ? r.g.kini.split('/')[0] !== C.gol : r.g.kini !== C.gol)) return false;
    if (C.mkMin !== '' && r.mk.bulan < Number(C.mkMin) * 12) return false;
    if (C.mkMax !== '' && r.mk.bulan >= (Number(C.mkMax) + 1) * 12) return false;
    if (C.mk20) {
      const m = r.m20, y = +todayIso().slice(0, 4);
      if (m.tahun === null) return false;
      if (C.mk20 === 'sudah' && !m.sudah) return false;
      if (C.mk20 === 'tahunIni' && m.tahun !== y) return false;
      if (C.mk20 === 'tahunDepan' && m.tahun !== y + 1) return false;
      if (C.mk20 === '5th' && !(m.tahun > y && m.tahun <= y + 5)) return false;
      if (C.mk20 === 'belum' && m.sudah) return false;
      if (C.mk20 === 'rentang' && !inPeriode(m.tanggal, 'rentang', C.dari, C.sampai)) return false;
    }
    const ext = p.Pensiun_Diperpanjang === 'Ya';
    if (C.pensiun === 'diperpanjang') { if (!ext) return false; }
    else if (C.pensiun === 'sudah') { if (ext || !inPeriode(r.ps.tanggal, 'sudah')) return false; }
    else if (C.pensiun === 'semuaPensiun') { if (!(ext || inPeriode(r.ps.tanggal, 'sudah'))) return false; }
    else if (C.pensiun && !inPeriode(r.ps.tanggal, C.pensiun, C.dari, C.sampai)) return false;
    // Naik berkala/pangkat: cocok bila jatuh tempo berikutnya ATAU yang terakhir berada di periode (mis. "tahun ini" termasuk yang sudah lewat)
    if (C.berkala && !(inPeriode(r.bk.berikutnya, C.berkala, C.dari, C.sampai) || inPeriode(r.bk.terakhir, C.berkala, C.dari, C.sampai))) return false;
    if (C.kp && !(inPeriode(r.kp.berikutnya, C.kp, C.dari, C.sampai) || inPeriode(r.kp.terakhir, C.kp, C.dari, C.sampai))) return false;
    return true;
  });
  const key = { nama: r => r.p.Nama_Lengkap.toLowerCase(), unit: r => unitName(r.p.Unit_ID) + r.p.Nama_Lengkap, gol: r => -(GOLONGAN.indexOf(r.g.kini)), mk: r => -r.mk.bulan,
    pensiun: r => r.ps.tanggal || '9999', mk20: r => r.m20.tahun || 9999, berkala: r => r.bk.berikutnya || '9999', kp: r => r.kp.berikutnya || '9999', usia: r => -(r.us || 0) }[C.sort] || (r => r.p.Nama_Lengkap);
  return rows.sort((a, b) => { const x = key(a), y = key(b); return x > y ? 1 : x < y ? -1 : 0; });
}
const CARI_PRESET = [
  ['pensiunTahun', 'Pensiun tahun ini', { pensiun: 'tahunIni', sort: 'pensiun' }], ['pensiunSudah', 'Sudah usia pensiun (belum diproses)', { pensiun: 'sudah', sort: 'pensiun' }], ['pensiunPHL', 'Pensiun diperpanjang (PHL)', { pensiun: 'diperpanjang', sort: 'pensiun' }],
  ['pensiun5', 'Pensiun ≤ 5 tahun', { pensiun: '5th', sort: 'pensiun' }], ['berkalaBulan', 'Naik berkala bulan ini', { berkala: 'bulanIni', sort: 'berkala' }],
  ['berkalaTahun', 'Naik berkala tahun ini', { berkala: 'tahunIni', sort: 'berkala' }], ['kpTahun', 'Naik pangkat tahun ini', { kp: 'tahunIni', sort: 'kp' }],
  ['mk20sudah', 'Masa kerja 20 tahun (sudah)', { mk20: 'sudah', sort: 'mk' }], ['mk20tahun', 'Genap 20 tahun kerja tahun ini', { mk20: 'tahunIni', sort: 'nama' }], ['belumTetap', 'Belum diangkat tetap', { gol: '__belum' }]
];
const CARI_KOSONG = { nama: '', unit: '', kategori: '', status: '', gol: '', mkMin: '', mkMax: '', mk20: '', pensiun: '', berkala: '', kp: '', dari: '', sampai: '', aktif: 'Aktif', sort: 'nama', limit: 50 };
RENDER.cari = (sec) => {
  const C = S.cari;
  if (!sec.dataset.built) {
    const units = activeUnits().filter(u => isSA() || role() === ROLE.PEMBINA || myUnits().includes(u.ID_Unit));
    const sel = (k, label, opts, cls = '') => `<div class="${cls}"><label class="lbl" for="cr_${k}">${label}</label><select class="select input" id="cr_${k}" data-cari="${k}">${opts}</select></div>`;
    sec.innerHTML = `
    <div class="page-head"><div><span class="eyebrow">Penelusuran Cepat</span><h1 class="h1 mt-sm" id="crTitle">Pencarian Data Pegawai</h1><span id="crLock"></span>
      <p class="lead">Cari guru & karyawan berdasarkan unit, nama, golongan/pangkat, lama kerja, usia pensiun (guru ${esc(setting('Usia_Pensiun_Guru') || 60)} th, karyawan ${esc(setting('Usia_Pensiun_Karyawan') || 58)} th), serta jadwal naik berkala & pangkat. Hasil muncul seketika.</p></div>
      <div class="actions">${canEdit() && role() !== ROLE.KEPALA ? '<button class="btn btn-outline" data-act="cari-wa"><i class="bi bi-whatsapp"></i> Kirim WA ke hasil</button>' : ''}<button class="btn btn-outline" data-act="cari-print"><i class="bi bi-printer"></i> Cetak</button><button class="btn btn-primary" data-act="cari-xlsx"><i class="bi bi-file-earmark-spreadsheet"></i> Ekspor Excel</button></div></div>
    <div class="card mb-md" id="crFilter"><div class="card-body">
      <div class="lbl">Pencarian cepat</div><div class="chips mb-md" id="crPreset">${CARI_PRESET.map(x => `<button class="chip" data-act="cari-preset" data-k="${x[0]}">${esc(x[1])}</button>`).join('')}</div>
      <div class="grid c4" style="gap:12px 16px">
        <div class="span2"><label class="lbl" for="cr_nama">Nama / NRP</label><div class="search" style="position:relative"><i class="bi bi-search" style="position:absolute;left:12px;top:11px;color:var(--text-3)"></i><input id="cr_nama" class="input" style="padding-left:38px" data-cari="nama" placeholder="Ketik nama atau NRP…" autocomplete="off"></div></div>
        ${sel('unit', 'Unit', `<option value="">Semua unit</option>${optionList(units, '', 'ID_Unit', 'Nama_Unit')}`)}
        ${sel('kategori', 'Guru / karyawan', '<option value="">Semua</option><option>Guru</option><option>Karyawan</option>')}
        ${sel('status', 'Status kepegawaian', `<option value="">Semua status</option>${S.data.statusKepegawaian.filter(x => x.Status !== 'Nonaktif').map(x => `<option value="${esc(x.Kode)}">${esc(x.Kode)} — ${esc(x.Nama_Status)}</option>`).join('')}`)}
        ${sel('gol', 'Golongan / pangkat', `<option value="">Semua</option><option value="__belum">Belum bergolongan (GTT/KTT/PHL)</option><optgroup label="Per golongan">${['I', 'II', 'III', 'IV'].map(x => `<option value="${x}">Golongan ${x} (semua ruang)</option>`).join('')}</optgroup><optgroup label="Per ruang / pangkat">${GOLONGAN.map((g, i) => `<option value="${g}">${g} — ${PANGKAT[i]}</option>`).join('')}</optgroup>`)}
        <div><label class="lbl" for="cr_mkMin">Lama kerja (tahun)</label><div class="row" style="flex-wrap:nowrap"><input id="cr_mkMin" class="input" type="number" min="0" max="60" data-cari="mkMin" placeholder="Min"><span class="muted">–</span><input id="cr_mkMax" class="input" type="number" min="0" max="60" data-cari="mkMax" placeholder="Maks"></div></div>
        ${sel('mk20', `Masa kerja ${mkTarget()} tahun (dari tahun masuk)`, `<option value="">Semua</option><option value="sudah">Sudah ≥ ${mkTarget()} tahun</option><option value="tahunIni">Genap ${mkTarget()} tahun pada ${todayIso().slice(0, 4)}</option><option value="tahunDepan">Genap ${mkTarget()} tahun pada ${+todayIso().slice(0, 4) + 1}</option><option value="5th">Genap ${mkTarget()} tahun dalam 5 tahun ke depan</option><option value="belum">Belum ${mkTarget()} tahun</option><option value="rentang">Rentang tanggal…</option>`)}
        ${sel('aktif', 'Keaktifan', '<option value="Aktif">Aktif</option><option value="Nonaktif">Nonaktif (arsip)</option><option value="">Semua</option>')}
        ${sel('pensiun', 'Pensiun (guru 60 / karyawan 58)', PERIODE_OPS('<option value="sudah">Sudah usia pensiun — belum diproses</option><option value="diperpanjang">Pensiun diperpanjang (PHL)</option><option value="semuaPensiun">Semua yang sudah usia pensiun</option><option value="5th">≤ 5 tahun ke depan</option>'))}
        ${sel('berkala', 'Naik berkala (GT/KT)', PERIODE_OPS())}
        ${sel('kp', 'Naik pangkat/golongan (GT/KT)', PERIODE_OPS())}
        <div id="crRange" class="span2" hidden><label class="lbl">Rentang tanggal</label><div class="row" style="flex-wrap:nowrap"><input type="date" class="input" data-cari="dari" id="cr_dari"><span class="muted">s.d.</span><input type="date" class="input" data-cari="sampai" id="cr_sampai"></div></div>
        ${sel('sort', 'Urutkan', '<option value="nama">Nama (A–Z)</option><option value="unit">Unit</option><option value="gol">Golongan tertinggi</option><option value="mk">Masa kerja terlama</option><option value="mk20">Genap ${mkTarget()} th terdekat</option><option value="usia">Usia tertua</option><option value="pensiun">Pensiun terdekat</option><option value="berkala">Berkala terdekat</option><option value="kp">Kenaikan pangkat terdekat</option>')}
      </div>
      <div class="row mt-md" style="justify-content:space-between"><div class="chips" id="crChips"></div><button class="btn btn-ghost btn-sm" data-act="cari-reset"><i class="bi bi-arrow-counterclockwise"></i> Reset semua kriteria</button></div>
    </div></div>
    <div id="crHasil"></div>`;
    sec.dataset.built = '1';
    $('#cr_nama').addEventListener('input', debounce(e => { C.nama = e.target.value; C.limit = 50; paintCari(); }, 120));
    ['mkMin', 'mkMax'].forEach(k => $('#cr_' + k).addEventListener('input', debounce(e => { C[k] = e.target.value; C.limit = 50; paintCari(); }, 200)));
  }
  Object.keys(CARI_KOSONG).forEach(k => { const el = $('#cr_' + k); if (el && el.value !== String(C[k])) el.value = C[k]; });
  const lkC = lockedUnit(); if (lkC) C.unit = lkC;
  const cu = $('#cr_unit'); if (cu) { if (lkC && cu.value !== lkC) cu.value = lkC; cu.disabled = !!lkC; }
  $('#crTitle').textContent = C.unit ? 'Pencarian Data Pegawai ' + unitName(C.unit) : 'Pencarian Data Pegawai';
  $('#crLock').innerHTML = lkC ? lockBadge(lkC) : '';
  paintCari();
};
function paintCari() {
  const C = S.cari, rows = cariRows(), box = $('#crHasil'); if (!box) return;
  $('#crRange').hidden = ![C.pensiun, C.berkala, C.kp, C.mk20].includes('rentang');
  const per2 = { diperpanjang: 'diperpanjang (PHL)', semuaPensiun: 'semua sudah usia pensiun', sudah: 'belum diproses' };
  const label = { pensiun: 'Pensiun', berkala: 'Berkala', kp: 'Naik pangkat' }, per = { sudah: 'sudah usia pensiun', bulanIni: 'bulan ini', bulanDepan: 'bulan depan', '3': '≤ 3 bln', '6': '≤ 6 bln', '12': '≤ 12 bln', tahunIni: 'tahun ini', tahunDepan: 'tahun depan', '5th': '≤ 5 th', rentang: 'rentang' };
  const chips = [];
  if (C.nama) chips.push(['nama', `“${C.nama}”`]); if (C.unit && !lockedUnit()) chips.push(['unit', unitName(C.unit)]); if (C.kategori) chips.push(['kategori', C.kategori]); if (C.status) chips.push(['status', C.status]);
  if (C.gol) chips.push(['gol', C.gol === '__belum' ? 'Belum bergolongan' : 'Gol ' + C.gol]); if (C.mkMin !== '' || C.mkMax !== '') chips.push(['mk', `Masa kerja ${C.mkMin || 0}–${C.mkMax || '∞'} th`]);
  if (C.mk20) chips.push(['mk20', { sudah: `Masa kerja ≥ ${mkTarget()} th`, tahunIni: `Genap ${mkTarget()} th tahun ini`, tahunDepan: `Genap ${mkTarget()} th tahun depan`, '5th': `Genap ${mkTarget()} th ≤ 5 th`, belum: `Belum ${mkTarget()} th`, rentang: `Genap ${mkTarget()} th (rentang)` }[C.mk20]]);
  ['pensiun', 'berkala', 'kp'].forEach(k => C[k] && chips.push([k, `${label[k]}: ${(k === 'pensiun' && per2[C[k]]) || per[C[k]]}`]));
  $('#crChips').innerHTML = chips.map(c => `<button class="chip" data-act="cari-clear" data-k="${c[0]}">${esc(c[1])} <i class="bi bi-x"></i></button>`).join('') || '<span class="caption muted">Belum ada kriteria — menampilkan semua pegawai.</span>';
  const guru = rows.filter(r => r.kat === 'Guru').length, today = todayIso();
  const view = rows.slice(0, C.limit);
  box.innerHTML = `<div class="card"><div class="card-head"><div><div class="h3">${rows.length} pegawai ditemukan</div><div class="sub">${guru} guru • ${rows.length - guru} karyawan${S.ui.unit !== 'ALL' ? ' • unit ' + esc(unitName(S.ui.unit)) : ''}</div></div></div>
    ${rows.length ? `<div class="table-wrap"><table class="dt responsive" id="crTable"><thead><tr><th>Pegawai</th><th>Unit</th><th>Status</th><th>Gol / Pangkat</th><th>Lama kerja</th><th>Masa kerja ${mkTarget()} th</th><th>Usia</th><th>Pensiun</th><th>Berkala berikutnya</th><th>Naik pangkat berikutnya</th></tr></thead><tbody>
      ${view.map(r => { const p = r.p; return `<tr class="clickable" data-act="open-profil" data-id="${esc(p.ID_Pegawai)}">
        <td class="primary-cell"><div class="person">${avatarHtml(p, 'sm')}<div class="grow"><div class="p-name truncate">${esc(p.Nama_Lengkap)}</div><div class="p-sub">${esc(p.NRP_NRK)} • ${esc(r.kat)} • ${esc(jabName(p.Jabatan_ID))}</div></div></div></td>
        <td data-label="Unit"><span class="badge b-unit">${esc(unitName(p.Unit_ID))}</span></td>
        <td data-label="Status">${badgeStatusKep(p.Status_Kepegawaian)}</td>
        <td data-label="Gol">${r.g.hak ? `<b>${esc(r.g.kini || '-')}</b><div class="caption muted">${esc(r.g.pangkat)}</div>` : '<span class="caption muted">Belum bergolongan</span>'}</td>
        <td data-label="Lama kerja" class="num">${esc(r.mk.teks)}<div class="caption muted">Masuk ${thnTampil(p.Tanggal_Mulai_Kerja)}</div></td>
        <td data-label="Masa kerja ${mkTarget()} th" class="num">${r.m20.tahun === null ? '-' : r.m20.sudah ? `<span class="badge b-ok"><i class="bi bi-award"></i> Sudah</span><div class="caption muted">sejak ${r.m20.tahun} • ${r.m20.lamaTahun} th</div>` : `<span class="${r.m20.tahun === +todayIso().slice(0, 4) + 1 ? 'due' : ''}">Tahun ${r.m20.tahun}</span><div class="caption muted">${r.m20.tahun - +todayIso().slice(0, 4)} th lagi</div>`}</td>
        <td data-label="Usia" class="num">${r.us ?? '-'}${r.us !== null ? ' th' : ''}</td>
        <td data-label="Pensiun" class="num">${p.Pensiun_Diperpanjang === 'Ya' ? `<span class="badge b-warn">Diperpanjang (PHL)</span><div class="caption muted">pensiun ${fmtDate(r.ps.tanggal)}${p.Tanggal_Akhir_Kontrak ? ' • s.d. ' + fmtDate(p.Tanggal_Akhir_Kontrak) : ''}</div>` : r.ps.tanggal ? `<span class="${r.ps.sisa <= 0 ? '' : r.ps.sisa <= 365 ? 'due' : ''}" ${r.ps.sisa <= 0 ? 'style="color:var(--bad-tx);font-weight:600"' : ''}>${fmtDate(r.ps.tanggal)}</span><div class="caption muted">${sisaTeks(r.ps.sisa)}</div>` : '<span class="caption muted">Tgl lahir kosong</span>'}</td>
        <td data-label="Berkala" class="num">${r.bk.na ? '<span class="caption muted">Tidak berlaku</span>' : `<span class="${r.bk.berikutnya.slice(0, 7) === today.slice(0, 7) ? 'due' : ''}">${fmtDate(r.bk.berikutnya)}</span><div class="caption muted">ke-${r.bk.ke + 1}${r.bk.terakhir ? ' • terakhir ' + fmtDate(r.bk.terakhir) : ''}</div>`}</td>
        <td data-label="Naik pangkat" class="num">${r.kp.na ? '<span class="caption muted">Tidak berlaku</span>' : `${fmtDate(r.kp.berikutnya)}<div class="caption muted">${r.g.kini ? esc(r.g.kini) + ' → ' + esc(r.g.berikutnya) : 'ke-' + (r.kp.ke + 1)}${r.kp.terakhir ? ' • terakhir ' + fmtDate(r.kp.terakhir) : ''}</div>`}</td></tr>`; }).join('')}
    </tbody></table></div>
    <div class="pager"><span>Menampilkan ${view.length} dari ${rows.length}</span>${rows.length > view.length ? `<button class="btn btn-sm btn-outline" data-act="cari-more">Tampilkan ${Math.min(100, rows.length - view.length)} lagi</button>` : ''}</div>`
    : emptyState('bi-search', 'Tidak ada pegawai yang cocok', 'Kurangi kriteria atau klik "Reset semua kriteria".')}</div>`;
  loadVisibleFotos(box);
}
function cariExportRows(rows) {
  return rows.map((r, i) => { const p = r.p; return { 'No': i + 1, 'NRP/NRK': p.NRP_NRK, 'Nama Lengkap': p.Nama_Lengkap, 'L/P': p.Jenis_Kelamin, 'Unit Kerja': unitName(p.Unit_ID), 'Jabatan': jabName(p.Jabatan_ID), 'Guru/Karyawan': r.kat,
    'Status': p.Status_Kepegawaian, 'Pendidikan': jenjangOf(p.Jenjang_JP) || p.Jenjang_JP, 'Golongan': r.g.hak ? r.g.kini : 'Belum bergolongan', 'Pangkat': r.g.pangkat, 'Tahun Masuk Kerja': thn(p.Tanggal_Mulai_Kerja), 'TMT Tetap': p.TMT_Tetap || '',
    'Lama Kerja': r.mk.teks, ['Genap ' + mkTarget() + ' Th Kerja (Tahun)']: r.m20.tahun ?? '', ['Status ' + mkTarget() + ' Th']: r.m20.tahun === null ? '' : r.m20.sudah ? 'Sudah' : 'Belum', 'Tanggal Lahir': p.Tanggal_Lahir, 'Usia': r.us ?? '', 'Batas Usia Pensiun': r.ps.batas, 'TMT Pensiun': r.ps.tanggal, 'Sisa Menuju Pensiun': p.Pensiun_Diperpanjang === 'Ya' ? 'Sudah pensiun' : sisaTeks(r.ps.sisa),
    'Perpanjangan Pensiun (PHL)': p.Pensiun_Diperpanjang === 'Ya' ? 'Ya' : '', 'Mulai Perpanjangan': p.Tgl_Perpanjangan || '', 'Perpanjangan s.d.': p.Pensiun_Diperpanjang === 'Ya' ? (p.Tanggal_Akhir_Kontrak || '') : '', 'Status Sebelum Pensiun': p.Status_Sebelum_Pensiun || '',
    'Berkala Terakhir': r.bk.terakhir, 'Berkala Berikutnya': r.bk.na ? 'Tidak berlaku' : r.bk.berikutnya, 'Berkala Ke': r.bk.na ? '' : r.bk.ke + 1, 'Naik Pangkat Terakhir': r.kp.terakhir, 'Naik Pangkat Berikutnya': r.kp.na ? 'Tidak berlaku' : r.kp.berikutnya, 'Golongan Berikutnya': r.g.berikutnya || '' }; });
}

// ════════════════════════ 10. FORMULIR TAMBAH / UBAH ════════════════════════
const FORM_STEPS = [['pribadi', 'Data Pribadi'], ['kepeg', 'Kepegawaian & Penugasan'], ['kontak', 'Alamat & Kontak'], ['dokumen', 'Dokumen Pendukung']];
function golAwalHint(v) {
  const j = jenjangOf(v.Jenjang_JP), g = golAwalMap()[j];
  if (!j) return 'Menentukan golongan awal saat diangkat GT/KT: SMP → I/a, SMA → II/a, S1 → III/a, S2 → IV/a.';
  return g ? `Golongan awal saat diangkat tetap: <b>${g}</b> (${pangkatNama(g)})` : 'Golongan awal untuk jenjang ini belum diatur di Pengaturan.';
}
function jadwalHint(v) {
  if (v.Status_Kepegawaian && !hakBerkala(v.Status_Kepegawaian)) return `<i class="bi bi-info-circle"></i> Status ${esc(v.Status_Kepegawaian)} tidak mendapat berkala & kenaikan pangkat (hanya Guru Tetap & Karyawan Tetap).`;
  const tmt = v.TMT_Tetap || v.Tanggal_Mulai_Kerja;
  if (!tmt) return 'Jadwal berkala & kenaikan pangkat dihitung otomatis dari TMT pengangkatan tetap.';
  const b = jadwal(tmt, intBerkala()), k = jadwal(tmt, intPangkat());
  const g = golongan(v);
  return `<i class="bi bi-calendar-event"></i> Berkala ke-${b.ke + 1}: <b>${fmtDate(b.berikutnya)}</b> • Kenaikan pangkat ke-${k.ke + 1}: <b>${fmtDate(k.berikutnya)}</b>${g.kini ? ` (${g.kini} → <b>${g.berikutnya}</b>)` : ''}`;
}
const FIELD_STEP = { Jenjang_JP: 1, Pangkat_Golongan: 1, TMT_Tetap: 1, Nama_Lengkap: 0, Jenis_Kelamin: 0, NIK: 0, Tempat_Lahir: 0, Tanggal_Lahir: 0, NRP_NRK: 1, Unit_ID: 1, Jabatan_ID: 1, Status_Kepegawaian: 1, Tanggal_Mulai_Kerja: 1, Tanggal_Akhir_Kontrak: 1, Jenjang_JP: 1, Pendidikan_Terakhir: 1, Alamat: 2, Telepon: 2, Email: 2 };
function initForm(id, unit) {
  const p = id ? pegById(id) : null;
  let draft = !id ? store.get('simpeg_draft', null, true) : null;
  if (draft && unit && draft.Unit_ID !== unit) draft = null; // draf unit lain tidak dipakai
  const defUnit = unit || (S.ui.unit !== 'ALL' ? S.ui.unit : (myUnits()[0] || ''));
  const v = p ? clone(p) : (draft || { ID_Pegawai: uid('PG'), Jenis_Kelamin: '', Unit_ID: defUnit, Status_Aktif: 'Aktif' });
  S.form = { id, isNew: !p, values: v, step: 0, errors: {}, files: {}, dirty: false, restored: !!draft };
}
function validateForm(v) {
  const e = {}, today = todayIso();
  if (!String(v.Nama_Lengkap || '').trim()) e.Nama_Lengkap = 'Nama lengkap wajib diisi.';
  if (!['L', 'P'].includes(v.Jenis_Kelamin)) e.Jenis_Kelamin = 'Pilih jenis kelamin.';
  if (!/^\d{16}$/.test(String(v.NIK || ''))) e.NIK = 'NIK harus 16 digit angka.';
  else if (S.data.pegawai.some(x => x.ID_Pegawai !== v.ID_Pegawai && x.NIK === v.NIK)) e.NIK = 'NIK sudah terdaftar.';
  if (v.NRP_NRK && S.data.pegawai.some(x => x.ID_Pegawai !== v.ID_Pegawai && String(x.NRP_NRK).toUpperCase() === String(v.NRP_NRK).toUpperCase())) e.NRP_NRK = 'NRP/NRK sudah dipakai.';
  if (v.Tanggal_Lahir && v.Tanggal_Lahir > today) e.Tanggal_Lahir = 'Tanggal lahir tidak boleh di masa depan.';
  if (!v.Unit_ID) e.Unit_ID = 'Pilih unit kerja dari daftar.';
  if (!v.Jabatan_ID) e.Jabatan_ID = 'Pilih jabatan dari daftar.';
  if (!v.Status_Kepegawaian) e.Status_Kepegawaian = 'Pilih status kepegawaian.';
  if (!jenjangOf(v.Jenjang_JP)) e.Jenjang_JP = 'Pilih jenjang pendidikan (menentukan golongan awal).';
  if (!v.Tanggal_Mulai_Kerja) e.Tanggal_Mulai_Kerja = 'Tahun masuk kerja wajib diisi.';
  else if (!/^\d{4}(-01-01)?$/.test(String(v.Tanggal_Mulai_Kerja)) || +thn(v.Tanggal_Mulai_Kerja) < 1950) e.Tanggal_Mulai_Kerja = 'Isi tahun 4 digit, contoh 2009.';
  else if (thn(v.Tanggal_Mulai_Kerja) > today.slice(0, 4)) e.Tanggal_Mulai_Kerja = 'Tahun masuk kerja tidak boleh di masa depan.';
  if (v.TMT_Tetap && v.TMT_Tetap > today) e.TMT_Tetap = 'TMT tetap tidak boleh di masa depan.';
  else if (v.TMT_Tetap && v.Tanggal_Mulai_Kerja && v.TMT_Tetap.slice(0, 4) < thn(v.Tanggal_Mulai_Kerja)) e.TMT_Tetap = 'TMT tetap tidak boleh sebelum tahun masuk kerja.';
  if (v.Tanggal_Akhir_Kontrak && v.Tanggal_Mulai_Kerja && v.Tanggal_Akhir_Kontrak.slice(0, 4) < thn(v.Tanggal_Mulai_Kerja)) e.Tanggal_Akhir_Kontrak = 'Tidak boleh sebelum tahun masuk kerja.';
  if (v.Telepon) { const t = normPhone(v.Telepon); if (!/^08\d{7,11}$/.test(t)) e.Telepon = 'Format: 08xxxxxxxxxx (10–13 digit).'; }
  if (v.Email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(v.Email)) e.Email = 'Format email tidak valid.';
  return e;
}
function normPhone(s) { s = String(s || '').replace(/[\s\-().]/g, ''); if (s.startsWith('+62')) s = '0' + s.slice(3); else if (s.startsWith('62')) s = '0' + s.slice(2); else if (s.startsWith('8')) s = '0' + s; return s; }
function fField(key, label, inner, opt = {}) {
  const err = S.form.errors[key];
  return `<div class="field ${err ? 'invalid' : ''} ${opt.cls || ''}" data-fwrap="${key}"><label for="f_${key}">${esc(label)}${opt.req ? ' <span class="req">*</span>' : ''}</label>${inner}${opt.hint ? `<div class="hint">${opt.hint}</div>` : ''}<div class="field-err">${esc(err || '')}</div></div>`;
}
function fInput(key, type = 'text', attrs = '') { return `<input id="f_${key}" class="input" type="${type}" data-f="${key}" value="${esc(S.form.values[key] || '')}" ${attrs}>`; }
function fSelect(key, opts) { return `<select id="f_${key}" class="select input" data-f="${key}">${opts}</select>`; }
RENDER.form = (sec) => {
  const F = S.form, v = F.values, today = todayIso();
  const lkF = F.isNew ? lockedUnit() : '';
  if (lkF) v.Unit_ID = lkF;
  const units = S.data.units.filter(u => u.Status !== 'Nonaktif' && (isSA() || myUnits().includes(u.ID_Unit)) && (!lkF || u.ID_Unit === lkF));
  const mk = masaKerja(v.Tanggal_Mulai_Kerja), us = usia(v.Tanggal_Lahir);
  const unit = unitById(v.Unit_ID), nrpHint = v.NRP_NRK ? '' : `Kosongkan untuk dibuat otomatis: <b class="mono">${esc((unit ? unit.Kode_Unit : 'KODE') + '-' + String(v.Tanggal_Mulai_Kerja || today).slice(0, 4) + '-NNNN')}</b>`;
  const wajib = String(setting('Dokumen_Wajib') || '').split(',').map(s => s.trim()).filter(Boolean);
  const existingDocs = F.isNew ? [] : S.data.dokumen.filter(d => d.ID_Pegawai === v.ID_Pegawai);
  const sections = [
    `<div class="card form-section"><div class="card-head"><div class="row" style="gap:12px"><span class="sec-no">01</span><div><div class="h3">Data Pribadi Pegawai</div><div class="sub">Identitas sesuai KTP / Dukcapil</div></div></div><span class="badge b-mute">Bagian wajib</span></div><div class="card-body">
      <div class="grid c2">
        ${fField('Nama_Lengkap', 'Nama lengkap (dengan gelar)', fInput('Nama_Lengkap', 'text', 'autocomplete="off" maxlength="120"'), { req: 1, hint: 'Tuliskan nama beserta gelar akademik/keagamaan resmi.' })}
        ${fField('Jenis_Kelamin', 'Jenis kelamin', `<div class="seg" role="radiogroup"><label><input type="radio" name="jk" data-f="Jenis_Kelamin" value="L" ${v.Jenis_Kelamin === 'L' ? 'checked' : ''}><span><i class="bi bi-gender-male"></i> Laki-laki</span></label><label><input type="radio" name="jk" data-f="Jenis_Kelamin" value="P" ${v.Jenis_Kelamin === 'P' ? 'checked' : ''}><span><i class="bi bi-gender-female"></i> Perempuan</span></label></div>`, { req: 1 })}
        ${fField('NIK', 'NIK (Nomor Induk Kependudukan)', fInput('NIK', 'text', 'inputmode="numeric" maxlength="16" autocomplete="off" style="font-variant-numeric:tabular-nums;letter-spacing:.03em"'), { req: 1, hint: `<span id="nikCount">${String(v.NIK || '').length}/16 digit</span> • <i class="bi bi-lock"></i> Disamarkan untuk peran non-admin` })}
        <div class="grid c2" style="gap:0 12px">${fField('Tempat_Lahir', 'Tempat lahir', fInput('Tempat_Lahir'))}
        ${fField('Tanggal_Lahir', 'Tanggal lahir', fInput('Tanggal_Lahir', 'date', `max="${today}"`), { hint: `<span id="usiaHint">${us !== null ? 'Usia: ' + us + ' tahun' : ''}</span>` })}</div>
      </div></div></div>`,
    `<div class="card form-section"><div class="card-head"><div class="row" style="gap:12px"><span class="sec-no">02</span><div><div class="h3">Kepegawaian & Penugasan</div><div class="sub">Unit, jabatan, dan status dipilih dari daftar baku</div></div></div><span class="badge b-gold"><i class="bi bi-building"></i> ${esc(unitName(v.Unit_ID))}</span></div><div class="card-body">
      <div class="grid c2">
        ${fField('NRP_NRK', 'NRP / NRK', fInput('NRP_NRK', 'text', 'autocomplete="off" style="text-transform:uppercase"'), { hint: nrpHint })}
        ${fField('Unit_ID', 'Unit kerja penempatan', lkF ? fSelect('Unit_ID', optionList(units, v.Unit_ID, 'ID_Unit', 'Nama_Unit')).replace('<select ', '<select disabled ') : fSelect('Unit_ID', optionList(units, v.Unit_ID, 'ID_Unit', 'Nama_Unit', '— Pilih unit —')), { req: 1, hint: lkF ? '<i class="bi bi-lock-fill"></i> Dikunci ke unit ' + esc(unitName(lkF)) + ' (dibuka dari menu unit).' : '' })}
        ${fField('Jabatan_ID', 'Jabatan', fSelect('Jabatan_ID', optionList(S.data.jabatan.filter(j => j.Status !== 'Nonaktif'), v.Jabatan_ID, 'ID_Jabatan', 'Nama_Jabatan', '— Pilih jabatan —')), { req: 1 })}
        ${fField('Status_Kepegawaian', 'Status kepegawaian', fSelect('Status_Kepegawaian', optionList(S.data.statusKepegawaian.filter(s => s.Status !== 'Nonaktif').map(s => ({ k: s.Kode, n: `${s.Kode} — ${s.Nama_Status}` })), v.Status_Kepegawaian, 'k', 'n', '— Pilih status —')), { req: 1 })}
        ${fField('Tanggal_Mulai_Kerja', 'Tahun masuk kerja', `<input id="f_Tanggal_Mulai_Kerja" class="input" type="number" inputmode="numeric" min="1950" max="${today.slice(0, 4)}" step="1" placeholder="contoh 2009" data-f="Tanggal_Mulai_Kerja" value="${esc(thn(v.Tanggal_Mulai_Kerja))}">`, { req: 1, hint: `<span id="mkHint">${v.Tanggal_Mulai_Kerja ? '<i class="bi bi-clock-history"></i> Masa kerja: ' + mk.teks : ''}</span>` })}
        ${fField('Tanggal_Akhir_Kontrak', 'Tanggal akhir kontrak', fInput('Tanggal_Akhir_Kontrak', 'date'), { hint: statusKontrak(v.Status_Kepegawaian) ? '<b style="color:var(--warn-tx)">Disarankan diisi untuk status tidak tetap.</b> Dipakai untuk peringatan otomatis.' : 'Isi bila berkontrak — dipakai untuk peringatan otomatis.' })}
        ${fField('Jenjang_JP', 'Pendidikan terakhir (jenjang)', fSelect('Jenjang_JP', `<option value="">— Pilih jenjang —</option>${JENJANG.map(j => `<option value="${j[0]}" ${jenjangOf(v.Jenjang_JP) === j[0] ? 'selected' : ''}>${j[1]}</option>`).join('')}`), { req: 1, hint: `<span id="golAwalHint">${golAwalHint(v)}</span>` })}
        ${fField('Pendidikan_Terakhir', 'Program studi & lembaga pendidikan', fInput('Pendidikan_Terakhir', 'text', 'maxlength="150"'))}
        ${hakBerkala(v.Status_Kepegawaian) ? fField('Pangkat_Golongan', 'Koreksi golongan saat ini (opsional)', fSelect('Pangkat_Golongan', `<option value="">Otomatis${golongan(Object.assign({}, v, { Pangkat_Golongan: '' })).kini ? ': ' + golongan(Object.assign({}, v, { Pangkat_Golongan: '' })).kini : ''}</option>${GOLONGAN.map((g, i) => `<option value="${g}" ${golOf(v.Pangkat_Golongan) && golongan(v).kini === g ? 'selected' : ''}>${g} — ${PANGKAT[i]}</option>`).join('')}`), { hint: '<span id="jwHint">' + jadwalHint(v) + '</span><br><span class="caption muted">Koreksi = golongan saat ini; tetap naik 1 tingkat setiap kenaikan pangkat ' + intPangkat() + ' tahunan berikutnya.</span>' }) : `<div class="field"><span class="lbl">Golongan</span><div class="kv"><div class="v">${esc(v.Status_Kepegawaian || '—')} <span class="muted">— golongan diberikan saat diangkat GT/KT</span></div></div><div class="hint" id="jwHint">${jadwalHint(v)}</div></div>`}
        ${hakBerkala(v.Status_Kepegawaian) || !v.Status_Kepegawaian ? fField('TMT_Tetap', 'TMT pengangkatan tetap (GT/KT)', fInput('TMT_Tetap', 'date', `max="${today}"`), { hint: 'Dasar hitung berkala & kenaikan pangkat. Kosongkan bila diangkat tetap sejak awal bekerja (memakai TMT mulai kerja).' }) : ''}
      </div>${!F.isNew ? '<div class="caption muted"><i class="bi bi-info-circle"></i> Perubahan unit/jabatan otomatis tercatat di Riwayat Jabatan dan membatalkan status verifikasi.</div>' : ''}</div></div>`,
    `<div class="card form-section"><div class="card-head"><div class="row" style="gap:12px"><span class="sec-no">03</span><div><div class="h3">Alamat & Kontak</div><div class="sub">Hanya terlihat oleh Super Admin, Admin Unit, dan pegawai bersangkutan</div></div></div><span class="badge b-mute"><i class="bi bi-lock"></i> Terbatas</span></div><div class="card-body">
      ${fField('Alamat', 'Alamat lengkap (KTP / domisili)', `<textarea id="f_Alamat" class="input" data-f="Alamat" rows="3" maxlength="300">${esc(v.Alamat || '')}</textarea>`)}
      <div class="grid c2">${fField('Telepon', 'Nomor telepon / WhatsApp', fInput('Telepon', 'tel', 'inputmode="tel" placeholder="08xxxxxxxxxx" autocomplete="off"'))}
      ${fField('Email', 'Email', fInput('Email', 'email', 'placeholder="nama@yayasan.sch.id" autocomplete="off"'), { hint: 'Dipakai untuk akun layanan mandiri pegawai.' })}</div></div></div>`,
    `<div class="card form-section"><div class="card-head"><div class="row" style="gap:12px"><span class="sec-no">04</span><div><div class="h3">Unggah Berkas Pendukung</div><div class="sub">Tersimpan di folder Google Drive pegawai; Sheets hanya menyimpan tautan</div></div></div><span class="badge b-ok"><i class="bi bi-google"></i> Drive</span></div><div class="card-body">
      <div class="banner gold"><div class="b-ico"><i class="bi bi-info-lg"></i></div><div>Format PDF, JPG, PNG, atau WEBP, maksimal 5 MB per berkas. Berkas diunggah otomatis setelah data pegawai tersimpan.</div></div>
      <div class="docs">${Array.from(new Set(wajib.concat(Object.keys(F.files)))).map(j => {
        const ex = existingDocs.find(d => d.Jenis === j), f = F.files[j];
        return `<div class="doc ${ex || f ? '' : 'missing'}"><div class="row between"><div class="d-ico ${(f ? f.type : (ex || {}).Mime || '').startsWith('image') ? 'img' : ''}"><i class="bi ${j === 'Foto' ? 'bi-person-square' : 'bi-file-earmark-pdf'}"></i></div>${ex ? '<span class="badge b-ok">Tersimpan</span>' : f ? '<span class="badge b-gold">Siap unggah</span>' : '<span class="badge b-mute">Wajib</span>'}</div>
          <div class="d-name">${esc(j)}</div><div class="caption muted truncate">${f ? esc(f.name) + ' • ' + fileSize(f.size) : ex ? esc(ex.Nama_File) : 'Belum ada berkas'}</div>
          <div class="d-actions"><label class="btn btn-sm btn-outline" style="cursor:pointer"><i class="bi bi-upload"></i> ${ex || f ? 'Ganti' : 'Pilih'}<input type="file" hidden accept=".pdf,image/jpeg,image/png,image/webp" data-file="${esc(j)}"></label>${f ? `<button class="btn btn-sm btn-ghost" data-act="unpick-file" data-j="${esc(j)}">Batal</button>` : ''}</div></div>`;
      }).join('')}</div></div></div>`
  ];
  sec.innerHTML = `
    <button class="back-link" data-act="back"><i class="bi bi-arrow-left"></i> Kembali</button>
    <div class="page-head"><div><span class="eyebrow">${F.isNew ? 'Registrasi Pegawai Baru' : 'Pemutakhiran Data'}</span><h1 class="h1 mt-sm">${F.isNew ? 'Formulir Tambah Pegawai' + (lockedUnit() ? ' ' + esc(unitName(lockedUnit())) : '') : 'Ubah Data: ' + esc(v.Nama_Lengkap)}</h1>${F.isNew && lockedUnit() ? lockBadge(lockedUnit()) : ''}
      <p class="lead">Validasi berjalan langsung saat Anda mengetik. ${F.isNew ? 'Draf tersimpan otomatis di tab ini.' : ''}</p></div></div>
    ${F.restored ? '<div class="banner gold"><div class="b-ico"><i class="bi bi-clock-history"></i></div><div class="grow">Draf sebelumnya dipulihkan.</div><button class="btn btn-sm btn-ghost" data-act="discard-draft">Mulai dari kosong</button></div>' : ''}
    <div class="stepper" role="tablist">${FORM_STEPS.map((s, i) => `<button class="step ${F.step === i ? 'on' : ''} ${FORM_STEPS[i] && Object.keys(F.errors).some(k => FIELD_STEP[k] === i) ? '' : (i < F.step ? 'done' : '')}" data-act="step" data-i="${i}" role="tab" aria-selected="${F.step === i}"><b>${Object.keys(F.errors).some(k => FIELD_STEP[k] === i) ? '!' : i + 1}</b>${esc(s[1])}</button>`).join('')}</div>
    <form id="pgForm" novalidate>${sections.map((h, i) => `<div data-stepbox="${i}" ${window.innerWidth >= 1024 || F.step === i ? '' : 'hidden'}>${h}</div>`).join('')}
    <div class="sticky-actions"><span class="caption muted grow" id="formStatus">${Object.keys(F.errors).length ? `<i class="bi bi-exclamation-circle" style="color:var(--bad)"></i> ${Object.keys(F.errors).length} isian perlu diperbaiki` : '<i class="bi bi-check-circle" style="color:var(--primary)"></i> Kolom bertanda * wajib diisi'}</span>
      <button type="button" class="btn btn-outline" data-act="back">Batal</button>
      ${window.innerWidth < 1024 && F.step < 3 ? `<button type="button" class="btn btn-outline" data-act="step" data-i="${F.step + 1}">Lanjut <i class="bi bi-arrow-right"></i></button>` : ''}
      <button type="submit" class="btn btn-primary"><i class="bi bi-floppy"></i> ${F.isNew ? 'Simpan Pegawai' : 'Simpan Perubahan'}</button></div></form>`;
};
function onFormInput(el) {
  const F = S.form, k = el.dataset.f;
  let val = el.type === 'radio' ? (el.checked ? el.value : F.values[k]) : el.value;
  if (k === 'NIK') { val = val.replace(/\D/g, '').slice(0, 16); if (el.value !== val) el.value = val; const c = $('#nikCount'); if (c) c.textContent = val.length + '/16 digit'; }
  if (k === 'Tanggal_Mulai_Kerja') { const y = String(val).replace(/\D/g, '').slice(0, 4); val = y.length === 4 ? y + '-01-01' : y; }
  F.values[k] = val; F.dirty = true;
  if (F.errors[k]) { const e = validateForm(F.values); if (!e[k]) { delete F.errors[k]; const w = $(`[data-fwrap="${k}"]`); if (w) w.classList.remove('invalid'); } }
  if (k === 'Tanggal_Mulai_Kerja') { const h = $('#mkHint'); if (h) h.innerHTML = val ? '<i class="bi bi-clock-history"></i> Masa kerja: ' + masaKerja(val).teks : ''; }
  if (['Tanggal_Mulai_Kerja', 'TMT_Tetap'].includes(k)) { const j = $('#jwHint'); if (j) j.innerHTML = jadwalHint(S.form.values); }
  if (k === 'Tanggal_Lahir') { const h = $('#usiaHint'); const u = usia(val); if (h) h.textContent = u !== null ? 'Usia: ' + u + ' tahun' : ''; }
  if (F.isNew) saveDraft();
  if (k === 'Pangkat_Golongan') F.values.TMT_Golongan = val ? (pangkat(F.values).terakhir || dasarJadwal(F.values) || todayIso()) : '';
  if (['Unit_ID', 'Status_Kepegawaian', 'Jenjang_JP', 'Pangkat_Golongan'].includes(k)) RENDER.form($('#page-form'));
}
const saveDraft = debounce(() => { if (S.form && S.form.isNew) store.set('simpeg_draft', S.form.values, true); }, 400);
function onFormBlur(el) {
  const k = el.dataset.f; if (!k) return;
  const e = validateForm(S.form.values), w = $(`[data-fwrap="${k}"]`);
  if (!w || !String(S.form.values[k] || '').length) return;
  if (e[k]) { S.form.errors[k] = e[k]; w.classList.add('invalid'); $('.field-err', w).textContent = e[k]; }
}
function submitForm() {
  const F = S.form, v = F.values;
  v.Telepon = v.Telepon ? normPhone(v.Telepon) : '';
  v.NRP_NRK = String(v.NRP_NRK || '').toUpperCase().trim();
  v.Jenjang_JP = jenjangOf(v.Jenjang_JP) || v.Jenjang_JP || '';
  v.Pangkat_Golongan = golOf(v.Pangkat_Golongan);
  if (!hakBerkala(v.Status_Kepegawaian)) v.Pangkat_Golongan = '';
  F.errors = validateForm(v);
  if (Object.keys(F.errors).length) {
    F.step = Math.min(...Object.keys(F.errors).map(k => FIELD_STEP[k] || 0));
    RENDER.form($('#page-form'));
    const first = $('.field.invalid input, .field.invalid select, .field.invalid textarea'); if (first) first.focus();
    toast('Periksa kembali isian yang ditandai merah.', 'warn'); return;
  }
  const isNew = F.isNew, rec = clone(v), files = F.files, id = rec.ID_Pegawai;
  rec._pending = true; rec.Diperbarui = new Date().toISOString().slice(0, 19).replace('T', ' ');
  const formBackup = clone({ ...F, files: {} });
  optimistic({
    keys: ['pegawai', 'riwayat'],
    apply: () => {
      if (isNew) S.data.pegawai.unshift(rec); else S.data.pegawai = S.data.pegawai.map(p => p.ID_Pegawai === id ? Object.assign({}, p, rec) : p);
      store.del('simpeg_draft', true); S.form = null;
      S.route = { page: 'profil', params: { id } }; S.profilTab = 'pribadi';
      $$('.page').forEach(s => s.classList.toggle('active', s.id === 'page-profil'));
      window.scrollTo(0, 0);
    },
    okMsg: isNew ? 'Pegawai ditambahkan — menyimpan ke server…' : 'Perubahan disimpan — menyinkronkan…',
    request: () => call('savePegawai', S.token, v),
    success: (r) => {
      const saved = r.data.pegawai;
      S.data.pegawai = S.data.pegawai.map(p => p.ID_Pegawai === id ? saved : p);
      S.data.riwayat = S.data.riwayat.filter(x => x.ID_Pegawai !== id).concat(r.data.riwayat || []);
      Object.keys(files).forEach(j => uploadFile(saved.ID_Pegawai, j, files[j]));
    },
    failure: (err) => {
      S.form = Object.assign(formBackup, { files });
      if (err.fields) { S.form.errors = err.fields; S.form.step = Math.min(...Object.keys(err.fields).map(k => FIELD_STEP[k] || 0)); }
      go('form', { id: S.form.id }, { noHistory: true });
    }
  }).catch(() => { });
  go('profil', { id }, { noHistory: true });
}

// ════════════════════════ 11. PROFIL PEGAWAI ════════════════════════
RENDER.profil = (sec, params) => {
  const id = params.id || S.data.user.idPegawai, p = pegById(id);
  if (!p) { sec.innerHTML = emptyState('bi-person-x', role() === ROLE.PEGAWAI ? 'Akun Anda belum ditautkan ke data pegawai' : 'Pegawai tidak ditemukan', 'Hubungi Admin Unit untuk menautkan akun.'); return; }
  const mk = masaKerja(p.Tanggal_Mulai_Kerja), self = S.data.user.idPegawai === id;
  const docs = S.data.dokumen.filter(d => d.ID_Pegawai === id);
  const riw = S.data.riwayat.filter(r => r.ID_Pegawai === id).sort((a, b) => String(b.Tgl_Mulai).localeCompare(String(a.Tgl_Mulai)));
  const pendingReq = S.data.pengajuan.filter(r => r.ID_Pegawai === id && r.Status === 'Menunggu').length;
  const tab = S.profilTab;
  const tabs = [['pribadi', 'Data Pribadi', 'bi-person'], ['riwayat', 'Riwayat & Jadwal Kenaikan', 'bi-briefcase', riw.length], ['dokumen', 'Dokumen & Berkas', 'bi-folder2-open', docs.length]];
  if (isSA()) tabs.push(['log', 'Log Perubahan', 'bi-clock-history']);
  const wajib = String(setting('Dokumen_Wajib') || '').split(',').map(s => s.trim()).filter(Boolean);
  const canDoc = canEdit() || self;
  const kv = (k, v, full) => `<div class="kv ${full ? 'full' : ''}"><div class="k">${esc(k)}</div><div class="v">${v}</div></div>`;
  let body = '';
  if (tab === 'pribadi') {
    body = `<div class="card card-pad accent"><div class="row between mb-md"><div class="h3">Rincian Data Pribadi & Kontak</div>${self && role() === ROLE.PEGAWAI ? '<button class="btn btn-sm btn-outline" data-act="ajukan"><i class="bi bi-pencil-square"></i> Ajukan perubahan</button>' : ''}</div>
      <div class="kv-grid">
        ${kv('NIK', sensitive(p, 'NIK'))}${kv('NRP / NRK', `<span class="mono">${esc(p.NRP_NRK || '-')}</span>`)}
        ${kv('Tempat, tanggal lahir', `${esc(p.Tempat_Lahir || '-')}, ${fmtDate(p.Tanggal_Lahir, true)}${usia(p.Tanggal_Lahir) !== null ? ` <span class="muted">(${usia(p.Tanggal_Lahir)} tahun)</span>` : ''}`)}
        ${kv('Jenis kelamin', p.Jenis_Kelamin === 'L' ? 'Laki-laki' : p.Jenis_Kelamin === 'P' ? 'Perempuan' : '-')}
        ${kv('Alamat', p._restricted ? '<span class="muted-3"><i class="bi bi-lock"></i> Disembunyikan sesuai kewenangan</span>' : esc(p.Alamat || '-'), true)}
        ${kv('Telepon / WhatsApp', p._restricted ? '<span class="muted-3"><i class="bi bi-lock"></i> Disembunyikan</span>' : `<span class="mono">${esc(p.Telepon || '-')}</span>`)}
        ${kv('Email', esc(p.Email || '-'))}
        ${(() => { const g = golongan(p); return kv('Golongan / pangkat saat ini', `<b>${esc(golText(g))}</b>${g.manual ? ' <span class="badge b-mute">koreksi manual</span>' : ''}`) + (g.hak ? kv('Golongan awal (saat diangkat tetap)', `${esc(g.awal || '-')} <span class="muted">• pendidikan ${esc(jenjangOf(p.Jenjang_JP) || p.Jenjang_JP || '-')}</span>`) : ''); })()}
        ${berkala(p).na ? kv('Berkala & kenaikan pangkat', `<span class="muted">Tidak berlaku untuk status ${esc(statusName(p.Status_Kepegawaian))}</span>`) : kv('Masa kerja berkala berikutnya', `ke-${berkala(p).ke + 1} • <b>${fmtDate(berkala(p).berikutnya, true)}</b>`) + kv('Kenaikan pangkat/gol berikutnya', `ke-${pangkat(p).ke + 1} • <b>${fmtDate(pangkat(p).berikutnya, true)}</b>`)}
        ${(() => { const ps = pensiun(p); return p.Pensiun_Diperpanjang === 'Ya' ? kv('Pensiun', `Pensiun ${fmtDate(ps.tanggal, true)} • <b>diperpanjang sebagai PHL</b> mulai ${fmtDate(p.Tgl_Perpanjangan, true)}${p.Tanggal_Akhir_Kontrak ? ' s.d. ' + fmtDate(p.Tanggal_Akhir_Kontrak, true) : ''}${p.Status_Sebelum_Pensiun ? ` <span class="muted">(sebelumnya ${esc(p.Status_Sebelum_Pensiun)})</span>` : ''}`) : kv(`Pensiun (${ps.kategori.toLowerCase()} ${ps.batas} th)`, ps.tanggal ? `TMT <b>${fmtDate(ps.tanggal, true)}</b> <span class="${ps.sisa <= 365 ? 'due' : 'muted'}">(${sisaTeks(ps.sisa)})</span>` : '<span class="muted">Isi tanggal lahir</span>'); })()}
        ${p.TMT_Tetap ? kv('TMT pengangkatan tetap', fmtDate(p.TMT_Tetap, true)) : ''}
        ${kv('Pendidikan terakhir', esc(p.Pendidikan_Terakhir || '-'))}${kv('Jenjang / JP', esc(p.Jenjang_JP || '-'))}
        ${kv('Status kepegawaian', esc(statusName(p.Status_Kepegawaian)) + (p.Tanggal_Akhir_Kontrak ? ` <span class="muted">• kontrak s.d. ${fmtDate(p.Tanggal_Akhir_Kontrak)}</span>` : ''))}
        ${kv('Verifikasi', p.Diverifikasi_Oleh ? `<i class="bi bi-patch-check-fill verified"></i> ${esc(p.Diverifikasi_Oleh)} <span class="muted">• ${fmtDateTime(p.Tgl_Verifikasi)}</span>` : '<span class="badge b-warn">Belum diverifikasi</span>')}
      </div><p class="caption muted mt-md">Terakhir diperbarui: ${fmtDateTime(p.Diperbarui)}</p></div>`;
  } else if (tab === 'riwayat') {
    body = `<div class="card card-pad"><div class="row between mb-md"><div class="h3">Jenjang Penugasan Yayasan</div>${canEdit() ? '<button class="btn btn-sm btn-outline" data-act="add-riwayat"><i class="bi bi-plus-lg"></i> Tambah riwayat</button>' : ''}</div>
      ${riw.length ? `<ul class="timeline">${riw.map(r => `<li class="${r.Tgl_Selesai ? '' : 'cur'}"><div class="row between"><b>${esc(r.Jabatan)}</b><span class="badge ${r.Tgl_Selesai ? 'b-mute' : 'b-ok'}">${fmtDate(r.Tgl_Mulai).slice(3)} – ${r.Tgl_Selesai ? fmtDate(r.Tgl_Selesai).slice(3) : 'Sekarang'}</span></div><div class="caption muted">${esc(r.Unit)}${r.No_SK ? ' • SK ' + esc(r.No_SK) : ''}</div></li>`).join('')}</ul>` : emptyState('bi-briefcase', 'Belum ada riwayat jabatan')}
      <div class="kv-grid mt-md">${kv('Tahun masuk kerja', thnTampil(p.Tanggal_Mulai_Kerja))}${kv('Total masa kerja', mk.teks)}</div></div>
      ${jadwalCard(p)}`;
  } else if (tab === 'dokumen') {
    const today = todayIso(), limit = addDays(today, Number(setting('Hari_Peringatan')) || 30);
    const missing = wajib.filter(j => !docs.some(d => d.Jenis === j));
    body = `<div class="card card-pad"><div class="row between mb-md"><div><div class="h3">Arsip Berkas Digital (Google Drive)</div><div class="caption muted">Pratinjau dibuka di jendela modal; akses tercatat di log.</div></div>
      <div class="row">${canEdit() ? '<button class="btn btn-sm btn-ghost" data-act="open-folder"><i class="bi bi-google"></i> Folder Drive</button>' : ''}${canDoc ? '<button class="btn btn-sm btn-primary" data-act="upload-doc"><i class="bi bi-cloud-upload"></i> Unggah dokumen</button>' : ''}</div></div>
      ${missing.length ? `<div class="banner red"><div class="b-ico"><i class="bi bi-exclamation-lg"></i></div><div>Dokumen wajib belum lengkap: <b>${missing.map(esc).join(', ')}</b></div></div>` : ''}
      <div class="docs">${docs.map(d => `<div class="doc ${d._uploading ? 'uploading' : ''} ${d.Berlaku_Sampai && d.Berlaku_Sampai <= limit ? 'expiring' : ''}">
        <div class="row between"><div class="d-ico ${String(d.Mime).startsWith('image') ? 'img' : ''}"><i class="bi ${String(d.Mime).startsWith('image') ? 'bi-file-earmark-image' : 'bi-file-earmark-pdf'}"></i></div><span class="badge b-gold">${esc(d.Jenis)}</span></div>
        <div class="d-name">${esc(d.Nama_File)}</div><div class="caption muted">${d._uploading ? '<span class="spinner" style="width:12px;height:12px"></span> Mengunggah…' : fileSize(Number(d.Ukuran) || 0) + ' • ' + fmtDate(String(d.Tgl_Unggah).slice(0, 10))}${d.Berlaku_Sampai ? `<br>Berlaku s.d. ${fmtDate(d.Berlaku_Sampai)}` : ''}</div>
        <div class="d-actions">${d._uploading ? '' : `${role() !== ROLE.PEMBINA ? `<button class="btn btn-sm btn-outline grow" data-act="preview-doc" data-id="${esc(d.ID_Dokumen)}"><i class="bi bi-eye"></i> Lihat</button>` : ''}${canEdit() ? `<button class="btn-icon sm" data-act="del-doc" data-id="${esc(d.ID_Dokumen)}" aria-label="Hapus dokumen"><i class="bi bi-trash"></i></button>` : ''}`}</div></div>`).join('')}
        ${missing.map(j => `<div class="doc missing"><div class="d-ico" style="background:var(--surface-3);color:var(--text-3)"><i class="bi bi-file-earmark-plus"></i></div><div class="d-name">${esc(j)}</div><div class="caption">Belum diunggah</div>${canDoc ? `<button class="btn btn-sm btn-outline" data-act="upload-doc" data-j="${esc(j)}">Unggah</button>` : ''}</div>`).join('')}</div></div>`;
  } else if (tab === 'log') {
    body = `<div class="card"><div class="card-head"><div class="h3">Log Perubahan Data</div></div><div id="profilLog">${S.logs && S.logs.forId === id ? logTable(S.logs.rows) : '<div class="card-body"><div class="sk" style="width:60%"></div><div class="sk mt-md"></div><div class="sk mt-md" style="width:80%"></div></div>'}</div></div>`;
    if (!S.logs || S.logs.forId !== id) call('getLogs', S.token, { q: id }).then(r => { S.logs = { forId: id, rows: r.data.rows }; if (S.route.page === 'profil' && S.profilTab === 'log') $('#profilLog').innerHTML = logTable(r.data.rows); }).catch(e => toast(e.message, 'err'));
  }
  sec.innerHTML = `
    ${role() !== ROLE.PEGAWAI ? '<button class="back-link" data-act="back"><i class="bi bi-arrow-left"></i> Kembali</button>' : ''}
    <div class="card hero">
      <div class="hero-band"><i class="bi bi-shield-lock"></i> KODE ARSIP: ${esc(p.ID_Pegawai)}<span class="tag">DATA PRIBADI TERLINDUNGI</span></div>
      <div class="hero-body">${avatarHtml(p, 'xl')}
        <div class="hero-info"><div class="row">${badgeStatusAktif(p.Status_Aktif)}${p.Diverifikasi_Oleh ? '<span class="badge b-gold"><i class="bi bi-patch-check-fill"></i> Terverifikasi</span>' : ''}${p._pending ? '<span class="badge b-warn"><span class="spinner" style="width:10px;height:10px"></span> Menyimpan…</span>' : ''}${pendingReq ? `<span class="badge b-info">${pendingReq} pengajuan menunggu</span>` : ''}</div>
          <h2 class="h2">${esc(p.Nama_Lengkap)}</h2><div class="muted">${esc(jabName(p.Jabatan_ID))} • ${esc(unitName(p.Unit_ID))}</div>
          <div class="meta-list"><span><i class="bi bi-person-vcard"></i> NRP: <b class="mono">${esc(p.NRP_NRK || '…')}</b></span><span><i class="bi bi-award"></i> Status: <b>${esc(statusName(p.Status_Kepegawaian))}</b></span><span><i class="bi bi-calendar-check"></i> Masuk: <b>${thnTampil(p.Tanggal_Mulai_Kerja)}</b> (${esc(mk.teks)})</span>${p.Pangkat_Golongan ? `<span><i class="bi bi-award"></i> Gol: <b>${esc(p.Pangkat_Golongan)}</b></span>` : ''}${berkala(p).na ? '' : `<span><i class="bi bi-arrow-up-circle"></i> Berkala berikutnya: <b>${fmtDate(berkala(p).berikutnya)}</b></span><span><i class="bi bi-award"></i> KP berikutnya: <b>${fmtDate(pangkat(p).berikutnya)}</b></span>`}</div></div>
        <div class="row actions">
          ${canEdit() ? `<button class="btn btn-outline" data-act="edit-pegawai" data-id="${esc(id)}" ${p._pending ? 'disabled' : ''}><i class="bi bi-pencil"></i> Ubah data</button>
            <button class="btn btn-outline" data-act="surat-ket" ${p.Status_Aktif !== 'Aktif' || p._pending ? 'disabled' : ''}><i class="bi bi-printer"></i> Surat Keterangan Kerja</button>
            <button class="btn ${p.Status_Aktif === 'Aktif' ? 'btn-danger' : 'btn-primary'}" data-act="toggle-aktif" ${p._pending ? 'disabled' : ''}><i class="bi ${p.Status_Aktif === 'Aktif' ? 'bi-archive' : 'bi-arrow-counterclockwise'}"></i> ${p.Status_Aktif === 'Aktif' ? 'Nonaktifkan' : 'Aktifkan kembali'}</button>` : ''}
          ${canVerify() && !p.Diverifikasi_Oleh ? '<button class="btn btn-gold" data-act="verifikasi"><i class="bi bi-patch-check"></i> Verifikasi data</button>' : ''}
          ${self && role() === ROLE.PEGAWAI ? '<button class="btn btn-primary" data-act="ajukan"><i class="bi bi-pencil-square"></i> Ajukan perubahan data</button>' : ''}
        </div></div></div>
    ${(() => { const sa = syaratAngkat(p); if (!sa) return '';
      const ada = S.data.pengajuan.find(r => r.ID_Pegawai === p.ID_Pegawai && r.Kategori === KAT_ANGKAT && r.Status === 'Menunggu');
      const oto = setting('Pengangkatan_Otomatis') === 'Ya';
      return `<div class="banner ${sa.layak ? 'gold' : ''}"><div class="b-ico"><i class="bi bi-award"></i></div><div class="grow"><b>Pengangkatan ${esc(p.Status_Kepegawaian)} → ${esc(sa.ke)}</b>: ${sa.layak ? `sudah memenuhi masa kerja ${masaAngkat()} tahun sejak ${fmtDate(sa.tanggal)}${oto ? ' — akan diangkat otomatis oleh sistem (Opsi 1).' : '.'}` : `genap ${masaAngkat()} tahun masa kerja pada <b>${fmtDate(sa.tanggal)}</b> (${sa.sisa} hari lagi)${oto ? ' — diangkat otomatis pada tanggal itu.' : '.'}`}
        ${ada ? `<div class="caption">Usulan <span class="mono">${esc(ada.ID_Pengajuan)}</span> dari unit sedang menunggu persetujuan Super Admin.</div>` : ''}</div>
        ${!ada && bisaUsulAngkat() ? `<button class="btn btn-sm btn-primary" data-act="angkat-satu" data-id="${esc(p.ID_Pegawai)}"><i class="bi bi-send"></i> Usulkan pengangkatan</button>` : ''}</div>`; })()}
    ${(() => { const ps = pensiun(p); if (p.Status_Aktif !== 'Aktif' || !ps.tanggal) return '';
      if (p.Pensiun_Diperpanjang === 'Ya') return `<div class="banner gold"><div class="b-ico"><i class="bi bi-arrow-repeat"></i></div><div class="grow"><b>Pensiun — diperpanjang sebagai PHL</b> mulai ${fmtDate(p.Tgl_Perpanjangan, true)}${p.Tanggal_Akhir_Kontrak ? ' sampai ' + fmtDate(p.Tanggal_Akhir_Kontrak, true) : ''}. Status sebelum pensiun: ${esc(statusName(p.Status_Sebelum_Pensiun) || '-')}.</div>${canEdit() ? '<button class="btn btn-sm btn-outline" data-act="perpanjang">Perbarui perpanjangan</button>' : ''}</div>`;
      if (ps.sisa > 180) return '';
      return `<div class="banner ${ps.sisa <= 0 ? 'red' : 'gold'}"><div class="b-ico"><i class="bi bi-person-walking"></i></div><div class="grow"><b>${ps.sisa <= 0 ? 'Sudah memasuki' : 'Akan memasuki'} usia pensiun ${ps.kategori.toLowerCase()} (${ps.batas} th)</b> pada ${fmtDate(ps.tanggal, true)} — ${sisaTeks(ps.sisa)}. Pilih: diperpanjang sebagai PHL, atau nonaktifkan (pensiun).</div>${canEdit() ? `<div class="row"><button class="btn btn-sm btn-gold" data-act="perpanjang"><i class="bi bi-arrow-repeat"></i> Perpanjang sebagai PHL</button><button class="btn btn-sm btn-danger" data-act="toggle-aktif">Pensiunkan (nonaktif)</button></div>` : ''}</div>`; })()}
    <div class="tabs" role="tablist">${tabs.map(t => `<button class="tab ${tab === t[0] ? 'on' : ''}" data-act="ptab" data-t="${t[0]}" role="tab" aria-selected="${tab === t[0]}"><i class="bi ${t[2]}"></i>${t[1]}${t[3] !== undefined ? `<span class="n">${t[3]}</span>` : ''}</button>`).join('')}</div>
    ${body}`;
  loadFoto(p);
};
/** Kartu jadwal periodik: seluruh berkala & kenaikan pangkat sejak TMT + 1 berikutnya. */
function jadwalCard(p) {
  if (!hakBerkala(p.Status_Kepegawaian)) return `<div class="card card-pad mt-md"><div class="banner" style="margin:0"><div class="b-ico"><i class="bi bi-info-lg"></i></div><div><b>Masa kerja berkala & kenaikan pangkat tidak berlaku.</b> Jadwal hanya untuk Guru Tetap (GT) dan Karyawan Tetap (KT). Status saat ini: ${esc(statusName(p.Status_Kepegawaian))}. Setelah diangkat tetap, ubah status lalu isi <i>TMT pengangkatan tetap</i>.</div></div></div>`;
  const tmt = dasarJadwal(p);
  if (!tmt) return '<div class="card card-pad mt-md">' + emptyState('bi-calendar-x', 'TMT belum diisi', 'Isi tahun masuk kerja untuk menghitung jadwal.') + '</div>';
  const today = todayIso();
  const col = (interval, label, isKp) => {
    const j = jadwal(tmt, interval), items = [];
    const g = golongan(p);
    for (let k = 1; k <= j.ke + 1; k++) { const tgl = addYears(tmt, k * interval); items.push({ k, tgl, next: k === j.ke + 1, gol: isKp ? (golongan(p, tgl).kini || '') : '', golLama: golongan(p, addDays(tgl, -1)).kini || '' }); }
    return `<div><div class="row between mb-md"><b>${label}</b><span class="badge ${isKp ? 'b-gold' : 'b-info'}">tiap ${interval} tahun</span></div>
      <div class="caption muted mb-sm">${isKp ? 'Pangkat/golongan naik 1 tingkat setiap kenaikan.' : 'Kenaikan gaji berkala — pangkat/golongan tidak berubah.'}</div>
      ${isKp ? `<div class="caption muted mb-md">Diangkat tetap ${fmtDate(tmt)} dengan golongan awal <b>${esc(golongan(p).awal || '-')}</b>${golongan(p).kini ? ` • saat ini <b>${esc(golongan(p).kini)}</b>` : ''}</div>` : ''}
      <ul class="timeline">${items.slice(-6).reverse().map(i => `<li class="${i.next ? 'cur' : ''}"><div class="row between"><span>${isKp ? 'Kenaikan ke-' : 'Berkala ke-'}${i.k}${isKp ? (i.gol ? ` <span class="badge b-gold">${esc(i.golLama)} → ${esc(i.gol)}</span>` : '') : (i.golLama ? ` <span class="badge b-mute" title="Berkala tidak mengubah golongan">gol tetap ${esc(i.golLama)}</span>` : '')}</span>
        ${i.next ? `<span class="badge ${daysBetween(today, i.tgl) <= 90 ? 'b-warn' : 'b-ok'}">${fmtDate(i.tgl)} • ${daysBetween(today, i.tgl)} hari lagi</span>` : `<span class="caption muted">${fmtDate(i.tgl)}</span>`}</div></li>`).join('')}</ul>
      ${j.ke > 5 ? `<div class="caption muted">${j.ke - 5} jadwal sebelumnya tidak ditampilkan.</div>` : ''}</div>`;
  };
  return `<div class="card card-pad mt-md accent"><div class="row between mb-md"><div><div class="h3">Masa Kerja Berkala & Kenaikan Pangkat/Golongan</div><div class="caption muted">Dihitung otomatis dari ${p.TMT_Tetap ? 'TMT pengangkatan tetap ' + fmtDate(tmt, true) : 'tahun masuk kerja ' + thnTampil(tmt) + ' (dihitung mulai 1 Januari)'}${p.Pangkat_Golongan ? ' • golongan saat ini ' + esc(p.Pangkat_Golongan) : ''}</div></div></div>
    <div class="grid c2" style="gap:16px 32px">${col(intBerkala(), 'Masa Kerja Berkala', false)}${col(intPangkat(), 'Kenaikan Pangkat / Golongan', true)}</div></div>`;
}
function logTable(rows) {
  if (!rows.length) return emptyState('bi-journal', 'Belum ada log');
  const fmtJson = (s) => { try { const o = JSON.parse(s || '{}'); return Object.keys(o).map(k => `<div><span class="muted">${esc(k)}:</span> ${esc(typeof o[k] === 'object' ? JSON.stringify(o[k]) : o[k])}</div>`).join(''); } catch (e) { return esc(s); } };
  return `<div class="table-wrap"><table class="dt responsive"><thead><tr><th>Waktu</th><th>Pengguna</th><th>Aksi</th><th>ID Pegawai</th><th>Sebelum</th><th>Sesudah</th></tr></thead><tbody>
    ${rows.map(r => `<tr><td data-label="Waktu" class="num">${fmtDateTime(r.Waktu)}</td><td data-label="Pengguna">${esc(r.Email)}</td><td data-label="Aksi"><span class="badge ${/HAPUS|NONAKTIF|TOLAK|LENGKAP/.test(r.Aksi) ? 'b-bad' : /EKSPOR|LIHAT/.test(r.Aksi) ? 'b-warn' : 'b-mute'}">${esc(r.Aksi)}</span></td>
      <td data-label="ID" class="mono">${esc(r.ID_Pegawai || '-')}</td><td data-label="Sebelum" class="caption">${fmtJson(r.Sebelum)}</td><td data-label="Sesudah" class="caption">${fmtJson(r.Sesudah)}</td></tr>`).join('')}</tbody></table></div>`;
}
function loadFoto(p) {
  if (!p.Foto_File_ID || S.fotos[p.ID_Pegawai] !== undefined) return;
  S.fotos[p.ID_Pegawai] = null;
  call('getFoto', S.token, p.ID_Pegawai).then(r => { if (r.data) { S.fotos[p.ID_Pegawai] = r.data; $$(`[data-foto="${p.ID_Pegawai}"]`).forEach(a => a.innerHTML = `<img src="${r.data}" alt="">`); } }).catch(() => { });
}
const loadVisibleFotos = (root) => { if (!root) return; $$('[data-foto]', root).slice(0, 12).forEach(a => { const p = pegById(a.dataset.foto); if (p) loadFoto(p); }); };

function uploadFile(idPegawai, jenis, file, berlaku) {
  if (file.size > 5 * 1024 * 1024) { toast(`${file.name}: ukuran melebihi 5 MB.`, 'err'); return; }
  if (!/^(application\/pdf|image\/(jpeg|png|webp))$/.test(file.type)) { toast(`${file.name}: format harus PDF/JPG/PNG/WEBP.`, 'err'); return; }
  const tmpId = uid('DK');
  const tmp = { ID_Dokumen: tmpId, ID_Pegawai: idPegawai, Jenis: jenis, Nama_File: file.name, Mime: file.type, Ukuran: file.size, Berlaku_Sampai: berlaku || '', Tgl_Unggah: new Date().toISOString(), _uploading: true };
  const reader = new FileReader();
  reader.onload = () => {
    const b64 = String(reader.result).split(',')[1];
    if (jenis === 'Foto' && file.type.startsWith('image')) S.fotos[idPegawai] = reader.result;
    optimistic({
      keys: ['dokumen', 'pegawai'],
      apply: () => S.data.dokumen.push(tmp),
      request: () => call('uploadDokumen', S.token, { idPegawai, jenis, nama: file.name, mime: file.type, base64: b64, berlakuSampai: berlaku || '', idDokumen: tmpId }),
      success: (r) => {
        S.data.dokumen = S.data.dokumen.map(d => d.ID_Dokumen === tmpId ? r.data : d);
        if (jenis === 'Foto') S.data.pegawai = S.data.pegawai.map(p => p.ID_Pegawai === idPegawai ? Object.assign({}, p, { Foto_File_ID: r.data.File_ID }) : p);
        toast(`${jenis} berhasil diunggah ke Drive.`, 'ok');
      }
    }).catch(() => { });
  };
  reader.readAsDataURL(file);
}
function openUploadDialog(idPegawai, jenisDefault) {
  const jenis = String(setting('Jenis_Dokumen') || 'Lainnya').split(',').map(s => s.trim()).filter(Boolean);
  openModal({
    title: 'Unggah dokumen pegawai',
    body: `<div class="field"><label for="upJenis">Jenis dokumen <span class="req">*</span></label><select id="upJenis" class="select input">${jenis.map(j => `<option ${j === jenisDefault ? 'selected' : ''}>${esc(j)}</option>`).join('')}</select></div>
      <div class="field"><label for="upBerlaku">Berlaku sampai</label><input id="upBerlaku" type="date" class="input"><div class="hint">Opsional — untuk SK/kontrak/sertifikat yang memiliki masa berlaku.</div></div>
      <label class="dropzone" id="dropZone"><i class="bi bi-cloud-arrow-up" style="font-size:28px"></i><div class="mt-sm"><b>Pilih berkas</b> atau seret ke sini</div><div class="caption">PDF, JPG, PNG, WEBP • maks. 5 MB</div><input type="file" id="upFile" hidden accept=".pdf,image/jpeg,image/png,image/webp"></label>
      <div class="caption mt-sm" id="upName"></div>`,
    foot: '<button class="btn btn-outline" data-close-modal>Batal</button><button class="btn btn-primary" id="upGo" disabled><i class="bi bi-upload"></i> Unggah</button>'
  });
  let picked = null;
  const pick = (f) => { picked = f; $('#upName').textContent = f ? `${f.name} • ${fileSize(f.size)}` : ''; $('#upGo').disabled = !f; };
  $('#upFile').onchange = (e) => pick(e.target.files[0]);
  const dz = $('#dropZone');
  dz.ondragover = (e) => { e.preventDefault(); dz.classList.add('drag'); }; dz.ondragleave = () => dz.classList.remove('drag');
  dz.ondrop = (e) => { e.preventDefault(); dz.classList.remove('drag'); pick(e.dataTransfer.files[0]); };
  $('#upGo').onclick = () => { const j = $('#upJenis').value, b = $('#upBerlaku').value; closeModal(); uploadFile(idPegawai, j, picked, b); };
}
function previewDoc(id) {
  const d = S.data.dokumen.find(x => x.ID_Dokumen === id); if (!d) return;
  openModal({ title: d.Nama_File, wide: true, full: true, body: '<div class="card-body"><div class="sk" style="height:60vh"></div></div>', foot: '<button class="btn btn-outline" data-close-modal>Tutup</button>' });
  call('getFileContent', S.token, id).then(r => {
    const { base64, mime, nama } = r.data;
    const bin = atob(base64), arr = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) arr[i] = bin.charCodeAt(i);
    const url = URL.createObjectURL(new Blob([arr], { type: mime }));
    $('#modalBody').innerHTML = mime.startsWith('image') ? `<div style="padding:16px;background:var(--surface-3)"><img class="preview-img" src="${url}" alt="${esc(nama)}"></div>` : `<iframe class="preview-frame" src="${url}" title="${esc(nama)}"></iframe>`;
    $('#modalFoot').innerHTML = `<a class="btn btn-outline" href="${url}" download="${esc(nama)}"><i class="bi bi-download"></i> Unduh</a><button class="btn btn-primary" data-close-modal>Tutup</button>`;
    modalOnClose = () => setTimeout(() => URL.revokeObjectURL(url), 1000);
  }).catch(e => { $('#modalBody').innerHTML = `<div class="card-body">${emptyState('bi-exclamation-triangle', 'Gagal memuat dokumen', esc(e.message))}</div>`; });
}
function openAjukan(id) {
  const p = pegById(id);
  const F = [['Nama_Lengkap', 'Nama lengkap', 'text'], ['Tempat_Lahir', 'Tempat lahir', 'text'], ['Tanggal_Lahir', 'Tanggal lahir', 'date'], ['Pendidikan_Terakhir', 'Pendidikan terakhir', 'text'], ['Jenjang_JP', 'Jenjang/JP', 'text'], ['Telepon', 'Telepon/WhatsApp', 'tel'], ['Email', 'Email', 'email'], ['Alamat', 'Alamat', 'textarea']];
  openModal({
    title: 'Ajukan perubahan data', wide: true,
    body: `<div class="banner"><div class="b-ico"><i class="bi bi-info-lg"></i></div><div>Ubah hanya kolom yang perlu diperbarui. Perubahan berlaku setelah disetujui Admin Unit. Unit, jabatan, dan status kepegawaian hanya dapat diubah oleh admin.</div></div>
      <div class="grid c2">${F.map(f => `<div class="field ${f[2] === 'textarea' ? 'span2' : ''}"><label for="aj_${f[0]}">${f[1]}</label>${f[2] === 'textarea' ? `<textarea id="aj_${f[0]}" class="input" data-aj="${f[0]}">${esc(p[f[0]] || '')}</textarea>` : `<input id="aj_${f[0]}" class="input" type="${f[2]}" data-aj="${f[0]}" value="${esc(p[f[0]] || '')}">`}</div>`).join('')}</div>
      <div class="field"><label for="ajAlasan">Alasan / keterangan <span class="req">*</span></label><textarea id="ajAlasan" class="input" placeholder="mis. Pindah domisili, nomor WhatsApp baru…"></textarea><div class="field-err">Alasan wajib diisi.</div></div>
      <div class="form-error" id="ajErr" hidden></div>`,
    foot: '<button class="btn btn-outline" data-close-modal>Batal</button><button class="btn btn-primary" id="ajGo"><i class="bi bi-send"></i> Kirim pengajuan</button>'
  });
  $('#ajGo').onclick = () => {
    const baru = {}, lama = {};
    $$('[data-aj]').forEach(el => { const k = el.dataset.aj; let v = el.value.trim(); if (k === 'Telepon') v = normPhone(v); if (String(p[k] || '') !== v) { baru[k] = v; lama[k] = p[k] || ''; } });
    const alasan = $('#ajAlasan').value.trim();
    $('#ajAlasan').closest('.field').classList.toggle('invalid', !alasan);
    if (!alasan) return;
    if (!Object.keys(baru).length) { $('#ajErr').textContent = 'Belum ada kolom yang diubah.'; $('#ajErr').hidden = false; return; }
    if (baru.Telepon && !/^08\d{7,11}$/.test(baru.Telepon)) { $('#ajErr').textContent = 'Format telepon tidak valid (08xxxxxxxxxx).'; $('#ajErr').hidden = false; return; }
    closeModal();
    const reqId = 'REQ-' + new Date().getFullYear() + '-' + Math.random().toString(36).slice(2, 8).toUpperCase();
    const row = { ID_Pengajuan: reqId, ID_Pegawai: id, Diajukan_Oleh: S.data.user.email, Tgl_Ajuan: new Date().toISOString().slice(0, 19).replace('T', ' '), Kategori: Object.keys(baru).some(k => ['Telepon', 'Email', 'Alamat'].includes(k)) ? 'Alamat & Kontak' : 'Data Pribadi', Data_Lama: JSON.stringify(lama), Data_Baru: JSON.stringify(baru), Alasan: alasan, Status: 'Menunggu', _pending: true };
    optimistic({
      keys: ['pengajuan'], apply: () => S.data.pengajuan.unshift(row), okMsg: 'Pengajuan terkirim. Menunggu persetujuan Admin Unit.',
      request: () => call('ajukanPerubahan', S.token, { idPegawai: id, dataBaru: baru, alasan, kategori: row.Kategori, idPengajuan: reqId }),
      success: (r) => { S.data.pengajuan = S.data.pengajuan.map(x => x.ID_Pengajuan === reqId ? r.data : x); }
    }).catch(() => { });
  };
}
function openRiwayatDialog(idPegawai) {
  openModal({
    title: 'Tambah riwayat jabatan',
    body: `<div class="field"><label for="rjJab">Jabatan <span class="req">*</span></label><input id="rjJab" class="input" list="rjJabList"><datalist id="rjJabList">${S.data.jabatan.map(j => `<option value="${esc(j.Nama_Jabatan)}">`).join('')}</datalist></div>
      <div class="field"><label for="rjUnit">Unit</label><input id="rjUnit" class="input" list="rjUnitList"><datalist id="rjUnitList">${activeUnits().map(j => `<option value="${esc(j.Nama_Unit)}">`).join('')}</datalist></div>
      <div class="field"><label for="rjSK">Nomor SK</label><input id="rjSK" class="input"></div>
      <div class="grid c2"><div class="field"><label for="rjMulai">Mulai <span class="req">*</span></label><input id="rjMulai" type="date" class="input" max="${todayIso()}"></div><div class="field"><label for="rjSelesai">Selesai</label><input id="rjSelesai" type="date" class="input"></div></div>`,
    foot: '<button class="btn btn-outline" data-close-modal>Batal</button><button class="btn btn-primary" id="rjGo">Simpan</button>'
  });
  $('#rjGo').onclick = () => {
    const r = { ID_Riwayat: uid('RJ'), ID_Pegawai: idPegawai, Jabatan: $('#rjJab').value.trim(), Unit: $('#rjUnit').value.trim(), No_SK: $('#rjSK').value.trim(), Tgl_Mulai: $('#rjMulai').value, Tgl_Selesai: $('#rjSelesai').value };
    if (!r.Jabatan || !r.Tgl_Mulai) { toast('Jabatan dan tanggal mulai wajib diisi.', 'warn'); return; }
    closeModal();
    optimistic({ keys: ['riwayat'], apply: () => S.data.riwayat.push(r), okMsg: 'Riwayat jabatan ditambahkan.', request: () => call('saveRiwayat', S.token, r) }).catch(() => { });
  };
}

// ════════════════════════ 12. PENGAJUAN PERUBAHAN ════════════════════════
const FIELD_LABEL = { Status_Kepegawaian: 'Status kepegawaian', TMT_Tetap: 'TMT pengangkatan tetap', No_SK: 'Nomor SK', Nama_Lengkap: 'Nama lengkap', Tempat_Lahir: 'Tempat lahir', Tanggal_Lahir: 'Tanggal lahir', Alamat: 'Alamat', Telepon: 'Telepon/WhatsApp', Email: 'Email', Pendidikan_Terakhir: 'Pendidikan terakhir', Jenjang_JP: 'Jenjang/JP' };
RENDER.pengajuan = (sec) => {
  const R = S.req, month = todayIso().slice(0, 7);
  if (lockedUnit() && role() !== ROLE.PEGAWAI) R.unit = lockedUnit();
  const list0 = role() === ROLE.PEGAWAI ? S.data.pengajuan : S.data.pengajuan.filter(r => r.Kategori !== KAT_ANGKAT);
  const list = R.unit && role() !== ROLE.PEGAWAI ? list0.filter(r => (pegById(r.ID_Pegawai) || {}).Unit_ID === R.unit) : list0;
  const menunggu = list.filter(r => r.Status === 'Menunggu'), setuju = list.filter(r => r.Status === 'Disetujui' && String(r.Tgl_Proses).slice(0, 7) === month), tolak = list.filter(r => r.Status === 'Ditolak');
  const durs = list.filter(r => r.Tgl_Proses && r.Tgl_Ajuan).map(r => (new Date(String(r.Tgl_Proses).replace(' ', 'T')) - new Date(String(r.Tgl_Ajuan).replace(' ', 'T'))) / 86400000).filter(x => x >= 0);
  const avg = durs.length ? (durs.reduce((a, b) => a + b, 0) / durs.length) : 0;
  const q = R.q.toLowerCase();
  const rows = list.filter(r => (!R.status || r.Status === R.status) && (!q || [(pegById(r.ID_Pegawai) || {}).Nama_Lengkap, r.ID_Pengajuan, r.Kategori].join(' ').toLowerCase().includes(q)))
    .sort((a, b) => String(b.Tgl_Ajuan).localeCompare(String(a.Tgl_Ajuan)));
  const selfMode = role() === ROLE.PEGAWAI;
  const show = (o) => Object.keys(o).length ? Object.keys(o).map(k => `<div class="f"><div class="k">${esc(FIELD_LABEL[k] || k)}</div><div class="v">${['Tanggal_Lahir', 'TMT_Tetap'].includes(k) ? fmtDate(o[k]) : esc(o[k] || '—')}</div></div>`).join('') : '<div class="muted caption">Detail disembunyikan.</div>';
  sec.innerHTML = `
    <div class="page-head"><div><span class="eyebrow">${selfMode ? 'Layanan Mandiri' : 'Verifikasi Unit & Yayasan'}</span><h1 class="h1 mt-sm">${selfMode ? 'Pengajuan Saya' : 'Pengajuan Perubahan Data' + (R.unit ? ' ' + esc(unitName(R.unit)) : ' — Semua Unit')}</h1>${!selfMode && lockedUnit() ? lockBadge(lockedUnit()) : ''}
      <p class="lead">${selfMode ? 'Pantau status permohonan pembaruan data Anda.' : 'Tinjau permohonan pembaruan data mandiri dari pegawai sebelum disinkronkan ke data induk.'}</p></div>
      <div class="actions">${selfMode ? '<button class="btn btn-primary" data-act="ajukan"><i class="bi bi-plus-lg"></i> Ajukan perubahan</button>' : canEdit() && R.selected.size ? `<button class="btn btn-primary" data-act="req-batch" data-k="Disetujui"><i class="bi bi-check2-all"></i> Setujui terpilih (${R.selected.size})</button>` : ''}</div></div>
    <div class="kpis">
      <div class="card kpi"><div class="k-label">Menunggu</div><div class="k-icon gold"><i class="bi bi-hourglass"></i></div><div class="k-val">${menunggu.length}</div><div class="k-foot">Perlu ditinjau</div></div>
      <div class="card kpi"><div class="k-label">Disetujui bulan ini</div><div class="k-icon"><i class="bi bi-check-circle"></i></div><div class="k-val">${setuju.length}</div><div class="k-foot">Tersinkron ke data induk</div></div>
      <div class="card kpi"><div class="k-label">Ditolak / revisi</div><div class="k-icon red"><i class="bi bi-x-circle"></i></div><div class="k-val">${tolak.length}</div><div class="k-foot">Dengan catatan alasan</div></div>
      <div class="card kpi"><div class="k-label">Rata-rata verifikasi</div><div class="k-icon blue"><i class="bi bi-speedometer2"></i></div><div class="k-val">${avg.toFixed(1).replace('.', ',')}<small>hari</small></div><div class="k-foot">Standar layanan &lt; 3 hari</div></div>
    </div>
    <div class="card mb-md"><div class="toolbar" style="grid-template-columns:1fr">
      <div class="filters" style="grid-template-columns:minmax(0,2fr)${selfMode || lockedUnit() ? '' : ' minmax(0,1fr)'} minmax(0,1fr)"><div class="search"><i class="bi bi-search"></i><input class="input" id="reqSearch" type="search" placeholder="Cari nama, nomor, kategori…" value="${esc(R.q)}" aria-label="Cari pengajuan"></div>
      ${!selfMode && !lockedUnit() ? `<select class="select input" id="reqUnit" aria-label="Filter unit"><option value="">Semua unit</option>${optionList(navUnits(), R.unit, 'ID_Unit', 'Nama_Unit')}</select>` : ''}<select class="select input" id="reqStatus" aria-label="Filter status"><option value="">Semua status</option>${['Menunggu', 'Disetujui', 'Ditolak'].map(s => `<option ${R.status === s ? 'selected' : ''}>${s}</option>`).join('')}</select></div></div></div>
    ${rows.length ? rows.map(r => {
      const p = pegById(r.ID_Pegawai) || { Nama_Lengkap: r.ID_Pegawai };
      let lama = {}, baru = {}; try { lama = JSON.parse(r.Data_Lama || '{}'); baru = JSON.parse(r.Data_Baru || '{}'); } catch (e) { }
      const st = r.Status === 'Menunggu' ? 'b-warn' : r.Status === 'Disetujui' ? 'b-ok' : 'b-bad';
      const angkat = r.Kategori === KAT_ANGKAT, putus = canEdit() && (!angkat || isSA());
      return `<div class="card req-card ${r.Status === 'Disetujui' ? 'done' : r.Status === 'Ditolak' ? 'rejected' : ''} ${r._pending ? 'pending' : ''}"><div class="card-body">
        <div class="row between mb-md"><div class="row" style="gap:12px">${!selfMode && putus && r.Status === 'Menunggu' ? `<input type="checkbox" data-act="req-sel" data-id="${esc(r.ID_Pengajuan)}" ${R.selected.has(r.ID_Pengajuan) ? 'checked' : ''} aria-label="Pilih pengajuan" style="width:18px;height:18px;accent-color:var(--primary)">` : ''}${avatarHtml(p, 'sm')}
          <div><div class="row"><b>${esc(p.Nama_Lengkap)}</b><span class="badge dot ${st}">${esc(r.Status)}</span>${r._pending ? '<span class="spinner" style="width:12px;height:12px"></span>' : ''}</div><div class="caption muted">${esc(p.NRP_NRK || '')} • ${esc(unitName(p.Unit_ID))} • Diajukan ${fmtDateTime(r.Tgl_Ajuan)}</div></div></div>
          <div class="row"><span class="badge b-unit">${esc(r.Kategori)}</span><span class="caption mono muted">${esc(r.ID_Pengajuan)}</span></div></div>
        <div class="cmp"><div class="old"><div class="lbl"><i class="bi bi-database"></i> Data tersimpan (lama)</div>${show(lama)}</div><div class="new"><div class="lbl"><i class="bi bi-arrow-right-circle"></i> Nilai baru diajukan</div>${show(baru)}</div></div>
        ${r.Alasan ? `<div class="quote">“${esc(r.Alasan)}”</div>` : ''}
        ${r.Status !== 'Menunggu' ? `<div class="caption muted mt-md"><i class="bi bi-person-check"></i> Diproses oleh ${esc(r.Diproses_Oleh)} • ${fmtDateTime(r.Tgl_Proses)}${r.Catatan ? ` — “${esc(r.Catatan)}”` : ''}</div>` : ''}
        ${!selfMode && angkat && !putus && r.Status === 'Menunggu' ? '<div class="caption muted mt-md" style="text-align:right"><i class="bi bi-hourglass-split"></i> Menunggu persetujuan Super Admin (Yayasan)</div>' : ''}
        ${!selfMode && putus && r.Status === 'Menunggu' && !r._pending ? `<div class="row mt-md" style="justify-content:flex-end"><button class="btn btn-sm btn-ghost" data-act="open-profil" data-id="${esc(r.ID_Pegawai)}">Lihat profil</button><button class="btn btn-sm btn-danger" data-act="req-one" data-k="Ditolak" data-id="${esc(r.ID_Pengajuan)}"><i class="bi bi-x-lg"></i> Tolak</button><button class="btn btn-sm btn-primary" data-act="req-one" data-k="Disetujui" data-id="${esc(r.ID_Pengajuan)}"><i class="bi bi-check2"></i> Setujui & sinkronkan</button></div>` : ''}
      </div></div>`;
    }).join('') : `<div class="card">${emptyState('bi-inbox', 'Tidak ada pengajuan', R.status ? 'Coba ubah filter status.' : '')}</div>`}`;
  $('#reqSearch').addEventListener('input', debounce(e => { R.q = e.target.value; RENDER.pengajuan(sec); $('#reqSearch').focus(); const v = $('#reqSearch'); v.setSelectionRange(v.value.length, v.value.length); }, 200));
  $('#reqStatus').onchange = (e) => { R.status = e.target.value; RENDER.pengajuan(sec); };
  if ($('#reqUnit')) $('#reqUnit').onchange = (e) => { R.unit = e.target.value; S.route.params = { unit: R.unit }; if (R.unit) expandTreeFor(R.unit); renderNav(); RENDER.pengajuan(sec); };
  loadVisibleFotos(sec);
};
// ════════════ Pengangkatan GTT/KTT → GT/KT ════════════
const KAT_ANGKAT = 'Pengangkatan Tetap';
const ANGKAT_KE = { GTT: 'GT', KTT: 'KT' };
const masaAngkat = () => Number(setting('Masa_Pengangkatan_Tetap')) || 5;
/** Syarat opsi 1: layak diangkat setelah N tahun dari TMT mulai kerja. */
function syaratAngkat(p) {
  if (!ANGKAT_KE[p.Status_Kepegawaian] || p.Status_Aktif !== 'Aktif' || !/^\d{4}-\d{2}-\d{2}$/.test(p.Tanggal_Mulai_Kerja || '')) return null;
  const tgl = addYears(p.Tanggal_Mulai_Kerja, masaAngkat());
  return { tanggal: tgl, layak: tgl <= todayIso(), ke: ANGKAT_KE[p.Status_Kepegawaian], sisa: daysBetween(todayIso(), tgl) };
}
const bisaUsulAngkat = () => canEdit() || role() === ROLE.KEPALA;
function openAngkat(preIds) {
  const lk = lockedUnit() || (S.route.page === 'pengajuan' ? S.req.unit : S.route.page === 'angkatUsul' ? ANG.usul.unit : S.route.page === 'angkatOto' ? ANG.oto.unit : '');
  const menunggu = new Set(S.data.pengajuan.filter(r => r.Kategori === KAT_ANGKAT && r.Status === 'Menunggu').map(r => r.ID_Pegawai));
  const cand = S.data.pegawai.filter(p => ANGKAT_KE[p.Status_Kepegawaian] && p.Status_Aktif === 'Aktif' && (!lk || p.Unit_ID === lk))
    .map(p => ({ p, s: syaratAngkat(p), mk: masaKerja(p.Tanggal_Mulai_Kerja) })).sort((a, b) => String(a.p.Tanggal_Mulai_Kerja).localeCompare(String(b.p.Tanggal_Mulai_Kerja)));
  const sel = new Set((preIds || []).filter(id => cand.some(c => c.p.ID_Pegawai === id)));
  openModal({ title: 'Usulan Pengangkatan GT / KT' + (lk ? ' — ' + unitName(lk) : ''), wide: true,
    body: `<div class="banner"><div class="b-ico"><i class="bi bi-award"></i></div><div class="caption"><b>Opsi 2 — usulan dari sekolah/unit.</b> Usulan dikirim ke menu <i>Pengajuan Perubahan Data</i> dan baru berlaku setelah <b>disetujui Super Admin (Yayasan)</b>. GTT → GT, KTT → KT. ${setting('Pengangkatan_Otomatis') === 'Ya' ? `Pegawai yang genap ${masaAngkat()} tahun masa kerja juga akan diangkat otomatis (Opsi 1).` : ''}</div></div>
      ${cand.length ? `<div class="hp-list" style="border:1px solid var(--border);border-radius:12px;max-height:300px">${cand.map(c => { const ada = menunggu.has(c.p.ID_Pegawai);
        return `<label class="hp-row"><input type="checkbox" data-angkat="${esc(c.p.ID_Pegawai)}" ${sel.has(c.p.ID_Pegawai) ? 'checked' : ''} ${ada ? 'disabled' : ''}><span class="grow"><b>${esc(c.p.Nama_Lengkap)}</b> <span class="caption muted">${esc(unitName(c.p.Unit_ID))} • ${esc(jabName(c.p.Jabatan_ID))} • masuk ${thnTampil(c.p.Tanggal_Mulai_Kerja)} • ${esc(c.mk.teks)}</span></span>
          <span class="badge" style="background:${statusWarna(c.p.Status_Kepegawaian).bg};color:${statusWarna(c.p.Status_Kepegawaian).tx}">${esc(c.p.Status_Kepegawaian)} → ${esc(ANGKAT_KE[c.p.Status_Kepegawaian])}</span>
          ${ada ? '<span class="badge b-warn">usulan menunggu</span>' : c.s && c.s.layak ? `<span class="badge b-ok">≥ ${masaAngkat()} th</span>` : `<span class="badge b-muted">${masaAngkat()} th pada ${c.s ? fmtDate(c.s.tanggal) : '-'}</span>`}</label>`; }).join('')}</div>`
        : emptyState('bi-people', 'Tidak ada pegawai GTT/KTT aktif' + (lk ? ' di unit ini' : ''))}
      <div class="grid c2 mt-md"><div class="field"><label for="agTmt">TMT pengangkatan tetap <span class="req">*</span></label><input id="agTmt" type="date" class="input" value="${todayIso()}"></div>
        <div class="field"><label for="agSk">Nomor SK (bila sudah ada)</label><input id="agSk" class="input" maxlength="100" placeholder="mis. 012/SK/YMPBS/XI/2026"></div></div>
      <div class="field"><label for="agAlasan">Alasan / dasar usulan <span class="req">*</span></label><textarea id="agAlasan" class="input" rows="3" placeholder="mis. Kinerja baik, kebutuhan formasi, rekomendasi kepala sekolah"></textarea></div>`,
    foot: `<button class="btn btn-outline" data-close-modal>Batal</button><button class="btn btn-primary" id="agGo"><i class="bi bi-send"></i> Kirim usulan</button>` });
  $('#agGo').onclick = () => {
    const ids = $$('[data-angkat]').filter(x => x.checked).map(x => x.dataset.angkat), tmt = $('#agTmt').value, alasan = $('#agAlasan').value.trim();
    if (!ids.length) return toast('Pilih minimal satu pegawai GTT/KTT.', 'warn');
    if (!tmt) return toast('Isi TMT pengangkatan.', 'warn');
    if (alasan.length < 5) return toast('Alasan/dasar usulan wajib diisi.', 'warn');
    btnBusy($('#agGo'), true, 'Mengirim…');
    call('ajukanPengangkatan', S.token, { ids, tmt, noSK: $('#agSk').value.trim(), alasan }).then(r => {
      closeModal(); S.data.pengajuan = r.data.pengajuan.concat(S.data.pengajuan); toast(r.message, 'ok'); renderNav(); rerender();
    }).catch(e => { toast(e.message, 'err'); btnBusy($('#agGo'), false); });
  };
}
async function jalankanAngkatOtomatis(btn) {
  btnBusy(btn, true, 'Memeriksa…');
  try {
    const pv = await call('pengangkatanOtomatisSekarang', S.token, true); btnBusy(btn, false);
    const L = pv.data.diangkat;
    if (!L.length) return toast(`Tidak ada GTT/KTT yang sudah genap ${pv.data.tahun} tahun masa kerja.`, 'info');
    const ok = await confirmDialog({ title: `Angkat ${L.length} pegawai menjadi GT/KT?`, message: `Pegawai berikut sudah genap <b>${pv.data.tahun} tahun</b> masa kerja (sesuai APK). TMT tetap = 1 Januari (tahun masuk + ${pv.data.tahun} tahun.<div class="hp-list mt-sm" style="max-height:240px;border:1px solid var(--border);border-radius:10px">${L.map(d => `<div class="hp-row"><span class="grow"><b>${esc(d.Nama)}</b> <span class="caption muted">${esc(unitName(d.Unit_ID))}</span></span><span class="badge b-info">${esc(d.Dari)} → ${esc(d.Ke)}</span><span class="caption">TMT ${fmtDate(d.TMT_Tetap)}</span></div>`).join('')}</div>`, okLabel: 'Ya, angkat sekarang' });
    if (!ok) return;
    btnBusy(btn, true, 'Memproses…');
    const r = await call('pengangkatanOtomatisSekarang', S.token, false);
    (r.data.pegawai || []).forEach(np => { S.data.pegawai = S.data.pegawai.map(p => p.ID_Pegawai === np.ID_Pegawai ? np : p); });
    toast(r.message, 'ok'); refreshData(true); rerender();
  } catch (e) { toast(e.message, 'err'); } finally { btnBusy(btn, false); }
}

// ════════════ Menu "Pengangkatan GT dan KT" ════════════
const ANG = { oto: { unit: '', status: '', kat: '', q: '' }, usul: { unit: '', status: 'Menunggu', q: '' } };
const angkatMenunggu = () => (S.data && S.data.pengajuan || []).filter(r => r.Kategori === KAT_ANGKAT && r.Status === 'Menunggu');
const RIW_ANGKAT = /^Diangkat (Guru|Karyawan) Tetap/;
const angUnitSel = (id, v) => navUnits().length > 1 ? `<select class="select input" id="${id}" aria-label="Filter unit"><option value="">Semua unit</option>${optionList(navUnits(), v, 'ID_Unit', 'Nama_Unit')}</select>` : '';
const stBadge = (k) => `<span class="badge" style="background:${statusWarna(k).bg};color:${statusWarna(k).tx}">${esc(k)}</span>`;
function angTabs(aktif) {
  return `<div class="tabs" role="tablist"><button class="tab ${aktif === 'oto' ? 'on' : ''}" data-nav="angkatOto" role="tab"><i class="bi bi-hourglass-split"></i> GT dan KT (${masaAngkat()} Tahun)</button><button class="tab ${aktif === 'usul' ? 'on' : ''}" data-nav="angkatUsul" role="tab"><i class="bi bi-send"></i> GT dan KT (Pengajuan dari Sekolah)${angkatMenunggu().length ? `<span class="n">${angkatMenunggu().length}</span>` : ''}</button></div>`;
}
function angCalon() {
  const thn = todayIso().slice(0, 4);
  return S.data.pegawai.filter(p => ANGKAT_KE[p.Status_Kepegawaian] && p.Status_Aktif === 'Aktif').map(p => {
    const s = syaratAngkat(p);
    return { p, s, mk: masaKerja(p.Tanggal_Mulai_Kerja), kat: !s ? 'tmt' : s.layak ? 'layak' : s.tanggal.slice(0, 4) === thn ? 'tahun' : 'belum' };
  });
}
function angOtoRows() {
  const F = ANG.oto, q = F.q.toLowerCase();
  return angCalon().filter(c => (!F.unit || c.p.Unit_ID === F.unit) && (!F.status || c.p.Status_Kepegawaian === F.status) && (!F.kat || c.kat === F.kat)
    && (!q || [c.p.Nama_Lengkap, c.p.NRP_NRK, c.p.NIK, jabName(c.p.Jabatan_ID)].join(' ').toLowerCase().includes(q)))
    .sort((a, b) => String(a.s ? a.s.tanggal : '9999').localeCompare(String(b.s ? b.s.tanggal : '9999')));
}
RENDER.angkatOto = (sec) => {
  const F = ANG.oto, oto = setting('Pengangkatan_Otomatis') !== 'Tidak', n = masaAngkat(), thn = todayIso().slice(0, 4);
  const semua = angCalon().filter(c => !F.unit || c.p.Unit_ID === F.unit), rows = angOtoRows();
  const k = (x) => semua.filter(c => c.kat === x).length;
  const unitOk = new Set(S.data.pegawai.map(p => p.ID_Pegawai));
  const riw = (S.data.riwayat || []).filter(r => RIW_ANGKAT.test(r.Jabatan || '') && unitOk.has(r.ID_Pegawai) && (!F.unit || (pegById(r.ID_Pegawai) || {}).Unit_ID === F.unit))
    .sort((a, b) => String(b.Tgl_Mulai).localeCompare(String(a.Tgl_Mulai)));
  const ket = { layak: `<span class="badge b-ok">Memenuhi ≥ ${n} th</span>`, tahun: '<span class="badge b-gold">Genap tahun ini</span>', belum: '<span class="badge b-muted">Belum memenuhi</span>', tmt: '<span class="badge b-bad">Tahun masuk kosong</span>' };
  const usulan = new Set(angkatMenunggu().map(r => r.ID_Pegawai));
  sec.innerHTML = `
    <div class="page-head"><div><span class="eyebrow">Pengangkatan GT dan KT</span><h1 class="h1 mt-sm">GT dan KT (${n} Tahun)${F.unit ? ' — ' + esc(unitName(F.unit)) : ''}</h1>
      <p class="lead">Opsi 1 sesuai APK: GTT → GT dan KTT → KT secara otomatis setelah genap <b>${n} tahun</b> masa kerja sejak tahun masuk kerja. TMT pengangkatan tetap = 1 Januari (tahun masuk + ${n}).</p></div>
      <div class="actions"><button class="btn btn-outline" data-act="ang-xlsx"><i class="bi bi-file-earmark-excel"></i> Ekspor Excel</button>${isSA() ? '<button class="btn btn-primary" data-act="angkat-oto"><i class="bi bi-award"></i> Proses pengangkatan sekarang</button>' : ''}</div></div>
    ${angTabs('oto')}
    <div class="banner ${oto ? '' : 'gold'}"><div class="b-ico"><i class="bi ${oto ? 'bi-robot' : 'bi-pause-circle'}"></i></div><div class="grow">${oto
      ? `<b>Pengangkatan otomatis AKTIF.</b> Setiap pagi pukul 07.00 sistem mengangkat GTT/KTT aktif yang sudah genap ${n} tahun, mencatat riwayat, dan mengirim pemberitahuan WA/email.`
      : `<b>Pengangkatan otomatis NONAKTIF.</b> Pegawai yang memenuhi syarat tidak diangkat otomatis. ${isSA() ? 'Gunakan tombol <i>Proses pengangkatan sekarang</i> untuk mengangkat manual setelah meninjau daftar,' : 'Super Admin dapat memprosesnya manual,'} atau lewat menu <a href="#" data-nav="angkatUsul">Pengajuan dari Sekolah</a>.`}</div></div>
    ${isSA() ? `<div class="card card-pad mb-md" id="angSet"><div class="h3 mb-md">Pengaturan pengangkatan</div><div class="grid c2">
      <div class="field"><label for="ag_oto">Pengangkatan otomatis (Opsi 1)</label><select id="ag_oto" class="select input" data-ang="Pengangkatan_Otomatis"><option value="Ya" ${oto ? 'selected' : ''}>Ya — otomatis setelah masa kerja terpenuhi</option><option value="Tidak" ${oto ? '' : 'selected'}>Tidak — hanya lewat usulan sekolah (Opsi 2)</option></select><div class="hint">Diperiksa setiap pagi. Usulan dari sekolah tetap bisa dipakai kapan saja.</div></div>
      <div class="field"><label for="ag_masa">Masa kerja untuk diangkat tetap (tahun)</label><input id="ag_masa" type="number" min="1" max="40" class="input" data-ang="Masa_Pengangkatan_Tetap" value="${esc(String(n))}"><div class="hint">Sesuai APK, bawaan 5 tahun dari TMT mulai kerja.</div></div></div>
      <div class="row" style="justify-content:flex-end"><button class="btn btn-primary btn-sm" data-act="ang-save"><i class="bi bi-floppy"></i> Simpan pengaturan</button></div></div>` : ''}
    <div class="kpis">
      <div class="card kpi"><div class="k-label">GTT & KTT aktif</div><div class="k-icon"><i class="bi bi-people"></i></div><div class="k-val">${semua.length}</div><div class="k-foot">${semua.filter(c => c.p.Status_Kepegawaian === 'GTT').length} GTT • ${semua.filter(c => c.p.Status_Kepegawaian === 'KTT').length} KTT</div></div>
      <div class="card kpi"><div class="k-label">Sudah memenuhi ${n} th</div><div class="k-icon gold"><i class="bi bi-award"></i></div><div class="k-val">${k('layak')}</div><div class="k-foot">${oto ? 'Diangkat pada pemeriksaan berikutnya' : 'Menunggu diproses'}</div></div>
      <div class="card kpi"><div class="k-label">Genap ${n} th tahun ini</div><div class="k-icon blue"><i class="bi bi-calendar-event"></i></div><div class="k-val">${k('tahun')}</div><div class="k-foot">Sisa tahun ${thn}</div></div>
      <div class="card kpi"><div class="k-label">Sudah diangkat GT / KT</div><div class="k-icon"><i class="bi bi-check-circle"></i></div><div class="k-val">${riw.length}</div><div class="k-foot">${riw.filter(r => String(r.Tgl_Mulai).slice(0, 4) === thn).length} ber-TMT tahun ${thn}</div></div>
    </div>
    <div class="card mb-md"><div class="toolbar" style="grid-template-columns:1fr"><div class="filters" style="grid-template-columns:minmax(0,2fr)${navUnits().length > 1 ? ' minmax(0,1fr)' : ''} minmax(0,1fr) minmax(0,1fr)">
      <div class="search"><i class="bi bi-search"></i><input class="input" id="angQ" type="search" placeholder="Cari nama, NRP, NIK, jabatan…" value="${esc(F.q)}" aria-label="Cari pegawai"></div>
      ${angUnitSel('angUnit', F.unit)}
      <select class="select input" id="angSt" aria-label="Filter status"><option value="">GTT & KTT</option><option value="GTT" ${F.status === 'GTT' ? 'selected' : ''}>GTT → GT</option><option value="KTT" ${F.status === 'KTT' ? 'selected' : ''}>KTT → KT</option></select>
      <select class="select input" id="angKat" aria-label="Filter keterangan"><option value="">Semua keterangan</option>${[['layak', `Sudah memenuhi ${n} th`], ['tahun', 'Genap tahun ini'], ['belum', 'Belum memenuhi'], ['tmt', 'Tahun masuk kosong']].map(o => `<option value="${o[0]}" ${F.kat === o[0] ? 'selected' : ''}>${o[1]}</option>`).join('')}</select></div></div>
      ${rows.length ? `<div class="table-wrap"><table class="dt responsive"><thead><tr><th>Pegawai</th><th>Unit</th><th>Pengangkatan</th><th>Tahun masuk kerja</th><th>Masa kerja</th><th>Genap ${n} tahun</th><th>Keterangan</th><th></th></tr></thead><tbody>
        ${rows.map(c => `<tr><td data-label="Pegawai"><b>${esc(c.p.Nama_Lengkap)}</b><div class="caption muted">${esc(c.p.NRP_NRK || '-')} • ${esc(jabName(c.p.Jabatan_ID))}</div></td>
          <td data-label="Unit">${esc(unitName(c.p.Unit_ID))}</td>
          <td data-label="Pengangkatan">${stBadge(c.p.Status_Kepegawaian)} <i class="bi bi-arrow-right"></i> ${stBadge(ANGKAT_KE[c.p.Status_Kepegawaian])}</td>
          <td data-label="Tahun masuk" class="num">${thnTampil(c.p.Tanggal_Mulai_Kerja)}</td>
          <td data-label="Masa kerja">${esc(c.mk.teks || '-')}</td>
          <td data-label="Genap" class="num">${c.s ? `<b>${fmtDate(c.s.tanggal)}</b>${c.s.layak ? '' : `<div class="caption muted">${c.s.sisa} hari lagi</div>`}` : '-'}</td>
          <td data-label="Keterangan">${ket[c.kat]}${usulan.has(c.p.ID_Pegawai) ? ' <span class="badge b-warn">ada usulan sekolah</span>' : ''}</td>
          <td style="white-space:nowrap"><button class="btn btn-sm btn-ghost" data-act="open-profil" data-id="${esc(c.p.ID_Pegawai)}">Profil</button>${bisaUsulAngkat() && !usulan.has(c.p.ID_Pegawai) ? `<button class="btn btn-sm btn-outline" data-act="angkat-satu" data-id="${esc(c.p.ID_Pegawai)}" title="Usulkan lewat Opsi 2"><i class="bi bi-send"></i> Usulkan</button>` : ''}</td></tr>`).join('')}</tbody></table></div>`
        : emptyState('bi-people', 'Tidak ada pegawai GTT/KTT', F.kat || F.status || F.q ? 'Coba ubah filter.' : 'Semua pegawai di unit ini sudah GT/KT atau PHL.')}</div>
    <div class="card"><div class="card-head"><div><div class="h3">Riwayat pengangkatan GT / KT</div><div class="sub">Dari pengangkatan otomatis ${n} tahun maupun usulan sekolah yang disetujui</div></div></div>
      ${riw.length ? `<div class="table-wrap"><table class="dt responsive"><thead><tr><th>Pegawai</th><th>Unit</th><th>Keterangan</th><th>TMT tetap</th><th>No. SK</th></tr></thead><tbody>
        ${riw.slice(0, 20).map(r => { const p = pegById(r.ID_Pegawai) || {}; return `<tr><td data-label="Pegawai"><b>${esc(p.Nama_Lengkap || r.ID_Pegawai)}</b></td><td data-label="Unit">${esc(unitName(p.Unit_ID) || r.Unit || '-')}</td><td data-label="Keterangan">${esc(r.Jabatan)}</td><td data-label="TMT" class="num">${fmtDate(r.Tgl_Mulai)}</td><td data-label="SK">${esc(r.No_SK || '-')}</td></tr>`; }).join('')}</tbody></table></div>${riw.length > 20 ? `<p class="caption muted card-pad">+${riw.length - 20} riwayat lainnya.</p>` : ''}`
        : `<div class="card-body">${emptyState('bi-clock-history', 'Belum ada pengangkatan tercatat')}</div>`}</div>`;
  $('#angQ').addEventListener('input', debounce(e => { F.q = e.target.value; RENDER.angkatOto(sec); const v = $('#angQ'); v.focus(); v.setSelectionRange(v.value.length, v.value.length); }, 200));
  if ($('#angUnit')) $('#angUnit').onchange = (e) => { F.unit = e.target.value; RENDER.angkatOto(sec); };
  $('#angSt').onchange = (e) => { F.status = e.target.value; RENDER.angkatOto(sec); };
  $('#angKat').onchange = (e) => { F.kat = e.target.value; RENDER.angkatOto(sec); };
};
RENDER.angkatUsul = (sec) => {
  const F = ANG.usul, q = F.q.toLowerCase(), n = masaAngkat();
  const all = S.data.pengajuan.filter(r => r.Kategori === KAT_ANGKAT && (!F.unit || (pegById(r.ID_Pegawai) || {}).Unit_ID === F.unit));
  const rows = all.filter(r => (!F.status || r.Status === F.status) && (!q || [(pegById(r.ID_Pegawai) || {}).Nama_Lengkap, r.ID_Pengajuan, r.Alasan].join(' ').toLowerCase().includes(q)))
    .sort((a, b) => String(b.Tgl_Ajuan).localeCompare(String(a.Tgl_Ajuan)));
  const usulan = new Set(angkatMenunggu().map(r => r.ID_Pegawai));
  const belum = angCalon().filter(c => c.kat === 'layak' && !usulan.has(c.p.ID_Pegawai) && (!F.unit || c.p.Unit_ID === F.unit)).length;
  const cntSt = (s) => all.filter(r => r.Status === s).length;
  const js = (s) => { try { return JSON.parse(s || '{}'); } catch (e) { return {}; } };
  sec.innerHTML = `
    <div class="page-head"><div><span class="eyebrow">Pengangkatan GT dan KT</span><h1 class="h1 mt-sm">GT dan KT (Pengajuan dari Sekolah)${F.unit ? ' — ' + esc(unitName(F.unit)) : ''}</h1>
      <p class="lead">Opsi 2: sekolah/unit mengusulkan GTT → GT atau KTT → KT. Usulan baru berlaku setelah <b>disetujui Super Admin (Yayasan)</b>; status, TMT tetap, riwayat, dan pemberitahuan diperbarui otomatis.</p></div>
      <div class="actions">${bisaUsulAngkat() ? '<button class="btn btn-primary" data-act="angkat-usul"><i class="bi bi-plus-lg"></i> Buat usulan pengangkatan</button>' : ''}</div></div>
    ${angTabs('usul')}
    <div class="kpis">
      <div class="card kpi"><div class="k-label">Menunggu persetujuan</div><div class="k-icon gold"><i class="bi bi-hourglass"></i></div><div class="k-val">${cntSt('Menunggu')}</div><div class="k-foot">${isSA() ? 'Perlu keputusan Anda' : 'Diputuskan Super Admin'}</div></div>
      <div class="card kpi"><div class="k-label">Disetujui</div><div class="k-icon"><i class="bi bi-check-circle"></i></div><div class="k-val">${cntSt('Disetujui')}</div><div class="k-foot">Sudah menjadi GT / KT</div></div>
      <div class="card kpi"><div class="k-label">Ditolak</div><div class="k-icon red"><i class="bi bi-x-circle"></i></div><div class="k-val">${cntSt('Ditolak')}</div><div class="k-foot">Dengan catatan alasan</div></div>
      <div class="card kpi"><div class="k-label">Memenuhi ${n} th, belum diusulkan</div><div class="k-icon blue"><i class="bi bi-person-exclamation"></i></div><div class="k-val">${belum}</div><div class="k-foot"><a href="#" data-nav="angkatOto">Lihat daftar ${n} tahun</a></div></div>
    </div>
    <div class="card"><div class="toolbar" style="grid-template-columns:1fr"><div class="filters" style="grid-template-columns:minmax(0,2fr)${navUnits().length > 1 ? ' minmax(0,1fr)' : ''} minmax(0,1fr)">
      <div class="search"><i class="bi bi-search"></i><input class="input" id="auQ" type="search" placeholder="Cari nama, nomor usulan, alasan…" value="${esc(F.q)}" aria-label="Cari usulan"></div>
      ${angUnitSel('auUnit', F.unit)}
      <select class="select input" id="auSt" aria-label="Filter status"><option value="">Semua status</option>${['Menunggu', 'Disetujui', 'Ditolak'].map(s => `<option ${F.status === s ? 'selected' : ''}>${s}</option>`).join('')}</select></div></div>
      ${rows.length ? `<div class="table-wrap"><table class="dt responsive"><thead><tr><th>Pegawai</th><th>Unit</th><th>Pengangkatan</th><th>TMT diusulkan</th><th>No. SK</th><th>Alasan</th><th>Diajukan</th><th>Status</th><th></th></tr></thead><tbody>
        ${rows.map(r => { const p = pegById(r.ID_Pegawai) || { Nama_Lengkap: r.ID_Pegawai }, lama = js(r.Data_Lama), baru = js(r.Data_Baru), st = r.Status === 'Menunggu' ? 'b-warn' : r.Status === 'Disetujui' ? 'b-ok' : 'b-bad';
          const dari = lama.Status_Kepegawaian || p.Status_Kepegawaian, ke = baru.Status_Kepegawaian || ANGKAT_KE[dari] || '';
          return `<tr class="${r._pending ? 'pending' : ''}"><td data-label="Pegawai"><b>${esc(p.Nama_Lengkap)}</b><div class="caption muted mono">${esc(r.ID_Pengajuan)}</div></td>
          <td data-label="Unit">${esc(unitName(p.Unit_ID))}</td>
          <td data-label="Pengangkatan">${dari ? stBadge(dari) : ''} <i class="bi bi-arrow-right"></i> ${ke ? stBadge(ke) : ''}</td>
          <td data-label="TMT" class="num">${fmtDate(baru.TMT_Tetap)}</td>
          <td data-label="No. SK">${esc(baru.No_SK || '-')}</td>
          <td data-label="Alasan" style="max-width:260px">${esc(r.Alasan || '-')}</td>
          <td data-label="Diajukan" class="num">${fmtDate(String(r.Tgl_Ajuan).slice(0, 10))}<div class="caption muted">${esc(r.Diajukan_Oleh || '')}</div></td>
          <td data-label="Status"><span class="badge dot ${st}">${esc(r.Status)}</span>${r.Status !== 'Menunggu' ? `<div class="caption muted">${esc(r.Diproses_Oleh || '')} • ${fmtDate(String(r.Tgl_Proses).slice(0, 10))}${r.Catatan ? ` — “${esc(r.Catatan)}”` : ''}</div>` : ''}</td>
          <td style="white-space:nowrap">${r.Status === 'Menunggu' && !r._pending ? (isSA() ? `<button class="btn btn-sm btn-danger" data-act="req-one" data-k="Ditolak" data-id="${esc(r.ID_Pengajuan)}"><i class="bi bi-x-lg"></i> Tolak</button> <button class="btn btn-sm btn-primary" data-act="req-one" data-k="Disetujui" data-id="${esc(r.ID_Pengajuan)}"><i class="bi bi-check2"></i> Setujui</button>` : '<span class="caption muted"><i class="bi bi-hourglass-split"></i> Menunggu Super Admin</span>') : r._pending ? '<span class="spinner" style="width:14px;height:14px"></span>' : `<button class="btn btn-sm btn-ghost" data-act="open-profil" data-id="${esc(r.ID_Pegawai)}">Profil</button>`}</td></tr>`; }).join('')}</tbody></table></div>`
        : emptyState('bi-inbox', 'Belum ada usulan pengangkatan', F.status ? 'Coba ubah filter status.' : bisaUsulAngkat() ? 'Tekan “Buat usulan pengangkatan” untuk mengusulkan GTT/KTT.' : '')}</div>`;
  $('#auQ').addEventListener('input', debounce(e => { F.q = e.target.value; RENDER.angkatUsul(sec); const v = $('#auQ'); v.focus(); v.setSelectionRange(v.value.length, v.value.length); }, 200));
  if ($('#auUnit')) $('#auUnit').onchange = (e) => { F.unit = e.target.value; RENDER.angkatUsul(sec); };
  $('#auSt').onchange = (e) => { F.status = e.target.value; RENDER.angkatUsul(sec); };
};
async function prosesReq(ids, keputusan) {
  if (!isSA()) { const n0 = ids.length; ids = ids.filter(id => (S.data.pengajuan.find(r => r.ID_Pengajuan === id) || {}).Kategori !== KAT_ANGKAT); if (ids.length < n0) toast('Usulan pengangkatan GT/KT hanya dapat diputuskan Super Admin (Yayasan).', 'warn'); if (!ids.length) return; }
  const asli = {}; S.data.pengajuan.forEach(r => { if (ids.includes(r.ID_Pengajuan)) asli[r.ID_Pengajuan] = r; });
  let catatan = '';
  if (keputusan === 'Ditolak') {
    catatan = await confirmDialog({ title: 'Tolak pengajuan', message: 'Pegawai akan melihat alasan penolakan ini.', okLabel: 'Tolak pengajuan', danger: true, input: { label: 'Alasan penolakan / permintaan revisi', required: true } });
    if (!catatan) return;
  }
  const now = new Date().toISOString().slice(0, 19).replace('T', ' ');
  optimistic({
    keys: ['pengajuan', 'pegawai'],
    apply: () => {
      S.data.pengajuan = S.data.pengajuan.map(r => {
        if (!ids.includes(r.ID_Pengajuan)) return r;
        if (keputusan === 'Disetujui') { try { const b = JSON.parse(r.Data_Baru); S.data.pegawai = S.data.pegawai.map(p => p.ID_Pegawai === r.ID_Pegawai ? Object.assign({}, p, b) : p); } catch (e) { } }
        return Object.assign({}, r, { Status: keputusan, Diproses_Oleh: S.data.user.nama, Tgl_Proses: now, Catatan: catatan, _pending: true });
      });
      S.req.selected.clear();
    },
    okMsg: `${ids.length} pengajuan ${keputusan.toLowerCase()}.`,
    request: () => call('prosesPengajuan', S.token, ids, keputusan, catatan),
    success: (r) => {
      const map = {}; r.data.processed.forEach(x => map[x.ID_Pengajuan] = x);
      S.data.pengajuan = S.data.pengajuan.map(x => map[x.ID_Pengajuan] ? Object.assign({}, x, map[x.ID_Pengajuan], { _pending: false }) : Object.assign({}, x, { _pending: false }));
      (r.data.pegawai || []).forEach(np => { S.data.pegawai = S.data.pegawai.map(p => p.ID_Pegawai === np.ID_Pegawai ? np : p); });
      if (r.data.skipped && r.data.skipped.length) { S.data.pengajuan = S.data.pengajuan.map(x => r.data.skipped.includes(x.ID_Pengajuan) && asli[x.ID_Pengajuan] ? asli[x.ID_Pengajuan] : x); toast(`${r.data.skipped.length} pengajuan dilewati (sudah diproses, di luar unit, atau data sudah berubah).`, 'warn'); }
      if (r.data.riwayat && r.data.riwayat.length && S.data.riwayat) S.data.riwayat = S.data.riwayat.concat(r.data.riwayat);
      rerender();
    }
  }).catch(() => { });
}

// ════════════════════════ 13. LAPORAN & EKSPOR ════════════════════════
function rekapRows(periode, unitId) {
  const order = S.data.units.map(u => u.ID_Unit);
  return S.data.pegawai.filter(p => p.Status_Aktif === 'Aktif' && (unitId === 'ALL' || p.Unit_ID === unitId) && (!tmk(p.Tanggal_Mulai_Kerja) || tmk(p.Tanggal_Mulai_Kerja) <= periode))
    .sort((a, b) => (order.indexOf(a.Unit_ID) - order.indexOf(b.Unit_ID)) || String(a.Tanggal_Mulai_Kerja).localeCompare(String(b.Tanggal_Mulai_Kerja)) || String(a.Nama_Lengkap).localeCompare(String(b.Nama_Lengkap)))
    .map((p, i) => ({ No: i + 1, NRP_NRK: p.NRP_NRK, Nama_Lengkap: p.Nama_Lengkap, Jenis_Kelamin: p.Jenis_Kelamin, NIK: p.NIK, Unit: unitName(p.Unit_ID), Jabatan: jabName(p.Jabatan_ID),
      Status_Kepegawaian: p.Status_Kepegawaian, Tanggal_Mulai_Kerja: thn(p.Tanggal_Mulai_Kerja), Masa_Kerja: masaKerja(p.Tanggal_Mulai_Kerja, periode).teks, Jenjang_JP: p.Jenjang_JP,
      Tempat_Lahir: p.Tempat_Lahir, Tanggal_Lahir: p.Tanggal_Lahir, Usia: usia(p.Tanggal_Lahir, periode), Alamat: p.Alamat || '', Telepon: p.Telepon || '', ...jadwalFields(p, periode) }));
}
const REKAP_KOLOM = ['No', 'Unit Kerja & Nama', 'NRP / NRK', 'NIK', 'Jabatan', 'Tahun Masuk Kerja', 'Masa Kerja', 'Usia', 'Pendidikan', 'Tempat Tanggal Lahir', 'Alamat Tempat Tinggal', 'Telepon'];
const ttl = (r) => [r.Tempat_Lahir, r.Tanggal_Lahir ? fmtDate(r.Tanggal_Lahir) : ''].filter(Boolean).join(', ');
const nikTampil = (nik, full) => full || isMasked(nik) ? nik : maskNik(nik);
const mkAngka = (t) => String(t || '').replace(/\s*Thn.*$/, '');
/** Isi satu baris rekap (urutan = REKAP_KOLOM). */
const rekapSel = (r, no, full) => [no, r.Nama_Lengkap, nrpOnly(r.NRP_NRK), nikTampil(r.NIK, full), r.Jabatan, thn(r.Tanggal_Mulai_Kerja), mkAngka(r.Masa_Kerja), r.Usia ?? '', r.Jenjang_JP || '', ttl(r), r.Alamat || '', r.Telepon || ''];
/** Kelompokkan per unit: [{unit, rows:[[sel...]]}] dengan nomor mulai 1 di tiap unit. */
function rekapGrup(rows, full) {
  const out = []; rows.forEach(r => { let g = out[out.length - 1]; if (!g || g.unit !== r.Unit) { g = { unit: r.Unit, rows: [] }; out.push(g); } g.rows.push(rekapSel(r, g.rows.length + 1, full)); });
  return out;
}
function jadwalFields(p, per) {
  const b = berkala(p, per), k = pangkat(p, per), g = golongan(p, per);
  return { Hak: !b.na, TMT_Tetap: p.TMT_Tetap || '', TMT_Dasar: b.na ? '' : dasarJadwal(p), Pangkat_Golongan: g.kini, Golongan_Awal: g.awal, Golongan_Berikutnya: g.berikutnya, Jenjang: jenjangOf(p.Jenjang_JP) || p.Jenjang_JP || '', Berkala_Ke: b.ke, Berkala_Terakhir: b.terakhir, Berkala_Berikutnya: b.berikutnya, Pangkat_Ke: k.ke, Pangkat_Terakhir: k.terakhir, Pangkat_Berikutnya: k.berikutnya };
}
/** NRP saja untuk laporan: buang awalan kode unit (mis. "SMP-2006-0001" → "2006-0001"). */
const nrpOnly = (v) => String(v || '').trim().replace(/^[A-Za-z][A-Za-z0-9]*[\s.\/_-]+(?=\d)/, '') || '-';
const nextOf = (r) => !r.Hak ? '9999' : [r.Berkala_Berikutnya, r.Pangkat_Berikutnya].filter(Boolean).sort()[0] || '9999';
// ════════════ Kop surat: Cara 1 (gambar header utuh) / Cara 2 (logo + teks manual) ════════════
function ensureKopImg(force) {
  if ((S.kopImg && !force) || S._kopLoading || !S.token) return;
  S._kopLoading = true;
  call('getKopGambar', S.token).then(r => { S.kopImg = r.data || {}; if (['laporan', 'master'].includes(S.route.page)) rerender(); })
    .catch(() => { S.kopImg = {}; }).finally(() => { S._kopLoading = false; });
}
/** Pratinjau kop sama persis dengan yang dicetak di PDF. */
function kopPreviewHtml(mode) {
  ensureKopImg();
  const K = S.kopImg || {}, m = mode || setting('Kop_Mode') || 'logo';
  if (m === 'header' && K.header) return `<div class="kop-hdr"><img src="${K.header}" alt="Header surat"></div>`;
  if (m === 'header' && setting('Kop_Header_File_ID') && !S.kopImg) return '<div class="kop-hdr"><div class="sk" style="height:90px"></div></div>';
  const logo = K.logo ? `<img class="lg-img" src="${K.logo}" alt="Logo">` : '<div class="lg">YMPBS</div>';
  const baris = [String(setting('Nama_Yayasan')).toUpperCase(), setting('Sub_Judul_Kop'), setting('Alamat_Kop'), setting('Kontak_Kop')].filter(x => String(x || '').trim());
  return `<div class="kop kop2">${logo}<div class="t">${baris.map(x => `<div>${esc(x)}</div>`).join('')}</div></div>`;
}
/** Judul laporan 3 baris di tengah — sama dengan PDF (judulLap_ di Kode.gs). */
const tglPanjang = (iso) => { const m = String(iso || '').match(/^(\d{4})-(\d{2})-(\d{2})/); return m ? `${m[3]} ${BULAN_PANJANG[+m[2] - 1].toUpperCase()} ${m[1]}` : ''; };
function lapJudulHtml(judul, unit, periode) {
  const b2 = (unit && unit !== 'ALL' ? 'UNIT ' + unitName(unit) + '  ' : '') + setting('Nama_Yayasan');
  return `<div class="lap-judul"><div>${esc(String(judul).toUpperCase())}</div><div>${esc(String(b2).toUpperCase())}</div><div><u>${esc(String(periode).toUpperCase())}</u></div></div>`;
}
const theadLap = (kolom) => `<thead><tr>${kolom.map(k => `<th>${esc(k)}</th>`).join('')}</tr><tr class="nr">${kolom.map((k, i) => `<th>${i + 1}</th>`).join('')}</tr></thead>`;
function kopSettingsHtml() {
  const st = S.data.settings, m = st.Kop_Mode === 'header' ? 'header' : 'logo', K = S.kopImg || {};
  const f = (k, l, h) => `<div class="field"><label for="st_${k}">${l}</label><input id="st_${k}" class="input" data-st="${k}" value="${esc(st[k] || '')}">${h ? `<div class="hint">${h}</div>` : ''}</div>`;
  const upBtn = (jenis, label, ada) => `<div class="row mt-sm"><label class="btn btn-sm ${jenis === 'header' ? 'btn-primary' : 'btn-outline'}" for="kopFile_${jenis}"><i class="bi bi-upload"></i> ${ada ? 'Ganti' : 'Unggah'} ${label}</label>
      <input type="file" id="kopFile_${jenis}" accept="image/png,image/jpeg,image/webp" hidden data-kopfile="${jenis}">
      ${ada ? `<button class="btn btn-sm btn-ghost" data-act="kop-hapus" data-j="${jenis}"><i class="bi bi-trash"></i> Hapus</button>` : ''}</div>`;
  return `<div class="card card-pad mb-md"><div class="h3 mb-sm">Kop surat & laporan</div>
    <p class="caption muted mb-md">Kop dipakai di semua laporan PDF, rekap, dan surat keterangan. Klik salah satu kartu untuk memilih cara yang dipakai.</p>
    <div class="kop-mode" role="radiogroup" aria-label="Cara membuat kop surat">
      <div class="kop-opt ${m === 'header' ? 'on' : ''}">
        <label class="kop-pick"><input type="radio" name="kopMode" value="header" ${m === 'header' ? 'checked' : ''}><span class="no">1</span><span><b>Cara 1 — Header surat (gambar utuh)</b><span class="caption muted">Unggah gambar kop surat yang sudah jadi (logo, nama, alamat sudah ada di dalam gambar). Gambar dipasang <b>selebar kertas</b> di bagian paling atas surat & laporan.</span></span>${m === 'header' ? '<span class="badge b-ok kop-on">Dipakai</span>' : ''}</label>
        <div class="kop-up-prev header">${K.header ? `<img src="${K.header}" alt="Header surat">` : '<div class="caption muted"><i class="bi bi-image"></i> Belum ada gambar header surat</div>'}</div>
        ${upBtn('header', 'header surat', K.header)}
        <div class="hint">PNG/JPG/WEBP maks. 2 MB. Bentuk <b>melebar</b> (mis. 2480 × 400 px), latar putih. Mengunggah header otomatis mengaktifkan Cara 1.</div>
      </div>
      <div class="kop-opt ${m === 'logo' ? 'on' : ''}">
        <label class="kop-pick"><input type="radio" name="kopMode" value="logo" ${m === 'logo' ? 'checked' : ''}><span class="no">2</span><span><b>Cara 2 — Logo + teks diisi manual</b><span class="caption muted">Unggah logonya saja (kecil, di kiri kop). Nama, sub-judul, alamat & kontak diketik di bawah.</span></span>${m === 'logo' ? '<span class="badge b-ok kop-on">Dipakai</span>' : ''}</label>
        <div class="row" style="align-items:flex-start;gap:14px;flex-wrap:nowrap"><div class="kop-up-prev logo">${K.logo ? `<img src="${K.logo}" alt="Logo">` : '<div class="caption muted" style="text-align:center"><i class="bi bi-image"></i><br>Belum ada logo</div>'}</div>
          <div class="grow">${upBtn('logo', 'logo', K.logo)}<div class="hint">Sebaiknya persegi (mis. 512 × 512 px), latar transparan.</div></div></div>
        <div class="mt-md">${f('Nama_Yayasan', 'Nama yayasan / instansi')}${f('Sub_Judul_Kop', 'Sub-judul kop (opsional)', 'Kosongkan agar kop 3 baris: nama, alamat, telepon.')}${f('Alamat_Kop', 'Alamat')}${f('Kontak_Kop', 'Kontak (telepon • email)')}
          <div class="row" style="justify-content:flex-end"><button class="btn btn-sm btn-primary" data-act="st-save"><i class="bi bi-floppy"></i> Simpan teks kop</button></div></div>
      </div>
    </div>
    <div class="lbl mt-md">Pratinjau kop yang dipakai saat ini (${m === 'header' ? 'Cara 1 — header surat' : 'Cara 2 — logo + teks'})</div>
    <div class="kop-preview paper">${kopPreviewHtml(m)}<div class="caption" style="text-align:center;color:#888;margin:6px 0 4px">— isi surat / laporan —</div></div>
    ${m === 'header' && !K.header ? '<div class="banner gold mt-sm"><div class="b-ico"><i class="bi bi-info-circle"></i></div><div class="caption">Header surat belum diunggah — sementara PDF memakai kop Cara 2 (logo + teks).</div></div>' : ''}
  </div>`;
}
/** Baca ukuran gambar untuk mencegah salah unggah (header melebar vs logo persegi). */
function imgSize(uri) { return new Promise(res => { const im = new Image(); im.onload = () => res({ w: im.naturalWidth, h: im.naturalHeight }); im.onerror = () => res({ w: 0, h: 0 }); im.src = uri; }); }
function uploadKopFile(jenis, file) {
  if (!file) return;
  if (!['image/png', 'image/jpeg', 'image/webp'].includes(file.type)) return toast('Format gambar harus PNG, JPG, atau WEBP.', 'warn');
  if (file.size > 2 * 1024 * 1024) return toast('Ukuran gambar maksimal 2 MB.', 'warn');
  const reader = new FileReader();
  reader.onload = async () => {
    const uri = reader.result, sz = await imgSize(uri), rasio = sz.h ? sz.w / sz.h : 1;
    if (jenis === 'logo' && rasio >= 2.5) {
      const ok = await confirmDialog({ title: 'Ini tampaknya header surat', message: `Gambar berukuran ${sz.w} × ${sz.h} px (melebar). Bila ini kop surat utuh, sebaiknya dipakai sebagai <b>header surat (Cara 1)</b> agar terpasang selebar kertas — bukan sebagai logo kecil.`, okLabel: 'Pakai sebagai header (Cara 1)', cancelLabel: 'Tetap jadikan logo' });
      if (ok) jenis = 'header';
    } else if (jenis === 'header' && rasio < 1.6) {
      const ok = await confirmDialog({ title: 'Gambar hampir persegi', message: `Gambar berukuran ${sz.w} × ${sz.h} px. Header surat biasanya melebar (mis. 2480 × 400 px). Tetap pakai gambar ini sebagai header surat selebar kertas?`, okLabel: 'Ya, pakai sebagai header' });
      if (!ok) return;
    }
    const prev = Object.assign({}, S.kopImg || {}), prevSet = clone(S.data.settings);
    S.kopImg = Object.assign({}, S.kopImg || {}, { [jenis]: uri });   // tampil seketika (optimistic)
    if (jenis === 'header') S.data.settings.Kop_Mode = 'header';
    RENDER.master($('#page-master'));
    toast('Mengunggah ' + (jenis === 'header' ? 'header surat' : 'logo') + '…', 'info');
    call('uploadKop', S.token, { jenis, mime: file.type, base64: String(uri).split(',')[1], nama: file.name })
      .then(r => { S.data.settings = r.data.settings; if (r.data.uri) S.kopImg[jenis] = r.data.uri; toast(r.message, 'ok'); rerender(); })
      .catch(e => { S.kopImg = prev; S.data.settings = prevSet; toast(e.message, 'err'); rerender(); });
  };
  reader.readAsDataURL(file);
}

// ════════════ Jenis laporan (5 rekap) ════════════
const LAP_JENIS = [['rekap', 'Rekap data pegawai'], ['mk20', 'Rekap masa kerja 20 tahun'], ['bk', 'Rekap kenaikan berkala'], ['kp', 'Rekap kenaikan pangkat/gol'], ['pensiun', 'Rekap data pegawai pensiun']];
const lapJenisSelect = (Lp) => `<div class="field"><label for="lpJenis"><i class="bi bi-journal-text"></i> Jenis laporan</label><select id="lpJenis" class="select input">${LAP_JENIS.map(j => `<option value="${j[0]}" ${Lp.jenis === j[0] ? 'selected' : ''}>${j[1]}</option>`).join('')}</select></div>`;
function lapUnitOpts(Lp) {
  const o = (isSA() || role() === ROLE.PEMBINA) ? [{ ID_Unit: 'ALL', Nama_Unit: `Semua unit (${activeUnits().length} unit)` }].concat(activeUnits()) : activeUnits().filter(u => myUnits().includes(u.ID_Unit));
  if (!o.some(u => u.ID_Unit === Lp.unit)) Lp.unit = o[0] ? o[0].ID_Unit : 'ALL';
  return o;
}
/** Rentang tanggal laporan: satu bulan atau satu tahun penuh. */
function lapRange(Lp) {
  const y = Number(Lp.tahun), m = Number(Lp.bulan), pad = (n) => String(n).padStart(2, '0');
  if (Lp.lingkup === 'tahun') return { start: `${y}-01-01`, end: `${y}-12-31`, label: `TAHUN ${y}`, judul: `Tahun ${y}`, file: `${y}` };
  const last = new Date(y, m, 0).getDate();
  return { start: `${y}-${pad(m)}-01`, end: `${y}-${pad(m)}-${pad(last)}`, label: `BULAN ${BULAN_PANJANG[m - 1].toUpperCase()} ${y}`, judul: `Bulan ${BULAN_PANJANG[m - 1]} ${y}`, file: `${y}-${pad(m)}` };
}
/** Data laporan peristiwa (masa kerja 20 th, berkala, kenaikan pangkat, pensiun) dalam rentang. */
function lapEvent(Lp) {
  const rg = lapRange(Lp), inR = (t) => t && t >= rg.start && t <= rg.end, before = addDays(rg.start, -1);
  const order = S.data.units.map(u => u.ID_Unit);
  const base = S.data.pegawai.filter(p => (Lp.unit === 'ALL' || p.Unit_ID === Lp.unit) && (Lp.jenis === 'pensiun' || p.Status_Aktif === 'Aktif'));
  const uj = (p) => [unitName(p.Unit_ID), jabName(p.Jabatan_ID)];
  let kolom = [], rows = [], judul = '', catatan = '';
  if (Lp.jenis === 'mk20') {
    const n = mkTarget(); judul = `REKAPITULASI PEGAWAI GENAP MASA KERJA ${n} TAHUN`;
    catatan = `Masa kerja dihitung dari tahun masuk kerja. Pegawai aktif yang genap ${n} tahun mengabdi pada rentang laporan.`;
    kolom = ['No', 'NRP', 'Nama Lengkap', 'Unit', 'Jabatan', 'Status', 'Tahun Masuk Kerja', `Tahun Genap ${n} Th`, 'Guru/Karyawan'];
    base.forEach(p => { const t = p.Tanggal_Mulai_Kerja; if (!/^\d{4}-\d{2}-\d{2}$/.test(t || '')) return; const g = addYears(t, n); if (inR(g)) rows.push({ p, tgl: g, c: [nrpOnly(p.NRP_NRK), p.Nama_Lengkap, ...uj(p), p.Status_Kepegawaian, thn(t), thn(g), kategori(p)] }); });
  } else if (Lp.jenis === 'bk') {
    judul = 'REKAPITULASI KENAIKAN MASA KERJA BERKALA';
    catatan = `Kenaikan gaji berkala setiap ${intBerkala()} tahun dari TMT pengangkatan tetap (atau 1 Januari tahun masuk kerja) dan TIDAK mengubah pangkat/golongan. Hanya Guru Tetap (GT) & Karyawan Tetap (KT).`;
    kolom = ['No', 'NRP', 'Nama Lengkap', 'Unit', 'Jabatan', 'Status', 'Tahun Masuk Kerja', 'Golongan (tetap)', 'Berkala ke-', 'Tanggal Berkala', 'Keterangan'];
    base.forEach(p => { if (!hakBerkala(p.Status_Kepegawaian)) return; const b = berkala(p, before); if (!inR(b.berikutnya)) return; const gL = golongan(p, addDays(b.berikutnya, -1)).kini || '-', gB = golongan(p, b.berikutnya).kini || '-';
      rows.push({ p, tgl: b.berikutnya, c: [nrpOnly(p.NRP_NRK), p.Nama_Lengkap, ...uj(p), p.Status_Kepegawaian, thn(p.Tanggal_Mulai_Kerja), gL, String(b.ke + 1), fmtDate(b.berikutnya), gB !== gL ? `Bersamaan kenaikan pangkat (${gL} → ${gB})` : 'Golongan tidak berubah'] }); });
  } else if (Lp.jenis === 'kp') {
    judul = 'REKAPITULASI KENAIKAN PANGKAT / GOLONGAN';
    catatan = `Kenaikan pangkat/golongan setiap ${intPangkat()} tahun dari TMT pengangkatan tetap (atau 1 Januari tahun masuk kerja); golongan naik satu tingkat setiap kenaikan, dimulai dari golongan awal sesuai pendidikan (SMP I/a, SMA II/a, S1 III/a, S2 IV/a). Hanya Guru Tetap (GT) & Karyawan Tetap (KT).`;
    kolom = ['No', 'NRP', 'Nama Lengkap', 'Unit', 'Jabatan', 'Status', 'Tahun Masuk Kerja', 'KP ke-', 'Gol Lama', 'Gol Baru', 'Tanggal KP'];
    base.forEach(p => { if (!hakBerkala(p.Status_Kepegawaian)) return; const k = pangkat(p, before); if (!inR(k.berikutnya)) return;
      const lama = golongan(p, addDays(k.berikutnya, -1)).kini || '-', baru = golongan(p, k.berikutnya).kini || '-';
      if (lama === 'IV/e') return;   // golongan tertinggi: tidak ada kenaikan pangkat lagi
      rows.push({ p, tgl: k.berikutnya, c: [nrpOnly(p.NRP_NRK), p.Nama_Lengkap, ...uj(p), p.Status_Kepegawaian, thn(p.Tanggal_Mulai_Kerja), String(k.ke + 1), lama, baru, fmtDate(k.berikutnya)] }); });
  } else if (Lp.jenis === 'pensiun') {
    judul = 'REKAPITULASI PEGAWAI PENSIUN';
    catatan = `Usia pensiun guru ${setting('Usia_Pensiun_Guru') || 60} tahun dan karyawan ${setting('Usia_Pensiun_Karyawan') || 58} tahun; tanggal pensiun = tanggal & bulan lahir. Pegawai yang diperpanjang tercatat sebagai PHL.`;
    kolom = ['No', 'NRP', 'Nama Lengkap', 'Unit', 'Jabatan', 'Guru/Karyawan', 'Tgl Lahir', 'Usia Pensiun', 'Tanggal Pensiun', 'Keterangan'];
    base.forEach(p => { const ps = pensiun(p); if (!inR(ps.tanggal)) return;
      const ket = p.Pensiun_Diperpanjang === 'Ya' ? 'Diperpanjang (PHL)' + (p.Tgl_Perpanjangan ? ' s.d. ' + fmtDate(String(p.Tgl_Perpanjangan).split('|').pop()) : '') : p.Status_Aktif !== 'Aktif' ? 'Sudah diproses (nonaktif)' : ps.tanggal < todayIso() ? 'Sudah usia pensiun — belum diproses' : 'Akan pensiun';
      rows.push({ p, tgl: ps.tanggal, c: [nrpOnly(p.NRP_NRK), p.Nama_Lengkap, ...uj(p), ps.kategori, fmtDate(p.Tanggal_Lahir), ps.batas + ' th', fmtDate(ps.tanggal), ket] }); });
  }
  rows.sort((a, b) => a.tgl.localeCompare(b.tgl) || (order.indexOf(a.p.Unit_ID) - order.indexOf(b.p.Unit_ID)) || String(a.p.Nama_Lengkap).localeCompare(String(b.p.Nama_Lengkap)));
  const guru = rows.filter(r => kategori(r.p) === 'Guru').length, perUnit = {};
  rows.forEach(r => { const u = unitName(r.p.Unit_ID); perUnit[u] = (perUnit[u] || 0) + 1; });
  return { rg, judul, catatan, kolom, rows, ringkasan: { total: rows.length, guru, karyawan: rows.length - guru, perUnit } };
}
function renderLapEvent(sec) {
  const Lp = S.lap, unitOpts = lapUnitOpts(Lp), E = lapEvent(Lp), nowY = new Date().getFullYear();
  const unitLabel = Lp.unit === 'ALL' ? 'SELURUH UNIT' : unitName(Lp.unit).toUpperCase();
  const isNow = Lp.lingkup === 'tahun' ? Number(Lp.tahun) === nowY : Number(Lp.tahun) === nowY && Number(Lp.bulan) === new Date().getMonth() + 1;
  sec.innerHTML = `
    <div class="page-head"><div><span class="eyebrow">Laporan Resmi</span><h1 class="h1 mt-sm">Laporan Data Pegawai</h1><p class="lead">${esc(LAP_JENIS.find(j => j[0] === Lp.jenis)[1])} — ${esc(E.rg.judul)}${isNow ? (Lp.lingkup === 'tahun' ? ' (tahun ini)' : ' (bulan ini)') : ''}. Dihitung langsung dari data pegawai.</p></div></div>
    <div class="card card-pad mb-md"><div class="grid c4" style="align-items:end">
      ${lapJenisSelect(Lp)}
      <div class="field"><label for="lpLingkup"><i class="bi bi-calendar-range"></i> Rentang</label><div class="seg" role="radiogroup" id="lpLingkup"><label><input type="radio" name="lpL" value="bulan" ${Lp.lingkup === 'bulan' ? 'checked' : ''}><span>Bulan ini</span></label><label><input type="radio" name="lpL" value="tahun" ${Lp.lingkup === 'tahun' ? 'checked' : ''}><span>Tahun ini</span></label></div></div>
      <div class="field"><label for="lpBulan"><i class="bi bi-calendar3"></i> ${Lp.lingkup === 'tahun' ? 'Tahun' : 'Bulan & tahun'}</label><div class="row" style="flex-wrap:nowrap">${Lp.lingkup === 'bulan' ? `<select id="lpBulan" class="select input">${BULAN_PANJANG.map((b, i) => `<option value="${i + 1}" ${Number(Lp.bulan) === i + 1 ? 'selected' : ''}>${b}</option>`).join('')}</select>` : ''}<select id="lpTahun" class="select input">${Array.from({ length: 16 }, (_, i) => nowY - 5 + i).map(y => `<option ${Number(Lp.tahun) === y ? 'selected' : ''}>${y}</option>`).join('')}</select></div></div>
      <div class="field"><label for="lpUnit"><i class="bi bi-building"></i> Unit kerja</label><select id="lpUnit" class="select input">${optionList(unitOpts, Lp.unit, 'ID_Unit', 'Nama_Unit')}</select></div></div></div>
    <div class="kpis">
      <div class="card kpi"><div class="k-label">Jumlah pegawai</div><div class="k-icon"><i class="bi bi-people"></i></div><div class="k-val">${E.ringkasan.total}<small>orang</small></div><div class="k-foot">${esc(E.rg.judul)}</div></div>
      <div class="card kpi"><div class="k-label">Guru</div><div class="k-icon"><i class="bi bi-mortarboard"></i></div><div class="k-val">${E.ringkasan.guru}</div><div class="k-foot">Termasuk kepala sekolah & wakil</div></div>
      <div class="card kpi"><div class="k-label">Karyawan</div><div class="k-icon"><i class="bi bi-person-gear"></i></div><div class="k-val">${E.ringkasan.karyawan}</div><div class="k-foot">Tenaga kependidikan</div></div>
      <div class="card kpi"><div class="k-label">Unit terbanyak</div><div class="k-icon"><i class="bi bi-building"></i></div><div class="k-val" style="font-size:22px">${esc((Object.entries(E.ringkasan.perUnit).sort((a, b) => b[1] - a[1])[0] || ['-'])[0])}</div><div class="k-foot truncate">${Object.entries(E.ringkasan.perUnit).map(([k, v]) => esc(k) + ' ' + v).join(' • ') || 'Tidak ada data'}</div></div>
    </div>
    <div class="report-grid">
      <div><div class="row between mb-md"><div class="row"><i class="bi bi-shield-check"></i><b>Pratinjau lembar kerja resmi</b><span class="badge b-info">A4 ${E.kolom.length > 8 ? 'lanskap' : ''}</span></div><span class="caption muted">${E.rows.length} pegawai</span></div>
        <div class="paper-wrap"><div class="paper ${E.kolom.length > 8 ? 'land' : ''}" id="paper">
          ${kopPreviewHtml()}
          ${lapJudulHtml(E.judul, Lp.unit, E.rg.label)}
          <div class="lap-cat">${esc(E.catatan)}</div>
          <div style="display:flex;gap:16px;justify-content:center;margin-top:8px;flex-wrap:wrap"><span>Total <b>${E.ringkasan.total}</b></span><span>Guru <b>${E.ringkasan.guru}</b></span><span>Karyawan <b>${E.ringkasan.karyawan}</b></span></div>
          ${E.rows.length ? `<table>${theadLap(E.kolom)}<tbody>${E.rows.slice(0, S.lap._printAll ? Infinity : 80).map((r, i) => `<tr><td>${i + 1}</td>${r.c.map(c => `<td>${esc(c)}</td>`).join('')}</tr>`).join('')}</tbody></table>
            ${E.rows.length > 80 && !S.lap._printAll ? `<p style="text-align:center;color:#666">… ${E.rows.length - 80} baris lainnya tercantum pada PDF/Excel.</p>` : ''}` : `<p style="text-align:center;color:#666;margin:28px 0">Tidak ada pegawai pada ${esc(E.rg.judul.toLowerCase())}.</p>`}
          <div class="sign"><div>${esc(setting('Kota_TTD'))}, ${fmtDate(todayIso(), true)}<br>${esc(setting('Jabatan_TTD'))}<br><br><br><b><u>${esc(setting('Nama_TTD'))}</u></b><br>NRP. ${esc(setting('NRP_TTD'))}</div></div>
        </div></div></div>
      <div class="stack">
        <div class="card card-pad"><div class="row mb-md"><span class="k-icon red" style="position:static;width:36px;height:36px;border-radius:10px;display:grid;place-items:center;background:var(--bad-bg);color:var(--bad-tx)"><i class="bi bi-file-earmark-pdf"></i></span><div><b>Dokumen resmi (PDF)</b><div class="caption muted">Ber-kop yayasan & tanda tangan, diarsipkan di Drive</div></div></div>
          <button class="btn btn-primary btn-block" data-act="lap-pdf" ${E.rows.length ? '' : 'disabled'}><i class="bi bi-download"></i> Unduh PDF</button></div>
        <div class="card card-pad"><div class="row mb-md"><span class="k-icon" style="position:static;width:36px;height:36px;border-radius:10px;display:grid;place-items:center;background:var(--primary-soft);color:var(--primary)"><i class="bi bi-file-earmark-spreadsheet"></i></span><div><b>Spreadsheet (.xlsx)</b><div class="caption muted">Untuk olah data lanjutan</div></div></div>
          <button class="btn btn-outline btn-block" data-act="lap-xlsx" ${E.rows.length ? '' : 'disabled'}><i class="bi bi-download"></i> Unduh Excel</button></div>
        <div class="card card-pad"><div class="row mb-md"><span class="k-icon" style="position:static;width:36px;height:36px;border-radius:10px;display:grid;place-items:center;background:var(--sun-soft);color:var(--sun-text)"><i class="bi bi-printer"></i></span><div><b>Cetak / Print</b><div class="caption muted">Langsung ke printer atau "Simpan sebagai PDF"</div></div></div>
          <button class="btn btn-outline btn-block" data-act="lap-print" ${E.rows.length ? '' : 'disabled'}><i class="bi bi-printer"></i> Cetak laporan</button></div>
        <div class="card card-pad"><b>Pintasan</b><div class="chips mt-sm">${[['bulan', 'Bulan ini'], ['tahun', 'Tahun ini'], ['bulanDepan', 'Bulan depan'], ['tahunDepan', 'Tahun depan']].map(x => `<button class="chip" data-act="lap-quick" data-k="${x[0]}">${x[1]}</button>`).join('')}</div></div>
        <div class="banner gold"><div class="b-ico"><i class="bi bi-shield-lock"></i></div><div class="caption"><b>Kepatuhan UU PDP:</b> setiap ekspor tercatat di log audit.</div></div>
      </div></div>`;
  $('#lpJenis').onchange = (e) => { Lp.jenis = e.target.value; RENDER.laporan(sec); };
  $$('#lpLingkup input').forEach(r => r.onchange = () => { Lp.lingkup = r.value; RENDER.laporan(sec); });
  if ($('#lpBulan')) $('#lpBulan').onchange = (e) => { Lp.bulan = +e.target.value; RENDER.laporan(sec); };
  $('#lpTahun').onchange = (e) => { Lp.tahun = +e.target.value; RENDER.laporan(sec); };
  $('#lpUnit').onchange = (e) => { Lp.unit = e.target.value; RENDER.laporan(sec); };
}
function lapFileName(E) { const Lp = S.lap; return `${LAP_JENIS.find(j => j[0] === Lp.jenis)[1].replace(/[^\w]+/g, '_')}_${Lp.unit === 'ALL' ? 'SemuaUnit' : unitName(Lp.unit).replace(/\W+/g, '')}_${E.rg.file}`; }
/** Cetak laporan: lembar resmi berisi SEMUA baris (pratinjau di layar dibatasi) lewat dialog cetak browser. */
function printLaporan() {
  const sec = $('#page-laporan'), Lp = S.lap;
  Lp._printAll = true; RENDER.laporan(sec);
  const paper = $('#paper'); const html = paper ? paper.outerHTML : ''; const land = paper && (paper.classList.contains('land') || Lp.jenis === 'rekap');
  Lp._printAll = false; RENDER.laporan(sec);
  if (!html) return toast('Lembar laporan belum siap.', 'warn');
  let area = $('#printArea'); if (!area) { area = document.createElement('div'); area.id = 'printArea'; document.body.appendChild(area); }
  area.innerHTML = html.replace('id="paper"', 'id="paperPrint"');
  let pg = $('#printPage'); if (!pg) { pg = document.createElement('style'); pg.id = 'printPage'; document.head.appendChild(pg); }
  pg.textContent = `@page { size: A4 ${land ? 'landscape' : 'portrait'}; margin: 12mm 10mm; }`;
  document.body.classList.add('print-lap');
  const done = () => { document.body.classList.remove('print-lap'); area.innerHTML = ''; window.removeEventListener('afterprint', done); };
  window.addEventListener('afterprint', done);
  const imgs = $$('#printArea img');
  Promise.all(imgs.map(i => i.complete ? 1 : new Promise(r => { i.onload = i.onerror = r; }))).then(() => {
    setTimeout(() => window.print(), 60);   // area cetak tersembunyi di layar; dibersihkan saat afterprint
  });
  call('logEkspor', S.token, 'CETAK_' + String(Lp.jenis).toUpperCase(), { Unit: Lp.unit, Jenis: Lp.jenis }).catch(() => { });
}
async function exportLapPdf(btn) {
  const Lp = S.lap, E = lapEvent(Lp);
  btnBusy(btn, true, 'Menyiapkan PDF…');
  try {
    const r = await call('eksporLaporanPdf', S.token, { jenis: Lp.jenis, unit: Lp.unit, judul: E.judul, unitNama: Lp.unit === 'ALL' ? '' : unitName(Lp.unit), periode: E.rg.label, subjudul: (Lp.unit === 'ALL' ? 'SELURUH UNIT' : unitName(Lp.unit).toUpperCase()) + ' — ' + E.rg.label,
      catatan: E.catatan, kolom: E.kolom, baris: E.rows.map((x, i) => [String(i + 1)].concat(x.c.map(String))), ringkasan: { total: E.ringkasan.total, guru: E.ringkasan.guru, karyawan: E.ringkasan.karyawan }, nama: lapFileName(E) });
    downloadBase64(r.data.base64, 'application/pdf', r.data.nama);
    toast('PDF laporan diunduh & diarsipkan di Drive.', 'ok', r.data.url ? { label: 'Buka di Drive', href: r.data.url } : null);
  } catch (e) { toast(e.message, 'err'); }
  finally { btnBusy($('[data-act="lap-pdf"]'), false); }
}
function exportLapXlsx() {
  if (!window.XLSX) { toast('Pustaka Excel belum termuat. Periksa koneksi lalu coba lagi.', 'err'); return; }
  const Lp = S.lap, E = lapEvent(Lp);
  const data = E.rows.map((x, i) => { const o = { No: i + 1 }; E.kolom.slice(1).forEach((k, j) => o[k] = x.c[j]); return o; });
  const wb = XLSX.utils.book_new(), ws = sheetFromJson(data);
  ws['!cols'] = E.kolom.map((k, i) => ({ wch: i === 0 ? 5 : k.includes('Nama') ? 30 : k === 'Keterangan' ? 34 : 16 }));
  XLSX.utils.book_append_sheet(wb, ws, E.rg.file);
  XLSX.writeFile(wb, lapFileName(E) + '.xlsx');
  call('logEkspor', S.token, 'EXCEL_' + Lp.jenis.toUpperCase(), { Rentang: E.rg.judul, Unit: Lp.unit, Baris: E.rows.length }).catch(() => { });
}
RENDER.laporan = (sec) => {
  const Lp = S.lap;
  if (Lp.jenis !== 'rekap') return renderLapEvent(sec);
  if (!Lp.periode) { const d = new Date(); Lp.periode = isoDate(new Date(d.getFullYear(), d.getMonth() + 1, 1)); }
  const unitOpts = (isSA() || role() === ROLE.PEMBINA) ? [{ ID_Unit: 'ALL', Nama_Unit: `Semua unit (${activeUnits().length} unit)` }].concat(activeUnits()) : activeUnits().filter(u => myUnits().includes(u.ID_Unit));
  if (!unitOpts.some(u => u.ID_Unit === Lp.unit)) Lp.unit = unitOpts[0] ? unitOpts[0].ID_Unit : 'ALL';
  const rows = rekapRows(Lp.periode, Lp.unit), L = rows.filter(r => r.Jenis_Kelamin === 'L').length;
  const byStatus = {}; rows.forEach(r => byStatus[r.Status_Kepegawaian] = (byStatus[r.Status_Kepegawaian] || 0) + 1);
  const snaps = S.data.snapshots.slice().sort((a, b) => String(b.Dibuat).localeCompare(String(a.Dibuat)));
  const match = snaps.find(s => s.Periode === Lp.periode && s.Unit_ID === Lp.unit);
  const fullNik = isSA() && Lp.tampilNik;
  sec.innerHTML = `
    <div class="page-head"><div><span class="eyebrow">Laporan Resmi</span><h1 class="h1 mt-sm">Laporan Data Pegawai</h1><p class="lead">Pratinjau langsung dihitung di perangkat Anda. Snapshot menyimpan rekap per periode secara permanen sebagai dasar PDF resmi ber-kop dan grafik tren.</p></div></div>
    <div class="card card-pad mb-md"><div class="grid c4" style="align-items:end">
      ${lapJenisSelect(Lp)}
      <div class="field"><label for="lpPer"><i class="bi bi-calendar3"></i> Periode rekap (per tanggal)</label><input id="lpPer" type="date" class="input" value="${esc(Lp.periode)}"></div>
      <div class="field"><label for="lpUnit"><i class="bi bi-building"></i> Unit kerja</label><select id="lpUnit" class="select input">${optionList(unitOpts, Lp.unit, 'ID_Unit', 'Nama_Unit')}</select></div>
      <div class="field"><label>Snapshot periode ini</label><div>${match ? `<span class="badge b-ok"><i class="bi bi-check2"></i> ${fmtDateTime(match.Dibuat)}</span>` : '<span class="badge b-mute">Belum dibuat</span>'}</div>${canSnapshot() ? `<button class="btn btn-primary btn-block mt-sm" data-act="snap-new"><i class="bi bi-camera"></i> ${match ? 'Buat snapshot ulang' : 'Buat snapshot'}</button>` : ''}</div></div></div>
    <div class="report-grid">
      <div><div class="row between mb-md"><div class="row"><i class="bi bi-shield-check"></i><b>Pratinjau lembar kerja resmi</b><span class="badge b-info">A4</span></div><span class="caption muted">${rows.length} pegawai</span></div>
        <div class="paper-wrap"><div class="paper" id="paper">
          ${kopPreviewHtml()}
          ${lapJudulHtml(Lp.jenis === 'berkala' ? 'Jadwal Masa Kerja Berkala dan Kenaikan Pangkat/Golongan' : 'Keadaan Guru dan Karyawan', Lp.unit, 'PER. :  ' + tglPanjang(Lp.periode))}
          <div style="display:flex;gap:16px;justify-content:center;margin-top:10px;flex-wrap:wrap"><span>Total <b>${rows.length}</b></span><span>L <b>${L}</b></span><span>P <b>${rows.length - L}</b></span>${Object.keys(byStatus).map(k => `<span>${esc(k)} <b>${byStatus[k]}</b></span>`).join('')}</div>
          ${Lp.jenis === 'berkala' ? `<div style="text-align:center;color:#444;margin-top:4px">Berkala setiap ${intBerkala()} tahun dan kenaikan pangkat/golongan setiap ${intPangkat()} tahun, dihitung dari TMT pengangkatan tetap. Hanya Guru Tetap & Karyawan Tetap.</div>
          <table>${theadLap(['No', 'NRP', 'Nama', 'Unit / Jabatan', 'Status', 'Tahun Masuk Kerja', 'Masa Kerja', 'Pend.', 'Gol Awal', 'Gol Kini', 'Berkala ke-', 'Berkala Terakhir', 'Berkala Berikutnya', 'KP ke-', 'KP Terakhir', 'KP Berikutnya'])}
          <tbody>${rows.filter(r => r.Hak).sort((a, b) => nextOf(a).localeCompare(nextOf(b))).slice(0, Lp._printAll ? Infinity : 60).map((r, i) => `<tr><td>${i + 1}</td><td>${esc(nrpOnly(r.NRP_NRK))}</td><td>${esc(r.Nama_Lengkap)}</td><td>${esc(r.Unit)}<br><span style="color:#555">${esc(r.Jabatan)}</span></td><td>${esc(r.Status_Kepegawaian)}</td><td>${esc(thnTampil(r.Tanggal_Mulai_Kerja))}</td><td>${esc(r.Masa_Kerja)}</td><td>${esc(r.Jenjang || '-')}</td><td>${esc(r.Golongan_Awal || '-')}</td><td><b>${esc(r.Pangkat_Golongan || '-')}</b></td><td>${r.Berkala_Ke}</td><td>${fmtDate(r.Berkala_Terakhir)}</td><td><b>${fmtDate(r.Berkala_Berikutnya)}</b></td><td>${r.Pangkat_Ke}</td><td>${fmtDate(r.Pangkat_Terakhir)}</td><td><b>${fmtDate(r.Pangkat_Berikutnya)}</b>${r.Golongan_Berikutnya ? '<br>→ ' + esc(r.Golongan_Berikutnya) : ''}</td></tr>`).join('')}</tbody></table>` : `
          <table class="rekap">${theadLap(REKAP_KOLOM)}
          <tbody>${(() => { let sisa = Lp._printAll ? Infinity : 60; return rekapGrup(rows, fullNik).map(g => { if (sisa <= 0) return ''; const isi = g.rows.slice(0, sisa); sisa -= isi.length;
            return `<tr class="grp"><td></td><td colspan="${REKAP_KOLOM.length - 1}"><b>${esc(String(g.unit || '-').toUpperCase())}</b></td></tr>` + isi.map(c => `<tr>${c.map((v, j) => `<td${[0, 2, 5, 6, 7, 8].includes(j) ? ' style="text-align:center"' : ''}>${esc(v)}</td>`).join('')}</tr>`).join(''); }).join(''); })()}</tbody></table>`}
          ${rows.length > 60 && !Lp._printAll ? `<p style="text-align:center;color:#666">… ${rows.length - 60} baris lainnya tercantum pada PDF/Excel.</p>` : ''}
          <div class="sign"><div>${esc(setting('Kota_TTD'))}, ${fmtDate(Lp.periode, true)}<br>${esc(setting('Jabatan_TTD'))}<br><br><br><b><u>${esc(setting('Nama_TTD'))}</u></b><br>NRP. ${esc(setting('NRP_TTD'))}</div></div>
        </div></div></div>
      <div class="stack">
        <div class="card card-pad"><div class="row mb-md"><span class="k-icon red" style="position:static;width:36px;height:36px;border-radius:10px;display:grid;place-items:center;background:var(--bad-bg);color:var(--bad-tx)"><i class="bi bi-file-earmark-pdf"></i></span><div><b>Dokumen resmi (PDF)</b><div class="caption muted">Ber-kop yayasan, dari snapshot</div></div></div>
          ${isSA() ? `<label class="check"><input type="checkbox" id="lpNik" ${Lp.tampilNik ? 'checked' : ''}> Tampilkan NIK lengkap (tercatat di log)</label>` : '<div class="caption muted">NIK ditampilkan tersamar.</div>'}
          <button class="btn btn-primary btn-block mt-md" data-act="pdf" ${!canSnapshot() && !match ? 'disabled title="Belum ada snapshot untuk periode ini"' : ''}><i class="bi bi-download"></i> ${match ? 'Unduh PDF' : 'Buat snapshot & unduh PDF'}</button></div>
        <div class="card card-pad"><div class="row mb-md"><span class="k-icon" style="position:static;width:36px;height:36px;border-radius:10px;display:grid;place-items:center;background:var(--primary-soft);color:var(--primary)"><i class="bi bi-file-earmark-spreadsheet"></i></span><div><b>Spreadsheet (.xlsx)</b><div class="caption muted">Untuk olah data lanjutan</div></div></div>
          <label class="check"><input type="checkbox" id="lpPerUnit" ${Lp.perUnit ? 'checked' : ''}> Pisahkan tab per unit kerja</label>
          <button class="btn btn-outline btn-block mt-md" data-act="xlsx"><i class="bi bi-download"></i> Unduh Excel</button></div>
        <div class="card card-pad"><div class="row mb-md"><span class="k-icon" style="position:static;width:36px;height:36px;border-radius:10px;display:grid;place-items:center;background:var(--sun-soft);color:var(--sun-text)"><i class="bi bi-printer"></i></span><div><b>Cetak / Print</b><div class="caption muted">Langsung ke printer atau "Simpan sebagai PDF"</div></div></div>
          <button class="btn btn-outline btn-block" data-act="lap-print"><i class="bi bi-printer"></i> Cetak laporan</button></div>
        <div class="card"><div class="card-head"><b>Riwayat snapshot</b><span class="caption muted">${snaps.length}</span></div>
          <div style="max-height:320px;overflow:auto">${snaps.length ? snaps.slice(0, 30).map(s => `<button class="palette-item" data-act="snap-pick" data-per="${esc(s.Periode)}" data-unit="${esc(s.Unit_ID)}"><i class="bi bi-camera"></i><div class="grow"><div><b>${fmtDate(s.Periode, true)}</b> • ${esc(s.Unit_ID === 'ALL' ? 'Semua unit' : unitName(s.Unit_ID))}</div><div class="caption muted">${esc(s.Total)} pegawai • ${esc(s.Dibuat_Oleh)}</div></div></button>`).join('') : emptyState('bi-camera', 'Belum ada snapshot')}</div></div>
        <div class="banner gold"><div class="b-ico"><i class="bi bi-shield-lock"></i></div><div class="caption"><b>Kepatuhan UU PDP:</b> setiap ekspor tercatat di log audit. Ekspor data pribadi lengkap hanya untuk Super Admin.</div></div>
      </div></div>`;
  $('#lpJenis').onchange = (e) => { Lp.jenis = e.target.value; RENDER.laporan(sec); };
  $('#lpPer').onchange = (e) => { Lp.periode = e.target.value || Lp.periode; RENDER.laporan(sec); };
  $('#lpUnit').onchange = (e) => { Lp.unit = e.target.value; RENDER.laporan(sec); };
  if ($('#lpNik')) $('#lpNik').onchange = (e) => { Lp.tampilNik = e.target.checked; RENDER.laporan(sec); };
  $('#lpPerUnit').onchange = (e) => { Lp.perUnit = e.target.checked; };
};
function createSnapshot() {
  const Lp = S.lap, rows = rekapRows(Lp.periode, Lp.unit), tmpId = uid('SN');
  const tmp = { ID_Snapshot: tmpId, Periode: Lp.periode, Unit_ID: Lp.unit, Total: rows.length, Ringkasan: '{}', Dibuat_Oleh: S.data.user.email, Dibuat: new Date().toISOString().slice(0, 19).replace('T', ' '), _pending: true };
  return optimistic({
    keys: ['snapshots'], apply: () => S.data.snapshots.push(tmp), okMsg: `Snapshot per ${fmtDate(Lp.periode, true)} dibuat (${rows.length} pegawai).`,
    request: () => call('buatSnapshot', S.token, Lp.periode, Lp.unit),
    success: (r) => { S.data.snapshots = S.data.snapshots.map(s => s.ID_Snapshot === tmpId ? r.data : s); }
  });
}
async function exportPdf(btn) {
  const Lp = S.lap;
  let snap = S.data.snapshots.slice().sort((a, b) => String(b.Dibuat).localeCompare(String(a.Dibuat))).find(s => s.Periode === Lp.periode && s.Unit_ID === Lp.unit && !s._pending);
  btnBusy(btn, true, 'Menyiapkan PDF…');
  try {
    if (!snap) { const r = await createSnapshot(); snap = r.data; }
    const r = await call('eksporPdf', S.token, snap.ID_Snapshot, { jenis: Lp.jenis, tampilNik: Lp.tampilNik, nikLengkap: isSA() && Lp.tampilNik });
    downloadBase64(r.data.base64, 'application/pdf', r.data.nama);
    toast('PDF rekap diunduh & diarsipkan di Drive.', 'ok', r.data.url ? { label: 'Buka di Drive', href: r.data.url } : null);
  } catch (e) { toast(e.message, 'err'); }
  finally { btnBusy($('[data-act="pdf"]'), false); }
}
function exportXlsx(rows, name, perUnit, fullNik) {
  if (!window.XLSX) { toast('Pustaka Excel belum termuat. Periksa koneksi lalu coba lagi.', 'err'); return false; }
  const shape = (list) => list.map((r, i) => ({ 'No': i + 1, 'NRP': nrpOnly(r.NRP_NRK), 'Nama Lengkap': r.Nama_Lengkap, 'L/P': r.Jenis_Kelamin, 'NIK': fullNik && !isMasked(r.NIK) ? r.NIK : (isMasked(r.NIK) ? r.NIK : maskNik(r.NIK)),
    'Unit Kerja': r.Unit, 'Jabatan': r.Jabatan, 'Status': r.Status_Kepegawaian, 'Tahun Masuk Kerja': thn(r.Tanggal_Mulai_Kerja), 'Masa Kerja': r.Masa_Kerja, 'Jenjang/JP': r.Jenjang_JP,
    'Tempat Lahir': r.Tempat_Lahir, 'Tgl Lahir': r.Tanggal_Lahir, 'Usia': r.Usia, 'Golongan': r.Pangkat_Golongan, 'Gol Awal': r.Golongan_Awal, 'TMT Tetap': r.TMT_Tetap,
    'Berkala Ke': r.Hak ? r.Berkala_Ke : '-', 'Berkala Terakhir': r.Berkala_Terakhir, 'Berkala Berikutnya': r.Hak ? r.Berkala_Berikutnya : 'Tidak berlaku',
    'KP Ke': r.Hak ? r.Pangkat_Ke : '-', 'KP Terakhir': r.Pangkat_Terakhir, 'KP Berikutnya': r.Hak ? r.Pangkat_Berikutnya : 'Tidak berlaku', 'Gol Berikutnya': r.Golongan_Berikutnya }));
  const wb = XLSX.utils.book_new();
  const add = (list, title) => {
    const aoa = [REKAP_KOLOM.slice()]; rekapGrup(list, fullNik).forEach(g => { aoa.push(['', String(g.unit || '-').toUpperCase()]); g.rows.forEach(c => aoa.push(c)); });
    const ws = XLSX.utils.aoa_to_sheet(aoa); ws['!cols'] = [5, 32, 14, 19, 24, 10, 7, 6, 10, 26, 40, 15].map(w => ({ wch: w }));
    XLSX.utils.book_append_sheet(wb, ws, title.replace(/[\\\/?*\[\]:]/g, '').slice(0, 31));
  };
  add(rows, 'Rekap Semua');
  // Tab khusus jadwal berkala & kenaikan pangkat, urut jatuh tempo terdekat
  const jw = rows.filter(r => r.Hak).sort((a, b) => nextOf(a).localeCompare(nextOf(b))).map((r, i) => ({ 'No': i + 1, 'NRP': nrpOnly(r.NRP_NRK), 'Nama Lengkap': r.Nama_Lengkap, 'Unit Kerja': r.Unit, 'Jabatan': r.Jabatan,
    'Status': r.Status_Kepegawaian, 'Tahun Masuk Kerja': thn(r.Tanggal_Mulai_Kerja), 'Masa Kerja': r.Masa_Kerja, 'Pendidikan': r.Jenjang, 'Gol Awal': r.Golongan_Awal, 'Gol Saat Ini': r.Pangkat_Golongan, 'Berkala Ke': r.Berkala_Ke, 'Berkala Terakhir': r.Berkala_Terakhir, 'Berkala Berikutnya': r.Berkala_Berikutnya,
    'KP Ke': r.Pangkat_Ke, 'KP Terakhir': r.Pangkat_Terakhir, 'KP Berikutnya': r.Pangkat_Berikutnya, 'Gol Berikutnya': r.Golongan_Berikutnya }));
  const wsJ = sheetFromJson(jw); wsJ['!cols'] = [4, 16, 30, 22, 24, 12, 14, 10, 9, 14, 16, 7, 14, 16].map(w => ({ wch: w }));
  XLSX.utils.book_append_sheet(wb, wsJ, 'Jadwal Berkala & KP');
  if (perUnit) Array.from(new Set(rows.map(r => r.Unit))).forEach(u => add(rows.filter(r => r.Unit === u), u));
  XLSX.writeFile(wb, name);
  return true;
}

// ════════════════════════ 14. KELOLA PENGGUNA (Super Admin) ════════════════════════
RENDER.pengguna = (sec) => {
  if (!isSA()) { sec.innerHTML = emptyState('bi-shield-lock', 'Khusus Super Admin'); return; }
  const users = S.data.users;
  const roleBadge = (r) => `<span class="badge ${r === ROLE.SUPER ? 'b-gold' : r === ROLE.ADMIN ? 'b-ok' : r === ROLE.PEGAWAI ? 'b-mute' : 'b-info'}">${esc(r)}</span>`;
  sec.innerHTML = `
    <div class="page-head"><div><span class="eyebrow">Administrasi Sistem</span><h1 class="h1 mt-sm">Kelola Pengguna & Peran</h1><p class="lead">Atur akun, peran (RBAC), dan unit yang dapat diakses. Pembatasan akses ditegakkan di server.</p></div>
      <div class="actions"><button class="btn btn-primary" data-act="user-new"><i class="bi bi-person-plus"></i> Tambah pengguna</button></div></div>
    <div class="kpis">${Object.values(ROLE).slice(0, 4).map(r => `<div class="card kpi"><div class="k-label">${esc(r)}</div><div class="k-val">${users.filter(u => u.Peran === r).length}</div></div>`).join('')}</div>
    <div class="card"><div class="table-wrap"><table class="dt responsive"><thead><tr><th>Pengguna</th><th>Peran</th><th>Unit akses</th><th>Tautan pegawai</th><th>Status</th><th>Login terakhir</th><th></th></tr></thead><tbody>
      ${users.map(u => `<tr class="${u._pending ? 'pending' : ''}"><td class="primary-cell"><div class="person"><span class="avatar sm ${hashCls(u.Nama)}">${esc(initials(u.Nama))}</span><div><div class="p-name">${esc(u.Nama)}</div><div class="p-sub">${esc(u.Email)}</div></div></div></td>
        <td data-label="Peran">${roleBadge(u.Peran)}</td><td data-label="Unit">${String(u.Unit_Akses) === 'ALL' ? 'Semua unit' : String(u.Unit_Akses).split(',').map(x => esc(unitName(x.trim()))).join(', ')}</td>
        <td data-label="Pegawai">${u.ID_Pegawai ? esc((pegById(u.ID_Pegawai) || {}).Nama_Lengkap || u.ID_Pegawai) : '<span class="muted-3">-</span>'}</td>
        <td data-label="Status">${u.Status === 'Aktif' ? '<span class="badge dot b-ok">Aktif</span>' : '<span class="badge dot b-bad">Nonaktif</span>'}${u.Wajib_Ganti_Sandi === 'Ya' ? ' <span class="badge b-warn">Sandi sementara</span>' : ''}</td>
        <td data-label="Login" class="num">${fmtDateTime(u.Login_Terakhir)}</td>
        <td class="act"><button class="btn-icon sm" data-act="user-edit" data-email="${esc(u.Email)}" aria-label="Ubah pengguna"><i class="bi bi-pencil"></i></button><button class="btn-icon sm" data-act="user-reset" data-email="${esc(u.Email)}" aria-label="Reset kata sandi"><i class="bi bi-key"></i></button></td></tr>`).join('')}
    </tbody></table></div></div>`;
};
function openUserDialog(email) {
  const u = email ? S.data.users.find(x => x.Email === email) : { Email: '', Nama: '', Peran: ROLE.ADMIN, Unit_Akses: '', ID_Pegawai: '', Status: 'Aktif' };
  const ua = String(u.Unit_Akses || '').split(',').map(s => s.trim());
  openModal({
    title: email ? 'Ubah pengguna' : 'Tambah pengguna', wide: true,
    body: `<div class="grid c2"><div class="field"><label for="uEmail">Email <span class="req">*</span></label><input id="uEmail" class="input" type="email" value="${esc(u.Email)}" ${email ? 'readonly' : ''}></div>
      <div class="field"><label for="uNama">Nama <span class="req">*</span></label><input id="uNama" class="input" value="${esc(u.Nama)}"></div>
      <div class="field"><label for="uPeran">Peran <span class="req">*</span></label><select id="uPeran" class="select input">${Object.values(ROLE).map(r => `<option ${u.Peran === r ? 'selected' : ''}>${r}</option>`).join('')}</select><div class="hint" id="uRoleHint"></div></div>
      <div class="field"><label for="uStatus">Status</label><select id="uStatus" class="select input"><option ${u.Status === 'Aktif' ? 'selected' : ''}>Aktif</option><option ${u.Status === 'Nonaktif' ? 'selected' : ''}>Nonaktif</option></select></div></div>
      <div class="field" id="uUnitWrap"><span class="lbl">Unit yang dapat diakses</span><div class="row" style="gap:6px 18px">${activeUnits().map(x => `<label class="check"><input type="checkbox" data-uunit value="${esc(x.ID_Unit)}" ${ua.includes(x.ID_Unit) ? 'checked' : ''}> ${esc(x.Nama_Unit)}</label>`).join('')}</div></div>
      <div class="field" id="uPegWrap"><label for="uPeg">Tautkan ke data pegawai</label><select id="uPeg" class="select input"><option value="">— Tidak ditautkan —</option>${S.data.pegawai.slice().sort((a, b) => a.Nama_Lengkap.localeCompare(b.Nama_Lengkap)).map(p => `<option value="${esc(p.ID_Pegawai)}" ${u.ID_Pegawai === p.ID_Pegawai ? 'selected' : ''}>${esc(p.Nama_Lengkap)} — ${esc(p.NRP_NRK)}</option>`).join('')}</select></div>
      ${email ? '' : '<label class="check"><input type="checkbox" id="uMail" checked> Kirim kata sandi sementara ke email pengguna</label>'}
      <div class="form-error" id="uErr" hidden></div>`,
    foot: '<button class="btn btn-outline" data-close-modal>Batal</button><button class="btn btn-primary" id="uGo">Simpan</button>'
  });
  const hints = { [ROLE.SUPER]: 'Akses penuh semua unit, kelola pengguna, log & ekspor.', [ROLE.ADMIN]: 'Tambah/ubah/lihat pegawai di unitnya; ekspor rekap unit.', [ROLE.KEPALA]: 'Lihat & verifikasi pegawai unitnya; tidak dapat mengubah data inti.', [ROLE.PEMBINA]: 'Lihat dashboard & rekap (read-only), data pribadi disamarkan.', [ROLE.PEGAWAI]: 'Lihat profil sendiri & ajukan perubahan data.' };
  const sync = () => { const r = $('#uPeran').value; $('#uRoleHint').textContent = hints[r]; $('#uUnitWrap').hidden = !(r === ROLE.ADMIN || r === ROLE.KEPALA); };
  $('#uPeran').onchange = sync; sync();
  $('#uGo').onclick = () => {
    const x = { Email: $('#uEmail').value.trim().toLowerCase(), Nama: $('#uNama').value.trim(), Peran: $('#uPeran').value, Status: $('#uStatus').value, ID_Pegawai: $('#uPeg').value, Unit_Akses: $$('[data-uunit]:checked').map(c => c.value).join(',') };
    const err = !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(x.Email) ? 'Email tidak valid.' : !x.Nama ? 'Nama wajib diisi.' : (x.Peran === ROLE.ADMIN || x.Peran === ROLE.KEPALA) && !x.Unit_Akses ? 'Pilih minimal satu unit.' : x.Peran === ROLE.PEGAWAI && !x.ID_Pegawai ? 'Akun pegawai wajib ditautkan ke data pegawai.' : '';
    if (err) { $('#uErr').textContent = err; $('#uErr').hidden = false; return; }
    const kirim = !email && $('#uMail') && $('#uMail').checked;
    if (email) {
      closeModal();
      optimistic({ keys: ['users'], apply: () => { S.data.users = S.data.users.map(y => y.Email === email ? Object.assign({}, y, x) : y); }, okMsg: 'Pengguna diperbarui.', request: () => call('saveUser', S.token, x, false) }).catch(() => { });
    } else {
      btnBusy($('#uGo'), true);
      call('saveUser', S.token, x, kirim).then(r => {
        S.data.users.push(Object.assign({ Wajib_Ganti_Sandi: 'Ya' }, r.data.user)); persist(); rerender();
        showTempPassword(x.Email, r.data.tempPassword, kirim);
      }).catch(e => { $('#uErr').textContent = e.message; $('#uErr').hidden = false; btnBusy($('#uGo'), false); });
    }
  };
}
function showTempPassword(email, temp, mailed) {
  openModal({ title: 'Kata sandi sementara', body: `<p>Berikan kata sandi berikut kepada <b>${esc(email)}</b>. Kata sandi hanya ditampilkan sekali dan wajib diganti saat login pertama.</p>
    <div class="kv"><div class="k">Kata sandi sementara</div><div class="v mono" style="font-size:18px;letter-spacing:.04em">${esc(temp)}</div></div>${mailed ? '<p class="caption muted mt-md"><i class="bi bi-envelope-check"></i> Juga telah dikirim ke email pengguna.</p>' : ''}`,
    foot: `<button class="btn btn-outline" id="cpTemp"><i class="bi bi-clipboard"></i> Salin</button><button class="btn btn-primary" data-close-modal>Selesai</button>` });
  $('#cpTemp').onclick = () => { try { navigator.clipboard.writeText(temp); toast('Disalin.', 'ok'); } catch (e) { toast('Salin manual dari kotak di atas.', 'warn'); } };
}

// ════════════════════════ 15. LOG AKTIVITAS (Super Admin) ════════════════════════
const LOGF = { dari: '', sampai: '', email: '', aksi: '', q: '', page: 1 };
RENDER.log = (sec) => {
  if (!isSA()) { sec.innerHTML = emptyState('bi-shield-lock', 'Khusus Super Admin'); return; }
  sec.innerHTML = `
    <div class="page-head"><div><span class="eyebrow">Jejak Audit</span><h1 class="h1 mt-sm">Log Aktivitas</h1><p class="lead">Setiap tambah, ubah, arsip, ekspor, dan pengungkapan data sensitif tercatat beserta data sebelum & sesudah.</p></div></div>
    <div class="card mb-md"><div class="toolbar"><div class="filters">
      <div><label class="lbl" for="lgDari">Dari tanggal</label><input id="lgDari" type="date" class="input" value="${esc(LOGF.dari)}"></div>
      <div><label class="lbl" for="lgSampai">Sampai tanggal</label><input id="lgSampai" type="date" class="input" value="${esc(LOGF.sampai)}"></div>
      <div><label class="lbl" for="lgEmail">Pengguna</label><select id="lgEmail" class="select input"><option value="">Semua pengguna</option>${S.data.users.map(u => `<option value="${esc(u.Email)}" ${LOGF.email === u.Email ? 'selected' : ''}>${esc(u.Nama)} (${esc(u.Email)})</option>`).join('')}<option value="sistem" ${LOGF.email === 'sistem' ? 'selected' : ''}>sistem</option></select></div>
      <div><label class="lbl" for="lgAksi">Aksi</label><select id="lgAksi" class="select input"><option value="">Semua aksi</option>${((S.logs && S.logs.aksiList) || []).map(a => `<option ${LOGF.aksi === a ? 'selected' : ''}>${esc(a)}</option>`).join('')}</select></div></div>
      <div class="row"><div class="search grow"><i class="bi bi-search"></i><input id="lgQ" class="input" placeholder="Cari ID pegawai / kata kunci…" value="${esc(LOGF.q)}"></div><button class="btn btn-primary" data-act="log-load"><i class="bi bi-funnel"></i> Terapkan</button></div></div></div>
    <div class="card" id="logBox">${S.logs && !S.logs.forId ? '' : '<div class="card-body"><div class="sk"></div><div class="sk mt-md" style="width:70%"></div></div>'}</div>`;
  if (S.logs && !S.logs.forId) paintLogs(); else loadLogs();
};
function loadLogs() {
  LOGF.dari = ($('#lgDari') || {}).value || ''; LOGF.sampai = ($('#lgSampai') || {}).value || ''; LOGF.email = ($('#lgEmail') || {}).value || ''; LOGF.aksi = ($('#lgAksi') || {}).value || ''; LOGF.q = ($('#lgQ') || {}).value || '';
  call('getLogs', S.token, LOGF).then(r => { S.logs = r.data; if (S.route.page === 'log') { if ($('#lgAksi') && $('#lgAksi').options.length <= 1) RENDER.log($('#page-log')); else paintLogs(); } }).catch(e => toast(e.message, 'err'));
}
function paintLogs() {
  const d = S.logs, box = $('#logBox'); if (!box) return;
  box.innerHTML = logTable(d.rows) + `<div class="pager"><span>${d.total} entri • halaman ${d.page}/${d.pages}</span><div class="pages"><button data-act="log-page" data-p="${d.page - 1}" ${d.page <= 1 ? 'disabled' : ''} aria-label="Sebelumnya"><i class="bi bi-chevron-left"></i></button><button data-act="log-page" data-p="${d.page + 1}" ${d.page >= d.pages ? 'disabled' : ''} aria-label="Berikutnya"><i class="bi bi-chevron-right"></i></button></div></div>`;
}

// ════════════════════════ 16. MASTER, PENGATURAN & MIGRASI ════════════════════════
const MASTER_DEF = {
  unit: { key: 'units', id: 'ID_Unit', cols: [['Kode_Unit', 'Kode (untuk NRP)'], ['Nama_Unit', 'Nama unit']] },
  jabatan: { key: 'jabatan', id: 'ID_Jabatan', cols: [['Nama_Jabatan', 'Nama jabatan'], ['Kategori', 'Kategori (Pembina/Pengurus/Guru/Karyawan)']] },
  status: { key: 'statusKepegawaian', id: 'Kode', cols: [['Kode', 'Kode'], ['Nama_Status', 'Nama status'], ['Berkontrak', 'Berkontrak (Ya/Tidak)'], ['Hak_Berkala', 'Hak berkala & kenaikan pangkat (Ya/Tidak)']] }
};
/** Sel master: kolom Ya/Tidak memakai pilihan agar isian seragam. */
function mCell(col, val, ro) {
  if (col === 'Berkontrak' || col === 'Hak_Berkala') return `<select class="select input" data-mc="${col}">${['Ya', 'Tidak'].map(o => `<option ${String(val) === o ? 'selected' : ''}>${o}</option>`).join('')}</select>`;
  return `<input class="input" data-mc="${col}" value="${esc(val)}" ${ro ? 'readonly' : ''}>`;
}
RENDER.master = (sec) => {
  if (!isSA()) { sec.innerHTML = emptyState('bi-shield-lock', 'Khusus Super Admin'); return; }
  const t = S.masterTab;
  const tabs = [['unit', 'Unit Kerja', 'bi-buildings'], ['jabatan', 'Jabatan', 'bi-briefcase'], ['status', 'Status Kepegawaian', 'bi-award'], ['pengaturan', 'Kop & Notifikasi', 'bi-gear'], ['migrasi', 'Migrasi / Import Data', 'bi-database-up']];
  let body = '';
  if (MASTER_DEF[t]) {
    const def = MASTER_DEF[t], rows = S.data[def.key];
    body = `<div class="card"><div class="card-head"><div><div class="h3">${esc(tabs.find(x => x[0] === t)[1])}</div><div class="sub">Daftar baku agar pengisian seragam. Nonaktifkan, jangan hapus, item yang sudah dipakai.</div></div><div class="row"><button class="btn btn-sm btn-outline" data-act="m-add"><i class="bi bi-plus-lg"></i> Tambah baris</button><button class="btn btn-sm btn-primary" data-act="m-save"><i class="bi bi-floppy"></i> Simpan semua</button></div></div>
      <div class="table-wrap"><table class="dt"><thead><tr>${def.cols.map(c => `<th>${esc(c[1])}</th>`).join('')}<th>Status</th><th>Dipakai</th></tr></thead><tbody id="mBody">
      ${rows.map(r => `<tr data-mid="${esc(r[def.id])}">${def.cols.map(c => `<td>${mCell(c[0], r[c[0]], t === 'status' && c[0] === 'Kode')}</td>`).join('')}<td><select class="select input" data-mc="Status"><option ${r.Status !== 'Nonaktif' ? 'selected' : ''}>Aktif</option><option ${r.Status === 'Nonaktif' ? 'selected' : ''}>Nonaktif</option></select></td>
        <td class="num">${S.data.pegawai.filter(p => (t === 'unit' && p.Unit_ID === r.ID_Unit) || (t === 'jabatan' && p.Jabatan_ID === r.ID_Jabatan) || (t === 'status' && p.Status_Kepegawaian === r.Kode)).length}</td></tr>`).join('')}
      </tbody></table></div></div>`;
  } else if (t === 'pengaturan') {
    const st = S.data.settings, f = (k, l, h) => `<div class="field"><label for="st_${k}">${l}</label><input id="st_${k}" class="input" data-st="${k}" value="${esc(st[k] || '')}">${h ? `<div class="hint">${h}</div>` : ''}</div>`;
    ensureKopImg();
    body = kopSettingsHtml() + `<div class="card card-pad"><div class="h3 mb-md">Penandatangan & notifikasi</div><div class="grid c2">
      ${f('Kota_TTD', 'Kota penandatanganan')}${f('Jabatan_TTD', 'Jabatan penandatangan')}${f('Nama_TTD', 'Nama penandatangan')}${f('NRP_TTD', 'NRP penandatangan')}
      ${f('Hari_Peringatan', 'Batas hari peringatan kontrak/dokumen/berkala', 'Bawaan 30 hari.')}
      ${f('Masa_Kerja_Penghargaan', 'Masa kerja penghargaan (tahun)', 'Bawaan 20 tahun, dihitung dari tahun masuk kerja. Dipakai di menu Pencarian.')}${f('Usia_Pensiun_Guru', 'Batas usia pensiun guru (tahun)', 'Bawaan 60 tahun. Guru = jabatan berkategori Guru (termasuk Kepala/Wakil) atau berstatus GT/GTT; selain itu karyawan.')}${f('Usia_Pensiun_Karyawan', 'Batas usia pensiun karyawan (tahun)', 'Bawaan 58 tahun.')}${f('Golongan_Awal', 'Golongan awal saat diangkat GT/KT per pendidikan', 'Format JENJANG=GOL dipisah titik koma. Bawaan: SMP=I/a; SMA=II/a; S1=III/a; S2=IV/a (D1–D3 = II/a, D4 = III/a).')}${f('Interval_Berkala', 'Interval masa kerja berkala (tahun)', 'Bawaan 2 tahun dari TMT.')}${f('Interval_Pangkat', 'Interval kenaikan pangkat/golongan (tahun)', 'Bawaan 4 tahun dari TMT.')}
      ${f('Dokumen_Wajib', 'Dokumen wajib (pisahkan koma)', 'Dipakai untuk menghitung kelengkapan berkas & notifikasi.')}${f('Jenis_Dokumen', 'Pilihan jenis dokumen (pisahkan koma)')}</div>
      <div class="row" style="justify-content:flex-end"><span class="caption muted grow"><i class="bi bi-info-circle"></i> Pengaturan pengangkatan GTT/KTT → GT/KT ada di menu <a href="#" data-nav="angkatOto">Pengangkatan GT dan KT</a>.</span><button class="btn btn-outline" data-act="kirim-notif"><i class="bi bi-envelope"></i> Uji kirim notifikasi</button><button class="btn btn-primary" data-act="st-save"><i class="bi bi-floppy"></i> Simpan pengaturan</button></div></div>`;
  } else if (t === 'migrasi') {
    const I = S.imp || {};
    body = `<div class="banner"><div class="b-ico"><i class="bi bi-database-up"></i></div><div><b>Migrasi aman (sumber hanya dibaca).</b> Kolom dicocokkan berdasarkan <b>nama header</b> (Nama, L/P, NRP/NRK, NIK, Unit Kerja, Jabatan, Status, TMT, JP, Tempat/Tanggal Lahir, Alamat, Telepon). Kunci pencocokan: NIK → NRP → Nama+Tgl Lahir. Aman dijalankan berulang (delta sync).</div></div>
      <div class="card card-pad mb-md"><div class="grid c2" style="align-items:end"><div class="field"><label for="impSrc">URL / ID spreadsheet sumber (rekap lama) <span class="req">*</span></label><input id="impSrc" class="input" value="${esc(I.source || '')}" placeholder="https://docs.google.com/spreadsheets/d/…"></div>
        <div class="field row"><button class="btn btn-outline" data-act="imp-scan"><i class="bi bi-search"></i> Baca sumber</button><button class="btn btn-ghost" data-act="imp-template"><i class="bi bi-file-earmark-arrow-down"></i> Unduh templat</button></div></div>
        ${I.meta ? `<div class="grid c2"><div class="field"><label for="impSheet">Sheet yang diimpor</label><select id="impSheet" class="select input">${I.meta.sheets.map(s => `<option value="${esc(s.name)}" ${I.sheet === s.name ? 'selected' : ''}>${esc(s.name)} (${s.rows} baris)</option>`).join('')}</select><div class="hint">Header: ${esc((I.meta.sheets.find(s => s.name === (I.sheet || I.meta.sheets[0].name)) || {}).headers.filter(Boolean).join(' | ').slice(0, 300))}</div></div>
          <div class="field"><label for="impUnit">Unit bawaan (bila kolom unit kosong)</label><select id="impUnit" class="select input"><option value="">— Tidak ada —</option>${optionList(activeUnits(), I.unitDefault, 'ID_Unit', 'Nama_Unit')}</select></div></div>
          <label class="check"><input type="checkbox" id="impMaster" ${I.buatMaster !== false ? 'checked' : ''}> Buat otomatis unit/jabatan yang belum ada di master</label>
          <label class="check"><input type="checkbox" id="impOver" ${I.overwrite ? 'checked' : ''}> Perbarui data yang sudah ada (delta sync). Status aktif di app ini tidak ditimpa.</label>
          <div class="row mt-md" style="justify-content:flex-end"><button class="btn btn-outline" data-act="imp-run" data-dry="1"><i class="bi bi-eye"></i> Pindai (dry-run)</button><button class="btn btn-primary" data-act="imp-run"><i class="bi bi-play-fill"></i> Jalankan import</button></div>` : ''}</div>
      ${I.result ? `<div class="card"><div class="card-head"><div class="h3">${I.result.dryRun ? 'Hasil pindai (belum ditulis)' : 'Hasil import'} — ${esc(I.result.source.name)}</div></div><div class="card-body">
        <div class="kpis" style="margin-bottom:12px">${[['Di sumber', I.result.report.source], ['Ditambah', I.result.report.inserted], ['Diperbarui', I.result.report.updated], ['Dilewati', I.result.report.skipped]].map(x => `<div class="card kpi"><div class="k-label">${x[0]}</div><div class="k-val">${x[1]}</div></div>`).join('')}</div>
        ${I.result.warnings.length ? `<div class="lbl">Peringatan (${I.result.warnings.length})</div><ul class="caption">${I.result.warnings.map(w => `<li>${esc(w)}</li>`).join('')}</ul>` : '<p class="muted">Tidak ada peringatan.</p>'}</div></div>` : ''}`;
  }
  sec.innerHTML = `<div class="page-head"><div><span class="eyebrow">Administrasi Sistem</span><h1 class="h1 mt-sm">Master Data & Pengaturan</h1><p class="lead">Data referensi, identitas kop, notifikasi, dan migrasi data awal dari rekap per periode.</p></div></div>
    <div class="tabs">${tabs.map(x => `<button class="tab ${t === x[0] ? 'on' : ''}" data-act="mtab" data-t="${x[0]}"><i class="bi ${x[2]}"></i>${x[1]}</button>`).join('')}</div>${body}`;
};
function saveMasterTab() {
  const t = S.masterTab, def = MASTER_DEF[t];
  const rows = $$('#mBody tr').map(tr => { const o = {}; o[def.id] = tr.dataset.mid || ''; $$('[data-mc]', tr).forEach(i => o[i.dataset.mc] = i.value.trim()); if (t === 'status' && !tr.dataset.mid) o.Kode = o.Kode.toUpperCase(); return o; })
    .filter(o => def.cols.some(c => o[c[0]]));
  if (t === 'unit') rows.forEach(o => { if (!o.ID_Unit) o.ID_Unit = 'UN-' + o.Kode_Unit.toUpperCase(); });
  if (t === 'jabatan') rows.forEach(o => { if (!o.ID_Jabatan) o.ID_Jabatan = uid('JB'); });
  optimistic({ keys: [def.key], apply: () => { S.data[def.key] = rows; }, okMsg: 'Master disimpan.', request: () => call('saveMaster', S.token, t, rows) }).catch(() => { });
}

// ════════════════════════ 16b. NOTIFIKASI WA/EMAIL, BLAST & CRM ════════════════════════
const NBADGE = { Antri: 'b-info', Terkirim: 'b-ok', Gagal: 'b-bad', Batal: 'b-muted', Berjalan: 'b-warn', Selesai: 'b-ok', Dihentikan: 'b-muted', Terdaftar: 'b-ok', 'Tidak Terdaftar': 'b-bad' };
const nBadge = (v) => v ? `<span class="badge dot ${NBADGE[v] || 'b-muted'}">${esc(v)}</span>` : '<span class="muted-3">belum dicek</span>';
const VAR_BLAST = ['{nama}', '{unit}', '{jabatan}', '{nrp}', '{institusi}', '{link}'];
function loadNotif(silent) {
  if (!silent && !S.notif.data) $('#nBody') && ($('#nBody').innerHTML = '<div class="card card-pad"><div class="sk"></div><div class="sk mt-md" style="width:60%"></div><div class="sk mt-md" style="width:80%"></div></div>');
  return call('getNotifData', S.token).then(r => { S.notif.data = r.data; if (S.route.page === 'notif') paintNotif(); }).catch(e => toast(e.message, 'err'));
}
RENDER.notif = (sec) => {
  if (!isSA() && role() !== ROLE.ADMIN) { sec.innerHTML = emptyState('bi-shield-lock', 'Khusus Super Admin & Admin Unit'); return; }
  const tabs = [['antrian', 'Antrean Pesan', 'bi-inboxes'], ['blast', 'Blast WA', 'bi-megaphone'], ['kontak', 'Kontak CRM', 'bi-person-lines-fill']].concat(isSA() ? [['setel', 'Pengaturan & Keamanan', 'bi-shield-lock']] : []);
  if (!tabs.some(t => t[0] === S.notif.tab)) S.notif.tab = 'antrian';
  sec.innerHTML = `<div class="page-head"><div><span class="eyebrow">Komunikasi</span><h1 class="h1 mt-sm">Notifikasi WhatsApp, Email & CRM</h1>
      <p class="lead">Pengingat otomatis berkala, kenaikan pangkat, kontrak & pensiun ke pegawai; blast WA per unit/status/jabatan; dan buku kontak pegawai. Pesan dikirim bertahap oleh server (antrean tiap 1 menit) sehingga aplikasi tetap cepat.</p></div>
      <div class="actions"><button class="btn btn-outline" data-act="n-load"><i class="bi bi-arrow-clockwise"></i> Muat ulang</button>${isSA() ? '<button class="btn btn-primary" data-act="n-proses"><i class="bi bi-send"></i> Proses antrean sekarang</button>' : ''}</div></div>
    <div class="tabs" role="tablist">${tabs.map(t => `<button class="tab ${S.notif.tab === t[0] ? 'on' : ''}" data-act="ntab" data-t="${t[0]}" role="tab"><i class="bi ${t[2]}"></i>${t[1]}</button>`).join('')}</div>
    <div id="nBody"></div>`;
  if (S.notif.data) { paintNotif(); loadNotif(true); } else loadNotif();
};
function paintNotif() {
  const box = $('#nBody'), D = S.notif.data; if (!box || !D) return;
  const c = D.config, N = S.notif;
  const kanal = `<div class="kpis mb-md">${[['WhatsApp (Fonnte)', c.waAktif ? (c.tokenAda ? 'Aktif' : 'Token kosong') : 'Nonaktif', c.waAktif && c.tokenAda ? 'b-ok' : 'b-muted', 'bi-whatsapp'],
    ['Email', c.emailAktif ? 'Aktif' : 'Nonaktif', c.emailAktif ? 'b-ok' : 'b-muted', 'bi-envelope'], ['Menunggu dikirim', D.stat.Antri || 0, 'b-info', 'bi-hourglass-split'], ['Terkirim hari ini', D.terkirimHariIni || 0, 'b-ok', 'bi-check2-all'], ['Gagal', D.stat.Gagal || 0, 'b-bad', 'bi-exclamation-triangle']]
    .map(k => `<div class="card kpi"><div class="k-label"><i class="bi ${k[3]}"></i> ${k[0]}</div><div class="k-val" style="font-size:22px">${typeof k[1] === 'number' ? k[1] : `<span class="badge ${k[2]}">${esc(k[1])}</span>`}</div></div>`).join('')}</div>`;
  let body = '';
  if (N.tab === 'antrian') {
    const rows = D.antrian.filter(r => (!N.st || r.Status === N.st) && (!N.q || [r.NamaPenerima, r.Tujuan, r.Event, r.Pesan].join(' ').toLowerCase().includes(N.q.toLowerCase())));
    body = `<div class="card"><div class="card-head"><div><div class="h3">Antrean & riwayat pengiriman</div><div class="sub">200 pesan terakhir. Gagal dicoba ulang otomatis hingga 3×.</div></div>
      <div class="row"><select class="select input" id="nSt" style="width:auto"><option value="">Semua status</option>${['Antri', 'Terkirim', 'Gagal', 'Batal'].map(x => `<option ${N.st === x ? 'selected' : ''}>${x}</option>`).join('')}</select><div class="search"><i class="bi bi-search"></i><input class="input" id="nQ" placeholder="Cari penerima / isi…" value="${esc(N.q)}"></div>
      ${isSA() ? '<button class="btn btn-sm btn-outline" data-act="n-aksi" data-a="ulang"><i class="bi bi-arrow-repeat"></i> Ulangi terpilih</button><button class="btn btn-sm btn-outline" data-act="n-aksi" data-a="batal"><i class="bi bi-x-circle"></i> Batalkan terpilih</button>' : ''}</div></div>
      ${rows.length ? `<div class="table-wrap"><table class="dt responsive"><thead><tr>${isSA() ? '<th style="width:36px"><input type="checkbox" id="nAll" aria-label="Pilih semua"></th>' : ''}<th>Waktu</th><th>Kanal</th><th>Penerima</th><th>Kejadian</th><th>Pesan</th><th>Status</th></tr></thead><tbody>
      ${rows.map(r => `<tr>${isSA() ? `<td><input type="checkbox" class="nSel" value="${esc(r.AntrianID)}" aria-label="Pilih"></td>` : ''}<td data-label="Waktu" class="nowrap">${esc(fmtDateTime(r.DibuatPada))}</td><td data-label="Kanal"><i class="bi ${r.Kanal === 'WA' ? 'bi-whatsapp' : 'bi-envelope'}"></i> ${esc(r.Kanal)}</td>
        <td class="primary-cell" data-label="Penerima"><b>${esc(r.NamaPenerima || '-')}</b><div class="caption muted mono">${esc(r.Tujuan)}</div></td><td data-label="Kejadian"><span class="badge b-unit">${esc(r.Event || '-')}</span></td>
        <td data-label="Pesan"><div class="caption" style="max-width:340px;white-space:pre-line">${esc(String(r.Pesan).slice(0, 160))}${String(r.Pesan).length > 160 ? '…' : ''}</div></td>
        <td data-label="Status">${nBadge(r.Status)}${r.Percobaan > 0 && r.Status !== 'Terkirim' ? `<div class="caption muted">${esc(r.Percobaan)}× • ${esc(r.Respon || '')}</div>` : ''}</td></tr>`).join('')}</tbody></table></div>` : `<div class="card-body">${emptyState('bi-inbox', 'Antrean kosong', 'Pengingat harian dibuat otomatis pukul 07.00 oleh pemicu waktu.')}</div>`}</div>`;
  } else if (N.tab === 'blast') {
    body = `<div class="grid c2" style="align-items:start"><div class="card card-pad"><div class="h3 mb-md"><i class="bi bi-megaphone"></i> Buat blast WhatsApp</div>
      ${!c.waAktif || !c.tokenAda ? `<div class="banner gold"><div class="b-ico"><i class="bi bi-exclamation-circle"></i></div><div>Kanal WA ${!c.tokenAda ? 'belum memiliki token Fonnte' : 'sedang nonaktif'}. ${isSA() ? 'Atur di tab <b>Pengaturan & Keamanan</b>.' : 'Hubungi Super Admin.'}</div></div>` : ''}
      <div class="field"><label for="bJudul">Judul <span class="req">*</span></label><input id="bJudul" class="input" maxlength="120" placeholder="mis. Undangan Rapat Dinas Guru"></div>
      <div class="grid c2"><div class="field"><label for="bUnit">Unit</label><select id="bUnit" class="select input"><option value="">Semua unit saya</option>${optionList(activeUnits().filter(u => isSA() || myUnits().includes(u.ID_Unit)), '', 'ID_Unit', 'Nama_Unit')}</select></div>
        <div class="field"><label for="bKat">Guru / karyawan</label><select id="bKat" class="select input"><option value="">Semua</option><option>Guru</option><option>Karyawan</option></select></div>
        <div class="field"><label for="bStatus">Status</label><select id="bStatus" class="select input"><option value="">Semua</option>${S.data.statusKepegawaian.map(x => `<option>${esc(x.Kode)}</option>`).join('')}</select></div>
        <div class="field"><label for="bJab">Jabatan</label><select id="bJab" class="select input">${optionList(S.data.jabatan.filter(j => j.Status !== 'Nonaktif'), '', 'ID_Jabatan', 'Nama_Jabatan', 'Semua jabatan')}</select></div></div>
      ${N.ids && N.ids.length ? `<div class="banner"><div class="b-ico"><i class="bi bi-funnel"></i></div><div>Sasaran: <b>${N.ids.length} pegawai</b> dari hasil Pencarian. <button class="btn btn-sm btn-ghost" data-act="n-ids-clear">Hapus</button></div></div>` : ''}
      <div class="field"><label for="bPesan">Isi pesan <span class="req">*</span></label><textarea id="bPesan" class="input" rows="7" maxlength="2000" placeholder="Assalamu'alaikum {nama}, …"></textarea>
        <div class="hint">Variabel: ${VAR_BLAST.map(v => `<button class="chip" data-act="n-var" data-v="${v}" type="button">${v}</button>`).join(' ')} • *tebal* • <span id="bLen">0</span>/2000</div></div>
      <div class="caption muted mb-md">Dikirim ${c.batch} pesan/menit dengan jeda ±${c.jeda} detik antar pesan (anti-blokir). Kontak <b>opt-out</b>, nomor tidak valid, dan nomor yang tidak terdaftar WA otomatis dilewati.</div>
      <div class="row" style="justify-content:flex-end"><button class="btn btn-primary" data-act="n-blast"><i class="bi bi-send"></i> Jadwalkan blast</button></div></div>
      <div class="card"><div class="card-head"><div class="h3">Riwayat blast</div></div>${D.blasts.length ? `<div class="table-wrap"><table class="dt responsive"><thead><tr><th>Blast</th><th>Progres</th><th>Status</th><th></th></tr></thead><tbody>
      ${D.blasts.map(b => { const pct = b.Total ? Math.round((+b.Terkirim + +b.Gagal) / b.Total * 100) : 0; return `<tr><td class="primary-cell"><b>${esc(b.Judul)}</b><div class="caption muted">${esc(b.BlastID)} • ${esc(fmtDateTime(b.Tanggal))} • ${esc(b.DibuatOleh)}</div></td>
        <td data-label="Progres" style="min-width:150px"><div class="bar"><i style="width:${pct}%"></i></div><div class="caption">${esc(b.Terkirim)} terkirim • ${esc(b.Gagal)} gagal • total ${esc(b.Total)}</div></td><td data-label="Status">${nBadge(b.Status)}</td>
        <td>${b.Status === 'Berjalan' ? `<button class="btn btn-sm btn-outline" data-act="n-blast-stop" data-id="${esc(b.BlastID)}"><i class="bi bi-stop-circle"></i> Hentikan</button>` : ''}</td></tr>`; }).join('')}</tbody></table></div>` : `<div class="card-body">${emptyState('bi-megaphone', 'Belum ada blast')}</div>`}</div></div>`;
  } else if (N.tab === 'kontak') {
    const q = N.q.toLowerCase();
    const rows = D.kontak.filter(k => (!N.seg || k.Segmen === N.seg) && (!N.wa || (N.wa === 'belum' ? !k.StatusWA : N.wa === 'optout' ? k.OptOut === 'Ya' : k.StatusWA === N.wa)) && (!q || [k.Nama, k.NoWA, k.Email, k.Tag, k.Info].join(' ').toLowerCase().includes(q)));
    const dup = {}; D.kontak.forEach(k => { if (k.NoWA) dup[k.NoWA] = (dup[k.NoWA] || 0) + 1; });
    body = `<div class="card"><div class="card-head"><div><div class="h3">Kontak CRM (${rows.length} dari ${D.kontak.length})</div><div class="sub">Disinkronkan otomatis dari Data Pegawai tiap hari. Tag, catatan & opt-out milik admin tidak ditimpa.</div></div>
      <div class="row"><button class="btn btn-sm btn-outline" data-act="n-sync"><i class="bi bi-arrow-repeat"></i> Sinkron sekarang</button><button class="btn btn-sm btn-outline" data-act="n-cekwa"><i class="bi bi-patch-check"></i> Cek WA terpilih</button><button class="btn btn-sm btn-outline" data-act="n-optout"><i class="bi bi-bell-slash"></i> Opt-out / in terpilih</button><button class="btn btn-sm btn-outline" data-act="n-tag"><i class="bi bi-tag"></i> Beri tag</button></div></div>
      <div class="card-body" style="padding-bottom:0"><div class="filters"><div class="search grow"><i class="bi bi-search"></i><input class="input" id="nQ" placeholder="Cari nama, nomor, tag…" value="${esc(N.q)}"></div>
        <select class="select input" id="nSeg" style="width:auto"><option value="">Semua segmen</option>${['Guru', 'Karyawan'].map(x => `<option ${N.seg === x ? 'selected' : ''}>${x}</option>`).join('')}</select>
        <select class="select input" id="nWa" style="width:auto"><option value="">Semua status WA</option>${[['Terdaftar', 'Terdaftar WA'], ['Tidak Terdaftar', 'Tidak terdaftar'], ['belum', 'Belum dicek'], ['optout', 'Opt-out']].map(x => `<option value="${x[0]}" ${N.wa === x[0] ? 'selected' : ''}>${x[1]}</option>`).join('')}</select></div></div>
      ${rows.length ? `<div class="table-wrap"><table class="dt responsive"><thead><tr><th style="width:36px"><input type="checkbox" id="nAll" aria-label="Pilih semua"></th><th>Kontak</th><th>WhatsApp</th><th>Segmen / info</th><th>Tag</th><th>Pesan</th><th></th></tr></thead><tbody>
      ${rows.slice(0, N.lim || 100).map(k => `<tr><td><input type="checkbox" class="nSel" value="${esc(k.KontakID)}" aria-label="Pilih"></td><td class="primary-cell"><b>${esc(k.Nama)}</b><div class="caption muted">${esc(k.Email || '-')}${k.EmailValid === 'Tidak' ? ' <span class="badge b-bad">email tidak valid</span>' : ''}</div></td>
        <td data-label="WhatsApp"><span class="mono">${esc(k.NoWA || '-')}</span>${dup[k.NoWA] > 1 ? ' <span class="badge b-warn" title="Nomor dipakai lebih dari satu kontak">ganda</span>' : ''}<div>${nBadge(k.StatusWA)}${k.OptOut === 'Ya' ? ' <span class="badge b-bad">opt-out</span>' : ''}</div></td>
        <td data-label="Segmen"><span class="badge b-info">${esc(k.Segmen)}</span><div class="caption muted">${esc(k.Info)}</div></td><td data-label="Tag">${String(k.Tag || '').split(',').filter(Boolean).map(t => `<span class="chip">${esc(t.trim())}</span>`).join(' ') || '<span class="muted-3">-</span>'}</td>
        <td data-label="Pesan" class="num">${esc(k.JumlahPesan || 0)}<div class="caption muted">${k.TerakhirDihubungi ? esc(fmtDateTime(k.TerakhirDihubungi)) : ''}</div></td><td><button class="btn btn-sm btn-ghost" data-act="n-riwayat" data-id="${esc(k.KontakID)}"><i class="bi bi-chat-left-text"></i> Riwayat</button></td></tr>`).join('')}</tbody></table></div>${rows.length > (N.lim || 100) ? `<div class="card-pad" style="text-align:center"><button class="btn btn-outline" data-act="n-more">Tampilkan lebih banyak (${rows.length - (N.lim || 100)} lagi)</button></div>` : ''}` : `<div class="card-body">${emptyState('bi-person-lines-fill', 'Tidak ada kontak')}</div>`}</div>`;
  } else if (N.tab === 'setel') {
    const M = D.matriks;
    body = `<div class="grid c2" style="align-items:start"><div>
      <div class="card card-pad mb-md"><div class="h3 mb-md"><i class="bi bi-toggles"></i> Saklar kanal & ritme pengiriman</div>
        <label class="check"><input type="checkbox" id="cWa" ${c.waAktif ? 'checked' : ''}> Aktifkan notifikasi WhatsApp (Fonnte)</label>
        <label class="check"><input type="checkbox" id="cEm" ${c.emailAktif ? 'checked' : ''}> Aktifkan notifikasi Email (sisa kuota hari ini: ${esc(c.kuotaEmail)})</label>
        <div class="grid c2 mt-md"><div class="field"><label for="cBatch">Ukuran batch / menit</label><select id="cBatch" class="select input">${[10, 20, 50].map(n => `<option ${c.batch === n ? 'selected' : ''}>${n}</option>`).join('')}</select></div>
          <div class="field"><label for="cJeda">Jeda antar pesan (detik)</label><input id="cJeda" type="number" min="3" max="30" class="input" value="${esc(c.jeda)}"></div>
          <div class="field"><label for="cHari">Pengingat H-n (berkala, pangkat, kontrak)</label><input id="cHari" class="input" value="${esc(c.hariPengingat)}"><div class="hint">Pisahkan koma, mis. 30,7</div></div>
          <div class="field"><label for="cPens">Pengingat pensiun H-n</label><input id="cPens" class="input" value="${esc(c.hariPensiun)}"></div>
          <div class="field span2"><label for="cUrl">Alamat aplikasi (untuk variabel {link})</label><input id="cUrl" class="input" value="${esc(c.appUrl)}" placeholder="https://namaanda.github.io/simpeg/"></div></div></div>
      <div class="card card-pad mb-md"><div class="h3 mb-sm"><i class="bi bi-key"></i> Token Fonnte</div><p class="caption muted">Disimpan di <b>Script Properties</b> server — tidak pernah di spreadsheet, kode, atau browser. Hanya ditampilkan tersamar.</p>
        <div class="field"><label for="cTok">Token baru ${c.tokenAda ? `<span class="badge b-ok">tersimpan: <span class="mono">${esc(c.token)}</span></span>` : '<span class="badge b-warn">belum ada</span>'}</label><input id="cTok" type="password" autocomplete="off" class="input" placeholder="${c.tokenAda ? 'Kosongkan bila tidak diubah' : 'Tempel token dari dashboard Fonnte'}"></div>
        <div class="row" style="justify-content:flex-end">${c.tokenAda ? '<button class="btn btn-sm btn-ghost" data-act="n-tok-del"><i class="bi bi-trash"></i> Hapus token</button>' : ''}<button class="btn btn-sm btn-primary" data-act="n-tok"><i class="bi bi-shield-check"></i> Simpan token</button></div>
        <hr><div class="lbl">Uji kirim</div><div class="row"><select id="uKanal" class="select input" style="width:auto"><option value="WA">WhatsApp</option><option value="EMAIL">Email</option></select><input id="uTujuan" class="input grow" placeholder="08xxxxxxxxxx / email"><button class="btn btn-sm btn-outline" data-act="n-uji"><i class="bi bi-send"></i> Kirim uji</button></div></div>
      <div class="card card-pad"><div class="h3 mb-sm"><i class="bi bi-life-preserver"></i> Akses darurat</div><p class="caption muted">Login cadangan bila Super Admin terkunci. Buka aplikasi dengan alamat berakhiran <span class="mono">#darurat</span>. Nama pengguna: <b class="mono">${esc(c.daruratUser || 'darurat')}</b>. 5× salah → terkunci 15 menit.</p>
        <div class="field"><label for="dBaru">Sandi darurat baru</label><input id="dBaru" type="password" autocomplete="new-password" class="input" placeholder="min. 12 karakter, huruf + angka"></div>
        <div class="row" style="justify-content:flex-end"><button class="btn btn-sm btn-outline" data-act="n-darurat"><i class="bi bi-arrow-repeat"></i> Rotasi sandi darurat</button></div></div></div>
      <div class="card"><div class="card-head"><div><div class="h3">Matriks kejadian & templat pesan</div><div class="sub">Variabel: {nama} {unit} {institusi} {tanggal} {sisa} {ke} {golLama} {golBaru} {nomor} {catatan} {link}</div></div></div><div class="card-body">
        ${Object.keys(M).map(k => `<details class="mb-md" data-ev="${k}"><summary><b>${esc(M[k].label)}</b> <span class="caption muted">${k}</span> ${M[k].wa ? '<span class="badge b-ok">WA</span>' : ''} ${M[k].email ? '<span class="badge b-info">Email</span>' : ''}</summary>
          <div class="row mt-sm"><label class="check"><input type="checkbox" data-m="wa" ${M[k].wa ? 'checked' : ''}> WhatsApp</label><label class="check"><input type="checkbox" data-m="email" ${M[k].email ? 'checked' : ''}> Email</label></div>
          <div class="field"><label>Subjek email</label><input class="input" data-m="subjek" value="${esc(M[k].subjek)}"></div><div class="field"><label>Isi pesan</label><textarea class="input" rows="5" data-m="pesan">${esc(M[k].pesan)}</textarea></div>
          <button class="btn btn-sm btn-ghost" data-act="n-m-reset" data-k="${k}" type="button"><i class="bi bi-arrow-counterclockwise"></i> Kembalikan bawaan</button></details>`).join('')}
        <div class="row" style="justify-content:flex-end"><button class="btn btn-primary" data-act="n-cfg"><i class="bi bi-floppy"></i> Simpan pengaturan notifikasi</button></div></div></div></div>`;
  }
  box.innerHTML = kanal + body;
  const bp = $('#bPesan'); if (bp) bp.oninput = () => $('#bLen').textContent = bp.value.length;
  const all = $('#nAll'); if (all) all.onchange = () => $$('.nSel').forEach(x => x.checked = all.checked);
  [['nSt', 'st'], ['nSeg', 'seg'], ['nWa', 'wa']].forEach(([id, k]) => { const el = $('#' + id); if (el) el.onchange = () => { S.notif[k] = el.value; paintNotif(); }; });
  const nq = $('#nQ'); if (nq) nq.oninput = debounce(() => { S.notif.q = nq.value; paintNotif(); const x = $('#nQ'); x.focus(); x.setSelectionRange(x.value.length, x.value.length); }, 250);
}
const nSelected = () => $$('.nSel').filter(x => x.checked).map(x => x.value);
function nCall(el, fn, args, busy) {
  if (el) btnBusy(el, true, busy || 'Memproses…');
  return call(fn, S.token, ...args).then(r => { toast(r.message, 'ok'); return loadNotif(true).then(() => r); }).catch(e => { toast(e.message, 'err'); throw e; }).finally(() => el && btnBusy(el, false));
}

// ════════════════════════ 17. PALET PENCARIAN (Ctrl+K) ════════════════════════
let palIdx = 0, palRows = [];
function openPalette() { $('#paletteBackdrop').hidden = false; $('#paletteInput').value = ''; paintPalette(''); setTimeout(() => $('#paletteInput').focus(), 20); }
function closePalette() { $('#paletteBackdrop').hidden = true; }
function paintPalette(q) {
  q = q.toLowerCase().trim();
  palRows = S.data.pegawai.filter(p => !q || [p.Nama_Lengkap, p.NRP_NRK, jabName(p.Jabatan_ID), unitName(p.Unit_ID)].join(' ').toLowerCase().includes(q)).slice(0, 12);
  palIdx = 0;
  $('#paletteList').innerHTML = palRows.length ? palRows.map((p, i) => `<button class="palette-item ${i === 0 ? 'on' : ''}" data-act="pal-open" data-id="${esc(p.ID_Pegawai)}" role="option">${avatarHtml(p, 'sm')}<div class="grow"><div><b>${esc(p.Nama_Lengkap)}</b></div><div class="caption muted">${esc(p.NRP_NRK)} • ${esc(jabName(p.Jabatan_ID))} • ${esc(unitName(p.Unit_ID))}</div></div>${badgeStatusAktif(p.Status_Aktif)}</button>`).join('') : emptyState('bi-search', 'Tidak ditemukan');
}

// ════════════════════════ 18. EVENT (delegasi tunggal) ════════════════════════
const ACT = {
  'back': () => back(),
  'open-profil': (el) => { S.profilTab = 'pribadi'; go('profil', { id: el.dataset.id }); },
  'edit-pegawai': (el) => go('form', { id: el.dataset.id, fresh: true }),
  'new-pegawai': () => { const lk = S.route.page === 'pegawai' ? lockedUnit() : ''; go('form', lk ? { fresh: true, unit: lk } : { fresh: !store.get('simpeg_draft', null, true) }); },
  'scroll-alerts': () => $('#alertsCard').scrollIntoView({ behavior: 'smooth' }),
  'reveal': (el) => {
    const key = el.dataset.id + ':' + el.dataset.f;
    if (S.revealed.has(key)) S.revealed.delete(key); else { S.revealed.add(key); call('logReveal', S.token, el.dataset.id, el.dataset.f).catch(() => { }); }
    rerender();
  },
  'sel': (el, e) => { e.stopPropagation(); el.checked ? S.list.selected.add(el.dataset.id) : S.list.selected.delete(el.dataset.id); renderPegawaiTable(); },
  'sel-all': (el, e) => { e.stopPropagation(); $$('[data-act="sel"]').forEach(c => el.checked ? S.list.selected.add(c.dataset.id) : S.list.selected.delete(c.dataset.id)); renderPegawaiTable(); },
  'hapus-open': () => openHapus('nama'),
  'hapus-satu': (el, e) => { e.stopPropagation(); openHapus('pilih', [el.dataset.id]); },
  'hapus-terpilih': () => openHapus('pilih', [...S.list.selected]),
  'sel-clear': () => { S.list.selected.clear(); renderPegawaiTable(); },
  'page': (el) => { S.list.page = +el.dataset.p; renderPegawaiTable(); $('#pgTable').scrollIntoView({ block: 'nearest' }); },
  'clear-filter': (el) => { if (el.dataset.k === 'unit' && lockedUnit()) return; S.list[el.dataset.k] = ''; S.list.page = 1; if (el.dataset.k === 'q') $('#pgSearch').value = ''; RENDER.pegawai($('#page-pegawai')); },
  'reset-filter': () => { Object.assign(S.list, { q: '', unit: lockedUnit(), jabatan: '', status: '', aktif: '', jadwal: '', page: 1 }); RENDER.pegawai($('#page-pegawai')); },
  'export-list': () => { const rows = filteredPegawai(); if (exportXlsx(rows.map(toRekap), `Data_Pegawai_${todayIso()}.xlsx`, false, isSA())) call('logEkspor', S.token, 'EXCEL_DAFTAR', { Baris: rows.length }).catch(() => { }); },
  'export-selected': () => { const rows = S.data.pegawai.filter(p => S.list.selected.has(p.ID_Pegawai)); if (exportXlsx(rows.map(toRekap), `Pegawai_Terpilih_${todayIso()}.xlsx`, false, isSA())) call('logEkspor', S.token, 'EXCEL_TERPILIH', { Baris: rows.length }).catch(() => { }); },
  'step': (el) => { S.form.step = +el.dataset.i; RENDER.form($('#page-form')); if (window.innerWidth >= 1024) { const b = $(`[data-stepbox="${el.dataset.i}"]`); if (b) b.scrollIntoView({ behavior: 'smooth', block: 'start' }); } else window.scrollTo(0, 0); },
  'discard-draft': () => { store.del('simpeg_draft', true); initForm(null); RENDER.form($('#page-form')); },
  'unpick-file': (el) => { delete S.form.files[el.dataset.j]; RENDER.form($('#page-form')); },
  'ptab': (el) => { S.profilTab = el.dataset.t; RENDER.profil($('#page-profil'), S.route.params); },
  'upload-doc': (el) => openUploadDialog(S.route.params.id || S.data.user.idPegawai, el.dataset.j),
  'preview-doc': (el) => previewDoc(el.dataset.id),
  'del-doc': async (el) => {
    const d = S.data.dokumen.find(x => x.ID_Dokumen === el.dataset.id);
    if (!await confirmDialog({ title: 'Hapus dokumen?', message: `“${esc(d.Nama_File)}” akan dipindahkan ke sampah Google Drive (dapat dipulihkan dari Drive).`, okLabel: 'Hapus', danger: true })) return;
    optimistic({ keys: ['dokumen'], apply: () => { S.data.dokumen = S.data.dokumen.filter(x => x.ID_Dokumen !== d.ID_Dokumen); }, okMsg: 'Dokumen dihapus.', request: () => call('hapusDokumen', S.token, d.ID_Dokumen) }).catch(() => { });
  },
  'open-folder': (el) => { btnBusy(el, true, 'Membuka…'); call('getFolderUrl', S.token, S.route.params.id).then(r => { toast('Folder Drive pegawai siap.', 'ok', { label: 'Buka folder', href: r.data.url }); }).catch(e => toast(e.message, 'err')).finally(() => btnBusy(el, false)); },
  'add-riwayat': () => openRiwayatDialog(S.route.params.id),
  'ajukan': () => openAjukan(S.route.params.id || S.data.user.idPegawai),
  'surat-ket': async (el) => {
    const kep = await confirmDialog({ title: 'Cetak Surat Keterangan Aktif Bekerja', message: 'Surat dibuat dengan kop yayasan dan diarsipkan di folder Drive pegawai.', okLabel: 'Buat PDF', input: { label: 'Keperluan (opsional)', placeholder: 'mis. Pengajuan KPR, beasiswa anak…' } });
    if (kep === null) return;
    btnBusy(el, true, 'Membuat PDF…');
    call('cetakSuratKeterangan', S.token, S.route.params.id, kep === true ? '' : kep).then(r => { downloadBase64(r.data.base64, 'application/pdf', r.data.nama); toast('Surat keterangan diunduh.', 'ok', { label: 'Buka di Drive', href: r.data.url }); })
      .catch(e => toast(e.message, 'err')).finally(() => btnBusy(el, false));
  },
  'toggle-aktif': async () => {
    const p = pegById(S.route.params.id), to = p.Status_Aktif === 'Aktif' ? 'Nonaktif' : 'Aktif';
    const alasan = await confirmDialog({ title: to === 'Nonaktif' ? 'Nonaktifkan pegawai?' : 'Aktifkan kembali?', message: to === 'Nonaktif' ? `${esc(p.Nama_Lengkap)} dipindahkan ke arsip. Data tidak dihapus dan dapat diaktifkan kembali.` : `${esc(p.Nama_Lengkap)} akan kembali berstatus aktif.`, okLabel: to === 'Nonaktif' ? 'Nonaktifkan' : 'Aktifkan', danger: to === 'Nonaktif', input: to === 'Nonaktif' ? { label: 'Alasan (mis. pensiun, mengundurkan diri)', required: true } : null });
    if (!alasan) return;
    optimistic({ keys: ['pegawai'], apply: () => { S.data.pegawai = S.data.pegawai.map(x => x.ID_Pegawai === p.ID_Pegawai ? Object.assign({}, x, { Status_Aktif: to }) : x); }, okMsg: to === 'Nonaktif' ? 'Pegawai dipindahkan ke arsip.' : 'Pegawai diaktifkan kembali.', request: () => call('setStatusPegawai', S.token, p.ID_Pegawai, to, alasan === true ? '' : alasan) }).catch(() => { });
  },
  'perpanjang': () => {
    const id = S.route.params.id, p = pegById(id), ps = pensiun(p), mulai0 = p.Tgl_Perpanjangan || (ps.tanggal > todayIso() ? ps.tanggal : todayIso());
    openModal({ title: 'Perpanjangan kerja setelah pensiun',
      body: `<div class="banner"><div class="b-ico"><i class="bi bi-info-lg"></i></div><div><b>${esc(p.Nama_Lengkap)}</b> — usia pensiun ${ps.kategori.toLowerCase()} ${ps.batas} th pada ${fmtDate(ps.tanggal, true)}. Setelah diperpanjang, status berubah menjadi <b>PHL (Pekerja Harian Lepas)</b>; status lama (${esc(p.Pensiun_Diperpanjang === 'Ya' ? p.Status_Sebelum_Pensiun : p.Status_Kepegawaian)}) disimpan, jadwal berkala & kenaikan pangkat berhenti.</div></div>
        <div class="grid c2"><div class="field"><label for="ppMulai">Mulai sebagai PHL <span class="req">*</span></label><input id="ppMulai" type="date" class="input" value="${esc(mulai0)}"></div>
        <div class="field"><label for="ppSampai">Diperpanjang sampai</label><input id="ppSampai" type="date" class="input" value="${esc(p.Pensiun_Diperpanjang === 'Ya' ? p.Tanggal_Akhir_Kontrak || '' : addDays(addYears(mulai0, 1), -1))}"><div class="hint">Dipakai sebagai akhir kontrak & peringatan otomatis.</div></div></div>
        <div class="field"><label for="ppSK">Nomor SK perpanjangan</label><input id="ppSK" class="input"></div>
        <div class="field"><label for="ppCat">Catatan</label><textarea id="ppCat" class="input" placeholder="mis. Diperpanjang 1 tahun atas kebutuhan unit"></textarea></div><div class="form-error" id="ppErr" hidden></div>`,
      foot: '<button class="btn btn-outline" data-close-modal>Batal</button><button class="btn btn-primary" id="ppGo"><i class="bi bi-check2"></i> Simpan perpanjangan</button>' });
    $('#ppGo').onclick = () => {
      const o = { mulai: $('#ppMulai').value, sampai: $('#ppSampai').value, noSK: $('#ppSK').value.trim(), catatan: $('#ppCat').value.trim() };
      if (!o.mulai) { $('#ppErr').textContent = 'Isi tanggal mulai.'; $('#ppErr').hidden = false; return; }
      if (o.sampai && o.sampai < o.mulai) { $('#ppErr').textContent = 'Tanggal akhir tidak boleh sebelum tanggal mulai.'; $('#ppErr').hidden = false; return; }
      closeModal();
      optimistic({ keys: ['pegawai', 'riwayat'],
        apply: () => { S.data.pegawai = S.data.pegawai.map(x => x.ID_Pegawai === id ? Object.assign({}, x, { Status_Kepegawaian: 'PHL', Pensiun_Diperpanjang: 'Ya', Tgl_Perpanjangan: o.mulai, Tanggal_Akhir_Kontrak: o.sampai, Status_Sebelum_Pensiun: x.Pensiun_Diperpanjang === 'Ya' ? x.Status_Sebelum_Pensiun : x.Status_Kepegawaian, _pending: true }) : x); },
        okMsg: `${p.Nama_Lengkap} diperpanjang sebagai PHL.`,
        request: () => call('perpanjangPensiun', S.token, id, o),
        success: (r) => { S.data.pegawai = S.data.pegawai.map(x => x.ID_Pegawai === id ? r.data.pegawai : x); S.data.riwayat = S.data.riwayat.filter(x => x.ID_Pegawai !== id).concat(r.data.riwayat || []); } }).catch(() => { });
    };
  },
  'verifikasi': () => {
    const id = S.route.params.id, now = new Date().toISOString().slice(0, 19).replace('T', ' ');
    optimistic({ keys: ['pegawai'], apply: () => { S.data.pegawai = S.data.pegawai.map(x => x.ID_Pegawai === id ? Object.assign({}, x, { Diverifikasi_Oleh: S.data.user.nama, Tgl_Verifikasi: now }) : x); }, okMsg: 'Data pegawai diverifikasi.', request: () => call('verifikasiPegawai', S.token, id) }).catch(() => { });
  },
  'req-sel': (el) => { el.checked ? S.req.selected.add(el.dataset.id) : S.req.selected.delete(el.dataset.id); RENDER.pengajuan($('#page-pengajuan')); },
  'req-one': (el) => prosesReq([el.dataset.id], el.dataset.k),
  'req-batch': (el) => prosesReq(Array.from(S.req.selected), el.dataset.k),
  'lap-berkala': () => { Object.assign(S.lap, { jenis: 'bk', lingkup: 'tahun', tahun: new Date().getFullYear() }); go('laporan'); },
  'lap-pdf': (el) => exportLapPdf(el),
  'lap-print': () => printLaporan(),
  'lap-xlsx': () => exportLapXlsx(),
  'lap-quick': (el) => { const d = new Date(), k = el.dataset.k, Lp = S.lap;
    if (k === 'bulan') Object.assign(Lp, { lingkup: 'bulan', bulan: d.getMonth() + 1, tahun: d.getFullYear() });
    if (k === 'tahun') Object.assign(Lp, { lingkup: 'tahun', tahun: d.getFullYear() });
    if (k === 'bulanDepan') { const n = new Date(d.getFullYear(), d.getMonth() + 1, 1); Object.assign(Lp, { lingkup: 'bulan', bulan: n.getMonth() + 1, tahun: n.getFullYear() }); }
    if (k === 'tahunDepan') Object.assign(Lp, { lingkup: 'tahun', tahun: d.getFullYear() + 1 });
    RENDER.laporan($('#page-laporan')); },
  'snap-new': () => createSnapshot().catch(() => { }),
  'snap-pick': (el) => { S.lap.periode = el.dataset.per; S.lap.unit = el.dataset.unit; RENDER.laporan($('#page-laporan')); },
  'pdf': (el) => exportPdf(el),
  'xlsx': () => { const L = S.lap, rows = rekapRows(L.periode, L.unit); if (exportXlsx(rows, `Rekap_Pegawai_${L.unit === 'ALL' ? 'SemuaUnit' : unitName(L.unit).replace(/\W+/g, '')}_${L.periode}.xlsx`, L.perUnit, isSA() && L.tampilNik)) call('logEkspor', S.token, isSA() && L.tampilNik ? 'EXCEL_DATA_LENGKAP' : 'EXCEL_REKAP', { Periode: L.periode, Unit: L.unit, Baris: rows.length }).catch(() => { }); },
  'kirim-notif': (el) => { btnBusy(el, true, 'Mengirim…'); call('kirimNotifikasiSekarang', S.token).then(r => toast(r.message, 'ok')).catch(e => toast(e.message, 'err')).finally(() => btnBusy(el, false)); },
  'user-new': () => openUserDialog(null),
  'user-edit': (el) => openUserDialog(el.dataset.email),
  'user-reset': async (el) => {
    if (!await confirmDialog({ title: 'Reset kata sandi?', message: `Kata sandi sementara baru akan dibuat untuk <b>${esc(el.dataset.email)}</b>.`, okLabel: 'Reset' })) return;
    call('resetPasswordUser', S.token, el.dataset.email, false).then(r => { S.data.users = S.data.users.map(u => u.Email === el.dataset.email ? Object.assign({}, u, { Wajib_Ganti_Sandi: 'Ya' }) : u); persist(); rerender(); showTempPassword(el.dataset.email, r.data.tempPassword, false); }).catch(e => toast(e.message, 'err'));
  },
  'log-load': () => { LOGF.page = 1; loadLogs(); },
  'log-page': (el) => { LOGF.page = +el.dataset.p; loadLogs(); },
  'mtab': (el) => { S.masterTab = el.dataset.t; RENDER.master($('#page-master')); },
  'ntab': (el) => { S.notif.tab = el.dataset.t; S.notif.q = ''; $$('#page-notif .tab').forEach(t => t.classList.toggle('on', t.dataset.t === el.dataset.t)); paintNotif(); },
  'n-load': (el) => { btnBusy(el, true, 'Memuat…'); loadNotif(true).finally(() => btnBusy(el, false)); },
  'n-proses': (el) => nCall(el, 'prosesAntrianSekarang', [], 'Mengirim…').catch(() => { }),
  'n-aksi': (el) => { const ids = nSelected(); if (!ids.length) return toast('Pilih pesan terlebih dahulu.', 'warn'); nCall(el, 'antrianAksi', [ids, el.dataset.a]).catch(() => { }); },
  'n-var': (el) => { const t = $('#bPesan'), p = t.selectionStart || t.value.length; t.value = t.value.slice(0, p) + el.dataset.v + t.value.slice(p); t.focus(); t.dispatchEvent(new Event('input')); },
  'n-more': () => { S.notif.lim = (S.notif.lim || 100) + 100; paintNotif(); },
  'n-ids-clear': () => { S.notif.ids = null; paintNotif(); },
  'n-blast': (el) => {
    const judul = $('#bJudul').value.trim(), pesan = $('#bPesan').value.trim();
    if (!judul || !pesan) return toast('Judul dan isi pesan wajib diisi.', 'warn');
    const sasaran = { unit: $('#bUnit').value, kategori: $('#bKat').value, status: $('#bStatus').value, jabatan: $('#bJab').value, ids: S.notif.ids || [] };
    confirmDialog({ title: 'Jadwalkan blast WhatsApp?', message: `Pesan <b>${esc(judul)}</b> akan dikirim bertahap ke pegawai sesuai filter. Lanjutkan?`, okLabel: 'Ya, jadwalkan' }).then(ok => {
      if (!ok) return; nCall(el, 'buatBlast', [{ judul, pesan, sasaran }], 'Menjadwalkan…').then(r => { const d = r.data.dilewati; if (d.optOut + d.nomor + d.tidakTerdaftar) toast(`Dilewati: ${d.optOut} opt-out, ${d.nomor} nomor tidak valid, ${d.tidakTerdaftar} tidak terdaftar WA.`, 'warn'); S.notif.ids = null; paintNotif(); }).catch(() => { });
    });
  },
  'n-blast-stop': (el) => confirmDialog({ title: 'Hentikan blast?', message: 'Pesan yang belum terkirim akan dibatalkan.', okLabel: 'Hentikan', danger: true }).then(ok => ok && nCall(el, 'hentikanBlast', [el.dataset.id]).catch(() => { })),
  'n-sync': (el) => nCall(el, 'crmSinkron', [], 'Menyinkronkan…').catch(() => { }),
  'n-cekwa': (el) => { const ids = nSelected(); if (!ids.length) return toast('Pilih kontak (maks. 50).', 'warn'); nCall(el, 'crmCekWA', [ids.slice(0, 50)], 'Mengecek…').catch(() => { }); },
  'n-optout': (el) => {
    const ids = nSelected(); if (!ids.length) return toast('Pilih kontak terlebih dahulu.', 'warn');
    const K = S.notif.data.kontak, rows = ids.map(id => { const k = K.find(x => x.KontakID === id); return { KontakID: id, OptOut: k && k.OptOut === 'Ya' ? 'Tidak' : 'Ya' }; });
    nCall(el, 'crmUpdate', [rows]).catch(() => { });
  },
  'n-tag': (el) => {
    const ids = nSelected(); if (!ids.length) return toast('Pilih kontak terlebih dahulu.', 'warn');
    confirmDialog({ title: 'Beri tag kontak', message: `Tag untuk ${ids.length} kontak (pisahkan koma). Tag lama diganti.`, okLabel: 'Simpan tag', input: { label: 'Tag', placeholder: 'mis. panitia-PPDB, wali-kelas' } })
      .then(v => { if (v === null) return; nCall(el, 'crmUpdate', [ids.map(id => ({ KontakID: id, Tag: v === true ? '' : v }))]).catch(() => { }); });
  },
  'n-riwayat': (el) => {
    const k = S.notif.data.kontak.find(x => x.KontakID === el.dataset.id) || {};
    openModal({ title: 'Riwayat interaksi — ' + (k.Nama || ''), wide: true, body: `<div id="rwBox"><div class="sk"></div></div><hr><div class="grid c3"><div class="field"><label for="rwKanal">Kanal</label><select id="rwKanal" class="select input"><option>Telepon</option><option>WA</option><option>Tatap muka</option><option>Email</option></select></div><div class="field"><label for="rwArah">Arah</label><select id="rwArah" class="select input"><option>Keluar</option><option>Masuk</option></select></div></div><div class="field"><label for="rwIsi">Catatan interaksi</label><textarea id="rwIsi" class="input" rows="3"></textarea></div><div class="field"><label for="rwCat">Catatan kontak (tetap)</label><textarea id="rwCat" class="input" rows="2">${esc(k.Catatan || '')}</textarea></div>`,
      foot: `<button class="btn btn-outline" data-close-modal>Tutup</button><button class="btn btn-primary" id="rwSave">Simpan</button>` });
    call('crmRiwayat', S.token, el.dataset.id).then(r => { const b = $('#rwBox'); if (b) b.innerHTML = r.data.length ? `<ul class="timeline">${r.data.map(x => `<li><b>${esc(x.Kanal)} • ${esc(x.Arah)}</b> <span class="caption muted">${esc(fmtDateTime(x.Tanggal))} • ${esc(x.Oleh)}</span><div class="caption" style="white-space:pre-line">${esc(x.Ringkasan)}</div></li>`).join('')}</ul>` : emptyState('bi-chat', 'Belum ada interaksi'); }).catch(e => toast(e.message, 'err'));
    $('#rwSave').onclick = () => {
      const jobs = [], isi = $('#rwIsi').value.trim(), cat = $('#rwCat').value;
      if (isi) jobs.push(call('crmInteraksi', S.token, { KontakID: el.dataset.id, Kanal: $('#rwKanal').value, Arah: $('#rwArah').value, Ringkasan: isi }));
      if (cat !== (k.Catatan || '')) jobs.push(call('crmUpdate', S.token, [{ KontakID: el.dataset.id, Catatan: cat }]));
      if (!jobs.length) return closeModal();
      btnBusy($('#rwSave'), true, 'Menyimpan…');
      Promise.all(jobs).then(() => { closeModal(); toast('Tersimpan.', 'ok'); loadNotif(true); }).catch(e => { toast(e.message, 'err'); btnBusy($('#rwSave'), false); });
    };
  },
  'n-tok': (el) => { const v = $('#cTok').value.trim(); if (!v) return toast('Tempel token terlebih dahulu.', 'warn'); nCall(el, 'saveRahasia', ['FONNTE_TOKEN', v], 'Menyimpan…').then(() => { const t = $('#cTok'); if (t) t.value = ''; }).catch(() => { }); },
  'n-tok-del': (el) => confirmDialog({ title: 'Hapus token Fonnte?', message: 'Pengiriman WA akan berhenti sampai token baru diisi.', okLabel: 'Hapus', danger: true }).then(ok => ok && nCall(el, 'saveRahasia', ['FONNTE_TOKEN', '__HAPUS__']).catch(() => { })),
  'n-uji': (el) => { const t = $('#uTujuan').value.trim(); if (!t) return toast('Isi nomor/email tujuan.', 'warn'); nCall(el, 'kirimUjiNotif', [{ kanal: $('#uKanal').value, tujuan: t }], 'Mengirim…').catch(() => { }); },
  'n-darurat': (el) => { const v = $('#dBaru').value; if (v.length < 12 || !/\d/.test(v) || !/[A-Za-z]/.test(v)) return toast('Minimal 12 karakter, memuat huruf dan angka.', 'warn'); nCall(el, 'rotasiDarurat', [v], 'Merotasi…').then(() => { const d = $('#dBaru'); if (d) d.value = ''; }).catch(() => { }); },
  'n-m-reset': (el) => { const d = el.closest('details'), M = S.notif.data.matriks[el.dataset.k]; $('[data-m="pesan"]', d).value = M.bawaanPesan; $('[data-m="subjek"]', d).value = M.bawaanSubjek; },
  'n-cfg': (el) => {
    const matriks = {}; $$('#nBody details[data-ev]').forEach(d => { matriks[d.dataset.ev] = { wa: $('[data-m="wa"]', d).checked, email: $('[data-m="email"]', d).checked, subjek: $('[data-m="subjek"]', d).value, pesan: $('[data-m="pesan"]', d).value }; });
    nCall(el, 'saveNotifConfig', [{ waAktif: $('#cWa').checked, emailAktif: $('#cEm').checked, batch: +$('#cBatch').value, jeda: +$('#cJeda').value, hariPengingat: $('#cHari').value, hariPensiun: $('#cPens').value, appUrl: $('#cUrl').value, matriks }], 'Menyimpan…').catch(() => { });
  },
  'cari-wa': () => { const rows = cariRows(); if (!rows.length) return toast('Tidak ada hasil pencarian.', 'warn'); S.notif.ids = rows.map(r => r.p.ID_Pegawai); S.notif.tab = 'blast'; go('notif'); toast(`${rows.length} pegawai dijadikan sasaran blast.`, 'ok'); },
  'm-add': () => { const def = MASTER_DEF[S.masterTab]; const tr = document.createElement('tr'); tr.dataset.mid = ''; tr.innerHTML = def.cols.map(c => `<td>${mCell(c[0], c[0] === 'Hak_Berkala' || c[0] === 'Berkontrak' ? 'Tidak' : '', false)}</td>`).join('') + '<td><select class="select input" data-mc="Status"><option>Aktif</option><option>Nonaktif</option></select></td><td>Baru</td>'; $('#mBody').appendChild(tr); $('input', tr).focus(); },
  'm-save': () => saveMasterTab(),
  'kop-hapus': (el) => confirmDialog({ title: el.dataset.j === 'header' ? 'Hapus header surat?' : 'Hapus logo?', message: el.dataset.j === 'header' ? 'Kop kembali memakai Cara 2 (logo + teks).' : 'Kop akan memakai lambang bawaan.', okLabel: 'Hapus', danger: true }).then(ok => {
    if (!ok) return; const j = el.dataset.j;
    optimistic({ keys: ['settings'], apply: () => { S.kopImg = Object.assign({}, S.kopImg, { [j]: '' }); if (j === 'header') S.data.settings.Kop_Mode = 'logo'; S.data.settings[j === 'header' ? 'Kop_Header_File_ID' : 'Logo_File_ID'] = ''; },
      request: () => call('hapusKop', S.token, j), success: (r) => { S.data.settings = r.data.settings; toast(r.message, 'ok'); } }).catch(() => ensureKopImg(true));
  }),
  'angkat-usul': () => openAngkat([]),
  'angkat-satu': (el) => openAngkat([el.dataset.id]),
  'angkat-oto': (el) => jalankanAngkatOtomatis(el),
  'ang-save': () => {
    const o = {}; $$('#angSet [data-ang]').forEach(i => o[i.dataset.ang] = i.value.trim());
    const m = Number(o.Masa_Pengangkatan_Tetap); if (!(m >= 1 && m <= 40)) return toast('Masa kerja harus 1–40 tahun.', 'warn');
    o.Masa_Pengangkatan_Tetap = String(Math.round(m));
    optimistic({ keys: ['settings'], apply: () => Object.assign(S.data.settings, o), okMsg: 'Pengaturan pengangkatan disimpan.', request: () => call('saveSettings', S.token, o) }).then(() => rerender()).catch(() => { });
    rerender();
  },
  'ang-xlsx': () => {
    if (!window.XLSX) { toast('Pustaka Excel belum termuat.', 'err'); return; }
    const rows = angOtoRows(); if (!rows.length) { toast('Tidak ada data untuk diekspor.', 'warn'); return; }
    const n = masaAngkat(), ket = { layak: 'Sudah memenuhi ' + n + ' th', tahun: 'Genap tahun ini', belum: 'Belum memenuhi', tmt: 'Tahun masuk kosong' };
    const ws = sheetFromJson(rows.map((c, i) => ({ 'No': i + 1, 'NRP': nrpOnly(c.p.NRP_NRK), 'Nama': c.p.Nama_Lengkap, 'Unit': unitName(c.p.Unit_ID), 'Jabatan': jabName(c.p.Jabatan_ID), 'Status Saat Ini': c.p.Status_Kepegawaian, 'Diangkat Menjadi': ANGKAT_KE[c.p.Status_Kepegawaian], 'Tahun Masuk Kerja': thn(c.p.Tanggal_Mulai_Kerja), 'Masa Kerja': c.mk.teks || '', ['Genap ' + n + ' Tahun']: c.s ? c.s.tanggal : '', 'Keterangan': ket[c.kat] })));
    ws['!cols'] = [5, 14, 30, 18, 22, 10, 10, 14, 18, 14, 20].map(w => ({ wch: w }));
    const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, 'Pengangkatan GT KT');
    XLSX.writeFile(wb, `Pengangkatan_GT_KT_${n}th_${todayIso()}.xlsx`);
    call('logEkspor', S.token, 'EXCEL_PENGANGKATAN', { Baris: rows.length }).catch(() => { });
  },
  'st-save': () => { const o = {}; $$('[data-st]').forEach(i => o[i.dataset.st] = i.value.trim()); optimistic({ keys: ['settings'], apply: () => Object.assign(S.data.settings, o), okMsg: 'Pengaturan disimpan.', request: () => call('saveSettings', S.token, o) }).catch(() => { }); },
  'imp-scan': (el) => {
    const src = $('#impSrc').value.trim(); if (!src) { toast('Isi URL/ID spreadsheet sumber.', 'warn'); return; }
    btnBusy(el, true, 'Membaca…');
    call('scanSumber', S.token, src).then(r => { S.imp = { source: src, meta: r.data, sheet: r.data.sheets[0] && r.data.sheets[0].name }; RENDER.master($('#page-master')); }).catch(e => toast(e.message, 'err')).finally(() => btnBusy(el, false));
  },
  'imp-run': async (el) => {
    const I = S.imp, dry = !!el.dataset.dry;
    Object.assign(I, { sheet: $('#impSheet').value, unitDefault: $('#impUnit').value, buatMaster: $('#impMaster').checked, overwrite: $('#impOver').checked });
    if (!dry && !await confirmDialog({ title: 'Jalankan import?', message: `Data dari sheet <b>${esc(I.sheet)}</b> akan ditulis ke database. Aman diulang — data yang sama tidak akan dobel.`, okLabel: 'Jalankan import' })) return;
    btnBusy(el, true, dry ? 'Memindai…' : 'Mengimpor…');
    call('importPegawai', S.token, { source: I.source, sheet: I.sheet, dryRun: dry, overwrite: I.overwrite, buatMaster: I.buatMaster, unitDefault: I.unitDefault })
      .then(r => { I.result = r.data; toast(r.message, 'ok'); if (!dry) refreshData(); RENDER.master($('#page-master')); })
      .catch(e => toast(e.message, 'err')).finally(() => btnBusy(el, false));
  },
  'imp-template': () => {
    if (!window.XLSX) { toast('Pustaka Excel belum termuat.', 'err'); return; }
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['NRP/NRK', 'Nama Lengkap', 'L/P', 'NIK', 'Email', 'Unit Kerja', 'Jabatan', 'Status Kepegawaian', 'TMT', 'Akhir Kontrak', 'JP', 'Pendidikan Terakhir', 'Tempat Lahir', 'Tanggal Lahir', 'Alamat', 'Telepon', 'Golongan'], ['', 'Contoh Nama, S.Pd.', 'P', "'3175000000000000", '', 'SD', 'Guru Kelas', 'GT', '01/07/2018', '', 'S1', 'S1 PAUD', 'Jakarta', '31/01/1990', 'Jl. …', "'081234567890", 'III/a']]), 'Pegawai');
    XLSX.writeFile(wb, 'Templat_Import_Pegawai.xlsx'); toast('Unggah templat ke Google Drive lalu buka sebagai Google Sheets sebelum diimpor.', 'info');
  },
  'cari-preset': (el) => { const x = CARI_PRESET.find(c => c[0] === el.dataset.k); S.cari = Object.assign({}, CARI_KOSONG, x[2], lockedUnit() ? { unit: lockedUnit() } : {}); RENDER.cari($('#page-cari')); },
  'cari-reset': () => { S.cari = Object.assign({}, CARI_KOSONG, { unit: lockedUnit() }); RENDER.cari($('#page-cari')); },
  'cari-clear': (el) => { const k = el.dataset.k; if (k === 'unit' && lockedUnit()) return; if (k === 'mk') { S.cari.mkMin = ''; S.cari.mkMax = ''; } else S.cari[k] = ''; RENDER.cari($('#page-cari')); },
  'cari-more': () => { S.cari.limit += 100; paintCari(); },
  'cari-xlsx': () => {
    if (!window.XLSX) { toast('Pustaka Excel belum termuat.', 'err'); return; }
    const rows = cariRows(); if (!rows.length) { toast('Tidak ada data untuk diekspor.', 'warn'); return; }
    const ws = sheetFromJson(cariExportRows(rows)); ws['!cols'] = [4, 16, 30, 4, 18, 24, 12, 8, 10, 10, 20, 13, 12, 14, 12, 6, 8, 12, 18, 14, 8, 14, 10].map(w => ({ wch: w }));
    const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, 'Hasil Pencarian');
    const krit = $$('#crChips .chip').map(c => c.textContent.trim()); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['Kriteria pencarian'], ...(krit.length ? krit : ['(semua pegawai)']).map(k => [k]), [''], ['Dicetak', todayIso() + ' oleh ' + S.data.user.nama]]), 'Kriteria');
    XLSX.writeFile(wb, `Pencarian_Pegawai_${todayIso()}.xlsx`);
    call('logEkspor', S.token, 'EXCEL_PENCARIAN', { Baris: rows.length, Kriteria: krit.join('; ') }).catch(() => { });
  },
  'cari-print': () => { S.cari.limit = 100000; paintCari(); document.body.classList.add('print-cari'); setTimeout(() => { window.print(); document.body.classList.remove('print-cari'); }, 150); },
  'imp2-template': () => buildTemplate(),
  'imp2-reset': () => { S.imp2 = null; RENDER.impor($('#page-impor')); },
  'imp2-run': (el) => runImport2(el),
  'pal-open': (el) => { closePalette(); S.profilTab = 'pribadi'; go('profil', { id: el.dataset.id }); }
};
function toRekap(p) { return { ...jadwalFields(p), NRP_NRK: p.NRP_NRK, Nama_Lengkap: p.Nama_Lengkap, Jenis_Kelamin: p.Jenis_Kelamin, NIK: p.NIK, Unit: unitName(p.Unit_ID), Jabatan: jabName(p.Jabatan_ID), Status_Kepegawaian: p.Status_Kepegawaian, Tanggal_Mulai_Kerja: p.Tanggal_Mulai_Kerja, Masa_Kerja: masaKerja(p.Tanggal_Mulai_Kerja).teks, Jenjang_JP: p.Jenjang_JP, Tempat_Lahir: p.Tempat_Lahir, Tanggal_Lahir: p.Tanggal_Lahir, Usia: usia(p.Tanggal_Lahir) }; }

function bindEvents() {
  document.addEventListener('click', (e) => {
    if (e.target.closest('.skip-link')) { e.preventDefault(); $('#main').focus(); return; }
    const nav = e.target.closest('[data-nav]');
    if (nav) {
      e.preventDefault();
      const n = nav.dataset.nav;
      if (n === 'more') { openDrawer(); return; }
      const un = nav.dataset.unit;
      if (n === 'form') { go('form', un ? { fresh: true, unit: un } : { fresh: !store.get('simpeg_draft', null, true) }); return; }
      if (n === 'profil') { go('profil', { id: S.data.user.idPegawai }); return; }
      if (nav.classList.contains('nav-unit') && S.route.page === 'pegawai' && S.list.unit === un && S.ui.navOpen.u[un]) { S.ui.navOpen.u[un] = false; renderNav(); return; }
      go(n, un !== undefined ? { unit: un } : {}); return;
    }
    const tr = e.target.closest('[data-tree]');
    if (tr) {
      const k = tr.dataset.tree, NO = S.ui.navOpen || (S.ui.navOpen = { master: true, u: {} });
      if (k === 'master') NO.master = !NO.master; else if (k === 'angkat') NO.angkat = NO.angkat === false; else NO.u[k] = !NO.u[k];
      store.set('simpeg_ui', S.ui); renderNav(); return;
    }
    const a = e.target.closest('[data-act]');
    if (a && ACT[a.dataset.act]) {
      if (a.tagName === 'TR' && e.target.closest('button, input, a, label')) return; // klik tombol di dalam baris
      e.preventDefault !== undefined && a.tagName !== 'INPUT' && e.preventDefault();
      ACT[a.dataset.act](a, e); return;
    }
    if (e.target.closest('[data-close-modal]') || e.target.id === 'modalBackdrop') { closeModal(); return; }
    if (e.target.id === 'paletteBackdrop') { closePalette(); return; }
    const sort = e.target.closest('[data-sort]');
    if (sort) { const k = sort.dataset.sort; S.list.dir = S.list.sort === k ? -S.list.dir : 1; S.list.sort = k; renderPegawaiTable(); return; }
    const tp = e.target.closest('[data-toggle-pass]');
    if (tp) { const i = document.getElementById(tp.dataset.togglePass); i.type = i.type === 'password' ? 'text' : 'password'; tp.innerHTML = `<i class="bi ${i.type === 'password' ? 'bi-eye' : 'bi-eye-slash'}"></i>`; return; }
    if (!e.target.closest('.user-menu')) { $('#userDropdown').hidden = true; $('#btnUser').setAttribute('aria-expanded', 'false'); }
  });
  document.addEventListener('change', (e) => {
    const t = e.target;
    if (t.dataset.cari) { S.cari[t.dataset.cari] = t.value; S.cari.limit = 50; paintCari(); return; }
    if (t.dataset.kopfile) { uploadKopFile(t.dataset.kopfile, t.files[0]); t.value = ''; return; }
    if (t.name === 'kopMode') { const o = { Kop_Mode: t.value }; optimistic({ keys: ['settings'], apply: () => Object.assign(S.data.settings, o), okMsg: t.value === 'header' ? 'Kop memakai Cara 1 (header surat).' : 'Kop memakai Cara 2 (logo + teks).', request: () => call('saveSettings', S.token, o) }).catch(() => { }); RENDER.master($('#page-master')); return; }
    if (t.dataset.filter) { S.list[t.dataset.filter] = t.value; S.list.page = 1; if (t.dataset.filter === 'unit') { if (t.value) expandTreeFor(t.value); S.route.params = { unit: t.value }; renderNav(); RENDER.pegawai($('#page-pegawai')); } else renderPegawaiTable(); return; }
    if (t.dataset.f) { onFormInput(t); return; }
    if (t.dataset.file) { const f = t.files[0]; if (!f) return; if (f.size > 5 * 1024 * 1024) { toast('Ukuran berkas maksimal 5 MB.', 'err'); return; } S.form.files[t.dataset.file] = f; RENDER.form($('#page-form')); return; }
    if (t.id === 'impSheet' && S.imp) { S.imp.sheet = t.value; RENDER.master($('#page-master')); }
  });
  document.addEventListener('input', (e) => { if (e.target.dataset.f && e.target.type !== 'radio' && e.target.tagName !== 'SELECT') onFormInput(e.target); });
  document.addEventListener('focusout', (e) => { if (e.target.dataset && e.target.dataset.f && S.form) onFormBlur(e.target); });
  document.addEventListener('submit', (e) => {
    if (e.target.id === 'pgForm') { e.preventDefault(); submitForm(); }
    if (e.target.id === 'loginForm') { e.preventDefault(); const em = $('#loginEmail').value.trim(), pw = $('#loginPass').value; if (!em || !pw) { $('#loginError').textContent = 'Email dan kata sandi wajib diisi.'; $('#loginError').hidden = false; return; } doLogin(em, pw); }
  });
  document.addEventListener('keydown', (e) => {
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'k' && S.data) { e.preventDefault(); openPalette(); }
    if (e.key === 'Escape') { if (!$('#paletteBackdrop').hidden) closePalette(); else closeModal(); closeDrawer(); }
    if (!$('#paletteBackdrop').hidden && ['ArrowDown', 'ArrowUp', 'Enter'].includes(e.key)) {
      const items = $$('.palette-item', $('#paletteList')); if (!items.length) return;
      if (e.key === 'Enter') { e.preventDefault(); items[palIdx].click(); return; }
      e.preventDefault(); palIdx = (palIdx + (e.key === 'ArrowDown' ? 1 : -1) + items.length) % items.length;
      items.forEach((it, i) => it.classList.toggle('on', i === palIdx)); items[palIdx].scrollIntoView({ block: 'nearest' });
    }
  });
  $('#paletteInput').addEventListener('input', debounce(e => paintPalette(e.target.value), 60));
  $('#btnSearch').onclick = openPalette;
  $('#btnTheme').onclick = toggleTheme;
  $('#btnDrawer').onclick = openDrawer;
  $('#scrim').onclick = closeDrawer;
  $('#btnCollapse').onclick = () => { S.ui.mini = !S.ui.mini; document.body.classList.toggle('nav-mini', S.ui.mini); saveUi(); };
  $('#globalUnit').onchange = (e) => { S.ui.unit = e.target.value; saveUi(); S.list.page = 1; rerender(); };
  $('#btnBell').onclick = () => { if (role() === ROLE.PEGAWAI) { go('pengajuan'); return; } if (canEdit() && pendingCount() && !computeAlerts().items.length) { go('pengajuan'); return; } go('dashboard'); setTimeout(() => $('#alertsCard') && $('#alertsCard').scrollIntoView({ behavior: 'smooth' }), 50); };
  $('#btnUser').onclick = (e) => { e.stopPropagation(); const d = $('#userDropdown'); d.hidden = !d.hidden; $('#btnUser').setAttribute('aria-expanded', String(!d.hidden)); };
  $('#userDropdown').onclick = (e) => {
    const b = e.target.closest('button'); if (!b) return; $('#userDropdown').hidden = true;
    ({ 'logout': () => doLogout(false), 'logout-all': () => doLogout(true), 'ganti-sandi': () => openChangePassword(false), 'refresh': () => refreshData().then(() => toast('Data dimuat ulang.', 'ok')), 'profil-saya': () => go('profil', { id: S.data.user.idPegawai }) })[b.dataset.act]();
  };
  $('#demoBtn').onclick = () => { $('#loginEmail').value = 'superadmin@demo.id'; $('#loginPass').value = 'demo1234'; doLogin('superadmin@demo.id', 'demo1234'); };
  window.addEventListener('resize', debounce(() => { if (S.route.page === 'form') RENDER.form($('#page-form')); }, 250));
}

// ════════════════════════ 19. MODE DEMO (tanpa server GAS) ════════════════════════
/* Dipakai otomatis bila halaman dibuka di luar Apps Script (pratinjau lokal).
   Meniru kontrak respons server. Tidak aktif saat berjalan sebagai Web App GAS. */
const Demo = (() => {
  let seed = 7; const rnd = () => (seed = (seed * 16807) % 2147483647) / 2147483647;
  const pick = (a) => a[Math.floor(rnd() * a.length)];
  const NAMA_L = ['Ahmad Fauzi', 'Hendra Wijaya', 'Muhammad Rizki', 'Budi Santoso', 'Dedi Kurniawan', 'Agus Salim', 'Rahmat Hidayat', 'Fajar Ramadhan', 'Imam Syafii', 'Yusuf Maulana', 'Hasan Basri', 'Arif Setiawan', 'Rudi Hartono', 'Zainal Abidin', 'Irfan Hakim'];
  const NAMA_P = ['Siti Rahmawati', 'Fatimah Zahra', 'Nurul Hidayah', 'Dewi Anggraini', 'Aisyah Putri', 'Rina Marlina', 'Khadijah Nur', 'Sri Wahyuni', 'Lestari Handayani', 'Maryam Salsabila', 'Ummu Kultsum', 'Annisa Fitri', 'Ratna Sari', 'Halimah Sadiyah', 'Zulfa Amalia', 'Yuliana Dewi', 'Nadia Safitri'];
  const GELAR = [', S.Pd.', ', S.Pd.I.', ', S.Ag.', ', S.E.', ', A.Md.', '', ', S.Kom.', ', M.Pd.'];
  const KOTA = ['Jakarta', 'Bogor', 'Bekasi', 'Depok', 'Bandung', 'Tangerang', 'Cirebon', 'Garut'];
  const units = [['UN-TK', 'TK', 'TK'], ['UN-SD', 'SD', 'SD'], ['UN-SMP', 'SMP', 'SMP'], ['UN-SMA', 'SMA', 'SMA'], ['UN-SMK1', 'SMK1', 'SMK-1'], ['UN-SMK2', 'SMK2', 'SMK-2'],
    ['UN-SMPBKS1', 'SMPB1', 'SMP Bekasi-1'], ['UN-SMPBKS2', 'SMPB2', 'SMP Bekasi-2'], ['UN-SMABKS1', 'SMAB1', 'SMA Bekasi-1'], ['UN-SMABKS2', 'SMAB2', 'SMA Bekasi-2'], ['UN-NONPEND', 'NONPEN', 'Non-Pendidikan']].map(u => ({ ID_Unit: u[0], Kode_Unit: u[1], Nama_Unit: u[2], Status: 'Aktif' }));
  const status = [['GT', 'Guru Tetap', 'Tidak', 'Ya'], ['KT', 'Karyawan Tetap', 'Tidak', 'Ya'], ['GTT', 'Guru Tidak Tetap', 'Ya', 'Tidak'], ['KTT', 'Karyawan Tidak Tetap', 'Ya', 'Tidak'], ['PHL', 'Pekerja Harian Lepas', 'Ya', 'Tidak']].map(x => ({ Kode: x[0], Nama_Status: x[1], Berkontrak: x[2], Status: 'Aktif', Hak_Berkala: x[3] }));
  const jab = [['JB-KEPSEK', 'Kepala Sekolah', 'Guru'], ['JB-WAKASEK', 'Wakil Kepala Sekolah', 'Guru'], ['JB-GURUKLS', 'Guru Kelas', 'Guru'], ['JB-GURUPDP', 'Guru Pendamping', 'Guru'], ['JB-TU', 'Staf Tata Usaha', 'Karyawan'], ['JB-ADM', 'Tenaga Administrasi', 'Karyawan'], ['JB-SARPRAS', 'Staf Sarana & Prasarana', 'Karyawan'], ['JB-SATPAM', 'Petugas Keamanan', 'Karyawan'], ['JB-KEBERSIHAN', 'Petugas Kebersihan', 'Karyawan']].map(x => ({ ID_Jabatan: x[0], Nama_Jabatan: x[1], Kategori: x[2], Status: 'Aktif' }));
  const today = todayIso(), pegawai = [], dokumen = [], riwayat = [], pengajuan = [];
  const sekolah = units.map(u => u.ID_Unit);
  const plan = [].concat(...sekolah.map((u, n) => [[u, 'JB-KEPSEK', 'GT'], [u, 'JB-WAKASEK', 'GT']].concat(Array.from({ length: 4 + (n % 4) }, (_, i) => [u, i % 3 ? 'JB-GURUKLS' : 'JB-GURUPDP', i % 4 === 3 ? 'GTT' : 'GT'])).concat([[u, 'JB-TU', n % 2 ? 'KTT' : 'KT'], [u, 'JB-KEBERSIHAN', 'PHL']])));
  const used = new Set(); let nrpSeq = {};
  plan.forEach((pl, i) => {
    const jk = pl[1].startsWith('JB-GURU') || pl[1] === 'JB-KEPSEK' ? (rnd() < .85 ? 'P' : 'L') : (rnd() < .3 ? 'P' : 'L');
    let nm, tries = 0; do { nm = pick(jk === 'L' ? NAMA_L : NAMA_P); } while (used.has(nm) && tries++ < 25); used.add(nm);
    const nama = (pl[1] === 'JB-KEPSEK' && rnd() < .5 ? (jk === 'L' ? 'H. ' : 'Hj. ') : '') + nm + pick(GELAR);
    const th = 2004 + Math.floor(rnd() * 22), mulai = `${Math.min(th, 2026)}-${pad2(1 + Math.floor(rnd() * 12))}-01`;
    const lahir = `${(i % 9 === 4 ? 1966 : 1962) + Math.floor(rnd() * (i % 9 === 4 ? 3 : 40))}-${pad2(1 + Math.floor(rnd() * 12))}-${pad2(1 + Math.floor(rnd() * 28))}`;
    const kode = units.find(u => u.ID_Unit === pl[0]).Kode_Unit, y = mulai.slice(0, 4); nrpSeq[kode + y] = (nrpSeq[kode + y] || 0) + 1;
    const kontrak = ['GTT', 'KTT'].includes(pl[2]) ? addDays(today, Math.floor(rnd() * 200) - 10) : '';
    const id = 'PG-DEMO' + pad2(i + 1);
    pegawai.push({ ID_Pegawai: id, NRP_NRK: `${kode}-${y}-${String(nrpSeq[kode + y]).padStart(4, '0')}`, Nama_Lengkap: nama, Jenis_Kelamin: jk, NIK: '3' + String(Math.floor(rnd() * 1e15)).padStart(15, '0'), Email: nm.toLowerCase().replace(/\W+/g, '.') + '@pbsoedirman.sch.id',
      Unit_ID: pl[0], Jabatan_ID: pl[1], Status_Kepegawaian: pl[2], Tanggal_Mulai_Kerja: tmk(mulai > today ? '2025-07-01' : mulai), Tanggal_Akhir_Kontrak: kontrak, Jenjang_JP: pl[1].startsWith('JB-GURU') || pl[1] === 'JB-KEPSEK' || pl[1] === 'JB-WAKASEK' ? pick(['S1', 'S1', 'S1', 'S2']) : pick(['SMA', 'SMA', 'SMP', 'D3', 'S1']), Pendidikan_Terakhir: pick(['S1 PAUD — UNJ', 'S1 PGSD — UIN Jakarta', 'S2 Manajemen Pendidikan Islam', 'D3 Administrasi', 'SMA']),
      Tempat_Lahir: pick(KOTA), Tanggal_Lahir: lahir, TMT_Tetap: ['GT', 'KT'].includes(pl[2]) && i % 3 === 0 && th < 2024 ? `${th + 2}-07-01` : '',  Pangkat_Golongan: '', Alamat: `Jl. Kalisari Raya No. ${1 + Math.floor(rnd() * 90)}, Pasar Rebo, Jakarta Timur`, Telepon: '08' + String(1100000000 + Math.floor(rnd() * 8e8)), Status_Aktif: i % 17 === 16 ? 'Nonaktif' : 'Aktif',
      Folder_Drive_ID: '', Foto_File_ID: '', Diverifikasi_Oleh: rnd() < .6 ? 'Kepala Unit' : '', Tgl_Verifikasi: '', Dibuat: '2026-01-02 08:00:00', Diperbarui: '2026-11-10 09:00:00' });
    riwayat.push({ ID_Riwayat: 'RJ' + i, ID_Pegawai: id, Jabatan: jab.find(j => j.ID_Jabatan === pl[1]).Nama_Jabatan, Unit: units.find(u => u.ID_Unit === pl[0]).Nama_Unit, No_SK: `${pad2(i + 1)}/YMPBS/SK/${y}`, Tgl_Mulai: mulai, Tgl_Selesai: '' });
    ['KTP', 'SK Pengangkatan', 'Ijazah', 'Foto'].forEach((j, k) => { if (rnd() < .82) dokumen.push({ ID_Dokumen: `DK${i}_${k}`, ID_Pegawai: id, Jenis: j, Nama_File: `${j} - ${nm}.pdf`, File_ID: 'demo', Mime: j === 'Foto' ? 'image/png' : 'application/pdf', Ukuran: 200000 + Math.floor(rnd() * 2e6), Berlaku_Sampai: j === 'SK Pengangkatan' && rnd() < .2 ? addDays(today, Math.floor(rnd() * 40)) : '', Diunggah_Oleh: 'admin@demo.id', Tgl_Unggah: '2026-03-01 10:00:00' }); });
  });
  [[2, { Telepon: '081299887766' }, 'Nomor WhatsApp lama hilang.'], [3, { Alamat: 'Kompleks Griya Asri Blok B3 No. 12, Kalisari, Jakarta Timur' }, 'Pindah domisili sesuai KTP baru.'], [22, { Pendidikan_Terakhir: 'S2 Manajemen Pendidikan Islam — UIN Jakarta', Jenjang_JP: 'S2' }, 'Telah lulus magister semester genap 2025/2026.']].forEach((x, k) => {
    const p = pegawai[x[0]], lama = {}; Object.keys(x[1]).forEach(f => lama[f] = p[f]);
    pengajuan.push({ ID_Pengajuan: 'REQ-2026-08' + (91 + k), ID_Pegawai: p.ID_Pegawai, Diajukan_Oleh: p.Email, Tgl_Ajuan: addDays(today, -k) + ' 08:45:00', Kategori: k === 2 ? 'Pendidikan' : 'Alamat & Kontak', Data_Lama: JSON.stringify(lama), Data_Baru: JSON.stringify(x[1]), Alasan: x[2], Lampiran_File_ID: '', Status: 'Menunggu', Diproses_Oleh: '', Tgl_Proses: '', Catatan: '' });
  });
  pengajuan.push({ ID_Pengajuan: 'REQ-2026-0872', ID_Pegawai: pegawai[8].ID_Pegawai, Diajukan_Oleh: pegawai[8].Email, Tgl_Ajuan: addDays(today, -3) + ' 09:00:00', Kategori: 'Alamat & Kontak', Data_Lama: JSON.stringify({ Telepon: '081200000000' }), Data_Baru: JSON.stringify({ Telepon: pegawai[8].Telepon }), Alasan: 'Ganti nomor.', Status: 'Disetujui', Diproses_Oleh: 'Super Admin', Tgl_Proses: addDays(today, -2) + ' 09:12:00', Catatan: 'Sesuai.' });
  // Contoh: 2 pegawai yang sudah melewati usia pensiun dan diperpanjang sebagai PHL
  pegawai.filter(p => p.Status_Aktif === 'Aktif').slice(10, 12).forEach((p, i) => { const batas = /GURU|KEPSEK|WAKASEK/.test(p.Jabatan_ID) || /^GT/.test(p.Status_Kepegawaian) ? 60 : 58;
    p.Tanggal_Lahir = `${+today.slice(0, 4) - batas - 1 - i}-0${3 + i}-1${i}`; p.Pensiun_Diperpanjang = 'Ya'; p.Status_Sebelum_Pensiun = p.Status_Kepegawaian; p.Status_Kepegawaian = 'PHL';
    p.Tgl_Perpanjangan = `${+today.slice(0, 4) - 1 - i}-0${3 + i}-1${i}`; p.Tanggal_Akhir_Kontrak = `${+today.slice(0, 4) + 1}-06-30`; });
  const snapshots = ['2026-06-01', '2026-07-01', '2026-08-01', '2026-09-01', '2026-10-01', '2026-11-01'].map((p, i) => ({ ID_Snapshot: 'SN' + i, Periode: p, Unit_ID: 'ALL', Total: 84 + i * 2, Ringkasan: '{}', Dibuat_Oleh: 'superadmin@demo.id', Dibuat: p + ' 08:30:00' }));
  const users = [{ Email: 'superadmin@demo.id', Nama: 'Drs. H. Mulyadi, M.Pd.', Peran: ROLE.SUPER, Unit_Akses: 'ALL', ID_Pegawai: '', Status: 'Aktif', Login_Terakhir: today + ' 07:30:00', Wajib_Ganti_Sandi: 'Tidak' },
    { Email: 'admin.tk@demo.id', Nama: 'Operator TK', Peran: ROLE.ADMIN, Unit_Akses: 'UN-TK', ID_Pegawai: '', Status: 'Aktif', Login_Terakhir: addDays(today, -1) + ' 14:15:00', Wajib_Ganti_Sandi: 'Tidak' },
    { Email: 'kepsek@demo.id', Nama: pegawai[0].Nama_Lengkap, Peran: ROLE.KEPALA, Unit_Akses: 'UN-TK', ID_Pegawai: pegawai[0].ID_Pegawai, Status: 'Aktif', Login_Terakhir: '', Wajib_Ganti_Sandi: 'Ya' },
    { Email: 'pembina@demo.id', Nama: 'Pembina Yayasan', Peran: ROLE.PEMBINA, Unit_Akses: 'ALL', ID_Pegawai: '', Status: 'Aktif', Login_Terakhir: '', Wajib_Ganti_Sandi: 'Tidak' },
    { Email: 'guru@demo.id', Nama: pegawai[3].Nama_Lengkap, Peran: ROLE.PEGAWAI, Unit_Akses: '', ID_Pegawai: pegawai[3].ID_Pegawai, Status: 'Aktif', Login_Terakhir: '', Wajib_Ganti_Sandi: 'Tidak' }];
  const settings = { Pengangkatan_Otomatis: 'Ya', Masa_Pengangkatan_Tetap: '5', Nama_Yayasan: 'Yayasan Masjid Panglima Besar Soedirman', Sub_Judul_Kop: '', Alamat_Kop: 'Jl.Raya Bogor Km. 24 Cijantung Jakarta Timur', Kontak_Kop: 'Telp. (021) 8400387, Fax. (021) 8413730 Ext. 145', Kota_TTD: 'Jakarta', Jabatan_TTD: 'Ketua Bidang Kepegawaian & SDM', Nama_TTD: 'Drs. H. Mulyadi, M.Pd.', NRP_TTD: 'PBS.94.0102', Logo_File_ID: '', Dokumen_Wajib: 'KTP,SK Pengangkatan,Ijazah,Foto', Jenis_Dokumen: 'KTP,KK,SK Pengangkatan,Kontrak Kerja,Ijazah,Transkrip,Sertifikat,NPWP,Foto,Lainnya', Hari_Peringatan: '30', Usia_Pensiun_Guru: '60', Usia_Pensiun_Karyawan: '58' };
  let session = null; const KOP = {};
  const ok = (data, message) => ({ success: true, data, message: message || 'OK' });
  // Mode demo: modul notifikasi & CRM (data tiruan, tidak mengirim apa pun)
  const NT = {
    cfg: { waAktif: true, emailAktif: true, batch: 20, jeda: 5, hariPengingat: '30,7', hariPensiun: '180,90,30', appUrl: '', tokenAda: true, token: 'aB3d••••••x9Z', kuotaEmail: 100, daruratUser: 'darurat' },
    matriks: {}, blasts: [], interaksi: [], over: {},
    antrian: [],
    kontak() { return pegawai.map(p => Object.assign({ KontakID: 'K-' + p.ID_Pegawai, Nama: p.Nama_Lengkap, Email: p.Email, NoWA: p.Telepon, Segmen: /GURU|KEPSEK|WAKASEK/.test(p.Jabatan_ID) || /^GT/.test(p.Status_Kepegawaian) ? 'Guru' : 'Karyawan', Sumber: 'Pegawai', RefID: p.ID_Pegawai,
      Tag: '', StatusWA: '', OptOut: 'Tidak', Catatan: '', JumlahPesan: 0, TerakhirDihubungi: '', Info: (units.find(u => u.ID_Unit === p.Unit_ID) || {}).Nama_Unit + ' | ' + p.Status_Kepegawaian + ' | ' + p.Status_Aktif }, NT.over['K-' + p.ID_Pegawai] || {})); },
    save(rows) { rows.forEach(r => { NT.over[r.KontakID] = Object.assign(NT.over[r.KontakID] || {}, r); }); },
    data() { const st = { Antri: 0, Terkirim: 0, Gagal: 0, Batal: 0 }; NT.antrian.forEach(r => st[r.Status]++); return { config: NT.cfg, matriks: NT.matriks, stat: st, terkirimHariIni: st.Terkirim, antrian: NT.antrian.slice(0, 200), blasts: NT.blasts, kontak: NT.kontak() }; }
  };
  [['BERKALA_JATUH_TEMPO', 'Masa kerja berkala jatuh tempo (ke pegawai)', 'Pengingat Masa Kerja Berkala', "Assalamu'alaikum {nama},\nMasa kerja berkala ke-{ke} Anda jatuh tempo pada *{tanggal}* ({sisa}). Mohon siapkan berkas pendukung dan koordinasikan dengan TU {unit}.\n— {institusi}"],
   ['KP_JATUH_TEMPO', 'Kenaikan pangkat/golongan jatuh tempo (ke pegawai)', 'Pengingat Kenaikan Pangkat/Golongan', "Assalamu'alaikum {nama},\nKenaikan pangkat/golongan ke-{ke} Anda ({golLama} → {golBaru}) jatuh tempo pada *{tanggal}* ({sisa}).\n— {institusi}"],
   ['KONTRAK_BERAKHIR', 'Kontrak kerja akan berakhir (ke pegawai)', 'Pengingat Akhir Kontrak Kerja', "Assalamu'alaikum {nama},\nKontrak kerja Anda di {unit} berakhir pada *{tanggal}* ({sisa}).\n— {institusi}"],
   ['PENSIUN_MENDEKATI', 'Mendekati usia pensiun (ke pegawai)', 'Informasi Usia Pensiun', "Assalamu'alaikum {nama},\nAnda akan memasuki usia pensiun pada *{tanggal}* ({sisa}).\n— {institusi}"],
   ['MASA_KERJA_PENGHARGAAN', 'Genap masa kerja penghargaan (ucapan)', 'Selamat {tahun} Tahun Masa Kerja', "Assalamu'alaikum {nama},\nHari ini Anda genap *{tahun} tahun* mengabdi di {institusi}. Jazakumullah khairan.\n— {institusi}"],
   ['PENGAJUAN_DISETUJUI', 'Pengajuan perubahan data disetujui', 'Pengajuan {nomor} Disetujui', "Assalamu'alaikum {nama},\nPengajuan nomor *{nomor}* telah *DISETUJUI*.\n— {institusi}"],
   ['PENGAJUAN_DITOLAK', 'Pengajuan perubahan data ditolak', 'Pengajuan {nomor} Perlu Revisi', "Assalamu'alaikum {nama},\nPengajuan nomor *{nomor}* belum dapat disetujui.\nCatatan: {catatan}\n— {institusi}"],
   ['PERPANJANGAN_PHL', 'Perpanjangan kerja setelah pensiun (PHL)', 'Perpanjangan Kerja sebagai PHL', "Assalamu'alaikum {nama},\nMasa kerja Anda diperpanjang sebagai PHL mulai {mulai} sampai {sampai}.\n— {institusi}"]]
    .forEach(x => { NT.matriks[x[0]] = { label: x[1], wa: true, email: x[0] !== 'MASA_KERJA_PENGHARGAAN', subjek: x[2], pesan: x[3], bawaanSubjek: x[2], bawaanPesan: x[3] }; });
  pegawai.slice(0, 9).forEach((p, i) => NT.antrian.push({ AntrianID: 'ANT-D' + i, Kanal: i % 3 === 2 ? 'EMAIL' : 'WA', Tujuan: i % 3 === 2 ? p.Email : '62' + p.Telepon.slice(1), NamaPenerima: p.Nama_Lengkap,
    Event: ['BERKALA_JATUH_TEMPO', 'KP_JATUH_TEMPO', 'PENGAJUAN_DISETUJUI', 'KONTRAK_BERAKHIR'][i % 4], RefID: p.ID_Pegawai, BlastID: '', Status: i < 2 ? 'Antri' : i === 5 ? 'Gagal' : 'Terkirim', Percobaan: i === 5 ? 3 : i < 2 ? 0 : 1, Respon: i === 5 ? 'target invalid' : 'OK',
    Pesan: `Assalamu'alaikum ${p.Nama_Lengkap},\nMasa kerja berkala Anda jatuh tempo pada *${fmtDate(addDays(today, 30))}* (30 hari lagi).\n— Yayasan Masjid PB Soedirman`, DibuatPada: addDays(today, -Math.floor(i / 3)) + ' 07:0' + i + ':00' }));
  NT.blasts.push({ BlastID: 'BLW-DEMO-0', Judul: 'Undangan Rapat Kerja Awal Semester', Total: 42, Terkirim: 41, Gagal: 1, Status: 'Selesai', DibuatOleh: 'superadmin@demo.id', Tanggal: addDays(today, -6) + ' 09:00:00' });
  const logs = [];
  const H = {
    login: (email) => { const u = users.find(x => x.Email === String(email).toLowerCase()); if (!u) return { success: false, message: 'Mode demo: gunakan superadmin@demo.id, admin.tk@demo.id, kepsek@demo.id, pembina@demo.id, atau guru@demo.id (sandi bebas).' }; session = u; logs.unshift({ Waktu: today + ' ' + new Date().toTimeString().slice(0, 8), Email: u.Email, Aksi: 'LOGIN', ID_Pegawai: '', Sebelum: '', Sesudah: '' }); return ok({ token: 'demo-token', mustChange: false }); },
    getBootstrap: () => {
      const u = session || users[0], r = u.Peran, units_ = r === ROLE.SUPER || r === ROLE.PEMBINA ? ['ALL'] : String(u.Unit_Akses).split(',');
      const see = (p) => r === ROLE.PEGAWAI ? p.ID_Pegawai === u.ID_Pegawai : units_.includes('ALL') || units_.includes(p.Unit_ID);
      const full = r === ROLE.SUPER || r === ROLE.ADMIN;
      const peg = pegawai.filter(see).map(p => { const o = Object.assign({}, p), self = p.ID_Pegawai === u.ID_Pegawai; if (!full && !self) { o.NIK = maskNik(p.NIK); o.Telepon = ''; o.Alamat = ''; o._restricted = true; } return o; });
      const ids = new Set(peg.map(p => p.ID_Pegawai));
      return ok(clone({ user: { email: u.Email, nama: u.Nama, role: r, units: units_, idPegawai: u.ID_Pegawai }, app: { name: 'SIMPEG', version: '1.0.0-demo', today }, settings, units, jabatan: jab, statusKepegawaian: status, pegawai: peg,
        riwayat: riwayat.filter(x => ids.has(x.ID_Pegawai)), dokumen: dokumen.filter(x => ids.has(x.ID_Pegawai)), pengajuan: r === ROLE.PEMBINA ? [] : pengajuan.filter(x => ids.has(x.ID_Pegawai)), snapshots: r === ROLE.PEGAWAI ? [] : snapshots, users: r === ROLE.SUPER ? users : [] }));
    },
    savePegawai: (t, v) => { const o = clone(v); delete o._pending; if (!o.NRP_NRK) { const k = unitById(o.Unit_ID).Kode_Unit + '-' + String(o.Tanggal_Mulai_Kerja).slice(0, 4) + '-'; o.NRP_NRK = k + String(pegawai.filter(p => String(p.NRP_NRK).startsWith(k)).length + 1).padStart(4, '0'); } const i = pegawai.findIndex(p => p.ID_Pegawai === o.ID_Pegawai); if (i > -1) pegawai[i] = Object.assign(pegawai[i], o); else pegawai.unshift(o); logs.unshift({ Waktu: today + ' 10:00:00', Email: session.Email, Aksi: i > -1 ? 'UBAH_PEGAWAI' : 'TAMBAH_PEGAWAI', ID_Pegawai: o.ID_Pegawai, Sebelum: '{}', Sesudah: JSON.stringify({ Nama_Lengkap: o.Nama_Lengkap }) }); return ok({ pegawai: o, riwayat: riwayat.filter(r => r.ID_Pegawai === o.ID_Pegawai).concat(i > -1 ? [] : [{ ID_Riwayat: uid('RJ'), ID_Pegawai: o.ID_Pegawai, Jabatan: jabName(o.Jabatan_ID), Unit: unitName(o.Unit_ID), No_SK: '', Tgl_Mulai: o.Tanggal_Mulai_Kerja, Tgl_Selesai: '' }]) }, 'Tersimpan.'); },
    hapusPegawai: (t, ids, o) => { if (String(o.konfirmasi).toUpperCase() !== 'HAPUS') return { success: false, message: 'Ketik HAPUS untuk mengonfirmasi.' }; const set = new Set(ids); const n = pegawai.filter(p => set.has(p.ID_Pegawai)).length;
      [pegawai, riwayat, dokumen, pengajuan].forEach(a => { for (let i = a.length - 1; i >= 0; i--) if (set.has(a[i].ID_Pegawai)) a.splice(i, 1); });
      ids.forEach(id => logs.unshift({ Waktu: today + ' ' + new Date().toTimeString().slice(0, 8), Email: (session || users[0]).Email, Aksi: 'HAPUS_PEGAWAI', ID_Pegawai: id, Sebelum: '{}', Sesudah: JSON.stringify({ Alasan: o.alasan }) }));
      return ok({ ids, rincian: { pegawai: n } }, n + ' pegawai dihapus permanen (demo).'); },
    setStatusPegawai: (t, id, s) => { const p = pegawai.find(x => x.ID_Pegawai === id); p.Status_Aktif = s; return ok({}); },
    verifikasiPegawai: () => ok({}),
    perpanjangPensiun: (t, id, o) => { const x = pegawai.find(q => q.ID_Pegawai === id); Object.assign(x, { Status_Sebelum_Pensiun: x.Pensiun_Diperpanjang === 'Ya' ? x.Status_Sebelum_Pensiun : x.Status_Kepegawaian, Status_Kepegawaian: 'PHL', Pensiun_Diperpanjang: 'Ya', Tgl_Perpanjangan: o.mulai, Tanggal_Akhir_Kontrak: o.sampai }); return ok({ pegawai: clone(x), riwayat: riwayat.filter(r => r.ID_Pegawai === id) }); },
    logReveal: (t, id, f) => { logs.unshift({ Waktu: today + ' 10:00:00', Email: session.Email, Aksi: 'LIHAT_DATA_SENSITIF', ID_Pegawai: id, Sebelum: '', Sesudah: JSON.stringify({ Kolom: f }) }); return ok(null); },
    saveRiwayat: (t, r) => ok(r),
    uploadDokumen: (t, p) => { const d = { ID_Dokumen: p.idDokumen, ID_Pegawai: p.idPegawai, Jenis: p.jenis, Nama_File: p.jenis + ' - ' + p.nama, File_ID: 'demo', Mime: p.mime, Ukuran: Math.round(p.base64.length * .75), Berlaku_Sampai: p.berlakuSampai, Diunggah_Oleh: session.Email, Tgl_Unggah: today + ' 10:00:00' }; dokumen.push(d); return ok(d); },
    getFileContent: (t, id) => { const d = dokumen.find(x => x.ID_Dokumen === id) || {}; const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="600" height="400"><rect width="100%" height="100%" fill="#F1F5F9"/><rect x="20" y="20" width="560" height="360" fill="#fff" stroke="#1B4332" stroke-width="3"/><text x="300" y="190" font-family="Arial" font-size="22" text-anchor="middle" fill="#1B4332">Pratinjau dokumen (mode demo)</text><text x="300" y="225" font-family="Arial" font-size="15" text-anchor="middle" fill="#555">${esc(d.Nama_File || '')}</text></svg>`; return ok({ base64: btoa(unescape(encodeURIComponent(svg))), mime: 'image/svg+xml', nama: (d.Nama_File || 'dokumen') + '.svg' }); },
    getFoto: () => ok(null), hapusDokumen: () => ok(null),
    getFolderUrl: () => ok({ url: 'https://drive.google.com/', id: 'demo' }),
    ajukanPerubahan: (t, p) => { const r = { ID_Pengajuan: p.idPengajuan, ID_Pegawai: p.idPegawai, Diajukan_Oleh: session.Email, Tgl_Ajuan: today + ' 10:00:00', Kategori: p.kategori, Data_Lama: '{}', Data_Baru: JSON.stringify(p.dataBaru), Alasan: p.alasan, Status: 'Menunggu', Diproses_Oleh: '', Tgl_Proses: '', Catatan: '' }; const peg = pegawai.find(x => x.ID_Pegawai === p.idPegawai), lama = {}; Object.keys(p.dataBaru).forEach(k => lama[k] = peg[k]); r.Data_Lama = JSON.stringify(lama); pengajuan.unshift(r); return ok(r); },
    prosesPengajuan: (t, ids, k, c) => { const processed = [], riw = []; ids.forEach(id => { const r = pengajuan.find(x => x.ID_Pengajuan === id); if (!r) return; r.Status = k; r.Diproses_Oleh = session.Nama; r.Tgl_Proses = today + ' 10:00:00'; r.Catatan = c || ''; if (k === 'Disetujui') { const pg = pegawai.find(p => p.ID_Pegawai === r.ID_Pegawai), b = JSON.parse(r.Data_Baru), dari = pg.Status_Kepegawaian; if (r.Kategori === 'Pengangkatan Tetap') { pg.Status_Kepegawaian = b.Status_Kepegawaian; pg.TMT_Tetap = b.TMT_Tetap; pg.Tanggal_Akhir_Kontrak = ''; const rw = { ID_Riwayat: 'RW' + Date.now() + id, ID_Pegawai: pg.ID_Pegawai, Jabatan: 'Diangkat ' + (b.Status_Kepegawaian === 'GT' ? 'Guru Tetap (GT)' : 'Karyawan Tetap (KT)') + ' — sebelumnya ' + dari, Unit: '', No_SK: b.No_SK || '', Tgl_Mulai: b.TMT_Tetap, Tgl_Selesai: '' }; riwayat.push(rw); riw.push(clone(rw)); } else Object.assign(pg, b); } processed.push(clone(r)); }); return ok({ processed, pegawai: [], skipped: [], riwayat: riw }); },
    buatSnapshot: (t, per, u) => { const s = { ID_Snapshot: uid('SN'), Periode: per, Unit_ID: u, Total: rekapRows(per, u).length, Ringkasan: '{}', Dibuat_Oleh: session.Email, Dibuat: today + ' 10:00:00' }; snapshots.push(s); return ok(s); },
    eksporPdf: () => { throw new Error('Mode demo: PDF resmi ber-kop dibuat oleh server Apps Script. Pratinjau di layar sudah sama dengan isi PDF.'); },
    cetakSuratKeterangan: () => { throw new Error('Mode demo: surat keterangan dibuat oleh server Apps Script setelah aplikasi dipasang.'); },
    logEkspor: () => ok(null),
    getLogs: (t, f) => { const rows = logs.concat([{ Waktu: today + ' 07:30:00', Email: 'superadmin@demo.id', Aksi: 'LOGIN', ID_Pegawai: '', Sebelum: '', Sesudah: '' }, { Waktu: addDays(today, -1) + ' 14:15:00', Email: 'admin.tk@demo.id', Aksi: 'UBAH_PEGAWAI', ID_Pegawai: pegawai[16].ID_Pegawai, Sebelum: JSON.stringify({ Telepon: '0812000' }), Sesudah: JSON.stringify({ Telepon: pegawai[16].Telepon }) }, { Waktu: addDays(today, -2) + ' 09:00:00', Email: 'superadmin@demo.id', Aksi: 'EKSPOR_PDF', ID_Pegawai: '', Sebelum: '', Sesudah: JSON.stringify({ Periode: '2026-11-01' }) }]).filter(r => !f || !f.q || (r.ID_Pegawai + r.Aksi).includes(f.q)); return ok({ total: rows.length, page: 1, pages: 1, rows, aksiList: ['LOGIN', 'UBAH_PEGAWAI', 'EKSPOR_PDF', 'LIHAT_DATA_SENSITIF'] }); },
    saveUser: (t, x) => { const i = users.findIndex(u => u.Email === x.Email); if (i > -1) Object.assign(users[i], x); else users.push(Object.assign({ Login_Terakhir: '', Wajib_Ganti_Sandi: 'Ya' }, x)); return ok({ user: x, tempPassword: i > -1 ? null : 'Demo#' + Math.floor(rnd() * 9000 + 1000) }); },
    resetPasswordUser: () => ok({ tempPassword: 'Demo#' + Math.floor(rnd() * 9000 + 1000) }),
    saveMaster: (t, j, rows) => ok({ rows }), saveSettings: (t, o) => { Object.assign(settings, o); return ok(settings); },
    changePassword: () => ok({ token: 'demo-token' }, 'Kata sandi berhasil diganti (demo).'), logout: () => ok(null),
    kirimNotifikasiSekarang: () => ok({ terkirim: 2 }, 'Mode demo: 2 email notifikasi akan terkirim ke Admin Unit.'),
    getKopGambar: () => ok({ header: KOP.header || '', logo: KOP.logo || '' }),
    uploadKop: (t, d) => { KOP[d.jenis] = 'data:' + d.mime + ';base64,' + d.base64; settings[d.jenis === 'header' ? 'Kop_Header_File_ID' : 'Logo_File_ID'] = 'demo-' + d.jenis; if (d.jenis === 'header') settings.Kop_Mode = 'header'; return ok({ settings: clone(settings), uri: KOP[d.jenis] }, d.jenis === 'header' ? 'Header surat diunggah dan dipakai sebagai kop (Cara 1).' : 'Logo kop diunggah.'); },
    hapusKop: (t, j) => { KOP[j] = ''; settings[j === 'header' ? 'Kop_Header_File_ID' : 'Logo_File_ID'] = ''; if (j === 'header') settings.Kop_Mode = 'logo'; return ok({ settings: clone(settings) }, 'Gambar kop dihapus.'); },
    ajukanPengangkatan: (t, d) => { const rows = d.ids.map(id => { const p = pegawai.find(x => x.ID_Pegawai === id); return { ID_Pengajuan: 'ANGKAT-' + today.slice(0, 4) + '-' + Math.random().toString(36).slice(2, 8).toUpperCase(), ID_Pegawai: id, Diajukan_Oleh: (session || users[0]).Email, Tgl_Ajuan: today + ' 09:00:00', Kategori: 'Pengangkatan Tetap',
      Data_Lama: JSON.stringify({ Status_Kepegawaian: p.Status_Kepegawaian, TMT_Tetap: p.TMT_Tetap || '' }), Data_Baru: JSON.stringify({ Status_Kepegawaian: p.Status_Kepegawaian === 'GTT' ? 'GT' : 'KT', TMT_Tetap: d.tmt, No_SK: d.noSK || '' }), Alasan: d.alasan, Status: 'Menunggu', Diproses_Oleh: '', Tgl_Proses: '', Catatan: '' }; });
      pengajuan.unshift(...rows); return ok({ pengajuan: clone(rows), dilewati: [] }, rows.length + ' usulan pengangkatan GT/KT terkirim, menunggu persetujuan Super Admin.'); },
    pengangkatanOtomatisSekarang: (t, dry) => { const n = Number(settings.Masa_Pengangkatan_Tetap) || 5, ke = { GTT: 'GT', KTT: 'KT' };
      const L = pegawai.filter(p => ke[p.Status_Kepegawaian] && p.Status_Aktif === 'Aktif' && p.Tanggal_Mulai_Kerja && addYears(p.Tanggal_Mulai_Kerja, n) <= today).map(p => ({ ID_Pegawai: p.ID_Pegawai, Nama: p.Nama_Lengkap, Unit_ID: p.Unit_ID, Dari: p.Status_Kepegawaian, Ke: ke[p.Status_Kepegawaian], TMT_Tetap: addYears(p.Tanggal_Mulai_Kerja, n) }));
      if (dry) return ok({ diangkat: L, tahun: n }, L.length + ' memenuhi syarat.');
      L.forEach(d => { const p = pegawai.find(x => x.ID_Pegawai === d.ID_Pegawai); p.Status_Kepegawaian = d.Ke; p.TMT_Tetap = d.TMT_Tetap; p.Tanggal_Akhir_Kontrak = ''; riwayat.push({ ID_Riwayat: 'RW' + d.ID_Pegawai, ID_Pegawai: d.ID_Pegawai, Jabatan: 'Diangkat ' + (d.Ke === 'GT' ? 'Guru Tetap (GT)' : 'Karyawan Tetap (KT)') + ' — sebelumnya ' + d.Dari, Unit: '', No_SK: '', Tgl_Mulai: d.TMT_Tetap, Tgl_Selesai: '' }); });
      return ok({ diangkat: L, pegawai: clone(pegawai.filter(p => L.some(d => d.ID_Pegawai === p.ID_Pegawai))) }, L.length + ' pegawai diangkat menjadi GT/KT.'); },
    eksporLaporanPdf: (t, d) => ok({ base64: btoa('%PDF-1.4 demo'), nama: d.nama + '.pdf', url: '' }, 'PDF dibuat (demo).'),
    loginDarurat: (u) => { if (u !== 'darurat') return { success: false, message: 'Nama pengguna atau kata sandi salah.' }; session = users[0]; return ok({ token: 'demo-token', darurat: true }); },
    rotasiDarurat: () => ok(null, 'Sandi darurat dirotasi (demo).'),
    getNotifData: () => ok(clone(NT.data())),
    saveNotifConfig: (t, c) => { Object.assign(NT.cfg, { waAktif: c.waAktif, emailAktif: c.emailAktif, batch: c.batch, jeda: c.jeda, hariPengingat: c.hariPengingat, hariPensiun: c.hariPensiun, appUrl: c.appUrl }); Object.keys(c.matriks || {}).forEach(k => Object.assign(NT.matriks[k], c.matriks[k])); return ok(null, 'Pengaturan notifikasi disimpan.'); },
    saveRahasia: (t, k, v) => { NT.cfg.tokenAda = v !== '__HAPUS__'; NT.cfg.token = NT.cfg.tokenAda ? String(v).slice(0, 4) + '••••••' + String(v).slice(-3) : ''; return ok({ kunci: k, ada: NT.cfg.tokenAda, samar: NT.cfg.token }, 'Tersimpan di Script Properties.'); },
    kirimUjiNotif: (t, d) => ok(null, 'Mode demo: uji ' + (d.kanal === 'WA' ? 'WA' : 'email') + ' ke ' + d.tujuan + ' dianggap terkirim.'),
    buatBlast: (t, d) => { const tg = pegawai.filter(p => p.Status_Aktif === 'Aktif' && (!d.sasaran.ids.length || d.sasaran.ids.includes(p.ID_Pegawai)) && (!d.sasaran.unit || p.Unit_ID === d.sasaran.unit) && (!d.sasaran.status || p.Status_Kepegawaian === d.sasaran.status) && (!d.sasaran.jabatan || p.Jabatan_ID === d.sasaran.jabatan));
      if (!NT.cfg.waAktif || !NT.cfg.tokenAda) return { success: false, message: 'Kanal WA nonaktif atau token Fonnte belum diisi (aktifkan di tab Pengaturan & Keamanan).' };
      const id = 'BLW-DEMO-' + (NT.blasts.length + 1), b = { BlastID: id, Judul: d.judul, Total: tg.length, Terkirim: 0, Gagal: 0, Status: 'Berjalan', DibuatOleh: (session || users[0]).Email, Tanggal: today + ' ' + new Date().toTimeString().slice(0, 8) };
      NT.blasts.unshift(b); tg.forEach(p => NT.antrian.unshift({ AntrianID: 'ANT' + Math.random().toString(36).slice(2, 8), Kanal: 'WA', Tujuan: '62' + p.Telepon.slice(1), NamaPenerima: p.Nama_Lengkap, Event: 'BLAST', RefID: p.ID_Pegawai, BlastID: id, Status: 'Antri', Percobaan: 0, Pesan: d.pesan.replace('{nama}', p.Nama_Lengkap), DibuatPada: b.Tanggal }));
      return ok({ blast: b, dilewati: { optOut: 0, nomor: 0, tidakTerdaftar: 0 } }, `Blast dijadwalkan ke ${tg.length} penerima (demo).`); },
    hentikanBlast: (t, id) => { const b = NT.blasts.find(x => x.BlastID === id); b.Status = 'Dihentikan'; NT.antrian.forEach(r => { if (r.BlastID === id && r.Status === 'Antri') r.Status = 'Batal'; }); return ok(null, 'Blast dihentikan.'); },
    antrianAksi: (t, ids, a) => { NT.antrian.forEach(r => { if (ids.includes(r.AntrianID)) r.Status = a === 'ulang' ? 'Antri' : 'Batal'; }); return ok(null, ids.length + ' pesan diperbarui.'); },
    prosesAntrianSekarang: () => { let n = 0; NT.antrian.forEach(r => { if (r.Status === 'Antri' && n < NT.cfg.batch) { r.Status = 'Terkirim'; r.DikirimPada = today; n++; } }); NT.blasts.forEach(b => { const rs = NT.antrian.filter(r => r.BlastID === b.BlastID); if (!rs.length) return; b.Terkirim = rs.filter(r => r.Status === 'Terkirim').length; if (b.Status === 'Berjalan' && !rs.some(r => r.Status === 'Antri')) b.Status = 'Selesai'; }); return ok({ terkirim: n, gagal: 0 }, n + ' terkirim, 0 gagal (demo).'); },
    crmSinkron: () => ok({ diperbarui: 0 }, 'Kontak sudah sinkron dengan data pegawai.'),
    crmUpdate: (t, rows) => { rows.forEach(r => Object.assign(NT.kontak().find(k => k.KontakID === r.KontakID) || {}, r)); NT.save(rows); return ok(null, rows.length + ' kontak diperbarui.'); },
    crmCekWA: (t, ids) => { const rows = ids.map((id, i) => ({ KontakID: id, StatusWA: i % 7 === 6 ? 'Tidak Terdaftar' : 'Terdaftar' })); NT.save(rows); return ok({ rows }, rows.filter(r => r.StatusWA === 'Terdaftar').length + ' dari ' + rows.length + ' nomor terdaftar di WhatsApp (demo).'); },
    crmInteraksi: (t, d) => { NT.interaksi.unshift(Object.assign({ Tanggal: today + ' ' + new Date().toTimeString().slice(0, 8), Oleh: (session || users[0]).Email }, d)); return ok(null, 'Interaksi dicatat.'); },
    crmRiwayat: (t, id) => ok(NT.interaksi.filter(x => x.KontakID === id)),
    scanSumber: () => ok({ name: 'Rekap Pegawai Desember 2026 (contoh)', sheets: [{ name: 'Rekap', rows: 45, headers: ['No', 'Nama', 'L/P', 'NRP', 'Unit Kerja', 'Jabatan', 'Status', 'TMT', 'JP', 'Golongan', 'Tempat Lahir', 'Tanggal Lahir'] }] }),
    importPegawaiBerkas: (t, p) => {
      const rows = p.values.slice(1).filter(r => !/^contoh/i.test(r[1] || r[0] || '')), ins = rows.filter(r => r.some(c => /^\d{16}$/.test(c)) && !S.data.pegawai.some(x => r.includes(x.NIK)) && (!p.unitKunci || r.some(c => normKey(c) === normKey(unitName(p.unitKunci)))));
      if (!p.dryRun) ins.forEach((r, i) => { const h = p.values[0].map(normKey), g = (k) => r[h.findIndex(x => IMP_ALIAS[k].includes(x))] || '';
        const u = activeUnits().find(x => normKey(x.Nama_Unit) === normKey(g('Unit_ID'))) || activeUnits()[0], j = S.data.jabatan.find(x => normKey(x.Nama_Jabatan) === normKey(g('Jabatan_ID'))) || S.data.jabatan[0];
        pegawai.unshift({ ID_Pegawai: uid('PG'), NRP_NRK: u.Kode_Unit + '-' + String(g('Tanggal_Mulai_Kerja')).slice(0, 4) + '-9' + pad2(i), Nama_Lengkap: g('Nama_Lengkap'), Jenis_Kelamin: g('Jenis_Kelamin').toUpperCase().charAt(0), NIK: g('NIK'), Unit_ID: u.ID_Unit, Jabatan_ID: j.ID_Jabatan,
          Status_Kepegawaian: g('Status_Kepegawaian').toUpperCase(), Tanggal_Mulai_Kerja: tmk(g('Tanggal_Mulai_Kerja')), TMT_Tetap: g('TMT_Tetap'), Jenjang_JP: jenjangOf(g('Jenjang_JP')), Tempat_Lahir: g('Tempat_Lahir'), Tanggal_Lahir: g('Tanggal_Lahir'), Status_Aktif: 'Aktif', Pangkat_Golongan: '' }); });
      return ok({ dryRun: p.dryRun, report: { source: rows.length, inserted: ins.length, updated: 0, skipped: rows.length - ins.length }, warnings: [], detail: ins.map((r, i) => ({ baris: i + 2, nama: r[1], aksi: 'tambah', alasan: '' })) }, p.dryRun ? 'Pemeriksaan selesai — belum ada data yang disimpan.' : 'Impor selesai.');
    },
    importPegawai: (t, o) => ok({ source: { name: 'Rekap Pegawai Desember 2026 (contoh)' }, dryRun: o.dryRun, report: { source: 45, inserted: o.dryRun ? 3 : 3, updated: o.overwrite ? 5 : 0, skipped: o.overwrite ? 37 : 42 }, warnings: ['Baris 12 (Contoh Nama): status "KTTT" tidak ada di master — tambahkan di Master Status lalu jalankan ulang.', '1 jabatan baru akan dibuat: Guru Tahfidz'] }, o.dryRun ? 'Pindai selesai (tidak ada data yang ditulis).' : 'Import selesai.')
  };
  return { run: (fn, args) => { if (!H[fn]) throw new Error('Fungsi demo tidak tersedia: ' + fn); return H[fn](...args); } };
})();

// ════════════════════════ 20. INISIALISASI ════════════════════════
document.addEventListener('DOMContentLoaded', () => { bindEvents(); boot(); });
