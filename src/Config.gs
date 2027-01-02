/**
 * ============================================================
 *  KONFIGURASI & UTILITAS UMUM
 * ============================================================
 */

const APP = {
  TZ: 'Asia/Makassar',
  SH: {
    PENGATURAN: 'Pengaturan',
    WARGA: 'Warga',
    SECURITY: 'Security',
    RUTIN: 'Pengeluaran Rutin',
    ANTRIAN: 'Antrian Verifikasi',
    LOG: 'Log',
    GAJI: 'Gaji Security',
    DIMUKA: 'Bayar di Muka',
    SAMPAH: 'Petugas Sampah',
  },
  BULAN: ['januari', 'februari', 'maret', 'april', 'mei', 'juni', 'juli',
          'agustus', 'september', 'oktober', 'november', 'desember'],
  STATUS: { MENUNGGU: 'MENUNGGU', OK: 'TERVERIFIKASI', TOLAK: 'DITOLAK', BATAL: 'DIBATALKAN' },
  // Tata letak sheet bulanan (misal "desember 2026")
  M: {
    HDR: 9,      // baris judul tabel
    FIRST: 10,   // baris data pertama
    // Tabel PEMASUKAN (kolom A..J)
    C_NO: 1, C_NAMA: 2, C_RUMAH: 3, C_WA: 4, C_PJ: 5,
    C_TGL: 6, C_NOM: 7, C_METODE: 8, C_LINK: 9, C_AKUM: 10,
    // Tabel PENGELUARAN (kolom L..P)
    E_NO: 12, E_TGL: 13, E_KET: 14, E_NOM: 15, E_LINK: 16,
  },
};

/** Isi awal sheet "Pengaturan": [nama, nilai, keterangan] */
const SETTING_DEFAULTS = [
  ['Nama Perumahan', 'Perumahan Contoh', 'Dipakai di pesan WA & laporan'],
  ['Nominal Iuran Default', 150000, 'Dipakai jika kolom "Nominal Iuran" di sheet Warga kosong'],
  ['Saldo Awal', 0, 'Dana awal untuk bulan PERTAMA saja. Bulan berikutnya otomatis = sisa dana bulan lalu'],
  ['No WA Bendahara', '6281234567890', 'Format 62xxx. Dipakai untuk peran bendahara (gateway WA, opsional)'],
  ['Nama Bendahara', 'Bendahara', 'Dipakai sebagai tanda tangan pesan'],
  ['ID Grup Laporan', '', 'Khusus gateway WA (opsional): ID grup bendahara + security'],
  ['ID Grup Warga', '', 'Khusus gateway WA (opsional): ID grup warga'],
  ['Info Rekening', 'BCA 1234567890 a.n. Bendahara RT', 'Ditampilkan di pesan pengingat'],
  ['Tanggal Pengingat', '1,3,5', 'Tanggal pengingat ke warga yang BELUM bayar (email tugas ke bendahara, atau WA otomatis jika gateway aktif)'],
  ['Tanggal Gajian Security', 6, 'Tanggal pelunasan gaji security. Sampai tanggal ini security boleh menahan iuran tunai sebagai pengambilan awal gaji; sesudahnya wajib diserahkan'],
  ['Jam Otomasi', 8, 'Jam (0-23) proses otomatis harian. Setelah diubah: menu Iuran › Pasang ulang trigger'],
  ['Kirim Konfirmasi ke Warga', 'YA', 'YA/TIDAK – kirim ucapan terima kasih ke warga setelah diverifikasi'],
  ['Email Bendahara', '', 'Penerima notifikasi email. Kosong = email pemilik spreadsheet. Pisahkan dengan koma'],
  ['Notifikasi Bendahara Instan', 'YA', 'YA/TIDAK – kabari bendahara (email, dan WA jika gateway aktif) setiap ada laporan baru'],
  ['Kode Lapor', '', 'Opsional. Jika diisi, formulir lapor meminta kode ini (tulis di deskripsi grup) untuk mencegah laporan iseng'],
  ['Kirim Laporan ke Grup Warga', 'YA', 'YA/TIDAK – laporan kas bulanan juga dikirim ke grup warga'],
  ['Bagikan Link Bukti', 'TIDAK', 'YA = siapa pun yang punya link bisa melihat foto bukti'],
  ['Halaman Kas Warga', 'YA', 'YA = semua warga bisa melihat laporan kas & foto bukti di aplikasi (nomor WA tidak pernah ditampilkan)'],
  ['Tampilkan Nama Warga', 'TIDAK', 'YA = halaman Kas Warga menampilkan nama warga, TIDAK = hanya nomor rumah'],
  ['URL Aplikasi Warga', '', 'Alamat aplikasi di GitHub Pages, mis. https://akun.github.io/iuran-perumahan/ (kosong = pakai URL Apps Script)'],
  ['Mode Debug', 'TIDAK', 'YA = catat isi mentah webhook ke sheet Log (untuk pengecekan awal)'],
  ['Perbarui Otomatis', 'YA', 'YA = setiap pagi aplikasi otomatis memakai kode terbaru dari GitHub (URL tetap sama)'],
];

/* ---------------- Akses spreadsheet & pengaturan ---------------- */

function getSS_() {
  const id = prop_('SPREADSHEET_ID');
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
}

let _settingCache = null;
function setting_(key, def) {
  if (!_settingCache) {
    _settingCache = {};
    const sh = getSS_().getSheetByName(APP.SH.PENGATURAN);
    if (sh && sh.getLastRow() > 1) {
      sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(r => {
        if (r[0]) _settingCache[String(r[0]).trim()] = r[1];
      });
    }
  }
  const v = _settingCache[key];
  return (v === '' || v === undefined || v === null) ? def : v;
}

function prop_(k) { return PropertiesService.getScriptProperties().getProperty(k) || ''; }
function setProp_(k, v) { PropertiesService.getScriptProperties().setProperty(k, String(v)); }

/** Gateway WA (Fonnte) aktif jika token diisi. Tanpa gateway: mode formulir + tombol WA manual. */
function waAktif_() { return !!prop_('FONNTE_TOKEN'); }

/**
 * URL web app. ScriptApp.getService().getUrl() TIDAK dapat diandalkan bila dipanggil dari menu
 * spreadsheet (bisa memberi alamat deployment lain), jadi urutannya:
 * 1) URL yang diisi lewat menu "Isi URL aplikasi", atau yang tercatat saat halaman web dibuka;
 * 2) getService().getUrl() sebagai cadangan.
 */
function urlApp_() {
  const simpan = prop_('WEBAPP_URL');
  if (simpan) return simpan;
  let u = '';
  try { u = ScriptApp.getService().getUrl() || ''; } catch (e) { /* belum deploy */ }
  return u;
}

function urlValid_(u) { return /^https:\/\/script\.google\.com\/(a\/[^/]+\/)?macros\/s\/[\w-]+\/exec$/.test(String(u || '').trim()); }
function urlPwa_() {
  const u = String(setting_('URL Aplikasi Warga', '')).trim();
  return /^https:\/\/\S+$/.test(u) ? u.replace(/\/?$/, '/') : '';
}
function urlFormulir_() { return urlPwa_() || urlApp_(); }
function urlDashboard_() {
  const p = urlPwa_();
  if (p) return p + 'admin.html#key=' + prop_('ADMIN_KEY');
  const u = urlApp_(); return u ? u + '?key=' + prop_('ADMIN_KEY') : '';
}

/* ---------------- Format & normalisasi ---------------- */

function rupiah_(n) {
  const v = Math.round(Number(n) || 0);
  return (v < 0 ? '-Rp' : 'Rp') + Math.abs(v).toString().replace(/\B(?=(\d{3})+(?!\d))/g, '.');
}

/** Zona waktu mengikuti spreadsheet (perumahan di Makassar = WITA), bawaan APP.TZ */
let _tz = '';
function tz_() {
  if (!_tz) { try { _tz = getSS_().getSpreadsheetTimeZone() || APP.TZ; } catch (e) { _tz = APP.TZ; } }
  return _tz;
}
function fmtTgl_(d, f) {
  if (!(d instanceof Date)) return String(d || '');
  return Utilities.formatDate(d, tz_(), f || 'dd/MM/yyyy');
}

/** Ubah nomor WA ke format 62xxxxxxxx */
function normWA_(s) {
  let d = String(s || '').split('@')[0].replace(/\D/g, '');
  if (d.startsWith('0')) d = '62' + d.slice(1);
  else if (d.startsWith('8')) d = '62' + d;
  return d;
}

function yes_(v) { return /^(ya|y|yes|true|1)$/i.test(String(v).trim()); }

/** Kunci pembanding nomor rumah: "A1-05", "a1 5", "A1/05" -> "A|1|5" */
function rumahKey_(s) {
  const runs = String(s || '').toUpperCase().match(/[A-Z]+|\d+/g) || [];
  return runs.map(r => /^\d+$/.test(r) ? String(parseInt(r, 10)) : r).join('|');
}

/** Urutan alami nomor rumah: A1-2 < A1-10 < A2-1 < B1-1 */
function bandingRumah_(a, b) {
  const pa = String(a || '').toUpperCase().match(/[A-Z]+|\d+/g) || [];
  const pb = String(b || '').toUpperCase().match(/[A-Z]+|\d+/g) || [];
  for (let i = 0; i < Math.max(pa.length, pb.length); i++) {
    const x = pa[i], y = pb[i];
    if (x === undefined) return -1;
    if (y === undefined) return 1;
    const nx = /^\d+$/.test(x), ny = /^\d+$/.test(y);
    if (nx && ny) { const d = parseInt(x, 10) - parseInt(y, 10); if (d) return d; }
    else if (x !== y) return x < y ? -1 : 1;
  }
  return 0;
}

/** "150000", "150.000", "Rp150.000", "150rb", "150k", "1,5jt" -> angka */
function parseNominal_(s) {
  const t = String(s || '').toLowerCase().replace(/^rp\.?\s*/, '').trim();
  const m = t.match(/^(\d+(?:[.,]\d+)*)(rb|ribu|k|jt|juta)?$/);
  if (!m) return 0;
  if (m[2]) {
    // "1,5jt" / "1.5jt" = 1,5 juta ; "1.500rb" = 1.500 ribu
    const num = /^\d+([.,]\d{1,2})?$/.test(m[1])
      ? parseFloat(m[1].replace(',', '.'))
      : parseInt(m[1].replace(/[.,]/g, ''), 10);
    return Math.round(num * (m[2] === 'jt' || m[2] === 'juta' ? 1e6 : 1e3));
  }
  return parseInt(m[1].replace(/[.,]/g, ''), 10) || 0;
}

/* ---------------- Log ---------------- */

function catatLog_(level, pesan, detail) {
  try {
    const sh = getSS_().getSheetByName(APP.SH.LOG);
    if (!sh) { console.log(level, pesan, detail); return; }
    sh.appendRow([new Date(), level, String(pesan).slice(0, 500), String(detail || '').slice(0, 5000)]);
    if (sh.getLastRow() > 3000) sh.deleteRows(2, 500);
  } catch (e) {
    console.log('catatLog gagal', e, level, pesan);
  }
}

/* ---------------- Data master ---------------- */

function daftarWarga_() {
  const sh = getSS_().getSheetByName(APP.SH.WARGA);
  if (!sh || sh.getLastRow() < 2) return [];
  const def = Number(setting_('Nominal Iuran Default', 0));
  return sh.getRange(2, 1, sh.getLastRow() - 1, 7).getValues()
    .filter(r => String(r[1]).trim())
    .map(r => ({
      nama: String(r[0]).trim(),
      rumah: String(r[1]).trim(),
      wa: normWA_(r[2]),
      pj: String(r[3]).trim(),
      nominal: Number(r[4]) || def,
      aktif: String(r[5] || 'AKTIF').trim().toUpperCase() !== 'NONAKTIF',
      key: rumahKey_(r[1]),
    }))
    .sort((a, b) => bandingRumah_(a.rumah, b.rumah));
}

function cariWarga_(rumah) {
  const k = rumahKey_(rumah);
  return daftarWarga_().find(w => w.key === k) || null;
}

function daftarSecurity_() {
  const sh = getSS_().getSheetByName(APP.SH.SECURITY);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues()
    .filter(r => String(r[0]).trim())
    .map(r => ({ nama: String(r[0]).trim(), wa: normWA_(r[1]), gaji: Number(r[2]) || 0, jabatan: String(r[3] || '').trim() || 'Security' }));
}

function nomorBendahara_() {
  return String(setting_('No WA Bendahara', '')).split(/[,;\s]+/).map(normWA_).filter(Boolean);
}

/** BENDAHARA | SECURITY | WARGA | TAMU */
function peranDari_(wa) {
  wa = normWA_(wa);
  if (!wa) return 'TAMU';
  if (nomorBendahara_().indexOf(wa) >= 0) return 'BENDAHARA';
  if (daftarSecurity_().some(s => s.wa === wa)) return 'SECURITY';
  if (daftarWarga_().some(w => w.wa === wa)) return 'WARGA';
  return 'TAMU';
}

function namaDariWA_(wa, cadangan) {
  wa = normWA_(wa);
  const s = daftarSecurity_().find(x => x.wa === wa);
  if (s) return 'Security ' + s.nama;
  if (nomorBendahara_().indexOf(wa) >= 0) return String(setting_('Nama Bendahara', 'Bendahara'));
  const w = daftarWarga_().find(x => x.wa === wa);
  if (w) return w.nama;
  return cadangan || wa;
}
