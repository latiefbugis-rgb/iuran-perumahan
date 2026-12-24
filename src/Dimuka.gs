/**
 * ============================================================
 *  BAYAR DI MUKA (beberapa bulan sekaligus)
 *  Sheet "Bayar di Muka": satu baris per periode yang sudah lunas
 *  tanpa pembayaran di bulan itu sendiri. Uangnya tercatat di bulan
 *  saat dibayar; bulan-bulan berikutnya tampil "Lunas (di muka)".
 *  Contoh: A1 bayar Rp720.000 di Januari untuk 12 bulan ->
 *          baris: A1 | februari 2026 | desember 2026
 * ============================================================
 */

const KOL_DIMUKA = ['No Rumah', 'Dari Bulan', 'Sampai Bulan', 'Nominal', 'Tanggal Bayar', 'Catatan', 'Ref'];
let _dimukaCache = null;

function shDimuka_() {
  const ss = getSS_();
  let sh = ss.getSheetByName(APP.SH.DIMUKA);
  if (!sh) {
    sh = ss.insertSheet(APP.SH.DIMUKA);
    sh.getRange(1, 1, 1, KOL_DIMUKA.length).setValues([KOL_DIMUKA])
      .setFontWeight('bold').setBackground('#1a73e8').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.getRange(2, 1, 1000, 3).setNumberFormat('@');
  }
  return sh;
}

// Terima teks "desember 2026" atau tanggal (jika Sheets mengubah teks menjadi tanggal)
function idxBulan_(b) {
  if (b instanceof Date) return b.getFullYear() * 12 + b.getMonth();
  const p = parseBulan_(String(b || '').toLowerCase().trim());
  return p ? p.y * 12 + p.m : null;
}
const teksIdx_ = i => APP.BULAN[i % 12] + ' ' + Math.floor(i / 12);

function daftarDimuka_() {
  if (_dimukaCache) return _dimukaCache;
  const sh = getSS_().getSheetByName(APP.SH.DIMUKA);
  if (!sh || sh.getLastRow() < 2) return (_dimukaCache = []);
  _dimukaCache = sh.getRange(2, 1, sh.getLastRow() - 1, KOL_DIMUKA.length).getValues()
    .filter(r => String(r[0]).trim() && idxBulan_(r[1]) !== null && idxBulan_(r[2]) !== null)
    .map(r => ({ rumah: String(r[0]).trim(), key: rumahKey_(r[0]), dari: idxBulan_(r[1]), sampai: idxBulan_(r[2]),
      sampaiTeks: teksIdx_(idxBulan_(r[2])), nominal: Number(r[3]) || 0, ket: String(r[5] || '') }));
  return _dimukaCache;
}

/** Periode bayar di muka yang mencakup rumah & bulan ini, atau null */
function dimukaUntuk_(rumah, bulan) {
  const k = rumahKey_(rumah), i = idxBulan_(bulan);
  if (i === null) return null;
  return daftarDimuka_().find(d => d.key === k && d.dari <= i && i <= d.sampai) || null;
}

/** Catat bulan-bulan sesudah `bulan` sebagai lunas di muka (jumlahBulan termasuk bulan itu sendiri) */
function catatDimuka_(rumah, bulan, jumlahBulan, nominal, tanggal, ref) {
  const n = Math.round(Number(jumlahBulan) || 1);
  if (n < 2) return '';
  const dari = geserBulan_(bulan, 1), sampai = geserBulan_(bulan, n - 1);
  shDimuka_().appendRow([txt_(rumah), txt_(dari), txt_(sampai), Number(nominal) || 0, tanggal || new Date(),
    'Dibayar ' + n + ' bulan sekaligus (' + bulan + ' s/d ' + sampai + ')', ref || '']);
  _dimukaCache = null;
  CacheService.getScriptCache().remove('kas_' + bulan.replace(/\s+/g, '_'));
  return sampai;
}
