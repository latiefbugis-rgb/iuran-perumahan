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

/**
 * Selisih pembayaran terhadap iuran: iuran × jumlah bulan yang dibayar
 * (1 + bulan di muka yang dimulai tepat sesudah `bulan`). >0 lebih bayar, <0 kurang bayar.
 */
function selisihBayar_(iuran, rumah, bulan, nominal) {
  iuran = Number(iuran) || 0; nominal = Number(nominal) || 0;
  if (!iuran || !nominal) return { harus: 0, selisih: 0, bulan: 1 };
  const i = idxBulan_(bulan), k = rumahKey_(rumah);
  const d = i === null ? null : daftarDimuka_().find(x => x.key === k && x.dari === i + 1);
  const n = 1 + (d ? d.sampai - d.dari + 1 : 0);
  return { harus: iuran * n, selisih: nominal - iuran * n, bulan: n };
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
  // Tandai sheet bulan yang sudah ada; sheet yang dibuat nanti ditandai saat dibuat
  for (let i = idxBulan_(dari); i <= idxBulan_(sampai); i++) tandaiDimuka_(teksIdx_(i));
  CacheService.getScriptCache().remove('kas_' + bulan.replace(/\s+/g, '_'));
  return sampai;
}

/**
 * Tulis "LUNAS DI MUKA s/d <bulan>" di kolom Metode sheet bulanan untuk rumah
 * yang belum ada pembayaran di bulan itu tetapi sudah dibayar di muka.
 * Kolom Nominal tetap kosong sehingga total pemasukan tidak berubah.
 */
function tandaiDimuka_(bulan) {
  const sh = getSS_().getSheetByName(bulan);
  if (!sh || idxBulan_(bulan) === null) return 0;
  const M = APP.M, last = barisTerakhir_(sh, M.C_RUMAH);
  if (last < M.FIRST) return 0;
  const n = last - M.FIRST + 1;
  const rumah = sh.getRange(M.FIRST, M.C_RUMAH, n, 1).getValues();
  const v = sh.getRange(M.FIRST, M.C_NOM, n, 2).getValues();
  let jumlah = 0, ubah = false;
  const out = v.map((r, i) => {
    let met = String(r[1] || '');
    if (!(Number(r[0]) > 0)) {
      const d = dimukaUntuk_(rumah[i][0], bulan);
      const tanda = d ? 'LUNAS DI MUKA s/d ' + d.sampaiTeks : '';
      if (d) jumlah++;
      if (met !== tanda && (tanda || /^LUNAS DI MUKA/.test(met))) { met = tanda; ubah = true; }
    }
    return [met];
  });
  if (ubah) sh.getRange(M.FIRST, M.C_METODE, n, 1).setValues(out);
  return jumlah;
}
