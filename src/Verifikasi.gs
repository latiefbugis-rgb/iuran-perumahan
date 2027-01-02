/**
 * ============================================================
 *  ANTRIAN VERIFIKASI
 *  Setiap bukti yang masuk (WA/dashboard) dicatat di sheet
 *  "Antrian Verifikasi" berstatus MENUNGGU. Setelah bendahara
 *  mengecek mutasi rekening -> OK (TERVERIFIKASI) atau TOLAK.
 * ============================================================
 */

const KOL_ANTRIAN = ['ID', 'Waktu', 'Jenis', 'Metode', 'No Rumah', 'Nominal', 'Bulan', 'Keterangan',
  'WA Pengirim', 'Nama Pengirim', 'Chat Asal', 'File ID', 'Link Bukti', 'Status',
  'Diproses Oleh', 'Waktu Proses', 'Catatan', 'Pemegang Tunai', 'Tunai', 'Jumlah Bulan'];

function shAntrian_() { return getSS_().getSheetByName(APP.SH.ANTRIAN); }

/** ID pendek agar mudah diketik di WA: M0001 (masuk), K0002 (keluar) */
// Pemanggil wajib memegang kunci (lihat denganKunci_) agar nomor tidak bentrok.
function idBaru_(prefix) {
  const p = PropertiesService.getScriptProperties();
  const n = Number(p.getProperty('SEQ') || 0) + 1;
  p.setProperty('SEQ', String(n));
  return prefix + String(n).padStart(4, '0');
}

/** Jalankan fn dengan kunci global agar tidak ada penulisan bersamaan */
function denganKunci_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try { return fn(); } finally { lock.releaseLock(); }
}

// Awalan ' memaksa Sheets menyimpan sebagai teks (agar "1-05" tidak jadi tanggal)
function txt_(v) { return v === '' || v === null || v === undefined ? '' : "'" + v; }

function tambahAntrian_(o) {
  shAntrian_().appendRow([
    o.id, o.waktu || new Date(), o.jenis, o.metode || '', txt_(o.rumah || ''), Number(o.nominal) || 0,
    txt_(o.bulan || ''), o.ket || '', txt_(o.pengirim || ''), o.namaPengirim || '', txt_(o.chatId || ''),
    o.fileId || '', o.link || '', o.status || APP.STATUS.MENUNGGU, '', '', '', o.pemegang || '', o.tunai || '',
    Number(o.jumlahBulan) > 1 ? Number(o.jumlahBulan) : '',
  ]);
}

function objAntrian_(r, row) {
  return {
    row: row, id: String(r[0]), waktu: r[1], jenis: String(r[2]), metode: String(r[3]),
    rumah: String(r[4]), nominal: Number(r[5]) || 0, bulan: bulanSel_(r[6]), ket: String(r[7]),
    pengirim: normWA_(r[8]), namaPengirim: String(r[9]), chatId: String(r[10]),
    fileId: String(r[11]), link: String(r[12]), status: String(r[13]),
    oleh: String(r[14]), waktuProses: r[15], catatan: String(r[16]),
    pemegang: String(r[17] || ''), tunai: String(r[18] || ''), // pemegang uang tunai (security) & TAHAN/SERAH
    jumlahBulan: Math.max(1, Number(r[19]) || 1), // > 1 = bayar beberapa bulan sekaligus
  };
}

function semuaAntrian_() {
  const sh = shAntrian_();
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, KOL_ANTRIAN.length).getValues().map((r, i) => objAntrian_(r, i + 2));
}

function bacaAntrian_(id) {
  const want = String(id || '').toUpperCase().trim();
  if (!want) return null;
  const all = semuaAntrian_();
  for (let i = all.length - 1; i >= 0; i--) if (all[i].id.toUpperCase() === want) return all[i];
  return null;
}

function daftarMenunggu_() {
  return semuaAntrian_().filter(a => a.status === APP.STATUS.MENUNGGU);
}

function simpanAntrian_(a) {
  shAntrian_().getRange(a.row, 4, 1, 17).setValues([[
    a.metode, txt_(a.rumah), a.nominal, a.bulan, a.ket, txt_(a.pengirim), a.namaPengirim,
    txt_(a.chatId), a.fileId, a.link, a.status, a.oleh, a.waktuProses || '', a.catatan || '',
    a.pemegang || '', a.tunai || '', a.jumlahBulan > 1 ? a.jumlahBulan : '',
  ]]);
}

function tanggalDari_(s) {
  const m = String(s || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  return m ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]), 12) : null;
}

/**
 * Verifikasi bukti. `ubah` (opsional) dapat mengoreksi:
 * { rumah, nominal, bulan, metode, ket, tanggal:'yyyy-mm-dd',
 *   pemegang:<nama security|''>, tunai:'TAHAN'|'SERAH' }  (khusus pembayaran CASH)
 */
function verifikasi_(id, ubah, oleh) {
  const a = bacaAntrian_(id);
  if (!a) throw new Error('ID ' + id + ' tidak ditemukan.');
  if (a.status !== APP.STATUS.MENUNGGU) throw new Error('ID ' + a.id + ' sudah berstatus ' + a.status + '.');
  ubah = ubah || {};
  ['rumah', 'bulan', 'metode', 'ket'].forEach(k => { if (ubah[k]) a[k] = String(ubah[k]).trim(); });
  if (ubah.nominal) a.nominal = Number(ubah.nominal);
  if (ubah.pemegang !== undefined) a.pemegang = String(ubah.pemegang).trim();
  if (ubah.tunai) a.tunai = String(ubah.tunai).toUpperCase();
  if (ubah.jumlahBulan) a.jumlahBulan = Math.min(24, Math.max(1, Math.round(Number(ubah.jumlahBulan)) || 1));
  a.bulan = a.bulan.toLowerCase();
  if (!parseBulan_(a.bulan)) throw new Error('Bulan tidak valid: "' + a.bulan + '" (contoh: desember 2026)');
  if (!(a.nominal > 0)) throw new Error('Nominal belum diisi.');
  const tgl = tanggalDari_(ubah.tanggal) || (a.waktu instanceof Date ? a.waktu : new Date());

  let pesan;
  if (a.jenis === 'MASUK') {
    const w = cariWarga_(a.rumah);
    if (!w) throw new Error('Rumah "' + a.rumah + '" tidak terdaftar di sheet Warga.');
    a.rumah = w.rumah;
    if (a.fileId) {
      a.link = arsipkanSemua_(a.fileId, a.bulan,
        fmtTgl_(tgl, 'yyyy-MM-dd') + ' ' + w.rumah + ' ' + a.metode + ' ' + a.nominal + ' (' + a.id + ')');
    }
    // Uang tunai dipegang security: ditahan sebagai pengambilan gaji, atau diserahkan ke bendahara
    if (a.metode !== 'CASH' || !cariSecurity_(a.pemegang)) { a.tunai = a.metode === 'CASH' ? 'SERAH' : ''; }
    else if (a.tunai !== 'TAHAN' && a.tunai !== 'SERAH') a.tunai = defaultTunai_(a.pemegang, tgl);
    const hasil = catatPemasukan_(a.bulan, { rumah: w.rumah, nama: w.nama, tanggal: tgl, nominal: a.nominal, metode: a.metode, link: a.link });
    pesan = '✅ ' + a.id + ' terverifikasi: ' + w.rumah + ' (' + w.nama + ') ' + rupiah_(a.nominal) +
      ' ' + a.metode + ' → ' + a.bulan + (hasil.total !== a.nominal ? ' (total bulan ini ' + rupiah_(hasil.total) + ')' : '');
    if (a.jumlahBulan > 1) pesan += '\n📅 Lunas di muka sampai ' + catatDimuka_(w.rumah, a.bulan, a.jumlahBulan, a.nominal, tgl, a.id);
    if (a.tunai === 'TAHAN') {
      a.oleh = oleh || 'Bendahara';
      const periode = catatTahanTunai_(a.pemegang, a, tgl);
      pesan += '\n💵 Ditahan ' + a.pemegang + ' sebagai pengambilan gaji ' + periode + ' (sisa gaji ' + rupiah_(rekapSatu_(a.pemegang, periode).sisa) + ')';
    } else if (a.metode === 'CASH' && cariSecurity_(a.pemegang)) {
      pesan += '\n💵 Uang tunai diserahkan ' + a.pemegang + ' ke bendahara';
    }

    if (yes_(setting_('Kirim Konfirmasi ke Warga', 'YA')) && w.wa) {
      kirimWA_(w.wa, teksTerimaKasih_(w, a.bulan, a.nominal, a.metode)); // hanya jika gateway aktif
    }
    // Kabari chat asal (grup / security) jika berbeda dari WA warga
    if (a.chatId && normWA_(a.chatId) !== w.wa) kirimWA_(a.chatId, '✔️ Bukti ' + a.id + ' (' + w.rumah + ' ' + rupiah_(a.nominal) + ') sudah diverifikasi bendahara.');
  } else {
    if (!a.ket) throw new Error('Keterangan pengeluaran belum diisi.');
    if (a.fileId) {
      a.link = arsipkanSemua_(a.fileId, a.bulan,
        fmtTgl_(tgl, 'yyyy-MM-dd') + ' PENGELUARAN ' + a.ket + ' ' + a.nominal + ' (' + a.id + ')');
    }
    catatPengeluaran_(a.bulan, { tanggal: tgl, keterangan: a.ket, nominal: a.nominal, link: a.link });
    pesan = '✅ Pengeluaran ' + a.id + ' dicatat: ' + a.ket + ' ' + rupiah_(a.nominal) + ' → ' + a.bulan;
  }

  a.status = APP.STATUS.OK;
  a.oleh = oleh || 'Bendahara';
  a.waktuProses = new Date();
  simpanAntrian_(a);
  return pesan;
}

function tolak_(id, alasan, oleh) {
  const a = bacaAntrian_(id);
  if (!a) throw new Error('ID ' + id + ' tidak ditemukan.');
  if (a.status !== APP.STATUS.MENUNGGU) throw new Error('ID ' + a.id + ' sudah berstatus ' + a.status + '.');
  pindahkanKeDitolak_(a.fileId);
  a.status = APP.STATUS.TOLAK;
  a.oleh = oleh || 'Bendahara';
  a.waktuProses = new Date();
  a.catatan = alasan || '';
  simpanAntrian_(a);
  const pesanWarga = teksPenolakan_(a, alasan);
  if (a.chatId) kirimWA_(a.chatId, pesanWarga);
  else if (a.pengirim) kirimWA_(a.pengirim, pesanWarga);
  return '🚫 ' + a.id + ' ditolak. Alasan: ' + (alasan || '-');
}
