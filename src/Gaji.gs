/**
 * ============================================================
 *  GAJI & KASBON SECURITY
 *
 *  Buku besar di sheet "Gaji Security", satu baris per kejadian:
 *    KASBON        uang muka dari bendahara (kas keluar)
 *    TAHAN_TUNAI   iuran tunai warga yang ditahan security sebagai
 *                  pengambilan awal gaji (fase tgl 1 s/d tanggal gajian)
 *    PENGEMBALIAN  security mengembalikan uang ke bendahara
 *    PELUNASAN     sisa gaji dibayar (tanggal gajian, default tgl 6).
 *                  Menandai periode LUNAS; kasbon/tunai berikutnya
 *                  otomatis masuk periode bulan depan.
 *    BAWAAN        selisih yang dibawa ke periode berikut (bukan kas):
 *                  positif = potongan (security berutang),
 *                  negatif = tambahan (gaji kurang dibayar)
 *
 *  Sisa gaji = Gaji pokok − bawaan − kasbon − tunai ditahan
 *              + pengembalian − pelunasan
 *
 *  Setiap kejadian kas juga dicatat di tabel PENGELUARAN sheet bulan
 *  (keterangan "Gaji security <nama> (...)"), sehingga sisa dana kas
 *  tetap sesuai uang yang benar-benar dipegang bendahara.
 * ============================================================
 */

const KOL_GAJI = ['Tanggal', 'Periode', 'Security', 'Jenis', 'Nominal', 'Keterangan', 'Ref', 'Link Bukti', 'Dicatat'];
const JENIS_GAJI = ['KASBON', 'TAHAN_TUNAI', 'PENGEMBALIAN', 'PELUNASAN', 'BAWAAN'];

function shGaji_() {
  const ss = getSS_();
  let sh = ss.getSheetByName(APP.SH.GAJI);
  if (!sh) {
    sh = ss.insertSheet(APP.SH.GAJI);
    sh.getRange(1, 1, 1, KOL_GAJI.length).setValues([KOL_GAJI])
      .setFontWeight('bold').setBackground('#1a73e8').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.getRange(2, 1, 2000, 1).setNumberFormat('dd/MM/yyyy');
    sh.getRange(2, 5, 2000, 1).setNumberFormat('"Rp"#,##0');
  }
  return sh;
}

function tanggalGajian_() {
  return Math.min(28, Math.max(1, Number(setting_('Tanggal Gajian Security', 6)) || 6));
}

function cariSecurity_(nama) {
  const n = String(nama || '').trim().toLowerCase();
  return daftarSecurity_().find(s => s.nama.toLowerCase() === n) || null;
}

function entriGaji_() {
  const sh = shGaji_();
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, KOL_GAJI.length).getValues()
    .filter(r => r[2])
    .map(r => ({
      tanggal: r[0], periode: r[1] instanceof Date ? namaBulan_(r[1]) : String(r[1]).toLowerCase().trim(), security: String(r[2]), jenis: String(r[3]).toUpperCase(),
      nominal: Number(r[4]) || 0, ket: String(r[5]), ref: String(r[6]), link: String(r[7]),
    }));
}

function tambahEntriGaji_(e) {
  shGaji_().appendRow([e.tanggal || new Date(), txt_(e.periode), e.security, e.jenis, Number(e.nominal) || 0,
    e.ket || '', e.ref || '', e.link || '', e.oleh || 'Bendahara']);
}

function sudahLunas_(nama, periode, entri) {
  const n = nama.toLowerCase();
  return (entri || entriGaji_()).some(e => e.jenis === 'PELUNASAN' && e.periode === periode && e.security.toLowerCase() === n);
}

/** Periode gaji yang sedang berjalan untuk security ini: bulan ini, atau bulan depan jika bulan ini sudah lunas */
function periodeAktif_(nama, tanggal) {
  const bln = namaBulan_(tanggal || new Date());
  return sudahLunas_(nama, bln) ? geserBulan_(bln, 1) : bln;
}

/**
 * Default perlakuan uang tunai yang dipegang security:
 * TAHAN bila dilaporkan s/d tanggal gajian dan gaji bulan itu belum lunas; selain itu SERAH.
 */
function defaultTunai_(pemegang, waktu) {
  const s = cariSecurity_(pemegang);
  if (!s) return 'SERAH';
  const d = waktu instanceof Date ? waktu : new Date();
  return Number(fmtTgl_(d, 'd')) <= tanggalGajian_() && !sudahLunas_(s.nama, namaBulan_(d)) ? 'TAHAN' : 'SERAH';
}

function rekapGaji_(periode) {
  const entri = entriGaji_();
  const menunggu = daftarMenunggu_();
  return daftarSecurity_().map(s => {
    const n = s.nama.toLowerCase();
    const list = entri.filter(e => e.periode === periode && e.security.toLowerCase() === n);
    const jml = j => list.filter(e => e.jenis === j).reduce((t, e) => t + e.nominal, 0);
    const o = {
      nama: s.nama, wa: s.wa, periode: periode, gaji: s.gaji,
      bawaan: jml('BAWAAN'), kasbon: jml('KASBON'), tahan: jml('TAHAN_TUNAI'),
      pengembalian: jml('PENGEMBALIAN'), pelunasan: jml('PELUNASAN'),
      lunas: list.some(e => e.jenis === 'PELUNASAN'),
      rincian: list.map(e => ({ tanggal: fmtTgl_(e.tanggal), jenis: e.jenis, nominal: e.nominal, ket: e.ket, ref: e.ref, link: e.link })),
      // laporan tunai yang dipegang security ini tapi belum diverifikasi
      tunaiMenunggu: menunggu.filter(a => a.metode === 'CASH' && a.pemegang.toLowerCase() === n)
        .map(a => ({ id: a.id, rumah: a.rumah, nominal: a.nominal })),
    };
    o.sudahDiterima = o.kasbon + o.tahan + o.pelunasan - o.pengembalian;
    o.sisa = o.gaji - o.bawaan - o.kasbon - o.tahan + o.pengembalian - o.pelunasan;
    return o;
  });
}

function rekapSatu_(nama, periode) {
  const r = rekapGaji_(periode).find(x => x.nama.toLowerCase() === String(nama).toLowerCase());
  if (!r) throw new Error('Security "' + nama + '" tidak terdaftar di sheet Security.');
  return r;
}

function labelGaji_(nama, detail) {
  const s = cariSecurity_(nama);
  return 'Gaji ' + (s ? s.jabatan : 'Security').toLowerCase() + ' ' + nama + ' (' + detail + ')';
}

/* ---------------- Pencatatan ---------------- */

/** Kasbon dari bendahara. Bukti foto opsional (fileId sudah tersimpan sementara). */
function catatKasbon_(nama, nominal, tanggal, ket, file, oleh, periodePilih) {
  const s = cariSecurity_(nama);
  if (!s) throw new Error('Security tidak terdaftar.');
  nominal = Math.round(Number(nominal));
  if (!(nominal > 0)) throw new Error('Nominal kasbon belum diisi.');
  tanggal = tanggal || new Date();
  // Periode gaji yang dipotong: otomatis, atau dipilih bendahara (mis. gaji januari diambil di bulan desember)
  let periode = periodeAktif_(s.nama, tanggal);
  if (periodePilih && String(periodePilih).trim()) {
    const p = String(periodePilih).trim().toLowerCase();
    if (idxBulan_(p) == null) throw new Error('Periode gaji "' + periodePilih + '" tidak dikenal.');
    if (idxBulan_(p) < idxBulan_(namaBulan_(tanggal))) throw new Error('Kasbon tidak bisa dipotong dari gaji bulan sebelum tanggal kasbon.');
    if (sudahLunas_(s.nama, p)) throw new Error('Gaji ' + s.nama + ' periode ' + p + ' sudah lunas. Pilih periode berikutnya.');
    periode = p;
  }
  const bulanKas = namaBulan_(tanggal);
  const ref = idBaru_('G');
  const link = file ? arsipkanSemua_(file.getId(), bulanKas, fmtTgl_(tanggal, 'yyyy-MM-dd') + ' KASBON ' + s.nama + ' ' + nominal + ' (' + ref + ')') : '';
  tambahEntriGaji_({ tanggal: tanggal, periode: periode, security: s.nama, jenis: 'KASBON', nominal: nominal, ket: ket, ref: ref, link: link, oleh: oleh });
  catatPengeluaran_(bulanKas, { tanggal: tanggal, keterangan: labelGaji_(s.nama, 'kasbon periode ' + periode + (ket ? ': ' + ket : '')), nominal: nominal, link: link });
  const r = rekapSatu_(s.nama, periode);
  return { pesan: '✅ Kasbon ' + s.nama + ' ' + rupiah_(nominal) + ' dicatat (periode ' + periode + '). Sisa gaji: ' + rupiah_(r.sisa), rekap: r };
}

/** Dipanggil saat verifikasi laporan tunai yang ditahan security */
function catatTahanTunai_(nama, a, tanggal) {
  const s = cariSecurity_(nama);
  if (!s) throw new Error('Pemegang uang tunai "' + nama + '" bukan security terdaftar.');
  const periode = periodeAktif_(s.nama, tanggal);
  tambahEntriGaji_({ tanggal: tanggal, periode: periode, security: s.nama, jenis: 'TAHAN_TUNAI', nominal: a.nominal,
    ket: 'Iuran tunai ' + a.rumah + ' (' + a.bulan + ')', ref: a.id, link: a.link, oleh: a.oleh });
  catatPengeluaran_(namaBulan_(tanggal), { tanggal: tanggal, keterangan: labelGaji_(s.nama, 'diambil dari iuran tunai ' + a.rumah + ', ' + a.id), nominal: a.nominal, link: a.link });
  return periode;
}

function catatPengembalian_(nama, nominal, tanggal, ket, file, oleh) {
  const s = cariSecurity_(nama);
  if (!s) throw new Error('Security tidak terdaftar.');
  nominal = Math.round(Number(nominal));
  if (!(nominal > 0)) throw new Error('Nominal pengembalian belum diisi.');
  tanggal = tanggal || new Date();
  const periode = periodeAktif_(s.nama, tanggal);
  const bulanKas = namaBulan_(tanggal);
  const ref = idBaru_('G');
  const link = file ? arsipkanSemua_(file.getId(), bulanKas, fmtTgl_(tanggal, 'yyyy-MM-dd') + ' PENGEMBALIAN ' + s.nama + ' ' + nominal + ' (' + ref + ')') : '';
  tambahEntriGaji_({ tanggal: tanggal, periode: periode, security: s.nama, jenis: 'PENGEMBALIAN', nominal: nominal, ket: ket, ref: ref, link: link, oleh: oleh });
  // uang kembali ke kas -> pengeluaran negatif
  catatPengeluaran_(bulanKas, { tanggal: tanggal, keterangan: labelGaji_(s.nama, 'pengembalian' + (ket ? ': ' + ket : '')), nominal: -nominal, link: link });
  const r = rekapSatu_(s.nama, periode);
  return { pesan: '✅ Pengembalian ' + s.nama + ' ' + rupiah_(nominal) + ' dicatat. Sisa gaji periode ' + periode + ': ' + rupiah_(r.sisa), rekap: r };
}

/**
 * Bayar sisa gaji & tutup periode. nominal default = sisa (minimal 0).
 * Selisih (dibayar kurang / kasbon melebihi gaji) dibawa ke periode berikut.
 */
function lunasiGaji_(nama, periode, nominal, tanggal, file, oleh) {
  const s = cariSecurity_(nama);
  if (!s) throw new Error('Security tidak terdaftar.');
  if (!parseBulan_(periode)) throw new Error('Periode tidak valid.');
  const r = rekapSatu_(s.nama, periode);
  if (r.lunas) throw new Error('Gaji ' + s.nama + ' periode ' + periode + ' sudah dilunasi.');
  if (r.tunaiMenunggu.length) {
    throw new Error('Masih ada laporan tunai yang dipegang ' + s.nama + ' dan belum diverifikasi (' +
      r.tunaiMenunggu.map(t => t.id + ' ' + t.rumah).join(', ') + '). Verifikasi dulu agar potongan gajinya benar.');
  }
  nominal = nominal === '' || nominal === null || nominal === undefined ? Math.max(0, r.sisa) : Math.round(Number(nominal));
  if (!(nominal >= 0)) throw new Error('Nominal tidak valid.');
  tanggal = tanggal || new Date();
  const bulanKas = namaBulan_(tanggal);
  const ref = idBaru_('G');
  const link = file ? arsipkanSemua_(file.getId(), bulanKas, fmtTgl_(tanggal, 'yyyy-MM-dd') + ' GAJI ' + s.nama + ' ' + periode + ' ' + nominal + ' (' + ref + ')') : '';
  tambahEntriGaji_({ tanggal: tanggal, periode: periode, security: s.nama, jenis: 'PELUNASAN', nominal: nominal, ket: 'Pelunasan gaji ' + periode, ref: ref, link: link, oleh: oleh });
  if (nominal > 0) catatPengeluaran_(bulanKas, { tanggal: tanggal, keterangan: labelGaji_(s.nama, 'pelunasan periode ' + periode), nominal: nominal, link: link });

  const selisih = r.sisa - nominal; // >0: masih kurang dibayar, <0: security berutang
  let catatan = '';
  if (selisih !== 0) {
    const berikut = geserBulan_(periode, 1);
    tambahEntriGaji_({ tanggal: tanggal, periode: berikut, security: s.nama, jenis: 'BAWAAN', nominal: -selisih,
      ket: (selisih > 0 ? 'Kekurangan gaji ' : 'Kelebihan ambil / kasbon ') + periode, ref: ref, oleh: oleh });
    catatan = selisih > 0
      ? ' Kekurangan ' + rupiah_(selisih) + ' ditambahkan ke gaji ' + berikut + '.'
      : ' Kelebihan ' + rupiah_(-selisih) + ' dipotong dari gaji ' + berikut + '.';
  }
  return { pesan: '✅ Gaji ' + s.nama + ' periode ' + periode + ' lunas. Dibayar ' + rupiah_(nominal) + '.' + catatan, rekap: rekapSatu_(s.nama, periode) };
}

/* ---------------- Teks ---------------- */

function teksSlipGaji_(r) {
  const baris = [
    ['Gaji pokok', r.gaji],
    r.bawaan ? [r.bawaan > 0 ? 'Potongan bulan lalu' : 'Kekurangan bulan lalu', -r.bawaan] : null,
    r.kasbon ? ['Kasbon', -r.kasbon] : null,
    r.tahan ? ['Iuran tunai yang diambil', -r.tahan] : null,
    r.pengembalian ? ['Pengembalian', r.pengembalian] : null,
    r.pelunasan ? ['Dibayar (pelunasan)', -r.pelunasan] : null,
  ].filter(Boolean);
  const detail = r.rincian.filter(e => e.jenis === 'KASBON' || e.jenis === 'TAHAN_TUNAI')
    .map(e => '   • ' + e.tanggal + ' ' + (e.jenis === 'KASBON' ? 'Kasbon' : e.ket) + ' ' + rupiah_(e.nominal)).join('\n');
  return '🧾 *Rincian gaji ' + r.nama + ' – ' + r.periode + '*\n\n' +
    baris.map(b => b[0] + ': ' + (b[1] < 0 ? '−' : '') + rupiah_(Math.abs(b[1]))).join('\n') +
    (detail ? '\n\nRincian:\n' + detail : '') +
    '\n\n*' + (r.lunas ? 'Status: LUNAS' : 'Sisa belum dibayar: ' + rupiah_(r.sisa)) + '*\n\n' + tandaTangan_();
}

function teksRekapGaji_(periode) {
  const list = rekapGaji_(periode);
  if (!list.length) return '';
  return '👮 *Gaji security ' + periode + '*\n' + list.map(r =>
    '• ' + r.nama + ': gaji ' + rupiah_(r.gaji) + ', sudah diterima ' + rupiah_(r.sudahDiterima) +
    (r.bawaan ? ', bawaan ' + rupiah_(r.bawaan) : '') + ' → ' +
    (r.lunas ? 'LUNAS' : '*sisa ' + rupiah_(r.sisa) + '*') +
    (r.tunaiMenunggu.length ? ' ⚠️ ' + r.tunaiMenunggu.length + ' laporan tunai belum diverifikasi' : '')).join('\n');
}

/* ---------------- API dashboard ---------------- */

function apiGaji(key, periode) {
  cekKey_(key);
  return { periode: periode, tanggalGajian: tanggalGajian_(), list: rekapGaji_(periode).map(r => Object.assign(r, { slip: linkWA_(r.wa, teksSlipGaji_(r)) })) };
}

/** Simpan foto (satu atau beberapa); kembalikan objek {getId, getUrl} gabungan, atau null */
function simpanFileOpsional_(f, label) {
  const files = daftarFileMasuk_(f || {});
  if (!files.length) return null;
  const s = simpanBanyak_(files, label);
  return { getId: () => s.ids, getUrl: () => s.links };
}

/** f = {aksi:'KASBON'|'PENGEMBALIAN'|'PELUNASAN', nama, periode, nominal, tanggal, ket, file} */
function apiGajiAksi(key, f) {
  cekKey_(key);
  const hasil = denganKunci_(() => {
    const tgl = tanggalDari_(f.tanggal) || new Date();
    const file = simpanFileOpsional_(f, f.aksi + ' ' + f.nama);
    if (f.aksi === 'KASBON') return catatKasbon_(f.nama, f.nominal, tgl, f.ket, file, 'Bendahara (dashboard)', f.periode);
    if (f.aksi === 'PENGEMBALIAN') return catatPengembalian_(f.nama, f.nominal, tgl, f.ket, file, 'Bendahara (dashboard)');
    if (f.aksi === 'PELUNASAN') return lunasiGaji_(f.nama, f.periode, f.nominal, tgl, file, 'Bendahara (dashboard)');
    throw new Error('Aksi tidak dikenal.');
  });
  const r = hasil.rekap;
  const tombol = r.wa ? [{ label: '📲 Kirim rincian gaji ke ' + r.nama, url: linkWA_(r.wa, teksSlipGaji_(r)) }] : [];
  if (waAktif_() && r.wa) { kirimWA_(r.wa, teksSlipGaji_(r)); return { pesan: hasil.pesan + ' Rincian dikirim ke WA ' + r.nama + '.', tombol: [] }; }
  return { pesan: hasil.pesan, tombol: tombol };
}
