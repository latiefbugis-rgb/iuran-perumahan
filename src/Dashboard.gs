/**
 * ============================================================
 *  WEB APP
 *   <URL>                 -> formulir publik "Lapor Pembayaran"
 *   <URL>?key=<ADMIN_KEY> -> dashboard bendahara
 * ============================================================
 */

function doGet(e) {
  const p = (e && e.parameter) || {};
  const nama = String(setting_('Nama Perumahan', ''));
  // Di dalam halaman web, getUrl() memberi alamat yang benar: catat agar link di menu/pesan/email tepat
  if (!prop_('WEBAPP_URL')) {
    try { const u = ScriptApp.getService().getUrl(); if (urlValid_(u)) setProp_('WEBAPP_URL', u); } catch (err) { /* abaikan */ }
  }

  if (p.key !== undefined) {
    if (!p.key || p.key !== prop_('ADMIN_KEY')) {
      return HtmlService.createHtmlOutput('<div style="font-family:sans-serif;padding:24px"><h3>Akses ditolak</h3>' +
        '<p>Buka dashboard dari link lengkap di spreadsheet: menu 🏠 Iuran › Lihat link aplikasi.</p></div>');
    }
    const t = HtmlService.createTemplateFromFile('Dashboard');
    t.key = p.key;
    t.namaPerumahan = nama;
    return t.evaluate().setTitle('Dashboard Iuran ' + nama).addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }
  const t = HtmlService.createTemplateFromFile('Lapor');
  t.namaPerumahan = nama;
  return t.evaluate().setTitle('Lapor Iuran ' + nama).addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function cekKey_(k) {
  if (!k || k !== prop_('ADMIN_KEY')) throw new Error('Akses ditolak');
}

function apiAwal(key) {
  cekKey_(key);
  const ini = namaBulan_();
  denganKunci_(() => pastikanSheetBulan_(ini));
  const bulan = daftarSheetBulan_();
  return {
    nama: String(setting_('Nama Perumahan', '')),
    bulanIni: ini,
    pilihanBulan: [geserBulan_(ini, -2), geserBulan_(ini, -1), ini, geserBulan_(ini, 1)]
      .concat(bulan).filter((b, i, a) => a.indexOf(b) === i),
    rumah: daftarWarga_().map(w => ({ rumah: w.rumah, nama: w.nama, nominal: w.nominal })),
    rutin: bacaRutin_(),
    security: daftarSecurity_().map(s => s.nama),
    tanggalGajian: tanggalGajian_(),
    ssUrl: getSS_().getUrl(),
    driveUrl: rootFolder_().getUrl(),
    formUrl: urlFormulir_(),
    waAktif: waAktif_(),
  };
}

function apiRingkasan(key, bulan) {
  cekKey_(key);
  return ringkasanBulan_(bulan) || null;
}

/** Semua pesan siap kirim untuk bulan tertentu, lengkap dengan link wa.me */
function apiPesan(key, bulan) {
  cekKey_(key);
  const r = denganKunci_(() => ringkasanPasti_(bulan));
  const peta = {};
  daftarWarga_().forEach(w => { peta[w.key] = w; });
  const pengumuman = teksPengumumanGrup_(bulan);
  const laporan = teksRingkasan_(r);
  const pencairan = teksPencairan_(bulan);
  return {
    bulan: bulan,
    pengumuman: { teks: pengumuman, url: linkWA_('', pengumuman) },
    laporan: { teks: laporan, url: linkWA_('', laporan) },
    pencairan: pencairan,
    pengingat: r.belum.map(b => {
      const w = peta[rumahKey_(b.rumah)] || { nama: b.nama, rumah: b.rumah, wa: b.wa, nominal: Number(setting_('Nominal Iuran Default', 0)) };
      return { rumah: b.rumah, nama: b.nama, pj: b.pj, wa: w.wa, url: w.wa ? linkWA_(w.wa, teksPengingat_(w, bulan)) : '' };
    }),
    security: daftarSecurity_().map(s => {
      const list = r.belum.filter(b => b.pj.toLowerCase() === s.nama.toLowerCase());
      const teks = teksTagihanSecurity_(s.nama, list, bulan);
      return { nama: s.nama, wa: s.wa, jumlah: list.length, teks: teks, url: list.length && s.wa ? linkWA_(s.wa, teks) : '' };
    }),
  };
}

function apiAntrian(key) {
  cekKey_(key);
  return daftarMenunggu_().slice(0, 40).map(a => ({
    id: a.id, waktu: fmtTgl_(a.waktu, 'dd/MM/yyyy HH:mm'), jenis: a.jenis, metode: a.metode,
    rumah: a.rumah, nominal: a.nominal, bulan: a.bulan, ket: a.ket, pengirim: a.pengirim,
    namaPengirim: a.namaPengirim, link: a.link, gambar: gambarDataUrl_(a.fileId),
    jumlahBulan: a.jumlahBulan, pemegang: a.pemegang, tunai: a.tunai || (a.metode === 'CASH' ? defaultTunai_(a.pemegang, a.waktu instanceof Date ? a.waktu : new Date()) : ''),
  }));
}

/** Tombol WA lanjutan setelah verifikasi/penolakan (hanya bila gateway tidak aktif) */
function tombolSesudah_(id) {
  if (waAktif_()) return [];
  const a = bacaAntrian_(id);
  if (!a || a.jenis !== 'MASUK') return [];
  const w = cariWarga_(a.rumah);
  if (a.status === APP.STATUS.OK && w && w.wa && yes_(setting_('Kirim Konfirmasi ke Warga', 'YA'))) {
    return [{ label: '📲 Kirim ucapan terima kasih ke ' + w.nama, url: linkWA_(w.wa, teksTerimaKasih_(w, a.bulan, a.nominal, a.metode)) }];
  }
  if (a.status === APP.STATUS.TOLAK) {
    const tujuan = a.pengirim || (w && w.wa);
    if (tujuan) return [{ label: '📲 Kabari pelapor via WA', url: linkWA_(tujuan, teksPenolakan_(a, a.catatan)) }];
  }
  return [];
}

function apiVerifikasi(key, id, ubah) {
  cekKey_(key);
  const pesan = denganKunci_(() => verifikasi_(id, ubah, 'Bendahara (dashboard)'));
  return { pesan: pesan, tombol: tombolSesudah_(id) };
}

function apiTolak(key, id, alasan) {
  cekKey_(key);
  const pesan = denganKunci_(() => tolak_(id, alasan, 'Bendahara (dashboard)'));
  return { pesan: pesan, tombol: tombolSesudah_(id) };
}

/**
 * Input manual oleh bendahara (bukti dari japri / bayar langsung / pengeluaran).
 * f = {jenis:'MASUK'|'KELUAR', rumah, nominal, metode, tanggal:'yyyy-mm-dd', bulan, ket,
 *      file:{name,type,data(base64)}}
 */
function apiInputManual(key, f) {
  cekKey_(key);
  let id;
  const pesan = denganKunci_(() => {
    const jenis = f.jenis === 'KELUAR' ? 'KELUAR' : 'MASUK';
    id = idBaru_(jenis === 'KELUAR' ? 'K' : 'M');
    let fileId = '', link = '';
    if (f.file && f.file.data) {
      const blob = Utilities.newBlob(Utilities.base64Decode(f.file.data), f.file.type || 'image/jpeg', f.file.name || 'bukti.jpg');
      const file = simpanBuktiSementara_(blob, id + ' ' + (jenis === 'MASUK' ? f.rumah : f.ket));
      fileId = file.getId(); link = file.getUrl();
    }
    tambahAntrian_({
      id: id, waktu: tanggalDari_(f.tanggal) || new Date(), jenis: jenis,
      metode: jenis === 'MASUK' ? (f.metode || 'TRANSFER') : (f.metode || 'TRANSFER/CASH'),
      rumah: jenis === 'MASUK' ? f.rumah : '', nominal: Number(f.nominal) || 0,
      bulan: String(f.bulan || namaBulan_()).toLowerCase(), ket: f.ket || '',
      namaPengirim: 'Input manual bendahara', fileId: fileId, link: link,
    });
    try {
      return verifikasi_(id, { tanggal: f.tanggal, jumlahBulan: jenis === 'MASUK' ? f.jumlahBulan : '' }, 'Bendahara (input manual)');
    } catch (e) {
      throw new Error(e.message + ' (tersimpan di antrian sebagai ' + id + ')');
    }
  });
  return { pesan: pesan, tombol: tombolSesudah_(id) };
}

/** Aksi lain. Pengiriman otomatis hanya tersedia jika gateway WA aktif. */
function apiAksi(key, aksi, bulan) {
  cekKey_(key);
  bulan = bulan || namaBulan_();
  if (aksi === 'sinkron') return 'Sinkron selesai, ' + denganKunci_(() => sinkronWarga_(bulan)) + ' rumah baru ditambahkan.';
  if (aksi === 'bagikan') return bagikanBuktiLama_() + ' foto bukti sekarang bisa dilihat warga.';
  if (aksi === 'email') return emailKeBendahara_('Tes notifikasi', [{ teks: 'Notifikasi email berfungsi ✅' }])
    ? 'Email tes terkirim ke ' + emailBendahara_() : 'Gagal mengirim email, lihat sheet Log.';
  if (!waAktif_()) throw new Error('Gateway WA tidak aktif. Gunakan tombol "Kirim WA" di setiap pesan.');
  switch (aksi) {
    case 'pengingat': return 'Pengingat terkirim otomatis ke ' + kirimPengingatPribadi_(bulan) + ' warga.';
    case 'laporan': kirimLaporan_(bulan); return 'Laporan ' + bulan + ' terkirim ke grup.';
    case 'tugas': kirimTugasSecurity_(bulan); return 'Daftar tagihan dikirim ke security.';
    default: throw new Error('Aksi tidak dikenal: ' + aksi);
  }
}
