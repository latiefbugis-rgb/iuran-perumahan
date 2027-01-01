/**
 * ============================================================
 *  OTOMASI HARIAN – trigger setiap hari (default pukul 08.00)
 *
 *  Selalu otomatis:
 *   - Tgl 1: buat sheet & folder bulan baru (dana awal = sisa bulan lalu)
 *   - Sinkron data warga ke sheet bulan berjalan
 *
 *  Pesan WA:
 *   - TANPA gateway: bendahara menerima SATU email "tugas hari ini"
 *     (pengumuman, laporan, pencairan, pengingat, tagihan security,
 *     laporan yang menunggu verifikasi) + tombol ke dashboard, tempat
 *     pesan WA tinggal dikirim dengan sekali ketuk.
 *   - DENGAN gateway: pesan dikirim otomatis.
 * ============================================================
 */

function jalankanHarian(e) {
  // Fungsi publik (dibutuhkan trigger): cegah dijalankan lebih dari sekali per hari
  const hariIni = fmtTgl_(new Date(), 'yyyy-MM-dd');
  if (prop_('HARIAN_TERAKHIR') === hariIni) return;
  setProp_('HARIAN_TERAKHIR', hariIni);
  jalankanHarian_();
}

function jalankanHarian_() {
  const now = new Date();
  const hari = Number(fmtTgl_(now, 'd'));
  const bulan = namaBulan_(now);
  const gateway = waAktif_();
  const langkah = [], email = [];
  const coba = (nama, fn) => {
    try { fn(); langkah.push(nama + ' ✓'); }
    catch (err) { langkah.push(nama + ' ✗ ' + err.message); catatLog_('ERROR', 'Harian/' + nama + ': ' + err.message, err.stack); }
  };

  if (yes_(setting_('Perbarui Otomatis', 'YA'))) coba('Perbarui kode', () => perbaruiDariGitHub_(false));
  coba('Sheet bulan', () => denganKunci_(() => sinkronWarga_(bulan)));
  const tglPengingat = daftarTanggal_(setting_('Tanggal Pengingat', '1,3,5'));

  if (hari === 1) {
    const lalu = geserBulan_(bulan, -1);
    if (getSS_().getSheetByName(lalu)) coba('Laporan bulan lalu', () => {
      if (gateway) kirimLaporan_(lalu);
      else email.push({ judul: '📊 Laporan kas ' + lalu + ' – kirim ke grup warga', teks: teksRingkasan_(ringkasanPasti_(lalu)) });
    });
    coba('Pengumuman', () => {
      const g = String(setting_('ID Grup Warga', '')).trim();
      if (gateway && g) kirimWA_(g, teksPengumumanGrup_(bulan));
      else email.push({ judul: '📢 Pengumuman iuran – kirim ke grup warga', teks: teksPengumumanGrup_(bulan) });
    });
    coba('Pencairan', () => {
      const t = teksPencairan_(bulan);
      if (t) { email.push({ judul: '💸 Pencairan bulan ini', teks: t }); if (gateway) kirimKeBendahara_(t); }
    });
  }

  if (tglPengingat.indexOf(hari) >= 0) coba('Pengingat', () => {
    if (gateway) { kirimPengingatPribadi_(bulan); return; }
    const r = ringkasanPasti_(bulan);
    if (r.belum.length) email.push({
      judul: '📨 Jadwal pengingat: ' + r.belum.length + ' rumah belum bayar',
      teks: r.belum.map((b, i) => (i + 1) + '. ' + b.rumah + ' – ' + b.nama).join('\n') +
        '\n\nBuka dashboard › tab *Kirim WA* › Pengingat, lalu ketuk tombol WA di setiap nama.',
    });
  });

  if (tglPengingat.length && hari === Math.max.apply(null, tglPengingat) + 1) coba('Tagihan security', () => {
    if (gateway) { kirimTugasSecurity_(bulan); return; }
    const r = ringkasanPasti_(bulan);
    if (r.belum.length) email.push({
      judul: '👮 Kirim daftar tagihan ke security',
      teks: teksBelumBayar_(bulan, '') + '\n\nBuka dashboard › tab *Kirim WA* › Tagihan security.',
    });
  });

  if (hari === tanggalGajian_()) coba('Gajian security', () => {
    const t = teksRekapGaji_(bulan);
    if (!t) return;
    const isi = t + '\n\nHari ini jadwal pelunasan gaji security. Semua laporan tunai yang ditahan security harus sudah ' +
      'diverifikasi agar potongannya benar. Bayar di dashboard › tab *Gaji Security* › Bayar sisa gaji.\n' +
      'Mulai besok, iuran tunai yang diterima security wajib diserahkan ke bendahara.';
    email.push({ judul: '👮 Gajian security hari ini (tgl ' + hari + ')', teks: isi });
    if (gateway) kirimKeBendahara_(isi);
  });

  coba('Antrian', () => {
    const list = daftarMenunggu_();
    if (!list.length) return;
    email.push({
      judul: '⏳ ' + list.length + ' laporan menunggu verifikasi',
      teks: list.slice(0, 30).map(a => '• ' + a.id + ' ' + (a.jenis === 'MASUK' ? a.rumah : a.ket) + ' ' +
        rupiah_(a.nominal) + ' ' + a.metode + ' – ' + fmtTgl_(a.waktu, 'dd/MM HH:mm')).join('\n'),
    });
    if (gateway) kirimKeBendahara_(teksDigestAntrian_(list));
  });

  if (email.length) coba('Email', () => emailKeBendahara_('Tugas hari ini – ' + fmtTgl_(now, 'dd/MM/yyyy'), email));
  catatLog_('INFO', 'Proses harian ' + fmtTgl_(now, 'dd/MM/yyyy'), langkah.join(' | '));
}

/* ---------------- Pengiriman otomatis (hanya jika gateway WA aktif) ---------------- */

function kirimPengingatPribadi_(bulan) {
  if (!waAktif_()) return 0;
  const r = ringkasanPasti_(bulan);
  const peta = {};
  daftarWarga_().forEach(w => { peta[w.key] = w; });
  let n = 0;
  r.belum.forEach(b => {
    const w = peta[rumahKey_(b.rumah)];
    if (!w || !w.wa || !w.aktif) return;
    kirimWA_(w.wa, teksPengingat_(w, bulan));
    n++;
    Utilities.sleep(700); // jeda agar nomor gateway tidak dianggap spam
  });
  kirimKeBendahara_('📨 Pengingat iuran ' + bulan + ' terkirim ke ' + n + ' warga yang belum membayar (' +
    r.sudah.length + '/' + r.jumlahRumah + ' rumah sudah bayar).');
  return n;
}

function kirimTugasSecurity_(bulan) {
  if (!waAktif_()) return;
  const r = ringkasanPasti_(bulan);
  if (!r.belum.length) { kirimKeGrupLaporan_('🎉 Semua rumah sudah membayar iuran ' + bulan + '. Terima kasih!'); return; }
  daftarSecurity_().forEach(s => {
    const list = r.belum.filter(b => b.pj.toLowerCase() === s.nama.toLowerCase());
    if (list.length && s.wa) kirimWA_(s.wa, teksTagihanSecurity_(s.nama, list, bulan));
  });
  kirimKeGrupLaporan_(teksBelumBayar_(bulan, ''));
}

function kirimLaporan_(bulan) {
  const t = teksRingkasan_(ringkasanPasti_(bulan));
  if (!waAktif_()) return t;
  kirimKeGrupLaporan_(t);
  const g = String(setting_('ID Grup Warga', '')).trim();
  if (g && yes_(setting_('Kirim Laporan ke Grup Warga', 'YA'))) kirimWA_(g, t);
  return t;
}

/** "1,3,5" -> [1,3,5]. Sheets kadang mengubah "1,3,5" menjadi tanggal 1/3/2005: tetap dibaca 1,3,5. */
function daftarTanggal_(v) {
  if (v instanceof Date) v = [v.getDate(), v.getMonth() + 1, v.getFullYear() % 100].join(',');
  return String(v).split(/[,;\s]+/).map(Number).filter(n => n >= 1 && n <= 28);
}
