/**
 * ============================================================
 *  FORMULIR PUBLIK "LAPOR PEMBAYARAN"
 *  URL: <URL Web App>  (tanpa parameter) – sematkan di deskripsi grup.
 *  Tidak perlu login Google. Hanya 3 fungsi di file ini yang dapat
 *  dipanggil dari halaman publik; fungsi lain berakhiran "_" (privat).
 * ============================================================
 */

const BATAS_FILE_BYTES = 8 * 1024 * 1024;

/** Data awal formulir. Sengaja TIDAK memuat nama/nomor WA warga (privasi). */
function apiFormAwal() {
  const ini = namaBulan_();
  return {
    nama: String(setting_('Nama Perumahan', '')),
    rekening: String(setting_('Info Rekening', '')),
    perluKode: !!String(setting_('Kode Lapor', '')).trim(),
    bulanIni: ini,
    pilihanBulan: [geserBulan_(ini, -2), geserBulan_(ini, -1), ini, geserBulan_(ini, 1)],
    rumah: daftarWarga_().filter(w => w.aktif).map(w => ({ rumah: w.rumah, nominal: w.nominal })),
    // bolehTahan: security masih dalam fase pengambilan awal gaji (s/d tanggal gajian & gaji bulan ini belum lunas)
    security: daftarSecurity_().map(s => ({ nama: s.nama, bolehTahan: defaultTunai_(s.nama, new Date()) === 'TAHAN' })),
    tanggalGajian: tanggalGajian_(),
  };
}

/**
 * f = { pelapor:'WARGA'|'SECURITY', namaSecurity, tunai:'TAHAN'|'SERAH' (security), rumah, bulan,
 *       metode:'TRANSFER'|'CASH', diterimaOleh, nominal, wa, catatan, kode, file:{name,type,data(base64)} }
 */
function apiLapor(f) {
  f = f || {};
  const kode = String(setting_('Kode Lapor', '')).trim();
  if (kode && String(f.kode || '').trim().toLowerCase() !== kode.toLowerCase()) {
    throw new Error('Kode lapor salah. Lihat deskripsi grup WhatsApp atau tanyakan ke bendahara.');
  }
  const w = cariWarga_(f.rumah);
  if (!w || !w.aktif) throw new Error('Nomor rumah tidak terdaftar.');

  const security = daftarSecurity_();
  const pelapor = f.pelapor === 'SECURITY' ? 'SECURITY' : 'WARGA';
  let namaPelapor, pemegang = '', tunai = '';
  if (pelapor === 'SECURITY') {
    const s = security.find(x => x.nama === f.namaSecurity);
    if (!s) throw new Error('Pilih nama security.');
    namaPelapor = 'Security ' + s.nama;
    pemegang = s.nama;
    // Sesudah tanggal gajian / gaji sudah lunas: uang wajib diserahkan
    tunai = f.tunai === 'TAHAN' && defaultTunai_(s.nama, new Date()) === 'TAHAN' ? 'TAHAN' : 'SERAH';
  } else {
    namaPelapor = 'Warga ' + w.rumah;
    const s = security.find(x => x.nama === f.diterimaOleh);
    if (f.metode === 'CASH' && s) pemegang = s.nama; // perlakuan TAHAN/SERAH ditentukan saat verifikasi
  }
  const metode = pelapor === 'SECURITY' ? 'CASH' : (f.metode === 'CASH' ? 'CASH' : 'TRANSFER');
  const nominal = Math.round(Number(f.nominal));
  if (!(nominal >= 1000 && nominal <= 100000000)) throw new Error('Nominal tidak valid.');
  const bulan = String(f.bulan || '').toLowerCase();
  const jumlahBulan = Math.min(12, Math.max(1, Math.round(Number(f.jumlahBulan)) || 1));
  const b = parseBulan_(bulan), now = parseBulan_(namaBulan_());
  if (!b || Math.abs((b.y * 12 + b.m) - (now.y * 12 + now.m)) > 12) throw new Error('Bulan iuran tidak valid.');
  const wa = f.wa ? normWA_(f.wa) : '';
  if (wa && !/^62\d{8,13}$/.test(wa)) throw new Error('Nomor WhatsApp tidak valid (contoh: 08123456789).');
  if (!f.file || !f.file.data) throw new Error('Foto bukti wajib dilampirkan.');
  const type = String(f.file.type || '');
  if (!/^image\//.test(type) && type !== 'application/pdf') throw new Error('Bukti harus berupa foto atau PDF.');
  if (String(f.file.data).length * 0.75 > BATAS_FILE_BYTES) throw new Error('Ukuran file terlalu besar (maks 8 MB).');

  // Batas laporan untuk mencegah spam: 5/jam per rumah, 120/jam total
  const cache = CacheService.getScriptCache();
  const kRumah = 'lapor_' + w.key, kAll = 'lapor_all';
  const nRumah = Number(cache.get(kRumah) || 0), nAll = Number(cache.get(kAll) || 0);
  if (nRumah >= 5 || nAll >= 120) throw new Error('Terlalu banyak laporan. Silakan coba lagi 1 jam lagi.');
  cache.put(kRumah, String(nRumah + 1), 3600);
  cache.put(kAll, String(nAll + 1), 3600);

  const catatan = [
    metode === 'CASH' && pelapor === 'WARGA' && f.diterimaOleh ? 'Tunai diserahkan ke ' + String(f.diterimaOleh).slice(0, 40) : '',
    tunai === 'TAHAN' ? 'Ditahan sebagai pengambilan gaji' : (pelapor === 'SECURITY' ? 'Akan diserahkan ke bendahara' : ''),
    String(f.catatan || '').slice(0, 300),
  ].filter(Boolean).join(' · ');

  return denganKunci_(() => {
    const id = idBaru_('M');
    const blob = Utilities.newBlob(Utilities.base64Decode(f.file.data), type, String(f.file.name || 'bukti').slice(0, 80));
    const file = simpanBuktiSementara_(blob, id + ' ' + w.rumah + ' ' + metode + ' ' + nominal);
    tambahAntrian_({
      id: id, jenis: 'MASUK', metode: metode, rumah: w.rumah, nominal: nominal, bulan: bulan,
      ket: catatan, pengirim: wa, namaPengirim: namaPelapor, chatId: '',
      fileId: file.getId(), link: file.getUrl(), pemegang: pemegang, tunai: tunai, jumlahBulan: jumlahBulan,
    });

    if (yes_(setting_('Notifikasi Bendahara Instan', 'YA'))) {
      const teks = '🔔 Laporan baru *' + id + '*\n' + w.rumah + ' – ' + w.nama + '\n' +
        rupiah_(nominal) + ' via ' + metode + ' (' + bulan + (jumlahBulan > 1 ? ' + ' + (jumlahBulan - 1) + ' bulan berikutnya' : '') + ')\nDilaporkan: ' + namaPelapor +
        (wa ? ' (' + wa + ')' : '') + (catatan ? '\nCatatan: ' + catatan : '') +
        '\nBukti: ' + file.getUrl() + '\n\nCek mutasi rekening/kas, lalu verifikasi di dashboard.';
      emailKeBendahara_('Laporan baru ' + id + ' – ' + w.rumah + ' ' + rupiah_(nominal), [{ teks: teks }]);
      if (waAktif_()) kirimKeBendahara_(teks + '\nAtau balas: *OK ' + id + '* / *TOLAK ' + id + ' <alasan>*');
    }
    const hasil = { id: id, rumah: w.rumah, nominal: nominal, bulan: bulan, jumlahBulan: jumlahBulan, metode: metode, pelapor: pelapor, pemegang: pemegang, tunai: tunai };
    return Object.assign(hasil, tombolLaporWA_(hasil, w, namaPelapor));
  });
}

/** Status pembayaran satu rumah: bulan ini + laporan yang masih menunggu */
function apiCekStatus(rumah) {
  const w = cariWarga_(rumah);
  if (!w) throw new Error('Nomor rumah tidak terdaftar.');
  const bulan = namaBulan_();
  const r = denganKunci_(() => ringkasanPasti_(bulan));
  const s = r.sudah.find(x => rumahKey_(x.rumah) === w.key);
  const dm = s ? null : dimukaUntuk_(w.rumah, bulan);
  const menunggu = daftarMenunggu_().filter(a => a.jenis === 'MASUK' && rumahKey_(a.rumah) === w.key)
    .map(a => ({ id: a.id, nominal: a.nominal, bulan: a.bulan, metode: a.metode, waktu: fmtTgl_(a.waktu, 'dd/MM/yyyy HH:mm') }));
  return {
    rumah: w.rumah, bulan: bulan, iuran: w.nominal,
    sudah: !!s || !!dm, dimuka: dm ? dm.sampaiTeks : '', nominal: s ? s.nominal : 0, tgl: s ? s.tgl : '', metode: s ? s.metode : '',
    menunggu: menunggu,
  };
}

/**
 * Pesan WA setelah warga/security mengisi formulir: ke bendahara (japri) dan ke grup.
 * Dibuka di HP pelapor lewat link wa.me; tombol "bagikan foto" memakai fitur berbagi HP jika tersedia.
 */
function tombolLaporWA_(h, w, namaPelapor) {
  const metode = h.metode === 'CASH' ? 'tunai' : 'transfer';
  let teks;
  if (h.pelapor === 'SECURITY') {
    teks = '💵 *Laporan iuran tunai*\n' +
      'Rumah: ' + w.rumah + '\nBulan: ' + periodeTeks_(h) + '\nNominal: ' + rupiah_(h.nominal) + '\n' +
      'Diterima: ' + namaPelapor + '\n' +
      'Status uang: ' + (h.tunai === 'TAHAN' ? 'ditahan sebagai pengambilan awal gaji' : 'akan diserahkan ke bendahara') + '\n' +
      'No. laporan: *' + h.id + '*';
  } else {
    teks = 'Selamat ' + salam_() + ', Bapak/Ibu Bendahara 🙏\n' +
      'Saya warga rumah *' + w.rumah + '* telah membayar iuran *' + periodeTeks_(h) + '* sebesar *' + rupiah_(h.nominal) +
      '* via ' + metode + (h.pemegang ? ' (diserahkan ke ' + h.pemegang + ')' : '') + '.\n' +
      'Bukti sudah saya unggah di formulir, no. laporan *' + h.id + '*.\nTerima kasih.';
  }
  const bendahara = nomorBendahara_()[0] || '';
  return {
    teksWA: teks,
    waBendahara: bendahara ? linkWA_(bendahara, teks) : '',
    waGrup: linkWA_('', teks),
  };
}

function salam_() {
  const j = Number(fmtTgl_(new Date(), 'HH'));
  return j < 11 ? 'pagi' : j < 15 ? 'siang' : j < 18 ? 'sore' : 'malam';
}

/** "desember 2026" atau "desember 2026 s/d februari 2027 (3 bulan)" */
function periodeTeks_(h) {
  return h.jumlahBulan > 1 ? h.bulan + ' s/d ' + geserBulan_(h.bulan, h.jumlahBulan - 1) + ' (' + h.jumlahBulan + ' bulan)' : h.bulan;
}
