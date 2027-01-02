/**
 * HALAMAN KHUSUS PJ PENAGIHAN (security / petugas)
 * Setiap PJ punya link pribadi berisi kode rahasia: <URL Aplikasi Warga>pj.html#k=<kode>
 * Halaman hanya menampilkan rumah tanggung jawab PJ itu: status bulan ini, tunggakan,
 * dan tombol WA tagih. Kode disimpan di Script Properties dan bisa diganti dari dashboard.
 */
function kodePJ_(nama, baru) {
  const k = 'PJKODE_' + nama;
  let t = prop_(k);
  if (!t || baru) { t = Utilities.getUuid().replace(/-/g, '').slice(0, 24); setProp_(k, t); }
  return t;
}

function cariPJ_(kode) {
  kode = String(kode || '').trim();
  if (kode.length < 16) return null;
  return daftarSecurity_().find(s => prop_('PJKODE_' + s.nama) === kode) || null;
}

/** Bendahara: link halaman setiap PJ */
function apiPJLink(key) {
  cekKey_(key);
  const base = urlPwa_(), warga = daftarWarga_().filter(w => w.aktif);
  return {
    adaUrl: !!base,
    list: daftarSecurity_().map(s => {
      const url = base ? base + 'pj.html#k=' + kodePJ_(s.nama) : '';
      const jumlah = warga.filter(w => w.pj.toLowerCase() === s.nama.toLowerCase()).length;
      const teks = 'Assalamu\'alaikum ' + s.nama + ' 🙏\nIni link halaman PJ penagihan iuran ' + String(setting_('Nama Perumahan', '')) +
        '. Di sini terlihat rumah tanggung jawab Bapak yang sudah/belum bayar, lengkap dengan tombol WA untuk menagih:\n' + url +
        '\n\nSimpan/tambahkan ke layar HP. Mohon link ini tidak dibagikan ke orang lain.';
      return { nama: s.nama, jabatan: s.jabatan, jumlah: jumlah, url: url, wa: s.wa && url ? linkWA_(s.wa, teks) : '', teks: teks };
    }),
  };
}

function apiPJGantiKode(key, nama) {
  cekKey_(key);
  if (!cariSecurity_(nama)) throw new Error('Nama PJ tidak terdaftar.');
  kodePJ_(nama, true);
  catatLog_('INFO', 'Kode link PJ diganti', nama);
  return apiPJLink(key);
}

/** Halaman PJ: rumah tanggung jawab + status bulan ini + tunggakan */
function apiPJ(kode) {
  const s = cariPJ_(kode);
  if (!s) throw new Error('Link PJ tidak berlaku (mungkin sudah diganti). Minta link baru ke bendahara.');
  const bulan = namaBulan_();
  const r = denganKunci_(() => ringkasanPasti_(bulan));
  const sudah = {}, dimuka = {};
  r.sudah.forEach(o => { sudah[rumahKey_(o.rumah)] = o; });
  r.dimuka.forEach(o => { dimuka[rumahKey_(o.rumah)] = o; });
  const diperiksa = {};
  daftarMenunggu_().filter(a => a.jenis === 'MASUK').forEach(a => { diperiksa[rumahKey_(a.rumah)] = true; });
  const rw = riwayatSemua_();
  const list = daftarWarga_().filter(w => w.aktif && w.pj.toLowerCase() === s.nama.toLowerCase()).map(w => {
    const t = tagihanRumah_(w, rw), sd = sudah[w.key], dm = dimuka[w.key];
    const bulanBelum = t.tunggakan.concat(t.belumBulanIni ? [t.bulanIni] : []);
    return {
      rumah: w.rumah, nama: w.nama, iuran: w.nominal,
      status: sd ? 'L' : dm ? 'M' : 'B', nominal: sd ? sd.nominal : 0, tgl: sd ? sd.tgl : '', metode: sd ? sd.metode : '',
      sampai: dm ? dm.sampai : '', diperiksa: !!diperiksa[w.key],
      bulanBelum: bulanBelum, totalTagihan: t.totalTagihan,
      wa: w.wa && bulanBelum.length ? linkWA_(w.wa, teksTagihan_(w, t, bulanBelum) + '\n\nSalam, ' + s.nama) : '', adaWa: !!w.wa,
    };
  }).sort((a, b) => bandingRumah_(a.rumah, b.rumah));
  return {
    nama: s.nama, jabatan: s.jabatan, perumahan: String(setting_('Nama Perumahan', '')), bulan: bulan,
    list: list, total: list.length, lunas: list.filter(x => x.status !== 'B').length,
    totalTagihan: list.reduce((n, x) => n + x.totalTagihan, 0),
    diperbarui: fmtTgl_(new Date(), 'dd/MM/yyyy HH:mm'),
  };
}
