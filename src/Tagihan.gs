/**
 * Tagihan & riwayat iuran PER RUMAH, dari semua sheet bulan sampai bulan ini.
 * - Warga: tab "Cek" menampilkan riwayat rumahnya + total tunggakan (tanpa nomor WA).
 * - Bendahara: daftar tunggakan semua rumah + tombol WA pengingat berisi rincian bulan.
 * Bulan dihitung "belum bayar" bila rumah tercatat di sheet bulan itu, nominalnya kosong,
 * dan tidak lunas di muka. Bulan berjalan dipisahkan dari tunggakan (bulan-bulan sebelumnya).
 */
function riwayatSemua_() {
  const M = APP.M;
  const ini = parseBulan_(namaBulan_()), idxIni = ini.y * 12 + ini.m;
  const bulanList = daftarSheetBulan_().filter(n => { const p = parseBulan_(n); return p.y * 12 + p.m <= idxIni; });
  const data = {};
  bulanList.forEach(bln => {
    const sh = getSS_().getSheetByName(bln);
    const last = barisTerakhir_(sh, M.C_RUMAH);
    if (last < M.FIRST) return;
    sh.getRange(M.FIRST, 1, last - M.FIRST + 1, M.C_METODE).getValues().forEach(r => {
      const k = rumahKey_(r[M.C_RUMAH - 1]);
      if (!k) return;
      const d = (data[k] = data[k] || {});
      const nom = Number(r[M.C_NOM - 1]) || 0;
      // rumah bisa muncul lebih dari sekali (mis. bayar dua kali); jumlahkan
      if (d[bln]) { d[bln].nominal += nom; if (nom && !d[bln].tgl) d[bln].tgl = fmtTgl_(r[M.C_TGL - 1]); }
      else d[bln] = { nominal: nom, tgl: fmtTgl_(r[M.C_TGL - 1]), metode: String(r[M.C_METODE - 1]) };
    });
  });
  return { bulanIni: namaBulan_(), bulanList: bulanList, data: data };
}

function tagihanRumah_(w, rw) {
  const riwayat = [];
  rw.bulanList.forEach(bln => {
    const d = (rw.data[w.key] || {})[bln];
    if (d && d.nominal > 0) return riwayat.push({ bulan: bln, status: 'L', nominal: d.nominal, tgl: d.tgl, metode: d.metode, selisih: selisihBayar_(w.nominal, w.rumah, bln, d.nominal).selisih });
    const dm = dimukaUntuk_(w.rumah, bln);
    if (dm) return riwayat.push({ bulan: bln, status: 'M', sampai: dm.sampaiTeks });
    if (d) riwayat.push({ bulan: bln, status: 'B', nominal: w.nominal });
  });
  const tunggak = riwayat.filter(x => x.status === 'B' && x.bulan !== rw.bulanIni).map(x => x.bulan);
  const ini = riwayat.find(x => x.bulan === rw.bulanIni);
  const belumIni = !!ini && ini.status === 'B';
  return {
    rumah: w.rumah, iuran: w.nominal, bulanIni: rw.bulanIni,
    riwayat: riwayat.reverse(), tunggakan: tunggak, totalTunggakan: tunggak.length * w.nominal,
    belumBulanIni: belumIni, totalTagihan: (tunggak.length + (belumIni ? 1 : 0)) * w.nominal,
  };
}

/** Bendahara: semua rumah aktif yang masih punya tagihan, terbanyak di atas */
function apiTunggakan(key) {
  cekKey_(key);
  const rw = riwayatSemua_();
  const list = daftarWarga_().filter(w => w.aktif).map(w => {
    const t = tagihanRumah_(w, rw);
    const bulan = t.tunggakan.concat(t.belumBulanIni ? [t.bulanIni] : []);
    return Object.assign(t, {
      nama: w.nama, pj: w.pj, bulanBelum: bulan,
      wa: w.wa ? linkWA_(w.wa, teksTagihan_(w, t, bulan)) : '',
    });
  }).filter(t => t.bulanBelum.length)
    .sort((a, b) => b.totalTagihan - a.totalTagihan || bandingRumah_(a.rumah, b.rumah));
  return { bulanIni: rw.bulanIni, list: list, total: list.reduce((s, t) => s + t.totalTagihan, 0) };
}

function teksTagihan_(w, t, bulan) {
  return 'Selamat ' + salam_() + ' Bapak/Ibu ' + (w.nama || '') + ' (rumah ' + w.rumah + ') 🙏\n' +
    'Kami informasikan iuran ' + String(setting_('Nama Perumahan', '')) + ' yang belum tercatat:\n' +
    bulan.map(b => '• ' + b + ' – ' + rupiah_(w.nominal)).join('\n') + '\n' +
    '*Total: ' + rupiah_(t.totalTagihan) + '*\n\n' +
    (setting_('Info Rekening', '') ? 'Transfer ke: ' + setting_('Info Rekening', '') + '\n' : '') +
    'Jika sudah membayar, mohon abaikan pesan ini. Terima kasih.';
}
