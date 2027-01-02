/**
 * RIWAYAT PEMBAYARAN (dashboard bendahara)
 * Semua pembayaran dari seluruh sheet bulan, disaring berdasarkan tanggal bayar
 * (tanggal transfer / tunai) dan cara bayar.
 */
function apiRiwayatBayar(key, f) {
  cekKey_(key);
  f = f || {};
  const M = APP.M;
  const dari = String(f.dari || ''), sampai = String(f.sampai || ''); // yyyy-MM-dd
  const metode = String(f.metode || 'SEMUA').toUpperCase();
  // Jam laporan dari antrian (laporan yang sudah diverifikasi), dicocokkan per rumah + bulan
  const jam = {};
  semuaAntrian_().forEach(a => {
    if (a.jenis !== 'MASUK' || a.status !== APP.STATUS.OK || Object.prototype.toString.call(a.waktu) !== '[object Date]') return;
    (jam[rumahKey_(a.rumah) + '|' + a.bulan] = jam[rumahKey_(a.rumah) + '|' + a.bulan] || []).push({ id: a.id, jam: fmtTgl_(a.waktu, 'dd/MM HH:mm'), nominal: a.nominal });
  });
  const list = [];
  daftarSheetBulan_().forEach(bln => {
    const sh = getSS_().getSheetByName(bln);
    const last = barisTerakhir_(sh, M.C_RUMAH);
    if (last < M.FIRST) return;
    const n = last - M.FIRST + 1;
    const rows = sh.getRange(M.FIRST, 1, n, M.C_METODE).getValues();
    const bukti = sh.getRange(M.FIRST, M.C_LINK, n, 1).getRichTextValues();
    rows.forEach((r, i) => {
      const nominal = Number(r[M.C_NOM - 1]) || 0, t = r[M.C_TGL - 1];
      if (!nominal || Object.prototype.toString.call(t) !== '[object Date]' || isNaN(t)) return;
      const iso = fmtTgl_(t, 'yyyy-MM-dd');
      if ((dari && iso < dari) || (sampai && iso > sampai)) return;
      const cara = String(r[M.C_METODE - 1] || '').toUpperCase();
      const tunai = /CASH|TUNAI/.test(cara);
      if (metode === 'TRANSFER' && (tunai || !/TRANSFER/.test(cara))) return;
      if (metode === 'CASH' && !tunai) return;
      const rt = bukti[i][0];
      const links = rt ? rt.getRuns().map(x => x.getLinkUrl()).filter(Boolean) : [];
      const lap = jam[rumahKey_(r[M.C_RUMAH - 1]) + '|' + bln] || [];
      list.push({
        tgl: iso, tglTeks: fmtTgl_(t, 'dd/MM/yyyy'), bulan: bln, rumah: String(r[M.C_RUMAH - 1]), nama: String(r[1]), pj: String(r[M.C_PJ - 1] || ''),
        nominal: nominal, metode: cara, links: links, laporan: lap.map(x => x.id + ' ' + x.jam).join(', '),
      });
    });
  });
  list.sort((a, b) => a.tgl < b.tgl ? 1 : a.tgl > b.tgl ? -1 : bandingRumah_(a.rumah, b.rumah));
  const tot = x => x.reduce((s, y) => s + y.nominal, 0);
  const tr = list.filter(x => !/CASH|TUNAI/.test(x.metode)), ca = list.filter(x => /CASH|TUNAI/.test(x.metode));
  return { list: list, jumlah: list.length, total: tot(list), transfer: { jumlah: tr.length, total: tot(tr) }, tunai: { jumlah: ca.length, total: tot(ca) } };
}
