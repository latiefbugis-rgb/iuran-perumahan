/**
 * LAPORAN KEDATANGAN PETUGAS SAMPAH
 * Security/warga memotret petugas sampah saat datang -> tercatat waktu (jam server) + foto.
 * Foto disimpan di folder bulan › "Petugas Sampah". Rekap per bulan bisa dilihat semua warga
 * di halaman Kas dan disalin ke grup WA.
 */
const KOL_SAMPAH = ['Waktu', 'Bulan', 'Pelapor', 'Catatan', 'Bukti', 'ID'];
const HARI_ID = ['Minggu', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'];

function shSampah_() {
  const ss = getSS_();
  let sh = ss.getSheetByName(APP.SH.SAMPAH);
  if (!sh) {
    sh = ss.insertSheet(APP.SH.SAMPAH);
    sh.getRange(1, 1, 1, KOL_SAMPAH.length).setValues([KOL_SAMPAH])
      .setFontWeight('bold').setBackground('#1a73e8').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.getRange(2, 1, 2000, 1).setNumberFormat('dd/MM/yyyy HH:mm');
    sh.getRange(2, 2, 2000, 1).setNumberFormat('@');
    [150, 120, 160, 260, 320, 90].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  }
  return sh;
}

/** f = { pelapor, catatan, kode, files:[{name,type,data}] } */
function apiLaporSampah(f) {
  f = f || {};
  const kode = String(setting_('Kode Lapor', '')).trim();
  if (kode && String(f.kode || '').trim().toLowerCase() !== kode.toLowerCase()) {
    throw new Error('Kode lapor salah. Lihat deskripsi grup WhatsApp atau tanyakan ke bendahara.');
  }
  const pelapor = String(f.pelapor || '').trim().slice(0, 40);
  if (!pelapor) throw new Error('Isi nama pelapor.');
  const files = daftarFileMasuk_(f);
  if (!files.length) throw new Error('Foto petugas sampah wajib dilampirkan.');
  files.forEach(x => {
    if (!/^image\//.test(String(x.type || ''))) throw new Error('Bukti harus berupa foto.');
    if (String(x.data).length * 0.75 > BATAS_FILE_BYTES) throw new Error('Ukuran foto terlalu besar (maks 8 MB).');
  });
  const cache = CacheService.getScriptCache();
  const n = Number(cache.get('sampah_all') || 0);
  if (n >= 20) throw new Error('Terlalu banyak laporan. Silakan coba lagi 1 jam lagi.');
  cache.put('sampah_all', String(n + 1), 3600);

  return denganKunci_(() => {
    const waktu = new Date(), bulan = namaBulan_(waktu), id = idBaru_('S');
    const folder = subFolder_(pastikanFolderBulan_(bulan), 'Petugas Sampah');
    const links = files.map((x, i) => {
      const blob = Utilities.newBlob(Utilities.base64Decode(x.data), x.type || 'image/jpeg', String(x.name || 'foto.jpg').slice(0, 80));
      const file = folder.createFile(blob);
      file.setName(bersihkanNamaFile_('Sampah ' + fmtTgl_(waktu, 'yyyy-MM-dd HH.mm') + ' ' + pelapor + (files.length > 1 ? ' (' + (i + 1) + ')' : '')) +
        ekstensi_(blob.getName(), blob.getContentType()));
      if (buktiTerbuka_()) { try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) { /* kebijakan domain */ } }
      return file.getUrl();
    });
    shSampah_().appendRow([waktu, txt_(bulan), pelapor, String(f.catatan || '').slice(0, 300), links.join(' '), id]);
    cache.remove('sampah_' + bulan.replace(/\s+/g, '_'));
    const teks = '🚛 *Petugas sampah datang*\n' + HARI_ID[waktu.getDay()] + ', ' + fmtTgl_(waktu, 'dd/MM/yyyy') +
      ' pukul ' + fmtTgl_(waktu, 'HH.mm') + '\nDilaporkan: ' + pelapor + (f.catatan ? '\nCatatan: ' + String(f.catatan).slice(0, 300) : '');
    return { id: id, waktu: fmtTgl_(waktu, 'dd/MM/yyyy HH.mm'), teksWA: teks, waGrup: linkWA_('', teks) };
  });
}

function entriSampah_() {
  const sh = getSS_().getSheetByName(APP.SH.SAMPAH);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, KOL_SAMPAH.length).getValues()
    .filter(r => r[0] instanceof Date)
    .map(r => ({
      waktu: r[0], bulan: namaBulan_(r[0]), pelapor: String(r[2]), catatan: String(r[3]),
      links: String(r[4]).split(/\s+/).filter(Boolean), id: String(r[5]),
    }));
}

/** Rekap kedatangan per bulan (publik, tanpa data pribadi warga) */
function apiSampah(bulan) {
  if (!yes_(setting_('Halaman Kas Warga', 'YA'))) return { nonaktif: true };
  const ini = namaBulan_();
  const semua = entriSampah_();
  const daftar = semua.map(e => e.bulan).concat([ini]).filter((b, i, a) => a.indexOf(b) === i)
    .sort((a, b) => idxBulan_(b) - idxBulan_(a));
  bulan = String(bulan || '').toLowerCase();
  if (daftar.indexOf(bulan) < 0) bulan = ini;
  const cache = CacheService.getScriptCache(), ck = 'sampah_' + bulan.replace(/\s+/g, '_');
  const c = cache.get(ck);
  if (c) return JSON.parse(c);

  const list = semua.filter(e => e.bulan === bulan).sort((a, b) => a.waktu - b.waktu).map(e => ({
    id: e.id, tgl: fmtTgl_(e.waktu, 'dd/MM/yyyy'), hari: HARI_ID[e.waktu.getDay()], jam: fmtTgl_(e.waktu, 'HH.mm'),
    pelapor: e.pelapor, catatan: e.catatan, bukti: e.links.map(idDrive_).filter(Boolean),
  }));
  const hari = list.map(x => x.tgl).filter((t, i, a) => a.indexOf(t) === i);
  const hasil = {
    nama: String(setting_('Nama Perumahan', '')), bulan: bulan, daftarBulan: daftar,
    list: list.slice().reverse(), jumlah: list.length, jumlahHari: hari.length,
    terakhir: list.length ? list[list.length - 1].hari + ', ' + list[list.length - 1].tgl + ' ' + list[list.length - 1].jam : '',
    teks: teksSampah_(bulan, list, hari.length),
    diperbarui: fmtTgl_(new Date(), 'dd/MM/yyyy HH:mm'),
  };
  try { cache.put(ck, JSON.stringify(hasil), 120); } catch (e) { /* terlalu besar */ }
  return hasil;
}

function teksSampah_(bulan, list, jumlahHari) {
  const nama = String(setting_('Nama Perumahan', ''));
  let t = '🚛 *Laporan Petugas Sampah' + (nama ? ' ' + nama : '') + '*\n*' + bulan.toUpperCase() + '*\n\n' +
    'Kedatangan: *' + jumlahHari + ' hari* (' + list.length + ' laporan)\n\n';
  t += list.length ? list.map(x => '• ' + x.hari.slice(0, 3) + ', ' + x.tgl.slice(0, 5) + ' – ' + x.jam +
    (x.catatan ? ' (' + x.catatan + ')' : '')).join('\n') : 'Belum ada laporan kedatangan.';
  return t;
}
