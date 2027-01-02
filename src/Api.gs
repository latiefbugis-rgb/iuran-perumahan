/**
 * ============================================================
 *  API JSON untuk aplikasi web (GitHub Pages / PWA)
 *  Aplikasi di HP memanggil URL web app ini dengan POST:
 *    { "rpc": "<nama fungsi>", "args": [...] }
 *  Hanya fungsi di daftar ini yang bisa dipanggil. Fungsi bendahara
 *  memeriksa kunci admin sendiri (cekKey_).
 * ============================================================
 */

const RPC_ = {
  // publik (warga & security)
  apiFormAwal: (...a) => apiFormAwal(...a),
  apiLapor: (...a) => apiLapor(...a),
  apiCekStatus: (...a) => apiCekStatus(...a),
  apiKasPublik: (...a) => apiKasPublik(...a),
  apiRekapTahun: (...a) => apiRekapTahun(...a),
  apiLaporSampah: (...a) => apiLaporSampah(...a),
  apiPJ: (...a) => apiPJ(...a),
  apiSampah: (...a) => apiSampah(...a),
  apiTunggakan: (...a) => apiTunggakan(...a),
  apiWargaDaftar: (...a) => apiWargaDaftar(...a),
  apiPJLink: (...a) => apiPJLink(...a),
  apiPJGantiKode: (...a) => apiPJGantiKode(...a),
  apiWargaSimpan: (...a) => apiWargaSimpan(...a),
  // bendahara (butuh kunci)
  apiAwal: (...a) => apiAwal(...a),
  apiRingkasan: (...a) => apiRingkasan(...a),
  apiPesan: (...a) => apiPesan(...a),
  apiAntrian: (...a) => apiAntrian(...a),
  apiVerifikasi: (...a) => apiVerifikasi(...a),
  apiTolak: (...a) => apiTolak(...a),
  apiTerverifikasi: (...a) => apiTerverifikasi(...a),
  apiBatal: (...a) => apiBatal(...a),
  apiRiwayatBayar: (...a) => apiRiwayatBayar(...a),
  apiInputManual: (...a) => apiInputManual(...a),
  apiAksi: (...a) => apiAksi(...a),
  apiGaji: (...a) => apiGaji(...a),
  apiGajiAksi: (...a) => apiGajiAksi(...a),
};

function jsonOut_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function jalankanRpc_(data) {
  const fn = Object.prototype.hasOwnProperty.call(RPC_, data.rpc) ? RPC_[data.rpc] : null;
  if (!fn) return jsonOut_({ ok: false, error: 'Fungsi tidak dikenal' });
  try {
    const hasil = fn.apply(null, Array.isArray(data.args) ? data.args : []);
    return jsonOut_({ ok: true, data: hasil === undefined ? null : hasil });
  } catch (err) {
    if (!/Akses ditolak|tidak valid|salah|Pilih|tidak terdaftar|Terlalu banyak|Lampirkan|Isi /i.test(err.message)) {
      catatLog_('ERROR', 'rpc ' + data.rpc + ': ' + err.message, err.stack);
    }
    return jsonOut_({ ok: false, error: err.message });
  }
}

/** ID file Google Drive dari URL bukti */
function idDrive_(u) {
  const m = String(u || '').match(/\/d\/([\w-]{2,})/) || String(u || '').match(/[?&]id=([\w-]{2,})/);
  return m ? m[1] : '';
}

/** Foto bukti boleh dilihat siapa pun yang punya link (dipakai halaman Kas Warga) */
function buktiTerbuka_() {
  return yes_(setting_('Halaman Kas Warga', 'YA')) || yes_(setting_('Bagikan Link Bukti', 'TIDAK'));
}

/**
 * Laporan kas untuk semua warga: ringkasan, status bayar per rumah, pengeluaran,
 * dan foto bukti. Nomor WA tidak pernah ditampilkan; nama warga hanya jika diizinkan.
 */
function apiKasPublik(bulan) {
  if (!yes_(setting_('Halaman Kas Warga', 'YA'))) return { nonaktif: true };
  const daftar = daftarSheetBulan_();
  const ini = namaBulan_();
  bulan = String(bulan || '').toLowerCase();
  if (daftar.indexOf(bulan) < 0) bulan = daftar.indexOf(ini) >= 0 ? ini : (daftar[daftar.length - 1] || ini);

  const cache = CacheService.getScriptCache();
  const ck = 'kas_' + bulan.replace(/\s+/g, '_');
  const c = cache.get(ck);
  if (c) return JSON.parse(c);

  const M = APP.M;
  const tampilNama = yes_(setting_('Tampilkan Nama Warga', 'TIDAK'));
  const hasil = {
    nama: String(setting_('Nama Perumahan', '')), bulan: bulan, bulanIni: ini,
    daftarBulan: daftar.slice().reverse(), tampilNama: tampilNama,
    danaAwal: 0, pemasukan: 0, pengeluaran: 0, sisa: 0, rumah: [], keluar: [], menunggu: 0,
    diperbarui: fmtTgl_(new Date(), 'dd/MM/yyyy HH:mm'),
  };
  const sh = getSS_().getSheetByName(bulan);
  if (sh) {
    const top = sh.getRange('B3:B6').getValues().map(r => Number(r[0]) || 0);
    [hasil.danaAwal, hasil.pemasukan, hasil.pengeluaran, hasil.sisa] = top;
    const last = barisTerakhir_(sh, M.C_RUMAH);
    if (last >= M.FIRST) {
      const n = last - M.FIRST + 1;
      const v = sh.getRange(M.FIRST, 1, n, M.C_METODE).getValues();
      const rt = sh.getRange(M.FIRST, M.C_LINK, n, 1).getRichTextValues();
      v.forEach((r, i) => {
        if (!String(r[M.C_RUMAH - 1]).trim()) return;
        const links = linksDari_(rt[i][0]);
        const nom = Number(r[M.C_NOM - 1]) || 0;
        const dm = nom > 0 ? null : dimukaUntuk_(r[M.C_RUMAH - 1], bulan);
        hasil.rumah.push({
          rumah: String(r[M.C_RUMAH - 1]), nama: tampilNama ? String(r[M.C_NAMA - 1]) : '',
          tgl: fmtTgl_(r[M.C_TGL - 1]), nominal: Number(r[M.C_NOM - 1]) || 0,
          metode: String(r[M.C_METODE - 1]), bukti: links.map(idDrive_).filter(Boolean),
          dimuka: dm ? dm.sampaiTeks : '',
        });
      });
    }
    const lastE = barisTerakhir_(sh, M.E_KET);
    if (lastE >= M.FIRST) {
      const n = lastE - M.FIRST + 1;
      const v = sh.getRange(M.FIRST, M.E_TGL, n, 3).getValues();
      const rt = sh.getRange(M.FIRST, M.E_LINK, n, 1).getRichTextValues();
      v.forEach((r, i) => {
        if (!String(r[1]).trim()) return;
        hasil.keluar.push({ tgl: fmtTgl_(r[0]), ket: String(r[1]), nominal: Number(r[2]) || 0, bukti: linksDari_(rt[i][0]).map(idDrive_).filter(Boolean) });
      });
    }
  }
  hasil.menunggu = daftarMenunggu_().filter(a => a.jenis === 'MASUK' && a.bulan === bulan).length;
  try { cache.put(ck, JSON.stringify(hasil), 60); } catch (e) { /* terlalu besar untuk cache */ }
  return hasil;
}

function linksDari_(rt) {
  if (!rt) return [];
  const urls = rt.getRuns().map(r => r.getLinkUrl()).filter(Boolean);
  const txt = rt.getText().trim();
  if (!urls.length && /^https?:\/\//.test(txt)) urls.push(txt);
  return urls.filter((u, i) => urls.indexOf(u) === i);
}

/** Buka akses lihat (siapa pun dengan link) untuk semua foto bukti di folder bulan */
function bagikanBuktiLama_() {
  let n = 0;
  const it = rootFolder_().getFolders();
  while (it.hasNext()) {
    const f = it.next();
    if (!parseBulan_(f.getName())) continue; // lewati _Menunggu Verifikasi & _Ditolak
    const files = f.getFiles();
    while (files.hasNext()) {
      try { files.next().setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); n++; } catch (e) { /* kebijakan domain */ }
    }
  }
  return n;
}

/**
 * Rekap setahun untuk halaman Kas warga: status tiap rumah per bulan.
 * L = lunas (bayar di bulan itu), M = lunas di muka, B = belum bayar,
 * '' = belum ada data (bulan yang akan datang / sebelum aplikasi dipakai).
 * Tidak memuat nomor WA; nama hanya jika "Tampilkan Nama Warga" = YA.
 */
function apiRekapTahun(tahun) {
  if (!yes_(setting_('Halaman Kas Warga', 'YA'))) return { nonaktif: true };
  const ini = parseBulan_(namaBulan_()), idxIni = ini.y * 12 + ini.m;
  const daftar = daftarSheetBulan_();
  const daftarTahun = daftar.map(n => parseBulan_(n).y).concat([ini.y])
    .filter((y, i, a) => a.indexOf(y) === i).sort((a, b) => b - a);
  tahun = Number(tahun);
  if (daftarTahun.indexOf(tahun) < 0) tahun = ini.y;

  const cache = CacheService.getScriptCache();
  const ck = 'rekap_' + tahun;
  const c = cache.get(ck);
  if (c) return JSON.parse(c);

  const M = APP.M;
  const tampilNama = yes_(setting_('Tampilkan Nama Warga', 'TIDAK'));
  const baris = {};
  const ambil = (rumah, nama) => {
    const k = rumahKey_(rumah);
    if (!baris[k]) baris[k] = { rumah: String(rumah).trim(), nama: tampilNama ? String(nama || '') : '', s: ['', '', '', '', '', '', '', '', '', '', '', ''] };
    return baris[k];
  };
  daftarWarga_().filter(w => w.aktif).forEach(w => ambil(w.rumah, w.nama));

  const adaData = [];
  for (let m = 0; m < 12; m++) {
    const bulan = APP.BULAN[m] + ' ' + tahun, idx = tahun * 12 + m, lewat = idx <= idxIni;
    const sh = getSS_().getSheetByName(bulan);
    const dibayar = {};
    if (sh) {
      const last = barisTerakhir_(sh, M.C_RUMAH);
      if (last >= M.FIRST) {
        sh.getRange(M.FIRST, 1, last - M.FIRST + 1, M.C_NOM).getValues().forEach(r => {
          if (!String(r[M.C_RUMAH - 1]).trim()) return;
          const b = ambil(r[M.C_RUMAH - 1], r[M.C_NAMA - 1]);
          dibayar[rumahKey_(b.rumah)] = Number(r[M.C_NOM - 1]) > 0;
        });
      }
    }
    adaData.push(!!sh && lewat);
    Object.keys(baris).forEach(k => {
      const b = baris[k];
      if (dibayar[k]) b.s[m] = 'L';
      else if (dimukaUntuk_(b.rumah, bulan)) b.s[m] = 'M';
      else if (sh && lewat) b.s[m] = 'B';
    });
  }
  const rumah = Object.keys(baris).map(k => baris[k]).sort((a, b) => bandingRumah_(a.rumah, b.rumah));
  const hasil = {
    nama: String(setting_('Nama Perumahan', '')), tahun: tahun, daftarTahun: daftarTahun, tampilNama: tampilNama,
    bulanIni: ini.y === tahun ? ini.m : -1, adaData: adaData, rumah: rumah,
    lunasPerBulan: adaData.map((x, m) => rumah.filter(r => r.s[m] === 'L' || r.s[m] === 'M').length),
    diperbarui: fmtTgl_(new Date(), 'dd/MM/yyyy HH:mm'),
  };
  try { cache.put(ck, JSON.stringify(hasil), 120); } catch (e) { /* data terlalu besar untuk cache */ }
  return hasil;
}
