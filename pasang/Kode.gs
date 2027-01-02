/**
 * KODE LENGKAP APLIKASI IURAN – gabungan semua file src/*.gs
 * Salin SELURUH isi file ini ke file Kode.gs / Code.gs di Apps Script.
 * (Dibuat otomatis dari folder src/ oleh pasang/buat.sh, jangan diedit di sini.)
 */

/* ======================= Api.gs ======================= */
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

/* ======================= Bulan.gs ======================= */
/**
 * ============================================================
 *  SHEET BULANAN – satu tab per bulan, misal "desember 2026"
 *
 *   A1  Judul
 *   A3  Dana Awal          B3 = Sisa Dana bulan lalu (rumus) / Saldo Awal
 *   A4  Total Pemasukan    B4 = SUM(Nominal)
 *   A5  Total Pengeluaran  B5 = SUM(Pengeluaran)
 *   A6  Sisa Dana          B6 = B3 + B4 - B5
 *   A7  Rumah Sudah Bayar
 *
 *   Baris 9 = header.
 *   A..J  PEMASUKAN : No | Nama | No Rumah | WhatsApp | PJ Security |
 *                     Tgl Bayar | Nominal | Metode | Bukti | Akumulasi
 *   L..P  PENGELUARAN: No | Tanggal | Keterangan | Nominal | Bukti
 * ============================================================
 */

function namaBulan_(d) {
  d = d || new Date();
  return APP.BULAN[Number(fmtTgl_(d, 'M')) - 1] + ' ' + fmtTgl_(d, 'yyyy');
}

/**
 * Isi sel "bulan" -> teks "desember 2026". Google Sheets kadang mengubah teks bulan menjadi
 * tanggal 1 bulan itu; karena zona waktu spreadsheet bisa berbeda, tanggalnya bisa terbaca
 * 30 Nov 23:00. Digeser 3 hari agar selalu jatuh di bulan yang benar.
 */
function bulanSel_(v) {
  if (v instanceof Date) return namaBulan_(new Date(v.getTime() + 3 * 86400000));
  return String(v == null ? '' : v).toLowerCase().trim();
}

function parseBulan_(nama) {
  const p = String(nama || '').trim().toLowerCase().split(/\s+/);
  const m = APP.BULAN.indexOf(p[0]);
  const y = parseInt(p[1], 10);
  if (m < 0 || !y || p.length !== 2) return null;
  return { m: m, y: y };
}

function geserBulan_(nama, delta) {
  const b = parseBulan_(nama);
  const idx = b.y * 12 + b.m + delta;
  return APP.BULAN[((idx % 12) + 12) % 12] + ' ' + Math.floor(idx / 12);
}

function daftarSheetBulan_() {
  return getSS_().getSheets().map(s => s.getName()).filter(n => parseBulan_(n))
    .sort((a, b) => { const x = parseBulan_(a), y = parseBulan_(b); return (x.y * 12 + x.m) - (y.y * 12 + y.m); });
}

/** Baris terakhir yang berisi pada kolom tertentu (mulai baris data) */
function barisTerakhir_(sh, col) {
  const M = APP.M;
  const last = sh.getLastRow();
  if (last < M.FIRST) return M.FIRST - 1;
  const vals = sh.getRange(M.FIRST, col, last - M.FIRST + 1, 1).getValues();
  for (let i = vals.length - 1; i >= 0; i--) if (String(vals[i][0]).trim() !== '') return M.FIRST + i;
  return M.FIRST - 1;
}

function barisRumah_(sh, rumah) {
  const M = APP.M, k = rumahKey_(rumah);
  const last = barisTerakhir_(sh, M.C_RUMAH);
  if (last < M.FIRST) return 0;
  const vals = sh.getRange(M.FIRST, M.C_RUMAH, last - M.FIRST + 1, 1).getValues();
  for (let i = 0; i < vals.length; i++) if (rumahKey_(vals[i][0]) === k) return M.FIRST + i;
  return 0;
}

/** Buat sheet bulan jika belum ada (otomatis isi semua warga aktif, urut blok) */
function pastikanSheetBulan_(nama) {
  const ss = getSS_();
  let sh = ss.getSheetByName(nama);
  if (sh) return sh;
  if (!parseBulan_(nama)) throw new Error('Nama bulan tidak valid: ' + nama);

  const M = APP.M;
  sh = ss.insertSheet(nama);
  const prev = geserBulan_(nama, -1);
  const adaPrev = !!ss.getSheetByName(prev);

  sh.getRange('A1').setValue('LAPORAN IURAN ' + String(setting_('Nama Perumahan', '')).toUpperCase() +
    ' – ' + nama.toUpperCase()).setFontSize(14).setFontWeight('bold');
  sh.getRange('A3:A7').setValues([['Dana Awal'], ['Total Pemasukan'], ['Total Pengeluaran'], ['Sisa Dana'], ['Rumah Sudah Bayar']])
    .setFontWeight('bold');
  if (adaPrev) sh.getRange('B3').setFormula("='" + prev + "'!B6");
  else sh.getRange('B3').setValue(Number(setting_('Saldo Awal', 0)) || 0);
  sh.getRange('B4').setFormula('=SUM(G' + M.FIRST + ':G)');
  sh.getRange('B5').setFormula('=SUM(O' + M.FIRST + ':O)');
  sh.getRange('B6').setFormula('=B3+B4-B5');
  sh.getRange('B7').setFormula('=COUNT(G' + M.FIRST + ':G)&" dari "&COUNTA(C' + M.FIRST + ':C)&" rumah"');
  sh.getRange('B3:B6').setNumberFormat('"Rp"#,##0');
  sh.getRange('B6').setFontWeight('bold').setBackground('#e6f4ea');
  sh.getRange('C3').setValue(adaPrev ? '← otomatis dari sisa dana "' + prev + '"' : '← dari Pengaturan › Saldo Awal')
    .setFontColor('#888888').setFontStyle('italic');

  sh.getRange(M.HDR - 1, 1).setValue('PEMASUKAN (urut blok rumah)').setFontWeight('bold');
  sh.getRange(M.HDR - 1, M.E_NO).setValue('PENGELUARAN').setFontWeight('bold');
  sh.getRange(M.HDR, 1, 1, 10).setValues([['No', 'Nama Warga', 'No Rumah', 'WhatsApp', 'PJ Security',
    'Tgl Bayar', 'Nominal', 'Metode', 'Bukti', 'Akumulasi']]).setBackground('#1a73e8');
  sh.getRange(M.HDR, M.E_NO, 1, 5).setValues([['No', 'Tanggal', 'Keterangan Pengeluaran', 'Nominal', 'Bukti']])
    .setBackground('#d93025');
  sh.getRangeList(['A' + M.HDR + ':J' + M.HDR, 'L' + M.HDR + ':P' + M.HDR])
    .setFontColor('#ffffff').setFontWeight('bold');

  // Format kolom (1000 baris cukup untuk perumahan)
  const n = 1000;
  sh.getRange(M.FIRST, M.C_RUMAH, n, 2).setNumberFormat('@');
  sh.getRange(M.FIRST, M.C_TGL, n, 1).setNumberFormat('dd/MM/yyyy');
  sh.getRange(M.FIRST, M.C_NOM, n, 1).setNumberFormat('"Rp"#,##0');
  sh.getRange(M.FIRST, M.C_AKUM, n, 1).setNumberFormat('"Rp"#,##0');
  sh.getRange(M.FIRST, M.E_TGL, n, 1).setNumberFormat('dd/MM/yyyy');
  sh.getRange(M.FIRST, M.E_NOM, n, 1).setNumberFormat('"Rp"#,##0');

  const warga = daftarWarga_().filter(w => w.aktif);
  if (warga.length) {
    sh.getRange(M.FIRST, 1, warga.length, 5).setValues(warga.map((w, i) => [i + 1, w.nama, w.rumah, w.wa, w.pj]));
  }
  tulisAkumulasi_(sh);
  tandaiDimuka_(nama);

  sh.setFrozenRows(M.HDR);
  sh.setColumnWidth(2, 170); sh.setColumnWidth(4, 120); sh.setColumnWidth(5, 120);
  sh.setColumnWidth(11, 30); sh.setColumnWidth(M.E_KET, 240);

  pastikanFolderBulan_(nama);
  SpreadsheetApp.flush();
  return sh;
}

function tulisAkumulasi_(sh) {
  const M = APP.M;
  const last = barisTerakhir_(sh, M.C_RUMAH);
  if (last < M.FIRST) return;
  // Ditulis sebagai angka, bukan rumus: rumus dengan koma gagal (#ERROR!) di spreadsheet berbahasa Indonesia
  const nom = sh.getRange(M.FIRST, M.C_NOM, last - M.FIRST + 1, 1).getValues();
  let jumlah = 0;
  const v = nom.map(r => { const n = Number(r[0]) || 0; jumlah += n; return [n ? jumlah : '']; });
  sh.getRange(M.FIRST, M.C_AKUM, v.length, 1).setValues(v);
}

/** Urutkan ulang tabel pemasukan berdasarkan blok/no rumah (urutan alami) */
function urutkanPemasukan_(sh) {
  const M = APP.M;
  const last = barisTerakhir_(sh, M.C_RUMAH);
  const n = last - M.FIRST + 1;
  if (n < 1) return;
  const vals = sh.getRange(M.FIRST, 1, n, 8).getValues();
  const rich = sh.getRange(M.FIRST, M.C_LINK, n, 1).getRichTextValues();
  const rows = vals.map((v, i) => ({ v: v, r: rich[i][0] }))
    .sort((a, b) => bandingRumah_(a.v[2], b.v[2]));
  rows.forEach((x, i) => { x.v[0] = i + 1; });
  sh.getRange(M.FIRST, 1, n, 8).setValues(rows.map(x => x.v));
  sh.getRange(M.FIRST, M.C_LINK, n, 1).setRichTextValues(rows.map(x => [x.r]));
  tulisAkumulasi_(sh);
}

function sisipkanRumah_(sh, w) {
  const M = APP.M;
  const row = barisTerakhir_(sh, M.C_RUMAH) + 1;
  sh.getRange(row, 1, 1, 5).setValues([[0, w.nama, w.rumah, w.wa, w.pj]]);
  urutkanPemasukan_(sh);
  return barisRumah_(sh, w.rumah);
}

/** Tambahkan warga baru & perbarui nama/WA/PJ dari sheet Warga, lalu urutkan */
function sinkronWarga_(nama) {
  const sh = pastikanSheetBulan_(nama);
  const M = APP.M;
  const warga = daftarWarga_();
  const last = barisTerakhir_(sh, M.C_RUMAH);
  const ada = {};
  if (last >= M.FIRST) {
    const rng = sh.getRange(M.FIRST, 2, last - M.FIRST + 1, 4);
    const vals = rng.getValues();
    vals.forEach(r => {
      const w = warga.find(x => x.key === rumahKey_(r[1]));
      ada[rumahKey_(r[1])] = true;
      if (w) { r[0] = w.nama; r[1] = w.rumah; r[2] = w.wa; r[3] = w.pj; }
    });
    rng.setValues(vals);
  }
  let tambah = 0;
  warga.filter(w => w.aktif && !ada[w.key]).forEach(w => {
    const row = barisTerakhir_(sh, M.C_RUMAH) + 1;
    sh.getRange(row, 1, 1, 5).setValues([[0, w.nama, w.rumah, w.wa, w.pj]]);
    tambah++;
  });
  urutkanPemasukan_(sh);
  tandaiDimuka_(nama);
  SpreadsheetApp.flush();
  return tambah;
}

/* ---------------- Link bukti (rich text, bisa lebih dari satu) ---------------- */

function ambilLinks_(range) {
  const rt = range.getRichTextValue();
  if (!rt) return [];
  const urls = rt.getRuns().map(r => r.getLinkUrl()).filter(Boolean);
  const txt = rt.getText().trim();
  if (!urls.length && /^https?:\/\//.test(txt)) urls.push(txt);
  return urls.filter((u, i) => urls.indexOf(u) === i);
}

function setLinks_(range, urls) {
  urls = urls.filter(Boolean).filter((u, i, a) => a.indexOf(u) === i);
  if (!urls.length) { range.clearContent(); return; }
  const labels = urls.map((u, i) => urls.length === 1 ? 'Lihat bukti' : 'Bukti ' + (i + 1));
  const b = SpreadsheetApp.newRichTextValue().setText(labels.join(', '));
  let pos = 0;
  labels.forEach((l, i) => { b.setLinkUrl(pos, pos + l.length, urls[i]); pos += l.length + 2; });
  range.setRichTextValue(b.build());
}

/* ---------------- Pencatatan ---------------- */

/**
 * Catat pemasukan ke baris rumah. Jika rumah sudah bayar di bulan ini,
 * nominal dijumlahkan & link bukti ditambahkan (mis. bayar dicicil).
 */
function catatPemasukan_(bulan, d) {
  const M = APP.M;
  const sh = pastikanSheetBulan_(bulan);
  let row = barisRumah_(sh, d.rumah);
  if (!row) {
    const w = cariWarga_(d.rumah) || { nama: d.nama || '', rumah: d.rumah, wa: '', pj: '' };
    row = sisipkanRumah_(sh, w);
  }
  const cur = sh.getRange(row, M.C_TGL, 1, 3).getValues()[0];
  const nominal = (Number(cur[1]) || 0) + Number(d.nominal || 0);
  let metode = String(cur[2] || '').trim();
  if (/^LUNAS DI MUKA/.test(metode)) metode = '';
  if (!metode) metode = d.metode;
  else if (metode.indexOf(d.metode) < 0) metode += ' + ' + d.metode;
  sh.getRange(row, M.C_TGL, 1, 3).setValues([[d.tanggal, nominal, metode]]);
  const cell = sh.getRange(row, M.C_LINK);
  setLinks_(cell, ambilLinks_(cell).concat(pecahId_(d.link)));
  SpreadsheetApp.flush();
  return { row: row, total: nominal };
}

function catatPengeluaran_(bulan, d) {
  const M = APP.M;
  const sh = pastikanSheetBulan_(bulan);
  const row = barisTerakhir_(sh, M.E_KET) + 1;
  sh.getRange(row, M.E_NO, 1, 4).setValues([[row - M.FIRST + 1, d.tanggal, d.keterangan, Number(d.nominal)]]);
  setLinks_(sh.getRange(row, M.E_LINK), pecahId_(d.link));
  SpreadsheetApp.flush();
  return { row: row };
}

/* ---------------- Ringkasan ---------------- */

function ringkasanBulan_(nama) {
  const M = APP.M;
  const sh = getSS_().getSheetByName(nama);
  if (!sh) return null;
  SpreadsheetApp.flush();
  const top = sh.getRange('B3:B6').getValues().map(r => Number(r[0]) || 0);
  const last = barisTerakhir_(sh, M.C_RUMAH);
  const rows = last >= M.FIRST ? sh.getRange(M.FIRST, 1, last - M.FIRST + 1, 8).getValues() : [];
  const sudah = [], belum = [], dimuka = [];
  const iuran = {};
  daftarWarga_().forEach(w => { iuran[w.key] = w.nominal; });
  rows.forEach(r => {
    const o = {
      nama: String(r[1]), rumah: String(r[2]), wa: normWA_(r[3]), pj: String(r[4]),
      tgl: fmtTgl_(r[5]), nominal: Number(r[6]) || 0, metode: String(r[7]),
    };
    if (o.nominal > 0) { o.selisih = selisihBayar_(iuran[rumahKey_(o.rumah)], o.rumah, nama, o.nominal).selisih; sudah.push(o); }
    else { const d = dimukaUntuk_(o.rumah, nama); if (d) { o.sampai = d.sampaiTeks; dimuka.push(o); } else belum.push(o); }
  });
  const lastE = barisTerakhir_(sh, M.E_KET);
  const keluar = lastE >= M.FIRST
    ? sh.getRange(M.FIRST, M.E_TGL, lastE - M.FIRST + 1, 3).getValues()
        .map(r => ({ tgl: fmtTgl_(r[0]), ket: String(r[1]), nominal: Number(r[2]) || 0 }))
    : [];
  return {
    bulan: nama, danaAwal: top[0], pemasukan: top[1], pengeluaran: top[2], sisa: top[3],
    jumlahRumah: rows.length, sudah: sudah, belum: belum, dimuka: dimuka, keluar: keluar,
    url: getSS_().getUrl() + '#gid=' + sh.getSheetId(),
  };
}

/** Ringkasan; sheet dibuat dulu bila belum ada */
function ringkasanPasti_(nama) {
  pastikanSheetBulan_(nama);
  return ringkasanBulan_(nama);
}

function teksRingkasan_(r) {
  const nama = setting_('Nama Perumahan', '');
  let t = '📊 *Laporan Kas ' + nama + '*\n*' + r.bulan.toUpperCase() + '*\n\n' +
    'Dana awal      : ' + rupiah_(r.danaAwal) + '\n' +
    'Pemasukan      : ' + rupiah_(r.pemasukan) + ' (' + r.sudah.length + '/' + r.jumlahRumah + ' rumah' +
      (r.dimuka.length ? ', ' + r.dimuka.length + ' lunas di muka' : '') + ')\n' +
    'Pengeluaran    : ' + rupiah_(r.pengeluaran) + '\n';
  // Gabungkan baris sejenis, mis. semua "Gaji security Pak Budi (...)" menjadi satu baris
  const grup = {};
  r.keluar.forEach(k => { const g = k.ket.split(' (')[0]; grup[g] = (grup[g] || 0) + k.nominal; });
  Object.keys(grup).forEach(g => { t += '   • ' + g + ' ' + rupiah_(grup[g]) + '\n'; });
  t += '*Sisa dana      : ' + rupiah_(r.sisa) + '*\n';
  if (r.belum.length) t += '\nBelum bayar (' + r.belum.length + '): ' + r.belum.map(b => b.rumah).join(', ');
  return t;
}

/* ======================= Config.gs ======================= */
/**
 * ============================================================
 *  KONFIGURASI & UTILITAS UMUM
 * ============================================================
 */

const APP = {
  TZ: 'Asia/Makassar',
  SH: {
    PENGATURAN: 'Pengaturan',
    WARGA: 'Warga',
    SECURITY: 'Security',
    RUTIN: 'Pengeluaran Rutin',
    ANTRIAN: 'Antrian Verifikasi',
    LOG: 'Log',
    GAJI: 'Gaji Security',
    DIMUKA: 'Bayar di Muka',
    SAMPAH: 'Petugas Sampah',
  },
  BULAN: ['januari', 'februari', 'maret', 'april', 'mei', 'juni', 'juli',
          'agustus', 'september', 'oktober', 'november', 'desember'],
  STATUS: { MENUNGGU: 'MENUNGGU', OK: 'TERVERIFIKASI', TOLAK: 'DITOLAK', BATAL: 'DIBATALKAN' },
  // Tata letak sheet bulanan (misal "desember 2026")
  M: {
    HDR: 9,      // baris judul tabel
    FIRST: 10,   // baris data pertama
    // Tabel PEMASUKAN (kolom A..J)
    C_NO: 1, C_NAMA: 2, C_RUMAH: 3, C_WA: 4, C_PJ: 5,
    C_TGL: 6, C_NOM: 7, C_METODE: 8, C_LINK: 9, C_AKUM: 10,
    // Tabel PENGELUARAN (kolom L..P)
    E_NO: 12, E_TGL: 13, E_KET: 14, E_NOM: 15, E_LINK: 16,
  },
};

/** Isi awal sheet "Pengaturan": [nama, nilai, keterangan] */
const SETTING_DEFAULTS = [
  ['Nama Perumahan', 'Perumahan Contoh', 'Dipakai di pesan WA & laporan'],
  ['Nominal Iuran Default', 150000, 'Dipakai jika kolom "Nominal Iuran" di sheet Warga kosong'],
  ['Saldo Awal', 0, 'Dana awal untuk bulan PERTAMA saja. Bulan berikutnya otomatis = sisa dana bulan lalu'],
  ['No WA Bendahara', '6281234567890', 'Format 62xxx. Dipakai untuk peran bendahara (gateway WA, opsional)'],
  ['Nama Bendahara', 'Bendahara', 'Dipakai sebagai tanda tangan pesan'],
  ['ID Grup Laporan', '', 'Khusus gateway WA (opsional): ID grup bendahara + security'],
  ['ID Grup Warga', '', 'Khusus gateway WA (opsional): ID grup warga'],
  ['Info Rekening', 'BCA 1234567890 a.n. Bendahara RT', 'Ditampilkan di pesan pengingat'],
  ['Tanggal Pengingat', '1,3,5', 'Tanggal pengingat ke warga yang BELUM bayar (email tugas ke bendahara, atau WA otomatis jika gateway aktif)'],
  ['Tanggal Gajian Security', 6, 'Tanggal pelunasan gaji security. Sampai tanggal ini security boleh menahan iuran tunai sebagai pengambilan awal gaji; sesudahnya wajib diserahkan'],
  ['Jam Otomasi', 8, 'Jam (0-23) proses otomatis harian. Setelah diubah: menu Iuran › Pasang ulang trigger'],
  ['Kirim Konfirmasi ke Warga', 'YA', 'YA/TIDAK – kirim ucapan terima kasih ke warga setelah diverifikasi'],
  ['Email Bendahara', '', 'Penerima notifikasi email. Kosong = email pemilik spreadsheet. Pisahkan dengan koma'],
  ['Notifikasi Bendahara Instan', 'YA', 'YA/TIDAK – kabari bendahara (email, dan WA jika gateway aktif) setiap ada laporan baru'],
  ['Kode Lapor', '', 'Opsional. Jika diisi, formulir lapor meminta kode ini (tulis di deskripsi grup) untuk mencegah laporan iseng'],
  ['Kirim Laporan ke Grup Warga', 'YA', 'YA/TIDAK – laporan kas bulanan juga dikirim ke grup warga'],
  ['Bagikan Link Bukti', 'TIDAK', 'YA = siapa pun yang punya link bisa melihat foto bukti'],
  ['Halaman Kas Warga', 'YA', 'YA = semua warga bisa melihat laporan kas & foto bukti di aplikasi (nomor WA tidak pernah ditampilkan)'],
  ['Tampilkan Nama Warga', 'TIDAK', 'YA = halaman Kas Warga menampilkan nama warga, TIDAK = hanya nomor rumah'],
  ['URL Aplikasi Warga', '', 'Alamat aplikasi di GitHub Pages, mis. https://akun.github.io/iuran-perumahan/ (kosong = pakai URL Apps Script)'],
  ['Mode Debug', 'TIDAK', 'YA = catat isi mentah webhook ke sheet Log (untuk pengecekan awal)'],
  ['Perbarui Otomatis', 'YA', 'YA = setiap pagi aplikasi otomatis memakai kode terbaru dari GitHub (URL tetap sama)'],
];

/* ---------------- Akses spreadsheet & pengaturan ---------------- */

function getSS_() {
  const id = prop_('SPREADSHEET_ID');
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
}

let _settingCache = null;
function setting_(key, def) {
  if (!_settingCache) {
    _settingCache = {};
    const sh = getSS_().getSheetByName(APP.SH.PENGATURAN);
    if (sh && sh.getLastRow() > 1) {
      sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(r => {
        if (r[0]) _settingCache[String(r[0]).trim()] = r[1];
      });
    }
  }
  const v = _settingCache[key];
  return (v === '' || v === undefined || v === null) ? def : v;
}

function prop_(k) { return PropertiesService.getScriptProperties().getProperty(k) || ''; }
function setProp_(k, v) { PropertiesService.getScriptProperties().setProperty(k, String(v)); }

/** Gateway WA (Fonnte) aktif jika token diisi. Tanpa gateway: mode formulir + tombol WA manual. */
function waAktif_() { return !!prop_('FONNTE_TOKEN'); }

/**
 * URL web app. ScriptApp.getService().getUrl() TIDAK dapat diandalkan bila dipanggil dari menu
 * spreadsheet (bisa memberi alamat deployment lain), jadi urutannya:
 * 1) URL yang diisi lewat menu "Isi URL aplikasi", atau yang tercatat saat halaman web dibuka;
 * 2) getService().getUrl() sebagai cadangan.
 */
function urlApp_() {
  const simpan = prop_('WEBAPP_URL');
  if (simpan) return simpan;
  let u = '';
  try { u = ScriptApp.getService().getUrl() || ''; } catch (e) { /* belum deploy */ }
  return u;
}

function urlValid_(u) { return /^https:\/\/script\.google\.com\/(a\/[^/]+\/)?macros\/s\/[\w-]+\/exec$/.test(String(u || '').trim()); }
function urlPwa_() {
  const u = String(setting_('URL Aplikasi Warga', '')).trim();
  return /^https:\/\/\S+$/.test(u) ? u.replace(/\/?$/, '/') : '';
}
function urlFormulir_() { return urlPwa_() || urlApp_(); }
function urlDashboard_() {
  const p = urlPwa_();
  if (p) return p + 'admin.html#key=' + prop_('ADMIN_KEY');
  const u = urlApp_(); return u ? u + '?key=' + prop_('ADMIN_KEY') : '';
}

/* ---------------- Format & normalisasi ---------------- */

function rupiah_(n) {
  const v = Math.round(Number(n) || 0);
  return (v < 0 ? '-Rp' : 'Rp') + Math.abs(v).toString().replace(/\B(?=(\d{3})+(?!\d))/g, '.');
}

/** Zona waktu mengikuti spreadsheet (perumahan di Makassar = WITA), bawaan APP.TZ */
let _tz = '';
function tz_() {
  if (!_tz) { try { _tz = getSS_().getSpreadsheetTimeZone() || APP.TZ; } catch (e) { _tz = APP.TZ; } }
  return _tz;
}
function fmtTgl_(d, f) {
  if (!(d instanceof Date)) return String(d || '');
  return Utilities.formatDate(d, tz_(), f || 'dd/MM/yyyy');
}

/** Ubah nomor WA ke format 62xxxxxxxx */
function normWA_(s) {
  let d = String(s || '').split('@')[0].replace(/\D/g, '');
  if (d.startsWith('0')) d = '62' + d.slice(1);
  else if (d.startsWith('8')) d = '62' + d;
  return d;
}

function yes_(v) { return /^(ya|y|yes|true|1)$/i.test(String(v).trim()); }

/** Kunci pembanding nomor rumah: "A1-05", "a1 5", "A1/05" -> "A|1|5" */
function rumahKey_(s) {
  const runs = String(s || '').toUpperCase().match(/[A-Z]+|\d+/g) || [];
  return runs.map(r => /^\d+$/.test(r) ? String(parseInt(r, 10)) : r).join('|');
}

/** Urutan alami nomor rumah: A1-2 < A1-10 < A2-1 < B1-1 */
function bandingRumah_(a, b) {
  const pa = String(a || '').toUpperCase().match(/[A-Z]+|\d+/g) || [];
  const pb = String(b || '').toUpperCase().match(/[A-Z]+|\d+/g) || [];
  for (let i = 0; i < Math.max(pa.length, pb.length); i++) {
    const x = pa[i], y = pb[i];
    if (x === undefined) return -1;
    if (y === undefined) return 1;
    const nx = /^\d+$/.test(x), ny = /^\d+$/.test(y);
    if (nx && ny) { const d = parseInt(x, 10) - parseInt(y, 10); if (d) return d; }
    else if (x !== y) return x < y ? -1 : 1;
  }
  return 0;
}

/** "150000", "150.000", "Rp150.000", "150rb", "150k", "1,5jt" -> angka */
function parseNominal_(s) {
  const t = String(s || '').toLowerCase().replace(/^rp\.?\s*/, '').trim();
  const m = t.match(/^(\d+(?:[.,]\d+)*)(rb|ribu|k|jt|juta)?$/);
  if (!m) return 0;
  if (m[2]) {
    // "1,5jt" / "1.5jt" = 1,5 juta ; "1.500rb" = 1.500 ribu
    const num = /^\d+([.,]\d{1,2})?$/.test(m[1])
      ? parseFloat(m[1].replace(',', '.'))
      : parseInt(m[1].replace(/[.,]/g, ''), 10);
    return Math.round(num * (m[2] === 'jt' || m[2] === 'juta' ? 1e6 : 1e3));
  }
  return parseInt(m[1].replace(/[.,]/g, ''), 10) || 0;
}

/* ---------------- Log ---------------- */

function catatLog_(level, pesan, detail) {
  try {
    const sh = getSS_().getSheetByName(APP.SH.LOG);
    if (!sh) { console.log(level, pesan, detail); return; }
    sh.appendRow([new Date(), level, String(pesan).slice(0, 500), String(detail || '').slice(0, 5000)]);
    if (sh.getLastRow() > 3000) sh.deleteRows(2, 500);
  } catch (e) {
    console.log('catatLog gagal', e, level, pesan);
  }
}

/* ---------------- Data master ---------------- */

function daftarWarga_() {
  const sh = getSS_().getSheetByName(APP.SH.WARGA);
  if (!sh || sh.getLastRow() < 2) return [];
  const def = Number(setting_('Nominal Iuran Default', 0));
  return sh.getRange(2, 1, sh.getLastRow() - 1, 7).getValues()
    .filter(r => String(r[1]).trim())
    .map(r => ({
      nama: String(r[0]).trim(),
      rumah: String(r[1]).trim(),
      wa: normWA_(r[2]),
      pj: String(r[3]).trim(),
      nominal: Number(r[4]) || def,
      aktif: String(r[5] || 'AKTIF').trim().toUpperCase() !== 'NONAKTIF',
      key: rumahKey_(r[1]),
    }))
    .sort((a, b) => bandingRumah_(a.rumah, b.rumah));
}

function cariWarga_(rumah) {
  const k = rumahKey_(rumah);
  return daftarWarga_().find(w => w.key === k) || null;
}

function daftarSecurity_() {
  const sh = getSS_().getSheetByName(APP.SH.SECURITY);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues()
    .filter(r => String(r[0]).trim())
    .map(r => ({ nama: String(r[0]).trim(), wa: normWA_(r[1]), gaji: Number(r[2]) || 0, jabatan: String(r[3] || '').trim() || 'Security' }));
}

function nomorBendahara_() {
  return String(setting_('No WA Bendahara', '')).split(/[,;\s]+/).map(normWA_).filter(Boolean);
}

/** BENDAHARA | SECURITY | WARGA | TAMU */
function peranDari_(wa) {
  wa = normWA_(wa);
  if (!wa) return 'TAMU';
  if (nomorBendahara_().indexOf(wa) >= 0) return 'BENDAHARA';
  if (daftarSecurity_().some(s => s.wa === wa)) return 'SECURITY';
  if (daftarWarga_().some(w => w.wa === wa)) return 'WARGA';
  return 'TAMU';
}

function namaDariWA_(wa, cadangan) {
  wa = normWA_(wa);
  const s = daftarSecurity_().find(x => x.wa === wa);
  if (s) return 'Security ' + s.nama;
  if (nomorBendahara_().indexOf(wa) >= 0) return String(setting_('Nama Bendahara', 'Bendahara'));
  const w = daftarWarga_().find(x => x.wa === wa);
  if (w) return w.nama;
  return cadangan || wa;
}

/* ======================= Dashboard.gs ======================= */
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
    rumah: daftarWarga_().map(w => ({ rumah: w.rumah, nama: w.nama, nominal: w.nominal, pj: w.pj })),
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
      const teks = teksPengingat_(w, bulan);
      return { rumah: b.rumah, nama: b.nama, pj: b.pj, wa: w.wa, teks: teks, url: w.wa ? linkWA_(w.wa, teks) : '' };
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
  const semua = semuaAntrian_();
  return semua.filter(a => a.status === APP.STATUS.MENUNGGU).slice(0, 40).map(a => ({
    dobel: cekDobel_(a, semua),
    id: a.id, waktu: fmtTgl_(a.waktu, 'dd/MM/yyyy HH:mm'), jenis: a.jenis, metode: a.metode,
    rumah: a.rumah, nominal: a.nominal, bulan: a.bulan, ket: a.ket, pengirim: a.pengirim,
    namaPengirim: a.namaPengirim, link: a.link, links: pecahId_(a.link), gambar: pecahId_(a.fileId).map(gambarDataUrl_),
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

/** 30 laporan terakhir yang sudah diverifikasi (untuk tombol Batalkan) */
function apiTerverifikasi(key) {
  cekKey_(key);
  return semuaAntrian_().filter(a => a.status === APP.STATUS.OK).slice(-30).reverse().map(a => ({
    id: a.id, jenis: a.jenis, rumah: a.rumah, ket: a.ket, nominal: a.nominal, bulan: a.bulan, metode: a.metode,
    waktu: fmtTgl_(a.waktuProses || a.waktu, 'dd/MM/yyyy HH:mm'), jumlahBulan: a.jumlahBulan, tunai: a.tunai,
  }));
}

function apiBatal(key, id, alasan) {
  cekKey_(key);
  const a = bacaAntrian_(id);
  const pesan = denganKunci_(() => batal_(id, alasan, 'Bendahara (dashboard)'));
  if (a) CacheService.getScriptCache().remove('kas_' + a.bulan.replace(/\s+/g, '_'));
  return { pesan: pesan };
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
    const simpan = simpanBanyak_(daftarFileMasuk_(f), id + ' ' + (jenis === 'MASUK' ? f.rumah : f.ket));
    const fileId = simpan.ids, link = simpan.links;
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

/* ---------------- Data warga (ubah nominal / PJ / status dari dashboard) ---------------- */

function apiWargaDaftar(key) {
  cekKey_(key);
  const sh = getSS_().getSheetByName(APP.SH.WARGA);
  const rows = sh && sh.getLastRow() >= 2 ? sh.getRange(2, 1, sh.getLastRow() - 1, 7).getValues() : [];
  const def = Number(setting_('Nominal Iuran Default', 0));
  return {
    iuranDefault: def,
    pj: daftarSecurity_().map(s => s.nama).concat(['Bendahara']),
    warga: rows.filter(r => String(r[1]).trim()).map(r => ({
      nama: String(r[0]), rumah: String(r[1]).trim(), wa: String(r[2]), pj: String(r[3]),
      nominal: r[4] === '' ? '' : Number(r[4]), status: String(r[5] || 'AKTIF').toUpperCase() === 'NONAKTIF' ? 'NONAKTIF' : 'AKTIF',
      catatan: String(r[6] || ''),
    })).sort((a, b) => bandingRumah_(a.rumah, b.rumah)),
  };
}

/** d = { nominal, pj, status, wa, catatan } untuk rumah tertentu */
function apiWargaSimpan(key, rumah, d) {
  cekKey_(key);
  d = d || {};
  const nominal = Math.round(Number(d.nominal));
  if (!(nominal >= 0 && nominal <= 100000000)) throw new Error('Nominal iuran tidak valid.');
  const status = String(d.status).toUpperCase() === 'NONAKTIF' ? 'NONAKTIF' : 'AKTIF';
  if (status === 'AKTIF' && !(nominal >= 1000)) throw new Error('Rumah aktif harus punya nominal iuran (minimal Rp1.000). Untuk rumah yang tidak ditagih, pilih status NONAKTIF.');
  const wa = d.wa ? normWA_(d.wa) : '';
  if (wa && !/^62\d{8,13}$/.test(wa)) throw new Error('Nomor WhatsApp tidak valid.');
  return denganKunci_(() => {
    const sh = getSS_().getSheetByName(APP.SH.WARGA);
    const k = rumahKey_(rumah);
    const vals = sh.getRange(2, 2, sh.getLastRow() - 1, 1).getValues();
    const i = vals.findIndex(r => rumahKey_(r[0]) === k);
    if (i < 0) throw new Error('Rumah tidak ditemukan.');
    const row = i + 2;
    sh.getRange(row, 3, 1, 5).setValues([[wa ? "'" + wa : '', String(d.pj || '').trim(), nominal || '', status, String(d.catatan || '').slice(0, 300)]]);
    catatLog_('INFO', 'Ubah data warga', rumah + ': ' + rupiah_(nominal) + ', PJ ' + (d.pj || '-') + ', ' + status);
    sinkronWarga_(namaBulan_()); // rumah yang baru diaktifkan langsung masuk sheet bulan ini
    CacheService.getScriptCache().remove('kas_' + namaBulan_().replace(/\s+/g, '_'));
    return { ok: true };
  });
}

/* ======================= Dimuka.gs ======================= */
/**
 * ============================================================
 *  BAYAR DI MUKA (beberapa bulan sekaligus)
 *  Sheet "Bayar di Muka": satu baris per periode yang sudah lunas
 *  tanpa pembayaran di bulan itu sendiri. Uangnya tercatat di bulan
 *  saat dibayar; bulan-bulan berikutnya tampil "Lunas (di muka)".
 *  Contoh: A1 bayar Rp720.000 di Januari untuk 12 bulan ->
 *          baris: A1 | februari 2026 | desember 2026
 * ============================================================
 */

const KOL_DIMUKA = ['No Rumah', 'Dari Bulan', 'Sampai Bulan', 'Nominal', 'Tanggal Bayar', 'Catatan', 'Ref'];
let _dimukaCache = null;

function shDimuka_() {
  const ss = getSS_();
  let sh = ss.getSheetByName(APP.SH.DIMUKA);
  if (!sh) {
    sh = ss.insertSheet(APP.SH.DIMUKA);
    sh.getRange(1, 1, 1, KOL_DIMUKA.length).setValues([KOL_DIMUKA])
      .setFontWeight('bold').setBackground('#1a73e8').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.getRange(2, 1, 1000, 3).setNumberFormat('@');
  }
  return sh;
}

// Terima teks "desember 2026" atau tanggal (jika Sheets mengubah teks menjadi tanggal)
function idxBulan_(b) {
  if (b instanceof Date) b = bulanSel_(b);
  const p = parseBulan_(String(b || '').toLowerCase().trim());
  return p ? p.y * 12 + p.m : null;
}
const teksIdx_ = i => APP.BULAN[i % 12] + ' ' + Math.floor(i / 12);

function daftarDimuka_() {
  if (_dimukaCache) return _dimukaCache;
  const sh = getSS_().getSheetByName(APP.SH.DIMUKA);
  if (!sh || sh.getLastRow() < 2) return (_dimukaCache = []);
  _dimukaCache = sh.getRange(2, 1, sh.getLastRow() - 1, KOL_DIMUKA.length).getValues()
    .filter(r => String(r[0]).trim() && idxBulan_(r[1]) !== null && idxBulan_(r[2]) !== null)
    .map(r => ({ rumah: String(r[0]).trim(), key: rumahKey_(r[0]), dari: idxBulan_(r[1]), sampai: idxBulan_(r[2]),
      sampaiTeks: teksIdx_(idxBulan_(r[2])), nominal: Number(r[3]) || 0, ket: String(r[5] || '') }));
  return _dimukaCache;
}

/**
 * Selisih pembayaran terhadap iuran: iuran × jumlah bulan yang dibayar
 * (1 + bulan di muka yang dimulai tepat sesudah `bulan`). >0 lebih bayar, <0 kurang bayar.
 */
function selisihBayar_(iuran, rumah, bulan, nominal) {
  iuran = Number(iuran) || 0; nominal = Number(nominal) || 0;
  if (!iuran || !nominal) return { harus: 0, selisih: 0, bulan: 1 };
  const i = idxBulan_(bulan), k = rumahKey_(rumah);
  const d = i === null ? null : daftarDimuka_().find(x => x.key === k && x.dari === i + 1);
  const n = 1 + (d ? d.sampai - d.dari + 1 : 0);
  return { harus: iuran * n, selisih: nominal - iuran * n, bulan: n };
}

/** Periode bayar di muka yang mencakup rumah & bulan ini, atau null */
function dimukaUntuk_(rumah, bulan) {
  const k = rumahKey_(rumah), i = idxBulan_(bulan);
  if (i === null) return null;
  return daftarDimuka_().find(d => d.key === k && d.dari <= i && i <= d.sampai) || null;
}

/** Catat bulan-bulan sesudah `bulan` sebagai lunas di muka (jumlahBulan termasuk bulan itu sendiri) */
function catatDimuka_(rumah, bulan, jumlahBulan, nominal, tanggal, ref) {
  const n = Math.round(Number(jumlahBulan) || 1);
  if (n < 2) return '';
  const dari = geserBulan_(bulan, 1), sampai = geserBulan_(bulan, n - 1);
  shDimuka_().appendRow([txt_(rumah), txt_(dari), txt_(sampai), Number(nominal) || 0, tanggal || new Date(),
    'Dibayar ' + n + ' bulan sekaligus (' + bulan + ' s/d ' + sampai + ')', ref || '']);
  _dimukaCache = null;
  // Tandai sheet bulan yang sudah ada; sheet yang dibuat nanti ditandai saat dibuat
  for (let i = idxBulan_(dari); i <= idxBulan_(sampai); i++) tandaiDimuka_(teksIdx_(i));
  CacheService.getScriptCache().remove('kas_' + bulan.replace(/\s+/g, '_'));
  return sampai;
}

/**
 * Tulis "LUNAS DI MUKA s/d <bulan>" di kolom Metode sheet bulanan untuk rumah
 * yang belum ada pembayaran di bulan itu tetapi sudah dibayar di muka.
 * Kolom Nominal tetap kosong sehingga total pemasukan tidak berubah.
 */
function tandaiDimuka_(bulan) {
  const sh = getSS_().getSheetByName(bulan);
  if (!sh || idxBulan_(bulan) === null) return 0;
  const M = APP.M, last = barisTerakhir_(sh, M.C_RUMAH);
  if (last < M.FIRST) return 0;
  const n = last - M.FIRST + 1;
  const rumah = sh.getRange(M.FIRST, M.C_RUMAH, n, 1).getValues();
  const v = sh.getRange(M.FIRST, M.C_NOM, n, 2).getValues();
  let jumlah = 0, ubah = false;
  const out = v.map((r, i) => {
    let met = String(r[1] || '');
    if (!(Number(r[0]) > 0)) {
      const d = dimukaUntuk_(rumah[i][0], bulan);
      const tanda = d ? 'LUNAS DI MUKA s/d ' + d.sampaiTeks : '';
      if (d) jumlah++;
      if (met !== tanda && (tanda || /^LUNAS DI MUKA/.test(met))) { met = tanda; ubah = true; }
    }
    return [met];
  });
  if (ubah) sh.getRange(M.FIRST, M.C_METODE, n, 1).setValues(out);
  return jumlah;
}

/* ======================= Drive.gs ======================= */
/**
 * ============================================================
 *  GOOGLE DRIVE – penyimpanan foto bukti
 *  Struktur:
 *    Bukti Iuran - <Nama Perumahan>/
 *      _Menunggu Verifikasi/   (bukti yang belum dicek bendahara)
 *      _Ditolak/
 *      november 2026/
 *      desember 2026/          (bukti pemasukan + pengeluaran bulan tsb)
 * ============================================================
 */

function rootFolder_() {
  const id = prop_('DRIVE_ROOT_ID');
  if (id) {
    try { return DriveApp.getFolderById(id); } catch (e) { /* folder terhapus, buat ulang */ }
  }
  const f = DriveApp.createFolder('Bukti Iuran - ' + setting_('Nama Perumahan', 'Perumahan'));
  setProp_('DRIVE_ROOT_ID', f.getId());
  return f;
}

function subFolder_(parent, name) {
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

function pastikanFolderBulan_(namaBulanStr) {
  return subFolder_(rootFolder_(), namaBulanStr);
}

function ekstensi_(nama, contentType) {
  const m = String(nama || '').match(/\.[A-Za-z0-9]{2,5}$/);
  if (m) return m[0].toLowerCase();
  const ct = String(contentType || '');
  if (ct.indexOf('png') >= 0) return '.png';
  if (ct.indexOf('pdf') >= 0) return '.pdf';
  if (ct.indexOf('webp') >= 0) return '.webp';
  return '.jpg';
}

function bersihkanNamaFile_(s) { return String(s).replace(/[\\/:*?"<>|]+/g, '-').slice(0, 150); }

/** Simpan bukti baru ke folder "_Menunggu Verifikasi" */
function simpanBuktiSementara_(blob, namaTanpaEkstensi) {
  const file = subFolder_(rootFolder_(), '_Menunggu Verifikasi').createFile(blob);
  file.setName(bersihkanNamaFile_(namaTanpaEkstensi) + ekstensi_(blob.getName(), blob.getContentType()));
  return file;
}

/** Pindahkan bukti terverifikasi ke folder bulan, ganti nama, kembalikan URL */
function arsipkanBukti_(fileId, namaBulanStr, namaBaru) {
  const f = DriveApp.getFileById(fileId);
  f.moveTo(pastikanFolderBulan_(namaBulanStr));
  if (namaBaru) f.setName(bersihkanNamaFile_(namaBaru) + ekstensi_(f.getName(), f.getMimeType()));
  if (buktiTerbuka_()) {
    try { f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) { /* kebijakan domain */ }
  }
  return f.getUrl();
}

function pindahkanKeDitolak_(fileIds) {
  pecahId_(fileIds).forEach(id => {
    try { DriveApp.getFileById(id).moveTo(subFolder_(rootFolder_(), '_Ditolak')); } catch (e) { /* abaikan */ }
  });
}

/* ---------- Beberapa foto per laporan ----------
 * Di antrian: kolom File ID = "id1,id2", kolom Link Bukti = "url1 url2". */
const MAKS_FOTO = 5;
const pecahId_ = s => String(s || '').split(/[,\s]+/).filter(Boolean);

/** Ambil daftar file dari formulir: f.files (baru) dan/atau f.file (lama) */
function daftarFileMasuk_(f) {
  const l = (Array.isArray(f && f.files) ? f.files : []).concat(f && f.file ? [f.file] : []).filter(x => x && x.data);
  if (l.length > MAKS_FOTO) throw new Error('Maksimal ' + MAKS_FOTO + ' foto per laporan.');
  return l;
}

/** Simpan semua file ke "_Menunggu Verifikasi"; kembalikan {ids, links} gabungan ('' jika tidak ada) */
function simpanBanyak_(files, label) {
  const ids = [], links = [];
  files.forEach((x, i) => {
    const blob = Utilities.newBlob(Utilities.base64Decode(x.data), x.type || 'image/jpeg', String(x.name || 'bukti.jpg').slice(0, 80));
    const file = simpanBuktiSementara_(blob, label + (files.length > 1 ? ' (' + (i + 1) + ')' : ''));
    ids.push(file.getId()); links.push(file.getUrl());
  });
  return { ids: ids.join(','), links: links.join(' ') };
}

/** Pindahkan semua bukti ke folder bulan; kembalikan URL dipisah spasi */
function arsipkanSemua_(fileIds, namaBulanStr, namaBaru) {
  const l = pecahId_(fileIds);
  return l.map((id, i) => arsipkanBukti_(id, namaBulanStr, namaBaru + (l.length > 1 ? ' (' + (i + 1) + ')' : ''))).join(' ');
}

/** Gambar untuk pratinjau di dashboard (data URL). File besar -> thumbnail. */
function gambarDataUrl_(fileId) {
  if (!fileId) return '';
  try {
    const f = DriveApp.getFileById(fileId);
    let b;
    if (f.getSize() <= 1.5 * 1024 * 1024 && /^image\//.test(f.getMimeType())) b = f.getBlob();
    else b = f.getThumbnail();
    if (!b) return '';
    return 'data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(b.getBytes());
  } catch (e) {
    return '';
  }
}

/* ======================= Gaji.gs ======================= */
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
      tanggal: r[0], periode: bulanSel_(r[1]), security: String(r[2]), jenis: String(r[3]).toUpperCase(),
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

/* ======================= Lapor.gs ======================= */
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
  const files = daftarFileMasuk_(f);
  if (!files.length) throw new Error('Foto bukti wajib dilampirkan.');
  files.forEach(x => {
    const type = String(x.type || '');
    if (!/^image\//.test(type) && type !== 'application/pdf') throw new Error('Bukti harus berupa foto atau PDF.');
    if (String(x.data).length * 0.75 > BATAS_FILE_BYTES) throw new Error('Ukuran file terlalu besar (maks 8 MB per foto).');
  });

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
    const simpan = simpanBanyak_(files, id + ' ' + w.rumah + ' ' + metode + ' ' + nominal);
    tambahAntrian_({
      id: id, jenis: 'MASUK', metode: metode, rumah: w.rumah, nominal: nominal, bulan: bulan,
      ket: catatan, pengirim: wa, namaPengirim: namaPelapor, chatId: '',
      fileId: simpan.ids, link: simpan.links, pemegang: pemegang, tunai: tunai, jumlahBulan: jumlahBulan,
    });

    if (yes_(setting_('Notifikasi Bendahara Instan', 'YA'))) {
      const teks = '🔔 Laporan baru *' + id + '*\n' + w.rumah + ' – ' + w.nama + '\n' +
        rupiah_(nominal) + ' via ' + metode + ' (' + bulan + (jumlahBulan > 1 ? ' + ' + (jumlahBulan - 1) + ' bulan berikutnya' : '') + ')\nDilaporkan: ' + namaPelapor +
        (wa ? ' (' + wa + ')' : '') + (catatan ? '\nCatatan: ' + catatan : '') +
        '\nBukti: ' + pecahId_(simpan.links).join(' ') + '\n\nCek mutasi rekening/kas, lalu verifikasi di dashboard.';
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
    tagihan: tagihanRumah_(w, riwayatSemua_()),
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

/* ======================= Otomasi.gs ======================= */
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

/* ======================= PJ.gs ======================= */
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

/* ======================= Perbarui.gs ======================= */
/**
 * PEMBARUAN OTOMATIS DARI GITHUB
 * Mengambil pasang/Kode.gs, Lapor.html, Dashboard.html dan appsscript.json dari repository,
 * mengganti isi proyek Apps Script ini, membuat versi baru, lalu mengarahkan deployment
 * "Aplikasi web" ke versi itu (URL /exec tetap sama).
 * Syarat sekali saja: Apps Script API diaktifkan di https://script.google.com/home/usersettings
 * dan appsscript.json memuat izin script.projects & script.deployments.
 */
const SUMBER_KODE = 'https://raw.githubusercontent.com/latiefbugis-rgb/iuran-perumahan/main/pasang/';
const API_SKRIP = 'https://script.googleapis.com/v1/projects/';

function ambilBerkas_(nama) {
  const r = UrlFetchApp.fetch(SUMBER_KODE + nama + '?t=' + Date.now(), { muteHttpExceptions: true });
  if (r.getResponseCode() !== 200) throw new Error('Gagal mengambil ' + nama + ' dari GitHub (HTTP ' + r.getResponseCode() + ').');
  return r.getContentText();
}

function panggilApiSkrip_(metode, jalur, isi) {
  const r = UrlFetchApp.fetch(API_SKRIP + jalur, {
    method: metode, contentType: 'application/json', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
    payload: isi ? JSON.stringify(isi) : undefined,
  });
  const kode = r.getResponseCode(), teks = r.getContentText();
  if (kode >= 300) {
    if (/User has not enabled the Apps Script API/i.test(teks)) {
      throw new Error('Apps Script API belum aktif. Buka https://script.google.com/home/usersettings lalu aktifkan "Google Apps Script API", tunggu beberapa menit, kemudian coba lagi.');
    }
    if (/has not been used in project|SERVICE_DISABLED|is disabled/i.test(teks)) {
      throw new Error('Apps Script API belum aktif di proyek Google Cloud skrip ini (bukan di setelan akun). Detail: ' + teks.slice(0, 300));
    }
    if (kode === 403) throw new Error('Izin pembaruan belum diberikan. Pastikan appsscript.json sudah diganti, lalu jalankan menu ini sekali dan klik Izinkan.');
    throw new Error('Apps Script API ' + kode + ': ' + teks.slice(0, 300));
  }
  return teks ? JSON.parse(teks) : {};
}

/** paksa=true: tetap terbitkan versi baru walau kode di GitHub tidak berubah */
function perbaruiDariGitHub_(paksa) {
  const kode = ambilBerkas_('Kode.gs'), lapor = ambilBerkas_('Lapor.html'),
    dashboard = ambilBerkas_('Dashboard.html'), manifest = ambilBerkas_('appsscript.json');
  if (kode.indexOf('function jalankanHarian(') < 0 || kode.indexOf('function perbaruiDariGitHub_(') < 0) throw new Error('Kode.gs dari GitHub tidak lengkap, pembaruan dibatalkan.');
  JSON.parse(manifest); // pastikan valid
  const sidik = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, kode + lapor + dashboard + manifest)
    .map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('').slice(0, 16);
  if (!paksa && prop_('VERSI_KODE') === sidik) return { berubah: false, pesan: 'Aplikasi sudah versi terbaru.' };

  const id = ScriptApp.getScriptId();
  panggilApiSkrip_('put', id + '/content', { files: [
    { name: 'appsscript', type: 'JSON', source: manifest },
    { name: 'Kode', type: 'SERVER_JS', source: kode },
    { name: 'Lapor', type: 'HTML', source: lapor },
    { name: 'Dashboard', type: 'HTML', source: dashboard },
  ] });
  const waktu = fmtTgl_(new Date(), 'dd/MM/yyyy HH:mm');
  const versi = panggilApiSkrip_('post', id + '/versions', { description: 'Otomatis dari GitHub ' + waktu }).versionNumber;
  const dep = (panggilApiSkrip_('get', id + '/deployments?pageSize=50').deployments || [])
    .filter(d => d.deploymentConfig && d.deploymentConfig.versionNumber &&
      (d.entryPoints || []).some(e => e.entryPointType === 'WEB_APP'));
  if (!dep.length) throw new Error('Versi ' + versi + ' dibuat, tetapi deployment aplikasi web tidak ditemukan.');
  dep.forEach(d => panggilApiSkrip_('put', id + '/deployments/' + d.deploymentId, { deploymentConfig: {
    scriptId: id, versionNumber: versi, manifestFileName: 'appsscript', description: d.deploymentConfig.description || 'Iuran web',
  } }));
  setProp_('VERSI_KODE', sidik);
  catatLog_('INFO', 'Aplikasi diperbarui ke versi ' + versi + ' dari GitHub', sidik);
  return { berubah: true, versi: versi, pesan: 'Berhasil: aplikasi diperbarui ke Versi ' + versi + '. URL aplikasi tetap sama.' };
}

function menuPerbarui() {
  const ui = SpreadsheetApp.getUi();
  try { ui.alert('Perbarui aplikasi', perbaruiDariGitHub_(true).pesan, ui.ButtonSet.OK); }
  catch (e) { ui.alert('Pembaruan gagal', e.message, ui.ButtonSet.OK); }
}

/* ======================= Pesan.gs ======================= */
/**
 * ============================================================
 *  TEKS PESAN, TOMBOL WHATSAPP & NOTIFIKASI EMAIL
 *
 *  Tanpa gateway WA, pesan dikirim lewat tombol "Kirim WA" di
 *  dashboard. Tombol ini membuka WhatsApp di HP bendahara dengan
 *  pesan yang sudah terisi (link wa.me), jadi bendahara tinggal
 *  menekan kirim.
 *  Notifikasi ke bendahara dikirim lewat email (gratis, otomatis).
 * ============================================================
 */

/** Link wa.me. Tanpa nomor = WhatsApp menawarkan pilihan chat/grup tujuan. */
function linkWA_(wa, teks) {
  return 'https://wa.me/' + (wa ? normWA_(wa) : '') + '?text=' + encodeURIComponent(teks);
}

function tandaTangan_() {
  return '– ' + setting_('Nama Bendahara', 'Bendahara') + ', ' + setting_('Nama Perumahan', '');
}

function teksCaraBayar_(rumah) {
  const form = urlFormulir_();
  return '💳 Transfer ke: *' + setting_('Info Rekening', '-') + '*\n' +
    '💵 Atau tunai melalui security (minta kuitansi).\n\n' +
    '📝 Setelah membayar, laporkan bukti di formulir berikut' + (rumah ? ' (pilih rumah ' + rumah + ')' : '') + ':\n' +
    (form || '(link formulir)') +
    (waAktif_() ? '\natau kirim foto bukti di grup dengan keterangan *BAYAR ' + (rumah || '<no rumah>') + '*' : '');
}

function teksPengumumanGrup_(bulan) {
  return '📢 *Iuran ' + setting_('Nama Perumahan', '') + ' – ' + bulan + '*\n\n' +
    'Selamat pagi Bapak/Ibu warga 🙏\nIuran bulan ini sebesar *' + rupiah_(setting_('Nominal Iuran Default', 0)) +
    '*, mohon dibayarkan paling lambat tanggal 5.\n\n' + teksCaraBayar_('') +
    '\n\nTerima kasih.\n' + tandaTangan_();
}

function teksPengingat_(w, bulan) {
  return 'Selamat pagi Bapak/Ibu ' + w.nama + ' (rumah ' + w.rumah + ') 🙏\n\n' +
    'Mengingatkan iuran ' + setting_('Nama Perumahan', '') + ' bulan *' + bulan + '* sebesar *' +
    rupiah_(w.nominal) + '*.\n\n' + teksCaraBayar_(w.rumah) +
    '\n\nAbaikan pesan ini bila sudah membayar. Terima kasih.\n' + tandaTangan_();
}

function teksTerimaKasih_(w, bulan, nominal, metode) {
  return 'Terima kasih Bapak/Ibu ' + w.nama + ' 🙏\n\n' +
    'Pembayaran iuran *' + bulan + '* rumah *' + w.rumah + '* sebesar *' + rupiah_(nominal) +
    '* (' + String(metode).toLowerCase() + ') telah kami terima dan tercatat.\n\n' + tandaTangan_();
}

function teksPenolakan_(a, alasan) {
  const info = a.jenis === 'MASUK' ? 'rumah ' + a.rumah + ' ' + rupiah_(a.nominal) : a.ket + ' ' + rupiah_(a.nominal);
  return 'Mohon maaf, laporan pembayaran ' + a.id + ' (' + info + ') *belum dapat kami terima*.\n' +
    'Alasan: ' + (alasan || '-') + '\n\nSilakan hubungi bendahara atau laporkan ulang bukti yang benar:\n' +
    (urlFormulir_() || '') + '\n\n' + tandaTangan_();
}

function teksTagihanSecurity_(nama, list, bulan) {
  return '👮 Pak ' + nama + ', mohon bantu menagih iuran ' + bulan + ' ke ' + list.length + ' rumah berikut:\n' +
    list.map((b, i) => (i + 1) + '. ' + b.rumah + ' – ' + b.nama).join('\n') +
    '\n\nJika dibayar tunai, foto kuitansinya lalu laporkan di formulir (pilih "Saya security"):\n' + (urlFormulir_() || '');
}

function teksPencairan_(bulan) {
  const rows = bacaRutin_();
  const gaji = rekapGaji_(bulan);
  if (!rows.length && !gaji.length) return '';
  const total = rows.reduce((s, r) => s + r.nominal, 0);
  const sisaGaji = gaji.filter(g => !g.lunas).reduce((s, g) => s + Math.max(0, g.sisa), 0);
  return '💸 *Pencairan ' + bulan + '*\n\n' +
    (rows.length ? rows.map((x, i) => (i + 1) + '. ' + x.ket + ' – ' + rupiah_(x.nominal)).join('\n') +
      '\nSubtotal: ' + rupiah_(total) + '\n→ catat di dashboard › Input Manual › Pengeluaran (lampirkan foto bukti).\n\n' : '') +
    (gaji.length ? teksRekapGaji_(bulan) + '\nSisa gaji security dibayar tgl ' + tanggalGajian_() + ': ' + rupiah_(sisaGaji) +
      '\n→ bayar di dashboard › tab Gaji Security.\n\n' : '') +
    '*Perkiraan total: ' + rupiah_(total + sisaGaji) + '*';
}

function bacaRutin_() {
  const sh = getSS_().getSheetByName(APP.SH.RUTIN);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues()
    .filter(r => String(r[0]).trim() && Number(r[1]) > 0)
    .map(r => ({ ket: String(r[0]).trim(), nominal: Number(r[1]) }));
}

/* ---------------- Email ke bendahara ---------------- */

function emailBendahara_() {
  const s = String(setting_('Email Bendahara', '')).trim();
  if (s) return s;
  try { return Session.getEffectiveUser().getEmail(); } catch (e) { return ''; }
}

function escHtml_(s) {
  return String(s == null ? '' : s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
}

/** Teks bergaya WA (*tebal*, baris baru, link) -> HTML email */
function teksKeHtml_(t) {
  return escHtml_(t)
    .replace(/\*([^*\n]+)\*/g, '<b>$1</b>')
    .replace(/_([^_\n]+)_/g, '<i>$1</i>')
    .replace(/(https?:\/\/[^\s<]+)/g, '<a href="$1">$1</a>')
    .replace(/\n/g, '<br>');
}

/**
 * Kirim email ke bendahara. bagian = [{judul, teks}] ; tombol dashboard ditambahkan otomatis.
 */
function emailKeBendahara_(subjek, bagian) {
  const to = emailBendahara_();
  if (!to) return false;
  const dash = urlDashboard_();
  const html = '<div style="font-family:Arial,sans-serif;font-size:14px;color:#1f2328;max-width:640px">' +
    bagian.map(b => (b.judul ? '<h3 style="margin:18px 0 6px;font-size:15px">' + escHtml_(b.judul) + '</h3>' : '') +
      '<div>' + teksKeHtml_(b.teks) + '</div>').join('') +
    (dash ? '<p style="margin-top:22px"><a href="' + dash + '" style="background:#1a73e8;color:#fff;padding:10px 16px;' +
      'border-radius:6px;text-decoration:none;display:inline-block">Buka dashboard bendahara</a></p>' : '') +
    '<p style="color:#888;font-size:12px">Email otomatis aplikasi iuran ' + escHtml_(setting_('Nama Perumahan', '')) + '.</p></div>';
  try {
    MailApp.sendEmail({ to: to, subject: '[Iuran] ' + subjek, htmlBody: html, name: 'Iuran ' + setting_('Nama Perumahan', '') });
    return true;
  } catch (e) {
    catatLog_('ERROR', 'Gagal kirim email', e.message);
    return false;
  }
}

/* ======================= Riwayat.gs ======================= */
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
    (jam[rumahKey_(a.rumah) + '|' + a.bulan] = jam[rumahKey_(a.rumah) + '|' + a.bulan] || []).push({ id: a.id, jam: fmtTgl_(a.waktu, 'dd/MM HH:mm'), t: a.waktu.getTime(), nominal: a.nominal });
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
      // Waktu pembayaran: jam di sel tanggal; bila hanya tanggal, pakai jam laporan warga pada hari yang sama
      let waktu = t.getTime();
      if (fmtTgl_(t, 'HH:mm') === '00:00') { const x = lap.find(y => fmtTgl_(new Date(y.t), 'yyyy-MM-dd') === iso); if (x) waktu = x.t; }
      list.push({
        waktu: waktu, jam: fmtTgl_(new Date(waktu), 'HH:mm') === '00:00' ? '' : fmtTgl_(new Date(waktu), 'HH:mm'),
        tgl: iso, tglTeks: fmtTgl_(t, 'dd/MM/yyyy'), bulan: bln, rumah: String(r[M.C_RUMAH - 1]), nama: String(r[1]), pj: String(r[M.C_PJ - 1] || ''),
        nominal: nominal, metode: cara, links: links, laporan: lap.map(x => x.id + ' ' + x.jam).join(', '),
      });
    });
  });
  list.sort((a, b) => b.waktu - a.waktu || bandingRumah_(a.rumah, b.rumah)); // terbaru di atas
  const tot = x => x.reduce((s, y) => s + y.nominal, 0);
  const tr = list.filter(x => !/CASH|TUNAI/.test(x.metode)), ca = list.filter(x => /CASH|TUNAI/.test(x.metode));
  return { list: list, jumlah: list.length, total: tot(list), transfer: { jumlah: tr.length, total: tot(tr) }, tunai: { jumlah: ca.length, total: tot(ca) } };
}

/* ======================= Sampah.gs ======================= */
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

/* ======================= Setup.gs ======================= */
/**
 * ============================================================
 *  SETUP & MENU SPREADSHEET
 *  Fungsi menu harus publik, jadi setiap fungsi menu memanggil
 *  getUi() di baris pertama: pemanggilan dari luar spreadsheet
 *  (misal dari halaman web) akan langsung gagal.
 * ============================================================
 */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('🏠 Iuran')
    .addItem('1. Setup awal (sekali saja)', 'setupAwal')
    .addItem('2. Isi URL aplikasi web (dari Kelola deployment)', 'isiUrlAplikasi')
    .addItem('3. Lihat link aplikasi (formulir & dashboard)', 'tampilkanLink')
    .addSeparator()
    .addItem('Buat / sinkron sheet bulan ini', 'menuSinkron')
    .addItem('Tes email notifikasi', 'menuTesEmail')
    .addItem('Buka foto bukti lama untuk warga (halaman Kas)', 'menuBagikanBukti')
    .addItem('Pasang ulang trigger otomatis', 'menuPasangTrigger')
    .addItem('Perbarui aplikasi dari GitHub', 'menuPerbarui')
    .addSeparator()
    .addSubMenu(SpreadsheetApp.getUi().createMenu('Opsional: gateway WA (Fonnte)')
      .addItem('Isi / hapus token Fonnte', 'isiTokenFonnte')
      .addItem('Tes kirim WA ke bendahara', 'menuTesWA'))
    .addToUi();
}

function setupAwal() {
  SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  setProp_('SPREADSHEET_ID', ss.getId());
  if (!prop_('WEBHOOK_TOKEN')) setProp_('WEBHOOK_TOKEN', Utilities.getUuid().replace(/-/g, ''));
  if (!prop_('ADMIN_KEY')) setProp_('ADMIN_KEY', Utilities.getUuid().replace(/-/g, '').slice(0, 24));

  buatSheet_(ss, APP.SH.PENGATURAN, ['Pengaturan', 'Nilai', 'Keterangan'], SETTING_DEFAULTS, [], [220, 260, 560]);
  lengkapiPengaturan_(ss);
  buatSheet_(ss, APP.SH.WARGA, ['Nama Warga', 'No Rumah', 'WhatsApp', 'PJ Security', 'Nominal Iuran', 'Status', 'Catatan'], [
    ['Contoh Warga 1', 'A1-01', '6281200000011', 'Pak Budi', '', 'AKTIF', 'hapus baris contoh ini'],
    ['Contoh Warga 2', 'A1-02', '6281200000012', 'Pak Budi', '', 'AKTIF', ''],
    ['Contoh Warga 3', 'B2-10', '6281200000013', 'Pak Joko', 200000, 'AKTIF', 'nominal khusus'],
  ], [2, 3], [180, 90, 140, 120, 110, 90, 200]);
  buatSheet_(ss, APP.SH.SECURITY, ['Nama Security', 'WhatsApp', 'Gaji Pokok', 'Jabatan'], [
    ['Pak Budi', '6281200000001', 2500000, 'Security'], ['Pak Joko', '6281200000002', 2500000, 'Security'],
  ], [2], [160, 160, 130, 150]);
  lengkapiHeader_(ss.getSheetByName(APP.SH.SECURITY), ['Nama Security', 'WhatsApp', 'Gaji Pokok', 'Jabatan']);
  buatSheet_(ss, APP.SH.RUTIN, ['Keterangan', 'Nominal', 'Catatan'], [
    ['Gaji petugas kebersihan', 1500000, ''],
    ['Iuran kebersihan kelurahan', 300000, ''],
    ['Listrik pos security', 200000, 'token/tagihan PLN'],
    ['Gaji bendahara', 300000, ''],
  ], [], [260, 130, 220]);
  buatSheet_(ss, APP.SH.ANTRIAN, KOL_ANTRIAN, [], [5, 9, 11], []);
  lengkapiHeader_(ss.getSheetByName(APP.SH.ANTRIAN), KOL_ANTRIAN);
  shGaji_();
  shDimuka_();
  buatSheet_(ss, APP.SH.LOG, ['Waktu', 'Level', 'Pesan', 'Detail'], [], [], [150, 70, 300, 500]);

  ['Sheet1', 'Sheet 1', 'Lembar1', 'Lembar 1'].forEach(n => {
    const s = ss.getSheetByName(n);
    if (s && s.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s);
  });

  _settingCache = null;
  rootFolder_();
  pasangTrigger_();
  pastikanSheetBulan_(namaBulan_());
  tampilkanLink();
}

function buatSheet_(ss, nama, header, rows, kolomTeks, lebar) {
  let sh = ss.getSheetByName(nama);
  if (sh) return sh; // jangan timpa data yang sudah ada
  sh = ss.insertSheet(nama);
  (kolomTeks || []).forEach(c => sh.getRange(2, c, 2000, 1).setNumberFormat('@'));
  sh.getRange(1, 1, 1, header.length).setValues([header])
    .setFontWeight('bold').setBackground('#1a73e8').setFontColor('#ffffff');
  if (rows && rows.length) sh.getRange(2, 1, rows.length, header.length).setValues(rows.map(r => r.map(x => /^\d+(,\d+)+$/.test(String(x)) ? "'" + x : String(x))));
  sh.setFrozenRows(1);
  (lebar || []).forEach((w, i) => sh.setColumnWidth(i + 1, w));
  return sh;
}

/** Tambah judul kolom baru di sheet lama (pemutakhiran versi) */
function lengkapiHeader_(sh, header) {
  if (sh && sh.getLastColumn() < header.length) {
    sh.getRange(1, 1, 1, header.length).setValues([header])
      .setFontWeight('bold').setBackground('#1a73e8').setFontColor('#ffffff');
  }
}

/** Tambahkan baris pengaturan baru yang belum ada (untuk pemutakhiran versi) */
function lengkapiPengaturan_(ss) {
  const sh = ss.getSheetByName(APP.SH.PENGATURAN);
  const ada = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(r => String(r[0]).trim()) : [];
  // nilai seperti "1,3,5" disimpan sebagai teks agar tidak diubah Sheets menjadi tanggal
  SETTING_DEFAULTS.filter(d => ada.indexOf(d[0]) < 0).forEach(d => sh.appendRow(d.map(x => typeof x === 'string' && /^[\d,\s]+$/.test(x) ? "'" + x : x)));
  _settingCache = null;
}

function pasangTrigger_() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'jalankanHarian')
    .forEach(t => ScriptApp.deleteTrigger(t));
  const jam = Math.min(23, Math.max(0, Number(setting_('Jam Otomasi', 8)) || 8));
  ScriptApp.newTrigger('jalankanHarian').timeBased().everyDays(1).atHour(jam).inTimezone(tz_()).create();
  return jam;
}

function menuPasangTrigger() {
  const ui = SpreadsheetApp.getUi();
  ui.alert('Trigger harian dipasang pada pukul ' + pasangTrigger_() + '.00 WIB.');
}

function isiUrlAplikasi() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('URL aplikasi web',
    'Di Apps Script: Terapkan › Kelola deployment › pilih deployment "Aplikasi web" › Salin URL.\n' +
    'Tempel di sini (harus berisi /macros/s/ dan berakhiran /exec):', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const u = r.getResponseText().trim();
  if (!urlValid_(u)) { ui.alert('URL tidak valid. Pastikan berisi /macros/s/ dan berakhiran /exec (bukan /dev atau /library).'); return; }
  setProp_('WEBAPP_URL', u);
  tampilkanLink();
}

function isiTokenFonnte() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('Token Fonnte (opsional)',
    'Tempel token device Fonnte untuk mengaktifkan pengiriman WA otomatis.\nKosongkan lalu OK untuk menonaktifkan gateway.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const t = r.getResponseText().trim();
  if (t) setProp_('FONNTE_TOKEN', t);
  else PropertiesService.getScriptProperties().deleteProperty('FONNTE_TOKEN');
  ui.alert(t ? 'Gateway WA aktif. Jangan lupa pasang URL webhook di Fonnte (lihat menu link aplikasi).'
             : 'Gateway WA dinonaktifkan. Aplikasi berjalan dalam mode formulir + tombol WA.');
}

function tampilkanLink() {
  const ui = SpreadsheetApp.getUi();
  const url = prop_('WEBAPP_URL');
  const html = url
    ? '<p><b>📝 Formulir lapor pembayaran</b> (untuk warga & security; sematkan di deskripsi grup WA):<br>' +
      '<a target="_blank" href="' + urlFormulir_() + '">' + urlFormulir_() + '</a></p>' +
      (urlPwa_() ? '' : '<p style="color:#666">Ingin tampilan seperti aplikasi (ikon di layar HP)? Isi <b>URL Aplikasi Warga</b> di sheet Pengaturan (lihat README).</p>') +
      '<p><b>🔒 Dashboard bendahara</b> (simpan di HP bendahara, JANGAN disebar):<br>' +
      '<a target="_blank" href="' + urlDashboard_() + '">' + urlDashboard_() + '</a></p>' +
      (waAktif_() ? '<p><b>Webhook Fonnte</b>:<br><code style="word-break:break-all">' + url + '?token=' + prop_('WEBHOOK_TOKEN') + '</code></p>' : '') +
      '<p style="color:#666">Link salah? Salin ulang URL dari Apps Script › Terapkan › Kelola deployment, lalu menu <b>🏠 Iuran › 2. Isi URL aplikasi web</b>.</p>'
    : '<p>Setup selesai ✅</p><p>Langkah berikutnya:</p><ol>' +
      '<li>Buka <b>Ekstensi › Apps Script › Terapkan › Deployment baru</b>, klik ⚙️ di "Pilih jenis" lalu pilih <b>Aplikasi web</b> ' +
      '(Jalankan sebagai: <i>Saya</i>, Yang memiliki akses: <i>Siapa saja</i>) › Terapkan.</li>' +
      '<li>Salin <b>URL aplikasi web</b> (berakhiran <code>/exec</code>).</li>' +
      '<li>Klik menu <b>🏠 Iuran › 2. Isi URL aplikasi web</b> dan tempel URL tersebut.</li></ol>';
  ui.showModalDialog(
    HtmlService.createHtmlOutput('<div style="font-family:sans-serif;font-size:14px">' + html + '</div>').setWidth(600).setHeight(340),
    'Link Aplikasi Iuran');
}

function menuSinkron() {
  const ui = SpreadsheetApp.getUi();
  const n = denganKunci_(() => sinkronWarga_(namaBulan_()));
  ui.alert('Sheet "' + namaBulan_() + '" siap. ' + n + ' rumah baru ditambahkan.');
}

function menuBagikanBukti() {
  const ui = SpreadsheetApp.getUi();
  ui.alert(bagikanBuktiLama_() + ' foto bukti sekarang bisa dilihat warga di halaman Kas.');
}

function menuTesEmail() {
  const ui = SpreadsheetApp.getUi();
  const ok = emailKeBendahara_('Tes notifikasi', [{ teks: 'Notifikasi email aplikasi iuran berfungsi ✅' }]);
  ui.alert(ok ? 'Email tes terkirim ke ' + emailBendahara_() : 'Gagal mengirim email. Lihat sheet Log.');
}

function menuTesWA() {
  const ui = SpreadsheetApp.getUi();
  if (!waAktif_()) { ui.alert('Gateway WA belum aktif (token Fonnte kosong).'); return; }
  const ok = nomorBendahara_().map(n => kirimWA_(n, '✅ Tes dari aplikasi iuran ' + setting_('Nama Perumahan', '') + ' berhasil.'));
  ui.alert(ok.length && ok.every(Boolean) ? 'Pesan tes terkirim.' : 'Gagal mengirim. Cek token Fonnte & sheet Log.');
}

/* ======================= Tagihan.gs ======================= */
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

/* ======================= Verifikasi.gs ======================= */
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

/**
 * Batalkan laporan yang sudah terverifikasi (mis. warga melapor dua kali).
 * Pemasukan: nominal baris rumah dikurangi & link buktinya dilepas.
 * Pengeluaran: baris pengeluaran yang cocok dikosongkan.
 * Bayar di muka / tunai yang ditahan security tidak bisa dibatalkan otomatis.
 */
function batal_(id, alasan, oleh) {
  const a = bacaAntrian_(id);
  if (!a) throw new Error('ID ' + id + ' tidak ditemukan.');
  if (a.status !== APP.STATUS.OK) throw new Error('ID ' + a.id + ' berstatus ' + a.status + '; hanya laporan terverifikasi yang bisa dibatalkan.');
  if (a.jumlahBulan > 1) throw new Error(a.id + ' adalah bayar di muka ' + a.jumlahBulan + ' bulan; batalkan manual di sheet bulan & sheet Bayar di Muka.');
  if (a.tunai === 'TAHAN') throw new Error(a.id + ' tercatat sebagai tunai yang ditahan security; batalkan manual di sheet bulan & Gaji Security.');
  const M = APP.M, sh = pastikanSheetBulan_(a.bulan), links = pecahId_(a.link);
  if (a.jenis === 'MASUK') {
    const row = barisRumah_(sh, a.rumah);
    if (!row) throw new Error('Rumah ' + a.rumah + ' tidak ditemukan di sheet ' + a.bulan + '.');
    const cur = sh.getRange(row, M.C_TGL, 1, 3).getValues()[0];
    const sisa = Math.max(0, (Number(cur[1]) || 0) - a.nominal);
    const cell = sh.getRange(row, M.C_LINK);
    const sisaLink = ambilLinks_(cell).filter(u => links.indexOf(u) < 0);
    if (sisa > 0) sh.getRange(row, M.C_NOM).setValue(sisa);
    else sh.getRange(row, M.C_TGL, 1, 3).setValues([['', '', '']]);
    setLinks_(cell, sisaLink);
  } else {
    const last = barisTerakhir_(sh, M.E_KET);
    let row = 0;
    if (last >= M.FIRST) {
      const v = sh.getRange(M.FIRST, M.E_KET, last - M.FIRST + 1, 2).getValues();
      for (let i = v.length - 1; i >= 0; i--) if (String(v[i][0]) === a.ket && Number(v[i][1]) === a.nominal) { row = M.FIRST + i; break; }
    }
    if (!row) throw new Error('Pengeluaran "' + a.ket + '" ' + rupiah_(a.nominal) + ' tidak ditemukan di sheet ' + a.bulan + '.');
    sh.getRange(row, M.E_TGL, 1, 4).setValues([['', '', '', '']]);
  }
  SpreadsheetApp.flush();
  a.status = APP.STATUS.BATAL;
  a.oleh = oleh || 'Bendahara';
  a.waktuProses = new Date();
  a.catatan = 'Dibatalkan' + (alasan ? ': ' + alasan : '');
  simpanAntrian_(a);
  catatLog_('BATAL', a.id + ' ' + (a.rumah || a.ket) + ' ' + rupiah_(a.nominal) + ' ' + a.bulan + (alasan ? ' – ' + alasan : ''));
  return '↩️ ' + a.id + ' dibatalkan: ' + (a.jenis === 'MASUK' ? a.rumah : a.ket) + ' ' + rupiah_(a.nominal) + ' (' + a.bulan + ')';
}

/** Laporan lain untuk rumah & bulan yang sama (kemungkinan dobel) */
function cekDobel_(a, semua) {
  if (a.jenis !== 'MASUK' || !a.rumah) return '';
  const k = rumahKey_(a.rumah);
  const lain = semua.filter(x => x.id !== a.id && x.jenis === 'MASUK' && rumahKey_(x.rumah) === k && x.bulan === a.bulan &&
    (x.status === APP.STATUS.OK || x.status === APP.STATUS.MENUNGGU));
  return lain.map(x => x.id + (x.status === APP.STATUS.OK ? ' (sudah diverifikasi, ' : ' (menunggu, ') + rupiah_(x.nominal) + ')').join(', ');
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

/* ======================= Webhook.gs ======================= */
/**
 * ============================================================
 *  WEBHOOK – menerima pesan WhatsApp dari Fonnte
 *  URL webhook: <URL Web App>?token=<WEBHOOK_TOKEN>
 *
 *  Perintah (huruf besar/kecil bebas):
 *   BAYAR A1-05 [nominal] [bulan]      warga, + foto bukti transfer
 *   (foto tanpa keterangan dari nomor warga terdaftar = BAYAR)
 *   CASH A1-05 150000 [bulan]          security, + foto kuitansi
 *   KELUAR Gaji security 2500000       bendahara, + foto bukti
 *   OK M0012                           bendahara: verifikasi
 *   TOLAK M0012 nominal tidak sesuai   bendahara: tolak
 *   CEK [A1-05]                        status bayar bulan ini
 *   BELUM                              daftar yang belum bayar
 *   REKAP                              ringkasan kas bulan ini
 *   ANTRIAN                            bukti yang menunggu verifikasi
 *   IDGRUP                             tampilkan ID chat/grup
 *   BANTUAN                            daftar perintah
 * ============================================================
 */

function doPost(e) {
  const out = jsonOut_;
  // Panggilan dari aplikasi web (PWA): {"rpc": "...", "args": [...]}
  let rpc = null;
  try { rpc = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (err) { rpc = null; }
  if (rpc && typeof rpc.rpc === 'string') return jalankanRpc_(rpc);

  const token = (e && e.parameter && e.parameter.token) || '';
  if (!token || token !== prop_('WEBHOOK_TOKEN')) return out({ ok: false, error: 'unauthorized' });

  let data = {};
  try { data = JSON.parse((e.postData && e.postData.contents) || '{}'); }
  catch (err) { data = e.parameter || {}; }
  if (yes_(setting_('Mode Debug', 'TIDAK'))) catatLog_('DEBUG', 'webhook', JSON.stringify(data));

  const msg = parsePesanMasuk_(data);
  if (!msg.teks && !msg.mediaUrl) return out({ ok: true, skip: 'kosong' });

  // Cegah pesan diproses dua kali jika gateway mengirim ulang
  const cache = CacheService.getScriptCache();
  const raw = msg.id || [msg.chatId, msg.pengirim, msg.teks, msg.mediaUrl].join('|');
  const sig = 'msg_' + Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, raw));
  if (cache.get(sig)) return out({ ok: true, skip: 'duplikat' });
  cache.put(sig, '1', msg.id ? 21600 : 60);

  try {
    denganKunci_(() => prosesPesan_(msg));
  } catch (err) {
    catatLog_('ERROR', 'prosesPesan: ' + err.message, err.stack);
  }
  return out({ ok: true });
}

function grupDikenal_(chatId) {
  const ids = [setting_('ID Grup Laporan', ''), setting_('ID Grup Warga', '')].map(s => String(s).trim()).filter(Boolean);
  return ids.length === 0 || ids.indexOf(chatId) >= 0; // belum dikonfigurasi = terima semua
}

function prosesPesan_(msg) {
  const balas = p => kirimWA_(msg.chatId, p);
  const kata = msg.teks.split(/\s+/).filter(Boolean);
  const cmd = (kata[0] || '').toUpperCase().replace(/[^A-Z]/g, '');
  const args = kata.slice(1);

  if (cmd === 'IDGRUP' || cmd === 'IDCHAT') return balas('ID chat ini:\n' + msg.chatId);
  if (msg.isGroup && !grupDikenal_(msg.chatId)) return;

  const peran = peranDari_(msg.pengirim);
  const bendahara = peran === 'BENDAHARA';
  const petugas = bendahara || peran === 'SECURITY';

  switch (cmd) {
    case 'BAYAR': case 'TF': case 'TRANSFER':
      return terimaBuktiBayar_(msg, 'TRANSFER', args, peran, balas);
    case 'CASH': case 'TUNAI': case 'KUITANSI':
      return terimaBuktiBayar_(msg, 'CASH', args, peran, balas);
    case 'KELUAR': case 'PENGELUARAN':
      return terimaPengeluaran_(msg, args, peran, balas);
    case 'OK': case 'VERIF': case 'VERIFIKASI':
      if (!bendahara) return;
      if (!args[0]) return balas('Format: OK <ID>, contoh: OK M0012');
      return balas(cobaJalankan_(() => args.map(id => verifikasi_(id, {}, 'Bendahara (WA)')).join('\n')));
    case 'TOLAK':
      if (!bendahara) return;
      if (!args[0]) return balas('Format: TOLAK <ID> <alasan>');
      return balas(cobaJalankan_(() => tolak_(args[0], args.slice(1).join(' '), 'Bendahara (WA)')));
    case 'CEK': case 'STATUS':
      return balas(teksStatusRumah_(args, msg.pengirim));
    case 'BELUM':
      if (!petugas) return;
      return balas(teksBelumBayar_(namaBulan_(), peran === 'SECURITY' ? msg.pengirim : ''));
    case 'REKAP': case 'LAPORAN': {
      if (!petugas) return;
      const r = ringkasanPasti_(namaBulan_());
      return balas(teksRingkasan_(r));
    }
    case 'ANTRIAN':
      if (!bendahara) return;
      return balas(teksDigestAntrian_(daftarMenunggu_()) || 'Tidak ada bukti yang menunggu verifikasi. 👍');
    case 'BANTUAN': case 'HELP': case 'MENU':
      return balas(teksBantuan_(peran));
    default:
      // Foto tanpa perintah dari warga terdaftar -> anggap bukti transfer
      if (msg.mediaUrl && !msg.teks && peran === 'WARGA') {
        return terimaBuktiBayar_(msg, 'TRANSFER', [], peran, balas, true);
      }
      if (msg.mediaUrl && !msg.isGroup) {
        return balas('Mohon kirim ulang foto dengan keterangan, contoh:\n*BAYAR A1-05*\n\nKetik BANTUAN untuk melihat format.');
      }
      return; // obrolan biasa: abaikan
  }
}

function cobaJalankan_(fn) {
  try { return fn(); } catch (e) { return '⚠️ ' + e.message; }
}

/**
 * Urai argumen: nomor rumah, nominal, bulan, sisa teks (keterangan).
 * Nomor rumah dicocokkan dengan daftar di sheet Warga ("A1-05" = "a1 5" = "A1/05").
 */
function uraiArgumen_(tokens, warga) {
  warga = warga || daftarWarga_();
  const peta = {};
  warga.forEach(w => { peta[w.key] = w.rumah; });
  const pakai = tokens.map(() => false);
  let rumah = '', bulan = '', nominal = 0, rumahTakDikenal = '';

  // bulan: "desember" / "desember 2026" / "des"
  for (let i = 0; i < tokens.length; i++) {
    const t = tokens[i].toLowerCase();
    const m = APP.BULAN.findIndex(b => b === t || (t.length >= 3 && b.indexOf(t) === 0));
    if (m >= 0 && /^[a-z]+$/.test(t)) {
      let th = Number(fmtTgl_(new Date(), 'yyyy'));
      if (/^\d{4}$/.test(tokens[i + 1] || '')) { th = Number(tokens[i + 1]); pakai[i + 1] = true; }
      bulan = APP.BULAN[m] + ' ' + th;
      pakai[i] = true;
      break;
    }
  }
  // rumah: 1 token ("A1-05") atau 2 token ("A1 05")
  for (let i = 0; i < tokens.length && !rumah; i++) {
    if (pakai[i]) continue;
    const k1 = rumahKey_(tokens[i]);
    if (/[A-Za-z]/.test(tokens[i]) && peta[k1]) { rumah = peta[k1]; pakai[i] = true; break; }
    if (i + 1 < tokens.length && !pakai[i + 1]) {
      const k2 = rumahKey_(tokens[i] + ' ' + tokens[i + 1]);
      if (peta[k2] && /[A-Za-z]/.test(tokens[i])) { rumah = peta[k2]; pakai[i] = pakai[i + 1] = true; break; }
    }
  }
  if (!rumah) {
    const i = tokens.findIndex((t, j) => !pakai[j] && /^[A-Za-z]{1,3}[-./]?\d/.test(t) && !/^rp/i.test(t));
    if (i >= 0) rumahTakDikenal = tokens[i];
  }
  // nominal: angka >= 1.000 (dicari dari belakang)
  for (let i = tokens.length - 1; i >= 0; i--) {
    if (pakai[i]) continue;
    const n = parseNominal_(tokens[i]);
    if (n >= 1000) { nominal = n; pakai[i] = true; break; }
  }
  const sisa = tokens.filter((t, i) => !pakai[i]).join(' ').trim();
  return { rumah: rumah, rumahTakDikenal: rumahTakDikenal, nominal: nominal, bulan: bulan, sisa: sisa };
}

function terimaBuktiBayar_(msg, metode, args, peran, balas, tanpaKeterangan) {
  if (metode === 'CASH' && peran !== 'SECURITY' && peran !== 'BENDAHARA') {
    return balas('❌ Laporan CASH hanya dapat dikirim oleh security/bendahara yang terdaftar.');
  }
  const contoh = metode === 'CASH' ? 'CASH A1-05 150000' : 'BAYAR A1-05';
  if (!msg.mediaUrl) return balas('📷 Mohon kirim *foto bukti* dengan keterangan, contoh:\n*' + contoh + '*');

  const semua = daftarWarga_();
  const info = uraiArgumen_(args, semua);
  let warga = info.rumah ? semua.find(w => w.rumah === info.rumah) : null;
  if (!warga && info.rumahTakDikenal) {
    return balas('❌ Nomor rumah "' + info.rumahTakDikenal + '" tidak terdaftar. Mohon periksa kembali, contoh: *' + contoh + '*');
  }
  if (!warga && metode === 'TRANSFER') {
    const milik = semua.filter(w => w.wa === msg.pengirim);
    if (milik.length === 1) warga = milik[0];
    else if (milik.length > 1) {
      return balas('Nomor Anda terdaftar untuk beberapa rumah (' + milik.map(m => m.rumah).join(', ') +
        '). Mohon kirim ulang dengan nomor rumah, contoh: *BAYAR ' + milik[0].rumah + '*');
    }
  }
  if (!warga) return balas('❌ Nomor rumah belum disebutkan. Contoh: *' + contoh + '*');

  const nominal = info.nominal || warga.nominal;
  const bulan = info.bulan || namaBulan_();
  const blob = unduhMedia_(msg.mediaUrl, msg.namaFile);
  if (!blob) return balas('❌ Foto bukti gagal diunduh. Mohon kirim ulang.');

  const id = idBaru_('M');
  const file = simpanBuktiSementara_(blob, id + ' ' + warga.rumah + ' ' + metode + ' ' + nominal);
  const namaPengirim = namaDariWA_(msg.pengirim, msg.namaWA);
  tambahAntrian_({
    id: id, jenis: 'MASUK', metode: metode, rumah: warga.rumah, nominal: nominal, bulan: bulan,
    ket: info.sisa, pengirim: msg.pengirim, namaPengirim: namaPengirim, chatId: msg.chatId,
    fileId: file.getId(), link: file.getUrl(),
    pemegang: metode === 'CASH' && peran === 'SECURITY' ? ((daftarSecurity_().find(s => s.wa === msg.pengirim) || {}).nama || '') : '',
  });

  balas('✅ Bukti diterima, terima kasih.\n' +
    'ID: *' + id + '*\nRumah: ' + warga.rumah + ' (' + warga.nama + ')\n' +
    'Nominal: ' + rupiah_(nominal) + (info.nominal ? '' : ' _(sesuai iuran)_') + '\n' +
    'Metode: ' + metode + '\nBulan: ' + bulan + '\n\n⏳ Menunggu verifikasi bendahara.' +
    (tanpaKeterangan ? '\n_Jika salah, balas: BAYAR <no rumah> <nominal>_' : ''));

  if (yes_(setting_('Notifikasi Bendahara Instan', 'YA')) && peran !== 'BENDAHARA') {
    kirimKeBendahara_('🔔 Bukti baru *' + id + '*\n' + warga.rumah + ' – ' + warga.nama + '\n' +
      rupiah_(nominal) + ' via ' + metode + ' (' + bulan + ')\nDikirim: ' + namaPengirim + '\n' +
      'Bukti: ' + file.getUrl() + '\n\nSetelah cek rekening balas:\n*OK ' + id + '*  atau  *TOLAK ' + id + ' <alasan>*');
  }
}

function terimaPengeluaran_(msg, args, peran, balas) {
  if (peran !== 'BENDAHARA') return balas('❌ Hanya bendahara yang dapat mencatat pengeluaran.');
  let nominal = 0, idx = -1;
  for (let i = args.length - 1; i >= 0; i--) {
    const n = parseNominal_(args[i]);
    if (n >= 1000) { nominal = n; idx = i; break; }
  }
  const ket = args.filter((t, i) => i !== idx).join(' ').trim();
  if (!nominal || !ket) {
    return balas('Format: *KELUAR <keterangan> <nominal>* + foto bukti\nContoh: KELUAR Gaji security Pak Budi 2500000');
  }
  if (!msg.mediaUrl) return balas('📷 Mohon lampirkan foto bukti pengeluaran (kirim ulang foto dengan keterangan yang sama).');
  const blob = unduhMedia_(msg.mediaUrl, msg.namaFile);
  if (!blob) return balas('❌ Foto bukti gagal diunduh. Mohon kirim ulang.');

  const id = idBaru_('K');
  const bulan = namaBulan_();
  const file = simpanBuktiSementara_(blob, id + ' PENGELUARAN ' + ket);
  tambahAntrian_({
    id: id, jenis: 'KELUAR', metode: 'TRANSFER/CASH', rumah: '', nominal: nominal, bulan: bulan, ket: ket,
    pengirim: msg.pengirim, namaPengirim: namaDariWA_(msg.pengirim), chatId: msg.chatId,
    fileId: file.getId(), link: file.getUrl(),
  });
  // Dikirim oleh bendahara sendiri -> langsung terverifikasi
  const hasil = cobaJalankan_(() => verifikasi_(id, {}, 'Bendahara (WA)'));
  const r = ringkasanBulan_(bulan);
  balas(hasil + (r ? '\nSisa dana ' + bulan + ': *' + rupiah_(r.sisa) + '*' : ''));
}

/* ---------------- Teks balasan ---------------- */

function teksStatusRumah_(args, pengirim) {
  const bulan = namaBulan_();
  const semua = daftarWarga_();
  const info = uraiArgumen_(args, semua);
  let daftar = info.rumah ? semua.filter(w => w.rumah === info.rumah) : semua.filter(w => w.wa === pengirim);
  if (!daftar.length) return 'Ketik *CEK <no rumah>*, contoh: CEK A1-05';
  const r = ringkasanPasti_(bulan);
  return daftar.map(w => {
    const s = r.sudah.find(x => rumahKey_(x.rumah) === w.key);
    return s
      ? '✅ ' + w.rumah + ' sudah bayar iuran ' + bulan + ': ' + rupiah_(s.nominal) + ' (' + s.tgl + ', ' + s.metode + ')'
      : '⏳ ' + w.rumah + ' belum tercatat membayar iuran ' + bulan + ' (' + rupiah_(w.nominal) + ').';
  }).join('\n');
}

function teksBelumBayar_(bulan, waSecurity) {
  const r = ringkasanPasti_(bulan);
  let belum = r.belum;
  let judul = '📋 Belum bayar iuran ' + bulan;
  if (waSecurity) {
    const s = daftarSecurity_().find(x => x.wa === normWA_(waSecurity));
    if (s) { belum = belum.filter(b => b.pj.toLowerCase() === s.nama.toLowerCase()); judul += ' (PJ ' + s.nama + ')'; }
  }
  if (!belum.length) return judul + ':\nSemua sudah bayar 🎉';
  return judul + ' – ' + belum.length + ' rumah:\n' + belum.map((b, i) => (i + 1) + '. ' + b.rumah + ' ' + b.nama + (b.pj ? ' [' + b.pj + ']' : '')).join('\n');
}

function teksDigestAntrian_(list) {
  if (!list.length) return '';
  return '⏳ *' + list.length + ' bukti menunggu verifikasi*\n\n' +
    list.slice(0, 30).map(a => '• *' + a.id + '* ' + (a.jenis === 'MASUK' ? a.rumah + ' ' : a.ket + ' ') +
      rupiah_(a.nominal) + ' ' + (a.jenis === 'MASUK' ? a.metode : '') + ' – ' + fmtTgl_(a.waktu, 'dd/MM HH:mm')).join('\n') +
    '\n\nBalas *OK <ID>* / *TOLAK <ID> <alasan>*, atau buka dashboard.';
}

function teksBantuan_(peran) {
  let t = '🏠 *Format pesan iuran*\n\n' +
    '• Bayar transfer: kirim *foto bukti* + keterangan\n  *BAYAR A1-05*\n  (nominal & bulan opsional: BAYAR A1-05 300000 november)\n' +
    '• Cek status: *CEK A1-05*\n';
  if (peran === 'SECURITY' || peran === 'BENDAHARA') {
    t += '\n*Security*\n• Setoran tunai: *foto kuitansi* + *CASH A1-05 150000*\n• *BELUM* – daftar yang belum bayar\n• *REKAP* – ringkasan kas\n';
  }
  if (peran === 'BENDAHARA') {
    t += '\n*Bendahara*\n• *OK M0012* – verifikasi_ (bisa banyak: OK M0012 M0013)\n• *TOLAK M0012 alasan*\n' +
      '• *KELUAR Gaji security 2500000* + foto bukti\n• *ANTRIAN* – bukti menunggu verifikasi\n';
  }
  return t;
}

/* ======================= WhatsApp.gs ======================= */
/**
 * ============================================================
 *  GATEWAY WHATSAPP – OPSIONAL (Fonnte – https://fonnte.com)
 *  Tanpa token Fonnte, semua fungsi di sini diam (tidak mengirim apa pun);
 *  aplikasi berjalan dalam mode formulir + tombol WA manual.
 *  Semua pengiriman/penerimaan WA lewat file ini, sehingga jika
 *  ingin ganti gateway (Wablas, Watzap, WA Cloud API, dll) cukup
 *  ubah kirimWA_(), unduhMedia_(), dan parsePesanMasuk_().
 * ============================================================
 */

const FONNTE_SEND_URL = 'https://api.fonnte.com/send';

/** Kirim pesan teks. target = nomor 62xxx atau ID grup (xxxx@g.us) */
function kirimWA_(target, pesan) {
  if (!target || !pesan) return false;
  const token = prop_('FONNTE_TOKEN');
  if (!token) return false; // mode tanpa gateway: pesan dikirim manual lewat tombol di dashboard
  try {
    const res = UrlFetchApp.fetch(FONNTE_SEND_URL, {
      method: 'post',
      headers: { Authorization: token },
      payload: { target: String(target), message: pesan, countryCode: '62' },
      muteHttpExceptions: true,
    });
    const body = res.getContentText();
    let ok = res.getResponseCode() === 200;
    try { ok = ok && JSON.parse(body).status === true; } catch (e) { ok = false; }
    if (!ok) catatLog_('ERROR', 'Gagal kirim WA ke ' + target, body);
    return ok;
  } catch (e) {
    catatLog_('ERROR', 'Gagal kirim WA ke ' + target, e.message);
    return false;
  }
}

function kirimKeBendahara_(pesan) {
  nomorBendahara_().forEach(n => kirimWA_(n, pesan));
}

/** Ke grup laporan (security+bendahara); jika belum diisi, ke bendahara */
function kirimKeGrupLaporan_(pesan) {
  const g = String(setting_('ID Grup Laporan', '')).trim();
  if (g) kirimWA_(g, pesan); else kirimKeBendahara_(pesan);
}

/** Unduh lampiran (foto) dari URL yang dikirim webhook */
function unduhMedia_(url, namaFile) {
  if (!url) return null;
  try {
    const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true });
    if (res.getResponseCode() !== 200) {
      catatLog_('ERROR', 'Gagal unduh media (' + res.getResponseCode() + ')', url);
      return null;
    }
    const blob = res.getBlob();
    blob.setName(namaFile || ('bukti' + ekstensi_('', blob.getContentType())));
    return blob;
  } catch (e) {
    catatLog_('ERROR', 'Gagal unduh media', url + ' : ' + e.message);
    return null;
  }
}

/**
 * Ubah payload webhook Fonnte menjadi format internal.
 * Fonnte: pesan grup -> `sender` = ID grup (…@g.us), `member` = nomor pengirim.
 *         pesan pribadi -> `sender` = nomor pengirim.
 *         lampiran -> `url` (+ `filename`, `extension`).
 * Aktifkan "Mode Debug" di Pengaturan untuk melihat payload asli di sheet Log.
 */
function parsePesanMasuk_(d) {
  const sender = String(d.sender || d.from || '');
  const member = String(d.member || d.participant || '');
  const isGroup = /@g\.us$/.test(sender) || yes_(d.isgroup || d.isGroup || '');
  return {
    id: String(d.inboxid || d.id || ''),
    chatId: sender,
    isGroup: isGroup,
    pengirim: normWA_(isGroup ? (member || sender) : sender),
    namaWA: String(d.name || d.pushname || ''),
    teks: String(d.message || d.text || d.caption || '').trim(),
    mediaUrl: String(d.url || d.media || ''),
    namaFile: String(d.filename || ''),
  };
}
