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
