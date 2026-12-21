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
