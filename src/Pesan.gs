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
