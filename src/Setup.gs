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
  ScriptApp.newTrigger('jalankanHarian').timeBased().everyDays(1).atHour(jam).inTimezone(APP.TZ).create();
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
