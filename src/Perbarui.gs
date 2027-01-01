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
