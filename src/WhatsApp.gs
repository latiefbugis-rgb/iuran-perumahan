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
