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
