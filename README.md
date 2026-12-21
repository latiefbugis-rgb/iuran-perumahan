# Aplikasi Iuran Perumahan

Pencatatan iuran perumahan berbasis **Google Sheets + Google Drive + Google Apps Script**.
**Gratis** dan **tanpa nomor WhatsApp khusus**:

- Warga dan security melaporkan pembayaran lewat **formulir web** (tanpa login). Link-nya disematkan di grup WA.
- Bendahara menerima **notifikasi email** dan memverifikasi lewat **dashboard** di HP.
- Pesan WA (pengingat, ucapan terima kasih, laporan) **sudah tersusun otomatis**. Bendahara cukup mengetuk tombol
  lalu menekan kirim di WhatsApp-nya sendiri.
- Setelah mengisi formulir, pelapor bisa langsung **mengabari bendahara atau grup lewat WhatsApp** (pesan sudah terisi).
- **Gaji & kasbon security** tercatat: kasbon, iuran tunai yang diambil sebagai pengambilan awal gaji (tgl 1–6),
  pelunasan tgl 6, dan **sisa gaji yang belum dibayar**.
- Pencatatan spreadsheet, arsip foto di Drive, sheet bulanan dan dana awal berjalan **otomatis penuh**.
- **Laporan kas terbuka untuk semua warga**: sisa dana, siapa yang sudah/belum bayar, pengeluaran, dan **foto bukti**
  bisa dilihat di aplikasi (nomor WA tidak pernah ditampilkan).
- Bisa dipasang di layar HP **seperti aplikasi** (ikon sendiri, layar penuh) lewat GitHub Pages: aplikasi **Iuran** untuk warga
  dan **Bendahara** untuk dashboard.

![Laporan kas untuk warga](tampilan-kas-warga.png)

> Gateway WA (Fonnte) masih didukung sebagai **opsi**. Jika suatu saat ada nomor khusus, isi tokennya dan
> pengingat/konfirmasi akan terkirim otomatis tanpa perlu diketuk (lihat bagian 6).

---

## 1. Alur

```mermaid
flowchart TD
  W1[Warga transfer] --> F["📝 Isi formulir lapor<br/>(pilih rumah, bulan, foto bukti)"]
  W2[Warga bayar tunai ke security] --> S["👮 Security isi formulir<br/>(pilih 'Saya security', foto kuitansi)"]
  F --> A
  S --> A
  A["Foto → Drive/_Menunggu Verifikasi<br/>Dicatat di Antrian (MENUNGGU)<br/>Pelapor mendapat nomor laporan M0012"] --> E["✉️ Email ke bendahara<br/>+ link foto & dashboard"]
  E --> B{Bendahara cek<br/>mutasi rekening / kas}
  B -- "Verifikasi (dashboard)" --> V["Foto → Drive/desember 2026<br/>Tercatat di sheet 'desember 2026' (urut blok)<br/>Tombol 📲 kirim ucapan terima kasih"]
  B -- "Tolak + alasan" --> X["Foto → Drive/_Ditolak<br/>Tombol 📲 kabari pelapor"]
```

### Siapa mengerjakan apa

| Kegiatan | Sekarang |
|---|---|
| Warga melapor transfer | Isi formulir (sekitar 30 detik). Pilihan rumah dan nomor WA diingat untuk laporan berikutnya |
| Mengabari bendahara/grup | Halaman sukses formulir: tombol **Lapor ke WA Bendahara**, **Kabari di grup**, dan (jika HP mendukung) **Kirim foto bukti + keterangan** |
| Security melapor setoran tunai | Isi formulir yang sama, pilih **Saya security**, foto kuitansi. Sampai tgl 6 dapat memilih **"Saya ambil sebagai gaji"**. Sesudahnya wajib diserahkan |
| Kasbon & gaji security | Dashboard › tab **Gaji Security** (lihat bagian 4) |
| Bukti lewat japri ke bendahara | Dashboard › **Input Manual** (foto dikompres otomatis) |
| Tahu ada laporan baru | **Otomatis**: email per laporan + rangkuman harian |
| Cek rekening | **Bendahara**, lalu ketuk *Verifikasi* atau *Tolak* |
| Upload foto ke Drive per bulan | **Otomatis** (folder `desember 2026`, nama file rapi) |
| Isi spreadsheet | **Otomatis** (tanggal, nominal, metode, link bukti, akumulasi) |
| Sheet bulan baru + dana awal | **Otomatis** tgl 1 (dana awal = rumus ke sisa dana bulan lalu) |
| Ucapan terima kasih | Tombol muncul setelah verifikasi, **1 ketuk** |
| Pengingat tgl 1–5 | Email "tugas hari ini" + tab **Kirim WA**: daftar yang belum bayar, **1 ketuk per warga** |
| Pengumuman & laporan kas ke grup | Teks tersusun otomatis, **1 ketuk** (WhatsApp menawarkan pilihan grup) |
| Daftar tagihan ke security | Tab **Kirim WA**, 1 ketuk per security |
| Pengeluaran (gaji, kebersihan, kelurahan, listrik) | Daftar pencairan dikirim lewat email tgl 1. Setelah dibayar, catat di Input Manual dengan foto bukti |
| Warga ingin tahu sudah tercatat atau belum | Formulir › tab **Cek status** |

### Jadwal otomatis (setiap hari pukul 08.00)

Bendahara menerima **satu email** "Tugas hari ini" (hanya jika ada tugas):

| Tanggal | Isi email |
|---|---|
| 1 | Laporan kas bulan lalu dan pengumuman iuran (untuk diteruskan ke grup) · daftar pencairan rutin |
| 1, 3, 5 | Daftar rumah yang belum bayar → kirim pengingat dari tab *Kirim WA* |
| 6 | Kirim daftar tagihan ke security · **gajian security**: rekap sisa gaji tiap security |
| Setiap hari | Laporan yang masih menunggu verifikasi |

---

## 2. Formulir warga

Halaman ini dibuka dengan link web app **tanpa parameter**. Isinya:

- Rekening tujuan (dengan tombol salin)
- **Saya adalah**: Warga / Security
- Nomor rumah, bulan iuran (bisa bulan lalu atau bulan depan untuk tunggakan atau bayar di muka), cara bayar, nominal (terisi otomatis)
- Foto bukti (langsung dari kamera; dikompres otomatis sehingga hemat kuota)
- No. WA (opsional, untuk konfirmasi) dan catatan
- Tab **Cek status**: sudah tercatat bulan ini atau belum, dan laporan yang masih menunggu

**Keamanan formulir**
- Formulir tidak menampilkan nama atau nomor WA warga. Yang tampil hanya nomor rumah.
- Maksimal 5 laporan per rumah per jam (mencegah spam).
- Opsional: **Kode Lapor** di sheet Pengaturan. Jika diisi, formulir meminta kode tersebut. Tulis kodenya di deskripsi grup WA.
- Laporan apa pun **tidak tercatat** sebelum diverifikasi bendahara.
- Fungsi internal aplikasi tidak bisa dipanggil dari halaman publik (semua berakhiran `_`, sehingga privat di Apps Script).

## 3. Gaji & kasbon security

Gaji pokok diisi di sheet `Security` (kolom **Gaji Pokok**). Semua kejadian tercatat di sheet `Gaji Security`.

**Aturan yang dijalankan aplikasi**

| Kejadian | Perlakuan |
|---|---|
| **Kasbon** kapan saja | Dicatat di dashboard (+ foto opsional) dan dipotong dari gaji periode berjalan. Jika gaji bulan ini sudah lunas, otomatis masuk periode **bulan depan** |
| **Tgl 1–6**: security menerima iuran tunai dan **tidak** menyerahkannya | Warga tetap tercatat **lunas**. Uangnya dicatat sebagai **pengambilan awal gaji** dan dipotong dari gaji |
| **Tgl 6**: gajian | Bendahara membayar **sisa** = gaji − kasbon − iuran tunai yang diambil. Gaji tetap dibayar penuh walaupun ada rumah tanggung jawabnya yang belum bayar |
| **Sesudah tgl 6** (atau sesudah gaji lunas) | Iuran tunai yang diterima security **wajib diserahkan** ke bendahara. Formulir tidak lagi menawarkan pilihan "ambil sebagai gaji" |
| Kasbon/ambilan **melebihi** gaji, atau gaji dibayar kurang | Selisihnya otomatis dibawa ke gaji bulan berikutnya (potongan atau tambahan) |
| Security **mengembalikan** uang | Tombol *Pengembalian*: kas bertambah, sisa gaji bertambah |

**Rumus:** Sisa gaji = Gaji pokok − bawaan bulan lalu − kasbon − iuran tunai diambil + pengembalian − pelunasan

**Pengamanan**
- Pelunasan **ditolak** jika masih ada laporan tunai yang dipegang security itu dan belum diverifikasi, supaya potongannya tidak terlewat.
- Saat verifikasi laporan tunai, bendahara melihat siapa yang memegang uang dan dapat memilih
  *Ditahan sebagai pengambilan gaji* / *Sudah diserahkan ke bendahara*. Pilihan bawaannya mengikuti aturan tanggal di atas.

**Pembukuan kas tetap sesuai uang yang dipegang bendahara.** Setiap kasbon, iuran tunai yang diambil security, pelunasan dan
pengembalian juga dicatat di tabel **Pengeluaran** sheet bulan dengan keterangan `Gaji security <nama> (...)`. Pemasukan iuran
tetap utuh, dan di laporan kas baris gaji digabung per security.

Contoh periode Januari, gaji Rp2.500.000:

| Tanggal | Kejadian | Sisa gaji |
|---|---|---|
| 2 Jan | Terima iuran tunai A1-10 Rp150.000, diambil sebagai gaji | Rp2.350.000 |
| 3 Jan | Kasbon Rp300.000 | Rp2.050.000 |
| 6 Jan | Bendahara membayar Rp2.050.000 → **LUNAS** | Rp0 |
| 8 Jan | Terima iuran tunai A1-02 → **wajib diserahkan** ke bendahara | – |
| 20 Jan | Kasbon Rp250.000 → dipotong dari gaji **Februari** | (Feb) Rp2.250.000 |

Tombol **📲 Kirim rincian** mengirim slip gaji (gaji, potongan, rincian kasbon/ambilan, sisa) ke WA security.

> Pengeluaran Rutin sekarang **tidak perlu** berisi gaji security, karena gaji dihitung dari tab Gaji Security.
> Hapus baris gaji security dari sheet `Pengeluaran Rutin` jika masih ada.

## 4. Dashboard bendahara

Dibuka dengan link `…/exec?key=<kunci rahasia>` (lihat menu spreadsheet). **Jangan sebar link ini.**

| Tab | Fungsi |
|---|---|
| Ringkasan | Dana awal, pemasukan, pengeluaran, sisa dana, progres %, daftar belum/sudah bayar |
| Verifikasi | Foto bukti + data (rumah/nominal/bulan dapat dikoreksi; untuk tunai: siapa pemegangnya dan ditahan/diserahkan) → **Verifikasi** / **Tolak** → tombol WA lanjutan |
| Gaji Security | Rekap per security: gaji, kasbon, iuran tunai diambil, **sisa belum dibayar**. Tombol + Kasbon, Bayar sisa gaji, Pengembalian, Kirim rincian |
| Kirim WA | Pengumuman, pengingat per warga, tagihan per security, laporan kas: tombol hijau membuka WA dengan pesan siap kirim. Tombol yang sudah diketuk ditandai ✓ |
| Input Manual | Pemasukan (bukti japri/tunai langsung) dan **pengeluaran**, beserta foto |
| Lainnya | Link formulir (salin), sinkron data warga, tes email, buka spreadsheet/Drive |

---

## 5. Struktur data

**Spreadsheet**
- `Pengaturan`: nama perumahan, nominal, rekening, nama bendahara, email notifikasi, tanggal pengingat, kode lapor, dll.
- `Warga`: Nama · No Rumah · WhatsApp · PJ Security · Nominal Iuran (kosong = default) · Status (AKTIF/NONAKTIF)
- `Security`: Nama · WhatsApp · **Gaji Pokok** (nama harus sama dengan kolom *PJ Security*)
- `Gaji Security`: buku kasbon/gaji: Tanggal · Periode · Security · Jenis (KASBON / TAHAN_TUNAI / PELUNASAN / PENGEMBALIAN / BAWAAN) · Nominal · Keterangan · Ref · Bukti
- `Pengeluaran Rutin`: daftar pencairan bulanan selain gaji security (kebersihan, kelurahan, listrik pos, bendahara)
- `Antrian Verifikasi`: jejak semua laporan (MENUNGGU / TERVERIFIKASI / DITOLAK), siapa dan kapan memproses
- `desember 2026`, `januari 2027`, …: **satu tab per bulan**
  - Dana Awal (rumus `='november 2026'!B6`) · Total Pemasukan · Total Pengeluaran · **Sisa Dana** · Rumah sudah bayar
  - Pemasukan **urut blok**: No · Nama · No Rumah · WhatsApp · PJ Security · Tgl Bayar · Nominal · Metode · Bukti (link Drive) · Akumulasi
  - Pengeluaran: No · Tanggal · Keterangan · Nominal · Bukti
- `Log`: catatan sistem/error

**Google Drive**
```
Bukti Iuran - <Nama Perumahan>/
  _Menunggu Verifikasi/
  _Ditolak/
  desember 2026/   ← bukti pemasukan & pengeluaran bulan ini
```

---

## 6. Cara memasang (± 20 menit)

1. Buat **Google Spreadsheet baru** dengan akun Google bendahara/pengurus. Email notifikasi dikirim ke akun ini.
2. Buka **Extensions › Apps Script**. Hapus isi `Code.gs`, lalu buat file berikut dan salin isinya dari folder `src/`:
   - Script (`+` › Script): `Config, Bulan, Drive, Pesan, Lapor, Verifikasi, Gaji, Otomasi, Dashboard, Setup, WhatsApp, Webhook`
   - HTML (`+` › HTML): `Lapor` dan `Dashboard`
   - ⚙️ *Project Settings* › centang *Show "appsscript.json"* › salin isi `appsscript.json`
   > Atau dengan terminal: `npm i -g @google/clasp`, `clasp login`, `clasp create --type sheets`, salin `src/*`, lalu `clasp push`.
3. Kembali ke spreadsheet dan muat ulang halaman. Klik menu **🏠 Iuran › 1. Setup awal**, lalu izinkan akses (Sheets, Drive, email).
4. Apps Script: **Deploy › New deployment › Web app**. Pilih *Execute as: Me*, *Who has access: Anyone*, lalu Deploy.
5. **🏠 Iuran › 2. Lihat link aplikasi**:
   - **Link formulir**: sematkan di deskripsi grup WA warga dan kirim ke security.
   - **Link dashboard**: simpan di HP bendahara (bisa ditambahkan ke layar utama).
6. Isi sheet `Pengaturan`, `Warga`, `Security`, `Pengeluaran Rutin` (hapus baris contoh).
7. Isi `Pengaturan › Saldo Awal` dengan saldo kas saat ini. Jika sheet bulan ini sudah terlanjur dibuat, ubah juga sel **B3**-nya.
8. **🏠 Iuran › Buat / sinkron sheet bulan ini**, lalu **Tes email notifikasi**.
9. Uji coba: isi formulir dari HP, buka dashboard › Verifikasi, lalu cek sheet bulan ini dan folder Drive.

**Setelah mengubah kode:** Deploy › Manage deployments › ✏️ › Version: *New version*. URL tetap sama.

### 6a. Tampilan aplikasi di HP (GitHub Pages)

Folder `docs/` berisi aplikasi yang sama dalam bentuk aplikasi web yang bisa dipasang di layar HP. Datanya tetap
disimpan di Google Sheets & Drive lewat Apps Script di atas.

1. Isi `docs/config.js` dengan URL aplikasi web Apps Script (berakhiran `/exec`).
2. Repository harus **publik** (GitHub gratis hanya menyediakan Pages untuk repository publik). Kode ini tidak berisi
   kata sandi atau kunci: kunci dashboard tersimpan di Apps Script, bukan di kode.
3. GitHub › **Settings › Pages** › *Source: Deploy from a branch* › Branch `main`, folder **`/docs`** › Save.
4. Isi `Pengaturan › URL Aplikasi Warga` dengan alamat Pages, mis. `https://akun.github.io/iuran-perumahan/`.
   Link di menu, pesan WA dan email otomatis memakai alamat ini.
5. **🏠 Iuran › Lihat link aplikasi**:
   - link warga → sematkan di grup; di HP pilih *Tambahkan ke Layar Utama* → ikon **Iuran**;
   - link dashboard → buka **sekali** di HP bendahara, lalu *Tambahkan ke Layar Utama* → ikon **Bendahara**.
     Kunci tersimpan di HP itu, dan dihapus dari alamat.
6. Jika sudah ada foto bukti sebelumnya: **🏠 Iuran › Buka foto bukti lama untuk warga**.

Pengaturan terkait: `Halaman Kas Warga` (YA/TIDAK), `Tampilkan Nama Warga` (default TIDAK, hanya nomor rumah).
Foto bukti yang terverifikasi dibagikan sebagai *siapa saja yang memiliki link dapat melihat*.

**Setelah mengubah `src/Lapor.html` atau `src/Dashboard.html`:** jalankan `sh pasang/buat.sh` (membuat ulang `pasang/` dan `docs/`).

---

## 7. Opsional: gateway WA (jika kelak ada nomor khusus)

Isi token lewat **🏠 Iuran › Opsional: gateway WA › Isi token Fonnte**, lalu pasang URL webhook yang tampil di menu link ke Fonnte. Setelah itu:
- pengingat, ucapan terima kasih, tagihan security, dan laporan terkirim **otomatis** (tombol manual tidak diperlukan lagi);
- slip gaji security terkirim otomatis setelah kasbon/pelunasan;
- warga juga bisa melapor dengan mengirim foto + `BAYAR A1-05` di grup (bot berada di grup), dan security dengan `CASH A1-05 150000`;
- bendahara bisa membalas `OK M0012` / `TOLAK M0012 alasan` dari WA. Ketik `BANTUAN` untuk daftar perintah.

Kosongkan token untuk kembali ke mode formulir.

---

## 8. Batasan

- **Verifikasi dana masuk tetap oleh bendahara.** Google tidak dapat membaca mutasi rekening.
  Pengembangan lanjutan: QRIS/virtual account atau layanan cek mutasi yang memanggil fungsi `verifikasi_()`.
- Tanpa gateway, WA dikirim dari HP bendahara satu per satu (sekali ketuk per pesan). Untuk perumahan
  dengan 100 rumah dan tingkat bayar wajar, biasanya hanya puluhan pesan per bulan.
- Kuota akun Gmail biasa: 100 email/hari (aplikasi ini memakai sekitar 1 email per laporan + 1 email harian)
  dan 90 menit trigger/hari. Untuk perumahan sangat besar, matikan *Notifikasi Bendahara Instan* dan andalkan rangkuman harian.
- Bayar dua kali di bulan yang sama (dicicil): nominal dijumlahkan, link menjadi "Bukti 1, Bukti 2".
- Kesalahan input gaji/kasbon dikoreksi manual: hapus baris terkait di sheet `Gaji Security` **dan** baris
  pengeluarannya di sheet bulan.
- Tombol "Kirim foto bukti" di halaman sukses memakai fitur berbagi HP. Fitur ini mungkin tidak tersedia di semua browser,
  karena halaman Apps Script berjalan di dalam bingkai (iframe). Jika tidak tersedia, tombol disembunyikan dan tombol teks WA tetap ada.
- Rapel beberapa bulan: satu laporan per bulan, atau satu laporan lalu dipecah oleh bendahara lewat Input Manual.

## 9. Pengujian

`tests/simulasi.js` menjalankan seluruh alur (formulir, lapor ke WA, verifikasi, sheet, gaji & kasbon security, tombol WA, email harian, mode gateway)
dengan tiruan layanan Google:
```bash
node tests/simulasi.js
```
