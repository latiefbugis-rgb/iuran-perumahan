// Simulasi alur dengan tiruan (mock) layanan Google Apps Script
const fs = require('fs'), vm = require('vm'), path = require('path');
const SRC = path.join(__dirname, '..', 'src');

/* ---------- Mock Spreadsheet ---------- */
function colNum(s) { let n = 0; for (const ch of s) n = n * 26 + ch.charCodeAt(0) - 64; return n; }
function a1(s) { const m = s.match(/^([A-Z]+)(\d+)?(?::([A-Z]+)(\d+)?)?$/); const c1 = colNum(m[1]), r1 = +(m[2] || 1); const c2 = m[3] ? colNum(m[3]) : c1; const r2 = m[4] ? +m[4] : (m[3] ? 1000 : r1); return [r1, c1, r2 - r1 + 1, c2 - c1 + 1]; }
class Rich { constructor(t, links) { this.t = t; this.links = links || []; } getText() { return this.t; } getRuns() { return this.links.length ? this.links.map(l => ({ getLinkUrl: () => l })) : [{ getLinkUrl: () => null }]; } }
let sheetId = 1;
class Sheet {
  constructor(name) { this.name = name; this.cells = {}; this.id = sheetId++; }
  getName() { return this.name; } getSheetId() { return this.id; }
  key(r, c) { return r + ',' + c; }
  get(r, c) { return this.cells[this.key(r, c)] || { v: '' }; }
  set(r, c, o) { this.cells[this.key(r, c)] = Object.assign({}, this.get(r, c), o); }
  getLastRow() { let m = 0; for (const k in this.cells) { const [r] = k.split(',').map(Number); const v = this.cells[k]; if ((v.v !== '' && v.v != null) || v.f) m = Math.max(m, r); } return m; }
  getRange(a, b, c, d) { if (typeof a === 'string') [a, b, c, d] = a1(a); return new Range(this, a, b, c || 1, d || 1); }
  getRangeList() { return chain(); }
  appendRow(row) { const r = this.getLastRow() + 1; row.forEach((v, i) => this.set(r, i + 1, { v: typeof v === 'string' && v[0] === "'" ? v.slice(1) : v })); }
  deleteRows() {} setFrozenRows() {} setColumnWidth() {}
}
class Range {
  constructor(sh, r, c, nr, nc) { Object.assign(this, { sh, r, c, nr, nc }); }
  each(fn) { const out = []; for (let i = 0; i < this.nr; i++) { const row = []; for (let j = 0; j < this.nc; j++) row.push(fn(this.r + i, this.c + j, i, j)); out.push(row); } return out; }
  getValues() { return this.each((r, c) => { const x = this.sh.get(r, c); return x.f ? 0 : x.v; }); }
  getValue() { return this.getValues()[0][0]; }
  setValues(v) { if (v.length !== this.nr || v.some(r => r.length !== this.nc)) throw new Error(`setValues: ukuran data ${v.length}x${v[0].length} ≠ rentang ${this.nr}x${this.nc}`); this.each((r, c, i, j) => this.sh.set(r, c, { v: typeof v[i][j] === 'string' && v[i][j][0] === "'" ? v[i][j].slice(1) : v[i][j], f: null, rich: null })); return this; }
  setValue(v) { return this.setValues([[v]]); }
  setFormula(f) { this.sh.set(this.r, this.c, { f, v: '' }); return this; }
  setFormulas(f) { if (f.length !== this.nr) throw new Error('setFormulas: ukuran salah'); this.each((r, c, i, j) => this.sh.set(r, c, { f: f[i][j], v: '' })); return this; }
  getRichTextValue() { const x = this.sh.get(this.r, this.c); return x.rich || new Rich(String(x.v || '')); }
  getRichTextValues() { return this.each((r, c) => { const x = this.sh.get(r, c); return x.rich || new Rich(String(x.v || '')); }); }
  setRichTextValue(rt) { this.sh.set(this.r, this.c, { rich: rt, v: rt.getText() }); return this; }
  setRichTextValues(v) { this.each((r, c, i, j) => this.sh.set(r, c, { rich: v[i][j], v: v[i][j].getText() })); return this; }
  clearContent() { this.each((r, c) => this.sh.set(r, c, { v: '', rich: null, f: null })); return this; }
}
function chain() { return new Proxy({}, { get: () => () => chain() }); }
['setFontWeight', 'setFontSize', 'setBackground', 'setFontColor', 'setNumberFormat', 'setFontStyle'].forEach(m => Range.prototype[m] = function () { return this; });
const ss = { sheets: [], getSheetByName(n) { return this.sheets.find(s => s.name === n) || null; }, insertSheet(n) { const s = new Sheet(n); this.sheets.push(s); return s; }, getSheets() { return this.sheets; }, getUrl() { return 'https://docs/ss'; }, getId() { return 'SSID'; }, deleteSheet() {} };

/* ---------- Mock lain ---------- */
const props = { SPREADSHEET_ID: 'SSID', WEBHOOK_TOKEN: 'tok', ADMIN_KEY: 'adm' }; // tanpa FONNTE_TOKEN = mode formulir
const emails = [];
const sent = [];
let fileSeq = 0; const files = {};
class Folder { constructor(n) { this.n = n; this.kids = {}; } getName() { return this.n; } getFoldersByName(n) { const k = this.kids[n]; return { hasNext: () => !!k, next: () => k }; } createFolder(n) { return this.kids[n] = new Folder(n); } createFile(b) { const id = 'F' + (++fileSeq); const f = { id, name: b.getName(), folder: this.n, getId: () => id, getUrl: () => 'https://drive.google.com/file/d/' + id + '/view', setName(n) { this.name = n; }, getName() { return this.name; }, getMimeType: () => 'image/jpeg', moveTo(fo) { this.folder = fo.n; }, setSharing() { this.publik = true; } }; files[id] = f; return f; } getUrl() { return 'https://drive/root'; } getId() { return 'ROOT'; } getFolders() { const l = Object.values(this.kids); let i = 0; return { hasNext: () => i < l.length, next: () => l[i++] }; } getFiles() { const l = Object.values(files).filter(f => f.folder === this.n); let i = 0; return { hasNext: () => i < l.length, next: () => l[i++] }; } }
const root = new Folder('root');
const ctx = {
  console,
  SpreadsheetApp: { openById: () => ss, getActiveSpreadsheet: () => ss, flush() {}, newRichTextValue() { const o = { t: '', l: [] }; return { setText(t) { o.t = t; return this; }, setLinkUrl(a, b, u) { o.l.push(u); return this; }, build: () => new Rich(o.t, o.l) }; } },
  PropertiesService: { getScriptProperties: () => ({ getProperty: k => props[k] || null, setProperty: (k, v) => { props[k] = v; }, deleteProperty: k => { delete props[k]; } }) },
  Utilities: {
    base64DecodeAny: 0,
    formatDate(d, tz, f) { const p = n => String(n).padStart(2, '0'); return f.replace('yyyy', d.getFullYear()).replace('MM', p(d.getMonth() + 1)).replace('dd', p(d.getDate())).replace('HH', p(d.getHours())).replace('mm', p(d.getMinutes())).replace(/\bM\b/, d.getMonth() + 1).replace(/\bd\b/, d.getDate()); },
    getUuid: () => 'uuid', sleep() {}, base64Encode: b => Buffer.from(String(b)).toString('base64'), computeDigest: (a, s) => s, DigestAlgorithm: {},
    newBlob: (d, t, n) => ({ getName: () => n, getContentType: () => t }), base64Decode: s => s,
  },
  UrlFetchApp: { fetch(url, o) { if (url.includes('fonnte.com/send')) { sent.push(o.payload); return { getResponseCode: () => 200, getContentText: () => '{"status":true}' }; } return { getResponseCode: () => 200, getBlob: () => { let n = 'x.jpg'; return { setName(x) { n = x; return this; }, getName: () => n, getContentType: () => 'image/jpeg' }; } }; } },
  DriveApp: { getFolderById: () => root, createFolder: () => root, getFileById: id => files[id], Access: {}, Permission: {} },
  CacheService: (() => { const c = {}; const o = { get: k => c[k], put: (k, v) => { c[k] = v; }, remove: k => { delete c[k]; } }; return { getScriptCache: () => o }; })(),
  MailApp: { sendEmail: o => emails.push(o) },
  Session: { getEffectiveUser: () => ({ getEmail: () => 'bendahara@contoh.id' }) },
  ScriptApp: { getService: () => ({ getUrl: () => 'https://script.google.com/macros/s/APP/exec' }) },
  HtmlService: { createTemplateFromFile: n => ({ evaluate: () => ({ page: n, setTitle() { return this; }, addMetaTag() { return this; } }) }), createHtmlOutput: h => ({ page: 'html', h }) },
  LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) },
  ContentService: { createTextOutput: t => ({ setMimeType() { return t; } }), MimeType: {} },
};
// Jam simulasi dikunci ke 13 Desember 2026 agar hasil uji tidak bergantung tanggal hari ini
const JamAsli = Date;
const TetapDate = class extends JamAsli { constructor(...a) { super(...(a.length ? a : [2026, 11, 13, 9])); } static now() { return new JamAsli(2026, 11, 13, 9).getTime(); } };
ctx.Date = TetapDate;
vm.createContext(ctx);
for (const f of fs.readdirSync(SRC).filter(f => f.endsWith('.gs'))) vm.runInContext(fs.readFileSync(path.join(SRC, f), 'utf8'), ctx, { filename: f });
const run = s => vm.runInContext(s, ctx);
let fails = 0;
const eq = (label, got, want) => { const ok = JSON.stringify(got) === JSON.stringify(want); if (!ok) fails++; console.log((ok ? '✓ ' : '✗ ') + label + (ok ? '' : `\n    got:  ${JSON.stringify(got)}\n    want: ${JSON.stringify(want)}`)); };

/* ---------- Data awal ---------- */
run(`(function(){
  const ss = getSS_();
  buatSheet_(ss, APP.SH.PENGATURAN, ['k','v','c'], SETTING_DEFAULTS, [], []);
  buatSheet_(ss, APP.SH.WARGA, ['Nama','Rumah','WA','PJ','Nom','Status','C'], [
    ['Andi','A1-10','081211110010','Pak Budi','','AKTIF',''],
    ['Bela','A1-02','6281211110002','Pak Budi','','AKTIF',''],
    ['Cici','B2-01','6281211110021','Pak Joko','200000','AKTIF',''],
    ['Dedi','A2-01','6281211110201','Pak Joko','','NONAKTIF',''],
  ], [], []);
  buatSheet_(ss, APP.SH.SECURITY, ['n','wa','gaji'], [['Pak Budi','6281200000001',2500000],['Pak Joko','6281200000002',2500000]], [], []);
  buatSheet_(ss, APP.SH.RUTIN, ['k','n','c'], [['Gaji security',2500000,'']], [], []);
  buatSheet_(ss, APP.SH.ANTRIAN, KOL_ANTRIAN, [], [], []);
  buatSheet_(ss, APP.SH.LOG, ['w','l','p','d'], [], [], []);
  _settingCache = null;
})()`);
const errMsg = fn => { try { fn(); return 'tanpa error'; } catch (e) { return e.message; } };
const bulan = run('namaBulan_()');
const foto = { name: 'a.jpg', type: 'image/jpeg', data: 'xxxx' };
const lapor = f => run(`apiLapor(${JSON.stringify(f)})`);

/* ---------- Unit: parsing ---------- */
eq('parseNominal', ['150000', '150.000', 'Rp150.000', '150rb', '150k', '1,5jt', '1.5jt', 'A1-05'].map(x => run(`parseNominal_(${JSON.stringify(x)})`)), [150000, 150000, 150000, 150000, 150000, 1500000, 1500000, 0]);
eq('rumahKey', run(`[rumahKey_('A1-05'), rumahKey_('a1 5'), rumahKey_('A15')]`), ['A|1|5', 'A|1|5', 'A|15']);
eq('urut rumah', run(`['B1-1','A1-10','A1-2','A2-1'].sort(bandingRumah_)`), ['A1-2', 'A1-10', 'A2-1', 'B1-1']);
eq('geserBulan', run(`[geserBulan_('januari 2027',-1), geserBulan_('desember 2026',1)]`), ['desember 2026', 'januari 2027']);
eq('linkWA', run(`linkWA_('0812 34', 'Halo *A*')`), 'https://wa.me/6281234?text=Halo%20*A*');

/* ---------- Halaman web ---------- */
eq('tanpa parameter → formulir', run(`doGet({parameter:{}})`).page, 'Lapor');
eq('URL valid hanya /macros/s/.../exec', run(`[urlValid_('https://script.google.com/macros/s/AKfy-1_x/exec'), urlValid_('https://script.google.com/macros/library/d/1Mx/1'), urlValid_('https://script.google.com/macros/s/AKfy/dev')]`), [true, false, false]);
eq('doGet mencatat URL web app', props.WEBAPP_URL, 'https://script.google.com/macros/s/APP/exec');
props.WEBAPP_URL = 'https://script.google.com/macros/s/BENAR/exec';
eq('URL tersimpan diutamakan di atas getService()', run('urlFormulir_()'), 'https://script.google.com/macros/s/BENAR/exec');
props.WEBAPP_URL = 'https://script.google.com/macros/s/APP/exec';
eq('key benar → dashboard', run(`doGet({parameter:{key:'adm'}})`).page, 'Dashboard');
eq('key salah → ditolak', run(`doGet({parameter:{key:'x'}})`).page, 'html');

/* ---------- Formulir publik ---------- */
const awal = run('apiFormAwal()');
eq('form: hanya rumah aktif, tanpa nama/WA', awal.rumah, [{ rumah: 'A1-02', nominal: 150000 }, { rumah: 'A1-10', nominal: 150000 }, { rumah: 'B2-01', nominal: 200000 }]);
eq('form: daftar security (tgl 13 → lewat gajian, wajib serah)', awal.security, [{ nama: 'Pak Budi', bolehTahan: false }, { nama: 'Pak Joko', bolehTahan: false }]);

const r1 = lapor({ pelapor: 'WARGA', rumah: 'a1-02', bulan, metode: 'TRANSFER', nominal: 150000, wa: '081211110002', file: foto });
eq('warga lapor transfer', [r1.id, r1.rumah, r1.metode], ['M0001', 'A1-02', 'TRANSFER']);
eq('lapor ke WA: link ke bendahara berisi no. laporan', [r1.waBendahara.startsWith('https://wa.me/6281234567890?text='), decodeURIComponent(r1.waBendahara).includes('M0001')], [true, true]);
eq('lapor ke WA: link bagikan ke grup', r1.waGrup.startsWith('https://wa.me/?text='), true);
eq('email notifikasi ke bendahara', [emails.length, emails[0].to, emails[0].subject.includes('M0001')], [1, 'bendahara@contoh.id', true]);
eq('email berisi link dashboard', emails[0].htmlBody.includes('?key=adm'), true);
eq('tanpa gateway: tidak ada WA terkirim', sent.length, 0);

const r2 = lapor({ pelapor: 'SECURITY', namaSecurity: 'Pak Joko', rumah: 'B2-01', bulan, metode: 'TRANSFER', nominal: 200000, file: foto });
eq('security lapor → metode dipaksa CASH', r2.metode, 'CASH');
lapor({ pelapor: 'WARGA', rumah: 'A1-10', bulan, metode: 'CASH', diterimaOleh: 'Pak Budi', nominal: 150000, file: foto });
eq('catatan tunai diserahkan', run(`bacaAntrian_('M0003').ket`), 'Tunai diserahkan ke Pak Budi');

eq('tolak: rumah tak terdaftar', errMsg(() => lapor({ rumah: 'Z9', bulan, nominal: 150000, file: foto })), 'Nomor rumah tidak terdaftar.');
eq('tolak: rumah nonaktif', errMsg(() => lapor({ rumah: 'A2-01', bulan, nominal: 150000, file: foto })), 'Nomor rumah tidak terdaftar.');
eq('tolak: tanpa foto', errMsg(() => lapor({ rumah: 'A1-02', bulan, nominal: 150000 })), 'Foto bukti wajib dilampirkan.');
eq('tolak: nominal', errMsg(() => lapor({ rumah: 'A1-02', bulan, nominal: 5, file: foto })), 'Nominal tidak valid.');
eq('tolak: bulan jauh', errMsg(() => lapor({ rumah: 'A1-02', bulan: 'januari 2020', nominal: 150000, file: foto })), 'Bulan iuran tidak valid.');
eq('tolak: tipe file', errMsg(() => lapor({ rumah: 'A1-02', bulan, nominal: 150000, file: { type: 'text/html', data: 'x' } })), 'Bukti harus berupa foto atau PDF.');
eq('tolak: security tanpa nama', errMsg(() => lapor({ pelapor: 'SECURITY', namaSecurity: 'Orang Lain', rumah: 'A1-02', bulan, nominal: 150000, file: foto })), 'Pilih nama security.');

// kode lapor
run(`getSS_().getSheetByName('Pengaturan').getRange(2,1,60,1).getValues().forEach((r,i)=>{ if(r[0]==='Perbarui Otomatis') getSS_().getSheetByName('Pengaturan').getRange(i+2,2).setValue('TIDAK'); }); _settingCache=null;`);
run(`getSS_().getSheetByName('Pengaturan').getRange(2,1,40,1).getValues().forEach((r,i)=>{ if(r[0]==='Kode Lapor') getSS_().getSheetByName('Pengaturan').getRange(i+2,2).setValue('mawar'); }); _settingCache=null;`);
eq('kode lapor wajib', errMsg(() => lapor({ rumah: 'A1-02', bulan, nominal: 150000, file: foto })).startsWith('Kode lapor salah'), true);
eq('kode lapor benar (huruf bebas)', lapor({ rumah: 'A1-02', bulan, nominal: 50000, kode: 'MAWAR', file: foto }).id, 'M0004');

// batas spam per rumah (5/jam): sudah 2 laporan A1-02 berhasil + 1 gagal kode (tidak dihitung)
lapor({ rumah: 'A1-02', bulan, nominal: 1000, kode: 'mawar', file: foto });
lapor({ rumah: 'A1-02', bulan, nominal: 1000, kode: 'mawar', file: foto });
lapor({ rumah: 'A1-02', bulan, nominal: 1000, kode: 'mawar', file: foto });
eq('batas 5 laporan/jam per rumah', errMsg(() => lapor({ rumah: 'A1-02', bulan, nominal: 1000, kode: 'mawar', file: foto })).startsWith('Terlalu banyak'), true);

// cek status
let st = run(`apiCekStatus('A1-02')`);
eq('cek status sebelum verifikasi', [st.sudah, st.menunggu.length], [false, 5]);

/* ---------- Dashboard ---------- */
eq('dashboard: key salah ditolak', errMsg(() => run(`apiAntrian('x')`)), 'Akses ditolak');
const v1 = run(`apiVerifikasi('adm', 'M0001', {})`);
eq('verifikasi → tombol WA terima kasih ke warga', [v1.tombol.length, v1.tombol[0].url.startsWith('https://wa.me/6281211110002?text=Terima%20kasih')], [1, true]);
run(`apiVerifikasi('adm', 'M0002', {})`);
const t1 = run(`apiTolak('adm', 'M0003', 'dana tidak ditemukan')`);
eq('tolak → tombol kabari pelapor (WA warga)', t1.tombol[0].url.startsWith('https://wa.me/6281211110010?text=Mohon%20maaf'), true);
eq('koreksi nominal saat verifikasi', run(`apiVerifikasi('adm', 'M0004', {nominal: 60000})`).pesan.includes('Rp60.000'), true);
['M0005', 'M0006', 'M0007'].forEach(id => run(`apiTolak('adm', '${id}', 'uji')`));

const sh = ss.getSheetByName(bulan);
eq('sheet: A1-02 = 150rb + 60rb (2 bukti)', [sh.get(10, 3).v, sh.get(10, 7).v, sh.get(10, 9).v], ['A1-02', 210000, 'Bukti 1, Bukti 2']);
eq('sheet: B2-01 CASH', [sh.get(12, 3).v, sh.get(12, 7).v, sh.get(12, 8).v], ['B2-01', 200000, 'CASH']);
eq('sheet: A1-10 belum (ditolak)', sh.get(11, 7).v, '');
st = run(`apiCekStatus('A1-02')`);
eq('cek status sesudah verifikasi', [st.sudah, st.nominal, st.menunggu.length], [true, 210000, 0]);

const im = run(`apiInputManual('adm', {jenis:'KELUAR', bulan:namaBulan_(), ket:'Gaji security', nominal:2500000, tanggal:'2026-12-10', file:{name:'k.jpg',type:'image/jpeg',data:'x'}})`);
eq('input manual pengeluaran', [im.pesan.startsWith('✅ Pengeluaran'), sh.get(10, 14).v, sh.get(10, 15).v], [true, 'Gaji security', 2500000]);

const P = run(`apiPesan('adm', namaBulan_())`);
eq('kirim WA: pengingat hanya yg belum bayar', P.pengingat.map(x => x.rumah), ['A1-10']);
eq('kirim WA: pesan pengingat berisi link formulir', decodeURIComponent(P.pengingat[0].url).includes('https://script.google.com/macros/s/APP/exec'), true);
eq('kirim WA: pengumuman ke pilihan grup', P.pengumuman.url.startsWith('https://wa.me/?text='), true);
eq('kirim WA: tagihan security', P.security.map(s => [s.nama, s.jumlah, !!s.url]), [['Pak Budi', 1, true], ['Pak Joko', 0, false]]);
eq('kirim WA: laporan memuat pengeluaran', P.laporan.teks.includes('Gaji security'), true);
eq('aksi gateway ditolak bila tidak aktif', errMsg(() => run(`apiAksi('adm','pengingat')`)).startsWith('Gateway WA tidak aktif'), true);

/* ---------- Otomasi harian (tanpa gateway) ---------- */
props.SEQ_DUMMY = 1;
lapor({ rumah: 'A1-10', bulan, nominal: 150000, kode: 'mawar', file: foto }); // 1 laporan menunggu
const nEmail = emails.length;
run(`jalankanHarian()`);
const hariIni = 13;
eq('harian: 1 email ringkasan tugas (antrian menunggu)', [emails.length - nEmail, emails.at(-1).htmlBody.includes('1 laporan menunggu verifikasi')], [1, true]);
eq('harian: dijalankan sekali per hari', (run(`jalankanHarian()`), emails.length - nEmail), 1);
eq('harian: tanpa error', run(`getSS_().getSheetByName('Log').getRange(2,2,getSS_().getSheetByName('Log').getLastRow()-1,1).getValues().filter(r=>r[0]==='ERROR').length`), 0);
// paksa skenario tanggal 1 & tanggal pengingat
const RealDate = Date;
ctx.Date = class extends RealDate { constructor(...a) { super(...(a.length ? a : [2027, 0, 1, 8])); } static now() { return new RealDate(2027, 0, 1, 8).getTime(); } };
run(`jalankanHarian_()`);
const em = emails.at(-1).htmlBody;
eq('tgl 1: sheet januari 2027 dibuat, dana awal dari desember', ss.getSheetByName('januari 2027').get(3, 2).f, "='desember 2026'!B6");
eq('tgl 1: email berisi laporan, pengumuman, pencairan, pengingat', ['Laporan kas desember 2026', 'Pengumuman iuran', 'Pencairan', 'Jadwal pengingat'].map(x => em.includes(x)), [true, true, true, true]);
ctx.Date = TetapDate;


/* ---------- Gaji & kasbon security ---------- */
const RealDate2 = Date;
const setTanggal = (y, m, d) => { ctx.Date = class extends RealDate2 { constructor(...a) { super(...(a.length ? a : [y, m - 1, d, 9])); } static now() { return new RealDate2(y, m - 1, d, 9).getTime(); } }; };
const C = ctx.CacheService.getScriptCache();
['A|1|2', 'A|1|10', 'B|2|1', 'all'].forEach(k => C.put(k === 'all' ? 'lapor_all' : 'lapor_' + k, '0'));
const aksiGaji = f => run(`apiGajiAksi('adm', ${JSON.stringify(f)})`);
const rekap = (nama, per) => run(`rekapSatu_('${nama}', '${per}')`);
const jan = 'januari 2027', feb = 'februari 2027';

setTanggal(2027, 1, 2);
eq('tgl 2: security boleh menahan tunai', run('apiFormAwal()').security[0].bolehTahan, true);
const g1 = lapor({ kode: 'mawar', pelapor: 'SECURITY', namaSecurity: 'Pak Budi', tunai: 'TAHAN', rumah: 'A1-10', bulan: jan, nominal: 150000, file: foto });
eq('security tahan tunai → tercatat TAHAN', [g1.tunai, run(`bacaAntrian_('${g1.id}').pemegang`)], ['TAHAN', 'Pak Budi']);
eq('lapor security → teks WA menyebut ditahan sebagai gaji', decodeURIComponent(g1.waGrup).includes('ditahan sebagai pengambilan awal gaji'), true);
const g2 = lapor({ kode: 'mawar', pelapor: 'WARGA', rumah: 'B2-01', bulan: jan, metode: 'CASH', diterimaOleh: 'Pak Joko', nominal: 200000, file: foto });
eq('warga tunai ke security → pemegang = security', run(`bacaAntrian_('${g2.id}').pemegang`), 'Pak Joko');

setTanggal(2027, 1, 3);
const k1 = aksiGaji({ aksi: 'KASBON', nama: 'Pak Budi', nominal: 300000, tanggal: '2027-01-03', ket: 'berobat' });
eq('kasbon dicatat + tombol rincian WA ke security', [k1.pesan.includes('Kasbon Pak Budi Rp300.000'), k1.tombol[0].url.startsWith('https://wa.me/6281200000001')], [true, true]);
eq('lunasi ditolak bila masih ada tunai belum diverifikasi', errMsg(() => aksiGaji({ aksi: 'PELUNASAN', nama: 'Pak Budi', periode: jan, nominal: '' })).includes(g1.id), true);

const vg1 = run(`apiVerifikasi('adm', '${g1.id}', {})`);
eq('verifikasi tunai ditahan → pesan potong gaji', vg1.pesan.includes('Ditahan Pak Budi sebagai pengambilan gaji januari 2027'), true);
const antri2 = run(`apiAntrian('adm')`).find(a => a.id === g2.id);
eq('dashboard: default tunai warga→security di tgl 3 = TAHAN', antri2.tunai, 'TAHAN');
run(`apiVerifikasi('adm', '${g2.id}', ${JSON.stringify({ pemegang: antri2.pemegang, tunai: antri2.tunai })})`);

let rb = rekap('Pak Budi', jan);
eq('rekap Budi: 2.500.000 − kasbon 300.000 − tunai 150.000', [rb.kasbon, rb.tahan, rb.sisa, rb.lunas], [300000, 150000, 2050000, false]);
const shJ = ss.getSheetByName(jan);
const keluarJ = () => { const out = []; for (let r = 10; r < 30; r++) { const k = shJ.get(r, 14).v; if (k) out.push([k, shJ.get(r, 15).v]); } return out; };
eq('sheet januari: iuran A1-10 tetap tercatat masuk', [shJ.get(11, 3).v, shJ.get(11, 7).v, shJ.get(11, 8).v], ['A1-10', 150000, 'CASH']);
eq('sheet januari: pengeluaran kasbon & tunai diambil', keluarJ().map(x => x[1]), [300000, 150000, 200000]);

setTanggal(2027, 1, 6);
const lb = aksiGaji({ aksi: 'PELUNASAN', nama: 'Pak Budi', periode: jan, nominal: '', tanggal: '2027-01-06' });
rb = rekap('Pak Budi', jan);
eq('tgl 6: pelunasan sisa 2.050.000 → LUNAS', [lb.pesan.includes('Dibayar Rp2.050.000'), rb.lunas, rb.sisa, rb.sudahDiterima], [true, true, 0, 2500000]);
eq('lunasi dua kali ditolak', errMsg(() => aksiGaji({ aksi: 'PELUNASAN', nama: 'Pak Budi', periode: jan, nominal: '' })).includes('sudah dilunasi'), true);
eq('total pengeluaran gaji Budi Januari = gaji penuh', keluarJ().filter(x => x[0].startsWith('Gaji security Pak Budi')).reduce((t, x) => t + x[1], 0), 2500000);

// Joko: kasbon melebihi gaji, dibayar 0 → kelebihan dipotong bulan depan
aksiGaji({ aksi: 'KASBON', nama: 'Pak Joko', nominal: 2800000, tanggal: '2027-01-05', ket: 'darurat' });
let rj = rekap('Pak Joko', jan);
eq('rekap Joko: tunai 200rb + kasbon 2,8jt → sisa −500.000', rj.sisa, -500000);
aksiGaji({ aksi: 'PELUNASAN', nama: 'Pak Joko', periode: jan, nominal: '', tanggal: '2027-01-06' });
eq('kelebihan dibawa: Februari Joko potongan 500.000', [rekap('Pak Joko', feb).bawaan, rekap('Pak Joko', feb).sisa], [500000, 2000000]);

setTanggal(2027, 1, 8);
eq('tgl 8: security wajib serah', run('apiFormAwal()').security[0].bolehTahan, false);
C.put('lapor_A|1|2', '0');
const g3 = lapor({ kode: 'mawar', pelapor: 'SECURITY', namaSecurity: 'Pak Budi', tunai: 'TAHAN', rumah: 'A1-02', bulan: jan, nominal: 150000, file: foto });
eq('tgl 8: pilihan TAHAN dipaksa SERAH', g3.tunai, 'SERAH');
const vg3 = run(`apiVerifikasi('adm', '${g3.id}', {})`);
eq('verifikasi: uang diserahkan ke bendahara, gaji tidak berubah', [vg3.pesan.includes('diserahkan Pak Budi ke bendahara'), keluarJ().length], [true, 5]);

setTanggal(2027, 1, 20);
aksiGaji({ aksi: 'KASBON', nama: 'Pak Budi', nominal: 250000, tanggal: '2027-01-20' });
eq('kasbon sesudah lunas → masuk periode Februari', [rekap('Pak Budi', feb).kasbon, rekap('Pak Budi', feb).sisa], [250000, 2250000]);

setTanggal(2027, 2, 2);
aksiGaji({ aksi: 'PENGEMBALIAN', nama: 'Pak Joko', nominal: 200000, tanggal: '2027-02-02', ket: 'cicil kasbon' });
eq('pengembalian menambah sisa gaji', rekap('Pak Joko', feb).sisa, 2200000);
const shF = ss.getSheetByName(feb);
eq('pengembalian = pengeluaran negatif (kas bertambah)', shF.get(10, 15).v, -200000);
const gj = run(`apiGaji('adm', '${feb}')`);
eq('apiGaji: link slip WA', gj.list[0].slip.startsWith('https://wa.me/6281200000001?text='), true);
eq('slip gaji memuat potongan', decodeURIComponent(gj.list[1].slip).includes('Potongan bulan lalu'), true);
eq('laporan kas: baris gaji digabung per security (termasuk kasbon 20 Jan untuk periode Feb)', run(`teksRingkasan_(ringkasanPasti_('${jan}'))`).includes('Gaji security Pak Budi Rp2.750.000'), true);
eq('pencairan: memuat sisa gaji security', run(`teksPencairan_('${feb}')`).includes('Sisa gaji security dibayar tgl 6'), true);
// Kasbon gaji bulan depan yang diambil lebih awal (mis. gaji Maret diambil awal Februari)
const mar = 'maret 2027';
const nKeluarF = ss.getSheetByName(feb).getLastRow();
const km = aksiGaji({ aksi: 'KASBON', nama: 'Pak Joko', nominal: 500000, tanggal: '2027-02-03', periode: mar, ket: 'gaji maret diambil awal' });
eq('kasbon periode pilihan: dipotong dari gaji Maret, bukan Februari', [km.pesan.includes('periode maret 2027'), rekap('Pak Joko', mar).kasbon, rekap('Pak Joko', feb).sisa], [true, 500000, 2200000]);
eq('kasbon periode pilihan: uang keluar tercatat di sheet Februari', ss.getSheetByName(feb).getLastRow() >= nKeluarF && run(`ringkasanPasti_('${feb}')`).keluar.some(k => /kasbon periode maret 2027/.test(k.keterangan || k.ket || '')), true);
eq('kasbon periode pilihan: bulan sebelum tanggal kasbon ditolak', errMsg(() => aksiGaji({ aksi: 'KASBON', nama: 'Pak Joko', nominal: 1000, tanggal: '2027-02-03', periode: jan })).includes('sebelum tanggal kasbon'), true);
eq('kasbon periode pilihan: periode yang sudah lunas ditolak', errMsg(() => aksiGaji({ aksi: 'KASBON', nama: 'Pak Budi', nominal: 1000, tanggal: '2027-01-03', periode: jan })).includes('sudah lunas'), true);
setTanggal(2027, 2, 6);
props.HARIAN_TERAKHIR = '';
const nE = emails.length;
run('jalankanHarian()');
eq('tgl 6: email gajian security', emails.length > nE && emails.at(-1).htmlBody.includes('Gajian security hari ini'), true);
ctx.Date = TetapDate;

/* ---------- Aplikasi web (PWA): API JSON & halaman Kas Warga ---------- */
const rpc = (fn, args) => JSON.parse(run(`doPost(${JSON.stringify({ parameter: {}, postData: { contents: JSON.stringify({ rpc: fn, args }) } })})`));
eq('rpc publik: apiFormAwal', rpc('apiFormAwal', []).ok, true);
eq('rpc bendahara tanpa kunci ditolak', rpc('apiAwal', ['salah']), { ok: false, error: 'Akses ditolak' });
eq('rpc bendahara dengan kunci', rpc('apiAwal', ['adm']).ok, true);
eq('rpc fungsi internal tidak bisa dipanggil', [rpc('verifikasi_', ['M0001']).ok, rpc('constructor', []).ok, rpc('toString', []).ok], [false, false, false]);
eq('webhook gateway tetap butuh token', run(`doPost({parameter:{}, postData:{contents:'{"message":"OK M1"}'}})`), '{"ok":false,"error":"unauthorized"}');
const kas = rpc('apiKasPublik', [feb]).data;
eq('kas warga: ringkasan bulan', [kas.bulan, kas.rumah.length, kas.sisa === kas.danaAwal + kas.pemasukan - kas.pengeluaran || kas.sisa === 0], [feb, 3, true]);
eq('kas warga: tanpa nomor WA & tanpa nama (default)', JSON.stringify(kas).includes('62812111') || kas.rumah.some(r => r.nama), false);
eq('kas warga: daftar bulan terbaru dulu', kas.daftarBulan[0], run('daftarSheetBulan_()').slice(-1)[0]);
const kasJan = rpc('apiKasPublik', ['januari 2027']).data;
eq('kas warga: id foto bukti pemasukan', kasJan.rumah.filter(r => r.nominal > 0).every(r => r.bukti.length > 0 && r.bukti.every(id => /^F\d+$/.test(id))), true);
eq('kas warga: pengeluaran ikut tampil', kasJan.keluar.length > 0, true);
eq('foto bukti terarsip dibuka untuk warga', Object.values(files).filter(f => /2027/.test(f.folder)).every(f => f.publik), true);
run(`_settingCache = null; getSS_().getSheetByName(APP.SH.PENGATURAN).appendRow(['Halaman Kas Warga','TIDAK','']); _settingCache = null; CacheService.getScriptCache().put('kas_januari_2027', '')`);
eq('halaman kas bisa dimatikan', rpc('apiKasPublik', ['januari 2027']).data, { nonaktif: true });
run(`getSS_().getSheetByName(APP.SH.PENGATURAN).appendRow(['URL Aplikasi Warga','https://akun.github.io/iuran-perumahan','']); _settingCache = null`);
eq('link formulir & dashboard memakai aplikasi GitHub Pages', run('[urlFormulir_(), urlDashboard_()]'), ['https://akun.github.io/iuran-perumahan/', 'https://akun.github.io/iuran-perumahan/admin.html#key=adm']);
eq('menu buka foto bukti lama', run('bagikanBuktiLama_()') >= 0, true);

eq('tanggal pengingat terbaca walau diubah Sheets jadi tanggal', run(`[daftarTanggal_('1,3,5'), daftarTanggal_(new Date(2005, 2, 1)), daftarTanggal_(5)]`), [[1, 3, 5], [1, 3, 5], [5]]);

/* ---------- Bayar di muka (beberapa bulan sekaligus) ---------- */
{
  const b0 = 'mei 2027', b1 = 'juni 2027', b2 = 'juli 2027', b3 = 'agustus 2027';
  const h = run(`apiInputManual('adm', ${JSON.stringify({ jenis: 'MASUK', rumah: 'B2-01', nominal: 600000, metode: 'TRANSFER', bulan: b0, jumlahBulan: 3 })})`);
  eq('bayar 3 bulan: pesan lunas di muka', h.pesan.includes('Lunas di muka sampai ' + b2), true);
  eq('bayar 3 bulan: uang masuk di bulan bayar saja', run(`ringkasanBulan_('${b0}').sudah.some(x => x.rumah === 'B2-01' && x.nominal >= 600000)`), true);
  run(`denganKunci_(() => pastikanSheetBulan_('${b1}'))`);
  run(`denganKunci_(() => pastikanSheetBulan_('${b3}'))`);
  const r1 = run(`ringkasanBulan_('${b1}')`);
  eq('bulan berikutnya: lunas di muka, bukan belum bayar', [r1.dimuka.map(x => x.rumah), r1.belum.some(x => x.rumah === 'B2-01'), r1.dimuka[0].sampai], [['B2-01'], false, b2]);
  eq('lewat masa di muka: kembali belum bayar', run(`ringkasanBulan_('${b3}').belum.some(x => x.rumah === 'B2-01')`), true);
  run(`CacheService.getScriptCache().put('kas_${b1.replace(' ', '_')}', ''); _settingCache = null`);
  run(`getSS_().getSheetByName(APP.SH.PENGATURAN).appendRow(['Halaman Kas Warga','YA','']); _settingCache = null`);
  const kas1 = run(`apiKasPublik('${b1}')`);
  eq('kas warga: tanda lunas di muka', (kas1.rumah || []).find(x => x.rumah === 'B2-01').dimuka, b2);
  eq('pengingat tidak dikirim ke rumah lunas di muka', run(`apiPesan('adm', '${b1}').pengingat.some(x => x.rumah === 'B2-01')`), false);
  eq('periode di pesan WA', run(`periodeTeks_({ bulan: 'desember 2026', jumlahBulan: 3 })`), 'desember 2026 s/d februari 2027 (3 bulan)');
  run(`shDimuka_().appendRow(["'A1-10", 'januari 2020', 'desember 2020', 0, '', 'impor', '']); _dimukaCache = null`);
  eq('baris impor manual terbaca', !!run(`dimukaUntuk_('a1-10', 'juni 2020')`), true);
  run(`shDimuka_().appendRow(['C9', new Date(2021, 0, 1), new Date(2021, 11, 1), 0, '', 'tanggal', '']); _dimukaCache = null`);
  eq('bulan berupa tanggal tetap terbaca', run(`dimukaUntuk_('C9', 'maret 2021').sampaiTeks`), 'desember 2021');
}

/* ---------- Beberapa foto, tanda LUNAS DI MUKA, rekap setahun ---------- */
{
  const bm = 'mei 2027', b1 = 'juni 2027';
  // tanda di sheet bulanan untuk rumah lunas di muka (B2-01, dari uji bayar di muka)
  const shJun = `getSS_().getSheetByName('${b1}')`;
  const barisB2 = run(`barisRumah_(${shJun}, 'B2-01')`);
  eq('sheet bulanan: tanda LUNAS DI MUKA di kolom Metode', run(`${shJun}.getRange(${barisB2}, APP.M.C_METODE).getValue()`), 'LUNAS DI MUKA s/d juli 2027');
  eq('tanda tidak menambah pemasukan', run(`ringkasanBulan_('${b1}').pemasukan`), 0);
  run(`shDimuka_().appendRow(["'A1-02", 'juni 2027', 'juni 2027', 0, '', 'uji', '']); _dimukaCache = null; sinkronWarga_('${b1}')`);
  const barisA1 = run(`barisRumah_(${shJun}, 'A1-02')`);
  eq('sinkron menandai baris baru dari sheet Bayar di Muka', run(`${shJun}.getRange(${barisA1}, APP.M.C_METODE).getValue()`), 'LUNAS DI MUKA s/d juni 2027');
  run(`catatPemasukan_('${b1}', { rumah: 'A1-02', nominal: 150000, metode: 'TRANSFER', tanggal: new Date() })`);
  eq('bayar di bulan bertanda: metode diganti, bukan digabung', run(`${shJun}.getRange(${barisA1}, APP.M.C_METODE).getValue()`), 'TRANSFER');

  // beberapa foto (kosongkan batas laporan per jam)
  run(`CacheService.getScriptCache().remove('lapor_A|1|10'); CacheService.getScriptCache().remove('lapor_all')`);
  const r = lapor({ pelapor: 'WARGA', rumah: 'A1-10', bulan: bm, metode: 'TRANSFER', nominal: 150000, files: [foto, foto, foto], kode: 'mawar' });
  const q = run(`bacaAntrian_('${r.id}')`);
  eq('lapor 3 foto: 3 file tersimpan di antrian', [q.fileId.split(',').length, q.link.split(' ').length], [3, 3]);
  eq('dashboard: 3 pratinjau', run(`apiAntrian('adm').find(x => x.id === '${r.id}').links.length`), 3);
  run(`apiVerifikasi('adm', '${r.id}', {})`);
  const shMei = `getSS_().getSheetByName('${bm}')`;
  eq('verifikasi: 3 link bukti di sheet', run(`ambilLinks_(${shMei}.getRange(barisRumah_(${shMei}, 'A1-10'), APP.M.C_LINK)).length`), 3);
  eq('lebih dari 5 foto ditolak', errMsg(() => lapor({ pelapor: 'WARGA', rumah: 'A1-10', bulan: bm, metode: 'TRANSFER', nominal: 150000, files: [foto, foto, foto, foto, foto, foto], kode: 'mawar' })), 'Maksimal 5 foto per laporan.');
  const lama = lapor({ pelapor: 'WARGA', rumah: 'A1-10', bulan: bm, metode: 'TRANSFER', nominal: 150000, file: foto, kode: 'mawar' });
  eq('formulir lama (satu file) tetap diterima', typeof lama.id, 'string');
  run(`apiTolak('adm', '${lama.id}', 'uji')`);
  run(`apiInputManual('adm', ${JSON.stringify({ jenis: 'KELUAR', ket: 'Perbaikan lampu', nominal: 50000, metode: 'CASH', bulan: bm, files: [foto, foto] })})`);
  eq('pengeluaran 2 foto', run(`(() => { const sh = ${shMei}; const r = barisTerakhir_(sh, APP.M.E_KET); return [sh.getRange(r, APP.M.E_KET).getValue(), ambilLinks_(sh.getRange(r, APP.M.E_LINK)).length]; })()`), ['Perbaikan lampu', 2]);

  // rekap setahun
  run(`CacheService.getScriptCache().remove('rekap_2027')`);
  const rk = run(`apiRekapTahun(2027)`);
  const b2 = rk.rumah.find(x => x.rumah === 'B2-01');
  eq('rekap: mei lunas, juni-juli lunas di muka, agustus tidak', [b2.s[4], b2.s[5], b2.s[6], b2.s[7] === 'M'], ['L', 'M', 'M', false]);
  eq('rekap: tanpa WA dan tanpa nama (pengaturan TIDAK)', [JSON.stringify(rk).includes('0812'), b2.nama], [false, '']);
  eq('rekap: tahun tidak dikenal → tahun berjalan', run(`apiRekapTahun(1999).tahun`), run('parseBulan_(namaBulan_()).y'));
  eq('rekap lewat RPC publik', rpc('apiRekapTahun', [2027]).ok, true);
}

/* ---------- Keamanan: fungsi internal tidak dapat dipanggil dari halaman ---------- */
const publik = Object.keys(ctx).length ? run(`Object.getOwnPropertyNames(this).filter(n => typeof this[n] === 'function' && /^[a-z]/.test(n) && !n.endsWith('_') && !Object.prototype.hasOwnProperty.call(globalThis, n))`) : [];
eq('fungsi publik hanya entri & API', publik.filter(n => !/^(api|doGet|doPost|onOpen|jalankanHarian|setupAwal|tampilkanLink|isiTokenFonnte|menu)/.test(n)), []);

/* ---------- Mode gateway (opsional) masih berfungsi ---------- */
props.FONNTE_TOKEN = 'ft';
const post = d => run(`doPost(${JSON.stringify({ parameter: { token: 'tok' }, postData: { contents: JSON.stringify(d) } })})`);
post({ sender: '120363@g.us', member: '6281211110010', message: 'BAYAR A1-10', url: 'https://media/9.jpg', inboxid: 'g1' });
const tungguGw = run(`daftarMenunggu_().map(a=>a.id+' '+a.rumah)`);
eq('gateway: bukti dari grup masuk antrian', tungguGw.length, 2);
post({ sender: '6281234567890', message: 'OK ' + tungguGw[1].split(' ')[0], inboxid: 'g2' });
eq('gateway: OK via WA + terima kasih otomatis', sent.some(s => s.target === '6281211110010' && s.message.startsWith('Terima kasih')), true);
eq('gateway: tombol WA manual tidak diperlukan', run(`tombolSesudah_('${tungguGw[1].split(' ')[0]}')`), []);

// Sel periode yang terbaca sebagai tanggal oleh Sheets (mis. "Desember 2026") tetap dikenali
run(`shGaji_().appendRow([new Date(2027, 4, 6), new Date(2027, 4, 1), 'Pak Budi', 'PELUNASAN', 2500000, 'impor', 'IMPOR', '', 'Impor'])`);
eq('periode berupa sel tanggal tetap dihitung lunas', run(`sudahLunas_('Pak Budi', 'mei 2027')`), true);
eq('periode kasbon baru ditulis sebagai teks', run(`(() => { catatKasbon_('Pak Joko', 1000, new Date(2027, 5, 2), 'uji', null, 'uji'); const r = shGaji_().getLastRow(); return shGaji_().getRange(r, 2).getValue(); })()`), 'juni 2027');
// Tagihan per rumah
setTanggal(2027, 2, 10);
{
  const tg = run(`apiTunggakan('adm')`);
  const konsisten = tg.list.every(x => x.totalTagihan === x.bulanBelum.length * x.iuran && x.bulanBelum.length > 0);
  eq('apiTunggakan: total = jumlah bulan belum × iuran, terbanyak di atas', [konsisten, tg.list.every((x, i) => !i || tg.list[i - 1].totalTagihan >= x.totalTagihan)], [true, true]);
  eq('apiTunggakan: tidak memuat rumah tanpa tagihan', tg.total === tg.list.reduce((s, x) => s + x.totalTagihan, 0), true);
  const x = tg.list.find(t => t.wa);
  eq('apiTunggakan: pesan WA berisi rincian bulan & total', x ? decodeURIComponent(x.wa).includes('Total: ') && x.bulanBelum.every(b => decodeURIComponent(x.wa).includes(b)) : 'tak ada WA', true);
  const rumahT = tg.list[0] ? tg.list[0].rumah : 'A1-01';
  const cs = run(`apiCekStatus('${rumahT}')`);
  eq('cek status: memuat riwayat & tagihan yang sama dengan daftar bendahara', [Array.isArray(cs.tagihan.riwayat), cs.tagihan.totalTagihan], [true, tg.list[0] ? tg.list[0].totalTagihan : 0]);
  eq('cek status: tidak memuat nomor WA', JSON.stringify(cs.tagihan).includes('62812'), false);
  eq('riwayat: bulan terbaru di atas, tidak melewati bulan ini', cs.tagihan.riwayat.length ? cs.tagihan.riwayat[0].bulan === 'februari 2027' || run(`idxBulan_('${cs.tagihan.riwayat[0].bulan}') <= idxBulan_('februari 2027')`) : true, true);
}
{
  const t = run(`tagihanRumah_({ key: 'x', rumah: 'X-1', nominal: 100 }, { bulanIni: 'maret 2027', bulanList: ['januari 2027', 'februari 2027', 'maret 2027'],
    data: { x: { 'januari 2027': { nominal: 0 }, 'februari 2027': { nominal: 100, tgl: '02/02/2027', metode: 'CASH' }, 'maret 2027': { nominal: 0 } } } })`);
  eq('tagihan: tunggakan Januari + bulan ini Maret = 2 × iuran', [t.tunggakan, t.belumBulanIni, t.totalTunggakan, t.totalTagihan, t.riwayat.map(r => r.status).join('')], [['januari 2027'], true, 100, 200, 'BLB']);
}
// Jabatan: petugas kebersihan dicatat dengan label sesuai jabatan
run(`getSS_().getSheetByName(APP.SH.SECURITY).appendRow(['Dg. Juma', '', 1150000, 'Petugas Kebersihan'])`);
eq('label gaji mengikuti jabatan', run(`labelGaji_('Dg. Juma', 'kasbon')`), 'Gaji petugas kebersihan Dg. Juma (kasbon)');
eq('jabatan kosong = security', run(`labelGaji_('Pak Budi', 'x')`), 'Gaji security Pak Budi (x)');
// Laporan petugas sampah
{
  const foto = [{ name: 'a.jpg', type: 'image/jpeg', data: 'QUJD' }];
  let err = ''; try { run(`apiLaporSampah(${JSON.stringify({ pelapor: 'Pak Bahri', kode: 'mawar', files: [] })})`); } catch (e) { err = e.message; }
  eq('sampah: foto wajib', /wajib/.test(err), true);
  const r1 = run(`apiLaporSampah(${JSON.stringify({ pelapor: 'Pak Bahri', kode: 'mawar', catatan: 'truk kelurahan', files: foto })})`);
  run(`apiLaporSampah(${JSON.stringify({ pelapor: 'Pak Erick', kode: 'mawar', files: foto })})`);
  eq('sampah: balasan berisi waktu & teks WA', [!!r1.waktu, /Petugas sampah datang/.test(r1.teksWA), /^https:\/\/wa\.me/.test(r1.waGrup)], [true, true, true]);
  C.remove && C.remove('sampah_' + run('namaBulan_()').replace(/\s+/g, '_'));
  const rk = run(`apiSampah('')`);
  eq('sampah: rekap bulan ini (2 laporan, 1 hari)', [rk.jumlah, rk.jumlahHari, rk.list[0].pelapor], [2, 1, 'Pak Erick']);
  eq('sampah: teks salin berisi jumlah hari', /Kedatangan: \*1 hari\*/.test(rk.teks), true);
}
// Ubah data warga dari dashboard
{
  const d = run(`apiWargaDaftar('adm')`);
  const w = d.warga.find(x => x.status === 'AKTIF');
  run(`apiWargaSimpan('adm', '${w.rumah}', ${JSON.stringify({ nominal: 160000, pj: w.pj, status: 'AKTIF', wa: '', catatan: 'bayar lebih' })})`);
  eq('ubah warga: nominal baru dipakai', run(`cariWarga_('${w.rumah}').nominal`), 160000);
  let err = ''; try { run(`apiWargaSimpan('adm', '${w.rumah}', {nominal: 0, status: 'AKTIF'})`); } catch (e) { err = e.message; }
  eq('ubah warga: aktif tanpa nominal ditolak', /NONAKTIF/.test(err), true);
  let err2 = ''; try { run(`apiWargaSimpan('salah', '${w.rumah}', {nominal: 1000})`); } catch (e) { err2 = e.message; }
  eq('ubah warga: butuh kunci dashboard', err2 !== '', true);
}
// Pembaruan otomatis dari GitHub (fetch & Apps Script API ditiru)
{
  const fs = require('fs'), log = [], asliFetch = ctx.UrlFetchApp.fetch, asliDigest = ctx.Utilities.computeDigest;
  const berkas = { 'Kode.gs': fs.readFileSync('pasang/Kode.gs', 'utf8'), 'Lapor.html': '<p>l</p>', 'Dashboard.html': '<p>d</p>', 'appsscript.json': fs.readFileSync('pasang/appsscript.json', 'utf8') };
  ctx.ScriptApp.getScriptId = () => 'SID'; ctx.ScriptApp.getOAuthToken = () => 'TOK';
  ctx.Utilities.computeDigest = (a, t) => Array.from(require('crypto').createHash('sha256').update(t).digest());
  const res = (c, t) => ({ getResponseCode: () => c, getContentText: () => t });
  ctx.UrlFetchApp.fetch = (url, o) => {
    const m = url.match(/pasang\/([^?]+)/);
    if (m) return res(200, berkas[m[1]]);
    log.push((o.method || 'get').toUpperCase() + ' ' + url.replace('https://script.googleapis.com/v1/projects/', '') + (o.payload ? ' ' + o.payload.slice(0, 80) : ''));
    if (/\/versions$/.test(url)) return res(200, '{"versionNumber":7}');
    if (/\/deployments\?/.test(url)) return res(200, JSON.stringify({ deployments: [
      { deploymentId: 'HEAD', deploymentConfig: { description: '' }, entryPoints: [{ entryPointType: 'WEB_APP' }] },
      { deploymentId: 'WEB1', deploymentConfig: { versionNumber: 4, description: 'Iuran web' }, entryPoints: [{ entryPointType: 'WEB_APP' }] },
      { deploymentId: 'LIB1', deploymentConfig: { versionNumber: 1, description: 'Iuran v1' }, entryPoints: [{ entryPointType: 'LIBRARY' }] }] }));
    return res(200, '{}');
  };
  const r = run('perbaruiDariGitHub_(false)');
  eq('perbarui: isi proyek diganti, versi baru dibuat', [r.berubah, r.versi, log[0].startsWith('PUT SID/content'), log[1].startsWith('POST SID/versions')], [true, 7, true, true]);
  eq('perbarui: hanya deployment aplikasi web berversi yang dipindah', log.filter(x => x.startsWith('PUT SID/deployments/')).map(x => x.split(' ')[1]), ['SID/deployments/WEB1']);
  eq('perbarui: isi yang dikirim memuat 4 berkas', JSON.parse(JSON.stringify(log[0])).includes('appsscript'), true);
  log.length = 0;
  eq('perbarui: tidak ada perubahan = tidak menerbitkan versi', [run('perbaruiDariGitHub_(false)').berubah, log.length], [false, 0]);
  ctx.UrlFetchApp.fetch = (url, o) => url.includes('pasang/') ? res(200, berkas[url.match(/pasang\/([^?]+)/)[1]]) : res(403, '{"error":{"message":"Apps Script API has not been used in project"}}');
  let err = ''; try { run('perbaruiDariGitHub_(true)'); } catch (e) { err = e.message; }
  eq('perbarui: API proyek belum aktif -> pesan rinci', /proyek Google Cloud/.test(err), true);
  const man = JSON.parse(berkas['appsscript.json']);
  eq('manifest: izin pembaruan & web app publik', [man.oauthScopes.includes('https://www.googleapis.com/auth/script.projects'), man.oauthScopes.includes('https://www.googleapis.com/auth/script.deployments'), man.webapp.access], [true, true, 'ANYONE_ANONYMOUS']);
  ctx.UrlFetchApp.fetch = asliFetch; ctx.Utilities.computeDigest = asliDigest;
}
// Tanda lebih / kurang bayar
eq('selisih: 160rb untuk iuran 150rb = lebih 10rb', run(`selisihBayar_(150000, 'Z9', 'maret 2027', 160000).selisih`), 10000);
eq('selisih: 100rb = kurang 50rb', run(`selisihBayar_(150000, 'Z9', 'maret 2027', 100000).selisih`), -50000);
run(`catatDimuka_('Z9', 'maret 2027', 3, 450000, new Date(), 'T')`);
eq('selisih: bayar 3 bulan di muka 450rb = sesuai', run(`selisihBayar_(150000, 'Z9', 'maret 2027', 450000)`), { harus: 450000, selisih: 0, bulan: 3 });
// Halaman PJ
{
  ctx.Utilities.getUuid = () => require('crypto').randomUUID();
  run(`getSS_().getSheetByName('Pengaturan').getRange(2,1,60,1).getValues().forEach((r,i)=>{ if(r[0]==='URL Aplikasi Warga') getSS_().getSheetByName('Pengaturan').getRange(i+2,2).setValue('https://contoh.github.io/iuran/'); }); _settingCache=null;`);
  const L = run(`apiPJLink('adm')`);
  const budi = L.list.find(x => x.nama === 'Pak Budi');
  eq('PJ: link berisi pj.html#k=kode', /^https:\/\/contoh\.github\.io\/iuran\/pj\.html#k=[0-9a-f]{24}$/.test(budi.url), true);
  const kode = budi.url.split('#k=')[1];
  const d = run(`apiPJ('${kode}')`);
  const wargaBudi = run(`daftarWarga_().filter(w => w.aktif && w.pj === 'Pak Budi').map(w => w.rumah)`);
  eq('PJ: hanya rumah tanggung jawabnya', d.list.map(x => x.rumah).sort(), wargaBudi.sort());
  eq('PJ: ringkasan konsisten', [d.nama, d.total, d.lunas === d.list.filter(x => x.status !== 'B').length], ['Pak Budi', wargaBudi.length, true]);
  let err = ''; try { run(`apiPJ('salahsalahsalahsalah')`); } catch (e) { err = e.message; }
  eq('PJ: kode salah ditolak', /tidak berlaku/.test(err), true);
  run(`apiPJGantiKode('adm', 'Pak Budi')`);
  let err2 = ''; try { run(`apiPJ('${kode}')`); } catch (e) { err2 = e.message; }
  eq('PJ: kode lama tidak berlaku setelah diganti', /tidak berlaku/.test(err2), true);
  let err3 = ''; try { run(`apiPJLink('salah')`); } catch (e) { err3 = e.message; }
  eq('PJ: daftar link butuh kunci dashboard', err3 !== '', true);
}
// Sel bulan yang diubah Sheets menjadi tanggal (zona waktu berbeda) tetap terbaca benar
eq('bulanSel_: 30 Nov 23:00 (= 1 Des di zona lain) -> desember', run(`bulanSel_(new Date(2026, 10, 30, 23, 0))`), 'desember 2026');
eq('bulanSel_: 1 Des -> desember', run(`bulanSel_(new Date(2026, 11, 1))`), 'desember 2026');
eq('bulanSel_: teks tetap', run(`bulanSel_(' Desember 2026 ')`), 'desember 2026');
// Batalkan verifikasi & peringatan dobel
{
  const shb = ss.getSheetByName(bulan);
  const rowA = run(`barisRumah_(getSS_().getSheetByName('${bulan}'), 'A1-02')`);
  const nomAwal = shb.get(rowA, 7).v;
  eq('batal: hanya laporan terverifikasi', /hanya laporan terverifikasi/.test(errMsg(() => run(`apiBatal('adm', 'M0003', 'x')`))), true);
  const r = run(`apiBatal('adm', 'M0004', 'dobel')`);
  eq('batal: pesan', r.pesan.includes('M0004'), true);
  eq('batal: nominal rumah dikurangi & 1 bukti tersisa', [shb.get(rowA, 7).v, shb.get(rowA, 9).v], [nomAwal - 60000, 'Lihat bukti']);
  eq('batal: status DIBATALKAN', run(`bacaAntrian_('M0004').status`), 'DIBATALKAN');
  eq('batal: tidak bisa dua kali', errMsg(() => run(`apiBatal('adm', 'M0004', 'x')`)) !== '', true);
  eq('batal: butuh kunci', errMsg(() => run(`apiBatal('x', 'M0001', 'x')`)), 'Akses ditolak');
  const kel = run(`semuaAntrian_().filter(a => a.jenis === 'KELUAR' && a.status === 'TERVERIFIKASI' && a.ket === 'Gaji security')[0]`);
  const bk = kel.bulan, shk = ss.getSheetByName(bk);
  const cari = () => { const out = []; for (let i = 10; i < 60; i++) if (shk.get(i, 14).v === 'Gaji security') out.push(i); return out; };
  const sebelum = cari().length;
  run(`apiBatal('adm', '${kel.id}', 'salah input')`);
  eq('batal: baris pengeluaran dikosongkan', cari().length, sebelum - 1);
  const daftar = run(`apiTerverifikasi('adm')`);
  eq('daftar terverifikasi tanpa yang dibatalkan', daftar.some(x => x.id === 'M0004'), false);
  // dobel: laporan baru untuk rumah & bulan yang sudah terverifikasi
  run(`(function(){ const a = bacaAntrian_('M0001'); tambahAntrian_({ id: 'M9001', jenis: 'MASUK', metode: 'TRANSFER', rumah: a.rumah, nominal: 150000, bulan: a.bulan }); })()`);
  const q = run(`apiAntrian('adm')`).find(x => x.id === 'M9001');
  eq('dobel: ditandai dengan ID laporan sebelumnya', /M0001 \(sudah diverifikasi/.test(q.dobel), true);
}
// Riwayat pembayaran per tanggal bayar & cara bayar
{
  const semua = run(`apiRiwayatBayar('adm', {})`);
  if (!semua.list.every((x, i, l) => !i || l[i - 1].waktu >= x.waktu)) console.log(semua.list.map(x => x.tgl + ' ' + x.waktu + ' ' + x.jam));
  eq('riwayat: ada data, urut waktu terbaru', semua.jumlah > 0 && semua.list.every((x, i, l) => !i || l[i - 1].waktu >= x.waktu), true);
  eq('riwayat: total = transfer + tunai', semua.total, semua.transfer.total + semua.tunai.total);
  const tr = run(`apiRiwayatBayar('adm', {metode:'TRANSFER'})`), ca = run(`apiRiwayatBayar('adm', {metode:'CASH'})`);
  eq('riwayat: filter transfer / tunai', [tr.list.every(x => !/CASH/.test(x.metode)), ca.list.every(x => /CASH/.test(x.metode)), tr.jumlah + ca.jumlah], [true, true, semua.jumlah]);
  const t0 = semua.list[0].tgl;
  const satu = run(`apiRiwayatBayar('adm', {dari:'${t0}', sampai:'${t0}'})`);
  eq('riwayat: filter tanggal', satu.list.every(x => x.tgl === t0) && satu.jumlah > 0, true);
  eq('riwayat: butuh kunci', errMsg(() => run(`apiRiwayatBayar('x', {})`)), 'Akses ditolak');
}
ctx.Date = TetapDate;
console.log(fails ? `\n${fails} GAGAL` : '\nSEMUA LULUS');
