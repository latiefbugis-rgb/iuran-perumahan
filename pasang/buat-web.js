// Membuat aplikasi web (PWA) di folder docs/ dari src/Lapor.html & src/Dashboard.html.
// Jalankan dari folder repo: node pasang/buat-web.js
const fs = require('fs'), path = require('path');
const ROOT = path.join(__dirname, '..'), SRC = path.join(ROOT, 'src'), OUT = path.join(ROOT, 'docs');
fs.mkdirSync(OUT, { recursive: true });

const IKON_V = '2'; // naikkan bila gambar ikon diganti, agar HP mengambil ikon baru
const VERSI = new Date().toISOString().slice(0, 16).replace(/\D/g, '');

// iPhone: tanpa manifest, ikon Layar Utama membuka alamat persis saat ditambahkan (termasuk kunci)
const IOS_MANIFEST = "if (/iPhone|iPad|iPod/.test(navigator.userAgent)) { const l = document.querySelector('link[rel=manifest]'); if (l) l.remove(); }";
function kepala(judul, manifest, ikon, warna) {
  return `<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">
<meta name="theme-color" content="${warna}">
<meta name="apple-mobile-web-app-capable" content="yes">
<meta name="mobile-web-app-capable" content="yes">
<meta name="apple-mobile-web-app-title" content="${judul}">
<title>${judul}</title>
<link rel="manifest" href="${manifest}">
<link rel="icon" href="${ikon}?v=${IKON_V}">
<link rel="apple-touch-icon" href="apple-touch-icon.png?v=${IKON_V}">
<script src="config.js?v=${VERSI}"></script>`;
}

const PERIKSA_CONFIG = `<script>
if (!window.IURAN_API) document.addEventListener('DOMContentLoaded', () => {
  document.querySelector('main').innerHTML = '<div style="background:#fff;border-radius:12px;padding:18px;margin:16px;border:1px solid #e4e7ec">' +
    '<b>Aplikasi belum dihubungkan.</b><p>Isi alamat Apps Script (berakhiran /exec) di file <code>docs/config.js</code>.</p></div>';
});
if ('serviceWorker' in navigator) addEventListener('load', () => navigator.serviceWorker.register('sw.js').catch(() => {}));
</script>`;

function ubah(file, ganti) {
  let s = fs.readFileSync(path.join(SRC, file), 'utf8');
  for (const [a, b] of ganti) {
    if (!s.includes(a)) throw new Error(file + ': tidak ditemukan: ' + a);
    s = s.split(a).join(b);
  }
  if (/<\?/.test(s)) throw new Error(file + ': masih ada scriptlet Apps Script');
  return s;
}

fs.writeFileSync(path.join(OUT, 'index.html'), ubah('Lapor.html', [
  ['<base target="_top">\n', ''],
  ['<meta charset="utf-8">', '<meta charset="utf-8">\n' + kepala('Iuran Warga', 'manifest.json', 'icon-192.png', '#fbf4ec')],
  ['<?= namaPerumahan ?>', ''],
  ['</body>', PERIKSA_CONFIG + '\n</body>'],
]));

fs.writeFileSync(path.join(OUT, 'admin.html'), ubah('Dashboard.html', [
  ['<base target="_top">\n', ''],
  ['<meta charset="utf-8">', '<meta charset="utf-8">\n' + kepala('Bendahara Iuran', 'admin.webmanifest', 'icon-admin-192.png', '#fbf4ec')],
  ['<?= namaPerumahan ?>', ''],
  [`const KEY = '<?= key ?>';`, `// Kunci dari link dashboard (#key=...) disimpan di HP ini.
// Kunci sengaja tetap di alamat: di iPhone, ikon Layar Utama memakai alamat saat ditambahkan
// dan tidak berbagi penyimpanan dengan Safari.
const KEY = (function () {
  const m = location.hash.match(/key=([^&]+)/);
  let k = m ? decodeURIComponent(m[1]) : '';
  try {
    if (k) localStorage.setItem('iuran_admin_key', k); else k = localStorage.getItem('iuran_admin_key') || '';
  } catch (e) {}
  if (k && !m) history.replaceState(null, '', location.pathname + '#key=' + encodeURIComponent(k));
  return k;
})();
${IOS_MANIFEST}
if (!KEY) document.addEventListener('DOMContentLoaded', () => {
  document.querySelector('main').innerHTML = '<div class="card"><h3>🔒 Khusus bendahara</h3><p>Tempel <b>link dashboard</b> dari spreadsheet (menu 🏠 Iuran › Lihat link aplikasi) di bawah ini. Cukup sekali di HP ini.</p>' +
    '<input id="tempelKey" placeholder="Tempel link dashboard di sini" style="width:100%;padding:12px;border:1px solid #e5d6c5;border-radius:14px;font:inherit">' +
    '<button class="b" id="pakaiKey" style="margin-top:10px">Buka dashboard</button></div>';
  document.getElementById('pakaiKey').onclick = () => {
    const v = document.getElementById('tempelKey').value.trim(), mm = v.match(/key=([^&#\\s]+)/);
    const k = mm ? decodeURIComponent(mm[1]) : (/^[0-9a-f]{16,}$/i.test(v) ? v : '');
    if (!k) { alert('Link tidak dikenali. Salin link Dashboard Bendahara dari menu 🏠 Iuran › Lihat link aplikasi.'); return; }
    try { localStorage.setItem('iuran_admin_key', k); } catch (e) {}
    location.replace(location.pathname + '#key=' + encodeURIComponent(k)); location.reload();
  };
});`],
  ['</body>', PERIKSA_CONFIG + '\n</body>'],
]));

fs.writeFileSync(path.join(OUT, 'pj.html'), ubah('PJ.html', [
  ['<meta charset="utf-8">', '<meta charset="utf-8">\n' + kepala('PJ Iuran', 'pj.webmanifest', 'icon-192.png', '#fbf4ec')],
  ['</body>', PERIKSA_CONFIG + '\n</body>'],
]));

const manifest = (id, nama, pendek, start, warna, ikon) => JSON.stringify({
  id, name: nama, short_name: pendek, start_url: start, scope: './', display: 'standalone',
  background_color: '#fbf4ec', theme_color: warna, lang: 'id',
  icons: [192, 512].map(s => ({ src: `${ikon}-${s}.png?v=${IKON_V}`, sizes: `${s}x${s}`, type: 'image/png', purpose: 'any maskable' })),
}, null, 2) + '\n';
fs.writeFileSync(path.join(OUT, 'manifest.json'), manifest('iuran-warga', 'Iuran Warga', 'Iuran', './', '#fbf4ec', 'icon'));
fs.writeFileSync(path.join(OUT, 'pj.webmanifest'), manifest('iuran-pj', 'PJ Iuran', 'PJ Iuran', './pj.html', '#fbf4ec', 'icon'));
fs.writeFileSync(path.join(OUT, 'admin.webmanifest'), manifest('iuran-bendahara', 'Bendahara Iuran', 'Bendahara', './admin.html', '#fbf4ec', 'icon-admin'));

fs.writeFileSync(path.join(OUT, 'sw.js'), `// Service worker: aplikasi tetap terbuka cepat; selalu ambil versi terbaru bila online
const CACHE = 'iuran-${VERSI}';
const ASET = ['./', 'index.html', 'admin.html', 'pj.html', 'config.js', 'manifest.json', 'admin.webmanifest', 'pj.webmanifest',
  'icon-192.png', 'icon-512.png', 'icon-admin-192.png', 'icon-admin-512.png', 'apple-touch-icon.png'];
self.addEventListener('install', e => { e.waitUntil(caches.open(CACHE).then(c => c.addAll(ASET)).catch(() => {})); self.skipWaiting(); });
self.addEventListener('activate', e => {
  e.waitUntil(caches.keys().then(k => Promise.all(k.filter(x => x !== CACHE).map(x => caches.delete(x)))).then(() => self.clients.claim()));
});
self.addEventListener('fetch', e => {
  const u = new URL(e.request.url);
  if (e.request.method !== 'GET' || u.origin !== location.origin) return; // data & foto selalu langsung dari server
  e.respondWith(fetch(e.request).then(r => {
    const salinan = r.clone(); caches.open(CACHE).then(c => c.put(e.request, salinan)); return r;
  }).catch(() => caches.match(e.request, { ignoreSearch: true })));
});
`);

const cfg = path.join(OUT, 'config.js');
if (!fs.existsSync(cfg)) fs.writeFileSync(cfg, `// Alamat Apps Script (Terapkan › Kelola deployment › URL aplikasi web, berakhiran /exec)
window.IURAN_API = '';
`);
fs.writeFileSync(path.join(OUT, '.nojekyll'), '');
console.log('docs/ selesai dibuat (versi ' + VERSI + ')');
