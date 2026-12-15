// Web sürümündeki index.html'i masaüstü sürümüne çevirir.
// Kullanım: node build/donustur.js ../isyonetim/index.html
const fs = require('fs');
const path = require('path');
const kaynak = process.argv[2] || path.join(__dirname, '..', '..', 'index.html');
let s = fs.readFileSync(kaynak, 'utf8');

const degistir = (eski, yeni, zorunlu = true) => {
  if (eski instanceof RegExp ? !eski.test(s) : !s.includes(eski)) {
    if (zorunlu) throw new Error('Bulunamadı: ' + eski);
    return;
  }
  s = s.replace(eski, yeni);
};

// Dış kaynaklar -> program içindeki kopyalar
degistir(/<script src="https:\/\/cdn\.tailwindcss\.com"><\/script>/, '<link rel="stylesheet" href="vendor/tailwind.css">');
degistir(/<script src="https:\/\/cdnjs\.cloudflare\.com\/ajax\/libs\/xlsx\/[^"]+"><\/script>/, '<script src="vendor/xlsx.full.min.js"></script>');
degistir(/<link rel="stylesheet" href="https:\/\/cdnjs\.cloudflare\.com\/ajax\/libs\/font-awesome\/[^"]+">/, '<link rel="stylesheet" href="vendor/fontawesome/css/all.min.css">');
degistir(/<script src="https:\/\/cdnjs\.cloudflare\.com\/ajax\/libs\/three\.js\/[^"]+"><\/script>/, '<script src="vendor/three.min.js"></script>');
degistir(/<script src="https:\/\/cdn\.jsdelivr\.net\/npm\/chart\.js"><\/script>/, '<script src="vendor/chart.umd.js"></script>\n    <script src="masaustu.js"></script>');
degistir(/<link[^>]+fonts\.googleapis[^>]*>/g, '', false);

// Erişim anahtarı ve sabit kullanıcılar kaldırılır
degistir(/const TOKEN_PART_1 = '[^']*';/, "const TOKEN_PART_1 = '';");
degistir(/const TOKEN_PART_2 = '[^']*';/, "const TOKEN_PART_2 = '';");
degistir(/const users = \{[\s\S]*?\n        \};/, 'const users = window.masaustu.kullanicilar();');
degistir('user && user.password === passwordInput.value', 'user && user.password === window.masaustu.sifreOzet(username, passwordInput.value)');

// Metinler
degistir(/<title>[^<]*<\/title>/, '<title>İş Yönetim Sistemi</title>');
degistir(/(<span class="text-xs font-mono">)(v[\d.]+)(<\/span>)/, '$1$2 Masaüstü$3', false);
degistir(/Ağ hatası: GitHub API'sine ulaşılamadı\.[^"]*"/, 'Veri dosyası okunamadı."', false);
degistir(/İnternet bağlantınızı veya Token'ı kontrol edin\./g, 'Veri klasörünü kontrol edin.', false);

degistir(/GitHub'a kaydedildi/g, 'bilgisayara kaydedildi', false);
degistir(/GitHub'a/g, 'bilgisayara', false);
degistir(/GitHub API Hatası/g, 'Dosya Hatası', false);
degistir('Kayıt No (MEGSİS)', 'Kayıt No', false);

// Robot: masaüstünde personel listesi elle yönetildiği için listedeki herkes aktif sayılır
// (web sürümündeki "son 90 günde düzenli iş alan" süzgeci yeni kurulumda hep aynı kişiyi seçtiriyordu)
degistir('return p.sonIs && p.sonIs >= aktifSinir && p.tempo >= tempoSiniri[p.grup]; // düzenli iş alanlar', 'return true; // masaüstü: listedeki herkes aktif');
degistir('liste = liste.filter(p => p.kisiIsler || p.tempo >= tempoSiniri[g]); ', '');

if (/ghp_|api\.github\.com.*token [A-Za-z0-9]{10}/.test(s)) throw new Error('Anahtar kalıntısı bulundu');
fs.writeFileSync(path.join(__dirname, '..', 'app', 'index.html'), s);
console.log('app/index.html oluşturuldu.');
