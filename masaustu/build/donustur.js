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

// Ortak klasör: kayıt eklemeden/silmeden önce başka bilgisayarın yaptığı değişiklikleri al
const TAZELE = "if (window.masaustu.dosyaDegistiMi('isyonetim.xlsx')) { originalWorkbook = XLSX.read(window.masaustu.dosyaOku('isyonetim.xlsx'), { type: 'base64' }); }\n                ";
degistir("updateSyncStatus('status-syncing', 'Yeni kayıt ekleniyor...');\n\n            try {\n                ", "updateSyncStatus('status-syncing', 'Yeni kayıt ekleniyor...');\n\n            try {\n                " + TAZELE);
degistir("updateSyncStatus('status-syncing', 'Kayıt siliniyor...');\n             \n            try {\n                ", "updateSyncStatus('status-syncing', 'Kayıt siliniyor...');\n             \n            try {\n                " + TAZELE);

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
degistir('Kayıt No (MEGSİS)</label>', 'Kayıt No <span style="font-weight:400;color:#6b7280">(Örn.: MEGSİS Başvuru No)</span></label>', false);
degistir('Kayıt No (MEGSİS)', 'Kayıt No', false);

// Robot: masaüstünde personel listesi elle yönetildiği için listedeki herkes aktif sayılır
// (web sürümündeki "son 90 günde düzenli iş alan" süzgeci yeni kurulumda hep aynı kişiyi seçtiriyordu)
degistir('return p.sonIs && p.sonIs >= aktifSinir && p.tempo >= tempoSiniri[p.grup]; // düzenli iş alanlar', 'return true; // masaüstü: listedeki herkes aktif');
degistir('liste = liste.filter(p => p.kisiIsler || p.tempo >= tempoSiniri[g]); ', '');

// Çoklu birim yetkisi: yönetici olmayan kullanıcı yalnızca yetkili olduğu birimleri görür
degistir('const users = window.masaustu.kullanicilar();', "const users = window.masaustu.kullanicilar();\n        const yetkiliSuz = (arr) => (currentUser && currentUser.birimler) ? arr.filter(k => currentUser.birimler.includes(String(k.Birim || '').trim())) : arr;");
degistir('const userData = { username, role: user.role, ilce: user.ilce, personelBirimAdi: user.personelBirimAdi };', 'const userData = { username, role: user.role, ilce: user.ilce, personelBirimAdi: user.personelBirimAdi, birimler: user.birimler, yonetici: user.yonetici };');
degistir(/(findSheetName\(originalWorkbook, 'Kayitlar'\)\];\s*\n\s*if \(sheet\) )(\w+) = XLSX\.utils\.sheet_to_json\(sheet\);/g, '$1$2 = yetkiliSuz(XLSX.utils.sheet_to_json(sheet));');
degistir('if (kayitlarSheet) return XLSX.utils.sheet_to_json(kayitlarSheet);', 'if (kayitlarSheet) return yetkiliSuz(XLSX.utils.sheet_to_json(kayitlarSheet));');
degistir('tumKayitlar = XLSX.utils.sheet_to_json(kayitlarSheet);', 'tumKayitlar = yetkiliSuz(XLSX.utils.sheet_to_json(kayitlarSheet));');
degistir("if (currentUser.role === 'admin' || personelBirim === filterIlceName) {", "if ((currentUser.role === 'admin' && (!currentUser.birimler || currentUser.birimler.some(b => b.toLowerCase() === personelBirim))) || personelBirim === filterIlceName) {");
degistir('list.splice(0, list.length, ...data);', "list.splice(0, list.length, ...data.filter(b => !currentUser.birimler || targetSheetName !== 'Birim' || currentUser.birimler.includes(String(b).trim())));");
degistir('loggedInUserSpan.textContent = `${currentUser.ilce} (${currentUser.role})`;', "loggedInUserSpan.textContent = `${currentUser.username || ''} · ${currentUser.ilce} (${currentUser.yonetici ? 'yönetici' : 'kullanıcı'})`;");

// Robot: "İş sadece bu kişilere verilir" kuralında bir gruptan kimse yoksa o gruba atama yapılmaz
degistir('if (sadeceKisiler.length) liste = liste.filter(p => sadeceKisiler.includes(p.displayText));', "if (isSadece.length) { liste = liste.filter(p => sadeceKisiler.includes(p.displayText)); if (!sadeceKisiler.length) not = 'kuralda bu gruptan kişi yok'; }");

if (/ghp_|api\.github\.com.*token [A-Za-z0-9]{10}/.test(s)) throw new Error('Anahtar kalıntısı bulundu');
fs.writeFileSync(path.join(__dirname, '..', 'app', 'index.html'), s);
console.log('app/index.html oluşturuldu.');
