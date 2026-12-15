// İş Yönetim Sistemi - Masaüstü ana süreç
const { app, BrowserWindow, ipcMain, dialog, shell, Menu } = require('electron');
const path = require('path');
const fs = require('fs');
const os = require('os');
const { execFile, spawn } = require('child_process');
const AdmZip = require('adm-zip');

// Veri klasörü: varsayılan Belgeler\IsYonetimVerileri; kullanıcı başka bir klasör seçebilir.
// Seçim bu bilgisayara özel ayar dosyasında (AppData) tutulur.
const AYAR_DOSYASI = path.join(app.getPath('userData'), 'ayar.json');
const VARSAYILAN_KLASOR = path.join(app.getPath('documents'), 'IsYonetimVerileri');
const ayarOku = () => { try { return JSON.parse(fs.readFileSync(AYAR_DOSYASI, 'utf8')); } catch { return {}; } };
const ayarYaz = (a) => { fs.mkdirSync(path.dirname(AYAR_DOSYASI), { recursive: true }); fs.writeFileSync(AYAR_DOSYASI, JSON.stringify(a, null, 2)); };
const yazilabilirMi = (k) => { try { fs.mkdirSync(k, { recursive: true }); fs.accessSync(k, fs.constants.W_OK); return true; } catch { return false; } };
let VERI_KLASORU = VARSAYILAN_KLASOR;

const klasoruBelirle = () => {
  const secili = ayarOku().veriKlasoru;
  if (!secili || secili === VARSAYILAN_KLASOR) { VERI_KLASORU = VARSAYILAN_KLASOR; }
  else if (fs.existsSync(secili) && yazilabilirMi(secili)) { VERI_KLASORU = secili; }
  else {
    // Seçili klasöre ulaşılamıyor (USB çıkarılmış, ağ klasörü kapalı vb.)
    const cevap = dialog.showMessageBoxSync({
      type: 'warning', title: 'Veri klasörü bulunamadı',
      message: 'Veri klasörüne ulaşılamıyor:\n' + secili,
      detail: 'Klasör silinmiş, taşınmış ya da bağlı değil (USB bellek, ağ klasörü) olabilir. Ne yapılsın?',
      buttons: ['Tekrar Dene', 'Başka Klasör Seç', 'Varsayılan Klasörü Kullan', 'Çık'], defaultId: 0, cancelId: 3, noLink: true
    });
    if (cevap === 0) return klasoruBelirle();
    if (cevap === 1) {
      const s = dialog.showOpenDialogSync({ title: 'Veri klasörünü seçin', properties: ['openDirectory', 'createDirectory'] });
      if (s && s[0]) { ayarYaz({ ...ayarOku(), veriKlasoru: s[0] }); return klasoruBelirle(); }
      return klasoruBelirle();
    }
    if (cevap === 2) { ayarYaz({ ...ayarOku(), veriKlasoru: VARSAYILAN_KLASOR }); VERI_KLASORU = VARSAYILAN_KLASOR; }
    else { app.exit(0); return false; }
  }
  fs.mkdirSync(path.join(VERI_KLASORU, 'yedekler'), { recursive: true });
  return true;
};

ipcMain.on('veriKlasoru', (e) => { e.returnValue = VERI_KLASORU; });
ipcMain.on('ayarKlasoru', (e) => { e.returnValue = app.getPath('userData'); });

// Veri klasörünü değiştir (yalnızca yönetici menüsünden çağrılır)
ipcMain.handle('klasorDegistir', async (e) => {
  const w = BrowserWindow.fromWebContents(e.sender);
  const s = await dialog.showOpenDialog(w, { title: 'Yeni veri klasörünü seçin', properties: ['openDirectory', 'createDirectory'] });
  if (s.canceled || !s.filePaths[0]) return { durum: 'iptal' };
  const yeni = s.filePaths[0];
  if (path.resolve(yeni) === path.resolve(VERI_KLASORU)) return { durum: 'ayni' };
  if (!yazilabilirMi(yeni)) return { durum: 'hata', mesaj: 'Bu klasöre yazılamıyor.' };
  const verisiVar = fs.existsSync(path.join(yeni, 'isyonetim.xlsx'));
  let tasi = !verisiVar;
  if (verisiVar) {
    const c = (await dialog.showMessageBox(w, {
      type: 'question', title: 'Klasörde veri var', noLink: true,
      message: 'Seçilen klasörde zaten İş Yönetim verisi var.',
      detail: 'O klasördeki verilerle mi çalışılsın, yoksa bu bilgisayardaki mevcut veriler oraya kopyalanıp üzerine mi yazılsın?',
      buttons: ['O klasördeki verileri kullan', 'Mevcut verileri kopyala (üzerine yaz)', 'Vazgeç'], defaultId: 0, cancelId: 2
    })).response;
    if (c === 2) return { durum: 'iptal' };
    tasi = c === 1;
  }
  if (tasi) {
    for (const ad of fs.readdirSync(VERI_KLASORU)) {
      const kaynak = path.join(VERI_KLASORU, ad);
      if (fs.statSync(kaynak).isFile() && !ad.endsWith('.tmp')) fs.copyFileSync(kaynak, path.join(yeni, ad));
    }
    if (fs.existsSync(path.join(VERI_KLASORU, 'yedekler'))) fs.cpSync(path.join(VERI_KLASORU, 'yedekler'), path.join(yeni, 'yedekler'), { recursive: true });
  }
  ayarYaz({ ...ayarOku(), veriKlasoru: yeni });
  await dialog.showMessageBox(w, { type: 'info', title: 'Veri klasörü değişti', message: 'Yeni veri klasörü:\n' + yeni,
    detail: (tasi ? 'Veriler kopyalandı; eski klasördekiler yedek olarak yerinde bırakıldı. ' : '') + 'Program yeniden başlatılacak.' });
  app.relaunch(); app.exit(0);
  return { durum: 'tamam' };
});

ipcMain.handle('excelSec', async (e) => {
  const sonuc = await dialog.showOpenDialog(BrowserWindow.fromWebContents(e.sender), {
    title: 'Personel Excel dosyasını seçin',
    filters: [{ name: 'Excel', extensions: ['xlsx', 'xls'] }],
    properties: ['openFile']
  });
  if (sonuc.canceled || !sonuc.filePaths[0]) return null;
  return fs.readFileSync(sonuc.filePaths[0]).toString('base64');
});

ipcMain.on('agSurucusuMu', (e, harf) => {
  let sonuc = false;
  if (process.platform === 'win32') {
    try { sonuc = /DriveType=4/.test(require('child_process').execSync(`wmic logicaldisk where "DeviceID='${harf.replace(/[^A-Za-z:]/g, '')}'" get DriveType /value`, { encoding: 'utf8', timeout: 4000 })); } catch { }
  }
  e.returnValue = sonuc;
});

ipcMain.handle('pdfKaydet', async (e, html, varsayilanAd) => {
  const sahip = BrowserWindow.fromWebContents(e.sender);
  const sonuc = await dialog.showSaveDialog(sahip, {
    defaultPath: path.join(app.getPath('documents'), varsayilanAd),
    filters: [{ name: 'PDF', extensions: ['pdf'] }]
  });
  if (sonuc.canceled || !sonuc.filePath) return false;
  const w = new BrowserWindow({ show: false, webPreferences: { javascript: false } });
  try {
    await w.loadURL('data:text/html;charset=utf-8,' + encodeURIComponent(html));
    const pdf = await w.webContents.printToPDF({ pageSize: 'A4', printBackground: true, margins: { marginType: 'custom', top: 0.4, bottom: 0.4, left: 0.4, right: 0.4 } });
    fs.writeFileSync(sonuc.filePath, pdf);
  } finally { w.destroy(); }
  shell.openPath(sonuc.filePath);
  return sonuc.filePath;
});

ipcMain.handle('dosyaKaydetDialog', async (e, base64, varsayilanAd) => {
  const sonuc = await dialog.showSaveDialog(BrowserWindow.fromWebContents(e.sender), {
    defaultPath: path.join(app.getPath('documents'), varsayilanAd),
    filters: [{ name: 'Excel', extensions: ['xlsx'] }]
  });
  if (sonuc.canceled || !sonuc.filePath) return false;
  fs.writeFileSync(sonuc.filePath, Buffer.from(base64, 'base64'));
  return true;
});

ipcMain.handle('klasoruAc', () => shell.openPath(VERI_KLASORU));

// Windows'ta onay/uyarı kutusu kapanınca yazı alanlarının klavye almaması hatasına çözüm
ipcMain.on('odakDuzelt', (e) => {
  const w = BrowserWindow.fromWebContents(e.sender);
  if (!w) return;
  w.blur(); w.focus(); e.sender.focus();
});

// Outlook kurulu mu? (kayıt defterinden yolunu bul)
const outlookYolu = () => new Promise((coz) => {
  if (process.platform !== 'win32') return coz(null);
  execFile('reg', ['query', 'HKLM\\SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\App Paths\\OUTLOOK.EXE', '/ve'], { windowsHide: true }, (hata, cikti) => {
    const yol = !hata && (String(cikti).match(/REG_SZ\s+(.+\.exe)/i) || [])[1];
    coz(yol && fs.existsSync(yol.trim()) ? yol.trim() : null);
  });
});

// Veri klasörünü zip'le, e-postaya ekle
ipcMain.handle('veriGonder', async () => {
  const tarih = new Date().toISOString().slice(0, 10);
  const zipYolu = path.join(app.getPath('documents'), `IsYonetim_Veriler_${tarih}.zip`);
  const zip = new AdmZip();
  for (const ad of fs.readdirSync(VERI_KLASORU)) {
    const tam = path.join(VERI_KLASORU, ad);
    if (ad === 'yedekler' || ad.endsWith('.tmp')) continue;
    if (fs.statSync(tam).isFile()) zip.addLocalFile(tam);
  }
  zip.writeZip(zipYolu);
  const konu = `İş Yönetim Sistemi verileri - ${tarih.split('-').reverse().join('.')}`;
  const outlook = await outlookYolu();
  if (outlook) {
    spawn(outlook, ['/c', 'ipm.note', '/m', `?subject=${encodeURIComponent(konu)}`, '/a', zipYolu], { detached: true, stdio: 'ignore' }).unref();
    return { zip: zipYolu, yontem: 'outlook' };
  }
  shell.showItemInFolder(zipYolu);
  await shell.openExternal(`mailto:?subject=${encodeURIComponent(konu)}&body=${encodeURIComponent('Ekteki zip dosyası: ' + zipYolu)}`);
  return { zip: zipYolu, yontem: 'mailto' };
});

function pencereOlustur() {
  const pencere = new BrowserWindow({
    width: 1400, height: 900, minWidth: 1000, minHeight: 650,
    title: 'İş Yönetim Sistemi',
    icon: path.join(__dirname, 'app', 'simge.png'),
    autoHideMenuBar: true,
    backgroundColor: '#001a45',
    titleBarStyle: 'hidden',
    titleBarOverlay: { color: '#001a45', symbolColor: '#ffffff', height: 40 },
    webPreferences: {
      preload: path.join(__dirname, 'preload.js'),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: false
    }
  });
  pencere.maximize();
  pencere.loadFile(path.join(__dirname, 'app', 'index.html'));
  // Dış bağlantılar programın içinde değil, tarayıcıda açılsın
  pencere.webContents.setWindowOpenHandler(({ url }) => { shell.openExternal(url); return { action: 'deny' }; });
}

Menu.setApplicationMenu(null);
app.whenReady().then(() => { if (klasoruBelirle()) pencereOlustur(); });
app.on('window-all-closed', () => app.quit());
