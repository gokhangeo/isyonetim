// İş Yönetim Sistemi - Masaüstü ana süreç
const { app, BrowserWindow, ipcMain, dialog, shell, Menu } = require('electron');
const path = require('path');
const fs = require('fs');

// Veriler: Belgeler\IsYonetimVerileri (yedeklenmesi kolay, kullanıcının gördüğü yer)
const VERI_KLASORU = path.join(app.getPath('documents'), 'IsYonetimVerileri');
fs.mkdirSync(path.join(VERI_KLASORU, 'yedekler'), { recursive: true });

ipcMain.on('veriKlasoru', (e) => { e.returnValue = VERI_KLASORU; });

ipcMain.handle('excelSec', async (e) => {
  const sonuc = await dialog.showOpenDialog(BrowserWindow.fromWebContents(e.sender), {
    title: 'Personel Excel dosyasını seçin',
    filters: [{ name: 'Excel', extensions: ['xlsx', 'xls'] }],
    properties: ['openFile']
  });
  if (sonuc.canceled || !sonuc.filePaths[0]) return null;
  return fs.readFileSync(sonuc.filePaths[0]).toString('base64');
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

function pencereOlustur() {
  const pencere = new BrowserWindow({
    width: 1400, height: 900, minWidth: 1000, minHeight: 650,
    title: 'İş Yönetim Sistemi',
    icon: path.join(__dirname, 'build', 'icon.png'),
    autoHideMenuBar: true,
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
app.whenReady().then(pencereOlustur);
app.on('window-all-closed', () => app.quit());
