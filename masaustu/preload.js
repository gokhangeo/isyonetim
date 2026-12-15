// Sayfaya yalnızca veri klasörüyle sınırlı, güvenli dosya işlemleri açılır.
const { contextBridge, ipcRenderer } = require('electron');
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');

const KLASOR = ipcRenderer.sendSync('veriKlasoru');
const IZINLI = /^[A-Za-z0-9_.-]+\.(xlsx|json)$/;
const yol = (ad) => {
  if (!IZINLI.test(ad)) throw new Error('Geçersiz dosya adı: ' + ad);
  return path.join(KLASOR, ad);
};
const bugun = () => new Date().toISOString().slice(0, 10);

const kullaniciDosyasi = () => path.join(KLASOR, 'kullanicilar.json');
const kullanicilariOku = () => {
  try { return JSON.parse(fs.readFileSync(kullaniciDosyasi(), 'utf8')); } catch { return {}; }
};
const ozet = (tuz, sifre) => crypto.createHash('sha256').update(tuz + '|' + sifre, 'utf8').digest('hex');

contextBridge.exposeInMainWorld('masaustu', {
  veriKlasoru: KLASOR,
  dosyaOku: (ad) => {
    const p = yol(ad);
    return fs.existsSync(p) ? fs.readFileSync(p).toString('base64') : null;
  },
  dosyaYaz: (ad, base64) => {
    const p = yol(ad);
    // Günün ilk değişikliğinden önce eski dosyanın yedeğini al
    if (fs.existsSync(p)) {
      const uzanti = path.extname(ad);
      const yedek = path.join(KLASOR, 'yedekler', `${path.basename(ad, uzanti)}_${bugun()}${uzanti}`);
      if (!fs.existsSync(yedek)) fs.copyFileSync(p, yedek);
    }
    const gecici = p + '.tmp';
    fs.writeFileSync(gecici, Buffer.from(base64, 'base64'));
    fs.renameSync(gecici, p);
    return true;
  },
  kurulumVar: () => fs.existsSync(kullaniciDosyasi()) && fs.existsSync(path.join(KLASOR, 'isyonetim.xlsx')),
  kullanicilar: () => {
    // Uygulamanın beklediği biçim: { ad: { password, role, ilce, personelBirimAdi } }
    const k = kullanicilariOku();
    const sonuc = {};
    for (const [ad, v] of Object.entries(k)) sonuc[ad] = { password: v.ozet, role: v.role, ilce: v.ilce, personelBirimAdi: v.personelBirimAdi };
    return sonuc;
  },
  kullaniciListesi: () => Object.entries(kullanicilariOku()).map(([ad, v]) => ({ ad, role: v.role, ilce: v.ilce })),
  sifreOzet: (ad, sifre) => {
    const k = kullanicilariOku()[String(ad || '').toLowerCase().trim()];
    return k ? ozet(k.tuz, sifre) : '__yok__' + Math.random();
  },
  kullaniciKaydet: (ad, sifre, role, birim) => {
    ad = String(ad || '').toLowerCase().trim();
    if (!/^[a-z0-9._-]{3,30}$/.test(ad)) throw new Error('Kullanıcı adı 3-30 karakter olmalı; yalnızca küçük harf (Türkçe karakter olmadan), rakam, nokta, tire içerebilir.');
    if (String(sifre || '').length < 4) throw new Error('Şifre en az 4 karakter olmalı.');
    const k = kullanicilariOku();
    const tuz = crypto.randomBytes(16).toString('hex');
    k[ad] = role === 'admin'
      ? { tuz, ozet: ozet(tuz, sifre), role: 'admin', ilce: 'Tümü' }
      : { tuz, ozet: ozet(tuz, sifre), role: 'ilce', ilce: birim, personelBirimAdi: birim };
    fs.writeFileSync(kullaniciDosyasi(), JSON.stringify(k, null, 2));
  },
  kullaniciSil: (ad) => {
    const k = kullanicilariOku();
    if (k[ad] && k[ad].role === 'admin' && Object.values(k).filter(v => v.role === 'admin').length <= 1) throw new Error('Son yönetici silinemez.');
    delete k[ad];
    fs.writeFileSync(kullaniciDosyasi(), JSON.stringify(k, null, 2));
  },
  excelSec: () => ipcRenderer.invoke('excelSec'),
  dosyaKaydetDialog: (base64, ad) => ipcRenderer.invoke('dosyaKaydetDialog', base64, ad),
  klasoruAc: () => ipcRenderer.invoke('klasoruAc')
});
