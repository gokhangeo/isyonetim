// Sayfaya yalnızca veri klasörüyle sınırlı, güvenli dosya işlemleri açılır.
const { contextBridge, ipcRenderer } = require('electron');
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const os = require('os');
const { execSync } = require('child_process');

// ---- Lisans (bilgisayara bağlı, imzalı kod) ----
const LISANS_ACIK_ANAHTAR = { kty: 'EC', crv: 'P-256', x: 'CcdVaZsSSmPa9Sz0L8ypJsTydVhzKt15ZTVsTel8Zqk', y: 'CFEDPhWj0aiYlDqqzP6uNjVbzs0V6VCrEbuavGT-74E' };
const makineKimligi = () => {
  let guid = '';
  try {
    if (process.platform === 'win32') {
      const cikti = execSync('reg query HKLM\\SOFTWARE\\Microsoft\\Cryptography /v MachineGuid', { encoding: 'utf8', windowsHide: true });
      guid = (cikti.match(/MachineGuid\s+REG_SZ\s+(\S+)/) || [])[1] || '';
    } else {
      guid = fs.existsSync('/etc/machine-id') ? fs.readFileSync('/etc/machine-id', 'utf8').trim() : '';
    }
  } catch { }
  const h = crypto.createHash('sha256').update('isyonetim|' + (guid || os.hostname())).digest('hex').toUpperCase().slice(0, 16);
  return h.match(/.{4}/g).join('-');
};
const BILGISAYAR_KODU = makineKimligi();
const b64url = (s) => Buffer.from(s.replace(/-/g, '+').replace(/_/g, '/'), 'base64');
const lisansCoz = (kod) => {
  try {
    const [veri, imza] = String(kod || '').replace(/\s+/g, '').split('.');
    if (!veri || !imza) return { gecerli: false, neden: 'Lisans kodu hatalı yazılmış.' };
    const anahtar = crypto.createPublicKey({ key: LISANS_ACIK_ANAHTAR, format: 'jwk' });
    const dogru = crypto.verify('sha256', Buffer.from(veri), { key: anahtar, dsaEncoding: 'ieee-p1363' }, b64url(imza));
    if (!dogru) return { gecerli: false, neden: 'Lisans kodu geçersiz.' };
    const l = JSON.parse(b64url(veri).toString('utf8'));
    if (l.m !== BILGISAYAR_KODU) return { gecerli: false, neden: 'Bu lisans kodu başka bir bilgisayar için üretilmiş.' };
    if (l.b && new Date().toISOString().slice(0, 10) > l.b) return { gecerli: false, neden: `Lisans süresi ${l.b.split('-').reverse().join('.')} tarihinde doldu.` };
    return { gecerli: true, ad: l.a || '', bitis: l.b || '' };
  } catch { return { gecerli: false, neden: 'Lisans kodu okunamadı.' }; }
};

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

const lisansDosyasi = () => path.join(KLASOR, 'lisans.json');
const kayitliLisans = () => { try { return JSON.parse(fs.readFileSync(lisansDosyasi(), 'utf8')).kod; } catch { return ''; } };

contextBridge.exposeInMainWorld('masaustu', {
  bilgisayarKodu: BILGISAYAR_KODU,
  lisansDurumu: () => kayitliLisans() ? lisansCoz(kayitliLisans()) : { gecerli: false, neden: '' },
  lisansKaydet: (kod) => {
    const d = lisansCoz(kod);
    if (d.gecerli) fs.writeFileSync(lisansDosyasi(), JSON.stringify({ kod: String(kod).replace(/\s+/g, '') }, null, 2));
    return d;
  },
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
  klasoruAc: () => ipcRenderer.invoke('klasoruAc'),
  veriGonder: () => ipcRenderer.invoke('veriGonder'),
  odakDuzelt: () => ipcRenderer.send('odakDuzelt')
});
