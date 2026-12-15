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

const AYAR_KLASORU = ipcRenderer.sendSync('ayarKlasoru');
const lisansDosyasi = () => path.join(AYAR_KLASORU, 'lisans.json');
const kayitliLisans = () => {
  for (const d of [lisansDosyasi(), path.join(KLASOR, 'lisans.json')]) {   // eski sürüm veri klasörüne yazıyordu
    try { return JSON.parse(fs.readFileSync(d, 'utf8')).kod; } catch { }
  }
  return '';
};
// Şifre sıfırlama kodu: Lisans Üretici'den o bilgisayar ve gün için üretilir
const sifirlamaKoduCoz = (kod) => {
  try {
    const [veri, imza] = String(kod || '').replace(/\s+/g, '').split('.');
    const anahtar = crypto.createPublicKey({ key: LISANS_ACIK_ANAHTAR, format: 'jwk' });
    if (!veri || !imza || !crypto.verify('sha256', Buffer.from(veri), { key: anahtar, dsaEncoding: 'ieee-p1363' }, b64url(imza))) return 'Sıfırlama kodu geçersiz.';
    const l = JSON.parse(b64url(veri).toString('utf8'));
    if (l.r !== 'sifirla') return 'Bu bir şifre sıfırlama kodu değil.';
    if (l.m !== BILGISAYAR_KODU) return 'Bu kod başka bir bilgisayar için üretilmiş.';
    const fark = Math.abs(Date.now() - new Date(l.t + 'T12:00:00').getTime()) / 86400000;
    if (!(fark <= 1.5)) return 'Sıfırlama kodunun süresi dolmuş; yeni kod isteyin.';
    return '';
  } catch { return 'Sıfırlama kodu okunamadı.'; }
};

// ---------- Ortak (ağ) klasör güvenliği ----------
const surumler = {};
const KILIT = path.join(KLASOR, '.kayit.kilit');
const bekle = (ms) => Atomics.wait(new Int32Array(new SharedArrayBuffer(4)), 0, 0, ms);
const kilitAl = () => {
  const son = Date.now() + 8000;
  for (;;) {
    try { fs.writeFileSync(KILIT, JSON.stringify({ pc: os.hostname(), t: Date.now() }), { flag: 'wx' }); return; }
    catch (e) {
      if (e.code !== 'EEXIST') return; // kilit oluşturulamıyorsa (salt okunur vb.) yazma yine de denensin
      try { if (Date.now() - fs.statSync(KILIT).mtimeMs > 20000) { fs.unlinkSync(KILIT); continue; } } catch { continue; }
      if (Date.now() > son) {
        let kim = ''; try { kim = JSON.parse(fs.readFileSync(KILIT, 'utf8')).pc; } catch { }
        throw new Error(`Kayıt dosyası şu anda ${kim || 'başka bir bilgisayar'} tarafından kaydediliyor. Birkaç saniye sonra tekrar deneyin.`);
      }
      bekle(150);
    }
  }
};
const kilitBirak = () => { try { const k = JSON.parse(fs.readFileSync(KILIT, 'utf8')); if (k.pc === os.hostname()) fs.unlinkSync(KILIT); } catch { } };
let oturumAdi = '';
const oturumDosyasi = () => path.join(KLASOR, 'oturumlar', os.hostname().replace(/[^\w.-]/g, '_') + '.json');
const oturumYaz = () => {
  try { fs.mkdirSync(path.join(KLASOR, 'oturumlar'), { recursive: true }); fs.writeFileSync(oturumDosyasi(), JSON.stringify({ pc: os.hostname(), kullanici: oturumAdi, t: Date.now() })); } catch { }
};
oturumYaz();
setInterval(oturumYaz, 60000);
window.addEventListener('beforeunload', () => { try { fs.unlinkSync(oturumDosyasi()); } catch { } });

contextBridge.exposeInMainWorld('masaustu', {
  bilgisayarKodu: BILGISAYAR_KODU,
  lisansDurumu: () => kayitliLisans() ? lisansCoz(kayitliLisans()) : { gecerli: false, neden: '' },
  lisansKaydet: (kod) => {
    const d = lisansCoz(kod);
    if (d.gecerli) fs.mkdirSync(AYAR_KLASORU, { recursive: true }), fs.writeFileSync(lisansDosyasi(), JSON.stringify({ kod: String(kod).replace(/\s+/g, '') }, null, 2));
    return d;
  },
  veriKlasoru: KLASOR,
  dosyaOku: (ad, takipsiz) => {
    const p = yol(ad);
    if (!fs.existsSync(p)) return null;
    if (!takipsiz) surumler[ad] = fs.statSync(p).mtimeMs;
    return fs.readFileSync(p).toString('base64');
  },
  // Dosya, bu programın son okumasından sonra başka bir bilgisayarda değişti mi?
  dosyaDegistiMi: (ad) => {
    const p = yol(ad);
    return fs.existsSync(p) && surumler[ad] !== undefined && fs.statSync(p).mtimeMs !== surumler[ad];
  },
  dosyaYaz: (ad, base64) => {
    const p = yol(ad);
    kilitAl();
    try {
      if (ad === 'isyonetim.xlsx' && fs.existsSync(p) && surumler[ad] !== undefined && fs.statSync(p).mtimeMs !== surumler[ad])
        throw new Error('Kayıt dosyası şu anda başka bir bilgisayarda güncellendi. Lütfen işlemi tekrar yapın (gerekirse önce sayfayı yenileyin).');
      // Günün ilk değişikliğinden önce eski dosyanın yedeğini al
      if (fs.existsSync(p)) {
        const uzanti = path.extname(ad);
        const yedek = path.join(KLASOR, 'yedekler', `${path.basename(ad, uzanti)}_${bugun()}${uzanti}`);
        if (!fs.existsSync(yedek)) fs.copyFileSync(p, yedek);
      }
      const gecici = p + '.' + os.hostname() + '.tmp';
      fs.writeFileSync(gecici, Buffer.from(base64, 'base64'));
      fs.renameSync(gecici, p);
      surumler[ad] = fs.statSync(p).mtimeMs;
      return true;
    } finally { kilitBirak(); }
  },
  oturumKullanici: (ad) => { oturumAdi = String(ad || ''); oturumYaz(); },
  aktifOturumlar: () => {
    const d = path.join(KLASOR, 'oturumlar');
    if (!fs.existsSync(d)) return [];
    return fs.readdirSync(d).filter(f => f.endsWith('.json')).map(f => { try { return JSON.parse(fs.readFileSync(path.join(d, f), 'utf8')); } catch { return null; } })
      .filter(o => o && o.pc !== os.hostname() && Date.now() - o.t < 3 * 60000);
  },
  agKlasoruMu: () => /^(\\\\|\/\/)/.test(KLASOR) || /^[A-Z]:/i.test(KLASOR) && !/^C:/i.test(KLASOR) && ipcRenderer.sendSync('agSurucusuMu', KLASOR.slice(0, 2)),
  bilgisayarAdi: os.hostname(),
  kurulumVar: () => fs.existsSync(kullaniciDosyasi()) && fs.existsSync(path.join(KLASOR, 'isyonetim.xlsx')),
  kullanicilar: () => {
    // Uygulamanın beklediği biçim: { ad: { password, role, ilce, personelBirimAdi, birimler, yonetici } }
    const sonuc = {};
    for (const [ad, v] of Object.entries(kullanicilariOku())) {
      if (v.role === 'admin') sonuc[ad] = { password: v.ozet, role: 'admin', ilce: 'Tümü', yonetici: true };
      else if (v.birimler === 'tumu') sonuc[ad] = { password: v.ozet, role: 'admin', ilce: 'Tüm birimler', yonetici: false };
      else if (Array.isArray(v.birimler)) sonuc[ad] = { password: v.ozet, role: 'admin', ilce: v.birimler.join(', '), birimler: v.birimler, yonetici: false };
      else sonuc[ad] = { password: v.ozet, role: 'admin', ilce: v.ilce, birimler: [v.ilce], yonetici: false }; // eski tek birimli kayıt
    }
    return sonuc;
  },
  kullaniciListesi: () => Object.entries(kullanicilariOku()).map(([ad, v]) => ({
    ad, yonetici: v.role === 'admin',
    birimler: v.role === 'admin' ? 'tumu' : (v.birimler || [v.ilce])
  })),
  sifreOzet: (ad, sifre) => {
    const k = kullanicilariOku()[String(ad || '').toLowerCase().trim()];
    return k ? ozet(k.tuz, sifre) : '__yok__' + Math.random();
  },
  // yetki: 'yonetici' | 'kullanici'; birimler: 'tumu' veya birim adları dizisi; sifre boşsa mevcut şifre korunur
  kullaniciKaydet: (ad, sifre, yetki, birimler) => {
    ad = String(ad || '').toLowerCase().trim();
    if (!/^[a-z0-9._-]{3,30}$/.test(ad)) throw new Error('Kullanıcı adı 3-30 karakter olmalı; yalnızca küçük harf (Türkçe karakter olmadan), rakam, nokta, tire içerebilir.');
    const k = kullanicilariOku();
    const eski = k[ad];
    if (!eski && String(sifre || '').length < 4) throw new Error('Şifre en az 4 karakter olmalı.');
    if (sifre && String(sifre).length < 4) throw new Error('Şifre en az 4 karakter olmalı.');
    if (yetki !== 'yonetici' && birimler !== 'tumu' && (!Array.isArray(birimler) || !birimler.length)) throw new Error('En az bir birim seçin.');
    if (eski && eski.role === 'admin' && yetki !== 'yonetici' && Object.values(k).filter(v => v.role === 'admin').length <= 1) throw new Error('Son yöneticinin yetkisi kaldırılamaz.');
    let tuz = eski ? eski.tuz : crypto.randomBytes(16).toString('hex'), oz = eski ? eski.ozet : '';
    if (sifre) { tuz = crypto.randomBytes(16).toString('hex'); oz = ozet(tuz, sifre); }
    k[ad] = yetki === 'yonetici' ? { tuz, ozet: oz, role: 'admin', ilce: 'Tümü' } : { tuz, ozet: oz, role: 'kullanici', birimler };
    fs.writeFileSync(kullaniciDosyasi(), JSON.stringify(k, null, 2));
  },
  sifreDegistir: (ad, eskiSifre, yeniSifre) => {
    const k = kullanicilariOku(); const v = k[ad];
    if (!v || ozet(v.tuz, eskiSifre) !== v.ozet) throw new Error('Mevcut şifre hatalı.');
    if (String(yeniSifre || '').length < 4) throw new Error('Yeni şifre en az 4 karakter olmalı.');
    v.tuz = crypto.randomBytes(16).toString('hex'); v.ozet = ozet(v.tuz, yeniSifre);
    fs.writeFileSync(kullaniciDosyasi(), JSON.stringify(k, null, 2));
  },
  sifreSifirla: (kod, ad, yeniSifre) => {
    const h = sifirlamaKoduCoz(kod); if (h) throw new Error(h);
    const k = kullanicilariOku(); const v = k[String(ad || '').toLowerCase().trim()];
    if (!v) throw new Error('Kullanıcı bulunamadı.');
    if (String(yeniSifre || '').length < 4) throw new Error('Yeni şifre en az 4 karakter olmalı.');
    v.tuz = crypto.randomBytes(16).toString('hex'); v.ozet = ozet(v.tuz, yeniSifre);
    fs.writeFileSync(kullaniciDosyasi(), JSON.stringify(k, null, 2));
  },
  kullaniciSil: (ad) => {
    const k = kullanicilariOku();
    if (k[ad] && k[ad].role === 'admin' && Object.values(k).filter(v => v.role === 'admin').length <= 1) throw new Error('Son yönetici silinemez.');
    delete k[ad];
    fs.writeFileSync(kullaniciDosyasi(), JSON.stringify(k, null, 2));
  },
  excelSec: () => ipcRenderer.invoke('excelSec'),
  pdfKaydet: (html, ad) => ipcRenderer.invoke('pdfKaydet', html, ad),
  dosyaKaydetDialog: (base64, ad) => ipcRenderer.invoke('dosyaKaydetDialog', base64, ad),
  klasoruAc: () => ipcRenderer.invoke('klasoruAc'),
  klasorDegistir: () => ipcRenderer.invoke('klasorDegistir'),
  veriGonder: () => ipcRenderer.invoke('veriGonder'),
  odakDuzelt: () => ipcRenderer.send('odakDuzelt')
});
