# İş Yönetim Sistemi – Masaüstü (Windows)

Web sürümündeki iş yönetimi uygulamasının internetsiz çalışan Windows programı.
Web sürümü (https://gokhangeo.github.io/isyonetim/) aynen çalışmaya devam eder; bu program ondan bağımsızdır.

## İndirme

`indir/` klasöründe iki dosya bulunur:

- **IsYonetim-Kurulum.exe** – Bilgisayara kurar, masaüstüne kısayol ekler.
- **IsYonetim-Tasinabilir.exe** – Kurulum gerektirmez; çift tıklayınca çalışır (USB bellekten de).

Windows ilk açılışta "Windows bilgisayarınızı korudu" uyarısı gösterebilir: **Ek bilgi → Yine de çalıştır**.

## İlk açılış

1. Yönetici kullanıcı adı ve şifresi belirlenir.
2. Personel listesi Excel'den bir kez alınır (örnek şablon ekrandan indirilebilir):
   - **Personel** sayfası: Ad Soyad | Unvan | Birim (ilk satır başlık)
   - **Birim** sayfası (isteğe bağlı): her satıra bir birim
   - **İşler** sayfası (isteğe bağlı): her satıra bir iş türü

## Veriler

Tüm kayıtlar `Belgeler\IsYonetimVerileri` klasöründe tutulur ve her açılışta otomatik yüklenir:

- `isyonetim.xlsx` – iş kayıtları, personel, birimler, iş türleri
- `kullanicilar.json` – kullanıcılar (şifreler özetlenmiş olarak saklanır)
- `notlar.json`, `durumlar.json`, `robot_ayar.json`
- `yedekler\` – her günün ilk değişikliğinden önce alınan otomatik yedek

Yönetici menüsü: **İş Türleri** (ekle/sil/adını değiştir/sırala), **Kullanıcılar** (birim kullanıcıları ekleme),
**Personel Aktar** (Excel'den yeniden alma; kayıtlar korunur), **Veri Klasörü**.

## Geliştirme

Program, depodaki web sürümünden (`../index.html`) `build/donustur.js` ile otomatik üretilir;
web sürümü değiştiğinde GitHub Actions exe dosyalarını yeniden derleyip `indir/` klasörüne koyar.

```bash
npm ci
npm start      # programı çalıştır
npm run dist   # Windows exe derle (Windows'ta)
```
