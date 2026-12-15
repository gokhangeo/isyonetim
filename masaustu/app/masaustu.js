// =====================================================================
//  İş Yönetim Sistemi - Masaüstü katmanı
//  Web sürümündeki GitHub okuma/yazma isteklerini bilgisayardaki veri
//  klasörüne yönlendirir; ilk kurulum, kullanıcı ve personel yönetimi ekler.
// =====================================================================
(() => {
    const M = window.masaustu;
    const VARSAYILAN_ISLER = ['LİHKAB', 'HAZIR_BEYANNAME', 'MAHKEME KARARI', 'KAMULAŞTIRMA', '18-UYG.', 'DÜZELTME',
        'TOPLULAŞTIRMA', 'MAKS', 'ÇAP', 'APL.', 'AİLE KONUTU', '3091', 'MÜLK. RAPORU', '3B', 'PAYDAŞ KURUM TALEP',
        'CİNS DEĞ.', 'YAPISIZKEN YAPILI HALE GELME', 'YAPILIYKEN YAPISIZ HALE GELME', 'TARIMSAL CİNS DEĞ.',
        'İMAR BARIŞI', 'İFRAZ-TEVHİD-TERK', 'İHDAS', 'KÜLTÜR', 'VERİ YÜKLEME'];
    const KAYIT_BASLIK = ['Kayıt No', 'Tarih', 'Birim', 'Parsel Sayısı', 'İş', 'Personeller'];

    // ---------- 1) GitHub API isteklerini yerel dosyalara yönlendir ----------
    const asilFetch = window.fetch.bind(window);
    const json = (veri, durum = 200) => new Response(JSON.stringify(veri), { status: durum, headers: { 'Content-Type': 'application/json' } });
    window.fetch = async (girdi, ayar = {}) => {
        const url = typeof girdi === 'string' ? girdi : girdi.url;
        const icerik = url.match(/api\.github\.com\/repos\/[^/]+\/[^/]+\/contents\/([^?#]+)/);
        const blob = url.match(/api\.github\.com\/repos\/[^/]+\/[^/]+\/git\/blobs\/yerel:([^?#]+)/);
        try {
            if (blob) {
                const b = M.dosyaOku(decodeURIComponent(blob[1]));
                return b === null ? json({ message: 'Not Found' }, 404) : json({ content: b });
            }
            if (icerik) {
                const ad = decodeURIComponent(icerik[1]);
                if ((ayar.method || 'GET').toUpperCase() === 'PUT') {
                    const govde = JSON.parse(ayar.body);
                    M.dosyaYaz(ad, govde.content);
                    return json({ content: { sha: 'yerel:' + ad } });
                }
                const b = M.dosyaOku(ad);
                return b === null ? json({ message: 'Not Found' }, 404) : json({ sha: 'yerel:' + ad, content: b });
            }
        } catch (e) {
            return json({ message: e.message }, 500);
        }
        if (/^https?:/i.test(url)) return json({ message: 'Masaüstü sürümünde internet bağlantısı kullanılmaz' }, 404);
        return asilFetch(girdi, ayar);
    };

    // ---------- Yardımcılar ----------
    const wbBase64 = (wb) => XLSX.write(wb, { bookType: 'xlsx', type: 'base64' });
    const sayfaBul = (wb, ...adlar) => wb.SheetNames.find(s => adlar.some(a => s.trim().toLocaleLowerCase('tr-TR') === a));
    const temizSayfaAdi = (s) => String(s).replace(/[\[\]:*?/\\]/g, '-').slice(0, 31).trim();
    const tekil = (arr) => [...new Set(arr.map(x => String(x ?? '').trim()).filter(Boolean))];

    // Personel Excel'ini okuyup uygulamanın kullandığı çalışma kitabını oluşturur/günceller.
    const excelIceAktar = (base64, mevcutWb) => {
        const kaynak = XLSX.read(base64, { type: 'base64' });
        const pAdi = sayfaBul(kaynak, 'personel') || kaynak.SheetNames[0];
        const satirlar = XLSX.utils.sheet_to_json(kaynak.Sheets[pAdi], { header: 1, defval: '' })
            .filter(r => r && String(r[0] || '').trim());
        if (satirlar.length && /ad|isim|personel/i.test(String(satirlar[0][0]))) satirlar.shift();
        const personel = satirlar.map(r => [String(r[0]).trim(), String(r[1] || '').trim(), String(r[2] || '').trim() || 'Merkez']);
        if (!personel.length) throw new Error(`'${pAdi}' sayfasında personel bulunamadı. Sütunlar: Ad Soyad | Unvan | Birim olmalı.`);

        const bAdi = sayfaBul(kaynak, 'birim', 'birimler');
        let birimler = bAdi ? tekil(XLSX.utils.sheet_to_json(kaynak.Sheets[bAdi], { header: 1 }).map(r => r[0])) : [];
        birimler = birimler.filter(b => !/^birim/i.test(b));
        if (!birimler.length) birimler = tekil(personel.map(p => p[2]));
        birimler = birimler.map(temizSayfaAdi);

        const iAdi = sayfaBul(kaynak, 'işler', 'isler', 'iş türleri', 'is turleri');
        let isler = iAdi ? tekil(XLSX.utils.sheet_to_json(kaynak.Sheets[iAdi], { header: 1 }).map(r => r[0])) : [];
        isler = isler.filter(i => !/^iş türü|^is turu/i.test(i));
        if (!isler.length) isler = mevcutWb && sayfaBul(mevcutWb, 'işler')
            ? tekil(XLSX.utils.sheet_to_json(mevcutWb.Sheets[sayfaBul(mevcutWb, 'işler')], { header: 1 }).map(r => r[0]))
            : VARSAYILAN_ISLER;

        const wb = mevcutWb || XLSX.utils.book_new();
        const koy = (ad, sayfa) => {
            const var_ = sayfaBul(wb, ad.toLocaleLowerCase('tr-TR'));
            if (var_) wb.Sheets[var_] = sayfa; else XLSX.utils.book_append_sheet(wb, sayfa, ad);
        };
        if (!sayfaBul(wb, 'kayitlar')) koy('Kayitlar', XLSX.utils.aoa_to_sheet([KAYIT_BASLIK]));
        koy('Personel', XLSX.utils.aoa_to_sheet([['Ad Soyad', 'Unvan', 'Birim'], ...personel]));
        koy('İşler', XLSX.utils.aoa_to_sheet(isler.map(i => [i])));
        koy('Birim', XLSX.utils.aoa_to_sheet(birimler.map(b => [b])));
        birimler.forEach(b => { if (!sayfaBul(wb, b.toLocaleLowerCase('tr-TR'))) XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([KAYIT_BASLIK]), b); });
        return { wb, personelSayisi: personel.length, birimler, isSayisi: isler.length };
    };

    const sablonIndir = async () => {
        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([
            ['Ad Soyad', 'Unvan', 'Birim'],
            ['AHMET YILMAZ', 'Mühendis', 'Merkez'],
            ['AYŞE KAYA', 'Tekniker', 'Merkez'],
            ['MEHMET DEMİR', 'K.Teknisyeni', 'Şube 2']
        ]), 'Personel');
        XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['Merkez'], ['Şube 2']]), 'Birim');
        XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(VARSAYILAN_ISLER.map(i => [i])), 'İşler');
        XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([
            ['AÇIKLAMA'],
            ['Personel sayfası: A sütunu Ad Soyad, B sütunu Unvan, C sütunu Birim (ilk satır başlıktır).'],
            ['Unvanda "Mühendis" geçenler Mühendisler grubunda; Tekniker/Teknisyen geçenler Tekniker grubunda listelenir.'],
            ['Birim sayfası: her satıra bir birim adı (başlık yok). Boş bırakılırsa birimler Personel sayfasından alınır.'],
            ['İşler sayfası: her satıra bir iş türü (başlık yok). Boş bırakılırsa varsayılan iş türleri kullanılır.'],
            ['Personel sayfasındaki Birim adları, Birim sayfasındaki adlarla aynı yazılmalıdır.']
        ]), 'Açıklama');
        await M.dosyaKaydetDialog(wbBase64(wb), 'Personel_Sablonu.xlsx');
    };

    // ---------- Ortak pencere (modal) ----------
    const stil = document.createElement('style');
    stil.textContent = `
        .mu-perde{position:fixed;inset:0;background:rgba(0,20,60,.75);z-index:2147483647;display:flex;align-items:center;justify-content:center;padding:16px;font-family:inherit}
        .mu-kutu{background:#fff;border-radius:14px;max-width:560px;width:100%;max-height:92vh;overflow:auto;padding:28px;box-shadow:0 20px 50px rgba(0,0,0,.4);color:#1f2937}
        .mu-kutu h2{color:#002D72;font-size:22px;font-weight:800;margin:0 0 6px}
        .mu-kutu p{font-size:13px;color:#4b5563;margin:0 0 14px;line-height:1.5}
        .mu-kutu label{display:block;font-size:12px;font-weight:700;color:#002D72;margin:10px 0 4px;text-transform:uppercase}
        .mu-kutu input,.mu-kutu select{width:100%;padding:9px 11px;border:1px solid #cbd5e1;border-radius:8px;font-size:14px;box-sizing:border-box}
        .mu-btn{background:#002D72;color:#fff;border:0;border-radius:8px;padding:10px 16px;font-weight:700;cursor:pointer;font-size:14px}
        .mu-btn:disabled{opacity:.5;cursor:not-allowed}
        .mu-btn.sari{background:#FBB03B;color:#002D72}.mu-btn.gri{background:#e5e7eb;color:#1f2937}.mu-btn.kirmizi{background:#dc2626}
        .mu-hata{color:#dc2626;font-size:13px;font-weight:600;min-height:18px;margin-top:10px}
        .mu-tamam{color:#15803d;font-size:13px;font-weight:600;margin-top:6px}
        .mu-tablo{width:100%;border-collapse:collapse;font-size:13px;margin-top:8px}.mu-tablo td,.mu-tablo th{border-bottom:1px solid #e5e7eb;padding:6px;text-align:left}
        .mu-ust-btn{background:#fff;color:#002D72;font-weight:700;padding:4px 10px;border-radius:8px;font-size:11px;display:flex;flex-direction:column;align-items:center;gap:2px;border:0;cursor:pointer}
        .mu-ust-btn i{font-size:16px}
        #appTabs,#megsisView{display:none!important}`;
    document.head.appendChild(stil);

    const pencere = (html) => {
        const d = document.createElement('div');
        d.className = 'mu-perde';
        d.innerHTML = `<div class="mu-kutu">${html}</div>`;
        document.body.appendChild(d);
        return d;
    };

    // ---------- 2) İlk kurulum sihirbazı ----------
    const kurulumGoster = () => {
        const login = document.getElementById('login-overlay');
        if (login) login.style.display = 'none';
        let excel = null;
        const p = pencere(`
            <h2>İlk Kurulum</h2>
            <p>Hoş geldiniz. Program internetsiz çalışır; tüm kayıtlar bu bilgisayarda
            <b>${M.veriKlasoru}</b> klasörüne otomatik kaydedilir ve her gün yedeklenir.</p>
            <label>Yönetici kullanıcı adı</label><input id="muAd" value="yonetici" autocomplete="off">
            <label>Şifre</label><input id="muSifre" type="password">
            <label>Şifre (tekrar)</label><input id="muSifre2" type="password">
            <label>Personel listesi (Excel)</label>
            <div style="display:flex;gap:8px;flex-wrap:wrap">
                <button class="mu-btn sari" id="muExcel">Excel Dosyası Seç</button>
                <button class="mu-btn gri" id="muSablon">Örnek Şablon İndir</button>
            </div>
            <div id="muExcelBilgi" class="mu-tamam"></div>
            <p style="margin-top:10px">Excel'de <b>Personel</b> sayfası olmalı: Ad Soyad | Unvan | Birim.
            İsteğe bağlı <b>Birim</b> ve <b>İşler</b> sayfaları da okunur. Personel daha sonra yönetici menüsünden yeniden aktarılabilir.</p>
            <div class="mu-hata" id="muHata"></div>
            <button class="mu-btn" id="muKur" style="width:100%;margin-top:6px">Kurulumu Tamamla</button>`);
        const hata = (m) => { p.querySelector('#muHata').textContent = m; };
        p.querySelector('#muSablon').onclick = () => sablonIndir().catch(e => hata(e.message));
        p.querySelector('#muExcel').onclick = async () => {
            hata('');
            const b = await M.excelSec();
            if (!b) return;
            try {
                const s = excelIceAktar(b);
                excel = s.wb;
                p.querySelector('#muExcelBilgi').textContent = `✓ ${s.personelSayisi} personel, ${s.birimler.length} birim (${s.birimler.join(', ')}), ${s.isSayisi} iş türü okundu.`;
            } catch (e) { excel = null; p.querySelector('#muExcelBilgi').textContent = ''; hata(e.message); }
        };
        p.querySelector('#muKur').onclick = () => {
            hata('');
            const ad = p.querySelector('#muAd').value, s1 = p.querySelector('#muSifre').value, s2 = p.querySelector('#muSifre2').value;
            if (s1 !== s2) return hata('Şifreler aynı değil.');
            if (!excel) return hata('Lütfen personel Excel dosyasını seçin.');
            try {
                M.kullaniciKaydet(ad, s1, 'admin');
                M.dosyaYaz('isyonetim.xlsx', wbBase64(excel));
                sessionStorage.clear();
                location.reload();
            } catch (e) { hata(e.message); }
        };
    };

    // ---------- 3) Yönetici araçları ----------
    const birimListesi = () => {
        const b = M.dosyaOku('isyonetim.xlsx');
        if (!b) return [];
        const wb = XLSX.read(b, { type: 'base64' });
        const s = sayfaBul(wb, 'birim');
        return s ? tekil(XLSX.utils.sheet_to_json(wb.Sheets[s], { header: 1 }).map(r => r[0])) : [];
    };

    const kullanicilarGoster = () => {
        const p = pencere(`<h2>Kullanıcılar</h2>
            <p>Yönetici tüm birimleri görür. Birim kullanıcısı yalnızca kendi biriminin kayıtlarını ve personelini görür.</p>
            <table class="mu-tablo" id="muListe"></table>
            <h2 style="font-size:16px;margin-top:18px">Yeni kullanıcı / şifre değiştir</h2>
            <label>Kullanıcı adı</label><input id="muYAd" autocomplete="off">
            <label>Şifre</label><input id="muYSifre" type="password">
            <label>Yetki</label><select id="muYRol"><option value="ilce">Birim kullanıcısı</option><option value="admin">Yönetici</option></select>
            <label>Birim</label><select id="muYBirim">${birimListesi().map(b => `<option>${b}</option>`).join('')}</select>
            <div class="mu-hata" id="muHata"></div>
            <div style="display:flex;gap:8px;justify-content:flex-end"><button class="mu-btn gri" id="muKapat">Kapat</button><button class="mu-btn" id="muEkle">Kaydet</button></div>`);
        const hata = (m) => { p.querySelector('#muHata').textContent = m; };
        const listele = () => {
            p.querySelector('#muListe').innerHTML = '<tr><th>Kullanıcı</th><th>Yetki</th><th>Birim</th><th></th></tr>' +
                M.kullaniciListesi().map(k => `<tr><td>${k.ad}</td><td>${k.role === 'admin' ? 'Yönetici' : 'Birim'}</td><td>${k.ilce}</td>
                <td style="text-align:right"><button class="mu-btn kirmizi" style="padding:4px 10px;font-size:12px" data-sil="${k.ad}">Sil</button></td></tr>`).join('');
            p.querySelectorAll('[data-sil]').forEach(b => b.onclick = () => {
                if (!confirm(`'${b.dataset.sil}' kullanıcısı silinsin mi?`)) return;
                try { M.kullaniciSil(b.dataset.sil); listele(); } catch (e) { hata(e.message); }
            });
        };
        listele();
        p.querySelector('#muYRol').onchange = (e) => { p.querySelector('#muYBirim').disabled = e.target.value === 'admin'; };
        p.querySelector('#muKapat').onclick = () => p.remove();
        p.querySelector('#muEkle').onclick = () => {
            hata('');
            try {
                M.kullaniciKaydet(p.querySelector('#muYAd').value, p.querySelector('#muYSifre').value, p.querySelector('#muYRol').value, p.querySelector('#muYBirim').value);
                p.querySelector('#muYAd').value = ''; p.querySelector('#muYSifre').value = '';
                listele();
            } catch (e) { hata(e.message); }
        };
    };

    const personelAktar = async () => {
        if (!confirm('Personel listesi seçeceğiniz Excel dosyasından yeniden alınacak. İş kayıtlarınız korunur. Devam edilsin mi?')) return;
        const b = await M.excelSec();
        if (!b) return;
        try {
            const mevcut = XLSX.read(M.dosyaOku('isyonetim.xlsx'), { type: 'base64' });
            const s = excelIceAktar(b, mevcut);
            M.dosyaYaz('isyonetim.xlsx', wbBase64(s.wb));
            alert(`${s.personelSayisi} personel, ${s.birimler.length} birim, ${s.isSayisi} iş türü aktarıldı.`);
            location.reload();
        } catch (e) { alert('Aktarım hatası: ' + e.message); }
    };

    const esc = (v) => String(v ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

    const isTurleriGoster = () => {
        const wb = XLSX.read(M.dosyaOku('isyonetim.xlsx'), { type: 'base64' });
        const sAdi = sayfaBul(wb, 'işler', 'isler');
        let liste = sAdi ? tekil(XLSX.utils.sheet_to_json(wb.Sheets[sAdi], { header: 1 }).map(r => r[0])) : [];
        const p = pencere(`<h2>İş Türleri</h2>
            <p>İş türü ekleyebilir, adını değiştirebilir, silebilir ve sırasını değiştirebilirsiniz.
            Ad değişikliği eski kayıtlardaki iş türü adını değiştirmez.</p>
            <div id="muIsListe" style="max-height:45vh;overflow:auto"></div>
            <div style="display:flex;gap:8px;margin-top:10px"><input id="muYeniIs" placeholder="Yeni iş türü adı"><button class="mu-btn sari" id="muIsEkle">Ekle</button></div>
            <div class="mu-hata" id="muHata"></div>
            <div style="display:flex;gap:8px;justify-content:flex-end"><button class="mu-btn gri" id="muKapat">Vazgeç</button><button class="mu-btn" id="muIsKaydet">Kaydet</button></div>`);
        const hata = (m) => { p.querySelector('#muHata').textContent = m; };
        const oku = () => { liste = [...p.querySelectorAll('[data-is]')].map(i => i.value.trim()); };
        const ciz = () => {
            p.querySelector('#muIsListe').innerHTML = liste.map((is, i) => `<div style="display:flex;gap:6px;align-items:center;margin-bottom:5px">
                <span style="width:24px;text-align:right;font-size:12px;color:#6b7280">${i + 1}</span>
                <input data-is="${i}" value="${esc(is)}" style="flex:1">
                <button class="mu-btn gri" style="padding:6px 9px" data-yukari="${i}" title="Yukarı">▲</button>
                <button class="mu-btn gri" style="padding:6px 9px" data-asagi="${i}" title="Aşağı">▼</button>
                <button class="mu-btn kirmizi" style="padding:6px 9px" data-issil="${i}" title="Sil">✕</button></div>`).join('');
            p.querySelectorAll('[data-yukari]').forEach(b => b.onclick = () => { oku(); const i = +b.dataset.yukari; if (i > 0) [liste[i - 1], liste[i]] = [liste[i], liste[i - 1]]; ciz(); });
            p.querySelectorAll('[data-asagi]').forEach(b => b.onclick = () => { oku(); const i = +b.dataset.asagi; if (i < liste.length - 1) [liste[i + 1], liste[i]] = [liste[i], liste[i + 1]]; ciz(); });
            p.querySelectorAll('[data-issil]').forEach(b => b.onclick = () => { oku(); liste.splice(+b.dataset.issil, 1); ciz(); });
        };
        ciz();
        p.querySelector('#muIsEkle').onclick = () => {
            oku(); hata('');
            const yeni = p.querySelector('#muYeniIs').value.trim();
            if (!yeni) return;
            if (liste.some(x => x.toLocaleUpperCase('tr-TR') === yeni.toLocaleUpperCase('tr-TR'))) return hata('Bu iş türü zaten var.');
            liste.push(yeni); p.querySelector('#muYeniIs').value = ''; ciz();
            p.querySelector('#muIsListe').scrollTop = 1e6;
        };
        p.querySelector('#muYeniIs').onkeypress = (e) => { if (e.key === 'Enter') p.querySelector('#muIsEkle').click(); };
        p.querySelector('#muKapat').onclick = () => p.remove();
        p.querySelector('#muIsKaydet').onclick = () => {
            oku(); hata('');
            const temiz = liste.filter(Boolean);
            if (!temiz.length) return hata('En az bir iş türü olmalı.');
            if (new Set(temiz.map(x => x.toLocaleUpperCase('tr-TR'))).size !== temiz.length) return hata('Aynı adda iki iş türü var.');
            const sayfa = XLSX.utils.aoa_to_sheet(temiz.map(x => [x]));
            if (sAdi) wb.Sheets[sAdi] = sayfa; else XLSX.utils.book_append_sheet(wb, sayfa, 'İşler');
            try { M.dosyaYaz('isyonetim.xlsx', wbBase64(wb)); location.reload(); } catch (e) { hata(e.message); }
        };
    };

    const ustButonlariEkle = () => {
        const cikis = document.getElementById('logoutBtn');
        if (!cikis || document.getElementById('muKlasorBtn')) return;
        let kullanici = null;
        try { kullanici = JSON.parse(sessionStorage.getItem('loggedInUser')); } catch { }
        const btn = (id, ikon, yazi, fn) => {
            const b = document.createElement('button');
            b.id = id; b.className = 'mu-ust-btn'; b.title = yazi;
            b.innerHTML = `<i class="fa-solid ${ikon}"></i><span>${yazi}</span>`;
            b.onclick = fn;
            cikis.parentNode.insertBefore(b, cikis);
        };
        if (kullanici && kullanici.role === 'admin') {
            btn('muKullaniciBtn', 'fa-users-gear', 'Kullanıcılar', kullanicilarGoster);
            btn('muIsTuruBtn', 'fa-list-check', 'İş Türleri', isTurleriGoster);
            btn('muPersonelBtn', 'fa-file-import', 'Personel Aktar', personelAktar);
        }
        btn('muKlasorBtn', 'fa-folder-open', 'Veri Klasörü', () => M.klasoruAc());
    };

    document.addEventListener('DOMContentLoaded', () => {
        if (!M.kurulumVar()) { kurulumGoster(); return; }
        const kontrol = setInterval(() => {
            const app = document.getElementById('main-app-wrapper');
            if (app && getComputedStyle(app).display !== 'none') { ustButonlariEkle(); clearInterval(kontrol); }
        }, 500);
    });
})();
