// =====================================================================
//  İş Yönetim Sistemi - Masaüstü katmanı
//  Web sürümündeki GitHub okuma/yazma isteklerini bilgisayardaki veri
//  klasörüne yönlendirir; ilk kurulum, kullanıcı ve personel yönetimi ekler.
// =====================================================================
(() => {
    const M = window.masaustu;

    // Windows'ta standart uyarı/onay kutusundan sonra yazı alanları klavye almıyordu: odağı geri ver
    const asilAlert = window.alert.bind(window), asilConfirm = window.confirm.bind(window);
    window.alert = (m) => { asilAlert(m); M.odakDuzelt(); };
    window.confirm = (m) => { const c = asilConfirm(m); M.odakDuzelt(); return c; };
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
        .mu-perde{position:fixed;left:0;right:0;bottom:0;top:0;background:rgba(0,20,60,.75);z-index:2147483647;display:flex;align-items:center;justify-content:center;padding:16px;font-family:inherit}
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
        #appTabs,#megsisView{display:none!important}
        #muBaslik{position:fixed;top:0;left:0;right:0;height:40px;z-index:2147483646;display:flex;align-items:center;gap:10px;padding:0 150px 0 14px;
            background:linear-gradient(90deg,#001a45,#002D72 55%,#0a3d8f);color:#fff;-webkit-app-region:drag;user-select:none;box-shadow:0 2px 10px rgba(0,0,0,.35);font-family:inherit}
        #muBaslik img{width:22px;height:22px;border-radius:6px}
        #muBaslik .ad{font-weight:800;font-size:14px;letter-spacing:.3px}
        #muBaslik .telif{font-size:11px;opacity:.6;margin-left:8px}
        #main-app-wrapper header > div:nth-child(2){display:none}
        #main-app-wrapper header{grid-template-columns:1fr auto!important}
        #muBaslik .lisans{margin-left:auto;font-size:11px;background:rgba(251,176,59,.18);color:#FBB03B;padding:3px 10px;border-radius:999px;font-weight:700}
        body{padding-top:40px!important}
        #login-overlay{top:40px!important;height:calc(100% - 40px)!important}
        .mu-perde{top:40px!important}
        #main-app-wrapper header{border-radius:22px!important;box-shadow:0 10px 30px rgba(0,20,60,.35)!important}
        #main-app-wrapper main{border-radius:22px!important;box-shadow:0 10px 30px rgba(0,20,60,.25)!important}
        #main-app-wrapper main > div > div, #main-app-wrapper .rounded-lg{border-radius:16px}
        #main-app-wrapper button{border-radius:12px}
        #login-box{border-radius:24px!important}
        .mu-kutu{border-radius:22px}
        ::-webkit-scrollbar{width:10px;height:10px}::-webkit-scrollbar-thumb{background:#94a3b8;border-radius:10px;border:2px solid transparent;background-clip:padding-box}
        .mu-robot-mod{display:flex;align-items:center;gap:4px;margin-bottom:8px;font-size:12px;font-weight:700;color:#002D72}
        .mu-robot-mod span{margin-right:6px}
        .mu-robot-mod button{border:1px solid #cbd5e1;background:#fff;color:#334155;padding:4px 14px;border-radius:999px!important;font-weight:700;cursor:pointer}
        .mu-robot-mod button.secili{background:#002D72;color:#fff;border-color:#002D72}
        body.mu-otomatik #robotUygulaBtn{display:none!important}
        @keyframes muYanSon{0%,100%{opacity:1}50%{opacity:.25}}
        .mu-yanson{animation:muYanSon 1.1s ease-in-out infinite}
        .mu-ust-btn{position:relative}.mu-uyari-nokta{position:absolute;top:-4px;right:-4px;background:#dc2626;color:#fff;border-radius:999px;width:18px;height:18px;font-size:11px;display:flex;align-items:center;justify-content:center;font-weight:800}
        #muUnuttum{display:block;margin-top:12px;font-size:14px;font-weight:600;color:#FBB03B;text-decoration:underline;cursor:pointer;text-align:center}#muUnuttum:hover{color:#fff}`;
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
            <h2>İlk Kurulum</h2><p>Programa her girişte kullanacağınız <b>size özel</b> kullanıcı adı ve şifreyi belirleyin.</p>
            <p>Hoş geldiniz. Program internetsiz çalışır; tüm kayıtlar bu bilgisayarda
            <b>${M.veriKlasoru}</b> klasörüne otomatik kaydedilir ve her gün yedeklenir.</p>
            <label>Kullanıcı adınız</label><input id="muAd" placeholder="örn. ahmet" autocomplete="off">
            <label>Şifre</label><input id="muSifre" type="password">
            <label>Şifre (tekrar)</label><input id="muSifre2" type="password">
            <label>Personel listesi (Excel)</label>
            <div style="display:flex;gap:8px;flex-wrap:wrap">
                <button class="mu-btn sari" id="muExcel">Excel Dosyası Seç</button>
                <button class="mu-btn gri" id="muSablon">Örnek Şablon İndir</button>
            </div>
            <div id="muExcelBilgi" class="mu-tamam"></div>
            <p style="margin-top:10px">Excel'de <b>Personel</b> sayfası olmalı: Ad Soyad | Unvan | Birim.
            İsteğe bağlı <b>Birim</b> ve <b>İşler</b> sayfaları da okunur. Personel daha sonra programın içinden de eklenip çıkarılabilir.</p>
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
                M.kullaniciKaydet(ad, s1, 'yonetici');
                M.dosyaYaz('isyonetim.xlsx', wbBase64(excel));
                sessionStorage.clear();
                location.reload();
            } catch (e) { hata(e.message); }
        };
    };

    // ---------- 3) Yönetici araçları ----------
    const birimListesi = () => {
        const b = M.dosyaOku('isyonetim.xlsx', true);
        if (!b) return [];
        const wb = XLSX.read(b, { type: 'base64' });
        const s = sayfaBul(wb, 'birim');
        return s ? tekil(XLSX.utils.sheet_to_json(wb.Sheets[s], { header: 1 }).map(r => r[0])) : [];
    };

    const kullanicilarGoster = () => {
        const tumBirimler = birimListesi();
        const p = pencere(`<h2>Kullanıcılar</h2>
            <p><b>Yönetici</b> her şeyi görür ve düzenler. <b>Kullanıcı</b> yalnızca yetki verilen birimlerin kayıtlarını ve personelini görür.</p>
            <table class="mu-tablo" id="muListe"></table>
            <h2 style="font-size:16px;margin-top:18px" id="muFormBaslik">Yeni kullanıcı</h2>
            <label>Kullanıcı adı</label><input id="muYAd" autocomplete="off">
            <label>Şifre <span id="muSifreNot" style="font-weight:400;color:#6b7280"></span></label><input id="muYSifre" type="password">
            <label>Yetki</label><select id="muYRol"><option value="kullanici">Kullanıcı</option><option value="yonetici">Yönetici</option></select>
            <div id="muBirimAlan"><label>Yetkili birimler</label>
                <label style="font-weight:600;display:flex;gap:6px;align-items:center"><input type="checkbox" id="muTum" style="width:auto"> Tüm birimler</label>
                <div id="muBirimKutular" style="display:grid;grid-template-columns:1fr 1fr;gap:4px;max-height:150px;overflow:auto;border:1px solid #e5e7eb;border-radius:8px;padding:6px">
                ${tumBirimler.map(b => `<label style="font-weight:400;display:flex;gap:6px;align-items:center;margin:0"><input type="checkbox" data-birim="${esc(b)}" style="width:auto"> ${esc(b)}</label>`).join('')}</div></div>
            <div class="mu-hata" id="muHata"></div>
            <div style="display:flex;gap:8px;justify-content:flex-end"><button class="mu-btn gri" id="muYeni">Temizle</button><button class="mu-btn gri" id="muKapat">Kapat</button><button class="mu-btn" id="muEkle">Kaydet</button></div>`);
        const $ = (q) => p.querySelector(q);
        const hata = (m) => { $('#muHata').textContent = m; };
        const alanGuncelle = () => {
            $('#muBirimAlan').style.display = $('#muYRol').value === 'yonetici' ? 'none' : '';
            p.querySelectorAll('[data-birim]').forEach(c => c.disabled = $('#muTum').checked);
        };
        const formDoldur = (k) => {
            $('#muYAd').value = k ? k.ad : ''; $('#muYAd').readOnly = !!k; $('#muYSifre').value = '';
            $('#muFormBaslik').textContent = k ? `Düzenle: ${k.ad}` : 'Yeni kullanıcı';
            $('#muSifreNot').textContent = k ? '(boş bırakılırsa değişmez)' : '';
            $('#muYRol').value = k && k.yonetici ? 'yonetici' : 'kullanici';
            $('#muTum').checked = !!k && !k.yonetici && k.birimler === 'tumu';
            p.querySelectorAll('[data-birim]').forEach(c => c.checked = !!(k && Array.isArray(k.birimler) && k.birimler.includes(c.dataset.birim)));
            alanGuncelle(); hata('');
        };
        const listele = () => {
            const liste = M.kullaniciListesi();
            $('#muListe').innerHTML = '<tr><th>Kullanıcı</th><th>Yetki</th><th>Birimler</th><th></th></tr>' +
                liste.map(k => `<tr><td>${esc(k.ad)}</td><td>${k.yonetici ? 'Yönetici' : 'Kullanıcı'}</td><td>${!Array.isArray(k.birimler) ? 'Tümü' : esc(k.birimler.join(', '))}</td>
                <td style="text-align:right;white-space:nowrap"><button class="mu-btn gri" style="padding:4px 10px;font-size:12px" data-duz="${esc(k.ad)}">Düzenle</button>
                <button class="mu-btn kirmizi" style="padding:4px 10px;font-size:12px" data-sil="${esc(k.ad)}">Sil</button></td></tr>`).join('');
            p.querySelectorAll('[data-duz]').forEach(b => b.onclick = () => formDoldur(liste.find(k => k.ad === b.dataset.duz)));
            p.querySelectorAll('[data-sil]').forEach(b => b.onclick = () => {
                if (!confirm(`'${b.dataset.sil}' kullanıcısı silinsin mi?`)) return;
                try { M.kullaniciSil(b.dataset.sil); listele(); } catch (e) { hata(e.message); }
            });
        };
        listele(); formDoldur(null);
        $('#muYRol').onchange = alanGuncelle; $('#muTum').onchange = alanGuncelle;
        $('#muYeni').onclick = () => formDoldur(null);
        $('#muKapat').onclick = () => p.remove();
        $('#muEkle').onclick = () => {
            hata('');
            const birimler = $('#muTum').checked ? 'tumu' : [...p.querySelectorAll('[data-birim]:checked')].map(c => c.dataset.birim);
            try {
                M.kullaniciKaydet($('#muYAd').value, $('#muYSifre').value, $('#muYRol').value, birimler);
                formDoldur(null); listele();
            } catch (e) { hata(e.message); }
        };
    };

    const sifreDegistirGoster = () => {
        let k = null; try { k = JSON.parse(sessionStorage.getItem('loggedInUser')); } catch { }
        const p = pencere(`<h2>Şifremi Değiştir</h2>
            <label>Mevcut şifre</label><input id="muEski" type="password">
            <label>Yeni şifre</label><input id="muY1" type="password">
            <label>Yeni şifre (tekrar)</label><input id="muY2" type="password">
            <div class="mu-hata" id="muHata"></div>
            <div style="display:flex;gap:8px;justify-content:flex-end"><button class="mu-btn gri" id="muKapat">Vazgeç</button><button class="mu-btn" id="muTamam">Değiştir</button></div>`);
        p.querySelector('#muKapat').onclick = () => p.remove();
        p.querySelector('#muTamam').onclick = () => {
            const y1 = p.querySelector('#muY1').value;
            if (y1 !== p.querySelector('#muY2').value) return p.querySelector('#muHata').textContent = 'Yeni şifreler aynı değil.';
            try { M.sifreDegistir(String(k.username || '').toLowerCase().trim(), p.querySelector('#muEski').value, y1); p.remove(); alert('Şifreniz değiştirildi.'); }
            catch (e) { p.querySelector('#muHata').textContent = e.message; }
        };
    };

    const sifremiUnuttumGoster = () => {
        const kisiler = M.kullaniciListesi();
        const p = pencere(`<h2><i class="fa-solid fa-unlock-keyhole"></i> Şifremi Unuttum</h2>
            <p>Bu bilgisayardaki kullanıcılar aşağıda listelenir. Şifrenizi sıfırlamak için <b>Bilgisayar Kodu</b>'nu program sahibine
            veya yöneticinize iletin; size <b>bugüne özel</b> bir Şifre Sıfırlama Kodu verilecektir.
            Bir yönetici, Kullanıcılar ekranından da şifrenizi yenileyebilir.</p>
            <label>Bilgisayar Kodu</label><input readonly value="${esc(M.bilgisayarKodu)}" style="font-family:monospace;font-size:16px;letter-spacing:2px;text-align:center;background:#f8fafc">
            <label>Kullanıcı</label><select id="muSAd">${kisiler.map(k => `<option value="${esc(k.ad)}">${esc(k.ad)} (${k.yonetici ? 'Yönetici' : 'Kullanıcı'})</option>`).join('')}</select>
            <label>Şifre Sıfırlama Kodu</label><textarea id="muSKod" rows="3" style="width:100%;padding:9px 11px;border:1px solid #cbd5e1;border-radius:8px;font-family:monospace;font-size:12px;box-sizing:border-box"></textarea>
            <label>Yeni şifre</label><input id="muS1" type="password">
            <label>Yeni şifre (tekrar)</label><input id="muS2" type="password">
            <div class="mu-hata" id="muHata"></div>
            <div style="display:flex;gap:8px;justify-content:flex-end"><button class="mu-btn gri" id="muKapat">Vazgeç</button><button class="mu-btn" id="muTamam">Şifreyi Sıfırla</button></div>`);
        p.querySelector('#muKapat').onclick = () => p.remove();
        p.querySelector('#muTamam').onclick = () => {
            const s1 = p.querySelector('#muS1').value;
            if (s1 !== p.querySelector('#muS2').value) return p.querySelector('#muHata').textContent = 'Şifreler aynı değil.';
            try { M.sifreSifirla(p.querySelector('#muSKod').value, p.querySelector('#muSAd').value, s1); p.remove(); alert('Şifre sıfırlandı. Yeni şifrenizle giriş yapabilirsiniz.'); }
            catch (e) { p.querySelector('#muHata').textContent = e.message; }
        };
    };

    const ORTAK_KURALLAR = `<ul style="font-size:13px;line-height:1.55;color:#334155;padding-left:20px;margin:6px 0;list-style:disc">
        <li><b>Tek ortak klasör:</b> Birden çok bilgisayar kullanılacaksa veri klasörü sunucudaki <b>paylaşımlı ağ klasörü</b> olmalı (ör. <code>\\\\SUNUCU\\IsYonetim</code>). Her bilgisayar kendi masaüstünde/Belgeler'inde ayrı klasör kullanırsa kayıtlar bölünür ve birleştirilemez.</li>
        <li><b>Sürücü harfi yerine ağ yolu</b> seçin: Z: gibi harfler bilgisayardan bilgisayara değişebilir.</li>
        <li><b>Kayıt sorumlusu:</b> Mümkünse iş kaydını tek kişi (veya birim başına tek kişi) yapsın; diğerleri görüntüleme ve rapor için kullansın.</li>
        <li>Aynı anda kayıt yapılırsa program dosyayı <b>kilitler</b>, başka bilgisayarın eklediği kayıtları önce alır, sonra sizinkini ekler; kimsenin kaydı ezilmez. Nadiren "tekrar deneyin" uyarısı görebilirsiniz.</li>
        <li>Klasörü <b>OneDrive/Google Drive</b> gibi eşitleme klasörlerinde ortak kullanmayın; iki bilgisayar aynı anda çalışırsa "çakışan kopya" dosyaları oluşur. Bu klasörler yalnızca tek bilgisayarlı yedek için uygundur.</li>
        <li>Paylaşım izni: Kullanacak herkesin klasörde <b>okuma + yazma</b> yetkisi olmalı. Yetkisi olmayan bilgisayar kayıt yapamaz.</li>
        <li>Ağ bağlantısı koptuğunda program başka klasöre <b>kendiliğinden geçmez</b>, uyarı verir. Bağlantı gelince "Tekrar Dene" ile devam edin; asla geçici olarak yerel klasöre kayıt yapmayın.</li>
        <li>Sunucudaki klasör ayrıca düzenli yedeklenmelidir; program günlük yedekleri <code>yedekler</code> klasörüne alır.</li>
        <li>Programı kapatırken kaydın tamamlandığını ("başarıyla eklendi") görün; kayıt sırasında bilgisayarı kapatmayın.</li></ul>`;

    const veriKlasoruGoster = (yonetici) => {
        const ag = M.agKlasoruMu();
        const aktif = M.aktifOturumlar();
        const p = pencere(`<h2><i class="fa-solid fa-folder-open"></i> Veri Klasörü</h2>
            <p>Tüm kayıtlar ve günlük yedekler bu klasörde tutulur:</p>
            <input readonly value="${esc(M.veriKlasoru)}" style="font-family:monospace;font-size:12px;background:#f8fafc">
            <div class="mu-yanson" style="margin-top:8px;padding:9px 12px;border-radius:10px;font-size:13px;font-weight:700;${ag ? 'background:#fee2e2;color:#991b1b' : 'background:#fef3c7;color:#92400e'}">
              <i class="fa-solid fa-triangle-exclamation"></i> ${ag ? 'DİKKAT: ORTAK AĞ KLASÖRÜ kullanılıyor.' : 'DİKKAT: Veriler YALNIZCA BU BİLGİSAYARDA tutuluyor.'}</div>
            <table class="mu-tablo" style="font-size:12.5px">
              <tr><th style="width:50%;${ag ? 'background:#fee2e2' : ''}">Ortak ağ klasöründe ise ${ag ? '(şu anki durum)' : ''}</th><th style="${ag ? '' : 'background:#fef3c7'}">Kendi bilgisayarında ise ${ag ? '' : '(şu anki durum)'}</th></tr>
              <tr><td>✔ Tüm bilgisayarlar aynı kayıtları görür, robot herkesin işini hesaba katar.</td><td>✖ Kayıtları yalnızca bu bilgisayar görür; başka bilgisayardaki program kendi ayrı kayıtlarını tutar.</td></tr>
              <tr><td>✖ Ağ veya sunucu kapalıyken program açılmaz, kayıt yapılamaz (uyarı verir).</td><td>✔ Ağ olmadan da çalışır.</td></tr>
              <tr><td>⚠ Aynı anda kayıtta program kilitler ve birleştirir; nadiren "tekrar deneyin" der.</td><td>✔ Çakışma olmaz (tek kullanıcı).</td></tr>
              <tr><td>✔ Sunucu yedeklemesi varsa veriler güvendedir.</td><td>✖ Disk arızası/format/kayıpta veriler gider; düzenli olarak <b>Veri Gönder</b> ile yedek alın.</td></tr>
              <tr><td>⚠ Her bilgisayarda aynı ağ yolu (\\\\SUNUCU\\...) seçilmeli.</td><td>⚠ Sonradan ortak klasöre geçerken bu bilgisayardaki veriler oraya kopyalanmalı (Klasörü Değiştir).</td></tr>
            </table>
            <div style="margin-top:8px;font-size:13px"><b>Şu an bu klasörü kullanan diğer bilgisayarlar:</b>
              ${aktif.length ? aktif.map(o => `<div>• ${esc(o.pc)}${o.kullanici ? ' (' + esc(o.kullanici) + ')' : ''}</div>`).join('') : ' <span style="color:#6b7280">yok</span>'}</div>
            <details style="margin-top:10px" open><summary style="cursor:pointer;font-weight:700;color:#002D72">Ortak kullanım kuralları</summary>${ORTAK_KURALLAR}</details>
            <div class="mu-hata" id="muHata"></div>
            <div style="display:flex;gap:8px;justify-content:flex-end;flex-wrap:wrap"><button class="mu-btn gri" id="muKapat">Kapat</button>
            <button class="mu-btn sari" id="muAc">Klasörü Aç</button>${yonetici ? '<button class="mu-btn" id="muDegistir">Klasörü Değiştir</button>' : ''}</div>`);
        p.querySelector('.mu-kutu').style.maxWidth = '680px';
        p.querySelector('#muKapat').onclick = () => p.remove();
        p.querySelector('#muAc').onclick = () => M.klasoruAc();
        const d = p.querySelector('#muDegistir');
        if (d) d.onclick = async () => {
            if (aktif.length && !confirm(`Şu an ${aktif.length} bilgisayar bu klasörü kullanıyor. Klasörü yalnızca bu bilgisayar için değiştirmek kayıtların bölünmesine yol açabilir. Devam edilsin mi?`)) return;
            const s = await M.klasorDegistir();
            if (s && s.durum === 'hata') p.querySelector('#muHata').textContent = s.mesaj;
            else if (s && s.durum === 'ayni') p.querySelector('#muHata').textContent = 'Bu zaten mevcut veri klasörü.';
        };
    };

    // Başka bilgisayarda yapılan değişiklikleri haber ver
    const degisiklikIzle = () => {
        setInterval(() => {
            if (!M.dosyaDegistiMi('isyonetim.xlsx') || document.getElementById('muYenileBant')) return;
            const b = document.createElement('div');
            b.id = 'muYenileBant';
            b.style.cssText = 'position:fixed;bottom:18px;left:50%;transform:translateX(-50%);z-index:2147483645;background:#002D72;color:#fff;padding:10px 16px;border-radius:14px;box-shadow:0 8px 24px rgba(0,0,0,.3);display:flex;gap:12px;align-items:center;font-size:14px';
            b.innerHTML = '<i class="fa-solid fa-rotate" style="color:#FBB03B"></i> Başka bir bilgisayarda kayıtlar güncellendi. <button class="mu-btn sari" style="padding:6px 12px">Yenile</button>';
            b.querySelector('button').onclick = () => location.reload();
            document.body.appendChild(b);
        }, 30000);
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

    // ---------- Personel yönetimi (yalnızca yönetici) ----------
    const UNVANLAR = ['Mühendis', 'K.Mühendisi', 'S. Mühendis', 'Tekniker', 'K.Teknisyeni', 'Teknisyen', 'Kontrol Memuru'];
    const personelGoster = () => {
        const wb = XLSX.read(M.dosyaOku('isyonetim.xlsx'), { type: 'base64' });
        const pAdi = sayfaBul(wb, 'personel');
        const bAdi = sayfaBul(wb, 'birim');
        let liste = pAdi ? XLSX.utils.sheet_to_json(wb.Sheets[pAdi], { header: 1, defval: '' }).slice(1)
            .filter(r => String(r[0] || '').trim()).map(r => ({ ad: String(r[0]).trim(), unvan: String(r[1] || '').trim(), birim: String(r[2] || '').trim() })) : [];
        let birimler = bAdi ? tekil(XLSX.utils.sheet_to_json(wb.Sheets[bAdi], { header: 1 }).map(r => r[0])) : [];
        const p = pencere(`<h2>Personel</h2>
            <p>Personel ekleyin, düzenleyin veya çıkarın; <b>Kaydet</b> ile kayıt dosyasına hemen yansır.
            Unvanında "Mühendis" geçenler Mühendisler, "Tekniker/Teknisyen" geçenler Tekniker grubunda listelenir.
            Ad değişikliği eski iş kayıtlarındaki adı değiştirmez.</p>
            <datalist id="muUnvanlar">${UNVANLAR.map(u => `<option value="${esc(u)}">`).join('')}</datalist>
            <div style="max-height:42vh;overflow:auto;border:1px solid #e5e7eb;border-radius:10px">
            <table class="mu-tablo" style="margin:0"><thead><tr style="position:sticky;top:0;background:#f1f5f9"><th>#</th><th>Ad Soyad</th><th>Unvan</th><th>Birim</th><th></th></tr></thead><tbody id="muPListe"></tbody></table></div>
            <div style="display:flex;gap:8px;margin-top:10px;flex-wrap:wrap">
                <button class="mu-btn sari" id="muPEkle">+ Personel Ekle</button>
                <input id="muYeniBirim" placeholder="Yeni birim adı" style="flex:1;min-width:140px"><button class="mu-btn gri" id="muBirimEkle">+ Birim Ekle</button>
            </div>
            <div style="display:flex;gap:8px;margin-top:8px;flex-wrap:wrap">
                <button class="mu-btn gri" id="muPExcelAl">Excel'den Aktar</button>
                <button class="mu-btn gri" id="muPExcelVer">Excel'e Aktar</button>
            </div>
            <div class="mu-hata" id="muHata"></div>
            <div style="display:flex;gap:8px;justify-content:flex-end"><button class="mu-btn gri" id="muKapat">Vazgeç</button><button class="mu-btn" id="muPKaydet">Kaydet</button></div>`);
        p.querySelector('.mu-kutu').style.maxWidth = '820px';
        const hata = (m) => { p.querySelector('#muHata').textContent = m; };
        const oku = () => {
            liste = [...p.querySelectorAll('#muPListe tr')].map(tr => ({
                ad: tr.querySelector('[data-a=ad]').value.trim().toLocaleUpperCase('tr-TR'),
                unvan: tr.querySelector('[data-a=unvan]').value.trim(),
                birim: tr.querySelector('[data-a=birim]').value
            }));
        };
        const ciz = () => {
            p.querySelector('#muPListe').innerHTML = liste.map((k, i) => `<tr>
                <td style="color:#6b7280;width:28px">${i + 1}</td>
                <td><input data-a="ad" value="${esc(k.ad)}" placeholder="AD SOYAD"></td>
                <td style="width:170px"><input data-a="unvan" list="muUnvanlar" value="${esc(k.unvan)}" placeholder="Unvan"></td>
                <td style="width:160px"><select data-a="birim">${[...new Set([...birimler, k.birim].filter(Boolean))].map(b => `<option ${b === k.birim ? 'selected' : ''}>${esc(b)}</option>`).join('')}</select></td>
                <td style="width:40px"><button class="mu-btn kirmizi" style="padding:6px 9px" data-psil="${i}" title="Çıkar">✕</button></td></tr>`).join('');
            p.querySelectorAll('[data-psil]').forEach(b => b.onclick = () => { oku(); const k = liste[+b.dataset.psil]; if (!k.ad || confirm(`${k.ad} listeden çıkarılsın mı?`)) { liste.splice(+b.dataset.psil, 1); ciz(); } });
        };
        ciz();
        p.querySelector('#muPEkle').onclick = () => {
            oku(); liste.push({ ad: '', unvan: '', birim: birimler[0] || '' }); ciz();
            const kutu = p.querySelector('#muPListe').parentNode.parentNode; kutu.scrollTop = 1e6;
            const son = p.querySelectorAll('[data-a=ad]'); son[son.length - 1].focus();
        };
        p.querySelector('#muBirimEkle').onclick = () => {
            oku(); hata('');
            const b = temizSayfaAdi(p.querySelector('#muYeniBirim').value);
            if (!b) return;
            if (birimler.some(x => x.toLocaleLowerCase('tr-TR') === b.toLocaleLowerCase('tr-TR'))) return hata('Bu birim zaten var.');
            if (['kayitlar', 'personel', 'işler', 'birim', 'açıklama'].includes(b.toLocaleLowerCase('tr-TR'))) return hata('Bu ad birim adı olarak kullanılamaz.');
            birimler.push(b); p.querySelector('#muYeniBirim').value = ''; ciz();
        };
        p.querySelector('#muPExcelAl').onclick = () => { p.remove(); personelAktar(); };
        p.querySelector('#muPExcelVer').onclick = async () => {
            oku();
            const yeniWb = XLSX.utils.book_new();
            XLSX.utils.book_append_sheet(yeniWb, XLSX.utils.aoa_to_sheet([['Ad Soyad', 'Unvan', 'Birim'], ...liste.map(k => [k.ad, k.unvan, k.birim])]), 'Personel');
            XLSX.utils.book_append_sheet(yeniWb, XLSX.utils.aoa_to_sheet(birimler.map(b => [b])), 'Birim');
            await M.dosyaKaydetDialog(wbBase64(yeniWb), 'Personel_Listesi.xlsx');
        };
        p.querySelector('#muKapat').onclick = () => p.remove();
        p.querySelector('#muPKaydet').onclick = () => {
            oku(); hata('');
            const dolu = liste.filter(k => k.ad);
            if (!dolu.length) return hata('En az bir personel olmalı.');
            const bos = dolu.find(k => !k.unvan); if (bos) return hata(`${bos.ad} için unvan girin.`);
            const ayni = dolu.find((k, i) => dolu.findIndex(x => x.ad === k.ad && x.unvan === k.unvan) !== i);
            if (ayni) return hata(`${ayni.ad} (${ayni.unvan}) iki kez yazılmış.`);
            const koy = (ad, mevcut, sayfa) => { if (mevcut) wb.Sheets[mevcut] = sayfa; else XLSX.utils.book_append_sheet(wb, sayfa, ad); };
            koy('Personel', pAdi, XLSX.utils.aoa_to_sheet([['Ad Soyad', 'Unvan', 'Birim'], ...dolu.map(k => [k.ad, k.unvan, k.birim])]));
            koy('Birim', bAdi, XLSX.utils.aoa_to_sheet(birimler.map(b => [b])));
            birimler.forEach(b => { if (!sayfaBul(wb, b.toLocaleLowerCase('tr-TR'))) XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([KAYIT_BASLIK]), b); });
            try { M.dosyaYaz('isyonetim.xlsx', wbBase64(wb)); location.reload(); } catch (e) { hata(e.message); }
        };
    };

    // ---------- Veri klasörünü zip'leyip e-postaya ekle ----------
    const veriGonder = async () => {
        try {
            const s = await M.veriGonder();
            if (s.yontem === 'outlook') alert(`Veriler zip'lendi ve yeni Outlook iletisine eklendi.\n\nZip dosyası: ${s.zip}`);
            else alert(`Veriler zip'lendi:\n${s.zip}\n\nE-posta programınız açıldı ve dosyanın bulunduğu klasör gösterildi. Zip dosyasını iletiye sürükleyip ekleyin.`);
        } catch (e) { alert('Veriler hazırlanamadı: ' + e.message); }
    };

    // ---------- Robot modu: Otomatik / Öneri ----------
    const robotModu = () => { try { return localStorage.getItem('robotModu') || 'oneri'; } catch { return 'oneri'; } };
    const robotModuKur = () => {
        const kutu = document.getElementById('robotKutu');
        if (!kutu || typeof window.robotOneriGoster !== 'function' || document.getElementById('muRobotMod')) return;
        const secim = document.createElement('div');
        secim.id = 'muRobotMod';
        secim.className = 'mu-robot-mod';
        const ciz = () => {
            const m = robotModu();
            document.body.classList.toggle('mu-otomatik', m === 'otomatik');
            secim.innerHTML = `<span><i class="fa-solid fa-robot"></i> Robot:</span>
                <button data-mod="oneri" class="${m === 'oneri' ? 'secili' : ''}" title="Robot önerir, siz 'Öneriyi Uygula' ile onaylarsınız">Öneri</button>
                <button data-mod="otomatik" class="${m === 'otomatik' ? 'secili' : ''}" title="Robot önerdiği personeli kendisi seçer">Otomatik</button>`;
            secim.querySelectorAll('button').forEach(b => b.onclick = () => {
                try { localStorage.setItem('robotModu', b.dataset.mod); } catch { }
                sonAnahtar = ''; ciz(); window.robotOneriGoster();
            });
        };
        kutu.parentNode.insertBefore(secim, kutu);
        ciz();
        let sonAnahtar = '', uyguluyor = false;
        const asil = window.robotOneriGoster;
        window.robotOneriGoster = (...a) => {
            asil(...a);
            if (!window.__robotSonuc) { sonAnahtar = ''; return; }
            if (robotModu() !== 'otomatik' || uyguluyor) return;
            const anahtar = ['isTuru', 'tarih', 'birim'].map(id => (document.getElementById(id) || {}).value).join('|');
            if (anahtar === sonAnahtar) return;
            sonAnahtar = anahtar;
            uyguluyor = true;
            try { window.robotOneriUygula(); } finally { uyguluyor = false; }
        };
        window.robotOneriGoster();
    };

    // ---------- Pencere başlık çubuğu ----------
    const baslikEkle = () => {
        if (document.getElementById('muBaslik')) return;
        const l = M.lisansDurumu();
        const b = document.createElement('div');
        b.id = 'muBaslik';
        b.innerHTML = `<img src="simge.png" alt=""><span class="ad">İş Yönetim Sistemi</span><span class="telif">© Gökhan ELGÜL tarafından tasarlanmıştır.</span>
            ${l.gecerli && l.ad ? `<span class="lisans"><i class="fa-solid fa-key"></i> ${esc(l.ad)}${l.bitis ? ' · ' + l.bitis.split('-').reverse().join('.') + "'e kadar" : ''}</span>` : ''}`;
        document.body.prepend(b);
    };

    // ---------- Lisans ekranı ----------
    const lisansGoster = (neden) => {
        const login = document.getElementById('login-overlay');
        if (login) login.style.display = 'none';
        const p = pencere(`<h2><i class="fa-solid fa-key"></i> Lisans Etkinleştirme</h2>
            <p>Bu program yalnızca lisans verilen bilgisayarlarda çalışır. Aşağıdaki <b>Bilgisayar Kodu</b>'nu program sahibine gönderin;
            size bu bilgisayara özel bir <b>Lisans Kodu</b> verilecektir.</p>
            <label>Bilgisayar Kodu</label>
            <div style="display:flex;gap:8px"><input id="muMakine" readonly value="${esc(M.bilgisayarKodu)}" style="font-family:monospace;font-size:18px;letter-spacing:2px;text-align:center;background:#f8fafc">
            <button class="mu-btn sari" id="muKopyala">Kopyala</button></div>
            <label>Lisans Kodu</label>
            <textarea id="muLisans" rows="4" style="width:100%;padding:9px 11px;border:1px solid #cbd5e1;border-radius:8px;font-family:monospace;font-size:12px;box-sizing:border-box" placeholder="Size gönderilen lisans kodunu buraya yapıştırın"></textarea>
            <div class="mu-hata" id="muHata">${esc(neden || '')}</div>
            <button class="mu-btn" id="muEtkinlestir" style="width:100%">Etkinleştir</button>`);
        p.querySelector('#muKopyala').onclick = async () => {
            try { await navigator.clipboard.writeText(M.bilgisayarKodu); } catch { p.querySelector('#muMakine').select(); document.execCommand('copy'); }
            p.querySelector('#muKopyala').textContent = 'Kopyalandı ✓';
        };
        p.querySelector('#muEtkinlestir').onclick = () => {
            const d = M.lisansKaydet(p.querySelector('#muLisans').value);
            if (!d.gecerli) { p.querySelector('#muHata').textContent = d.neden; return; }
            alert(`Lisans etkinleştirildi${d.ad ? ': ' + d.ad : ''}.`);
            location.reload();
        };
    };

    // ---------- Aylık rapor (PDF) ----------
    const AYLAR = ['Ocak', 'Şubat', 'Mart', 'Nisan', 'Mayıs', 'Haziran', 'Temmuz', 'Ağustos', 'Eylül', 'Ekim', 'Kasım', 'Aralık'];
    const tarihCoz = (t) => {
        if (t == null || t === '') return null;
        if (typeof t === 'number') return new Date(Math.round((t - 25569) * 86400000));
        const m = String(t).match(/^(\d{1,2})[./-](\d{1,2})[./-](\d{4})/);
        const d = m ? new Date(+m[3], +m[2] - 1, +m[1]) : new Date(t);
        return isNaN(d) ? null : d;
    };
    const raporKayitlari = () => {
        const wb = XLSX.read(M.dosyaOku('isyonetim.xlsx', true), { type: 'base64' });
        const s = sayfaBul(wb, 'kayitlar');
        let liste = s ? XLSX.utils.sheet_to_json(wb.Sheets[s]) : [];
        let k = null; try { k = JSON.parse(sessionStorage.getItem('loggedInUser')); } catch { }
        if (k && Array.isArray(k.birimler)) liste = liste.filter(r => k.birimler.includes(String(r.Birim || '').trim()));
        return { liste: liste.map(r => ({ ...r, _t: tarihCoz(r.Tarih) })).filter(r => r._t), kapsam: k && Array.isArray(k.birimler) ? k.birimler.join(', ') : 'Tüm birimler' };
    };
    const kisileriAyir = (v) => String(v || '').split(/[\n,;]+/).map(x => x.replace(/\(.*?\)/g, '').trim()).filter(Boolean);
    const say = (liste, anahtar) => {
        const m = new Map();
        liste.forEach(r => (Array.isArray(anahtar(r)) ? anahtar(r) : [anahtar(r)]).forEach(a => {
            a = String(a || '-').trim() || '-';
            const v = m.get(a) || { adet: 0, parsel: 0 }; v.adet++; v.parsel += Number(r['Parsel Sayısı']) || 0; m.set(a, v);
        }));
        return [...m.entries()].sort((a, b) => b[1].adet - a[1].adet);
    };
    const raporHtml = (yil, ay) => {
        const { liste, kapsam } = raporKayitlari();
        const buAy = liste.filter(r => r._t.getFullYear() === yil && r._t.getMonth() === ay).sort((a, b) => a._t - b._t);
        const oy = ay === 0 ? [yil - 1, 11] : [yil, ay - 1];
        const onceki = liste.filter(r => r._t.getFullYear() === oy[0] && r._t.getMonth() === oy[1]);
        const parsel = (l) => l.reduce((t, r) => t + (Number(r['Parsel Sayısı']) || 0), 0);
        const fark = (a, b) => { if (!b) return a ? '<span class="art">yeni</span>' : '—'; const y = Math.round((a - b) / b * 100); return `<span class="${y >= 0 ? 'art' : 'az'}">${y >= 0 ? '▲' : '▼'} %${Math.abs(y)}</span>`; };
        const kisiler = new Set(buAy.flatMap(r => kisileriAyir(r.Personeller)));
        const tablo = (baslik, veri, kolon) => {
            const top = veri.reduce((t, [, v]) => t + v.adet, 0) || 1, mx = Math.max(1, ...veri.map(([, v]) => v.adet));
            return `<h2>${baslik}</h2><table><thead><tr><th>${kolon}</th><th class="s">İş</th><th class="s">Parsel</th><th class="s">Pay</th><th style="width:30%"></th></tr></thead><tbody>
            ${veri.map(([a, v]) => `<tr><td>${esc(a)}</td><td class="s">${v.adet}</td><td class="s">${v.parsel}</td><td class="s">%${Math.round(v.adet / top * 100)}</td><td><div class="bar"><i style="width:${v.adet / mx * 100}%"></i></div></td></tr>`).join('') || '<tr><td colspan="5">Kayıt yok</td></tr>'}</tbody></table>`;
        };
        const gunler = new Array(new Date(yil, ay + 1, 0).getDate()).fill(0);
        buAy.forEach(r => gunler[r._t.getDate() - 1]++);
        const gmx = Math.max(1, ...gunler);
        return `<!doctype html><html lang="tr"><head><meta charset="utf-8"><title>Aylık Rapor</title><style>
            *{box-sizing:border-box}body{font-family:'Segoe UI',Arial,sans-serif;color:#1e293b;margin:0;font-size:11px}
            .ust{background:linear-gradient(120deg,#001a45,#002D72 60%,#0a3d8f);color:#fff;padding:22px 26px;border-radius:14px;display:flex;justify-content:space-between;align-items:flex-end}
            .ust h1{margin:0;font-size:22px}.ust .ay{color:#FBB03B;font-size:28px;font-weight:800;margin-top:4px}.ust .sag{text-align:right;font-size:10px;opacity:.85;line-height:1.6}
            .kpi{display:grid;grid-template-columns:repeat(4,1fr);gap:10px;margin:16px 0}
            .kpi div{border:1px solid #e2e8f0;border-radius:12px;padding:12px;border-top:4px solid #FBB03B}.kpi b{display:block;font-size:24px;color:#002D72}.kpi span{color:#64748b;font-size:10px;text-transform:uppercase;letter-spacing:.5px}
            .kpi small{display:block;margin-top:3px}.art{color:#15803d;font-weight:700}.az{color:#dc2626;font-weight:700}
            h2{font-size:13px;color:#002D72;border-bottom:2px solid #FBB03B;padding-bottom:4px;margin:18px 0 6px}
            table{width:100%;border-collapse:collapse}th{background:#002D72;color:#fff;text-align:left;padding:5px 7px;font-size:10px}td{padding:4px 7px;border-bottom:1px solid #e2e8f0}
            tr:nth-child(even) td{background:#f8fafc}.s{text-align:right;width:60px}.bar{background:#e2e8f0;border-radius:6px;height:8px}.bar i{display:block;height:8px;background:#FBB03B;border-radius:6px}
            .iki{display:grid;grid-template-columns:1fr 1fr;gap:16px}.gun{display:flex;align-items:flex-end;gap:2px;height:70px;border-bottom:1px solid #cbd5e1}
            .gun div{flex:1;background:#002D72;border-radius:3px 3px 0 0;min-height:1px}.gnum{display:flex;gap:2px}.gnum span{flex:1;text-align:center;font-size:7px;color:#94a3b8}
            .detay td{font-size:9.5px}thead{display:table-header-group}tr{page-break-inside:avoid}
            .alt{margin-top:18px;font-size:9px;color:#94a3b8;text-align:center}</style></head><body>
            <div class="ust"><div><h1>İş Yönetim Sistemi · Aylık Faaliyet Raporu</h1><div class="ay">${AYLAR[ay]} ${yil}</div></div>
            <div class="sag">Kapsam: ${esc(kapsam)}<br>Rapor tarihi: ${new Date().toLocaleString('tr-TR')}</div></div>
            <div class="kpi">
              <div><b>${buAy.length}</b><span>Toplam iş</span><small>Önceki aya göre ${fark(buAy.length, onceki.length)}</small></div>
              <div><b>${parsel(buAy)}</b><span>Toplam parsel</span><small>Önceki aya göre ${fark(parsel(buAy), parsel(onceki))}</small></div>
              <div><b>${kisiler.size}</b><span>Görev alan personel</span><small>&nbsp;</small></div>
              <div><b>${new Set(buAy.map(r => r.İş)).size}</b><span>Farklı iş türü</span><small>&nbsp;</small></div></div>
            <h2>Günlere göre iş dağılımı</h2>
            <div class="gun">${gunler.map(g => `<div style="height:${g / gmx * 100}%" title="${g}"></div>`).join('')}</div>
            <div class="gnum">${gunler.map((_, i) => `<span>${i + 1}</span>`).join('')}</div>
            ${tablo('İş türlerine göre', say(buAy, r => r.İş), 'İş türü')}
            <div class="iki"><div>${tablo('Birimlere göre', say(buAy, r => r.Birim), 'Birim')}</div>
            <div>${tablo('Personele göre', say(buAy, r => kisileriAyir(r.Personeller)), 'Personel')}</div></div>
            <h2>İş listesi (${buAy.length})</h2>
            <table class="detay"><thead><tr><th>#</th><th>Tarih</th><th>Kayıt No</th><th>Birim</th><th>İş</th><th class="s">Parsel</th><th>Personeller</th></tr></thead><tbody>
            ${buAy.map((r, i) => `<tr><td>${i + 1}</td><td>${r._t.toLocaleDateString('tr-TR')}</td><td>${esc(r['Kayıt No'])}</td><td>${esc(r.Birim)}</td><td>${esc(r.İş)}</td><td class="s">${esc(r['Parsel Sayısı'] ?? '')}</td><td>${esc(kisileriAyir(r.Personeller).join(', '))}</td></tr>`).join('') || '<tr><td colspan="7">Bu ay kayıt yok</td></tr>'}
            </tbody></table>
            <div class="alt">İş Yönetim Sistemi · © Gökhan ELGÜL tarafından tasarlanmıştır.</div></body></html>`;
    };
    const aylikRaporGoster = () => {
        const { liste } = raporKayitlari();
        const aylar = [...new Set(liste.map(r => r._t.getFullYear() * 12 + r._t.getMonth()))].sort((a, b) => b - a);
        const simdi = new Date(), bu = simdi.getFullYear() * 12 + simdi.getMonth();
        if (!aylar.includes(bu)) aylar.unshift(bu);
        const p = pencere(`<h2><i class="fa-solid fa-file-pdf"></i> Aylık Rapor</h2>
            <div style="display:flex;gap:8px;align-items:center;flex-wrap:wrap">
              <select id="muRAy" style="flex:1;min-width:160px">${aylar.map(a => `<option value="${a}">${AYLAR[a % 12]} ${Math.floor(a / 12)}</option>`).join('')}</select>
              <button class="mu-btn sari" id="muRPdf"><i class="fa-solid fa-file-pdf"></i> PDF Kaydet</button>
              <button class="mu-btn gri" id="muKapat">Kapat</button></div>
            <iframe id="muRCerceve" style="width:100%;height:62vh;border:1px solid #e2e8f0;border-radius:12px;margin-top:10px;background:#fff"></iframe>`);
        p.querySelector('.mu-kutu').style.maxWidth = '960px';
        const sec = () => { const a = +p.querySelector('#muRAy').value; return [Math.floor(a / 12), a % 12]; };
        const ciz = () => { p.querySelector('#muRCerceve').srcdoc = raporHtml(...sec()); };
        p.querySelector('#muRAy').onchange = ciz; ciz();
        p.querySelector('#muKapat').onclick = () => p.remove();
        p.querySelector('#muRPdf').onclick = async () => {
            const [y, a] = sec();
            try { await M.pdfKaydet(raporHtml(y, a), `Aylik_Rapor_${y}_${String(a + 1).padStart(2, '0')}.pdf`); } catch (e) { alert('PDF oluşturulamadı: ' + e.message); }
        };
    };
    const arsivRaporButonu = () => {
        const liste = document.getElementById('yillikArsivList');
        if (!liste || document.getElementById('muAylikRaporBtn')) return;
        const b = document.createElement('button');
        b.id = 'muAylikRaporBtn'; b.className = 'mu-btn sari'; b.style.width = '100%';
        b.innerHTML = '<i class="fa-solid fa-file-pdf"></i> Aylık Rapor (PDF)';
        b.onclick = () => { window.closeYillikArsivModal && window.closeYillikArsivModal(); aylikRaporGoster(); };
        liste.parentNode.insertBefore(b, liste.nextSibling);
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
        if (kullanici && kullanici.yonetici) {
            btn('muKullaniciBtn', 'fa-users-gear', 'Kullanıcılar', kullanicilarGoster);
            btn('muIsTuruBtn', 'fa-list-check', 'İş Türleri', isTurleriGoster);
            btn('muPersonelBtn', 'fa-user-pen', 'Personel', personelGoster);
        }
        btn('muGonderBtn', 'fa-envelope', 'Veri Gönder', veriGonder);
        btn('muSifreBtn', 'fa-key', 'Şifrem', sifreDegistirGoster);
        btn('muKlasorBtn', 'fa-folder-open', 'Veri Klasörü', () => veriKlasoruGoster(!!(kullanici && kullanici.yonetici)));
        {
            const k = document.getElementById('muKlasorBtn');
            k.title = M.agKlasoruMu() ? 'Dikkat: Ortak ağ klasörü kullanılıyor. Kuralları okuyun.' : 'Dikkat: Veriler yalnızca bu bilgisayarda. Ayrıntı için tıklayın.';
            k.insertAdjacentHTML('beforeend', '<span class="mu-uyari-nokta mu-yanson">!</span>');
        }
    };

    document.addEventListener('DOMContentLoaded', () => {
        baslikEkle();
        const lisans = M.lisansDurumu();
        if (!lisans.gecerli) { lisansGoster(lisans.neden); return; }
        if (!M.kurulumVar()) { kurulumGoster(); return; }
        const kutu = document.getElementById('login-box');
        if (kutu && !document.getElementById('muUnuttum')) {
            const a = document.createElement('a'); a.id = 'muUnuttum'; a.textContent = 'Şifremi unuttum';
            a.onclick = sifremiUnuttumGoster; kutu.appendChild(a);
        }
        const kontrol = setInterval(() => {
            const app = document.getElementById('main-app-wrapper');
            if (app && getComputedStyle(app).display !== 'none') {
                ustButonlariEkle(); arsivRaporButonu();
                if (!window.__muIzleme) { window.__muIzleme = true; degisiklikIzle(); try { M.oturumKullanici(JSON.parse(sessionStorage.getItem('loggedInUser')).username); } catch { } }
                if (document.getElementById('robotKutu') && typeof window.robotOneriGoster === 'function') { robotModuKur(); clearInterval(kontrol); }
            }
        }, 400);
    });
})();
