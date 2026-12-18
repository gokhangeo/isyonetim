"""Çalıştırma: python3 analiz-kur.py https://isim.hesap.workers.dev"""
from pathlib import Path
import sys, re
url = 'https://isyonetim-ai.gokhantkgm44.workers.dev'
path = Path(__file__).with_name('index.html')
html = path.read_text(encoding='utf8')
if 'id="aiPanel"' in html:
    sys.exit('Panel zaten kurulu.')
panel = r"""<details id="aiPanel" class="mb-4 rounded-lg border border-blue-200 bg-blue-50 p-4" hidden>
  <summary class="cursor-pointer font-semibold text-fb-blue">Claude ile havale analizi</summary>
  <p class="my-2 text-sm">Yukarıdaki filtreler geçerlidir. Claude’a iş türleri, görev grupları ve kodlanmış personel istatistikleri gönderilir. Ortak işler genel toplamda bir kez sayılır.</p>
  <div class="flex flex-wrap gap-2">
    <select id="aiFocus" aria-label="Analiz odağı" class="border rounded p-2 max-w-full"></select>
    <button type="button" id="aiRun" class="rounded bg-blue-700 text-white px-4 py-2">Analiz et</button>
  </div>
  <div id="aiResult" role="status" class="mt-3 whitespace-pre-wrap text-sm"></div>
</details>"""
code = r"""        const analysisURL = '';
        let analysisVersion = 0;
        function refreshAnalysis() {
            const panel = document.getElementById('aiPanel');
            const focus = document.getElementById('aiFocus');
            const output = document.getElementById('aiResult');
            const run = document.getElementById('aiRun');
            const reset = () => {
                analysisVersion++;
                output.textContent = '';
                run.disabled = false;
            };
            reset();
            panel.hidden = currentUser?.role !== 'admin';
            if (panel.hidden) return;
            const names = new Map();
            const personel = [];
            focus.replaceChildren(new Option('Genel dağılım',''));
            for (const [name, row] of globalIsYuku) {
                if (!row.count) continue;
                const id = 'P' + (names.size + 1);
                names.set(id,name);
                focus.add(new Option(name,id));
                personel.push([id,rGrup(row) || 'diğer',row.count,row.parselCount,row.isTuruData]);
            }
            const turler = Array.from(globalIsTuru, ([type,row])=>[type,row.count,row.parselCount]);
            focus.onchange = reset;
            panel.ontoggle = () => { if (!panel.open) reset(); };
            run.onclick = async () => {
                if (!analysisURL) return output.textContent = 'Cloudflare Worker adresi henüz tanımlanmadı.';
                if (!turler.length) return output.textContent = 'Bu filtrelerde kayıt yok.';
                const token = sessionStorage.getItem('analysisSession');
                if (!token) return output.textContent = 'Yönetici olarak yeniden giriş yapın.';
                const version = ++analysisVersion;
                run.disabled = true;
                output.textContent = 'Havaleler inceleniyor…';
                try {
                    const response = await fetch(analysisURL, {
                        method:'POST', redirect:'error', signal:AbortSignal.timeout(45000),
                        headers:{'Content-Type':'application/json',Authorization:'Bearer '+token},
                        body:JSON.stringify({turler,personel,odak:focus.value})
                    });
                    const {text} = await response.json();
                    if (version === analysisVersion) output.textContent = response.ok
                        ? text.replace(/\bP\d+\b/g,id=>names.get(id)||id) : text;
                } catch {
                    if (version === analysisVersion) output.textContent = 'Analiz servisine ulaşılamadı.';
                } finally {
                    if (version === analysisVersion) run.disabled = false;
                }
            };
        }
""".replace("analysisURL = ''", "analysisURL = '"+url+"'")
anchor = '        const personelIsYukuGuncelle = () => {'
render = '            renderPersonelDropdown();\n\n            const gruplar ='
if html.count(anchor)!=1 or html.count(render)!=1:
    sys.exit('Beklenmeyen uygulama sürümü.')
pos = html.index('                    <div class="space-y-2">',html.index('id="workloadIsTuruFilter"'))
if pos > html.index('id="muhendisIsYukuListesi"'):
    sys.exit('Panel konumu bulunamadı.')
html = html[:pos]+panel+'\n'+html[pos:]
html = html.replace(anchor,code+anchor).replace(render,render.replace('Dropdown();','Dropdown();\n            refreshAnalysis();'))
login = """let authorized = false;
            if (user?.role === 'admin') {
                try {
                    const result = await fetch(analysisURL + '/login', {
                        method:'POST', redirect:'error', signal:AbortSignal.timeout(12000),
                        headers:{'Content-Type':'application/json'},
                        body:JSON.stringify({username,password:passwordInput.value})
                    });
                    const session = await result.json();
                    if (!result.ok || !session.text) throw Error(session.text || 'Oturum açılamadı.');
                    sessionStorage.setItem('analysisSession', session.text);
                    passwordInput.value = '';
                    authorized = true;
                } catch (error) {
                    loginError.textContent = error.message;
                    loginError.style.display = 'block';
                    return;
                }
            } else {
                authorized = user && user.password === passwordInput.value;
                sessionStorage.removeItem('analysisSession');
            }
            if (authorized) {"""
for old,new in [
    ('const handleLogin = () => {','const handleLogin = async () => {'),
    ('if (user && user.password === passwordInput.value) {',login),
    ("sessionStorage.removeItem('loggedInUser');","sessionStorage.removeItem('analysisSession'); sessionStorage.removeItem('loggedInUser');")
]:
    if html.count(old)!=1: sys.exit('Giriş ekranı değişmiş.')
    html=html.replace(old,new)
path.write_text(html,encoding='utf8')
print('Analiz paneli eklendi.')
