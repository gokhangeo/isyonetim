"""Çalıştırma: python3 analiz-kur.py"""
from pathlib import Path
import sys, re
url = sys.argv[1].rstrip('/') if len(sys.argv)==2 else 'https://isyonetim-ai.gokhantkgm44.workers.dev'
if not re.fullmatch(r'https://[a-z0-9-]+\.[a-z0-9-]+\.workers\.dev',url):
    sys.exit('Worker adresini kontrol edin.')
path = Path(__file__).with_name('index.html')
html = path.read_text(encoding='utf8')
if 'id="aiPanel"' in html:
    sys.exit('Panel zaten kurulu.')
panel = r"""<details id="aiPanel" class="mb-4 rounded-lg border border-blue-200 bg-blue-50 p-4" hidden>
  <summary class="cursor-pointer font-semibold text-fb-blue">Claude ile havale analizi</summary>
  <p class="my-2 text-sm">Yukarıdaki filtreler geçerlidir. Claude’a iş türleri, görev grupları ve kodlanmış personel istatistikleri gönderilir. Ortak işler genel toplamda bir kez sayılır.</p>
  <div class="flex flex-wrap gap-2">
    <select id="aiFocus" aria-label="Analiz odağı" class="border rounded p-2 max-w-full"></select>
    <input id="aiPass" type="password" autocomplete="off" class="border rounded p-2 max-w-full" aria-label="Analiz parolası" placeholder="Analiz parolası">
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
            const pass = document.getElementById('aiPass');
            const run = document.getElementById('aiRun');
            const reset = () => {
                analysisVersion++;
                output.textContent = '';
                pass.value = '';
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
                if (!pass.value || pass.value.startsWith('sk-')) {
                    pass.value = '';
                    return output.textContent = 'Yalnızca analiz parolasını girin. API anahtarını burada kullanmayın.';
                }
                const version = ++analysisVersion;
                const password = pass.value;
                pass.value = '';
                run.disabled = true;
                output.textContent = 'Havaleler inceleniyor…';
                try {
                    const response = await fetch(analysisURL, {
                        method:'POST', redirect:'error', signal:AbortSignal.timeout(45000),
                        headers:{'Content-Type':'application/json',Authorization:'Bearer '+password},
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
path.write_text(html,encoding='utf8')
print('Analiz paneli eklendi.')
