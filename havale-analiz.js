const analysisURL = 'https://isyonetim-ai.gokhantkgm44.workers.dev';
export async function login(username,password) {
    const response = await fetch(analysisURL+'/login',{
        method:'POST',redirect:'error',signal:AbortSignal.timeout(15000),
        headers:{'Content-Type':'application/json'},body:JSON.stringify({username,password})
    });
    const {text} = await response.json();
    if (!response.ok || !text) throw Error('Giriş reddedildi');
    return text;
}
export function mount(read) {
    if(read().currentUser?.role !== 'admin' || document.getElementById('aiPanel')) return;
    const key='claudeSession:'+read().currentUser.username;
    document.getElementById('logoutBtn')?.addEventListener('click',()=>sessionStorage.removeItem(key),true);
    const table=document.getElementById('muhendisIsYukuListesi');
    document.getElementById('workloadIsTuruFilter').parentElement.parentElement.insertAdjacentHTML('afterend',`<details id="aiPanel" class="mb-4 rounded-lg border border-blue-200 bg-blue-50 p-4" hidden>
  <summary class="cursor-pointer font-semibold text-fb-blue">✦ Yapay Zekâ · Claude ile havale analizi</summary>
  <p class="my-2 text-sm">Yukarıdaki filtreler geçerlidir. Claude’a iş türleri, görev grupları ve kodlanmış personel istatistikleri gönderilir. Ortak işler genel toplamda bir kez sayılır.</p>
  <div class="flex flex-wrap gap-2">
    <select id="aiFocus" aria-label="Analiz odağı" class="border rounded p-2 max-w-full"></select>
    <input id="aiSecret" type="password" autocomplete="off" placeholder="Analiz parolası" aria-label="Cloudflare analiz parolası" class="border rounded p-2 max-w-full">
    <button type="button" id="aiRun" class="rounded bg-blue-700 text-white px-4 py-2">Analiz et</button>
  </div>
  <div id="aiResult" role="status" class="mt-3 whitespace-pre-wrap text-sm"></div>
</details>`);

        let analysisVersion = 0;
        function refreshAnalysis() {
            const {currentUser,globalIsYuku,globalIsTuru,rGrup}=read();
            const panel = document.getElementById('aiPanel');
            const focus = document.getElementById('aiFocus');
            const output = document.getElementById('aiResult');
            const run = document.getElementById('aiRun');
            const secret=document.getElementById('aiSecret');
            function tokenNow(){
                const t=sessionStorage.getItem(key);
                return t && Number(t.split('.')[0])>Date.now()+5000 ? t : null;
            }
            const reset = () => {
                secret.value='';
                secret.hidden=!!tokenNow();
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
                const version = ++analysisVersion;
                run.disabled = true;
                output.textContent = 'Havaleler inceleniyor…';
                try {
                    let token=tokenNow();
                    if(!token){
                        secret.hidden=false;
                        const pw=secret.value;
                        secret.value='';
                        if(!pw || pw.startsWith('sk-')) return output.textContent='Cloudflare analiz parolanızı girin. API anahtarınızı girmeyin.';
                        try { token=await login(currentUser.username,pw); }
                        catch { return output.textContent='Analiz doğrulanamadı. Analiz parolasını ve bağlantınızı kontrol edin.'; }
                        if(version!==analysisVersion) return;
                        sessionStorage.setItem(key,token);
                        secret.hidden=true;
                    }
                    const response = await fetch(analysisURL, {
                        method:'POST', redirect:'error', signal:AbortSignal.timeout(45000),
                        headers:{'Content-Type':'application/json',Authorization:'Bearer '+token},
                        body:JSON.stringify({turler,personel,odak:focus.value})
                    });
                    const {text} = await response.json();
                    if(response.status===401){sessionStorage.removeItem(key);secret.hidden=false;}
                    if (version === analysisVersion) output.textContent = response.ok
                        ? text.replace(/\bP\d+\b/g,id=>names.get(id)||id) : text;
                } catch {
                    if (version === analysisVersion) output.textContent = 'Analiz servisine ulaşılamadı.';
                } finally {
                    if (version === analysisVersion) run.disabled = false;
                }
            };
        }

    new MutationObserver(refreshAnalysis).observe(table,{childList:true});
    refreshAnalysis();
    const panel=document.getElementById('aiPanel');
    const header=document.querySelector('#main-app-wrapper header');
    if(header){
        const shortcut=document.createElement('button');
        shortcut.id='aiShortcut';
        shortcut.type='button';
        shortcut.textContent='✦  Yapay Zekâ ile Havale Analizi  ↓';
        shortcut.style.cssText='display:block;width:100%;padding:11px 16px;background:#164a79;color:white;font-size:15px;font-weight:700;border-bottom:3px solid #ffca28;cursor:pointer';
        shortcut.setAttribute('aria-controls','aiPanel');
        shortcut.onclick=()=>{
            panel.open=true;
            panel.scrollIntoView({block:'center'});
            panel.querySelector('summary').focus({preventScroll:true});
        };
        header.after(shortcut);
    }
    if(typeof ResizeObserver!=='undefined') new ResizeObserver(()=>{const box=panel.closest('.accordion-content');if(box?.style.maxHeight && box.style.maxHeight!=='0px')box.style.maxHeight=box.scrollHeight+'px';}).observe(panel);
}