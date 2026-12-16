/* ---------- Visitors ---------- */
let vDays=7,vGot=false;
function loadV(){const O=document.getElementById('vOut'),d=vDays;vGot=true;O.innerHTML='<p class="msg w">Loading visitors…</p>';
 google.script.run.withSuccessHandler(s=>{if(d===vDays)drawV(s)}).withFailureHandler(e=>{O.innerHTML='<p class="msg">'+esc(e.message)+'</p>'}).getVisitors(d)}
function drawV(s){
 const st=(n,t)=>`<div class="st"><b>${n}</b><span class="w">${t}</span></div>`;
 const box=(t,L)=>`<div class="vh w">${t}</div><div class="vbox">${L.length?L.map(x=>`<div class="vr"><span>${esc(x[0])}</span><b>${x[1]}</b></div>`).join(''):'<div class="vr"><span class="muted">Nothing yet</span></div>'}</div>`;
 document.getElementById('vOut').innerHTML='<div class="vh w" style="margin-top:4px">QR card</div><div class="stats" style="margin-bottom:0">'+st(s.scanned,'Scanned')+st(s.finished,'Left a review')+st(s.scanned-s.finished,'No review')+'</div>'
 +(s.fromSite?`<p class="vnote">${s.fromSite} more opened the review form from your website.</p>`:'')
 +`<div class="vh w">Latest scans</div><div class="vbox">${s.recent.length?s.recent.map(r=>`<div class="vr"><span>${esc(r.when)}<br><span class="muted">${esc(r.device)}</span></span><span class="badge w ${r.done?'b-shipped':'b-new'}">${r.done?'Left a review':'No review'}</span></div>`).join(''):'<div class="vr"><span class="muted">No scans yet</span></div>'}</div>`
 +'<div class="vh w">Whole website</div><div class="stats" style="margin-bottom:0">'+st(s.visitors,'Visitors')+st(s.phone,'On a phone')+st(s.computer,'On a computer')+'</div>'
 +box('Where they came from',s.sources)+box('Pages they opened',s.pages)
 +'<p class="vnote">Counting started December 16, 2026. Visitors are anonymous, and each person is counted once per phone or computer. To leave yourself out, open elitememoryco.github.io/?me=1 once on each of your devices.</p>';
}
document.querySelectorAll('#vTabs .tab').forEach(t=>t.onclick=()=>{document.querySelectorAll('#vTabs .tab').forEach(x=>x.classList.remove('on'));t.classList.add('on');vDays=+t.dataset.d;loadV()});

