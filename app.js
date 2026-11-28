/* Mes finances — interface. Les données restent dans l'appareil (IndexedDB). */
(function(){
const F=FIN, $=s=>document.querySelector(s), $$=s=>[...document.querySelectorAll(s)];
const esc=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const fmt=n=>(n<0?'−':'')+Math.abs(n).toLocaleString('fr-BE',{minimumFractionDigits:2,maximumFractionDigits:2})+' €';
const fmt0=n=>(n<0?'−':'')+Math.round(Math.abs(n)).toLocaleString('fr-BE')+' €';
const MOIS=['janv.','févr.','mars','avr.','mai','juin','juil.','août','sept.','oct.','nov.','déc.'];
const mlab=m=>MOIS[+m.slice(5,7)-1]+' '+m.slice(2,4);
const today=()=>{const d=new Date();return new Date(d-d.getTimezoneOffset()*6e4).toISOString().slice(0,10)}, nowM=()=>today().slice(0,7);
let D=null, KEY=null, SALT=null, view='home', period=6, shown=80, shownS=30, dfilter='open', chartData=[];

/* ================= stockage local (IndexedDB) + chiffrement optionnel ================= */
const idb=()=>new Promise((res,rej)=>{const r=indexedDB.open('mes-finances',1);r.onupgradeneeded=()=>r.result.createObjectStore('kv');r.onsuccess=()=>res(r.result);r.onerror=()=>rej(r.error)});
async function kvGet(k){const db=await idb();return new Promise((res,rej)=>{const q=db.transaction('kv').objectStore('kv').get(k);q.onsuccess=()=>res(q.result);q.onerror=()=>rej(q.error)})}
async function kvSet(k,v){const db=await idb();return new Promise((res,rej)=>{const t=db.transaction('kv','readwrite');t.objectStore('kv').put(v,k);t.oncomplete=()=>res();t.onerror=()=>rej(t.error)})}
async function kvDel(k){const db=await idb();return new Promise(res=>{const t=db.transaction('kv','readwrite');t.objectStore('kv').delete(k);t.oncomplete=()=>res()})}
const enc=new TextEncoder(),dec=new TextDecoder();
async function deriveKey(pin,salt){const base=await crypto.subtle.importKey('raw',enc.encode(pin),'PBKDF2',false,['deriveKey']);return crypto.subtle.deriveKey({name:'PBKDF2',salt,iterations:250000,hash:'SHA-256'},base,{name:'AES-GCM',length:256},false,['encrypt','decrypt'])}
let saveQ=Promise.resolve();
function persist(){saveQ=saveQ.then(async()=>{const json=JSON.stringify(D);
  if(KEY){const iv=crypto.getRandomValues(new Uint8Array(12));const ct=await crypto.subtle.encrypt({name:'AES-GCM',iv},KEY,enc.encode(json));await kvSet('data',{enc:true,salt:SALT,iv,ct})}
  else await kvSet('data',{enc:false,json})}).catch(e=>toast('Échec de l\'enregistrement local : '+e.message));return saveQ}
function changed(){persist();render()}

/* ================= export / import Excel ================= */
const daysSince=d=>d?Math.floor((Date.now()-new Date(d).getTime())/864e5):Infinity;
function topbar(){const n=daysSince(D&&D.meta.lastExport);const t=$('#top');
  $('#top-t').textContent=!D?'Mes finances':n===Infinity?'Jamais exporté : pense à sauvegarder':n===0?'Exporté aujourd\'hui':`Dernier export il y a ${n} j`;
  t.classList.toggle('warn',!!D&&D.tx.length>0&&n>7)}
async function exportXlsx(){
  const name='Finances-'+today()+'.xlsx';
  const buf=XLSX.write(F.toWorkbook(D),{bookType:'xlsx',type:'array',compression:true});
  const blob=new Blob([buf],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
  let done=false;
  try{const file=new File([blob],name,{type:blob.type});if(navigator.canShare&&navigator.canShare({files:[file]})){await navigator.share({files:[file],title:name});done=true}}
  catch(e){if(e&&e.name==='AbortError')return false}
  if(!done){const a=$('#dl'),u=URL.createObjectURL(blob);a.href=u;a.download=name;a.click();setTimeout(()=>URL.revokeObjectURL(u),5000)}
  D.meta.lastExport=new Date().toISOString();await persist();topbar();return true}
async function readWorkbookFile(f){const buf=await f.arrayBuffer();return F.fromWorkbook(XLSX.read(buf,{type:'array'}))}
function selfNames(){return (D.meta.selfNames||'').split(';').map(s=>s.trim()).filter(Boolean)}
async function importBank(f,st){
  const text=await f.text();const kind=F.detect(text);
  const rows=kind==='B'?F.parseBNP(D,text,selfNames()):F.parseRevolut(D,text,selfNames());
  const add=F.merge(D,rows);await persist();
  st.textContent=`${kind==='B'?'BNP':'Revolut'} : ${rows.length} lignes lues, ${add.length} nouvelles à trier${rows.length-add.length?` (${rows.length-add.length} déjà connues ignorées)`:''}.`;render()}

/* ================= aperçu ================= */
const sorted=()=>[...D.tx].sort((a,b)=>b.d.localeCompare(a.d)||a.a-b.a);
function monthsRange(){const first=D.tx.reduce((m,t)=>t.d<m?t.d:m,today()).slice(0,7);let start=first;
  if(period){const d=new Date(nowM()+'-15T12:00:00');d.setMonth(d.getMonth()-(period-1));start=d.toISOString().slice(0,7)}
  const out=[];let m=start;while(m<=nowM()){out.push(m);m=F.addM(m,1)}return out}
function renderHome(){
  $('#period').innerHTML=[[1,'1 mois'],[3,'3 mois'],[6,'6 mois'],[12,'12 mois'],[0,'Tout']].map(([v,l])=>`<button data-p="${v}" class="${v===period?'on':''}">${l}</button>`).join('');
  const months=monthsRange(),set=new Set(months),rows=D.tx.filter(t=>set.has(t.d.slice(0,7)));
  const sp=rows.filter(t=>F.isSpend(D,t)),out=sp.reduce((s,t)=>s-t.a,0),inc=rows.filter(F.isIncome),inn=inc.reduce((s,t)=>s+t.a,0),sal=inc.filter(t=>t.c==='Salaire').reduce((s,t)=>s+t.a,0);
  $('#h-sub').textContent=period===1?'Ce mois-ci':`${mlab(months[0])} → ${mlab(months[months.length-1])}`;
  $('#kpis').innerHTML=[[fmt0(out),'dépensé'],[fmt0(inn),'reçu (dont salaire '+fmt0(sal)+')'],[fmt0(inn-out),'solde'],[fmt0(out/months.length),'dépensé / mois']].map(([b,s])=>`<div class="kpi"><b>${esc(b)}</b><span>${esc(s)}</span></div>`).join('');
  const byM=Object.fromEntries(months.map(m=>[m,0]));sp.forEach(t=>{byM[t.d.slice(0,7)]-=t.a});chartData=months.map(m=>[m,byM[m]]);draw();
  const w=F.wallet(D);$('#wallet').innerHTML=`<div class="top"><div><h3>Porte-monnaie (cash)</h3><div class="sub">depuis le ${esc(D.meta.walletStart)}</div></div><span class="big">${fmt(w)}</span></div><div class="btns"><button class="btn sm" data-cash="1">+ Mouvement cash</button><button class="btn ghost sm" data-adjust="1">J'ai compté mon cash</button></div>`;
  const bc={};sp.forEach(t=>{bc[t.c]=(bc[t.c]||0)-t.a});const cs=Object.entries(bc).sort((a,b)=>b[1]-a[1]),mx=cs[0]?cs[0][1]:1;
  $('#cats').innerHTML=cs.map(([c,v])=>`<button class="row" data-cat="${esc(c)}"><span>${esc(c)}</span><span class="track"><i style="width:${(v/mx*100).toFixed(1)}%"></i></span><span class="num">${fmt0(v)} <small class="sub">${(v/out*100).toFixed(0)}%</small></span></button>`).join('')||'<p class="sub">Aucune dépense sur la période.</p>';
  const bn={};sp.forEach(t=>{if(t.c!=='Compte commun'&&t.c!=='Logement')bn[t.n]=(bn[t.n]||0)-t.a});const ns=Object.entries(bn).sort((a,b)=>b[1]-a[1]).slice(0,10),nx=ns[0]?ns[0][1]:1;
  $('#tops').innerHTML=ns.map(([n,v])=>`<button class="row" data-name="${esc(n)}"><span>${esc(n)}</span><span class="track"><i style="width:${(v/nx*100).toFixed(1)}%;background:var(--acc)"></i></span><span class="num">${fmt0(v)}</span></button>`).join('');
}
function draw(){const s=$('#chart'),W=s.clientWidth,H=s.clientHeight;if(!W||!chartData.length)return;
  const d=chartData,mx=Math.max(1,...d.map(x=>x[1])),pb=22,pt=18,bw=W/d.length,gap=Math.min(6,bw*.25);
  const nice=Math.pow(10,Math.floor(Math.log10(mx))),step=mx/nice>5?nice*2:mx/nice>2?nice:nice/2;
  let g='';for(let v=step;v<mx;v+=step){const y=pt+(H-pt-pb)*(1-v/mx);g+=`<line x1="0" x2="${W}" y1="${y}" y2="${y}" stroke="currentColor" stroke-opacity=".18"/><text x="${W}" y="${y-3}" text-anchor="end" font-size="11" fill="currentColor" opacity=".7">${esc(fmt0(v))}</text>`}
  const every=Math.ceil(d.length/(W<520?6:12)),avg=d.reduce((a,x)=>a+x[1],0)/d.length;
  g+=d.map(([m,v],i)=>{const h=(H-pt-pb)*v/mx,x=i*bw+gap/2,w=Math.max(2,bw-gap),y=H-pb-h,r=Math.min(4,w/2,h);
    return `<path d="M${x},${H-pb}V${y+r}Q${x},${y} ${x+r},${y}H${x+w-r}Q${x+w},${y} ${x+w},${y+r}V${H-pb}Z" fill="var(--skyink)" opacity="${m===nowM()?.55:.92}"/>`+(i%every===0?`<text x="${x+w/2}" y="${H-6}" text-anchor="middle" font-size="11" fill="currentColor" opacity=".8">${esc(d.length>14?m.slice(5)+'/'+m.slice(2,4):mlab(m))}</text>`:'')+`<rect x="${i*bw}" y="0" width="${bw}" height="${H}" fill="transparent" data-i="${i}"/>`}).join('');
  if(d.length>1){const y=pt+(H-pt-pb)*(1-avg/mx);g+=`<line x1="0" x2="${W}" y1="${y}" y2="${y}" stroke="var(--acc)" stroke-width="2" stroke-dasharray="5 4"/><text x="2" y="${y-4}" font-size="12" fill="currentColor">moyenne ${esc(fmt0(avg))}</text>`}
  s.innerHTML=g}
new ResizeObserver(draw).observe($('#chart'));
$('#chart').addEventListener('pointermove',e=>{const i=e.target.dataset&&e.target.dataset.i,t=$('#tip');if(i===undefined){t.style.display='none';return}const [m,v]=chartData[+i];t.textContent=mlab(m)+' : '+fmt(v);t.style.display='block';const r=$('#fig').getBoundingClientRect();t.style.left=Math.min(r.width-140,Math.max(0,e.clientX-r.left-60))+'px';t.style.top='0px'});
$('#chart').addEventListener('pointerleave',()=>$('#tip').style.display='none');
$('#chart').addEventListener('click',e=>{const i=e.target.dataset&&e.target.dataset.i;if(i===undefined)return;resetFilters();$('#fmon').value=chartData[+i][0];go('tx')});

/* ================= mouvements ================= */
const allCats=()=>[...new Set([...(D.cats||F.CATS),...F.PROTECTED,...D.tx.map(t=>t.c)])];
const NEWC='__new__';
const catOpts=sel=>allCats().map(c=>`<option ${c===sel?'selected':''}>${esc(c)}</option>`).join('')+`<option value="${NEWC}">+ Nouvelle catégorie…</option>`;
function addCategory(name){name=String(name||'').trim().slice(0,40);if(!name)return '';if(!D.cats.includes(name))D.cats.push(name);persist();return name}
/* « + Nouvelle catégorie… » dans n'importe quelle liste de catégories */
document.addEventListener('change',e=>{const s=e.target;if(s.tagName!=='SELECT'||s.value!==NEWC)return;
  const n=addCategory(prompt('Nom de la nouvelle catégorie'));
  if(!n){s.selectedIndex=0;return}
  const o=document.createElement('option');o.textContent=n;s.insertBefore(o,s.lastElementChild);s.value=n;},true);
const tripOpts=sel=>'<option value="">—</option>'+D.trips.map(t=>`<option value="${esc(t.id)}" ${t.id===sel?'selected':''}>${esc(t.name)}</option>`).join('');
const tripName=id=>(D.trips.find(t=>t.id===id)||{}).name||id;
let tripFilter='';
function fillFilters(){const c=$('#fcat').value,m=$('#fmon').value;const ms=[...new Set(D.tx.map(t=>t.d.slice(0,7)))].sort().reverse();
  $('#fmon').innerHTML='<option value="">Tous les mois</option>'+ms.map(x=>`<option value="${esc(x)}">${mlab(x)}</option>`).join('');
  $('#fcat').innerHTML='<option value="">Toutes catégories</option>'+allCats().map(x=>`<option>${esc(x)}</option>`).join('');$('#fcat').value=c;$('#fmon').value=m}
function resetFilters(){fillFilters();$('#q').value='';$('#fcat').value='';$('#fmon').value='';$('#facc').value='';tripFilter='';shown=80}
function txRow(t){return `<button class="it" data-id="${esc(t.id)}"><span>${esc(t.n)}</span><span class="num ${t.a>0?'pos':''}">${t.a>0?'+':''}${fmt(t.a)}</span><small>${esc(t.d.slice(8))}/${esc(t.d.slice(5,7))}/${esc(t.d.slice(2,4))} · ${esc(t.c)} · ${esc(F.ACC[t.acc]||t.acc)}${t.note?' · '+esc(t.note):''}${t.trip?' · ✈ '+esc(tripName(t.trip)):''}${!t.v?' · <b>à trier</b>':''}</small></button>`}
function renderTx(){const q=$('#q').value.trim().toLowerCase(),c=$('#fcat').value,m=$('#fmon').value,ac=$('#facc').value;
  const f=sorted().filter(t=>(!tripFilter||t.trip===tripFilter)&&(!c||t.c===c)&&(!m||t.d.startsWith(m))&&(!ac||t.acc===ac)&&(!q||(t.n+' '+t.note).toLowerCase().includes(q)));
  const o=f.filter(t=>F.isSpend(D,t)).reduce((s,t)=>s-t.a,0),i=f.filter(F.isIncome).reduce((s,t)=>s+t.a,0);
  $('#tx-sum').textContent=(tripFilter?'✈ '+tripName(tripFilter)+' · ':'')+`${f.length} mouvements · dépenses ${fmt(o)} · entrées ${fmt(i)}`;
  let h='',cur='';f.slice(0,shown).forEach(t=>{const mm=t.d.slice(0,7);if(mm!==cur){cur=mm;h+=`<div class="mhead"><span>${mlab(mm)}</span></div>`}h+=txRow(t)});
  $('#txlist').innerHTML=h||'<p class="sub">Rien ne correspond.</p>';$('#more').classList.toggle('hide',f.length<=shown)}
function learn(t){if(t.k)D.aliases[t.k]=[t.n,t.c];for(const k in D.aliases)if(D.aliases[k][0]===t.n)D.aliases[k]=[t.n,t.c]}
function setCat(t,c,all,nn){const old=t.n;nn=nn||old;if(all){D.tx.forEach(x=>{if(x.n===old){x.c=c;x.n=nn}});for(const k in D.aliases)if(D.aliases[k][0]===old)D.aliases[k]=[nn,c];t.n=nn;t.c=c;learn(t)}else{t.c=c;t.n=nn}}
function openTx(id){const t=D.tx.find(x=>x.id===id);const same=D.tx.filter(x=>x.n===t.n).length;
  sheet(`<h3>${esc(t.n)}</h3><div class="sub">${esc(t.d)} · ${esc(F.ACC[t.acc]||t.acc)} · <b class="${t.a>0?'pos':''}">${fmt(t.a)}</b></div>
  <form class="f" id="fx"><label>Nom<input name="n" value="${esc(t.n)}"></label><label>Catégorie<select name="c">${catOpts(t.c)}</select></label>
  ${same>1?`<label class="chk"><input type="checkbox" name="all"> Appliquer aux ${same} « ${esc(t.n)} » et retenir la règle</label>`:`<label class="chk"><input type="checkbox" name="all"> Retenir la règle pour les prochains imports</label>`}
  <label>Voyage<select name="t">${tripOpts(t.trip)}</select></label><label>Note<input name="note" value="${esc(t.note)}"></label>
  <div class="two"><label>Date<input type="date" name="d" value="${esc(t.d)}"></label><label>Montant<input name="a" inputmode="decimal" value="${t.a}"></label></div>
  <div class="btns"><button class="btn">Enregistrer</button><button type="button" class="btn ghost" id="del">Supprimer</button><button type="button" class="btn ghost" data-close>Fermer</button></div></form>`);
  $('#fx').onsubmit=e=>{e.preventDefault();const G=new FormData(e.target);setCat(t,G.get('c'),!!G.get('all'),G.get('n').trim());t.note=G.get('note');t.trip=G.get('t');t.d=G.get('d')||t.d;t.a=F.r2(F.num(G.get('a')));t.v=true;closeSheet();changed()};
  $('#del').onclick=()=>confirmBox('Supprimer ce mouvement ?',()=>{D.tx=D.tx.filter(x=>x!==t);closeSheet();changed()})}
function addTx(acc){sheet(`<h3>Nouvelle dépense</h3><form class="f" id="fa"><div class="two"><label>Date<input type="date" name="d" value="${today()}" required></label><label>Montant (€)<input name="a" inputmode="decimal" required placeholder="12,50"></label></div>
  <label>Nom (enseigne ou personne)<input name="n" required placeholder="ex. Resto, Karima…"></label><label>Catégorie<select name="c">${catOpts('Restaurants & livraison')}</select></label>
  <label>Payé avec<select name="acc"><option value="C">Cash</option><option value="B">BNP</option><option value="R">Revolut</option><option value="J">Compte commun</option></select></label>
  <label>Voyage<select name="t">${tripOpts('')}</select></label><label>Note<input name="note"></label>
  <p class="sub">Payé par carte ? Il arrivera aussi avec ton prochain relevé : dans ce cas, ne l'ajoute pas ici.</p>
  <div class="btns"><button class="btn">Ajouter</button><button type="button" class="btn ghost" data-close>Annuler</button></div></form>`);
  $('#fa').onsubmit=e=>{e.preventDefault();const G=new FormData(e.target),a=Math.abs(F.num(G.get('a')));if(!a)return;
    D.tx.push({id:F.uid('M'),d:G.get('d'),a:-F.r2(a),n:G.get('n').trim(),c:G.get('c'),acc:G.get('acc'),note:G.get('note'),trip:G.get('t'),v:true,k:''});closeSheet();changed()}}
const CASHT={spend:['Dépense en cash',-1],recv:['Cash reçu',1],dep:['Déposé sur un compte',-1],wd:['Retrait (hors relevé)',1]};
function addCash(){sheet(`<h3>Mouvement cash</h3><form class="f" id="fcash"><label>Type<select name="ty">${Object.entries(CASHT).map(([k,v])=>`<option value="${k}">${v[0]}</option>`).join('')}</select></label>
  <div class="two"><label>Date<input type="date" name="d" value="${today()}" required></label><label>Montant (€)<input name="a" inputmode="decimal" required></label></div>
  <label id="l-n">Pour quoi / de qui<input name="n" placeholder="ex. Coiffeur, cadeau de Salim…"></label><label id="l-c">Catégorie<select name="c">${catOpts('Restaurants & livraison')}</select></label><label>Note<input name="note"></label>
  <p class="sub" id="cash-help"></p><div class="btns"><button class="btn">Ajouter</button><button type="button" class="btn ghost" data-close>Annuler</button></div></form>`);
  const sync=()=>{const ty=$('#fcash [name=ty]').value;$('#l-c').classList.toggle('hide',ty==='dep'||ty==='wd');
    $('#cash-help').textContent={spend:'Sort du porte-monnaie et compte comme dépense.',recv:'Entre dans le porte-monnaie (choisis « Proches » ou « Autres revenus »).',dep:'Sort du porte-monnaie vers ton compte : ce n\'est pas une dépense. Le dépôt apparaîtra aussi sur ton relevé, sans compter double.',wd:'Normalement les retraits arrivent avec ton relevé BNP. À utiliser seulement pour un retrait qui n\'y sera pas.'}[ty];
    if(ty==='recv')$('#fcash [name=c]').value='Proches'};
  $('#fcash [name=ty]').onchange=sync;sync();
  $('#fcash').onsubmit=e=>{e.preventDefault();const G=new FormData(e.target),ty=G.get('ty'),a=Math.abs(F.num(G.get('a')));if(!a)return;
    const n=G.get('n').trim()||CASHT[ty][0],c=ty==='dep'||ty==='wd'?'Transfert interne':G.get('c');
    D.tx.push({id:F.uid('M'),d:G.get('d'),a:F.r2(a*CASHT[ty][1]),n,c,acc:'C',note:G.get('note'),trip:'',v:true,k:''});closeSheet();changed()}}
function adjustCash(){const w=F.wallet(D);sheet(`<h3>J'ai compté mon cash</h3><p class="sub">L'app pense que tu as ${fmt(w)}. Indique ce que tu as vraiment : la différence est notée comme « dépenses cash non détaillées ».</p><form class="f" id="fadj"><label>Montant réel (€)<input name="a" inputmode="decimal" required></label><div class="btns"><button class="btn">Ajuster</button><button type="button" class="btn ghost" data-close>Annuler</button></div></form>`);
  $('#fadj').onsubmit=e=>{e.preventDefault();const real=F.num(new FormData(e.target).get('a')),diff=F.r2(real-w);if(diff)D.tx.push({id:F.uid('M'),d:today(),a:diff,n:diff<0?'Dépenses cash non détaillées':'Cash retrouvé',c:diff<0?'Cash (non détaillé)':'Autres revenus',acc:'C',note:'Ajustement après comptage',trip:'',v:true,k:''});closeSheet();changed()}}

/* ================= à trier ================= */
const todo=()=>sorted().filter(t=>!t.v||t.c==='À classer');
function renderSort(){const U=todo();
  $('#sort-head').innerHTML=U.length?`<h2>${U.length} mouvement${U.length>1?'s':''} à trier</h2><p class="sub">Vérifie la catégorie proposée et touche OK. « Toujours » retient la règle pour les prochains imports.</p><div class="btns"><button class="btn ghost sm" id="ok-all">Valider tout ce qui a déjà une catégorie</button></div>`:'<h2>Tout est trié 👌</h2>';
  $('#sortlist').innerHTML=U.slice(0,shownS).map(t=>`<div class="card sortc"><div class="top"><div><h3>${esc(t.n)}</h3><div class="sub">${esc(t.d)} · ${esc(F.ACC[t.acc]||t.acc)}${t.note?' · '+esc(t.note):''}</div></div><b class="num ${t.a>0?'pos':''}">${fmt(t.a)}</b></div>
    <div class="row2"><select data-sc="${esc(t.id)}">${t.c==='À classer'?'<option value="">Choisir…</option>':''}${allCats().filter(c=>c!=='À classer').map(c=>`<option ${c===t.c?'selected':''}>${esc(c)}</option>`).join('')}<option value="${NEWC}">+ Nouvelle catégorie…</option></select><button class="btn sm" data-ok="${esc(t.id)}">OK</button></div>
    <div class="btns" style="margin-top:6px"><label class="chk"><input type="checkbox" data-al="${esc(t.id)}" ${t.k&&!D.aliases[t.k]?'checked':''}> Toujours</label><button class="linkbtn" data-ed="${esc(t.id)}">Modifier le nom, la note…</button></div></div>`).join('');
  $('#more-s').classList.toggle('hide',U.length<=shownS);
  const Q=D.check.map((c,i)=>[c,i]).filter(([c])=>c[5]!=='fait');
  $('#qlist').innerHTML=Q.length?`<h2>Notes à vérifier (${Q.length})</h2>`+Q.map(([c,i])=>`<div class="card"><div class="top"><h3>${esc(c[2])}</h3><span class="tag">${esc(c[0])}</span></div><div class="sub" style="margin-top:4px">${esc(c[3])}</div><div class="f"><input data-ans="${i}" value="${esc(c[4])}" placeholder="Ta réponse (optionnel)"></div><div class="btns"><button class="btn sm" data-done="${i}">C'est vérifié</button></div></div>`).join(''):'';
}
function okOne(id){const t=D.tx.find(x=>x.id===id);const c=$(`[data-sc="${id}"]`).value;if(!c||c===NEWC)return toast('Choisis une catégorie');t.c=c;t.v=true;if($(`[data-al="${id}"]`).checked)learn(t);changed()}
$('#sortlist').addEventListener('click',e=>{const s=e.target.dataset;if(s.ok)okOne(s.ok);if(s.ed)openTx(s.ed)});
$('#sort-head').addEventListener('click',e=>{if(e.target.id==='ok-all'){const U=todo().filter(t=>t.c!=='À classer');confirmBox(`Valider ${U.length} mouvements avec la catégorie proposée ?`,()=>{U.forEach(t=>t.v=true);changed()})}});
$('#qlist').addEventListener('click',e=>{const i=e.target.dataset.done;if(i===undefined)return;const c=D.check[+i];c[4]=$(`[data-ans="${i}"]`).value;c[5]='fait';changed()});
$('#more-s').onclick=()=>{shownS+=50;renderSort()};
$('#add-q').onclick=()=>{sheet(`<h3>Note à vérifier</h3><form class="f" id="fq"><label>Quoi<input name="i" required placeholder="ex. Remboursement de Karima"></label><label>Question / rappel<input name="q"></label><div class="btns"><button class="btn">Ajouter</button><button type="button" class="btn ghost" data-close>Annuler</button></div></form>`);
  $('#fq').onsubmit=e=>{e.preventDefault();const G=new FormData(e.target);D.check.push(['Rappel','',G.get('i'),G.get('q'),'','à faire']);closeSheet();changed()}};
$('#imp-file').onchange=async e=>{const f=e.target.files[0];if(!f)return;const st=$('#imp-st');st.textContent='Lecture…';try{await importBank(f,st)}catch(err){st.textContent='Fichier non reconnu : '+err.message}e.target.value=''};

/* ================= dettes ================= */
function renderDebts(){$$('#dseg button').forEach(b=>b.classList.toggle('on',b.dataset.s===dfilter));
  const L=D.debts.filter(d=>(d.status||'open')===dfilter),op=D.debts.filter(d=>d.status==='open');
  const owe=op.filter(d=>d.direction==='je_dois').reduce((s,d)=>s+d.amount-F.paid(D,d),0),owed=op.filter(d=>d.direction==='on_me_doit').reduce((s,d)=>s+d.amount-F.paid(D,d),0);
  $('#dsum').textContent=dfilter==='open'?`Je dois encore ${fmt(owe)} · On me doit ${fmt(owed)}`:`${L.length} dettes réglées, gardées en archive.`;
  $('#dlist').innerHTML=L.map(d=>{const p=F.paid(D,d),rest=Math.max(0,d.amount-p),pc=d.amount?Math.min(100,p/d.amount*100):0,P=D.pays.filter(x=>x[0]===d.id);
   return `<div class="card"><div class="top"><div><h3>${esc(d.title)}</h3><div class="sub">${esc(F.DIR[d.direction]||'')} · ${esc(d.who)}</div></div><span class="tag ${d.status==='open'?'open':''}">${d.status==='open'?'en cours':'clôturée'}</span></div>
   ${d.status==='open'?`<div class="meter"><i style="width:${pc}%"></i></div><div class="sub">Payé ${fmt(p)} sur ${fmt(d.amount)} · <b style="color:var(--ink)">reste ${fmt(rest)}</b></div>`:`<div class="sub" style="margin-top:6px">Total ${fmt(d.amount)}${d.closed?' · clôturée le '+esc(d.closed):''}</div>`}
   <details style="margin-top:8px"><summary class="sub">Détail</summary><table>${(d.items||[]).map(x=>`<tr><td>${esc(x[0])}</td><td class="num">${fmt(x[1])}</td></tr>`).join('')}${P.map(x=>`<tr><td>Paiement ${esc(x[1])}</td><td class="num pos">−${fmt(x[2])}</td></tr>`).join('')}</table>${d.note?`<pre class="note">${esc(d.note)}</pre>`:''}</details>
   <div class="btns">${d.status==='open'?`<button class="btn ghost sm" data-pay="${esc(d.id)}">+ Paiement</button><button class="btn sm" data-fin="${esc(d.id)}">Marquer terminée</button>`:`<button class="btn ghost sm" data-reopen="${esc(d.id)}">Rouvrir</button>`}<button class="btn ghost sm" data-dedit="${esc(d.id)}">Modifier</button></div></div>`}).join('')||'<p class="sub">Rien ici.</p>'}
function debtForm(d){const n=!d;d=d||{title:'',direction:'je_dois',who:'',amount:'',note:'',items:[]};
  sheet(`<h3>${n?'Nouvelle dette':'Modifier la dette'}</h3><form class="f" id="fd"><label>Titre<input name="t" required value="${esc(d.title)}" placeholder="ex. Prêt pour le resto"></label>
  <div class="two"><label>Sens<select name="dir">${Object.entries(F.DIR).map(([k,v])=>`<option value="${k}" ${k===d.direction?'selected':''}>${v}</option>`).join('')}</select></label><label>Personne<input name="w" required value="${esc(d.who)}"></label></div>
  <label>Montant total (€)<input name="a" inputmode="decimal" required value="${esc(d.amount)}"></label><label>Note<input name="note" value="${esc(d.note)}"></label>
  <div class="btns"><button class="btn">Enregistrer</button>${n?'':'<button type="button" class="btn ghost" id="ddel">Supprimer</button>'}<button type="button" class="btn ghost" data-close>Annuler</button></div></form>`);
  $('#fd').onsubmit=e=>{e.preventDefault();const G=new FormData(e.target),a=F.num(G.get('a'));
    if(n)D.debts.unshift({id:F.uid('D'),title:G.get('t'),direction:G.get('dir'),who:G.get('w'),amount:a,items:[[G.get('t'),a]],status:'open',closed:'',note:G.get('note')});
    else Object.assign(d,{title:G.get('t'),direction:G.get('dir'),who:G.get('w'),amount:a,note:G.get('note')});closeSheet();changed()};
  const del=$('#ddel');if(del)del.onclick=()=>confirmBox('Supprimer cette dette et ses paiements ?',()=>{D.debts=D.debts.filter(x=>x!==d);D.pays=D.pays.filter(p=>p[0]!==d.id);closeSheet();changed()})}
$('#dlist').addEventListener('click',e=>{const s=e.target.dataset;const d=D.debts.find(x=>x.id===(s.pay||s.fin||s.reopen||s.dedit));if(!d)return;
  if(s.pay){sheet(`<h3>Paiement · ${esc(d.title)}</h3><form class="f" id="fp"><div class="two"><label>Date<input type="date" name="d" value="${today()}"></label><label>Montant (€)<input name="a" inputmode="decimal" required value="${Math.max(0,d.amount-F.paid(D,d)).toFixed(2)}"></label></div><div class="btns"><button class="btn">Enregistrer</button><button type="button" class="btn ghost" data-close>Annuler</button></div></form>`);
    $('#fp').onsubmit=ev=>{ev.preventDefault();const G=new FormData(ev.target);D.pays.push([d.id,G.get('d'),F.num(G.get('a'))]);if(F.paid(D,d)>=d.amount-0.005){d.status='closed';d.closed=G.get('d')}closeSheet();changed()}}
  if(s.fin){d.status='closed';d.closed=today();changed()}
  if(s.reopen){d.status='open';d.closed='';changed()}
  if(s.dedit)debtForm(d)});
$('#add-debt').onclick=()=>debtForm(null);
$('#dseg').onclick=e=>{const b=e.target.closest('button');if(b){dfilter=b.dataset.s;renderDebts()}};

/* ================= fixes ================= */
function renderFixed(){const ys=[...new Set([...D.tx.map(t=>t.d.slice(0,4)),today().slice(0,4)])].sort().reverse();const cur=$('#fyear').value;
  $('#fyear').innerHTML=ys.map(y=>`<option>${y}</option>`).join('');$('#fyear').value=ys.includes(cur)?cur:ys[0];
  const Y=$('#fyear').value,cm=nowM(),ms=[...Array(12)].map((_,i)=>Y+'-'+String(i+1).padStart(2,'0')),active=r=>!r.end||r.end>=cm,groups={};
  D.rec.forEach(r=>(groups[r.account]=groups[r.account]||[]).push(r));
  $('#fixlist').innerHTML=Object.entries(groups).map(([g,L])=>`<div class="mhead"><span>${esc(g)}</span><span>${fmt(L.filter(active).reduce((s,r)=>s+F.amountAt(r,cm),0))} / mois</span></div><div class="list">`+L.map(r=>{const yr=ms.reduce((s,m)=>s+(m<=cm&&m>=r.history[0].from&&!(r.end&&m>r.end)?F.amountAt(r,m):0),0);
    return `<button class="it" data-rec="${esc(r.id)}"><span>${esc(r.name)}${active(r)?'':' (arrêtée)'}</span><span class="num">${fmt(F.amountAt(r,cm))}</span><small>${esc(r.category)}${r.day?' · '+esc(r.day):''} · payé en ${Y} : ${fmt(yr)}${r.history.length>1?' · '+r.history.length+' montants':''}</small></button>`}).join('')+'</div>').join('')||'<p class="sub">Aucune charge fixe.</p>';
  $('#yearly').innerHTML=D.yearly.map(r=>{const last=r.history[r.history.length-1]||{amount:0};return `<div class="card"><div class="top"><h3>${esc(r.name)}</h3><span class="num">${fmt(last.amount)}</span></div><div class="sub">${esc(r.month)} · ${r.history.map(h=>esc(h.date.slice(0,4))+' : '+fmt(h.amount)).join(' · ')}</div>${r.note?`<div class="sub">${esc(r.note)}</div>`:''}<div class="btns"><button class="btn ghost sm" data-yr="${esc(r.id)}">+ Nouvelle facture</button></div></div>`}).join('')||'<p class="sub">Aucune.</p>';
  $('#commit').innerHTML=D.com.map(c=>{const end=F.comEnd(c),N=F.diffM(c.start,end)+1,n=Math.max(0,Math.min(F.diffM(c.start,cm)+1,N)),done=cm>=end;
    return `<div class="card"><div class="top"><div><h3>${esc(c.name)}</h3><div class="sub">${fmt(c.monthly)} / mois · ${mlab(c.start)} → ${mlab(end)}</div></div><span class="tag ${done?'':'open'}">${done?'terminé':'en cours'}</span></div><div class="meter"><i style="width:${(n/N*100).toFixed(0)}%"></i></div><div class="sub">${n}/${N} mois · payé ${fmt(n*c.monthly)} · reste ${fmt((N-n)*c.monthly)}${c.note?' · '+esc(c.note):''}</div><div class="btns"><button class="btn ghost sm" data-cdel="${esc(c.id)}">Supprimer</button></div></div>`}).join('')||'<p class="sub">Aucun.</p>'}
$('#fixlist').addEventListener('click',e=>{const b=e.target.closest('[data-rec]');if(!b)return;const r=D.rec.find(x=>x.id===b.dataset.rec);
  sheet(`<h3>${esc(r.name)}</h3><div class="sub">${esc(r.account)} · ${esc(r.category)}</div>${r.note?`<pre class="note">${esc(r.note)}</pre>`:''}
  <table style="margin-top:10px"><tr><th>À partir de</th><th class="num">Montant</th></tr>${r.history.map(h=>`<tr><td>${mlab(h.from)}</td><td class="num">${fmt(h.amount)}</td></tr>`).join('')}</table>
  <form class="f" id="fr"><h3 style="margin-top:8px">Le montant change</h3><div class="two"><label>À partir de<input type="month" name="m" value="${nowM()}"></label><label>Nouveau montant (€)<input name="a" inputmode="decimal"></label></div>
  <label class="chk"><input type="checkbox" name="stop"> Arrêter cette charge à partir de ce mois</label>
  <div class="btns"><button class="btn">Enregistrer</button><button type="button" class="btn ghost" id="rdel">Supprimer</button><button type="button" class="btn ghost" data-close>Fermer</button></div></form>`);
  $('#fr').onsubmit=ev=>{ev.preventDefault();const G=new FormData(ev.target),m=G.get('m');if(G.get('stop'))r.end=F.addM(m,-1);else{if(!G.get('a'))return;r.history=r.history.filter(h=>h.from!==m);r.history.push({from:m,amount:F.num(G.get('a'))});r.history.sort((a,b)=>a.from.localeCompare(b.from))}closeSheet();changed()};
  $('#rdel').onclick=()=>confirmBox('Supprimer cette charge et son historique ?',()=>{D.rec=D.rec.filter(x=>x!==r);closeSheet();changed()})});
$('#yearly').addEventListener('click',e=>{const r=D.yearly.find(x=>x.id===e.target.dataset.yr);if(!r)return;
  sheet(`<h3>${esc(r.name)}</h3><form class="f" id="fy"><div class="two"><label>Date<input type="date" name="d" value="${today()}"></label><label>Montant (€)<input name="a" inputmode="decimal" required></label></div><div class="btns"><button class="btn">Ajouter</button><button type="button" class="btn ghost" data-close>Annuler</button></div></form>`);
  $('#fy').onsubmit=ev=>{ev.preventDefault();const G=new FormData(ev.target);r.history.push({date:G.get('d'),amount:F.num(G.get('a'))});r.history.sort((a,b)=>a.date.localeCompare(b.date));closeSheet();changed()}});
$('#commit').addEventListener('click',e=>{const id=e.target.dataset.cdel;if(id)confirmBox('Supprimer cet engagement ?',()=>{D.com=D.com.filter(c=>c.id!==id);changed()})});
$('#add-rec').onclick=()=>{sheet(`<h3>Nouvelle charge fixe</h3><form class="f" id="fn"><label>Nom<input name="n" required></label><div class="two"><label>Montant / mois (€)<input name="a" inputmode="decimal" required></label><label>Depuis<input type="month" name="m" value="${nowM()}"></label></div><label>Compte<select name="acc"><option>Mon compte</option><option>Compte commun</option></select></label><label>Catégorie<select name="c">${catOpts('Abonnements')}</select></label><label>Quand<input name="day" placeholder="ex. le 5 (domiciliation)"></label><div class="btns"><button class="btn">Ajouter</button><button type="button" class="btn ghost" data-close>Annuler</button></div></form>`);
  $('#fn').onsubmit=e=>{e.preventDefault();const G=new FormData(e.target);D.rec.push({id:F.uid('R'),name:G.get('n'),account:G.get('acc'),category:G.get('c'),day:G.get('day'),history:[{from:G.get('m'),amount:F.num(G.get('a'))}],end:'',note:''});closeSheet();changed()}};
$('#add-yr').onclick=()=>{sheet(`<h3>Nouvelle facture annuelle</h3><form class="f" id="fny"><label>Nom<input name="n" required placeholder="ex. Assurance voiture"></label><label>Quand<input name="m" placeholder="ex. septembre"></label><div class="two"><label>Date<input type="date" name="d" value="${today()}"></label><label>Montant (€)<input name="a" inputmode="decimal" required></label></div><div class="btns"><button class="btn">Ajouter</button><button type="button" class="btn ghost" data-close>Annuler</button></div></form>`);
  $('#fny').onsubmit=e=>{e.preventDefault();const G=new FormData(e.target);D.yearly.push({id:F.uid('Y'),name:G.get('n'),month:G.get('m'),history:[{date:G.get('d'),amount:F.num(G.get('a'))}],note:''});closeSheet();changed()}};
$('#add-com').onclick=()=>{sheet(`<h3>Nouvel engagement</h3><p class="sub">Ex. virer 20 € par mois à quelqu'un pendant 2 ans.</p><form class="f" id="fc"><label>Nom<input name="n" required></label><div class="two"><label>Montant / mois (€)<input name="a" inputmode="decimal" required></label><label>Nombre de mois<input name="k" inputmode="numeric" required value="12"></label></div><label>Premier mois<input type="month" name="m" value="${nowM()}"></label><label>Note<input name="note"></label><div class="btns"><button class="btn">Ajouter</button><button type="button" class="btn ghost" data-close>Annuler</button></div></form>`);
  $('#fc').onsubmit=e=>{e.preventDefault();const G=new FormData(e.target);D.com.push({id:F.uid('C'),name:G.get('n'),monthly:F.num(G.get('a')),start:G.get('m'),months:+G.get('k'),end:'',note:G.get('note')});closeSheet();changed()}};
$('#fyear').onchange=renderFixed;

/* ================= voyages ================= */
function renderTrips(){$('#triplist').innerHTML=[...D.trips].sort((a,b)=>b.start.localeCompare(a.start)).map(t=>{const L=D.tx.filter(x=>x.trip===t.id),sp=L.filter(x=>x.a<0).reduce((s,x)=>s-x.a,0),rb=L.filter(x=>x.a>0).reduce((s,x)=>s+x.a,0),bc={};L.forEach(x=>{if(x.a<0)bc[x.c]=(bc[x.c]||0)-x.a});
  return `<div class="card"><div class="top"><div><h3>${esc(t.name)}</h3><div class="sub">${esc(t.start)} → ${esc(t.end)}</div></div><b class="num" style="font:600 22px ui-rounded,system-ui">${fmt0(sp-rb)}</b></div>
  <div class="sub" style="margin-top:6px">${L.length} paiements${rb?' · '+fmt0(rb)+' remboursés':''}${t.declared?' · total noté : '+fmt0(t.declared):''}</div><div class="sub">${Object.entries(bc).sort((a,b)=>b[1]-a[1]).slice(0,4).map(([c,v])=>esc(c)+' '+fmt0(v)).join(' · ')}</div>${t.notes?`<pre class="note">${esc(t.notes)}</pre>`:''}
  <div class="btns"><button class="btn ghost sm" data-trip="${esc(t.id)}">Voir les paiements</button><button class="btn ghost sm" data-tedit="${esc(t.id)}">Modifier</button></div></div>`}).join('')||'<p class="sub">Aucun voyage.</p>'}
function tripForm(t){const n=!t;t=t||{name:'',start:'',end:'',notes:'',declared:''};
  sheet(`<h3>${n?'Nouveau voyage':'Modifier le voyage'}</h3><form class="f" id="ft"><label>Nom<input name="n" required value="${esc(t.name)}" placeholder="ex. Istanbul 2027"></label><div class="two"><label>Début<input type="date" name="s" required value="${esc(t.start)}"></label><label>Fin<input type="date" name="e" required value="${esc(t.end)}"></label></div><label>Total noté (€, optionnel)<input name="dc" inputmode="decimal" value="${esc(t.declared)}"></label><label>Notes<textarea name="no" rows="5">${esc(t.notes)}</textarea></label><p class="sub">Les paiements « Voyages » entre ces dates y sont rattachés. Tu peux aussi rattacher un paiement depuis Mouvements.</p><div class="btns"><button class="btn">Enregistrer</button>${n?'':'<button type="button" class="btn ghost" id="tdel">Supprimer</button>'}<button type="button" class="btn ghost" data-close>Annuler</button></div></form>`);
  $('#ft').onsubmit=e=>{e.preventDefault();const G=new FormData(e.target);if(n){t={id:F.uid('V')};D.trips.push(t)}Object.assign(t,{name:G.get('n'),start:G.get('s'),end:G.get('e'),declared:F.num(G.get('dc'))||'',notes:G.get('no')});
    D.tx.forEach(r=>{if(r.d>=t.start&&r.d<=t.end&&r.c==='Voyages'&&!r.trip)r.trip=t.id});closeSheet();changed()};
  const del=$('#tdel');if(del)del.onclick=()=>confirmBox('Supprimer ce voyage ? Les paiements restent, sans voyage.',()=>{D.trips=D.trips.filter(x=>x!==t);D.tx.forEach(x=>{if(x.trip===t.id)x.trip=''});closeSheet();changed()})}
$('#triplist').addEventListener('click',e=>{const s=e.target.dataset;if(s.trip){resetFilters();tripFilter=s.trip;shown=500;go('tx',true)}if(s.tedit)tripForm(D.trips.find(x=>x.id===s.tedit))});
$('#add-trip').onclick=()=>tripForm(null);

/* ================= réglages ================= */
async function renderSet(){const n=daysSince(D.meta.lastExport);$('#s-exp').textContent=n===Infinity?'Pas encore exporté. Exporte régulièrement : le fichier Excel est ta sauvegarde.':`Dernier export il y a ${n} jour${n>1?'s':''}.`;
  $('#s-pin-t').textContent=KEY?'Un code protège l\'app : les données sont chiffrées sur cet appareil.':'Aucun code. Ajoute-en un pour chiffrer les données sur cet appareil.';$('#s-nopin').classList.toggle('hide',!KEY);
  renderCats();
  $('#s-wal').value=D.meta.walletStart;$('#s-self').value=D.meta.selfNames||'';
  try{const p=navigator.storage&&navigator.storage.persisted?await navigator.storage.persisted():false;$('#s-persist').textContent=p?'Stockage protégé : l\'appareil ne l\'effacera pas automatiquement.':'Stockage standard. Ajoute l\'app à l\'écran d\'accueil pour mieux la protéger, et exporte régulièrement.'}catch(e){}}
$('#s-export').onclick=async()=>{if(await exportXlsx())$('#s-st').textContent='Fichier exporté.';renderSet()};
$('#b-export').onclick=()=>{if(D)exportXlsx()};
$('#b-set').onclick=()=>{if(D)go('set')};
$('#s-file').onchange=async e=>{const f=e.target.files[0];if(!f)return;try{const N=await readWorkbookFile(f);confirmBox(`Remplacer les données de cet appareil par ce fichier (${N.tx.length} mouvements) ?`,async()=>{N.meta.lastExport=D.meta.lastExport;D=N;await persist();$('#s-st').textContent='Fichier restauré.';go('home')})}catch(err){$('#s-st').textContent='Fichier non reconnu : '+err.message}e.target.value=''};
$('#f-pin').onsubmit=async e=>{e.preventDefault();const p=$('#s-pin').value;if(p.length<4)return toast('Au moins 4 caractères');SALT=crypto.getRandomValues(new Uint8Array(16));KEY=await deriveKey(p,SALT);$('#s-pin').value='';await persist();toast('Code enregistré. Ne l\'oublie pas : sans lui, seul ton export Excel permet de récupérer les données.');renderSet()};
$('#s-nopin').onclick=()=>confirmBox('Retirer le code ? Les données ne seront plus chiffrées.',async()=>{KEY=null;SALT=null;await persist();renderSet()});
$('#f-wal').onsubmit=e=>{e.preventDefault();D.meta.walletStart=$('#s-wal').value||D.meta.walletStart;D.meta.selfNames=$('#s-self').value;changed();toast('Enregistré')};
$('#f-wipe').onsubmit=async e=>{e.preventDefault();if($('#s-wipe').value.trim().toUpperCase()!=='EFFACER')return toast('Tape EFFACER pour confirmer');await kvDel('data');D=null;KEY=null;location.reload()};

function renderCats(){const cnt={};D.tx.forEach(t=>cnt[t.c]=(cnt[t.c]||0)+1);
  $('#catlist').innerHTML=allCats().map(c=>`<div class="catrow"><span>${esc(c)} <small class="sub">${cnt[c]||0}</small></span>${F.PROTECTED.includes(c)?'<small class="sub">fixe</small>':`<span><button class="linkbtn" data-cren="${esc(c)}">Renommer</button> <button class="linkbtn" data-cdelc="${esc(c)}">Supprimer</button></span>`}</div>`).join('')}
$('#f-cat').onsubmit=e=>{e.preventDefault();const n=addCategory($('#s-cat').value);if(n){$('#s-cat').value='';renderCats();toast('Catégorie « '+n+' » ajoutée')}};
$('#catlist').addEventListener('click',e=>{const s=e.target.dataset;
  if(s.cdelc){const c=s.cdelc,n=D.tx.filter(t=>t.c===c).length;confirmBox(`Supprimer « ${c} » ?${n?` Ses ${n} mouvements reviendront dans « À trier ».`:''}`,()=>{
    D.tx.forEach(t=>{if(t.c===c){t.c='À classer';t.v=false}});D.cats=D.cats.filter(x=>x!==c);
    for(const k in D.aliases)if(D.aliases[k][1]===c)delete D.aliases[k];changed();toast(`« ${c} » supprimée`)})}
  if(s.cren){const old=s.cren,nn=String(prompt('Nouveau nom pour « '+old+' »',old)||'').trim().slice(0,40);if(!nn||nn===old)return;
    D.tx.forEach(t=>{if(t.c===old)t.c=nn});D.cats=D.cats.map(x=>x===old?nn:x).filter((x,i,a)=>a.indexOf(x)===i);
    for(const k in D.aliases)if(D.aliases[k][1]===old)D.aliases[k][1]=nn;D.rec.forEach(r=>{if(r.category===old)r.category=nn});changed()}});

/* ================= accueil, verrou ================= */
async function startWith(N){D=N;await persist();go('home')}
$('#w-new').onclick=()=>startWith(F.empty());
$('#w-file').onchange=async e=>{const f=e.target.files[0];if(!f)return;const st=$('#w-st');try{
  if(/\.xlsx$/i.test(f.name)){const N=await readWorkbookFile(f);st.textContent=`${N.tx.length} mouvements trouvés.`;await startWith(N)}
  else{D=F.empty();await importBank(f,st);await persist();go('sort')}}catch(err){st.textContent='Fichier non reconnu : '+err.message}};
$('#f-lock').onsubmit=async e=>{e.preventDefault();const st=$('#lock-st');st.textContent='Ouverture…';const rec=await kvGet('data');
  try{const k=await deriveKey($('#pin').value,rec.salt);const pt=await crypto.subtle.decrypt({name:'AES-GCM',iv:rec.iv},k,rec.ct);KEY=k;SALT=rec.salt;D=upgrade(JSON.parse(dec.decode(pt)));$('#pin').value='';go('home')}
  catch(err){st.textContent='Code incorrect.'}};
function upgrade(x){const e=F.empty();for(const k in e)if(x[k]===undefined)x[k]=e[k];x.meta={...e.meta,...x.meta};for(const t of x.tx)if(!x.cats.includes(t.c))x.cats.push(t.c);return x}

/* ================= shell ================= */
function toast(m){const t=document.createElement('div');t.className='toast';t.textContent=m;document.body.appendChild(t);setTimeout(()=>t.remove(),3500)}
function confirmBox(msg,ok){sheet(`<h3>${esc(msg)}</h3><div class="btns"><button class="btn" id="cf-ok">Confirmer</button><button class="btn ghost" data-close>Annuler</button></div>`);$('#cf-ok').onclick=()=>{closeSheet();ok()}}
function sheet(h){$('#sheet-in').innerHTML=h;$('#sheet').classList.add('show')}
function closeSheet(){$('#sheet').classList.remove('show')}
$('#sheet').onclick=e=>{if(e.target.id==='sheet'||e.target.hasAttribute('data-close'))closeSheet()};
function go(v,keepFilters){if(v==='tx'&&!keepFilters&&view!=='tx'){}if(v!=='tx')tripFilter='';view=v;$$('.view').forEach(s=>s.classList.add('hide'));$('#v-'+v).classList.remove('hide');
  const app=!['lock','welcome'].includes(v);$('#tabs').classList.toggle('hide',!app);$$('#tabs button').forEach(b=>b.classList.toggle('on',b.dataset.v===v));render();scrollTo(0,0)}
function badge(){const n=D?todo().length+D.check.filter(c=>c[5]!=='fait').length:0;$('#badge').textContent=n>99?'99+':n;$('#badge').classList.toggle('hide',!n)}
function render(){topbar();if(!D)return;badge();const f={home:renderHome,tx:()=>{fillFilters();renderTx()},sort:renderSort,debts:renderDebts,fixed:renderFixed,trips:renderTrips,set:renderSet}[view];if(f)f()}
$('#tabs').onclick=e=>{const b=e.target.closest('button');if(b)go(b.dataset.v)};
$('#period').onclick=e=>{const b=e.target.closest('button');if(b){period=+b.dataset.p;renderHome()}};
$('#cats').onclick=e=>{const b=e.target.closest('[data-cat]');if(b){resetFilters();$('#fcat').value=b.dataset.cat;go('tx')}};
$('#tops').onclick=e=>{const b=e.target.closest('[data-name]');if(b){resetFilters();$('#q').value=b.dataset.name;go('tx')}};
$('#wallet').onclick=e=>{if(e.target.dataset.cash)addCash();if(e.target.dataset.adjust)adjustCash()};
['#q','#fcat','#fmon','#facc'].forEach(s=>$(s).addEventListener('input',()=>{shown=80;renderTx()}));
$('#more').onclick=()=>{shown+=150;renderTx()};
$('#txlist').onclick=e=>{const b=e.target.closest('[data-id]');if(b)openTx(b.dataset.id)};
$('#add-tx').onclick=()=>addTx();$('#add-cash').onclick=addCash;

(async()=>{
  if('serviceWorker' in navigator&&location.protocol==='https:')navigator.serviceWorker.register('sw.js').catch(()=>{});
  try{if(navigator.storage&&navigator.storage.persist)await navigator.storage.persist()}catch(e){}
  let rec=null;try{rec=await kvGet('data')}catch(e){toast('Stockage indisponible dans ce navigateur')}
  if(!rec){go('welcome');return}
  if(rec.enc){go('lock');setTimeout(()=>$('#pin').focus(),300);return}
  D=upgrade(JSON.parse(rec.json));go('home');
})();
})();
