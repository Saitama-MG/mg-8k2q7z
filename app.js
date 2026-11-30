/* Mes finances — interface. Les données restent dans l'appareil (IndexedDB). */
(function(){
const F=FIN, $=s=>document.querySelector(s), $$=s=>[...document.querySelectorAll(s)];
const esc=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const fmt=n=>(n<0?'−':'')+Math.abs(n).toLocaleString('fr-BE',{minimumFractionDigits:2,maximumFractionDigits:2})+' €';
const fmt0=n=>(n<0?'−':'')+Math.round(Math.abs(n)).toLocaleString('fr-BE')+' €';
const MOIS=['janv.','févr.','mars','avr.','mai','juin','juil.','août','sept.','oct.','nov.','déc.'];
const mlab=m=>MOIS[+m.slice(5,7)-1]+' '+m.slice(2,4);
const dlab=d=>+d.slice(8)+' '+MOIS[+d.slice(5,7)-1];
const today=()=>{const d=new Date();return new Date(d-d.getTimezoneOffset()*6e4).toISOString().slice(0,10)}, nowM=()=>today().slice(0,7);
const SCOPES={moi:'Moi',commun:'Commun',tout:'Tout'};
let D=null, KEY=null, SALT=null, view='home', shown=80, shownS=30, dfilter='open';
let scope=(()=>{try{return localStorage.getItem('fin-scope')||'moi'}catch(e){return 'moi'}})();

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

/* ================= export / import ================= */
const daysSince=d=>d?Math.floor((Date.now()-new Date(d).getTime())/864e5):Infinity;
function topbar(){const n=daysSince(D&&D.meta.lastExport);
  $('#top-t').textContent=!D?'Mes finances':n===Infinity?'Jamais exporté : pense à sauvegarder':n===0?'Exporté aujourd\'hui':`Dernier export il y a ${n} j`;
  $('#top').classList.toggle('warn',!!D&&D.tx.length>0&&n>7)}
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
const ACCN={B:'Mon compte BNP',R:'Revolut',J:'Compte commun'};
let lastDups=[];
async function pdfLines(f){const lib=window.pdfjsLib;if(!lib)throw new Error('lecteur PDF indisponible');lib.GlobalWorkerOptions.workerSrc='pdf.worker.min.js';
  const doc=await lib.getDocument({data:new Uint8Array(await f.arrayBuffer()),isEvalSupported:false,disableFontFace:true}).promise;const pages=[];
  for(let p=1;p<=doc.numPages;p++){const pg=await doc.getPage(p),tc=await pg.getTextContent();const items=tc.items.filter(i=>i.str.trim()).map(i=>({x:Math.round(i.transform[4]),y:Math.round(i.transform[5]),s:i.str}));
    items.sort((a,b)=>b.y-a.y||a.x-b.x);const L=[];for(const it of items){const l=L.find(l=>Math.abs(l.y-it.y)<=2);if(l)l.it.push(it);else L.push({y:it.y,it:[it]})}L.forEach(l=>l.it.sort((a,b)=>a.x-b.x));pages.push(L)}
  return pages}
async function importBank(f,acc,st){
  let rows,check=null;
  if(/\.pdf$/i.test(f.name)||f.type==='application/pdf'){st.textContent='Lecture du PDF…';const r=F.parsePdf(D,await pdfLines(f),acc);
    if(r.wrong){st.textContent=`Ce PDF ressemble à un relevé ${r.wrong==='R'?'Revolut':'BNP'} : vérifie que tu as choisi le bon bouton.`;return}rows=r.rows;check=r.check}
  else{const text=await f.text(),kind=F.detect(text);
    if((acc==='R')!==(kind==='R')){st.textContent=`Ce fichier ressemble à un relevé ${kind==='R'?'Revolut':'BNP'} : vérifie que tu as choisi le bon bouton.`;return}
    rows=acc==='R'?F.parseRevolut(D,text):F.parseBNP(D,text,acc)}
  if(!rows.length){st.textContent='Aucune opération trouvée dans ce fichier.';return}
  const {add,dups}=F.merge(D,rows);lastDups=dups;await persist();
  const fxNo=add.filter(t=>t.fx&&!t.trip).length;
  st.innerHTML=`<b>${esc(ACCN[acc])}</b> : ${rows.length} opérations lues, <b>${add.length} nouvelles</b>${dups.length?`, ${dups.length} déjà connues ignorées`:''}.`+
    (check?(check.ok?'<br>✓ Relevé complet : les soldes de début et de fin correspondent.':`<br>⚠️ Les soldes ne correspondent pas (attendu ${fmt(check.expected)}, lu ${fmt(check.got)}) : vérifie le relevé.`):'')+
    (fxNo?`<br>✈ ${fxNo} paiement${fxNo>1?'s':''} en devise étrangère sans voyage : pense à les rattacher.`:'')+
    (dups.length?`<details class="dups"><summary>Voir les ${dups.length} ignorés comme doublons</summary>${dups.map((t,i)=>`<div class="kv"><span>${esc(t.d)} · ${esc(t.n)}</span><span class="num">${fmt(t.a)} <button class="linkbtn" data-forceadd="${i}">Ajouter quand même</button></span></div>`).join('')}</details>`:'');
  render()}
$('#imp-st').addEventListener('click',e=>{const i=e.target.dataset.forceadd;if(i===undefined)return;const r=lastDups[+i];if(!r||r._added)return;
  const t={...r,id:F.uid('T'),ref:''};D.tx.push(t);r._added=true;e.target.replaceWith(document.createTextNode('ajouté ✓'));changed()});

/* ================= helpers ================= */
const scoped=sc=>D.tx.filter(t=>F.inScope(t,sc||scope,D));
const sorted=L=>[...L].sort((a,b)=>b.d.localeCompare(a.d)||a.a-b.a);
const allCats=()=>[...new Set([...(D.cats||F.CATS),...F.PROTECTED,...D.tx.map(t=>t.c)])];
const NEWC='__new__';
const catOpts=sel=>allCats().map(c=>`<option ${c===sel?'selected':''}>${esc(c)}</option>`).join('')+`<option value="${NEWC}">+ Nouvelle catégorie…</option>`;
const tripOpts=sel=>'<option value="">—</option>'+D.trips.map(t=>`<option value="${esc(t.id)}" ${t.id===sel?'selected':''}>${esc(t.name)}</option>`).join('');
const tripName=id=>(D.trips.find(t=>t.id===id)||{}).name||id;
function addCategory(name){name=String(name||'').trim().slice(0,40);if(!name)return '';if(!D.cats.includes(name))D.cats.push(name);persist();return name}
document.addEventListener('change',e=>{const s=e.target;if(s.tagName!=='SELECT'||s.value!==NEWC)return;
  const n=addCategory(prompt('Nom de la nouvelle catégorie'));if(!n){s.selectedIndex=0;return}
  const o=document.createElement('option');o.textContent=n;s.insertBefore(o,s.lastElementChild);s.value=n},true);
const recAcc=r=>/commun/i.test(r.account)?'commun':'moi';
function matchRec(r,m){const amt=F.amountAt(r,m);if(!amt)return null;const w=(r.name.split(/[\s(]/).find(x=>x.length>=4)||'').toLowerCase();
  const C=D.tx.filter(t=>t.d.startsWith(m)&&t.a<0&&(recAcc(r)==='commun'?t.acc==='J':t.acc!=='J'));
  let L=w?C.filter(t=>t.n.toLowerCase().includes(w)):[];if(!L.length){const one=C.find(t=>t.c===r.category&&Math.abs(-t.a-amt)<=Math.max(2,amt*.15));L=one?[one]:[]}
  if(!L.length)return null;const sum=F.r2(L.reduce((s,t)=>s-t.a,0));return{a:-sum,d:L.map(t=>t.d).sort().pop(),sum,amt}}
const activeRec=r=>(!r.end||r.end>=nowM())&&r.history[0].from<=nowM();

/* ================= graphiques ================= */
const charts=new Map();const ro=new ResizeObserver(es=>es.forEach(e=>drawChart(e.target)));
function chartSVG(id,data,opt){return `<div class="fig small"><svg data-chart="${id}" role="img"></svg></div>`}
function registerChart(id,data,opt){const s=document.querySelector(`[data-chart="${id}"]`);if(!s)return;charts.set(s,{data,opt});ro.observe(s);drawChart(s)}
function drawChart(s){const c=charts.get(s);if(!c)return;const {data,opt}=c,W=s.clientWidth,H=s.clientHeight;if(!W||!data.length)return;
  const vals=data.map(x=>x[1]);const mx=Math.max(1,...vals,opt.budget||0)*1.05,mn=Math.min(0,...vals),pb=22,pt=16,span=mx-mn,Y=v=>pt+(H-pt-pb)*(mx-v)/span;
  const nice=Math.pow(10,Math.floor(Math.log10(Math.max(1,mx)))),step=mx/nice>5?nice*2:mx/nice>2?nice:nice/2;
  let g='';for(let v=step;v<mx;v+=step)g+=`<line x1="0" x2="${W}" y1="${Y(v)}" y2="${Y(v)}" class="grid"/><text x="${W}" y="${Y(v)-3}" text-anchor="end" class="ax">${esc(fmt0(v))}</text>`;
  const bw=W/data.length,gap=Math.min(6,bw*.25),every=Math.ceil(data.length/(W<520?6:12));
  if(opt.type==='line'){const P=data.map((d,i)=>[i*bw+bw/2,Y(d[1])]);g+=`<path d="M${P.map(p=>p.join(',')).join('L')}" class="ln"/>`+P.map(p=>`<circle cx="${p[0]}" cy="${p[1]}" r="4" class="dot"/>`).join('')}
  else g+=data.map(([k,v],i)=>{const x=i*bw+gap/2,w=Math.max(2,bw-gap),y0=Y(0),y=Y(Math.max(0,v)),h=Math.max(0,y0-y),r=Math.min(4,w/2,h);const over=opt.budget&&v>opt.budget;
    return `<path d="M${x},${y0}V${y+r}Q${x},${y} ${x+r},${y}H${x+w-r}Q${x+w},${y} ${x+w},${y+r}V${y0}Z" class="${over?'bar over':'bar'}"/>`}).join('');
  g+=data.map(([k],i)=>{if(i%every)return '';const x=i*bw+bw/2,lab=opt.label(k),hw=lab.length*3.2;const anc=x-hw<0?'start':x+hw>W?'end':'middle';return `<text x="${anc==='start'?1:anc==='end'?W-1:x}" y="${H-6}" text-anchor="${anc}" class="ax">${esc(lab)}</text>`}).join('');
  if(opt.budget)g+=`<line x1="0" x2="${W}" y1="${Y(opt.budget)}" y2="${Y(opt.budget)}" class="budget"/><text x="2" y="${Y(opt.budget)-4}" class="ax b">budget ${esc(fmt0(opt.budget))}</text>`;
  g+=data.map(([k,v],i)=>`<rect x="${i*bw}" y="0" width="${bw}" height="${H}" fill="transparent" data-tip="${esc(opt.label(k,true)+' : '+fmt(v))}"/>`).join('');
  s.innerHTML=g}
document.addEventListener('pointermove',e=>{const t=$('#tip'),k=e.target.dataset&&e.target.dataset.tip;if(!k){t.style.display='none';return}t.textContent=k;t.style.display='block';t.style.left=Math.min(innerWidth-170,Math.max(6,e.clientX-70))+'px';t.style.top=(e.clientY-44)+'px'});
document.addEventListener('scroll',()=>$('#tip').style.display='none',{passive:true});

const PER={l1:'Ce mois',l3:'3 derniers mois',l6:'6 derniers mois',l12:'12 derniers mois',ty:'Cette année',py:'L\'année dernière',all:'Depuis le début',range:'Dates libres'};
const GRP={month:'Par mois',week:'Par semaine',cat:'Par catégorie',name:'Par commerçant / personne',acc:'Par compte',trip:'Par voyage'};
const MEAS={spend:'Dépenses',income:'Entrées',net:'Solde (entrées − dépenses)'};
const TYP={bar:'Barres',line:'Courbe',rank:'Classement'};
function range(cfg){const t=today(),y=+t.slice(0,4);
  if(cfg.per==='range')return[cfg.from||'2000-01-01',cfg.to||t];
  if(cfg.per==='ty')return[y+'-01-01',y+'-12-31'];if(cfg.per==='py')return[(y-1)+'-01-01',(y-1)+'-12-31'];
  if(cfg.per==='all')return[D.tx.reduce((m,x)=>x.d<m?x.d:m,t),t];
  const n=+cfg.per.slice(1);return[F.addM(nowM(),-(n-1))+'-01',t]}
const monday=d=>{const x=new Date(d+'T12:00:00');x.setDate(x.getDate()-((x.getDay()+6)%7));return x.toISOString().slice(0,10)};
function computeChart(cfg,shift){let [a,b]=range(cfg);
  if(shift){const days=Math.round((new Date(b)-new Date(a))/864e5)+1;const A=new Date(a+'T12:00:00');A.setDate(A.getDate()-days);const B=new Date(a+'T12:00:00');B.setDate(B.getDate()-1);a=A.toISOString().slice(0,10);b=B.toISOString().slice(0,10)}
  const sc=cfg.scope&&cfg.scope!=='global'?cfg.scope:scope,q=(cfg.q||'').trim().toLowerCase();
  const L=D.tx.filter(t=>t.d>=a&&t.d<=b&&F.inScope(t,sc,D)&&(!cfg.cats||!cfg.cats.length||cfg.cats.includes(t.c))&&(!q||(t.n+' '+t.note).toLowerCase().includes(q))&&(cfg.trip?t.trip===cfg.trip:cfg.group==='trip'?!!t.trip:(cfg.withTrips||F.isDaily(t)))&&
    (cfg.measure==='income'?F.isIncome(t):cfg.measure==='net'?!F.TRANSFER.has(t.c):F.isSpend(D,t)));
  const val=t=>cfg.measure==='spend'?-t.a:t.a,total=L.reduce((s,t)=>s+val(t),0);let data=[];
  if(cfg.group==='month'||cfg.group==='week'){const keys=[];if(cfg.group==='month'){let m=a.slice(0,7);while(m<=b.slice(0,7)){keys.push(m);m=F.addM(m,1)}}else{let d=monday(a);while(d<=b){keys.push(d);const x=new Date(d+'T12:00:00');x.setDate(x.getDate()+7);d=x.toISOString().slice(0,10)}}
    const M=Object.fromEntries(keys.map(k=>[k,0]));L.forEach(t=>{const k=cfg.group==='month'?t.d.slice(0,7):monday(t.d);if(k in M)M[k]+=val(t)});data=keys.map(k=>[k,F.r2(M[k])]).filter(x=>x[0]<=today())}
  else{const M={};L.forEach(t=>{const k=cfg.group==='cat'?t.c:cfg.group==='acc'?(F.ACC[t.acc]||t.acc):cfg.group==='trip'?tripName(t.trip):t.n;M[k]=(M[k]||0)+val(t)});data=Object.entries(M).sort((x,y)=>y[1]-x[1]).map(([k,v])=>[k,F.r2(v)]);
    if(data.length>12){const rest=data.slice(11).reduce((s,x)=>s+x[1],0);data=[...data.slice(0,11),['Autres',F.r2(rest)]]}}
  return{a,b,L,total,data,sc}}
function chartCard(g,i){const r=computeChart(g),time=g.group==='month'||g.group==='week';
  const prev=g.compare?computeChart(g,true).total:null,units=time?r.data.length:0,avg=units?r.total/units:0;
  const over=g.budget&&time?r.data.filter(x=>x[1]>g.budget).length:0;
  const sub=[`${dlab(r.a)} ${r.a.slice(0,4)} → ${dlab(r.b)} ${r.b.slice(0,4)}`,SCOPES[r.sc],g.cats&&g.cats.length?g.cats.join(', '):'',g.q?'« '+g.q+' »':'',g.trip?'✈ '+tripName(g.trip):g.group==='trip'?'voyages seulement':g.withTrips?'voyages inclus':'hors voyages'].filter(Boolean).join(' · ');
  const stats=[`<b>${fmt0(r.total)}</b> au total`,time?`moyenne ${fmt0(avg)} / ${g.group==='month'?'mois':'semaine'}`:'',prev!==null?(prev?`${r.total>=prev?'+':''}${Math.round((r.total-prev)/Math.abs(prev)*100)} % vs période précédente (${fmt0(prev)})`:'période précédente : 0 €'):'',g.budget&&time?`budget ${fmt0(g.budget)} dépassé ${over} fois`:''].filter(Boolean).join(' · ');
  let body;if(!r.data.length||!r.L.length)body='<p class="sub">Aucun mouvement pour ces réglages.</p>';
  else if(g.type==='rank'||!time){const mx=Math.max(...r.data.map(x=>Math.abs(x[1])),1);body=`<div class="rows">${r.data.map(([k,v])=>`<div class="row"><span>${esc(k)}</span><span class="track"><i style="width:${(Math.abs(v)/mx*100).toFixed(1)}%"></i></span><span class="num">${fmt0(v)}</span></div>`).join('')}</div>`}
  else body=chartSVG(g.id);
  return `<div class="card chart" data-cid="${esc(g.id)}"><div class="top"><div><h3>${esc(g.title)}</h3><div class="sub">${esc(sub)}</div></div></div><div class="stats">${stats}</div>${body}
   <div class="btns"><button class="linkbtn" data-ced="${esc(g.id)}">Modifier</button><button class="linkbtn" data-cdup="${esc(g.id)}">Dupliquer</button>${i?`<button class="linkbtn" data-cup="${esc(g.id)}">Monter</button>`:''}<button class="linkbtn" data-cdel="${esc(g.id)}">Supprimer</button></div></div>`}
function chartLabel(g){return(k,long)=>g.group==='month'?(long?mlab(k):(MOIS[+k.slice(5)-1]+(k.slice(5)==='01'?' '+k.slice(2,4):''))):g.group==='week'?(long?'Semaine du '+dlab(k):dlab(k)):k}
function renderAna(){const L=D.charts;$('#charts').innerHTML=L.length?L.map(chartCard).join(''):'<p class="sub" style="margin-top:16px">Aucun graphique. Crée le tien ou pars d\'un modèle.</p>';
  for(const g of L)if((g.group==='month'||g.group==='week')&&g.type!=='rank'){const r=computeChart(g);registerChart(g.id,r.data,{type:g.type,budget:g.group==='month'||g.group==='week'?+g.budget||0:0,label:chartLabel(g)})}}
const TEMPLATES=[
 {title:'Dépenses par mois',measure:'spend',per:'l12',group:'month',type:'bar',compare:true},
 {title:'Par catégorie (3 mois)',measure:'spend',per:'l3',group:'cat',type:'rank'},
 {title:'Repas au travail (3 mois)',measure:'spend',cats:['Repas au travail'],per:'l3',group:'week',type:'bar',budget:30},
 {title:'Restos (12 mois)',measure:'spend',cats:['Restaurants & livraison'],per:'l12',group:'month',type:'line',compare:true},
 {title:'Mes commerçants préférés (cette année)',measure:'spend',per:'ty',group:'name',type:'rank'},
 {title:'Courses du couple (6 mois)',measure:'spend',scope:'commun',cats:['Courses'],per:'l6',group:'month',type:'bar'},
 {title:'Coût de mes voyages',measure:'spend',scope:'tout',per:'all',group:'trip',type:'rank'},
 {title:'Entrées par mois',measure:'income',per:'l12',group:'month',type:'bar'},
 {title:'Solde du mois (12 mois)',measure:'net',per:'l12',group:'month',type:'bar'}];
function chartForm(g){const n=!g;g=g||{title:'',measure:'spend',cats:[],q:'',scope:'global',trip:'',per:'l3',group:'month',type:'bar',budget:'',compare:false};
  sheet(`<h3>${n?'Nouveau graphique':'Modifier le graphique'}</h3><form class="f" id="fg">
  <label>Titre<input name="title" required value="${esc(g.title)}" placeholder="ex. Repas au travail"></label>
  <div class="two"><label>Quoi<select name="measure">${Object.entries(MEAS).map(([k,v])=>`<option value="${k}" ${k===g.measure?'selected':''}>${v}</option>`).join('')}</select></label>
  <label>Comptes<select name="scope"><option value="global">Comme en haut de l'app</option>${Object.entries(SCOPES).map(([k,v])=>`<option value="${k}" ${k===g.scope?'selected':''}>${v}</option>`).join('')}</select></label></div>
  <label>Catégories (aucune cochée = toutes)</label><div class="checks">${allCats().filter(c=>c!=='Transfert interne').map(c=>`<label class="chk"><input type="checkbox" name="cats" value="${esc(c)}" ${(g.cats||[]).includes(c)?'checked':''}> ${esc(c)}</label>`).join('')}</div>
  <label>Nom contient (optionnel)<input name="q" value="${esc(g.q||'')}" placeholder="ex. Afilal, Karima"></label>
  <label>Voyage (optionnel)<select name="trip">${tripOpts(g.trip)}</select></label>
  <div class="two"><label>Période<select name="per" id="g-per">${Object.entries(PER).map(([k,v])=>`<option value="${k}" ${k===g.per?'selected':''}>${v}</option>`).join('')}</select></label>
  <label>Regrouper<select name="group">${Object.entries(GRP).map(([k,v])=>`<option value="${k}" ${k===g.group?'selected':''}>${v}</option>`).join('')}</select></label></div>
  <div class="two ${g.per==='range'?'':'hide'}" id="g-range"><label>Du<input type="date" name="from" value="${esc(g.from||'')}"></label><label>Au<input type="date" name="to" value="${esc(g.to||'')}"></label></div>
  <div class="two"><label>Forme<select name="type">${Object.entries(TYP).map(([k,v])=>`<option value="${k}" ${k===g.type?'selected':''}>${v}</option>`).join('')}</select></label>
  <label>Budget € (par mois ou semaine)<input name="budget" inputmode="decimal" value="${esc(g.budget||'')}" placeholder="optionnel"></label></div>
  <label class="chk"><input type="checkbox" name="compare" ${g.compare?'checked':''}> Comparer avec la période précédente</label>
  <label class="chk"><input type="checkbox" name="withTrips" ${g.withTrips?'checked':''}> Inclure les dépenses de voyage (sinon : seulement le quotidien)</label>
  <div class="btns"><button class="btn">Enregistrer</button><button type="button" class="btn ghost" data-close>Annuler</button></div></form>`);
  $('#g-per').onchange=e=>$('#g-range').classList.toggle('hide',e.target.value!=='range');
  $('#fg').onsubmit=e=>{e.preventDefault();const G=new FormData(e.target);
    const cfg={title:G.get('title').trim(),measure:G.get('measure'),scope:G.get('scope'),cats:G.getAll('cats'),q:G.get('q').trim(),trip:G.get('trip'),per:G.get('per'),from:G.get('from')||'',to:G.get('to')||'',group:G.get('group'),type:G.get('type'),budget:F.num(G.get('budget'))||'',compare:!!G.get('compare'),withTrips:!!G.get('withTrips')};
    if(n)D.charts.unshift({id:F.uid('G'),...cfg});else Object.assign(g,cfg);closeSheet();changed()}}
$('#add-chart').onclick=()=>chartForm(null);
$('#tpl-chart').onclick=()=>{sheet(`<h3>Modèles</h3><p class="sub">Touche un modèle pour l'ajouter. Tu pourras le modifier ensuite.</p><div class="menu">${TEMPLATES.map((t,i)=>`<button data-tpl="${i}"><b>${esc(t.title)}</b><span class="sub">${esc(MEAS[t.measure])} · ${esc(PER[t.per])} · ${esc(GRP[t.group])}</span></button>`).join('')}</div><div class="btns"><button class="btn ghost" data-close>Fermer</button></div>`);
  $('#sheet-in').onclick=e=>{const b=e.target.closest('[data-tpl]');if(!b)return;D.charts.unshift({id:F.uid('G'),scope:'global',cats:[],q:'',trip:'',budget:'',compare:false,...JSON.parse(JSON.stringify(TEMPLATES[+b.dataset.tpl]))});$('#sheet-in').onclick=null;closeSheet();changed();toast('Graphique ajouté')}};
$('#charts').addEventListener('click',e=>{const s=e.target.dataset,id=s.ced||s.cdup||s.cup||s.cdel;if(!id)return;const i=D.charts.findIndex(g=>g.id===id),g=D.charts[i];
  if(s.ced)chartForm(g);if(s.cdup){D.charts.splice(i+1,0,{...JSON.parse(JSON.stringify(g)),id:F.uid('G'),title:g.title+' (copie)'});changed()}
  if(s.cup&&i>0){D.charts.splice(i-1,0,D.charts.splice(i,1)[0]);changed()}
  if(s.cdel)confirmBox(`Supprimer « ${g.title} » ?`,()=>{D.charts.splice(i,1);changed()})});

/* ================= État ================= */
function renderState(){
  const cm=nowM(),rows=scoped(),month=rows.filter(t=>t.d.startsWith(cm));
  const spent=month.filter(t=>F.isSpend(D,t)&&F.isDaily(t)).reduce((s,t)=>s-t.a,0),trav=month.filter(t=>F.isSpend(D,t)&&t.trip).reduce((s,t)=>s-t.a,0),inc=month.filter(F.isIncome).reduce((s,t)=>s+t.a,0);
  const prevMs=[1,2,3,4,5,6].map(k=>F.addM(cm,-k)),first=D.tx.reduce((m,t)=>t.d<m?t.d:m,today()).slice(0,7),used=prevMs.filter(m=>m>=first);
  const avg=used.length?used.reduce((s,m)=>s+rows.filter(t=>t.d.startsWith(m)&&F.isSpend(D,t)&&F.isDaily(t)).reduce((x,t)=>x-t.a,0),0)/used.length:0;
  const dim=new Date(+cm.slice(0,4),+cm.slice(5,7),0).getDate(),frac=(+today().slice(8))/dim;
  const diff=avg?Math.round((spent-avg)/avg*100):0;
  let h=`<div class="hero"><div class="sub">${esc(SCOPES[scope])} · ${mlab(cm)}</div><div class="big">${fmt0(spent)}</div><div>dépenses quotidiennes ce mois${avg?` · moyenne ${fmt0(avg)} / mois`:''}</div>
    ${avg?`<div class="meter2"><i style="width:${Math.min(100,spent/avg*100).toFixed(0)}%" class="${spent>avg?'over':''}"></i><b style="left:${(frac*100).toFixed(0)}%"></b></div><div class="sub">Le trait marque où on en est dans le mois (${Math.round(frac*100)} %). ${spent<=avg*frac?'Tu es en dessous de ton rythme habituel.':'Tu dépenses plus vite que d\'habitude.'}</div>`:''}
    ${trav?`<div class="sub">+ ${fmt0(trav)} de voyage ce mois, comptés à part</div>`:''}${inc?`<div class="sub">Entrées ce mois : ${fmt0(inc)}</div>`:''}</div>`;
  // à faire
  const todo=D.tx.filter(t=>!t.v||t.c==='À classer').length,notes=D.check.filter(c=>c[5]!=='fait').length,ex=daysSince(D.meta.lastExport);
  const recs=D.rec.filter(activeRec).filter(r=>scope==='tout'||recAcc(r)===scope);
  const alerts=[];recs.forEach(r=>{const t=matchRec(r,cm);if(t&&t.sum>t.amt*1.1+1)alerts.push(`<b>${esc(r.name)}</b> : ${fmt(t.sum)} ce mois au lieu de ${fmt(t.amt)}`)});
  const todoL=[todo?`<button class="todo" data-go="sort"><b>${todo}</b> mouvements à trier</button>`:'',notes?`<button class="todo" data-go="sort"><b>${notes}</b> note${notes>1?'s':''} à vérifier</button>`:'',ex>7?`<button class="todo" data-go="set">${ex===Infinity?'Jamais exporté':'Pas d\'export depuis '+ex+' jours'}</button>`:'',...alerts.map(a=>`<div class="todo">Montant changé : ${a}</div>`)].filter(Boolean);
  h+=`<h2>À faire</h2>${todoL.length?`<div class="todos">${todoL.join('')}</div>`:'<p class="sub">Rien, tout est à jour 👌</p>'}`;
  // charges fixes
  if(recs.length){h+=`<h2>Charges fixes de ${MOIS[+cm.slice(5)-1]}</h2><div class="card"><div class="list nob">${recs.map(r=>{const t=matchRec(r,cm);return `<div class="it static"><span>${t?'✓':'○'} ${esc(r.name)}</span><span class="num">${fmt(t?-t.a:F.amountAt(r,cm))}</span><small>${t?'vu le '+esc(dlab(t.d)):'pas encore vu'+(r.day?' · '+esc(r.day):'')}</small></div>`}).join('')}</div></div>`}
  // versements
  const vers=month.filter(t=>t.c==='Versement commun');
  if(vers.length){if(scope==='moi')h+=`<p class="sub">Versé au compte commun ce mois : <b>${fmt0(-vers.reduce((s,t)=>s+t.a,0))}</b> (pas compté comme dépense).</p>`;
    else{const by={};vers.forEach(t=>{by[t.n]=(by[t.n]||0)+t.a});h+=`<h2>Versements du commun</h2><div class="card">${Object.entries(by).map(([n,v])=>`<div class="kv"><span>${esc(n)}</span><b class="num">${fmt0(v)}</b></div>`).join('')}<div class="sub">Ces mouvements ne comptent pas comme dépenses.</div></div>`}}
  const lo=month.filter(t=>t.c==='Prêt / Remboursement');if(lo.length){const o=-lo.filter(t=>t.a<0).reduce((s,t)=>s+t.a,0),i=lo.filter(t=>t.a>0).reduce((s,t)=>s+t.a,0);h+=`<p class="sub">Prêts et remboursements ce mois : ${o?fmt0(o)+' sortis':''}${o&&i?' · ':''}${i?fmt0(i)+' reçus':''} (ni dépense, ni revenu).</p>`}
  // dettes
  const op=D.debts.filter(d=>d.status==='open'),rest=d=>d.amount-F.paid(D,d);
  const owe=op.filter(d=>d.direction==='je_dois').reduce((s,d)=>s+rest(d),0),owed=op.filter(d=>d.direction==='on_me_doit').reduce((s,d)=>s+rest(d),0),com=op.filter(d=>d.direction==='commun_doit').reduce((s,d)=>s+rest(d),0);
  const coms=D.com.filter(c=>F.comEnd(c)>=cm&&c.start<=cm);
  h+=`<h2>Dettes et engagements</h2><button class="card linkcard" data-go="debts">${scope!=='commun'?`<div class="kv"><span>Je dois</span><b class="num">${fmt0(owe)}</b></div><div class="kv"><span>On me doit</span><b class="num">${fmt0(owed)}</b></div>`:''}${scope!=='moi'?`<div class="kv"><span>Le commun doit</span><b class="num">${fmt0(com)}</b></div>`:''}
    ${coms.map(c=>`<div class="kv sub"><span>${esc(c.name)}</span><span>${fmt0(c.monthly)}/mois · encore ${F.diffM(cm,F.comEnd(c))} mois</span></div>`).join('')}</button>`;
  // top 3
  const top=month.filter(t=>F.isSpend(D,t)&&F.isDaily(t)).sort((a,b)=>a.a-b.a).slice(0,3);
  if(top.length)h+=`<h2>Plus grosses dépenses du mois</h2><div class="list">${top.map(t=>`<button class="it" data-id="${esc(t.id)}"><span>${esc(t.n)}</span><span class="num">${fmt(t.a)}</span><small>${esc(dlab(t.d))} · ${esc(t.c)} · ${esc(F.ACC[t.acc]||t.acc)}</small></button>`).join('')}</div>`;
  // mini chart
  const ms=[5,4,3,2,1,0].map(k=>F.addM(cm,-k)),cd=ms.map(m=>[m,F.r2(rows.filter(t=>t.d.startsWith(m)&&F.isSpend(D,t)&&F.isDaily(t)).reduce((s,t)=>s-t.a,0))]);
  h+=`<h2>6 derniers mois (hors voyages)</h2><div class="card">${chartSVG('state6')}</div><p class="sub">Plus de graphiques dans l'onglet Analyse.</p>`;
  $('#state').innerHTML=h;registerChart('state6',cd,{type:'bar',budget:0,label:(k,l)=>l?mlab(k):MOIS[+k.slice(5)-1]});
}
$('#state').addEventListener('click',e=>{const b=e.target.closest('[data-go]');if(b){go(b.dataset.go);return}const t=e.target.closest('[data-id]');if(t)openTx(t.dataset.id)});

/* ================= mouvements ================= */
let tripFilter='';
function fillFilters(){const c=$('#fcat').value,m=$('#fmon').value;const ms=[...new Set(D.tx.map(t=>t.d.slice(0,7)))].sort().reverse();
  $('#fmon').innerHTML='<option value="">Tous les mois</option>'+ms.map(x=>`<option value="${esc(x)}">${mlab(x)}</option>`).join('');
  $('#fcat').innerHTML='<option value="">Toutes catégories</option>'+allCats().map(x=>`<option>${esc(x)}</option>`).join('');$('#fcat').value=c;$('#fmon').value=m}
function resetFilters(){fillFilters();$('#q').value='';$('#fcat').value='';$('#fmon').value='';$('#facc').value='';tripFilter='';shown=80}
function txRow(t){return `<button class="it" data-id="${esc(t.id)}"><span>${esc(t.n)}</span><span class="num ${t.a>0?'pos':''} ${F.TRANSFER.has(t.c)?'muted':''}">${t.a>0?'+':''}${fmt(t.a)}</span><small>${esc(t.d.slice(8))}/${esc(t.d.slice(5,7))}/${esc(t.d.slice(2,4))} · ${esc(t.c)} · ${esc(F.ACC[t.acc]||t.acc)}${t.acc!=='J'&&F.forOf(D,t)==='commun'?' → <b>commun</b>':t.acc==='J'&&F.forOf(D,t)==='moi'?' → <b>moi</b>':''}${t.fx?' · '+esc(t.fx.split(' · ')[0]):''}${t.note?' · '+esc(t.note):''}${t.trip?' · ✈ '+esc(tripName(t.trip)):''}${!t.v?' · <b>à trier</b>':''}</small></button>`}
function renderTx(){const q=$('#q').value.trim().toLowerCase(),c=$('#fcat').value,m=$('#fmon').value,ac=$('#facc').value;
  const f=sorted(tripFilter?D.tx:scoped()).filter(t=>(!tripFilter||t.trip===tripFilter)&&(!c||t.c===c)&&(!m||t.d.startsWith(m))&&(!ac||t.acc===ac)&&(!q||(t.n+' '+t.note).toLowerCase().includes(q)));
  const o=f.filter(t=>F.isSpend(D,t)&&(tripFilter||F.isDaily(t))).reduce((s,t)=>s-t.a,0),tv=tripFilter?0:f.filter(t=>F.isSpend(D,t)&&t.trip).reduce((s,t)=>s-t.a,0),i=f.filter(F.isIncome).reduce((s,t)=>s+t.a,0);
  $('#tx-sum').textContent=(tripFilter?'✈ '+tripName(tripFilter)+' · ':SCOPES[scope]+' · ')+`${f.length} mouvements · dépenses ${tripFilter?'':'quotidiennes '}${fmt(o)}${tv?` (+ ${fmt(tv)} de voyages à part)`:''} · entrées ${fmt(i)}`;
  let h='',cur='';f.slice(0,shown).forEach(t=>{const mm=t.d.slice(0,7);if(mm!==cur){cur=mm;h+=`<div class="mhead"><span>${mlab(mm)}</span></div>`}h+=txRow(t)});
  $('#txlist').innerHTML=h||'<p class="sub">Rien ne correspond.</p>';$('#more').classList.toggle('hide',f.length<=shown)}
function learn(t){if(t.k)D.aliases[t.k]=[t.n,t.c];for(const k in D.aliases)if(D.aliases[k][0]===t.n)D.aliases[k]=[t.n,t.c]}
function setCat(t,c,all,nn){const old=t.n;nn=nn||old;if(all){D.tx.forEach(x=>{if(x.n===old){x.c=c;x.n=nn;x.v=true}});for(const k in D.aliases)if(D.aliases[k][0]===old)D.aliases[k]=[nn,c];t.n=nn;t.c=c;learn(t)}else{t.c=c;t.n=nn}}
function openTx(id){const t=D.tx.find(x=>x.id===id);const same=D.tx.filter(x=>x.n===t.n).length;
  sheet(`<h3>${esc(t.n)}</h3><div class="sub">${esc(t.d)} · ${esc(F.ACC[t.acc]||t.acc)} · <b class="${t.a>0?'pos':''}">${fmt(t.a)}</b></div>${t.fx?`<div class="sub">💱 ${esc(t.fx)}</div>`:''}
  <form class="f" id="fx"><label>Nom<input name="n" value="${esc(t.n)}"></label><label>Catégorie<select name="c">${catOpts(t.c)}</select></label>
  <label class="chk"><input type="checkbox" name="all"> ${same>1?`Appliquer aux ${same} « ${esc(t.n)} » et retenir la règle`:'Retenir la règle pour les prochains imports'}</label>
  <div class="two"><label>Dépense pour<select name="p"><option value="moi" ${F.forOf(D,t)==='moi'?'selected':''}>Moi</option><option value="commun" ${F.forOf(D,t)==='commun'?'selected':''}>Commun</option></select></label><label>Voyage<select name="t">${tripOpts(t.trip)}</select></label></div><label>Note<input name="note" value="${esc(t.note)}"></label>
  <div class="two"><label>Date<input type="date" name="d" value="${esc(t.d)}"></label><label>Montant<input name="a" inputmode="decimal" value="${t.a}"></label></div>
  <div class="btns"><button class="btn">Enregistrer</button><button type="button" class="btn ghost" id="del">Supprimer</button><button type="button" class="btn ghost" data-close>Fermer</button></div></form>`);
  $('#fx').onsubmit=e=>{e.preventDefault();const G=new FormData(e.target);if(G.get('c')===NEWC)return;const pp=G.get('p'),def=F.forOf(D,{acc:t.acc});const setP=x=>{x.p=pp===def?'':pp};const nm=t.n;setCat(t,G.get('c'),!!G.get('all'),G.get('n').trim());if(G.get('all'))D.tx.forEach(x=>{if(x.n===t.n&&x.acc===t.acc)setP(x)});setP(t);t.note=G.get('note');t.trip=G.get('t');t.d=G.get('d')||t.d;t.a=F.r2(F.num(G.get('a')));t.v=true;closeSheet();changed()};
  $('#del').onclick=()=>confirmBox('Supprimer ce mouvement ?',()=>{D.tx=D.tx.filter(x=>x!==t);closeSheet();changed()})}
function addTx(){sheet(`<h3>Dépense à la main</h3><p class="sub">Pour un achat en cash ou un oubli. Ce qui est payé par carte arrivera avec ton relevé : ne l'ajoute pas ici.</p><form class="f" id="fa"><div class="two"><label>Date<input type="date" name="d" value="${today()}" required></label><label>Montant (€)<input name="a" inputmode="decimal" required placeholder="12,50"></label></div>
  <label>Nom (enseigne ou personne)<input name="n" required></label><label>Catégorie<select name="c">${catOpts('Restaurants & livraison')}</select></label>
  <label>Compte<select name="acc"><option value="C">Cash</option><option value="B">BNP perso</option><option value="R">Revolut</option><option value="J">Compte commun</option></select></label>
  <label>Voyage<select name="t">${tripOpts('')}</select></label><label>Note<input name="note"></label>
  <div class="btns"><button class="btn">Ajouter</button><button type="button" class="btn ghost" data-close>Annuler</button></div></form>`);
  $('#fa').onsubmit=e=>{e.preventDefault();const G=new FormData(e.target),a=Math.abs(F.num(G.get('a')));if(!a||G.get('c')===NEWC)return;
    D.tx.push({id:F.uid('M'),d:G.get('d'),a:-F.r2(a),n:G.get('n').trim(),c:G.get('c'),acc:G.get('acc'),note:G.get('note'),trip:G.get('t'),v:true,k:''});closeSheet();changed()}}

/* ================= à trier ================= */
const todoList=()=>sorted(D.tx).filter(t=>!t.v||t.c==='À classer');
function renderSort(){const U=todoList();
  $('#sort-head').innerHTML=U.length?`<h2>${U.length} mouvement${U.length>1?'s':''} à trier</h2><p class="sub">Vérifie la catégorie proposée et touche OK. « Toujours » retient la règle pour les prochains imports.</p><div class="btns"><button class="btn ghost sm" id="ok-all">Valider tout ce qui a déjà une catégorie</button></div>`:'<h2>Tout est trié 👌</h2>';
  $('#sortlist').innerHTML=U.slice(0,shownS).map(t=>`<div class="card sortc"><div class="top"><div><h3>${esc(t.n)}</h3><div class="sub">${esc(t.d)} · ${esc(F.ACC[t.acc]||t.acc)}${t.fx?' · 💱 '+esc(t.fx):''}${t.note?' · '+esc(t.note):''}</div></div><b class="num ${t.a>0?'pos':''}">${fmt(t.a)}</b></div>
    <div class="row2"><select data-sc="${esc(t.id)}">${t.c==='À classer'?'<option value="">Choisir…</option>':''}${allCats().filter(c=>c!=='À classer').map(c=>`<option ${c===t.c?'selected':''}>${esc(c)}</option>`).join('')}<option value="${NEWC}">+ Nouvelle catégorie…</option></select><button class="btn sm" data-ok="${esc(t.id)}">OK</button></div>
    <div class="btns" style="margin-top:6px"><button class="pill sm2 ${F.forOf(D,t)==='commun'?'on':''}" data-pf="${esc(t.id)}">Pour : ${F.forOf(D,t)==='commun'?'Commun':'Moi'}</button><label class="chk"><input type="checkbox" data-al="${esc(t.id)}" ${t.k&&!D.aliases[t.k]?'checked':''}> Toujours</label><button class="linkbtn" data-ed="${esc(t.id)}">Modifier le nom, la note…</button></div></div>`).join('');
  $('#more-s').classList.toggle('hide',U.length<=shownS);
  const Q=D.check.map((c,i)=>[c,i]).filter(([c])=>c[5]!=='fait');
  $('#qlist').innerHTML=Q.length?`<h2>Notes à vérifier (${Q.length})</h2>`+Q.map(([c,i])=>`<div class="card"><div class="top"><h3>${esc(c[2])}</h3><span class="tag">${esc(c[0])}</span></div><div class="sub" style="margin-top:4px">${esc(c[3])}</div><div class="f"><input data-ans="${i}" value="${esc(c[4])}" placeholder="Ta réponse (optionnel)"></div><div class="btns"><button class="btn sm" data-done="${i}">C'est vérifié</button></div></div>`).join(''):''}
function okOne(id){const t=D.tx.find(x=>x.id===id);const c=$(`[data-sc="${id}"]`).value;if(!c||c===NEWC)return toast('Choisis une catégorie');t.c=c;t.v=true;if($(`[data-al="${id}"]`).checked)learn(t);changed()}
$('#sortlist').addEventListener('click',e=>{const s=e.target.dataset;if(s.ok)okOne(s.ok);if(s.ed)openTx(s.ed);if(s.pf){const t=D.tx.find(x=>x.id===s.pf),now=F.forOf(D,t),nx=now==='commun'?'moi':'commun',def=F.forOf(D,{acc:t.acc});t.p=nx===def?'':nx;persist();e.target.textContent='Pour : '+(nx==='commun'?'Commun':'Moi');e.target.classList.toggle('on',nx==='commun')}});
$('#sort-head').addEventListener('click',e=>{if(e.target.id==='ok-all'){const U=todoList().filter(t=>t.c!=='À classer');confirmBox(`Valider ${U.length} mouvements avec la catégorie proposée ?`,()=>{U.forEach(t=>t.v=true);changed()})}});
$('#qlist').addEventListener('click',e=>{const i=e.target.dataset.done;if(i===undefined)return;const c=D.check[+i];c[4]=$(`[data-ans="${i}"]`).value;c[5]='fait';changed()});
$('#more-s').onclick=()=>{shownS+=50;renderSort()};
$('#add-q').onclick=()=>{sheet(`<h3>Note à vérifier</h3><form class="f" id="fq"><label>Quoi<input name="i" required placeholder="ex. Remboursement de Karima"></label><label>Question / rappel<input name="q"></label><div class="btns"><button class="btn">Ajouter</button><button type="button" class="btn ghost" data-close>Annuler</button></div></form>`);
  $('#fq').onsubmit=e=>{e.preventDefault();const G=new FormData(e.target);D.check.push(['Rappel','',G.get('i'),G.get('q'),'','à faire']);closeSheet();changed()}};
$$('.impgrid input[type=file]').forEach(inp=>inp.onchange=async e=>{const f=e.target.files[0];if(!f)return;const st=$('#imp-st');st.textContent='Lecture…';try{await importBank(f,e.target.dataset.acc,st)}catch(err){st.textContent='Fichier non reconnu : '+err.message}e.target.value=''});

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
  sheet(`<h3>${n?'Nouvelle dette':'Modifier la dette'}</h3><form class="f" id="fd"><label>Titre<input name="t" required value="${esc(d.title)}"></label>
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
  const Y=$('#fyear').value,cm=nowM(),ms=[...Array(12)].map((_,i)=>Y+'-'+String(i+1).padStart(2,'0')),groups={};
  D.rec.forEach(r=>(groups[r.account]=groups[r.account]||[]).push(r));
  $('#fixlist').innerHTML=Object.entries(groups).map(([g,L])=>`<div class="mhead"><span>${esc(g)}</span><span>${fmt(L.filter(activeRec).reduce((s,r)=>s+F.amountAt(r,cm),0))} / mois</span></div><div class="list">`+L.map(r=>{const yr=ms.reduce((s,m)=>s+(m<=cm&&m>=r.history[0].from&&!(r.end&&m>r.end)?F.amountAt(r,m):0),0),seen=activeRec(r)?matchRec(r,cm):null;
    return `<button class="it" data-rec="${esc(r.id)}"><span>${activeRec(r)?(seen?'✓ ':'○ '):''}${esc(r.name)}${activeRec(r)?'':' (arrêtée)'}</span><span class="num">${fmt(F.amountAt(r,cm))}</span><small>${esc(r.category)}${r.day?' · '+esc(r.day):''} · payé en ${Y} : ${fmt(yr)}${r.history.length>1?' · '+r.history.length+' montants':''}</small></button>`}).join('')+'</div>').join('')||'<p class="sub">Aucune charge fixe.</p>';
  $('#yearly').innerHTML=D.yearly.map(r=>{const last=r.history[r.history.length-1]||{amount:0};return `<div class="card"><div class="top"><h3>${esc(r.name)}</h3><span class="num">${fmt(last.amount)}</span></div><div class="sub">${esc(r.month)} · ${r.history.map(h=>esc(h.date.slice(0,4))+' : '+fmt(h.amount)).join(' · ')}</div>${r.note?`<div class="sub">${esc(r.note)}</div>`:''}<div class="btns"><button class="btn ghost sm" data-yr="${esc(r.id)}">+ Nouvelle facture</button></div></div>`}).join('')||'<p class="sub">Aucune.</p>';
  $('#commit').innerHTML=D.com.map(c=>{const end=F.comEnd(c),N=F.diffM(c.start,end)+1,n=Math.max(0,Math.min(F.diffM(c.start,cm)+1,N)),done=cm>=end;
    return `<div class="card"><div class="top"><div><h3>${esc(c.name)}</h3><div class="sub">${fmt(c.monthly)} / mois · ${mlab(c.start)} → ${mlab(end)}</div></div><span class="tag ${done?'':'open'}">${done?'terminé':'en cours'}</span></div><div class="meter"><i style="width:${(n/N*100).toFixed(0)}%"></i></div><div class="sub">${n}/${N} mois · payé ${fmt(n*c.monthly)} · reste ${fmt((N-n)*c.monthly)}${c.note?' · '+esc(c.note):''}</div><div class="btns"><button class="linkbtn" data-cdel2="${esc(c.id)}">Supprimer</button></div></div>`}).join('')||'<p class="sub">Aucun.</p>'}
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
$('#commit').addEventListener('click',e=>{const id=e.target.dataset.cdel2;if(id)confirmBox('Supprimer cet engagement ?',()=>{D.com=D.com.filter(c=>c.id!==id);changed()})});
$('#add-rec').onclick=()=>{sheet(`<h3>Nouvelle charge fixe</h3><form class="f" id="fn"><label>Nom<input name="n" required></label><div class="two"><label>Montant / mois (€)<input name="a" inputmode="decimal" required></label><label>Depuis<input type="month" name="m" value="${nowM()}"></label></div><label>Compte<select name="acc"><option>Mon compte</option><option>Compte commun</option></select></label><label>Catégorie<select name="c">${catOpts('Abonnements')}</select></label><label>Quand<input name="day" placeholder="ex. le 5 (domiciliation)"></label><div class="btns"><button class="btn">Ajouter</button><button type="button" class="btn ghost" data-close>Annuler</button></div></form>`);
  $('#fn').onsubmit=e=>{e.preventDefault();const G=new FormData(e.target);D.rec.push({id:F.uid('R'),name:G.get('n'),account:G.get('acc'),category:G.get('c'),day:G.get('day'),history:[{from:G.get('m'),amount:F.num(G.get('a'))}],end:'',note:''});closeSheet();changed()}};
$('#add-yr').onclick=()=>{sheet(`<h3>Nouvelle facture annuelle</h3><form class="f" id="fny"><label>Nom<input name="n" required></label><label>Quand<input name="m" placeholder="ex. septembre"></label><div class="two"><label>Date<input type="date" name="d" value="${today()}"></label><label>Montant (€)<input name="a" inputmode="decimal" required></label></div><div class="btns"><button class="btn">Ajouter</button><button type="button" class="btn ghost" data-close>Annuler</button></div></form>`);
  $('#fny').onsubmit=e=>{e.preventDefault();const G=new FormData(e.target);D.yearly.push({id:F.uid('Y'),name:G.get('n'),month:G.get('m'),history:[{date:G.get('d'),amount:F.num(G.get('a'))}],note:''});closeSheet();changed()}};
$('#add-com').onclick=()=>{sheet(`<h3>Nouvel engagement</h3><p class="sub">Ex. virer 20 € par mois à quelqu'un pendant 2 ans.</p><form class="f" id="fc"><label>Nom<input name="n" required></label><div class="two"><label>Montant / mois (€)<input name="a" inputmode="decimal" required></label><label>Nombre de mois<input name="k" inputmode="numeric" required value="12"></label></div><label>Premier mois<input type="month" name="m" value="${nowM()}"></label><label>Note<input name="note"></label><div class="btns"><button class="btn">Ajouter</button><button type="button" class="btn ghost" data-close>Annuler</button></div></form>`);
  $('#fc').onsubmit=e=>{e.preventDefault();const G=new FormData(e.target);D.com.push({id:F.uid('C'),name:G.get('n'),monthly:F.num(G.get('a')),start:G.get('m'),months:+G.get('k'),end:'',note:G.get('note')});closeSheet();changed()}};
$('#fyear').onchange=renderFixed;

/* ================= voyages ================= */
function renderTrips(){$('#triplist').innerHTML=[...D.trips].sort((a,b)=>b.start.localeCompare(a.start)).map(t=>{const L=D.tx.filter(x=>x.trip===t.id&&!F.TRANSFER.has(x.c)),net=L.reduce((s,x)=>s-x.a,0);
  const me=L.filter(x=>F.forOf(D,x)==='moi').reduce((s,x)=>s-x.a,0),co=L.filter(x=>F.forOf(D,x)==='commun').reduce((s,x)=>s-x.a,0),bc={};L.forEach(x=>{if(x.a<0)bc[x.c]=(bc[x.c]||0)-x.a});
  return `<div class="card"><div class="top"><div><h3>${esc(t.name)}</h3><div class="sub">${esc(t.start)} → ${esc(t.end)}</div></div><b class="num" style="font:600 22px ui-rounded,system-ui">${fmt0(net)}</b></div>
  <div class="sub" style="margin-top:6px">${L.length} paiements · pour moi ${fmt0(me)}${co?` · pour le commun ${fmt0(co)}`:''}${t.declared?' · total noté : '+fmt0(t.declared):''}</div><details style="margin-top:6px"><summary class="sub">Par catégorie</summary><div class="rows" style="margin-top:8px">${(()=>{const E=Object.entries(bc).sort((a,b)=>b[1]-a[1]),mx=E[0]?E[0][1]:1;return E.map(([c,v])=>`<div class="row"><span>${esc(c)}</span><span class="track"><i style="width:${(v/mx*100).toFixed(1)}%"></i></span><span class="num">${fmt0(v)}</span></div>`).join('')})()}</div></details>${t.notes?`<pre class="note">${esc(t.notes)}</pre>`:''}
  <div class="btns"><button class="btn ghost sm" data-trip="${esc(t.id)}">Voir les paiements</button><button class="btn ghost sm" data-tedit="${esc(t.id)}">Modifier</button></div></div>`}).join('')||'<p class="sub">Aucun voyage.</p>'}
function tripForm(t){const n=!t;t=t||{name:'',start:'',end:'',notes:'',declared:''};
  sheet(`<h3>${n?'Nouveau voyage':'Modifier le voyage'}</h3><form class="f" id="ft"><label>Nom<input name="n" required value="${esc(t.name)}"></label><div class="two"><label>Début<input type="date" name="s" required value="${esc(t.start)}"></label><label>Fin<input type="date" name="e" required value="${esc(t.end)}"></label></div><label>Total noté (€, optionnel)<input name="dc" inputmode="decimal" value="${esc(t.declared)}"></label><label>Notes<textarea name="no" rows="5">${esc(t.notes)}</textarea></label><label class="chk"><input type="checkbox" name="all"> Rattacher tous les paiements entre ces dates (les deux comptes)</label><div class="btns"><button class="btn">Enregistrer</button>${n?'':'<button type="button" class="btn ghost" id="tdel">Supprimer</button>'}<button type="button" class="btn ghost" data-close>Annuler</button></div></form>`);
  $('#ft').onsubmit=e=>{e.preventDefault();const G=new FormData(e.target);if(n){t={id:F.uid('V')};D.trips.push(t)}Object.assign(t,{name:G.get('n'),start:G.get('s'),end:G.get('e'),declared:F.num(G.get('dc'))||'',notes:G.get('no')});
    D.tx.forEach(r=>{if(r.d>=t.start&&r.d<=t.end&&!r.trip&&r.a<0&&!F.TRANSFER.has(r.c)&&(G.get('all')||r.c==='Voyages'))r.trip=t.id});closeSheet();changed()};
  const del=$('#tdel');if(del)del.onclick=()=>confirmBox('Supprimer ce voyage ? Les paiements restent, sans voyage.',()=>{D.trips=D.trips.filter(x=>x!==t);D.tx.forEach(x=>{if(x.trip===t.id)x.trip=''});closeSheet();changed()})}
$('#triplist').addEventListener('click',e=>{const s=e.target.dataset;if(s.trip){resetFilters();tripFilter=s.trip;shown=500;go('tx',true)}if(s.tedit)tripForm(D.trips.find(x=>x.id===s.tedit))});
$('#add-trip').onclick=()=>tripForm(null);

/* ================= plus & réglages ================= */
function renderMore(){const op=D.debts.filter(d=>d.status==='open').length;$('#m-debts').textContent=`${op} en cours`;$('#m-fixed').textContent=`${D.rec.filter(activeRec).length} charges, ${D.com.length} engagements`;$('#m-trips').textContent=`${D.trips.length} voyages`}
async function renderSet(){const n=daysSince(D.meta.lastExport);$('#s-exp').textContent=n===Infinity?'Pas encore exporté. Exporte régulièrement : le fichier Excel est ta sauvegarde.':`Dernier export il y a ${n} jour${n>1?'s':''}.`;
  $('#s-pin-t').textContent=KEY?'Un code protège l\'app : les données sont chiffrées sur cet appareil.':'Aucun code. Ajoute-en un pour chiffrer les données sur cet appareil.';$('#s-nopin').classList.toggle('hide',!KEY);
  renderCats();['B','R','J'].forEach(k=>{$('#s-for-'+k).value=(D.meta.defFor||{})[k]||(k==='B'?'moi':'commun')});$('#s-self').value=D.meta.selfNames||'';$('#s-joint').value=D.meta.jointName||'';$('#s-partner').value=D.meta.partnerNames||'';
  try{const p=navigator.storage&&navigator.storage.persisted?await navigator.storage.persisted():false;$('#s-persist').textContent=p?'Stockage protégé : l\'appareil ne l\'effacera pas automatiquement.':'Stockage standard. Garde l\'app sur l\'écran d\'accueil et exporte régulièrement.'}catch(e){}}
function renderCats(){const cnt={};D.tx.forEach(t=>cnt[t.c]=(cnt[t.c]||0)+1);
  $('#catlist').innerHTML=allCats().map(c=>`<div class="catrow"><span>${esc(c)} <small class="sub">${cnt[c]||0}</small></span>${F.PROTECTED.includes(c)?'<small class="sub">fixe</small>':`<span><button class="linkbtn" data-cren="${esc(c)}">Renommer</button> <button class="linkbtn" data-cdelc="${esc(c)}">Supprimer</button></span>`}</div>`).join('')}
$('#f-cat').onsubmit=e=>{e.preventDefault();const n=addCategory($('#s-cat').value);if(n){$('#s-cat').value='';renderCats();toast('Catégorie « '+n+' » ajoutée')}};
$('#catlist').addEventListener('click',e=>{const s=e.target.dataset;
  if(s.cdelc){const c=s.cdelc,n=D.tx.filter(t=>t.c===c).length;confirmBox(`Supprimer « ${c} » ?${n?` Ses ${n} mouvements reviendront dans « À trier ».`:''}`,()=>{
    D.tx.forEach(t=>{if(t.c===c){t.c='À classer';t.v=false}});D.cats=D.cats.filter(x=>x!==c);for(const k in D.aliases)if(D.aliases[k][1]===c)delete D.aliases[k];
    D.charts.forEach(g=>{if(g.cats)g.cats=g.cats.filter(x=>x!==c)});changed();toast(`« ${c} » supprimée`)})}
  if(s.cren){const old=s.cren,nn=String(prompt('Nouveau nom pour « '+old+' »',old)||'').trim().slice(0,40);if(!nn||nn===old)return;
    D.tx.forEach(t=>{if(t.c===old)t.c=nn});D.cats=D.cats.map(x=>x===old?nn:x).filter((x,i,a)=>a.indexOf(x)===i);
    for(const k in D.aliases)if(D.aliases[k][1]===old)D.aliases[k][1]=nn;D.rec.forEach(r=>{if(r.category===old)r.category=nn});D.charts.forEach(g=>{if(g.cats)g.cats=g.cats.map(x=>x===old?nn:x)});changed()}});
$('#s-export').onclick=async()=>{if(await exportXlsx())$('#s-st').textContent='Fichier exporté.';renderSet()};
$('#b-export').onclick=()=>{if(D)exportXlsx()};
$('#b-set').onclick=()=>{if(D)go('set')};
$('#s-file').onchange=async e=>{const f=e.target.files[0];if(!f)return;try{const N=await readWorkbookFile(f);confirmBox(`Remplacer les données de cet appareil par ce fichier (${N.tx.length} mouvements) ?`,async()=>{N.meta.lastExport=D.meta.lastExport;D=upgrade(N);await persist();$('#s-st').textContent='Fichier restauré.';go('home')})}catch(err){$('#s-st').textContent='Fichier non reconnu : '+err.message}e.target.value=''};
$('#f-pin').onsubmit=async e=>{e.preventDefault();const p=$('#s-pin').value;if(p.length<4)return toast('Au moins 4 caractères');SALT=crypto.getRandomValues(new Uint8Array(16));KEY=await deriveKey(p,SALT);$('#s-pin').value='';await persist();toast('Code enregistré. Sans lui, seul ton export Excel permet de récupérer les données.');renderSet()};
$('#s-nopin').onclick=()=>confirmBox('Retirer le code ? Les données ne seront plus chiffrées.',async()=>{KEY=null;SALT=null;await persist();renderSet()});
$('#f-for').onsubmit=e=>{e.preventDefault();D.meta.defFor={...D.meta.defFor,B:$('#s-for-B').value,R:$('#s-for-R').value,J:$('#s-for-J').value};changed();toast('Enregistré')};
$('#f-names').onsubmit=e=>{e.preventDefault();D.meta.selfNames=$('#s-self').value;D.meta.jointName=$('#s-joint').value;D.meta.partnerNames=$('#s-partner').value;changed();toast('Enregistré')};
$('#f-wipe').onsubmit=async e=>{e.preventDefault();if($('#s-wipe').value.trim().toUpperCase()!=='EFFACER')return toast('Tape EFFACER pour confirmer');await kvDel('data');D=null;KEY=null;location.reload()};

/* ================= accueil, verrou ================= */
async function startWith(N){D=upgrade(N);await persist();go('home')}
$('#w-new').onclick=()=>startWith(F.empty());
$('#w-file').onchange=async e=>{const f=e.target.files[0];if(!f)return;const st=$('#w-st');try{const N=await readWorkbookFile(f);st.textContent=`${N.tx.length} mouvements trouvés.`;await startWith(N)}catch(err){st.textContent='Fichier non reconnu : '+err.message}};
$('#f-lock').onsubmit=async e=>{e.preventDefault();const st=$('#lock-st');st.textContent='Ouverture…';const rec=await kvGet('data');
  try{const k=await deriveKey($('#pin').value,rec.salt);const pt=await crypto.subtle.decrypt({name:'AES-GCM',iv:rec.iv},k,rec.ct);KEY=k;SALT=rec.salt;D=upgrade(JSON.parse(dec.decode(pt)));$('#pin').value='';go('home')}
  catch(err){st.textContent='Code incorrect.'}};
function upgrade(x){const e=F.empty();for(const k in e)if(x[k]===undefined)x[k]=e[k];x.meta={...e.meta,...x.meta};x.meta.defFor={...e.meta.defFor,...(x.meta.defFor||{})};
  x.tx.forEach(t=>{if(t.c==='Compte commun'){t.c='Versement commun'}if(t.c==='Cash (non détaillé)')t.c='Autre'});x.cats=x.cats.map(c=>c==='Compte commun'?'Versement commun':c).filter(c=>c!=='Cash (non détaillé)');
  for(const t of x.tx)if(!x.cats.includes(t.c))x.cats.push(t.c);for(const p of F.PROTECTED)if(!x.cats.includes(p))x.cats.push(p);
  if(!x.meta.chartsInit&&!x.charts.length){x.charts=[0,1,2].map(i=>({id:F.uid('G'),scope:'global',cats:[],q:'',trip:'',budget:'',compare:false,...JSON.parse(JSON.stringify(TEMPLATES[i]))}))}x.meta.chartsInit=true;return x}

/* ================= shell ================= */
function toast(m){const t=document.createElement('div');t.className='toast';t.textContent=m;document.body.appendChild(t);setTimeout(()=>t.remove(),3500)}
function confirmBox(msg,ok){sheet(`<h3>${esc(msg)}</h3><div class="btns"><button class="btn" id="cf-ok">Confirmer</button><button class="btn ghost" data-close>Annuler</button></div>`);$('#cf-ok').onclick=()=>{closeSheet();ok()}}
function sheet(h){$('#sheet-in').innerHTML=h;$('#sheet').classList.add('show')}
function closeSheet(){$('#sheet').classList.remove('show');$('#sheet-in').onclick=null}
$('#sheet').onclick=e=>{if(e.target.id==='sheet'||e.target.hasAttribute('data-close'))closeSheet()};
const TAB={debts:'more',fixed:'more',trips:'more',set:'more'};
const SCOPED=new Set(['home','tx','ana']);
function go(v,keep){if(v!=='tx'||!keep)tripFilter='';view=v;$$('.view').forEach(s=>s.classList.add('hide'));$('#v-'+v).classList.remove('hide');
  const app=!['lock','welcome'].includes(v);$('#tabs').classList.toggle('hide',!app);$('#scopebar').classList.toggle('hide',!SCOPED.has(v));
  $$('#tabs button').forEach(b=>b.classList.toggle('on',b.dataset.v===(TAB[v]||v)));render();scrollTo(0,0)}
function badge(){const n=D?todoList().length+D.check.filter(c=>c[5]!=='fait').length:0;$('#badge').textContent=n>99?'99+':n;$('#badge').classList.toggle('hide',!n)}
function render(){topbar();if(!D)return;badge();$$('#scope button').forEach(b=>b.classList.toggle('on',b.dataset.s===scope));charts.clear();
  const f={home:renderState,tx:()=>{fillFilters();renderTx()},sort:renderSort,ana:renderAna,more:renderMore,debts:renderDebts,fixed:renderFixed,trips:renderTrips,set:renderSet}[view];if(f)f()}
$('#tabs').onclick=e=>{const b=e.target.closest('button');if(b)go(b.dataset.v)};
$('#scope').onclick=e=>{const b=e.target.closest('button');if(!b)return;scope=b.dataset.s;try{localStorage.setItem('fin-scope',scope)}catch(_){}render()};
document.addEventListener('click',e=>{const b=e.target.closest('.back,[data-go]');if(b&&b.closest('#v-more,.back')){go(b.dataset.go)}});
['#q','#fcat','#fmon','#facc'].forEach(s=>$(s).addEventListener('input',()=>{shown=80;renderTx()}));
$('#more').onclick=()=>{shown+=150;renderTx()};
$('#txlist').onclick=e=>{const b=e.target.closest('[data-id]');if(b)openTx(b.dataset.id)};
$('#add-tx').onclick=addTx;

(async()=>{
  if('serviceWorker' in navigator&&location.protocol==='https:')navigator.serviceWorker.register('sw.js').catch(()=>{});
  try{if(navigator.storage&&navigator.storage.persist)await navigator.storage.persist()}catch(e){}
  let rec=null;try{rec=await kvGet('data')}catch(e){toast('Stockage indisponible dans ce navigateur')}
  if(!rec){go('welcome');return}
  if(rec.enc){go('lock');setTimeout(()=>$('#pin').focus(),300);return}
  D=upgrade(JSON.parse(rec.json));persist();go('home');
})();
})();
