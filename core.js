/* Mes finances — logique pure (données, Excel, import bancaire). Aucune donnée personnelle ici. */
var FIN=(function(){
const CATS=['Salaire','Autres revenus','Logement','Énergie & eau','Télécom','Abonnements','Assurances','Courses','Repas au travail','Restaurants & livraison','Transport & parking','Voiture','Voyages','Shopping','Achats en ligne','Santé','Coiffeur & soins','Sport & loisirs','Éducation','Dons','Amendes & justice','Impôts & administration','Banque & frais','Proches','Compte commun','Cash (retrait)','Cash (non détaillé)','À classer','Transfert interne'];
const ACC={B:'BNP',R:'Revolut',C:'Cash',J:'Compte commun'}, ACCR={BNP:'B',Revolut:'R',Cash:'C','Compte commun':'J'};
const DIR={je_dois:'Je dois',on_me_doit:'On me doit',commun_doit:'Le compte commun doit'};
const DIRR=Object.fromEntries(Object.entries(DIR).map(([k,v])=>[v,k]));
const uid=p=>p+Date.now().toString(36)+Math.random().toString(36).slice(2,6);
const num=v=>{if(typeof v==='number')return v;const x=parseFloat(String(v??'').replace(/\s/g,'').replace(',','.'));return isFinite(x)?x:0};
const r2=x=>Math.round(x*100)/100;
const PROTECTED=['À classer','Transfert interne','Cash (retrait)'];
const empty=()=>({cats:[...CATS],tx:[],check:[],debts:[],pays:[],rec:[],yearly:[],com:[],trips:[],aliases:{},notes:[],meta:{walletStart:new Date().toISOString().slice(0,7)+'-01',lastExport:'',selfNames:''}});

/* ---------- dates ---------- */
function normDate(v){
  if(typeof v==='number'){const d=new Date(Math.round((v-25569)*864e5));return d.toISOString().slice(0,10)}
  if(v instanceof Date)return v.toISOString().slice(0,10);
  v=String(v||'').trim();let m=v.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if(m)return `${m[3]}-${m[2].padStart(2,'0')}-${m[1].padStart(2,'0')}`;
  m=v.match(/^(\d{1,2})[.-](\d{1,2})[.-](\d{4})$/);if(m)return `${m[3]}-${m[2].padStart(2,'0')}-${m[1].padStart(2,'0')}`;
  return v.slice(0,10);
}
const month=v=>{if(typeof v==='number')return normDate(v).slice(0,7);return String(v||'').slice(0,7)};
const addM=(m,k)=>{const d=new Date(m+'-15T12:00:00');d.setMonth(d.getMonth()+k);return d.toISOString().slice(0,7)};
const diffM=(a,b)=>(+b.slice(0,4)-+a.slice(0,4))*12+(+b.slice(5,7)-+a.slice(5,7));
const comEnd=c=>c.end||addM(c.start,(c.months||1)-1);
const amountAt=(r,m)=>{let a=0;for(const h of r.history)if(h.from<=m)a=h.amount;return a};
const paid=(D,d)=>D.pays.filter(p=>p[0]===d.id).reduce((s,p)=>s+p[2],0);

/* ---------- money rules ---------- */
function isSpend(D,t){if(t.a>=0||t.c==='Transfert interne')return false;if(t.c==='Cash (retrait)'&&t.d>=D.meta.walletStart)return false;return true}
function isIncome(t){return t.a>0&&t.c!=='Transfert interne'&&t.c!=='Cash (retrait)'}
function wallet(D){let s=0;for(const t of D.tx){if(t.d<D.meta.walletStart)continue;if(t.acc==='C')s+=t.a;else if(t.c==='Cash (retrait)')s-=t.a}return r2(s)}

/* ---------- Excel ---------- */
const H={tx:['ID','Date','Montant','Nom','Catégorie','Compte','Note','Voyage','Trié','Clé'],
 check:['Type','Réf','Élément','Question','Réponse','Statut'],
 debts:['ID','Titre','Sens','Personne','Montant','Payé','Reste','Statut','Clôturée le','Détail','Note'],
 pays:['ID dette','Date','Montant'],
 rec:['ID','Nom','Compte','Catégorie','Quand','À partir de','Montant / mois','Fin','Note'],
 yearly:['ID','Nom','Périodicité','Date','Montant','Note'],
 com:['ID','Nom','Montant / mois','Premier mois','Nombre de mois','Dernier mois','Note'],
 trips:['ID','Nom','Début','Fin','Total noté','Notes'],
 alias:['Clé','Nom','Catégorie'],
 meta:['Paramètre','Valeur']};
const clean=v=>typeof v==='string'?v.replace(/\t/g,' ').replace(/\r/g,'').trim():v;
function toWorkbook(D){
  const wb=XLSX.utils.book_new();
  const add=(name,rows,w)=>{const ws=XLSX.utils.aoa_to_sheet(rows.map(r=>r.map(clean)));if(w)ws['!cols']=w.map(x=>({wch:x}));XLSX.utils.book_append_sheet(wb,ws,name)};
  const todo=D.tx.filter(t=>!t.v||t.c==='À classer').length;
  add('À vérifier',[H.check,...D.check,[],['Mouvements à trier : '+todo+' (colonne « Trié » = non dans les feuilles Dépenses)']],[8,12,40,50,30,8]);
  const ys=[...new Set(D.tx.map(t=>t.d.slice(0,4)))].sort();
  for(const y of ys)add('Dépenses '+y,[H.tx,...D.tx.filter(t=>t.d.startsWith(y)).sort((a,b)=>a.d.localeCompare(b.d)).map(t=>[t.id,t.d,t.a,t.n,t.c,ACC[t.acc]||t.acc,t.note||'',t.trip||'',t.v?'oui':'non',t.k||''])],[9,11,10,30,22,13,24,10,6,20]);
  add('Dettes',[H.debts,...D.debts.map(d=>{const p=paid(D,d);return[d.id,d.title,DIR[d.direction]||d.direction,d.who,d.amount,r2(p),r2(d.amount-p),d.status==='open'?'en cours':'clôturée',d.closed||'',(d.items||[]).map(x=>x[0]+' = '+x[1]).join(' | '),d.note||'']})],[8,40,20,14,10,10,10,10,11,60,40]);
  add('Paiements dettes',[H.pays,...D.pays],[10,11,10]);
  add('Charges fixes',[H.rec,...D.rec.flatMap(r=>r.history.map((h,i)=>[r.id,r.name,r.account,r.category,r.day||'',h.from,h.amount,i===r.history.length-1?(r.end||''):'',i===0?(r.note||''):'']))],[8,26,15,18,20,11,12,9,50]);
  add('Factures annuelles',[H.yearly,...D.yearly.flatMap(r=>r.history.map((h,i)=>[r.id,r.name,r.month||'',h.date,h.amount,i===0?(r.note||''):'']))],[8,26,14,11,10,40]);
  add('Engagements',[H.com,...D.com.map(c=>[c.id,c.name,c.monthly,c.start,c.months||'',comEnd(c),c.note||''])],[8,30,12,12,10,12,40]);
  add('Voyages',[H.trips,...D.trips.map(t=>[t.id,t.name,t.start,t.end,t.declared||'',t.notes||''])],[10,24,11,11,10,80]);
  const used=new Set(wb.SheetNames);
  for(const t of D.trips){let nm=('✈ '+t.name).replace(/[\\\/?*\[\]:]/g,'-').slice(0,28);while(used.has(nm))nm=nm.slice(0,25)+'-'+used.size;used.add(nm);
    const L=D.tx.filter(x=>x.trip===t.id).sort((a,b)=>a.d.localeCompare(b.d));
    add(nm,[['Date','Nom','Catégorie','Montant'],...L.map(x=>[x.d,x.n,x.c,x.a]),[],['Total (calculé par l\'app)','','',r2(L.reduce((s,x)=>s+x.a,0))],[],['Notes',t.notes||'']],[11,30,22,10])}
  const ms=[...new Set(D.tx.map(t=>t.d.slice(0,7)))].sort().reverse(),sp=D.tx.filter(t=>isSpend(D,t)),cs=[...new Set(sp.map(t=>t.c))].sort(),sum={};
  sp.forEach(t=>{const k=t.d.slice(0,7)+'|'+t.c;sum[k]=(sum[k]||0)-t.a});
  add('Résumé',[['Dépenses par mois et par catégorie (calculé par l\'app à chaque export)'],['Mois','Total',...cs],...ms.map(m=>[m,r2(cs.reduce((s,c)=>s+(sum[m+'|'+c]||0),0)),...cs.map(c=>r2(sum[m+'|'+c]||0))])],[9,10,...cs.map(()=>12)]);
  add('Catégories auto',[H.alias,...Object.entries(D.aliases).map(([k,v])=>[k,v[0],v[1]])],[30,30,22]);
  add('Catégories',[['Catégorie'],...(D.cats||CATS).map(x=>[x])],[30]);
  add('Notes',[['Notes'],...D.notes.map(n=>[n])],[100]);
  add('Paramètres',[H.meta,['Début du porte-monnaie',D.meta.walletStart],['Mes noms (virements internes)',D.meta.selfNames||''],['Exporté le',new Date().toISOString().slice(0,16).replace('T',' ')],['Format','Mes finances v1']],[26,20]);
  return wb;
}
function fromWorkbook(wb){
  const S={};for(const n of wb.SheetNames)S[n]=XLSX.utils.sheet_to_json(wb.Sheets[n],{header:1,defval:'',raw:true});
  const body=n=>(S[n]||[]).slice(1).filter(r=>r.some(c=>c!==''&&c!=null));
  const s=x=>String(x??'').trim();
  const D=empty();
  for(const n in S)if(/^Dépenses \d{4}$/.test(n))for(const r of body(n))if(r[1]!==''){
    D.tx.push({id:s(r[0])||uid('T'),d:normDate(r[1]),a:r2(num(r[2])),n:s(r[3]),c:s(r[4])||'À classer',acc:ACCR[s(r[5])]||s(r[5])||'B',note:s(r[6]),trip:s(r[7]),v:!/^non$/i.test(s(r[8])),k:s(r[9])})}
  D.check=body('À vérifier').filter(r=>s(r[0])&&!/^Mouvements à/.test(s(r[0]))).map(r=>[s(r[0]),s(r[1]),s(r[2]),s(r[3]),s(r[4]),s(r[5])||'à faire']);
  D.pays=body('Paiements dettes').filter(r=>s(r[0])).map(r=>[s(r[0]),normDate(r[1]),num(r[2])]);
  D.debts=body('Dettes').filter(r=>s(r[0])).map(r=>({id:s(r[0]),title:s(r[1]),direction:DIRR[s(r[2])]||'je_dois',who:s(r[3]),amount:num(r[4]),status:/cl/i.test(s(r[7]))?'closed':'open',closed:s(r[8])?normDate(r[8]):'',items:s(r[9]).split(' | ').filter(Boolean).map(x=>{const i=x.lastIndexOf(' = ');return i>0?[x.slice(0,i),num(x.slice(i+3))]:[x,0]}),note:s(r[10])}));
  const rec={};for(const r of body('Charges fixes')){if(!s(r[0]))continue;const o=rec[s(r[0])]=rec[s(r[0])]||{id:s(r[0]),name:s(r[1]),account:s(r[2]),category:s(r[3]),day:s(r[4]),history:[],end:'',note:''};o.history.push({from:month(r[5]),amount:num(r[6])});if(s(r[7]))o.end=month(r[7]);if(s(r[8]))o.note=s(r[8])}
  D.rec=Object.values(rec).map(o=>(o.history.sort((a,b)=>a.from.localeCompare(b.from)),o));
  const yr={};for(const r of body('Factures annuelles')){if(!s(r[0]))continue;const o=yr[s(r[0])]=yr[s(r[0])]||{id:s(r[0]),name:s(r[1]),month:s(r[2]),history:[],note:''};o.history.push({date:normDate(r[3]),amount:num(r[4])});if(s(r[5]))o.note=s(r[5])}
  D.yearly=Object.values(yr);
  D.com=body('Engagements').filter(r=>s(r[0])).map(r=>({id:s(r[0]),name:s(r[1]),monthly:num(r[2]),start:month(r[3]),months:+r[4]||0,end:r[4]?'':month(r[5]),note:s(r[6])}));
  D.trips=body('Voyages').filter(r=>s(r[0])).map(r=>({id:s(r[0]),name:s(r[1]),start:normDate(r[2]),end:normDate(r[3]),declared:num(r[4])||'',notes:s(r[5])}));
  for(const r of body('Catégories auto'))if(s(r[0]))D.aliases[s(r[0])]=[s(r[1]),s(r[2])];
  D.notes=body('Notes').map(r=>s(r[0]));
  const cl=body('Catégories').map(r=>s(r[0])).filter(Boolean);D.cats=cl.length?cl:[...CATS];
  for(const t of D.tx)if(!D.cats.includes(t.c))D.cats.push(t.c);for(const p of PROTECTED)if(!D.cats.includes(p))D.cats.push(p);
  for(const r of body('Paramètres')){if(/porte-monnaie/i.test(s(r[0]))&&s(r[1]))D.meta.walletStart=normDate(r[1]);if(/Mes noms/i.test(s(r[0])))D.meta.selfNames=s(r[1])}
  return D;
}

/* ---------- import bancaire ---------- */
const STOP=new Set('PAYS BAS IRLANDE REPUB ESPAGNE FRANCE ALLEMAGNE ESTONIE LUXEMBOURG LUXEMBOUR ETATS UNIS D AMERIQUE ARABIE SAOUDITE BRUXELLES BRUSSEL ANDERLECHT SCHAERBEEK MOLENBEEK SAI EVERE JETTE GANSHOREN HAREN DIEGEM KOEKELBERG WEMMEL ANDERLECH RUMST GRIMBERGEN SA SPRL BVBA SRL NV DE LA LE LES ET G'.split(' '));
const K=s=>String(s).toUpperCase().normalize('NFD').replace(/[̀-ͯ]/g,'').replace(/[^A-Z]/g,' ').split(/\s+/).filter(w=>w.length>1&&!STOP.has(w)).slice(0,3).join(' ');
const tc=s=>s.toLowerCase().replace(/(^|[\s\-'])\S/g,c=>c.toUpperCase());
function splitCSV(text,sep){const rows=[];let row=[],f='',q=false;for(let i=0;i<text.length;i++){const ch=text[i];if(q){if(ch==='"'){if(text[i+1]==='"'){f+='"';i++}else q=false}else f+=ch}else if(ch==='"')q=true;else if(ch===sep){row.push(f);f=''}else if(ch==='\n'){row.push(f.replace(/\r$/,''));rows.push(row);row=[];f=''}else f+=ch}if(f||row.length){row.push(f);rows.push(row)}return rows}
function guess(D,raw,amount,typ){
  const k=K(raw);if(D.aliases[k])return[...D.aliases[k],k];
  const w=k.split(' ')[0];if(w&&w.length>3)for(const ak in D.aliases)if(ak.split(' ')[0]===w)return[...D.aliases[ak],k];
  if(/retrait/i.test(typ))return['Retrait cash','Cash (retrait)',k];
  if(/versement/i.test(typ))return['Dépôt cash','Transfert interne',k];
  let n=raw.replace(/\s+(BRUXELLES|BRUSSEL|PAYS-BAS|IRLANDE.*|FRANCE|ESPAGNE|ALLEMAGNE|ESTONIE|LUXEMBOURG.*)$/i,'').replace(/\s+\d{4,}.*$/,'');
  return[tc(n).slice(0,40)||'Inconnu',amount>0?'Autres revenus':'À classer',k];
}
const scrub=s=>String(s||'').replace(/[A-Z]{2}\d{2}(?: ?[A-Z0-9]{4}){2,7}(?: ?[A-Z0-9]{1,4})?/g,'').replace(/\d{4} ?\d{2}XX XXXX \d{4}/g,'').replace(/\s+/g,' ').trim();
function parseBNP(D,text,selfNames){
  const out=[];for(const r of splitCSV(text.replace(/^﻿/,''),';')){
    if(r.length<9||/^Date/i.test(r[0]))continue;
    const p=(r[1]||r[0]).split('/');if(p.length<3)continue;
    const a=r2(num(r[2])),typ=r[4]||'',det=r[7]||'';let raw;
    if(/carte/i.test(typ)){const mm=det.match(/XXXX \d{4} (.*?) \d{2}\/\d{2}(?:\/\d{4})? /)||det.match(/AUTOMATE : (.*?) EXECUTE/);raw=mm?mm[1]:typ}
    else raw=r[5]||((det.match(/BIC \w+ (?:VIA MOBILE BANKING )?(.*?)(?: COMMUNICATION| REFERENCE|$)/)||[])[1])||typ;
    let note=scrub(r[6]);if(/^[\d\/+ ]*(PAYPAL)?$/i.test(note)||note.length>60)note='';
    const self=selfNames.some(s=>s&&K(raw)&&K(raw)===K(s))||/REVOLUT\*\*/i.test(raw);
    const [n,c,k]=self?['Transfert entre mes comptes','Transfert interne',K(raw)]:guess(D,raw,a,typ);
    out.push({d:`${p[2].slice(0,4)}-${p[1].padStart(2,'0')}-${p[0].padStart(2,'0')}`,a,n,c,acc:'B',note,trip:'',v:false,k});
  }return out}
function parseRevolut(D,text,selfNames){
  const R=splitCSV(text.replace(/^﻿/,''),',');const out=[];
  for(const r of R.slice(1)){if(r.length<9)continue;if(/REVERTED|DECLINED|ANNUL|REFUS|RÉTABLI/i.test(r[8]||''))continue;
    const date=normDate((r[3]||r[2]).slice(0,10)),a=r2(num(r[5])-num(r[6]));const raw=scrub((r[4]||'').replace(/^(To |Virement de : |Payment from |Paiement de )/i,''));
    const self=(/top-up|recharge|apple pay/i.test(r[0]+' '+r[4])&&a>0)||selfNames.some(s=>s&&K(raw)===K(s));
    const [n,c,k]=self?['Transfert entre mes comptes','Transfert interne',K(raw)]:guess(D,raw,a,r[0]);
    out.push({d:date,a,n,c,acc:'R',note:'',trip:'',v:false,k})}return out}
function detect(text){const head=text.slice(0,400);if(/;/.test(head)&&/Date d.ex|Montant|Nom de la contrepartie/i.test(head))return 'B';if(/^﻿?(Type|Type),(Product|Produit)/i.test(head))return 'R';if(head.includes(';'))return 'B';return 'R'}
function merge(D,rows){
  const have={};for(const t of D.tx){const k=t.d+'|'+t.a.toFixed(2)+'|'+t.acc;have[k]=(have[k]||0)+1}
  const seen={},add=[];for(const r of rows){const k=r.d+'|'+r.a.toFixed(2)+'|'+r.acc;seen[k]=(seen[k]||0)+1;if(seen[k]>(have[k]||0))add.push(r)}
  for(const r of add){r.id=uid('T');for(const t of D.trips)if(r.d>=t.start&&r.d<=t.end&&r.c==='Voyages')r.trip=t.id;D.tx.push(r)}
  return add;
}
return{CATS,PROTECTED,ACC,DIR,uid,num,r2,empty,normDate,addM,diffM,comEnd,amountAt,paid,isSpend,isIncome,wallet,toWorkbook,fromWorkbook,parseBNP,parseRevolut,detect,merge,K};
})();
if(typeof module!=='undefined')module.exports=FIN;
