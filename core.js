/* Mes finances — logique pure (données, Excel, import bancaire). Aucune donnée personnelle ici. */
var FIN=(function(){
const CATS=['Salaire','Autres revenus','Logement','Énergie & eau','Télécom','Abonnements','Assurances','Courses','Repas au travail','Restaurants & livraison','Transport & parking','Voiture','Voyages','Shopping','Achats en ligne','Santé','Coiffeur & soins','Sport & loisirs','Éducation','Dons','Amendes & justice','Impôts & administration','Banque & frais','Proches','Prêt / Remboursement','Versement commun','Cash (retrait)','Autre','À classer','Transfert interne'];
const ACC={B:'BNP',R:'Revolut',C:'Cash',J:'Compte commun'}, ACCR={BNP:'B',Revolut:'R',Cash:'C','Compte commun':'J'};
const DIR={je_dois:'Je dois',on_me_doit:'On me doit',commun_doit:'Le compte commun doit'};
const DIRR=Object.fromEntries(Object.entries(DIR).map(([k,v])=>[v,k]));
const uid=p=>p+Date.now().toString(36)+Math.random().toString(36).slice(2,6);
const num=v=>{if(typeof v==='number')return v;const x=parseFloat(String(v??'').replace(/\s/g,'').replace(',','.'));return isFinite(x)?x:0};
const r2=x=>Math.round(x*100)/100;
const PROTECTED=['À classer','Transfert interne','Versement commun','Prêt / Remboursement'];
const TRANSFER=new Set(['Transfert interne','Versement commun','Prêt / Remboursement']);
const empty=()=>({cats:[...CATS],charts:[],tx:[],check:[],debts:[],pays:[],rec:[],yearly:[],com:[],trips:[],aliases:{},notes:[],meta:{defFor:{...DEFFOR},lastExport:'',selfNames:'',jointName:'',partnerNames:'',chartsInit:false}});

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
const isSpend=(D,t)=>t.a<0&&!TRANSFER.has(t.c);
const isIncome=t=>t.a>0&&!TRANSFER.has(t.c);
const isDaily=t=>!t.trip;
const DEFFOR={B:'moi',R:'commun',J:'commun',C:'moi'};
const forOf=(D,t)=>t.p||((D&&D.meta&&D.meta.defFor)||DEFFOR)[t.acc]||(t.acc==='J'?'commun':'moi');
const inScope=(t,sc,D)=>sc==='tout'?true:forOf(D,t)===sc;
/* ---------- Excel ---------- */
const H={tx:['ID','Date','Montant','Nom','Catégorie','Compte','Note','Voyage','Trié','Clé','Pour','Devise','Réf'],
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
  for(const y of ys)add('Dépenses '+y,[H.tx,...D.tx.filter(t=>t.d.startsWith(y)).sort((a,b)=>a.d.localeCompare(b.d)).map(t=>[t.id,t.d,t.a,t.n,t.c,ACC[t.acc]||t.acc,t.note||'',t.trip||'',t.v?'oui':'non',t.k||'',t.p==='commun'?'Commun':t.p==='moi'?'Moi':'',t.fx||'',t.ref||''])],[9,11,10,30,22,13,24,10,6,20,8,24,20]);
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
  const ms=[...new Set(D.tx.map(t=>t.d.slice(0,7)))].sort().reverse(),sp=D.tx.filter(t=>isSpend(D,t)&&isDaily(t)),cs=[...new Set(sp.map(t=>t.c))].sort(),sum={},trv={};
  sp.forEach(t=>{const k=t.d.slice(0,7)+'|'+t.c;sum[k]=(sum[k]||0)-t.a});D.tx.filter(t=>isSpend(D,t)&&t.trip).forEach(t=>{const m=t.d.slice(0,7);trv[m]=(trv[m]||0)-t.a});
  add('Résumé',[['Dépenses quotidiennes par mois et par catégorie (hors voyages, calculé par l\'app à chaque export)'],['Mois','Total quotidien',...cs,'Voyages (à part)'],...ms.map(m=>[m,r2(cs.reduce((s,c)=>s+(sum[m+'|'+c]||0),0)),...cs.map(c=>r2(sum[m+'|'+c]||0)),r2(trv[m]||0)])],[9,12,...cs.map(()=>12),14]);
  add('Catégories auto',[H.alias,...Object.entries(D.aliases).map(([k,v])=>[k,v[0],v[1]])],[30,30,22]);
  add('Analyses',[['ID','Titre','Réglages (ne pas modifier)'],...(D.charts||[]).map(g=>{const {id,title,...cfg}=g;return[id,title,JSON.stringify(cfg)]})],[10,30,80]);
  add('Catégories',[['Catégorie'],...(D.cats||CATS).map(x=>[x])],[30]);
  add('Notes',[['Notes'],...D.notes.map(n=>[n])],[100]);
  add('Paramètres',[H.meta,['Mes noms (virements internes)',D.meta.selfNames||''],['Nom du compte commun',D.meta.jointName||''],['Noms de mon/ma partenaire',D.meta.partnerNames||''],...Object.entries(D.meta.defFor||DEFFOR).map(([k,v])=>['Par défaut pour '+ACC[k],v==='commun'?'Commun':'Moi']),['Exporté le',new Date().toISOString().slice(0,16).replace('T',' ')],['Format','Mes finances v1']],[26,20]);
  return wb;
}
function fromWorkbook(wb){
  const S={};for(const n of wb.SheetNames)S[n]=XLSX.utils.sheet_to_json(wb.Sheets[n],{header:1,defval:'',raw:true});
  const body=n=>(S[n]||[]).slice(1).filter(r=>r.some(c=>c!==''&&c!=null));
  const s=x=>String(x??'').trim();
  const D=empty();
  for(const n in S)if(/^Dépenses \d{4}$/.test(n))for(const r of body(n))if(r[1]!==''){
    D.tx.push({id:s(r[0])||uid('T'),d:normDate(r[1]),a:r2(num(r[2])),n:s(r[3]),c:(s(r[4])==='Compte commun'?'Versement commun':s(r[4]))||'À classer',acc:ACCR[s(r[5])]||s(r[5])||'B',note:s(r[6]),trip:s(r[7]),v:!/^non$/i.test(s(r[8])),k:s(r[9]),p:/^commun$/i.test(s(r[10]))?'commun':/^moi$/i.test(s(r[10]))?'moi':'',fx:s(r[11]),ref:s(r[12])})}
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
  for(const r of body('Paramètres')){const k=s(r[0]);if(/^Mes noms/i.test(k))D.meta.selfNames=s(r[1]);if(/^Nom du compte commun/i.test(k))D.meta.jointName=s(r[1]);if(/partenaire/i.test(k))D.meta.partnerNames=s(r[1]);const m=k.match(/^Par défaut pour (.+)$/);if(m&&ACCR[m[1]])D.meta.defFor[ACCR[m[1]]]=/commun/i.test(s(r[1]))?'commun':'moi'}
  for(const r of body('Analyses'))if(s(r[0])){try{D.charts.push({...JSON.parse(s(r[2])),id:s(r[0]),title:s(r[1])})}catch(e){}}
  D.meta.chartsInit=D.charts.length>0||!!S['Analyses'];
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
  if(/Pack Easy|Redevance|Frais de tenue/i.test(raw))return['Frais bancaires','Banque & frais',k];
  if(/versement/i.test(typ))return['Dépôt cash','Transfert interne',k];
  let n=raw.replace(/\s+(BRUXELLES|BRUSSEL|PAYS-BAS|IRLANDE.*|FRANCE|ESPAGNE|ALLEMAGNE|ESTONIE|LUXEMBOURG.*)$/i,'').replace(/\s+\d{4,}.*$/,'');
  return[tc(n).slice(0,40)||'Inconnu',amount>0?'Autres revenus':'À classer',k];
}
const scrub=s=>String(s||'').replace(/[A-Z]{2}\d{2}(?: ?[A-Z0-9]{4}){2,7}(?: ?[A-Z0-9]{1,4})?/g,'').replace(/\d{4} ?\d{2}XX XXXX \d{4}/g,'').replace(/\s+/g,' ').trim();
const names=s=>String(s||'').split(';').map(x=>x.trim()).filter(Boolean);
const match=(raw,list)=>{const k=K(raw);return !!k&&list.some(n=>K(n)===k)};
function parseBNP(D,text,acc){acc=acc||'B';const self=names(D.meta.selfNames),joint=names(D.meta.jointName),partner=names(D.meta.partnerNames);
  const out=[];for(const r of splitCSV(text.replace(/^﻿/,''),';')){
    if(r.length<9||/^Date/i.test(r[0]))continue;
    const p=(r[1]||r[0]).split('/');if(p.length<3)continue;
    const a=r2(num(r[2])),typ=r[4]||'',det=r[7]||'';let raw;
    if(/carte/i.test(typ)){const mm=det.match(/XXXX \d{4} (.*?) \d{2}\/\d{2}(?:\/\d{4})? /)||det.match(/AUTOMATE : (.*?) EXECUTE/);raw=mm?mm[1]:typ}
    else raw=r[5]||((det.match(/BIC \w+ (?:VIA MOBILE BANKING )?(.*?)(?: COMMUNICATION| REFERENCE|$)/)||[])[1])||typ;
    let note=scrub(r[6]);if(/^[\d\/+ ]*(PAYPAL)?$/i.test(note)||note.length>60)note='';
    let res;
    if(acc==='J'){if(match(raw,self))res=[a>0?'Versement de moi':'Vers moi','Versement commun'];else if(match(raw,partner))res=[a>0?'Versement de '+tc(partner[0].split(' ')[0]):'Vers '+tc(partner[0].split(' ')[0]),'Versement commun']}
    else{if(match(raw,joint))res=[a<0?'Versement au commun':'Retour du commun','Versement commun'];else if(match(raw,self)||/REVOLUT\*\*/i.test(raw))res=['Transfert entre mes comptes','Transfert interne']}
    const [n,c,k]=res?[...res,K(raw)]:guess(D,raw,a,typ);
    const ref=(det.match(/REFERENCE BANQUE\s*:\s*(\d+)/)||[])[1];
    out.push({d:`${p[2].slice(0,4)}-${p[1].padStart(2,'0')}-${p[0].padStart(2,'0')}`,a,n,c,acc,note,trip:'',v:false,k,ref:ref?'B:'+ref:''});
  }return out}
function parseRevolut(D,text){const selfNames=names(D.meta.selfNames);
  const R=splitCSV(text.replace(/^﻿/,''),',');const out=[];
  for(const r of R.slice(1)){if(r.length<9)continue;if(/REVERTED|DECLINED|ANNUL|REFUS|RÉTABLI/i.test(r[8]||''))continue;
    const date=normDate((r[3]||r[2]).slice(0,10)),a=r2(num(r[5])-num(r[6]));const raw=scrub((r[4]||'').replace(/^(To |Virement de : |Payment from |Paiement de )/i,''));
    const self=(/top-up|recharge|apple pay/i.test(r[0]+' '+r[4])&&a>0)||selfNames.some(s=>s&&K(raw)===K(s));
    const [n,c,k]=self?['Transfert entre mes comptes','Transfert interne',K(raw)]:guess(D,raw,a,r[0]);
    out.push({d:date,a,n,c,acc:'R',note:'',trip:'',v:false,k})}return out}

/* ---------- import PDF (lignes déjà extraites : [{y,it:[{x,s}]}] par page) ---------- */
const MON={jan:1,janv:1,january:1,feb:2,févr:2,fevr:2,february:2,mrt:3,mar:3,mars:3,march:3,apr:4,avr:4,april:4,mei:5,mai:5,may:5,jun:6,juin:6,june:6,jul:7,juil:7,july:7,aug:8,août:8,aout:8,august:8,sep:9,sept:9,september:9,okt:10,oct:10,october:10,nov:11,november:11,dec:12,déc:12,december:12};
function parseTxtDate(s){const m=String(s).trim().match(/^(\d{1,2})\s+([A-Za-zéûä]+)\.?\s+(\d{4})$/);if(!m)return '';const k=m[2].toLowerCase();const mo=MON[k]||MON[k.slice(0,3)];return mo?`${m[3]}-${String(mo).padStart(2,'0')}-${m[1].padStart(2,'0')}`:''}
const eur=s=>{const m=String(s).replace(/\s/g,'').match(/^(-?[\d.]*\d,\d{2})€?$/);return m?num(m[1].replace(/\./g,'')):null};
function pdfKind(pages){const t=pages.slice(0,1).flat().map(l=>l.it.map(i=>i.s).join(' ')).join(' ');if(/Revolut/i.test(t))return 'R';if(/BNP Paribas|Extrait N°|Fortis/i.test(t))return 'B';return ''}
function parseRevolutPdf(D,pages){
  const selfN=names(D.meta.selfNames),jointN=names(D.meta.jointName),out=[];let col={out:335,in:417,bal:531},cur=null;
  const flush=()=>{if(!cur)return;const t=cur;cur=null;
    let raw=t.desc.replace(/^(To |Naar |Vers |À |Overschrijving van |Virement de\s*:?\s*|Transfer from |Payment from |Paiement de |Betaling van )/i,'').trim();
    const topup=t.a>0&&/^(Recharge|Top-?up|Opwaardering|Storting via|Apple Pay)/i.test(t.desc);
    const jt=match(raw,jointN),self=topup||match(raw,selfN);
    const [n,c,k]=jt?[t.a<0?'Versement au commun':'Retour du commun','Versement commun',K(raw)]:self?['Transfert entre mes comptes','Transfert interne',K(raw)]:guess(D,raw,t.a,t.desc);
    out.push({d:t.d,a:r2(t.a),n,c,acc:'R',note:scrub(t.note||''),trip:'',v:false,k,ref:t.id?'R:'+t.id:'',fx:t.fx||''})};
  for(const L of pages)for(const l of L){const it=l.it,txt=it.map(i=>i.s).join(' ');
    const hOut=it.find(i=>/^(Uitgave|Argent sortant|Money out|Uitgaand)$/i.test(i.s)),hIn=it.find(i=>/^(Ontvangen geld|Argent entrant|Money in)$/i.test(i.s)),hBal=it.find(i=>/^(Saldo|Solde|Balance)$/i.test(i.s));
    if(hOut&&hIn&&hBal&&it.some(i=>/Beschrijving|Description/i.test(i.s))){flush();col={out:hOut.x,in:hIn.x,bal:hBal.x};continue}
    const d0=parseTxtDate(it[0].s);
    if(d0&&it[0].x<80){flush();let k=1;if(parseTxtDate((it[1]||{}).s||''))k=2;const desc=(it[k]||{}).s||'';const am=it.slice(k+1).map(i=>({x:i.x,v:eur(i.s)})).filter(i=>i.v!==null);
      if(!am.length)continue;const bal=am.reduce((b,i)=>Math.abs(i.x-col.bal)<Math.abs(b.x-col.bal)?i:b),mv=am.filter(i=>i!==bal);if(!mv.length)continue;
      const m=mv[0],isIn=Math.abs(m.x-col.in)<Math.abs(m.x-col.out);cur={d:d0,desc,a:isIn?m.v:-m.v,note:'',id:'',fx:''};continue}
    if(!cur)continue;
    if(/^(Als je meer|Si vous souhaitez|If you have|Verloren of|Signaler une|Report lost)/i.test(txt)){flush();continue}
    let m;
    if((m=txt.match(/^(Transactie-ID|ID de transaction|Transaction ID)\s*:\s*([0-9a-f-]{20,})/i)))cur.id=m[2];
    else if((m=txt.match(/(Revolut tarief|Taux Revolut|Revolut rate)\s*1,00\s*€\s*=\s*([\d.,]+)\s*([A-Z]{3})/i))){const orig=it.find(i=>/^[\d.,]+\s*[A-Z]{3}$/.test(i.s)&&i.x>=col.out-40);cur.fx=`${orig?orig.s+' · ':''}1 € = ${m[2]} ${m[3]}${cur.fee?' · frais '+cur.fee+' €':''}`}
    else if((m=txt.match(/^(Kosten|Frais|Fee)\s*:\s*([\d.,]+)\s*€/i))){cur.fee=m[2];if(cur.fx)cur.fx+=' · frais '+m[2]+' €'}
    else if((m=txt.match(/^(Referentie|Référence|Reference)\s*:\s*(.+)$/i)))cur.note=m[2];
  }
  flush();return out}
function parseBnpPdf(D,pages,acc){
  const self=names(D.meta.selfNames),joint=names(D.meta.jointName),partner=names(D.meta.partnerNames),out=[];let book='',cur=null,bal={};
  const amt=s=>{const m=String(s).replace(/\s/g,'').match(/^([\d.]+,\d{2})([+-])$/);return m?num(m[1].replace(/\./g,''))*(m[2]==='-'?-1:1):null};
  const isHead=t=>/^(M\.|Mme|N° client|BIC |Extrait N°|Date$|N° Type|Pack |P\.DOC|BNP Paribas Fortis SA|RPM |Tél\.|\d+ \/ \d+$)/.test(t)||/^[A-Z]{2}\d{2} [\d ]+ EUR$/.test(t);
  const flush=()=>{if(!cur)return;const t=cur;cur=null;const Ls=t.L,Rs=t.R,typ=t.typ;
    let raw='',note='';const ref=(Ls.join(' ').match(/Référence banque\s*:\s*(\d+)/)||[])[1]||'';
    const com=Ls.find(x=>/^Communication\s*:/.test(x));if(com)note=com.replace(/^Communication\s*:\s*/,'');
    if(/carte/i.test(typ)&&!/versement|retrait/i.test(typ)){const i=Ls.findIndex(x=>/^Numéro /.test(x));const a=Ls[i+1]||'',b=Ls[i+2]||'';raw=a+(b&&!/^\d{2}-\d{2}-\d{4}$/.test(b)&&!/^Frais/.test(b)?' '+b:'')}
    else if(/versement/i.test(typ))raw='VERSEMENT';
    else if(/retrait/i.test(typ)){const i=Ls.findIndex(x=>/^Numéro |carte/.test(x));raw=(Ls[i+1]||'Retrait')}
    else if(t.cp.length){raw=t.cp.join(' ')}
    else{const rr=Rs.filter(x=>!/^[A-Z]{2}\d{2}[\dA-Z ]{8,}( EUR)?$/.test(x)&&!/^[A-Z]{6}[A-Z0-9]{2}([A-Z0-9]{3})?$/.test(x)&&!/^\d+$/.test(x));raw=rr[0]||typ}
    note=scrub(note);if(/^[\d\/+ ]*(PAYPAL)?$/i.test(note)||note.length>60)note='';
    let res;
    if(acc==='J'){if(match(raw,self))res=[t.a>0?'Versement de moi':'Vers moi','Versement commun'];else if(match(raw,partner))res=[t.a>0?'Versement de '+tc(partner[0].split(' ')[0]):'Vers '+tc(partner[0].split(' ')[0]),'Versement commun']}
    else{if(match(raw,joint))res=[t.a<0?'Versement au commun':'Retour du commun','Versement commun'];else if(match(raw,self)||/REVOLUT\*\*/i.test(raw))res=['Transfert entre mes comptes','Transfert interne']}
    const [n,c,k]=res?[...res,K(raw)]:guess(D,raw,t.a,/retrait/i.test(typ)?'retrait':/versement/i.test(typ)?'versement':typ);
    out.push({d:t.d,a:r2(t.a),n,c,acc,note,trip:'',v:false,k,ref:ref?'B:'+ref:''})};
  for(const L of pages)for(const l of L){const it=l.it,txt=it.map(i=>i.s).join(' '),first=it[0];let m;
    if((m=txt.match(/^Solde (actuel|précédent) au (\d{2})-(\d{2})-(\d{4}) ([\d.]+,\d{2}) ?([+-])/))){bal[m[1]]=num(m[5].replace(/\./g,''))*(m[6]==='-'?-1:1);continue}
    if(/^\.{10,}/.test(txt)){flush();continue}
    if(it.length===1&&/^\d{2}-\d{2}-\d{4}$/.test(first.s)&&first.x<60){flush();book=first.s;continue}
    if(isHead(txt)||/^N°$/.test(first.s)){continue}
    const val=it.find(i=>i.x>=420&&i.x<480&&/^\d{2}-\d{2}$/.test(i.s)),am=it.find(i=>i.x>=480&&amt(i.s)!==null);
    if(/^\d{4}$/.test(first.s)&&first.x<60&&val&&am){flush();const [bd,bm,by]=book.split('-');let [vd,vm]=val.s.split('-'),vy=+by;if(+vm===12&&+bm===1)vy--;if(+vm===1&&+bm===12)vy++;
      cur={d:`${vy}-${vm}-${vd}`,a:amt(am.s),typ:(it.find(i=>i.x>60&&i.x<290)||{}).s||'',cp:it.filter(i=>i.x>=290&&i.x<420).map(i=>i.s).filter(s=>!/^[A-Z]{2}\d{2}[\dA-Z ]{8,}( EUR)?$/.test(s)),L:[],R:[]};continue}
    if(!cur)continue;
    for(const i of it){if(i.x<290)cur.L.push(i.s);else if(i.x<420)cur.R.push(i.s)}
    if(cur.R.length>1&&cur.cp.length===0){}
  }
  flush();
  const sum=r2(out.reduce((s,t)=>s+t.a,0)),check=('actuel' in bal&&'précédent' in bal)?{ok:Math.abs(r2(bal.actuel-bal['précédent'])-sum)<0.01,expected:r2(bal.actuel-bal['précédent']),got:sum}:null;
  return{rows:out,check}}
function parsePdf(D,pages,acc){const k=pdfKind(pages);if(!k)throw new Error('PDF non reconnu (ni BNP ni Revolut)');
  if((acc==='R')!==(k==='R'))return{wrong:k};if(k==='R')return{rows:parseRevolutPdf(D,pages),check:null};return parseBnpPdf(D,pages,acc)}
function detect(text){const head=text.slice(0,400);if(/;/.test(head)&&/Date d.ex|Montant|Nom de la contrepartie/i.test(head))return 'B';if(/^﻿?(Type|Type),(Product|Produit)/i.test(head))return 'R';if(head.includes(';'))return 'B';return 'R'}
function merge(D,rows){
  const refs=new Set(D.tx.filter(t=>t.ref).map(t=>t.ref)),key=t=>t.d+'|'+t.a.toFixed(2)+'|'+t.acc;
  const noRef={},all={};for(const t of D.tx){const k=key(t);(all[k]=all[k]||[]).push(t);if(!t.ref)(noRef[k]=noRef[k]||[]).push(t)}
  const add=[],dups=[];
  for(const r of rows){const k=key(r);
    if(r.ref&&refs.has(r.ref)){dups.push(r);continue}
    const pool=r.ref?noRef[k]:all[k];
    if(pool&&pool.length){const ex=pool.shift();if(r.ref&&!ex.ref){ex.ref=r.ref;refs.add(r.ref);if(r.fx&&!ex.fx)ex.fx=r.fx}if(!r.ref&&all[k]!==pool){}dups.push(r);continue}
    if(r.ref)refs.add(r.ref);add.push(r)}
  for(const r of add){r.id=uid('T');for(const t of D.trips)if(r.d>=t.start&&r.d<=t.end&&r.c==='Voyages')r.trip=t.id;D.tx.push(r)}
  return{add,dups};
}
return{CATS,PROTECTED,TRANSFER,ACC,DIR,uid,num,r2,empty,normDate,addM,diffM,comEnd,amountAt,paid,isSpend,isIncome,isDaily,inScope,forOf,K,toWorkbook,fromWorkbook,parseBNP,parseRevolut,detect,merge,parsePdf,pdfKind};
})();
if(typeof module!=='undefined')module.exports=FIN;
