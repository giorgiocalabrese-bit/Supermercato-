// Statistiche incassi del mese in un file .xlsx (usa lo scrittore di tabellone.js).
(function(){
'use strict';
const T=window.Tabellone,ST=T.ST,col=T.col,MESI=T.MESI,GG=['Domenica','Lunedì','Martedì','Mercoledì','Giovedì','Venerdì','Sabato'];
const eu=c=>c==null?null:Math.round(c)/100,sum=a=>a.reduce((s,v)=>s+(v||0),0),pad=n=>String(n).padStart(2,'0');
const serial=d=>{const[y,m,g]=d.split('-').map(Number);return Math.round((Date.UTC(y,m-1,g)-Date.UTC(1899,11,30))/864e5)};
const varp=(a,b)=>b?a/b-1:null;
const rf=(sh,c,r1,r2)=>`'${sh}'!$${c}$${r1}:$${c}$${r2}`;

function build({S,calc,frStats,ym,acqMese,residuo,scadutoImp}){
 const C=S.cfg,[y,mo]=ym.split('-').map(Number),py=(y-1)+'-'+pad(mo),pm=mo===1?(y-1)+'-12':y+'-'+pad(mo-1);
 const days=k=>Object.values(S.giorni).filter(g=>g.data&&g.data.startsWith(k)).sort((a,b)=>a.data<b.data?-1:1);
 const pack=k=>{const cs=days(k).map(g=>({g,c:calc(g)}));const net=sum(cs.map(x=>x.c.netto)),sc=sum(cs.map(x=>x.c.sc)),aperti=cs.filter(x=>x.c.netto).length,rt=sum(cs.map(x=>x.c.rt)),fr=sum(cs.map(x=>x.c.fr));
  const grp={};for(const m of C.metodi)grp[m.gruppo]=(grp[m.gruppo]||0)+sum(cs.map(x=>x.c.pm[m.id]||0));
  const el=sum(cs.map(x=>x.c.el)),comm=sum(cs.map(x=>x.c.comm));
  const AQ=acqMese(k),acq=sum(Object.entries(AQ).filter(([x])=>x!=='_premi'&&x!=='_escl'&&x!=='_cons'&&!x.startsWith('c:')).map(([,v])=>v)),cons=sum(Object.entries(AQ).filter(([x])=>x==='_cons'||x.startsWith('c:')).map(([,v])=>v));
  return{cons,cs,lordo:sum(cs.map(x=>x.c.lordo)),resi:sum(cs.map(x=>x.g.resi||0)),net,imp:sum(cs.map(x=>x.c.imp)),sc,aperti,rt,fr,grp,el,comm,acq,
   media:aperti?net/aperti:null,smed:sc?net/sc:null,qfr:rt?fr/rt:null}};
 const A=pack(ym),P=pack(py),M=pack(pm),nome=MESI[mo-1]+' '+y,ditta='Ditta Calabrese Giovanni';
 const sheets=[];

 // ---------- 1. Riepilogo ----------
 {const s=T.Sheet();s.set('A1',ditta+' · Statistiche incassi · '+nome,ST.title);
  s.set('A3','Voce',ST.hdr);s.set('B3',nome,ST.hdrTot);s.set('C3',MESI[mo-1]+' '+(y-1),ST.hdr);s.set('D3','Var. su anno prima',ST.hdr);s.set('E3',(mo===1?MESI[11]+' '+(y-1):MESI[mo-2]+' '+y),ST.hdr);s.set('F3','Var. su mese prima',ST.hdr);
  const best=A.cs.filter(x=>x.c.netto).sort((a,b)=>b.c.netto-a.c.netto);
  const R=[['Corrispettivi lordi',o=>eu(o.lordo),'e'],['Resi e annulli',o=>eu(o.resi),'e'],['Incasso netto',o=>eu(o.net),'e',1],['Imponibile',o=>eu(o.imp),'e'],['IVA',o=>eu(o.net-o.imp),'e'],
   ['Giorni di apertura',o=>o.aperti,'i'],['Media al giorno',o=>eu(o.media),'e'],['Scontrini',o=>o.sc||null,'i'],['Scontrino medio',o=>eu(o.smed),'e'],['Clienti al giorno (scontrini/giorni)',o=>o.aperti&&o.sc?Math.round(o.sc/o.aperti):null,'i'],
   ['Quota freschi sulle vendite',o=>o.qfr,'p'],
   ...Object.keys(A.grp).map(g=>['Incassato · '+g,o=>eu(o.grp[g]),'e']),
   ['Commissioni POS',o=>eu(o.comm),'e'],['Commissioni su incassi elettronici',o=>o.el?o.comm/o.el:null,'p'],
   ['Acquisti merce (fatture del mese)',o=>eu(o.acq),'e'],['Materiale di consumo',o=>eu(o.cons),'e'],['Acquisti su vendite',o=>o.net?o.acq/o.net:null,'p']];
  let r=4;for(const[l,f,t,b]of R){const a=f(A),p=P.cs.length?f(P):null,m=M.cs.length?f(M):null,st=t==='p'?ST.pctB:t==='i'?ST.int:b?ST.numT:ST.num;
   s.set('A'+r,l,b?ST.totLbl:ST.txt);s.set('B'+r,a,st);s.set('C'+r,p,st);s.set('E'+r,m,st);
   const vp=t==='p'?null:varp(a,p),vm=t==='p'?null:varp(a,m);s.set('D'+r,a!=null&&p?`=B${r}/C${r}-1`:null,ST.pctB,vp);s.set('F'+r,a!=null&&m?`=B${r}/E${r}-1`:null,ST.pctB,vm);r++}
  r++;s.set('A'+r,'Giorno migliore',ST.txt);s.set('B'+r,best[0]?GG[new Date(best[0].g.data).getDay()]+' '+best[0].g.data.split('-').reverse().join('/'):'',ST.txt);s.set('C'+r,best[0]?eu(best[0].c.netto):null,ST.num);r++;
  s.set('A'+r,'Giorno più basso',ST.txt);const w=best.at(-1);s.set('B'+r,w?GG[new Date(w.g.data).getDay()]+' '+w.g.data.split('-').reverse().join('/'):'',ST.txt);s.set('C'+r,w?eu(w.c.netto):null,ST.num);
  r+=2;s.set('A'+r,'Importi IVA inclusa. Le variazioni sono vuote quando manca il dato di confronto.',ST.sub);
  s.calc();sheets.push(['Riepilogo',s.xml([38,16,16,13,16,13],{fx:1,fy:3,heights:{3:28}}),'$3:$3'])}

 // ---------- 2. Giorni ----------
 {const s=T.Sheet(),rep=C.reparti,met=C.metodi,el=met.filter(m=>m.gruppo==='Elettronici');
  const H=['Data','Giorno','Lordo','Resi','Netto','Scontrini','Scontrino medio',...rep.map(r=>r.nome),...rep.filter(r=>r.sc).map(r=>'Scontrini '+r.nome),...met.map(m=>m.nome),...el.map(m=>'Comm. '+m.nome),'Versamento','Note'];
  s.set('A1',ditta+' · Giorno per giorno · '+nome,ST.title);H.forEach((h,i)=>s.set(col(i)+'3',h,i===4?ST.hdrTot:ST.hdr));
  const nd=new Date(y,mo,0).getDate();let r=4;const f=4;
  for(let d=1;d<=nd;d++){const id=ym+'-'+pad(d),g=S.giorni[id],c=g?calc(g):null;let k=0;const put=(v,st,cache)=>{s.set(col(k)+r,v,st,cache);k++};
   put(serial(id),ST.date);put(GG[new Date(y,mo-1,d).getDay()],ST.txt);
   if(!c){for(let i=2;i<H.length;i++)put(null,ST.num);r++;continue}
   put(eu(c.lordo),ST.num);put(eu(g.resi),ST.num);put(`=C${r}-D${r}`,ST.numT);put(c.sc||null,ST.int);put(c.sc?`=E${r}/F${r}`:null,ST.num);
   for(const rp of rep)put(eu(c.rp[rp.id]),ST.num);for(const rp of rep.filter(r=>r.sc))put(c.scr[rp.id]||null,ST.int);
   for(const m of met)put(eu(c.pm[m.id]),ST.num);for(const m of el)put(eu(c.cm[m.id]),ST.num);put(eu(g.versamento),ST.num);put(g.note||'',ST.txt);r++}
  const tr=r;s.set('A'+tr,'TOTALI',ST.totLbl);s.set('B'+tr,'',ST.totLbl);
  for(let i=2;i<H.length-1;i++){const L=col(i);s.set(L+tr,i===6?`=IF(F${tr}>0,E${tr}/F${tr},"")`:`=SUM(${L}${f}:${L}${tr-1})`,i===5||H[i].startsWith('Scontrini ')?ST.totLbl:ST.tot)}
  s.set(col(H.length-1)+tr,'',ST.totLbl);
  s.calc();sheets.push(['Giorni',s.xml([10,11,11,9,11,9,10,...rep.map(()=>11),...rep.filter(r=>r.sc).map(()=>10),...met.map(()=>11),...el.map(()=>9),11,30],{fx:2,fy:3,heights:{3:30}}),'$3:$3',
   [{type:'col',title:'Incasso netto giorno per giorno · '+nome,cat:rf('Giorni','A',4,tr-1),catNum:true,catFmt:'d',series:[{name:'Incasso netto',ref:rf('Giorni','E',4,tr-1)}],at:[0,tr+1,12,tr+21]},
    {type:'line',title:'Scontrini giorno per giorno',cat:rf('Giorni','A',4,tr-1),catNum:true,catFmt:'d',series:[{name:'Scontrini',ref:rf('Giorni','F',4,tr-1),color:'0E7C86'}],at:[0,tr+22,12,tr+38]}]])}

 // ---------- 3. Reparti ----------
 {const s=T.Sheet();s.set('A1',ditta+' · Reparti · '+nome,ST.title);
  const H=['Reparto','Fresco','Vendite','Incidenza',MESI[mo-1]+' '+(y-1),'Variazione','Media al giorno','Acquisti (fatture)','Acquisti su vendite','Materiale di consumo'];H.forEach((h,i)=>s.set(col(i)+'3',h,i===2?ST.hdrTot:ST.hdr));
  let r=4;const tot=A.rt;
  for(const rp of C.reparti){const v=sum(A.cs.map(x=>x.c.rp[rp.id])),p=sum(P.cs.map(x=>x.c.rp[rp.id])),aq=acqMese(ym)[rp.id]||0;
   s.set('A'+r,rp.nome,ST.txt);s.set('B'+r,rp.fresco?'sì':'',ST.txt);s.set('C'+r,eu(v),ST.num);s.set('D'+r,tot?`=C${r}/C$${4+C.reparti.length}`:null,ST.pctB);s.set('E'+r,eu(p),ST.num);s.set('F'+r,p?`=C${r}/E${r}-1`:null,ST.pctB);
   s.set('G'+r,A.aperti?`=C${r}/${A.aperti}`:null,ST.num);s.set('H'+r,eu(aq),ST.num);s.set('I'+r,v&&aq?`=H${r}/C${r}`:null,ST.pctB);s.set('J'+r,eu(acqMese(ym)['c:'+rp.id]),ST.num);r++}
  s.set('A'+r,'Totale reparti',ST.totLbl);s.set('B'+r,'',ST.totLbl);for(const L of'CEHJ')s.set(L+r,`=SUM(${L}4:${L}${r-1})`,ST.tot);s.set('D'+r,tot?1:null,ST.pctT);s.set('F'+r,`=IF(E${r}>0,C${r}/E${r}-1,"")`,ST.pctT);s.set('G'+r,A.aperti?`=C${r}/${A.aperti}`:null,ST.tot);s.set('I'+r,`=IF(C${r}>0,H${r}/C${r},"")`,ST.pctT);
  r++;s.set('A'+r,'di cui freschi',ST.txt);s.set('C'+r,eu(A.fr),ST.num);s.set('D'+r,A.rt?A.fr/A.rt:null,ST.pctB);
  const F=frStats(A.cs);
  if(F.G.length){r+=3;s.set('A'+r,'Reparti freschi: scontrini, penetrazione, scontrino medio',ST.sub);r++;
   ['Reparto (gruppo)','Vendite','Incidenza sul netto','Scontrini','Penetrazione','Scontrino medio','Giorni con scontrini'].forEach((h,i)=>s.set(col(i)+r,h,ST.hdr));r++;
   for(const o of F.G){if(o.it.length>1){s.set('A'+r,o.n+' (gruppo)',ST.totLbl);s.set('B'+r,null,ST.num);s.set('C'+r,null,ST.pctB);s.set('D'+r,o.s||null,ST.int);s.set('E'+r,o.pen,ST.pctB);s.set('F'+r,eu(o.med),ST.num);s.set('G'+r,o.gg||null,ST.int);r++;for(const i of o.it){s.set('A'+r,'   '+i.n,ST.txt);s.set('B'+r,eu(i.v),ST.num);s.set('C'+r,i.inc,ST.pctB);s.set('D'+r,i.s||null,ST.int);r++}}
    else{s.set('A'+r,o.it[0]?.n||o.n,ST.txt);s.set('B'+r,eu(o.v),ST.num);s.set('C'+r,o.inc,ST.pctB);s.set('D'+r,o.s||null,ST.int);s.set('E'+r,o.pen,ST.pctB);s.set('F'+r,eu(o.med),ST.num);s.set('G'+r,o.gg||null,ST.int);r++}}
   r++;s.set('A'+r,'Penetrazione: scontrini del reparto su 100 scontrini totali. Scontrino medio: vendite del reparto diviso i suoi scontrini. Contano solo i giorni con gli scontrini del reparto scritti.',ST.sub)}
  const nR=C.reparti.length;
  s.calc();sheets.push(['Reparti',s.xml([30,8,13,11,13,11,13,14,12,14],{fx:1,fy:3,heights:{3:30}}),'$3:$3',
   [{type:'bar',title:'Vendite per reparto: '+nome+' contro '+(y-1),cat:rf('Reparti','A',4,3+nR),series:[{name:nome,ref:rf('Reparti','C',4,3+nR)},{name:MESI[mo-1]+' '+(y-1),ref:rf('Reparti','E',4,3+nR)}],at:[11,2,20,24]},
    {type:'bar',title:'Vendite e acquisti per reparto',cat:rf('Reparti','A',4,3+nR),series:[{name:'Vendite',ref:rf('Reparti','C',4,3+nR)},{name:'Acquisti (fatture)',ref:rf('Reparti','H',4,3+nR),color:'F2A13B'}],at:[11,25,20,47]}]])}

 // ---------- 4. Incassi ----------
 {const s=T.Sheet();s.set('A1',ditta+' · Incassi per metodo · '+nome,ST.title);
  ['Metodo','Gruppo','Incassato','Quota','Commissioni','Comm. %',MESI[mo-1]+' '+(y-1),'Variazione'].forEach((h,i)=>s.set(col(i)+'3',h,i===2?ST.hdrTot:ST.hdr));
  let r=4;const ms=C.metodi.filter(m=>sum(A.cs.map(x=>x.c.pm[m.id]))||sum(P.cs.map(x=>x.c.pm[m.id]))),last=3+ms.length+1;
  for(const m of ms){const v=sum(A.cs.map(x=>x.c.pm[m.id])),p=sum(P.cs.map(x=>x.c.pm[m.id])),cm=sum(A.cs.map(x=>x.c.cm[m.id]||0));
   s.set('A'+r,m.nome,ST.txt);s.set('B'+r,m.gruppo,ST.txt);s.set('C'+r,eu(v),ST.num);s.set('D'+r,`=C${r}/C$${last}`,ST.pctB);s.set('E'+r,m.gruppo==='Elettronici'?eu(cm):null,ST.num);s.set('F'+r,m.gruppo==='Elettronici'&&v?`=E${r}/C${r}`:null,ST.pctB);s.set('G'+r,eu(p),ST.num);s.set('H'+r,p?`=C${r}/G${r}-1`:null,ST.pctB);r++}
  s.set('A'+r,'Totale',ST.totLbl);s.set('B'+r,'',ST.totLbl);for(const L of'CEG')s.set(L+r,`=SUM(${L}4:${L}${r-1})`,ST.tot);s.set('D'+r,1,ST.pctT);s.set('F'+r,'',ST.totLbl);s.set('H'+r,`=IF(G${r}>0,C${r}/G${r}-1,"")`,ST.pctT);
  r+=3;s.set('A'+r,'Per gruppo',ST.sub);r++;['Gruppo','Incassato','Quota'].forEach((h,i)=>s.set(col(i)+r,h,ST.hdr));r++;const g0=r;
  const gs=Object.entries(A.grp).filter(([,v])=>v);for(const[g,v]of gs){s.set('A'+r,g,ST.txt);s.set('B'+r,eu(v),ST.num);s.set('C'+r,`=B${r}/B$${g0+gs.length}`,ST.pctB);r++}
  s.set('A'+r,'Totale',ST.totLbl);s.set('B'+r,`=SUM(B${g0}:B${r-1})`,ST.tot);s.set('C'+r,1,ST.pctT);
  s.calc();sheets.push(['Incassi',s.xml([26,14,13,9,12,9,13,11],{fx:1,fy:3,heights:{3:28}}),'$3:$3',
   [{type:'pie',n:ms.length,title:'Incassi per metodo di pagamento',cat:rf('Incassi','A',4,3+ms.length),series:[{name:'Incassato',ref:rf('Incassi','C',4,3+ms.length)}],at:[9,2,16,22]}]])}

 // ---------- 5. IVA ----------
 {const s=T.Sheet();s.set('A1',ditta+' · IVA per aliquota · '+nome,ST.title);
  ['Aliquota','Lordo','Imponibile','IVA','Quota sul lordo'].forEach((h,i)=>s.set(col(i)+'3',h,ST.hdr));let r=4;const n=C.aliquote.length;
  for(const a of C.aliquote){const l=sum(A.cs.map(x=>x.c.al[a.id]?.l)),i=sum(A.cs.map(x=>x.c.al[a.id]?.imp));s.set('A'+r,a.label,ST.txt);s.set('B'+r,eu(l),ST.num);s.set('C'+r,eu(i),ST.num);s.set('D'+r,`=B${r}-C${r}`,ST.num);s.set('E'+r,`=IF(B$${4+n}>0,B${r}/B$${4+n},"")`,ST.pctB);r++}
  s.set('A'+r,'Totale',ST.totLbl);for(const L of'BCD')s.set(L+r,`=SUM(${L}4:${L}${r-1})`,ST.tot);s.set('E'+r,1,ST.pctT);
  s.calc();sheets.push(['IVA',s.xml([16,14,14,14,14],{fx:1,fy:3})])}

 // ---------- 6. Giorni della settimana ----------
 {const s=T.Sheet();s.set('A1',ditta+' · Giorni della settimana · '+nome,ST.title);
  ['Giorno','Giorni aperti','Incasso','Media al giorno','Scontrini medi','Scontrino medio','Media '+y+' (anno)'].forEach((h,i)=>s.set(col(i)+'3',h,ST.hdr));let r=4;
  const yr=Object.values(S.giorni).filter(g=>g.data&&g.data.startsWith(String(y))).map(g=>({g,c:calc(g)})).filter(x=>x.c.netto);
  for(const w of[1,2,3,4,5,6,0]){const L=A.cs.filter(x=>x.c.netto&&new Date(x.g.data).getDay()===w),n=L.length,v=sum(L.map(x=>x.c.netto)),sc=sum(L.map(x=>x.c.sc)),Y=yr.filter(x=>new Date(x.g.data).getDay()===w);
   s.set('A'+r,GG[w],ST.txt);s.set('B'+r,n||null,ST.int);s.set('C'+r,eu(v),ST.num);s.set('D'+r,n?`=C${r}/B${r}`:null,ST.num);s.set('E'+r,n&&sc?Math.round(sc/n):null,ST.int);s.set('F'+r,sc?eu(v/sc):null,ST.num);s.set('G'+r,Y.length?eu(sum(Y.map(x=>x.c.netto))/Y.length):null,ST.num);r++}
  s.set('A'+r,'Totale',ST.totLbl);s.set('B'+r,`=SUM(B4:B${r-1})`,ST.totLbl);s.set('C'+r,`=SUM(C4:C${r-1})`,ST.tot);s.set('D'+r,`=IF(B${r}>0,C${r}/B${r},"")`,ST.tot);
  s.calc();sheets.push(['Settimana',s.xml([14,12,13,14,13,13,15],{fx:1,fy:3,heights:{3:28}}),null,
   [{type:'col',title:'Media incasso per giorno della settimana',cat:rf('Settimana','A',4,10),series:[{name:nome,ref:rf('Settimana','D',4,10)},{name:'Media '+y,ref:rf('Settimana','G',4,10)}],at:[8,2,16,20]}]])}

 // ---------- 7. Andamento anno ----------
 {const s=T.Sheet();s.set('A1',ditta+' · Andamento '+y+' contro '+(y-1),ST.title);
  ['Mese','Incasso '+y,'Incasso '+(y-1),'Variazione','Giorni aperti','Media al giorno','Scontrini','Scontrino medio','Quota freschi','Acquisti merce'].forEach((h,i)=>s.set(col(i)+'3',h,i===1?ST.hdrTot:ST.hdr));let r=4;
  for(let i=1;i<=12;i++){const k=y+'-'+pad(i),a=pack(k),b=pack((y-1)+'-'+pad(i));
   s.set('A'+r,MESI[i-1],ST.txt);s.set('B'+r,eu(a.net),ST.num);s.set('C'+r,eu(b.net),ST.num);s.set('D'+r,a.net&&b.net?`=B${r}/C${r}-1`:null,ST.pctB);s.set('E'+r,a.aperti||null,ST.int);s.set('F'+r,a.aperti?`=B${r}/E${r}`:null,ST.num);s.set('G'+r,a.sc||null,ST.int);s.set('H'+r,a.sc?`=B${r}/G${r}`:null,ST.num);s.set('I'+r,a.qfr,ST.pctB);s.set('J'+r,eu(a.acq),ST.num);r++}
  s.set('A'+r,'Totale',ST.totLbl);for(const L of'BCEGJ')s.set(L+r,`=SUM(${L}4:${L}15)`,L==='E'||L==='G'?ST.totLbl:ST.tot);s.set('D'+r,`=IF(C${r}>0,B${r}/C${r}-1,"")`,ST.pctT);s.set('F'+r,`=IF(E${r}>0,B${r}/E${r},"")`,ST.tot);s.set('H'+r,`=IF(G${r}>0,B${r}/G${r},"")`,ST.tot);s.set('I'+r,'',ST.totLbl);
  r+=2;s.set('A'+r,'Il confronto mese per mese conta i mesi interi: il mese in corso è parziale.',ST.sub);
  s.calc();sheets.push(['Andamento anno',s.xml([12,14,14,11,11,13,11,12,11,14],{fx:1,fy:3,heights:{3:28}}),'$3:$3',
   [{type:'col',title:'Incasso mese per mese: '+y+' contro '+(y-1),cat:rf('Andamento anno','A',4,15),series:[{name:String(y),ref:rf('Andamento anno','B',4,15)},{name:String(y-1),ref:rf('Andamento anno','C',4,15)}],at:[11,2,21,22]},
    {type:'line',title:'Scontrino medio mese per mese',cat:rf('Andamento anno','A',4,15),valFmt:'#,##0.00 €',series:[{name:'Scontrino medio',ref:rf('Andamento anno','H',4,15),color:'0E7C86'}],at:[11,23,21,40]}]])}

 // ---------- 8. Fornitori ----------
 {const s=T.Sheet();s.set('A1',ditta+' · Fornitori · situazione al '+new Date().toLocaleDateString('it-IT'),ST.title);
  ['Fornitore','Acquisti '+nome,'Acquisti '+y,'Da pagare','Già scaduto','Documenti da pagare','Prossima scadenza'].forEach((h,i)=>s.set(col(i)+'3',h,ST.hdr));
  const today=new Date().toISOString().slice(0,10),F={};
  for(const sp of Object.values(S.spese)){const k=(sp.fornitore||'').trim().toLowerCase();if(!k)continue;const o=F[k]=F[k]||{n:sp.fornitore.trim(),m:0,a:0,d:0,sca:0,nd:0,px:''};
   if((sp.dataDoc||'').startsWith(ym))o.m+=sp.totale||0;if((sp.dataDoc||'').startsWith(String(y)))o.a+=sp.totale||0;
   if(sp.stato!=='pagata'){o.d+=residuo(sp);o.nd++;o.sca+=scadutoImp(sp);if(sp.scadenza&&sp.scadenza>=today&&(!o.px||sp.scadenza<o.px))o.px=sp.scadenza}}
  const L=Object.values(F).filter(o=>o.m||o.a||o.d).sort((a,b)=>b.d-a.d||b.a-a.a);let r=4;
  for(const o of L){s.set('A'+r,o.n,ST.txt);s.set('B'+r,eu(o.m),ST.num);s.set('C'+r,eu(o.a),ST.num);s.set('D'+r,eu(o.d),ST.num);s.set('E'+r,eu(o.sca),ST.num);s.set('F'+r,o.nd||null,ST.int);s.set('G'+r,o.px?serial(o.px):null,ST.date);r++}
  s.set('A'+r,'Totale',ST.totLbl);for(const Lt of'BCDE')s.set(Lt+r,`=SUM(${Lt}4:${Lt}${r-1})`,ST.tot);s.set('F'+r,`=SUM(F4:F${r-1})`,ST.totLbl);s.set('G'+r,'',ST.totLbl);
  s.calc();sheets.push(['Fornitori',s.xml([44,15,15,14,13,12,13],{fx:1,fy:3,heights:{3:28}}),'$3:$3'])}

 return T.pack(sheets,'Statistiche incassi '+nome)}
window.Statistiche={build};
})();
