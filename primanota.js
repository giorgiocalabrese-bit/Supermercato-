// Prima nota del mese in .xlsx, impostata come il foglio «p.nota» usato finora:
// giorno, descrizione, importo; «Fine pagina» ogni 46 righe. Secondo foglio con entrate/uscite e totali.
(function(){
'use strict';
const T=window.Tabellone,ST=T.ST,MESI=T.MESI;
const eu=c=>Math.round(c)/100;
// righe: [{data:'AAAA-MM-GG', desc, imp (centesimi, + entrata / − uscita), conto, fonte}]
function build({ym,righe,ditta}){
 const[y,mo]=ym.split('-').map(Number),nome=MESI[mo-1]+' '+y,D=ditta||'Ditta Calabrese Giovanni';
 const R=righe.slice().sort((a,b)=>a.data<b.data?-1:a.data>b.data?1:0),sheets=[];
 // ---------- 1. Prima nota (come il foglio Excel) ----------
 {const s=T.Sheet();s.set('D1',D,ST.title);s.set('C3','Prima Nota',ST.title);s.set('E3',MESI[mo-1].toUpperCase(),ST.title);s.set('F3',y,ST.title);
  let r=5,n=0,pg=1;const PAGE=46;
  for(const x of R){s.set('A'+r,+x.data.slice(8),0);s.set('B'+r,x.desc,0);s.set('I'+r,eu(Math.abs(x.imp)),ST.num);s.merge('B'+r+':H'+r);r++;n++;
   if(n===PAGE){s.set('H'+r,'Fine pagina n. '+pg,ST.lbl);pg++;n=0;r+=1}}
  s.set('H'+(r+1),'Fine pagina n. '+pg,ST.lbl);
  sheets.push(['Prima nota '+MESI[mo-1].toLowerCase(),s.xml([3.2,12,12,12,15,10,10,34,11],{fx:0,fy:3}),'$3:$3'])}
 // ---------- 2. Entrate e uscite, con i totali ----------
 {const s=T.Sheet();s.set('A1',D+' · Prima nota '+nome+' · entrate e uscite',ST.title);
  ['Data','Conto / cassa','Descrizione','Entrate','Uscite','Non incassati','Da'].forEach((h,i)=>s.set(T.col(i)+'3',h,ST.hdr));
  let r=4;for(const x of R){s.set('A'+r,x.data.split('-').reverse().join('/'),ST.txt);s.set('B'+r,x.conto||'',ST.txt);s.set('C'+r,x.desc,ST.txt);
   s.set('D'+r,!x.nc&&x.imp>0?eu(x.imp):'',ST.num);s.set('E'+r,!x.nc&&x.imp<0?eu(-x.imp):'',ST.num);s.set('F'+r,x.nc?eu(x.imp):'',ST.num);s.set('G'+r,x.fonte||'',ST.txt);r++}
  const last=Math.max(4,r-1);s.set('C'+r,'Totale',ST.totLbl);s.set('D'+r,`=SUM(D4:D${last})`,ST.tot);s.set('E'+r,`=SUM(E4:E${last})`,ST.tot);s.set('F'+r,`=SUM(F4:F${last})`,ST.tot);
  s.set('C'+(r+1),'Differenza (entrate − uscite)',ST.totLbl);s.set('D'+(r+1),`=D${r}-E${r}`,ST.tot);
  // per conto
  const per={};for(const x of R.filter(x=>!x.nc)){const k=x.conto||'—',o=per[k]=per[k]||{e:0,u:0};if(x.imp>0)o.e+=x.imp;else o.u-=x.imp}
  let q=r+3;s.set('C'+q,'Per conto',ST.hdr);s.set('D'+q,'Entrate',ST.hdr);s.set('E'+q,'Uscite',ST.hdr);q++;
  for(const[k,o]of Object.entries(per)){s.set('C'+q,k,ST.txt);s.set('D'+q,eu(o.e),ST.num);s.set('E'+q,eu(o.u),ST.num);q++}
  s.set('C'+(q+1),'Comprende solo i movimenti registrati nell\'app: pagamenti delle fatture e delle distinte, incassi delle fatture emesse, versamenti, movimenti di banca inseriti a mano, movimenti di cassa, corrispettivi non incassati (colonna a parte: non sono movimenti di denaro). Gli accrediti POS giornalieri e le loro commissioni sono esclusi.',ST.sub);
  s.calc();sheets.push(['Entrate e uscite',s.xml([11,14,70,13,13,13,16],{fx:0,fy:3,heights:{3:22}}),'$3:$3'])}
 return T.pack(sheets,'Prima nota '+nome)}
window.PrimaNota={build};
})();
