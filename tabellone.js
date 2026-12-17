// Tabellone mensile dei corrispettivi per il commercialista, in formato .xlsx.
// Stessa impostazione del file "Nuovo tab." usato finora, con le formule.
// Nessuna libreria esterna: il file .xlsx (zip di XML) viene scritto qui.
(function(){
'use strict';
const MESI=['Gennaio','Febbraio','Marzo','Aprile','Maggio','Giugno','Luglio','Agosto','Settembre','Ottobre','Novembre','Dicembre'];

// ---------- zip (metodo "store", senza compressione) ----------
const CRC=(()=>{const t=new Uint32Array(256);for(let n=0;n<256;n++){let c=n;for(let k=0;k<8;k++)c=c&1?0xEDB88320^(c>>>1):c>>>1;t[n]=c>>>0}return t})();
function crc32(b){let c=0xFFFFFFFF;for(let i=0;i<b.length;i++)c=CRC[(c^b[i])&255]^(c>>>8);return(c^0xFFFFFFFF)>>>0}
function zip(files){const enc=new TextEncoder(),parts=[],cen=[];let off=0;
 for(const[name,txt]of files){const nb=enc.encode(name),db=enc.encode(txt),crc=crc32(db);
  const h=new DataView(new ArrayBuffer(30));h.setUint32(0,0x04034b50,true);h.setUint16(4,20,true);h.setUint16(6,0x0800,true);h.setUint16(8,0,true);h.setUint32(10,0x00210000,true);h.setUint32(14,crc,true);h.setUint32(18,db.length,true);h.setUint32(22,db.length,true);h.setUint16(26,nb.length,true);
  parts.push(new Uint8Array(h.buffer),nb,db);
  const c=new DataView(new ArrayBuffer(46));c.setUint32(0,0x02014b50,true);c.setUint16(4,20,true);c.setUint16(6,20,true);c.setUint16(8,0x0800,true);c.setUint32(12,0x00210000,true);c.setUint32(16,crc,true);c.setUint32(20,db.length,true);c.setUint32(24,db.length,true);c.setUint16(28,nb.length,true);c.setUint32(42,off,true);
  cen.push(new Uint8Array(c.buffer),nb);off+=30+nb.length+db.length}
 const cs=cen.reduce((s,x)=>s+x.length,0),e=new DataView(new ArrayBuffer(22));e.setUint32(0,0x06054b50,true);e.setUint16(8,files.length,true);e.setUint16(10,files.length,true);e.setUint32(12,cs,true);e.setUint32(16,off,true);
 const all=[...parts,...cen,new Uint8Array(e.buffer)],out=new Uint8Array(all.reduce((s,x)=>s+x.length,0));let p=0;for(const x of all){out.set(x,p);p+=x.length}return out}

// ---------- foglio ----------
const x=s=>String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
const col=n=>{let s='';n++;while(n){const m=(n-1)%26;s=String.fromCharCode(65+m)+s;n=(n-m-1)/26}return s};// 0 -> A
const ci=L=>[...L].reduce((n,c)=>n*26+c.charCodeAt(0)-64,0)-1;
// stili (indici di cellXfs in styles.xml)
const ST={txt:1,title:2,hdr:3,hdrNI:4,hdrTot:5,num:6,date:7,day:8,tot:9,totLbl:10,lbl:11,int:12,numT:13,hdrB:14,sub:15,pct:16,pctB:17,pctT:18};
function Sheet(){const rows={},merges=[];return{
 set(ref,v,s,cache){const m=/^([A-Z]+)(\d+)$/.exec(ref);(rows[+m[2]]=rows[+m[2]]||{})[ci(m[1])]={v,s,cache}},
 // valori già calcolati per le formule: così i totali si vedono anche nelle anteprime che non ricalcolano
 calc(){const memo={},get=(c,r)=>{const k=c+':'+r;if(k in memo)return memo[k];memo[k]=0;const e=(rows[r]||{})[c];let v=0;
   if(e&&typeof e.v==='number')v=e.v;else if(e&&typeof e.v==='string'&&e.v[0]==='='){if(e.cache!=null)v=e.cache;else{v=ev(e.v.slice(1));e.cache=v}}
   return memo[k]=typeof v==='number'?v:0};
  const ref=t=>{const m=/^\$?([A-Z]+)\$?(\d+)$/.exec(t);return get(ci(m[1]),+m[2])};
  const ev=f=>{let g=f.replace(/SUM\((\$?[A-Z]+\$?\d+):(\$?[A-Z]+\$?\d+)\)/g,(_,a,b)=>{const A=/\$?([A-Z]+)\$?(\d+)/.exec(a),B=/\$?([A-Z]+)\$?(\d+)/.exec(b);let t=0;for(let r=+A[2];r<=+B[2];r++)for(let c=ci(A[1]);c<=ci(B[1]);c++)t+=get(c,r);return'('+t+')'})
    .replace(/DATE\(([^,]+),([^,]+),([^)]+)\)/g,(_,a,b,c)=>{const n=z=>/^-?[\d.]+$/.test(z)?+z:ref(z);return'('+Math.round((Date.UTC(n(a),n(b)-1,n(c))-Date.UTC(1899,11,30))/864e5)+')'})
.replace(/IF\(([^,]+)>0,([^,]+),""\)/g,'(($1)>0?($2):NaN)')
    .replace(/\$?[A-Z]+\$?\d+/g,t=>'('+ref(t)+')');
   if(!/^[\d.+\-*/() eE?:<>NaN]*$/.test(g))return null;const v=Function('return '+g)();return isFinite(v)?Math.round(v*1e6)/1e6:null};
  for(const r of Object.keys(rows))for(const c of Object.keys(rows[r]))get(+c,+r)},
 merge(r){merges.push(r)},
 xml(widths,opt){let d='';const rk=Object.keys(rows).map(Number).sort((a,b)=>a-b);
  for(const r of rk){const cs=rows[r],ks=Object.keys(cs).map(Number).sort((a,b)=>a-b);d+=`<row r="${r}"${opt.heights&&opt.heights[r]?` ht="${opt.heights[r]}" customHeight="1"`:''}>`;
   for(const c of ks){const{v,s}=cs[c],ref=col(c)+r,st=s?` s="${s}"`:'';
    if(v==null||v==='')d+=`<c r="${ref}"${st}/>`;
    else if(typeof v==='number')d+=`<c r="${ref}"${st}><v>${v}</v></c>`;
    else if(v[0]==='=')d+=typeof cs[c].cache==='string'?`<c r="${ref}"${st} t="str"><f>${x(v.slice(1))}</f><v>${x(cs[c].cache)}</v></c>`:`<c r="${ref}"${st}><f>${x(v.slice(1))}</f>${cs[c].cache!=null?`<v>${cs[c].cache}</v>`:''}</c>`;
    else d+=`<c r="${ref}"${st} t="inlineStr"><is><t xml:space="preserve">${x(v)}</t></is></c>`}
   d+='</row>'}
  return`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>
<sheetViews><sheetView workbookViewId="0"${opt.zoom?` zoomScale="${opt.zoom}"`:''}><pane xSplit="${opt.fx}" ySplit="${opt.fy}" topLeftCell="${col(opt.fx)}${opt.fy+1}" activePane="bottomRight" state="frozen"/></sheetView></sheetViews>
<sheetFormatPr defaultRowHeight="13"/><cols>${widths.map((w,i)=>`<col min="${i+1}" max="${i+1}" width="${w}" customWidth="1"/>`).join('')}</cols>
<sheetData>${d}</sheetData>${merges.length?`<mergeCells count="${merges.length}">${merges.map(m=>`<mergeCell ref="${m}"/>`).join('')}</mergeCells>`:''}
<pageMargins left="0.3" right="0.3" top="0.4" bottom="0.4" header="0.2" footer="0.2"/><pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="0"/></worksheet>`}}}

const STYLES=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<numFmts count="5"><numFmt numFmtId="168" formatCode="0.0%"/><numFmt numFmtId="164" formatCode="#,##0.00;\\-#,##0.00;"/><numFmt numFmtId="165" formatCode="#,##0.00"/><numFmt numFmtId="166" formatCode="ddd dd/mm"/><numFmt numFmtId="167" formatCode="#,##0;\\-#,##0;"/></numFmts>
<fonts count="5"><font><sz val="9"/><name val="Arial"/></font><font><b/><sz val="12"/><name val="Arial"/></font><font><b/><sz val="8"/><name val="Arial"/></font><font><b/><sz val="9"/><name val="Arial"/></font><font><i/><sz val="8"/><color rgb="FF666666"/><name val="Arial"/></font></fonts>
<fills count="6"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFE7EEF7"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFCEBD6"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFE3F1E3"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFF2F2F2"/></patternFill></fill></fills>
<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border><left style="thin"><color rgb="FFB0B0B0"/></left><right style="thin"><color rgb="FFB0B0B0"/></right><top style="thin"><color rgb="FFB0B0B0"/></top><bottom style="thin"><color rgb="FFB0B0B0"/></bottom><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="19">
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1"/>
<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>
<xf numFmtId="0" fontId="2" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
<xf numFmtId="0" fontId="2" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
<xf numFmtId="0" fontId="2" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
<xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"/>
<xf numFmtId="166" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"/>
<xf numFmtId="0" fontId="0" fillId="5" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center"/></xf>
<xf numFmtId="165" fontId="3" fillId="5" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"/>
<xf numFmtId="0" fontId="3" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/>
<xf numFmtId="0" fontId="4" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="center"/></xf>
<xf numFmtId="167" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"/>
<xf numFmtId="164" fontId="3" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1"/>
<xf numFmtId="0" fontId="3" fillId="0" borderId="0" xfId="0" applyFont="1"/>
<xf numFmtId="0" fontId="4" fillId="0" borderId="0" xfId="0" applyFont="1"/>
<xf numFmtId="168" fontId="4" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" applyAlignment="1"><alignment horizontal="right"/></xf>
<xf numFmtId="168" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"/>
<xf numFmtId="168" fontId="3" fillId="5" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"/>
</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;

// colonne del tabellone (come nel file del commercialista)
const MAIN={I:'baps',J:'satispay',K:'bk',M:'bs',O:'bancoposta',Q:'conadcard'};
const COMM={L:'bk',N:'bs',P:'bancoposta'};
const BUONI={C:'mipremio',D:'piuvalore',E:'soloperte',H:'buonipasto',I:'mmx8nmkla',J:'mmx8nnnly',L:'mmx8nojqe',N:'mmx8np7la',P:'mmx8nphie',R:'mmx8npt86'};
const ALIQ={D:'a4',E:'a5',F:'a10',G:'a22',H:'es'};

function build({ym,giorni,cfg,ditta}){
 const y=+ym.slice(0,4),m=+ym.slice(5,7),N=new Date(y,m,0).getDate(),eu=c=>c?Math.round(c)/100:null;
 const usati=new Set([...Object.values(MAIN),...Object.values(BUONI),'contanti']);
 const altri=(cfg.metodi||[]).filter(mt=>!usati.has(mt.id)).map(mt=>mt.id);// finiscono nella colonna "altri"
 const nomeM=id=>((cfg.metodi||[]).find(mt=>mt.id===id)||{}).nome||id;
 const avvisi=[];
 const s=Sheet(),F0=4,FL=F0+N-1,TR=FL+1,LR=TR+1,B1=TR+3,B2=B1+1,BF=B2+1,BL=BF+N-1,BT=BL+1;
 // intestazione
 s.set('A1',ditta||'Ditta Calabrese Giovanni',ST.title);
 s.set('C2','CORRISPETTIVI',ST.sub);s.set('D2',MESI[m-1].toUpperCase()+' '+y,ST.sub);s.merge('D2:E2');s.set('F2',m,ST.lbl);s.set('G2',y,ST.lbl);
 const H3={C:'Corrispettivi totali',D:'IVA 4%',E:'IVA 5%',F:'IVA 10%',G:'IVA 22%',H:'Non sogg. (N2)',I:'POS BAPS'};
 s.set('A3','gg',ST.hdr);s.set('B3','Data',ST.hdr);
 for(const[c,t]of Object.entries(H3))s.set(c+'3',t,c==='C'?ST.hdrTot:ST.hdr);
 s.set('I1','Corrispettivi non incassati',ST.hdrNI);s.merge('I1:R1');for(const c of'JKLMNOPQR')s.set(c+'1','',ST.hdrNI);
 s.set('I2','',ST.hdrNI);
 const H2={J:'Satispay',K:'Bancomat Argentea',L:'Comm. bancom.',M:'Carte credito Argentea',N:'Comm. c. cred. Argentea',O:'BancoPosta POS',P:'Comm. BancoPosta',Q:'Conad Card',R:'Buoni spesa e pasto'};
 for(const[c,t]of Object.entries(H2)){s.set(c+'2',t,ST.hdrNI);s.set(c+'3','',ST.hdrNI);s.merge(`${c}2:${c}3`)}
 s.set('I3','POS BAPS',ST.hdrNI);
 s.set('S1','TOTALE corrisp. non incassati',ST.hdrNI);s.set('S2','',ST.hdrNI);s.set('S3','',ST.hdrNI);s.merge('S1:S3');
 s.set('T1','TOTALE corrisp. incassati',ST.hdrTot);s.set('T2','',ST.hdrTot);s.set('T3','',ST.hdrTot);s.merge('T1:T3');
 s.set('U1','Mov.',ST.hdr);s.set('U2','',ST.hdr);s.set('U3','',ST.hdr);s.merge('U1:U3');
 s.set('V1','Scontrini',ST.hdr);s.set('V2','',ST.hdr);s.set('V3','',ST.hdr);s.merge('V1:V3');
 // giorni
 for(let d=1;d<=N;d++){const r=F0+d-1,br=BF+d-1,id=`${ym}-${String(d).padStart(2,'0')}`,g=giorni[id]||{},P=g.pag||{},L=g.lordo||{},CM=g.comm||{};
  s.set('A'+r,d,ST.day);s.set('B'+r,`=DATE($G$2,$F$2,A${r})`,ST.date);s.set('C'+r,`=SUM(D${r}:H${r})`,ST.numT);
  for(const[c,k]of Object.entries(ALIQ))s.set(c+r,eu(L[k]),ST.num);
  // aliquote non previste nel tabellone: sommate nella colonna più vicina? no: segnalate
  for(const[k,v]of Object.entries(L))if(v&&!Object.values(ALIQ).includes(k))avvisi.push(`${id}: aliquota "${k}" (${(v/100).toFixed(2)} €) non ha una colonna nel tabellone`);
  for(const[c,k]of Object.entries(MAIN))s.set(c+r,eu(P[k]),ST.num);
  for(const[c,k]of Object.entries(COMM))s.set(c+r,eu(CM[k]),ST.num);
  s.set('R'+r,`=S${br}`,ST.num);
  s.set('S'+r,`=I${r}+J${r}+K${r}+M${r}+O${r}+Q${r}+R${r}`,ST.numT);
  s.set('T'+r,`=C${r}-S${r}`,ST.numT);
  s.set('U'+r,null,ST.num);s.set('V'+r,g.scontrini||null,ST.int);
  if(g.resi)avvisi.push(`${id}: resi per ${(g.resi/100).toFixed(2)} € (non sottratti nel tabellone)`);
  // buoni
  s.set('A'+br,d,ST.day);s.set('B'+br,`=DATE($G$2,$F$2,A${br})`,ST.date);
  for(const[c,k]of Object.entries(BUONI))s.set(c+br,eu(P[k]),ST.num);
  const alt=altri.reduce((t,k)=>t+(P[k]||0),0);s.set('F'+br,eu(alt),ST.num);
  for(const k of altri)if(P[k])avvisi.push(`${id}: ${nomeM(k)} ${(P[k]/100).toFixed(2)} € nella colonna "altri" dei buoni`);
  const NI=(g.nonInc||[]).reduce((t,x)=>t+(x.imp||0),0);if(NI){s.set('F'+br,eu(alt+NI),ST.num);avvisi.push(`${id}: corrispettivi non incassati ${(NI/100).toFixed(2)} € (${(g.nonInc||[]).map(x=>x.c).filter(Boolean).join(', ')}) nella colonna "altri" dei buoni`)}
  s.set('G'+br,`=SUM(C${br}:F${br})`,ST.numT);
  for(const c of'KMOQ')s.set(c+br,null,ST.num);
  s.set('S'+br,`=G${br}+H${br}+I${br}+J${br}+L${br}+N${br}+P${br}+R${br}`,ST.numT);
 }
 // totali
 s.set('A'+TR,'TOTALI',ST.totLbl);s.set('B'+TR,'',ST.totLbl);s.merge(`A${TR}:B${TR}`);
 for(const c of'CDEFGHIJKLMNOPQRST')s.set(c+TR,`=SUM(${c}${F0}:${c}${FL})`,ST.tot);
 s.set('U'+TR,`=SUM(U${F0}:U${FL})`,ST.tot);s.set('V'+TR,`=SUM(V${F0}:V${FL})`,ST.totLbl);
 const LB={C:'totale',D:'IVA 4%',E:'IVA 5%',F:'IVA 10%',G:'IVA 22%',H:'non sogg.',I:'pos BAPS',J:'Satispay',K:'b.mat Arg.',L:'comm.',M:'carte Arg.',N:'comm.',O:'b.posta',P:'comm.',Q:'Conad Card',R:'buoni',S:'non incass.',T:'incassati',U:'mov.',V:'scontrini'};
 for(const[c,t]of Object.entries(LB))s.set(c+LR,t,ST.lbl);
 // sezione buoni
 s.set('C'+B1,'Buoni spesa',ST.hdr);for(const c of'DEFG')s.set(c+B1,'',ST.hdr);s.merge(`C${B1}:G${B1}`);
 s.set('H'+B1,'Buoni pasto',ST.hdr);for(const c of'IJKLMNOPQR')s.set(c+B1,'',ST.hdr);s.merge(`H${B1}:R${B1}`);
 s.set('S'+B1,'Totali',ST.hdrNI);s.set('S'+B2,'',ST.hdrNI);s.merge(`S${B1}:S${B2}`);
 s.set('A'+B2,'gg',ST.hdr);s.set('B'+B2,'Data',ST.hdr);
 const BH={C:'Mi Premio',D:'Più Valore',E:'Solo per Te',F:'altri',G:'totali',H:'Edenred elettron.',I:'Edenred carta',J:'Day',K:'note',L:'Pellegrini',M:'note',N:'Sodexo',O:'note',P:'360 Welfare',Q:'note',R:'Poste Welfare'};
 for(const[c,t]of Object.entries(BH))s.set(c+B2,t,c==='G'?ST.hdrTot:ST.hdr);
 s.set('A'+BT,'TOTALI',ST.totLbl);s.set('B'+BT,'',ST.totLbl);s.merge(`A${BT}:B${BT}`);
 for(const c of'CDEFGHIJLNPRS')s.set(c+BT,`=SUM(${c}${BF}:${c}${BL})`,ST.tot);for(const c of'KMOQ')s.set(c+BT,'',ST.tot);
 // controllo
 const CK=BT+2;s.set('B'+CK,'Controllo',ST.sub);
 s.set('C'+CK,`=IF(ROUND(S${TR}-(I${TR}+J${TR}+K${TR}+M${TR}+O${TR}+Q${TR}+S${BT}),2)=0,"Totali coerenti","ATTENZIONE: i totali non tornano")`,0,'Totali coerenti');
 if(altri.length)s.set('B'+(CK+1),'Colonna "altri" dei buoni: '+altri.map(nomeM).join(', '),ST.lbl);
 const w=[4,10,11,9,7,9,9,8,9,8,9,8,9,8,9,8,9,9,10,10,8,8];
 s.calc();const sh1=s.xml(w,{fx:2,fy:3,heights:{2:24,3:24}});

 const avv=Sheet();avv.set('A1','Note sull\'esportazione',ST.title);
 const nt=['Importi IVA inclusa, presi dalle giornate registrate nell\'app.','Le commissioni POS sono quelle scritte nelle giornate (nessuna stima).','"Totale corrisp. incassati" = corrispettivi totali − non incassati, come nel tabellone.',...avvisi];
 nt.forEach((n,i)=>avv.set('A'+(3+i),n,0));
 const sh3=avv.xml([110],{fx:0,fy:2});

 return{bytes:pack([['Corrispettivi',sh1,'$1:$3'],['Note',sh3]],'Corrispettivi '+MESI[m-1]+' '+y),avvisi}}
/* ---------- grafici nativi Excel (DrawingML) ----------
 ch = {type:'col'|'bar'|'line'|'pie', title, cat:"'Foglio'!$A$4:$A$10", catNum:bool, series:[{name, ref, color}], at:[col1,row1,col2,row2] (0-based)} */
const NSC='http://schemas.openxmlformats.org/drawingml/2006/chart',NSA='http://schemas.openxmlformats.org/drawingml/2006/main',NSR='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PAL=['E8336B','9AA9B1','0E7C86','F2A13B','5B6EE1','2BB3A0','8E5BD6','D9534F'];
function chartXml(ch){const pie=ch.type==='pie',bar=ch.type==='col'||ch.type==='bar',fill=c=>`<c:spPr><a:solidFill><a:srgbClr val="${c}"/></a:solidFill>${ch.type==='line'?`<a:ln w="28575"><a:solidFill><a:srgbClr val="${c}"/></a:solidFill></a:ln>`:''}</c:spPr>`;
 const cat=`<c:cat>${ch.catNum?`<c:numRef><c:f>${x(ch.cat)}</c:f></c:numRef>`:`<c:strRef><c:f>${x(ch.cat)}</c:f></c:strRef>`}</c:cat>`;
 const ser=ch.series.map((sr,i)=>`<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx><c:v>${x(sr.name)}</c:v></c:tx>${pie?Array.from({length:ch.n||8},(_,k)=>`<c:dPt><c:idx val="${k}"/><c:bubble3D val="0"/><c:spPr><a:solidFill><a:srgbClr val="${PAL[k%PAL.length]}"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln></c:spPr></c:dPt>`).join(''):fill(sr.color||PAL[i%PAL.length])}${bar?'<c:invertIfNegative val="0"/>':''}${ch.type==='line'?'<c:marker><c:symbol val="circle"/><c:size val="5"/></c:marker>':''}${pie?`<c:dLbls><c:numFmt formatCode="0%" sourceLinked="0"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr><c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="1"/><c:showBubbleSize val="0"/><c:showLeaderLines val="1"/></c:dLbls>`:''}${cat}<c:val><c:numRef><c:f>${x(sr.ref)}</c:f></c:numRef></c:val>${ch.type==='line'?'<c:smooth val="0"/>':''}</c:ser>`).join('');
 const axes=pie?'':`<c:catAx><c:axId val="10"/><c:scaling><c:orientation val="${ch.type==='bar'?'maxMin':'minMax'}"/></c:scaling><c:delete val="0"/><c:axPos val="${ch.type==='bar'?'l':'b'}"/>${ch.catNum?`<c:numFmt formatCode="${ch.catFmt||'d'}" sourceLinked="0"/>`:''}<c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="low"/><c:crossAx val="20"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>
<c:valAx><c:axId val="20"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${ch.type==='bar'?'b':'l'}"/><c:majorGridlines><c:spPr><a:ln w="6350"><a:solidFill><a:srgbClr val="E3E8EB"/></a:solidFill></a:ln></c:spPr></c:majorGridlines><c:numFmt formatCode="${ch.valFmt||'#,##0 €'}" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="10"/><c:crosses val="${ch.type==='bar'?'max':'autoZero'}"/><c:crossBetween val="between"/></c:valAx>`;
 const plot=pie?`<c:pieChart><c:varyColors val="1"/>${ser}<c:firstSliceAng val="0"/></c:pieChart>`:ch.type==='line'?`<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${ser}<c:marker val="1"/><c:axId val="10"/><c:axId val="20"/></c:lineChart>`:`<c:barChart><c:barDir val="${ch.type==='bar'?'bar':'col'}"/><c:grouping val="clustered"/><c:varyColors val="0"/>${ser}<c:gapWidth val="${ch.series.length>1?80:50}"/><c:axId val="10"/><c:axId val="20"/></c:barChart>`;
 return`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="${NSC}" xmlns:a="${NSA}" xmlns:r="${NSR}"><c:roundedCorners val="0"/><c:chart><c:title><c:tx><c:rich><a:bodyPr/><a:p><a:pPr><a:defRPr sz="1200" b="1"/></a:pPr><a:r><a:rPr lang="it-IT" sz="1200" b="1"/><a:t>${x(ch.title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/><c:plotArea><c:layout/>${plot}${axes}</c:plotArea>${ch.series.length>1||pie?'<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>':''}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart><c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz="900"/></a:pPr><a:endParaRPr lang="it-IT"/></a:p></c:txPr></c:chartSpace>`}
function drawingXml(chs,k0){return`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="${NSA}">${chs.map((ch,i)=>{const[c1,r1,c2,r2]=ch.at;return`<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>${c1}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r1}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>${c2}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r2}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${i+2}" name="Grafico ${k0+i+1}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${NSC}"><c:chart xmlns:c="${NSC}" xmlns:r="${NSR}" r:id="rIdC${i+1}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`}).join('')}</xdr:wsDr>`}
function pack(sheets,title){
 const W=(n,i)=>`<sheet name="${x(n)}" sheetId="${i+1}" r:id="rId${i+1}"/>`;
 const pt=sheets.map((sh,i)=>sh[2]?`<definedName name="_xlnm.Print_Titles" localSheetId="${i}">'${x(sh[0])}'!${sh[2]}</definedName>`:'').join('');
 const wb=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><bookViews><workbookView activeTab="0"/></bookViews><sheets>${sheets.map((sh,i)=>W(sh[0],i)).join('')}</sheets>${pt?`<definedNames>${pt}</definedNames>`:''}<calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>`;
 const WS='http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet',CT='application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml';
 const rels=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${sheets.map((_,i)=>`<Relationship Id="rId${i+1}" Type="${WS}" Target="worksheets/sheet${i+1}.xml"/>`).join('')}<Relationship Id="rIdS" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`;
 const ct=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>${sheets.map((_,i)=>`<Override PartName="/xl/worksheets/sheet${i+1}.xml" ContentType="${CT}"/>`).join('')}<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>`;
 const root=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>`;
 const core=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>${x(title)}</dc:title><dc:creator>Gestionale supermercato</dc:creator></cp:coreProperties>`;
const extra=[],ctx=[];let dn=0,cn=0;
 sheets.forEach((sh,i)=>{const chs=sh[3];if(!chs||!chs.length)return;dn++;const k0=cn;
  sh[1]=sh[1].replace('</worksheet>','<drawing r:id="rIdD1"/></worksheet>');
  extra.push([`xl/worksheets/_rels/sheet${i+1}.xml.rels`,`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdD1" Type="${NSR}/drawing" Target="../drawings/drawing${dn}.xml"/></Relationships>`]);
  extra.push([`xl/drawings/drawing${dn}.xml`,drawingXml(chs,k0)]);ctx.push(`<Override PartName="/xl/drawings/drawing${dn}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`);
  extra.push([`xl/drawings/_rels/drawing${dn}.xml.rels`,`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${chs.map((_,j)=>`<Relationship Id="rIdC${j+1}" Type="${NSR}/chart" Target="../charts/chart${k0+j+1}.xml"/>`).join('')}</Relationships>`]);
  chs.forEach((ch,j)=>{cn++;extra.push([`xl/charts/chart${cn}.xml`,chartXml(ch)]);ctx.push(`<Override PartName="/xl/charts/chart${cn}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`)})});
 const ct2=ct.replace('</Types>',ctx.join('')+'</Types>');
 return zip([['[Content_Types].xml',ct2],['_rels/.rels',root],['docProps/core.xml',core],['xl/workbook.xml',wb],['xl/_rels/workbook.xml.rels',rels],['xl/styles.xml',STYLES],...sheets.map((sh,i)=>[`xl/worksheets/sheet${i+1}.xml`,sh[1]]),...extra])}
const api={build,zip,crc32,Sheet,pack,ST,col,MESI};
if(typeof module!=='undefined')module.exports=api;else window.Tabellone=api;
})();
