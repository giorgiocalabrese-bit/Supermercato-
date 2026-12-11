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
const ST={txt:1,title:2,hdr:3,hdrNI:4,hdrTot:5,num:6,date:7,day:8,tot:9,totLbl:10,lbl:11,int:12,numT:13,hdrB:14,sub:15,pct:16};
function Sheet(){const rows={},merges=[];return{
 set(ref,v,s){const m=/^([A-Z]+)(\d+)$/.exec(ref);(rows[+m[2]]=rows[+m[2]]||{})[ci(m[1])]={v,s}},
 merge(r){merges.push(r)},
 xml(widths,opt){let d='';const rk=Object.keys(rows).map(Number).sort((a,b)=>a-b);
  for(const r of rk){const cs=rows[r],ks=Object.keys(cs).map(Number).sort((a,b)=>a-b);d+=`<row r="${r}"${opt.heights&&opt.heights[r]?` ht="${opt.heights[r]}" customHeight="1"`:''}>`;
   for(const c of ks){const{v,s}=cs[c],ref=col(c)+r,st=s?` s="${s}"`:'';
    if(v==null||v==='')d+=`<c r="${ref}"${st}/>`;
    else if(typeof v==='number')d+=`<c r="${ref}"${st}><v>${v}</v></c>`;
    else if(v[0]==='=')d+=`<c r="${ref}"${st}><f>${x(v.slice(1))}</f></c>`;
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
<cellXfs count="17">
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
 s.set('C'+CK,`=IF(ROUND(S${TR}-(I${TR}+J${TR}+K${TR}+M${TR}+O${TR}+Q${TR}+S${BT}),2)=0,"Totali coerenti","ATTENZIONE: i totali non tornano")`,0);
 if(altri.length)s.set('B'+(CK+1),'Colonna "altri" dei buoni: '+altri.map(nomeM).join(', '),ST.lbl);
 const w=[4,10,11,9,7,9,9,8,9,8,9,8,9,8,9,8,9,9,10,10,8,8];
 const sh1=s.xml(w,{fx:2,fy:3,heights:{2:24,3:24}});

 // foglio 2: reparti e scontrini
 const rep=cfg.reparti||[],t=Sheet(),RC=rep.length,cT=2+RC,cC=cT+1,cD=cC+1,cS=cD+1,cM=cS+1;
 t.set('A1',(ditta||'Ditta Calabrese Giovanni')+' · Vendite per reparto · '+MESI[m-1]+' '+y,ST.title);
 t.set('A3','gg',ST.hdr);t.set('B3','Data',ST.hdr);
 rep.forEach((r,i)=>t.set(col(2+i)+'3',r.nome+(r.fresco?' (fresco)':''),ST.hdr));
 t.set(col(cT)+'3','Totale reparti',ST.hdrTot);t.set(col(cC)+'3','Corrispettivi',ST.hdr);t.set(col(cD)+'3','Differenza',ST.hdr);t.set(col(cS)+'3','Scontrini',ST.hdr);t.set(col(cM)+'3','Scontrino medio',ST.hdr);
 for(let d=1;d<=N;d++){const r=3+d,id=`${ym}-${String(d).padStart(2,'0')}`,g=giorni[id]||{};
  t.set('A'+r,d,ST.day);t.set('B'+r,`=DATE(${y},${m},A${r})`,ST.date);
  rep.forEach((rp,i)=>t.set(col(2+i)+r,eu((g.rep||{})[rp.id]),ST.num));
  t.set(col(cT)+r,RC?`=SUM(C${r}:${col(1+RC)}${r})`:0,ST.numT);
  t.set(col(cC)+r,`='${'Corrispettivi'}'!C${F0+d-1}`,ST.num);
  t.set(col(cD)+r,`=${col(cT)}${r}-${col(cC)}${r}`,ST.num);
  t.set(col(cS)+r,g.scontrini||null,ST.int);
  t.set(col(cM)+r,`=IF(${col(cS)}${r}>0,${col(cC)}${r}/${col(cS)}${r},"")`,ST.num)}
 const tr=4+N;t.set('A'+tr,'TOTALI',ST.totLbl);t.set('B'+tr,'',ST.totLbl);t.merge(`A${tr}:B${tr}`);
 for(let c=2;c<=cS;c++)t.set(col(c)+tr,`=SUM(${col(c)}4:${col(c)}${3+N})`,ST.tot);
 t.set(col(cM)+tr,`=IF(${col(cS)}${tr}>0,${col(cC)}${tr}/${col(cS)}${tr},"")`,ST.tot);
 const qr=tr+1;t.set('B'+qr,'quota',ST.lbl);rep.forEach((r,i)=>t.set(col(2+i)+qr,`=IF($${col(cT)}$${tr}>0,${col(2+i)}${tr}/$${col(cT)}$${tr},"")`,ST.pct));
 const sh2=t.xml([4,10,...rep.map(()=>11),11,11,9,9,9],{fx:2,fy:3,heights:{3:30}});

 const avv=Sheet();avv.set('A1','Note sull\'esportazione',ST.title);
 const nt=['Importi IVA inclusa, presi dalle giornate registrate nell\'app.','Le commissioni POS sono quelle scritte nelle giornate (nessuna stima).','"Totale corrisp. incassati" = corrispettivi totali − non incassati, come nel tabellone.',...avvisi];
 nt.forEach((n,i)=>avv.set('A'+(3+i),n,0));
 const sh3=avv.xml([110],{fx:0,fy:2});

 const nomeF=(MESI[m-1]+' '+y);
 const wb=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><bookViews><workbookView activeTab="0"/></bookViews><sheets><sheet name="Corrispettivi" sheetId="1" r:id="rId1"/><sheet name="Reparti" sheetId="2" r:id="rId2"/><sheet name="Note" sheetId="3" r:id="rId3"/></sheets><definedNames><definedName name="_xlnm.Print_Titles" localSheetId="0">Corrispettivi!$1:$3</definedName></definedNames><calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>`;
 const rels=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet3.xml"/><Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`;
 const ct=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet3.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>`;
 const root=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>`;
 const core=`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>Corrispettivi ${x(nomeF)}</dc:title><dc:creator>Gestionale supermercato</dc:creator></cp:coreProperties>`;
 return{bytes:zip([['[Content_Types].xml',ct],['_rels/.rels',root],['docProps/core.xml',core],['xl/workbook.xml',wb],['xl/_rels/workbook.xml.rels',rels],['xl/styles.xml',STYLES],['xl/worksheets/sheet1.xml',sh1],['xl/worksheets/sheet2.xml',sh2],['xl/worksheets/sheet3.xml',sh3]]),avvisi}}
const api={build,zip,crc32};
if(typeof module!=='undefined')module.exports=api;else window.Tabellone=api;
})();
