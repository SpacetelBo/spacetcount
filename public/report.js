/* SPACECOUNT – formatted Excel report. Used for both "Download Excel" and the back-office email. */
const ORDER=["Missing","Overage","Matched"];
const IDKIND=v=>String(v).length<=16?"imei":"iccid";            // IMEI = 14-16 digits, ICCID = 18-22 digits
const splitIds=ids=>{const o={imei:[],iccid:[]};ids.forEach(i=>o[IDKIND(i)].push(i));return o};
const reportRows=d=>[...d.rows].sort((a,b)=>ORDER.indexOf(a.status)-ORDER.indexOf(b.status)||String(a.product).localeCompare(String(b.product)));
const counts=rows=>Object.fromEntries(ORDER.map(s=>[s,rows.filter(r=>r.status===s).length]));
const NOT_IN_INV="Not in store inventory";
const localDay=ts=>{const t=new Date(ts||Date.now()),p=n=>String(n).padStart(2,"0");return `${t.getFullYear()}-${p(t.getMonth()+1)}-${p(t.getDate())}`};
const reportName=d=>`HardCount_${d.store}_${localDay(d.ts)}${(d.rev||1)>1?"_Recount"+d.rev:""}.xlsx`;

/* ── display helpers shared by the web page and the Excel file ── */
const short=s=>String(s??"").replace(/\b(?:8022\d)?(\d{3}):\s*(?:Spacetel\s+LLC\s*-\s*)?/gi,"$1 - ");   // "346: Spacetel LLC - Petaluma" -> "346 - Petaluma"
const cleanNote=n=>short(n).replace(/\s*\(column\s*"[^"]*"\)/gi,"");                                 // also drops the (column "…") noise
const dash=v=>!v||v==="Not in ABO"?"–":v;                                                          // empty / repeated "Not in ABO" -> dash
const COLORS={Missing:{dark:"B91C1C",tint:"FEE2E2"},Overage:{dark:"B45309",tint:"FEF3C7"},Matched:{dark:"15803D",tint:"DCFCE7"}};

async function buildWorkbook(d,X=ExcelJS){
  const rows=reportRows(d),n=counts(rows),wb=new X.Workbook(),store=short(d.name);
  wb.creator="SPACECOUNT";wb.created=new Date();
  const line={style:"thin",color:{argb:"FF8C96A5"}},box={top:line,left:line,bottom:line,right:line};
  const fill=c=>({type:"pattern",pattern:"solid",fgColor:{argb:"FF"+c}});
  const white={bold:true,color:{argb:"FFFFFFFF"},size:11},C=COLORS;
  const NAVY="14233B",GREY="E3E9F2";
  const lines=(s,w)=>String(s||"").split("\n").reduce((a,p)=>a+Math.max(1,Math.ceil(p.length/w)),0);
  const type=(d.rev||1)>1?`Recount #${d.rev}`:"Initial count";
  const margins={left:.25,right:.25,top:.4,bottom:.4,header:.2,footer:.2};

  /* ───────── Sheet 1: Hard Count ───────── */
  const hasBO=rows.some(r=>r.bo);                                  // BO Comments are added by admins only, so the column shows only when used
  const hasManual=rows.some(r=>r.act||r.adate||r.rcpt||r.ctn);      // activation details are entered in the web page, never in Excel
  const ws=wb.addWorksheet("Hard Count",{views:[{state:"frozen",ySplit:3,showGridLines:false}],properties:{tabColor:{argb:"FF"+NAVY}},
    pageSetup:{orientation:"landscape",fitToPage:true,fitToWidth:1,fitToHeight:0,paperSize:1,printTitlesRow:"3:3",margins}});
  const cols=[["S.No",6],["Result",11],["IMEI 1",17],["IMEI 2",17],["ICCID",23],["Product Name",32],["Vendor SKU",13],["Location",27],["Findings (Order / Zoho Transfer History)",56],["Manager Comments",28],
    ...(hasManual?[["Activation Status",15],["Active Date",13],["Receipt ID",15],["CTN Number",15]]:[]),...(hasBO?[["BO Comments",28]]:[])];
  cols.forEach(([,w],i)=>ws.getColumn(i+1).width=w);
  const NC=cols.length;

  ws.mergeCells(1,1,1,NC);let t=ws.getCell(1,1);
  t.value="SPACECOUNT  –  Hard Count Results";t.font={...white,size:16};t.fill=fill(NAVY);t.alignment={vertical:"middle",indent:1};ws.getRow(1).height=32;
  ws.mergeCells(2,1,2,NC);t=ws.getCell(2,1);
  t.value=`Store: ${store}     |     Date: ${d.at}     |     Counted by: ${d.by||""}     |     ${type}     |     Scans: ${d.scanned}     |     Matched: ${n.Matched}     Missing: ${n.Missing}     Overage: ${n.Overage}`;
  t.font={bold:true,size:11,color:{argb:"FF"+NAVY}};t.fill=fill(GREY);t.alignment={vertical:"middle",indent:1};ws.getRow(2).height=24;

  const hr=ws.getRow(3);hr.height=32;
  cols.forEach(([h],i)=>{const c=hr.getCell(i+1);c.value=h;c.font=white;c.fill=fill(NAVY);c.border=box;c.alignment={vertical:"middle",horizontal:"center",wrapText:true}});

  rows.forEach((r,i)=>{
    const row=ws.getRow(4+i),{imei,iccid}=splitIds(r.ids),k=C[r.status];
    const find=(r.notes||[]).map(x=>"• "+cleanNote(x)).join("\n"),prod=r.product||(r.status==="Overage"?NOT_IN_INV:"");
    const sku=dash(r.sku),loc=r.loc?dash(short(r.loc)):"–";
    const dt=/^\d{4}-\d\d-\d\d$/.test(r.adate||"")?new Date(r.adate+"T00:00:00Z"):null;
    const v=[i+1,r.status,imei[0]||"",imei.slice(1).join("\n"),iccid.join("\n"),prod,sku,loc,find,r.mgr||"",...(hasManual?[r.act||"",dt,r.rcpt||"",r.ctn||""]:[]),...(hasBO?[r.bo||""]:[])];
    v.forEach((val,j)=>{
      const c=row.getCell(j+1);c.value=val===""?null:val;c.border=box;c.font={size:10};
      c.alignment={vertical:"middle",wrapText:true,horizontal:[0,1,6,10,11].includes(j)?"center":"left"};
      c.fill=fill(k.tint);
      if([2,3,4].includes(j))c.font={size:10,name:"Consolas"};
      if([2,3,4,12,13].includes(j))c.numFmt="@";                   // keep long IMEI / ICCID / receipt numbers as text
    });
    const rc=row.getCell(2);rc.fill=fill(k.dark);rc.font={...white,size:10};
    if(hasManual){
      row.getCell(12).numFmt="mm/dd/yyyy";
      if(r.act==="Active"){const c=row.getCell(11);c.fill=fill("BBF7D0");c.font={bold:true,size:10,color:{argb:"FF166534"}}}
      if(r.act==="Not Active"){const c=row.getCell(11);c.fill=fill("FECACA");c.font={bold:true,size:10,color:{argb:"FF991B1B"}}}
    }
    row.height=Math.max(21,Math.max(lines(find,58),lines(prod,32),lines(loc,27),lines(r.mgr,28),lines(r.bo,28),imei.length>2?imei.length-1:1,iccid.length)*13.5+7);
  });
  ws.autoFilter={from:{row:3,column:1},to:{row:3+Math.max(rows.length,1),column:NC}};

  /* ───────── Sheet 2: Summary ───────── */
  const sm=wb.addWorksheet("Summary",{views:[{showGridLines:false}],properties:{tabColor:{argb:"FF15803D"}},pageSetup:{orientation:"portrait",fitToPage:true,fitToWidth:1,fitToHeight:0,paperSize:1,margins}});
  [44,14,14,14,14].forEach((w,i)=>sm.getColumn(i+1).width=w);
  sm.mergeCells("A1:E1");t=sm.getCell("A1");t.value="SPACECOUNT  –  Summary";t.font={...white,size:16};t.fill=fill(NAVY);t.alignment={vertical:"middle",indent:1};sm.getRow(1).height=32;
  let r=3;
  const kv=(k,v)=>{sm.mergeCells(r,2,r,5);const a=sm.getCell(r,1),b=sm.getCell(r,2);a.value=k;b.value=v;a.font={bold:true,size:11};a.fill=fill(GREY);
    b.alignment={horizontal:"left",vertical:"middle"};[a,b,sm.getCell(r,3),sm.getCell(r,4),sm.getCell(r,5)].forEach(c=>c.border=box);r++};
  const sys=rows.filter(x=>x.status!=="Overage").length;
  const done=rows.filter(x=>x.status!=="Matched"),act=s=>done.filter(x=>x.act===s).length;
  kv("Store",store);kv("Count date",d.at);kv("Counted by",d.by||"");kv("Count type",type);kv("Total scans",d.scanned);kv("Items in system inventory",sys);
  r++;
  const band=txt=>{sm.mergeCells(r,1,r,5);const c=sm.getCell(r,1);c.value=txt;c.font=white;c.fill=fill(NAVY);c.alignment={vertical:"middle",indent:1};sm.getRow(r).height=22;r++};
  band("Result summary");
  ORDER.slice().reverse().forEach(s=>{const a=sm.getCell(r,1),b=sm.getCell(r,2);a.value=s;b.value=n[s];a.font=white;a.fill=fill(C[s].dark);b.fill=fill(C[s].tint);b.font={bold:true};b.alignment={horizontal:"center"};a.border=b.border=box;r++});
  if(hasManual){r++;band("Activation check (Missing + Overage items)");
    [["Active",act("Active")],["Not Active",act("Not Active")],["Not yet checked",done.filter(x=>!x.act).length]].forEach(([k,v])=>{
      const a=sm.getCell(r,1),b=sm.getCell(r,2);a.value=k;b.value=v;a.font={bold:true};a.fill=fill(GREY);b.font={bold:true};b.alignment={horizontal:"center"};a.border=b.border=box;r++})}
  r++;band("By product");
  ["Product Name","In System","Matched","Missing","Overage"].forEach((h,i)=>{const c=sm.getCell(r,i+1);c.value=h;c.font=white;c.fill=fill(NAVY);c.border=box;c.alignment={horizontal:i?"center":"left",vertical:"middle",wrapText:true}});r++;
  const by={};rows.forEach(x=>{const p=x.product||NOT_IN_INV,o=by[p]??={s:0,m:0,x:0,o:0};if(x.status==="Overage")o.o++;else{o.s++;x.status==="Matched"?o.m++:o.x++}});
  const first=r;
  Object.entries(by).sort((a,b)=>a[0].localeCompare(b[0])).forEach(([p,o])=>{
    [p,o.s,o.m,o.x,o.o].forEach((val,i)=>{const c=sm.getCell(r,i+1);c.value=val;c.border=box;c.font={size:10};c.alignment={horizontal:i?"center":"left",vertical:"middle",wrapText:true};
      if(i===3&&o.x)c.fill=fill(C.Missing.tint);if(i===4&&o.o)c.fill=fill(C.Overage.tint)});r++});
  if(r>first){const tot=Object.values(by).reduce((a,o)=>[a[0]+o.s,a[1]+o.m,a[2]+o.x,a[3]+o.o],[0,0,0,0]);
    ["Total",...tot].forEach((val,i)=>{const c=sm.getCell(r,i+1);c.value=val;c.font={bold:true};c.fill=fill(GREY);c.border=box;c.alignment={horizontal:i?"center":"left"}})}

  return wb.xlsx.writeBuffer();
}
