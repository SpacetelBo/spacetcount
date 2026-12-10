const $=s=>document.querySelector(s),$$=s=>document.querySelectorAll(s),app=$("#app");
const esc=s=>String(s??"").replace(/[&<>"']/g,c=>`&#${c.charCodeAt(0)};`);
let me=JSON.parse(sessionStorage.me||"null"),meta,stores={};
const say=(t,keep)=>{$("#msg").textContent=t;clearTimeout(say.t);if(!keep)say.t=setTimeout(()=>$("#msg").textContent="",6000)};
async function api(action,o={}){
  const r=await fetch("/api",{method:"POST",body:JSON.stringify({action,token:me?.token,...o})});
  const j=await r.json().catch(()=>({error:"Server error "+r.status}));
  if(!r.ok){if(r.status===401&&me)logout();say(j.error);throw Error(j.error)}
  return j;
}
const get=async key=>(await api("get",{key})).data,put=(key,data)=>api("put",{key,data});
window.onunhandledrejection=e=>say(e.reason?.message||"Something went wrong.");
function logout(){sessionStorage.clear();me=null;login()}
function login(){
  app.innerHTML=`<section id="login"><h1>SPACECOUNT</h1><form><input id="n" placeholder="Admin email or username" required><input id="c" type="password" placeholder="Password or access code" required><button>Sign in</button></form><p class="row" style="justify-content:center"><a href="#" id="su">Create admin account</a> · <a href="#" id="fp">Forgot password</a></p></section>`;
  $("form").onsubmit=async e=>{e.preventDefault();enter(await api("login",{name:$("#n").value.trim(),code:$("#c").value}))};
  $("#su").onclick=e=>{e.preventDefault();codeScreen("signup")};
  $("#fp").onclick=e=>{e.preventDefault();codeScreen("reset")};
}
const enter=session=>{me=session;sessionStorage.me=JSON.stringify(me);start()};
function codeScreen(mode){
  const su=mode==="signup";
  app.innerHTML=`<section id="login"><h1>SPACECOUNT</h1><h3 style="text-align:center">${su?"Create admin account":"Reset admin password"}</h3>
<form id="f1">${su?'<input id="an" placeholder="Your name" required>':""}<input id="ae" type="email" placeholder="Email" required><input id="ap" type="password" minlength="8" placeholder="${su?"Choose a password":"New password"} (min 8 characters)" required><button>Send code to back office</button></form>
<form id="f2" hidden><p>A 6-digit code was emailed to the back office. Ask them for the code and enter it here. It expires in 15 minutes.</p><input id="ac" inputmode="numeric" maxlength="6" placeholder="6-digit code" required><button>Verify and sign in</button></form>
<p style="text-align:center"><a href="#" id="bk">Back to sign in</a></p></section>`;
  $("#bk").onclick=e=>{e.preventDefault();login()};
  $("#f1").onsubmit=async e=>{e.preventDefault();const b=e.submitter||e.target.querySelector("button");b.disabled=true;
    try{await api("codeRequest",{mode,name:su?$("#an").value.trim():undefined,email:$("#ae").value.trim(),password:$("#ap").value});$("#f1").hidden=true;$("#f2").hidden=false;$("#ac").focus()}finally{b.disabled=false}};
  $("#f2").onsubmit=async e=>{e.preventDefault();enter(await api("codeVerify",{email:$("#ae").value.trim(),code:$("#ac").value.trim()}))};
}
async function start(tab){
  meta=await get("meta")||{years:[2024,2025,2026],files:{}};
  stores=meta.files.tree?await get("d/tree/"+meta.files.tree.v):{};
  const admin=me.role==="admin",tabs=me.role==="admin"?{"Aged inventory":aged,History:history_,Audit:audit,Reports:reports,Users:users}:{Count:audit,History:history_};
  app.innerHTML=`<header><b>SPACECOUNT</b>${me.photo?`<img class="av" src="${esc(me.photo)}">`:""}<span>${esc(me.name)}</span>${Object.keys(tabs).map(t=>`<button class="q" data-t="${t}">${t}</button>`).join("")}<button class="q" id="out">Sign out</button></header><main></main>`;
  $("#out").onclick=logout;
  $$("[data-t]").forEach(b=>b.onclick=()=>tabs[b.dataset.t]());
  admin?(tab||aged)():audit();
}
const sid=s=>{s=String(s??"").trim();return (s.match(/^8022\d(\d{3})\b/)||s.match(/^(\d{3})\b/)||[])[1]||""};
const label=id=>short(stores[id]?.name||id);
const place=v=>stores[sid(v)]?label(sid(v)):short(String(v||"unknown"));
const ids=v=>String(v??"").match(/\d{14,22}/g)||[];
/* SIM rule: of all SIM kits, only these 4 models (5 SKUs) are counted. Phones and other products are not affected. */
const SIM_SKU={SSGN4012:"BYOD pSIM Kit 5GSA (AR)",SSGN4011:"BYOD 3-in-1 SIM Kit (AR)",SSGN4002:"Universal SIM Card Kit",SSGN4009:"BYOD All-in-One SIM Kit",SSGN4003:"Universal SIM Card Kit"};
const norm=s=>String(s||"").toLowerCase().replace(/[^a-z0-9]/g,"");
const SIM_NAMES=new Set(Object.values(SIM_SKU).map(norm));
const SIM_BY_NAME=Object.entries(SIM_SKU).reduce((o,[k,n])=>{(o[norm(n)]??=[]).push(k);return o},{});
const isSim=x=>(x.i.length&&x.i.every(v=>v.length>16))||/sim\s*(kit|card)|\besim\b|\bpsim\b/i.test(x.p||"");
const keepItem=x=>!isSim(x)||!!SIM_SKU[String(x.k||"").trim().toUpperCase()]||SIM_NAMES.has(norm(x.p));
const skuOf=x=>x.k||(SIM_BY_NAME[norm(x.p)]||[]).join(" / ");
const book=async f=>XLSX.read(await f.arrayBuffer(),{dense:true});
const grid=ws=>XLSX.utils.sheet_to_json(ws,{header:1,raw:false,defval:""});
function table(wb,need){
  for(const n of wb.SheetNames){
    const a=grid(wb.Sheets[n]),i=a.slice(0,15).findIndex(r=>need.every(h=>r.map(c=>String(c).trim()).includes(h)));
    if(i>=0)return {h:a[i].map(c=>String(c).trim()),rows:a.slice(i+1)};
  }
  throw Error("Wrong file. Missing columns: "+need.join(", "));
}
const TYPES={orders:"Order History",serial:"Serial Number Enquiry",zoho:"Zoho Transfer",returns:"Returns Detail"};
async function parse(type,file){
  const wb=await book(file),parts={};let n=0;
  if(type==="tree"){
    const t={};
    for(const s of ["ALL STORES","STORE DIRECTORY"]){
      if(!wb.Sheets[s])continue;
      for(const r of XLSX.utils.sheet_to_json(wb.Sheets[s],{raw:false,defval:""})){
        const id=String(r["Store ID"]).trim();if(!/^\d{3}$/.test(id))continue;
        const o=t[id]??={uid:r.UID,name:r.Location||r["Location(Stores)"]};
        o.rm=r["Regional Manager"]||o.rm;o.am=r["Area Manager"]||r.AM||o.am;o.email=r["AM Email"]||o.email;
      }
    }
    if(!Object.keys(t).length)throw Error("No STORE DIRECTORY or ALL STORES rows found.");
    return {one:t,n:Object.keys(t).length};
  }
  const {h,rows}=table(wb,{serial:["Order Number","IMEI","SIM"],orders:["Order Number","Ship To Code"],zoho:["Original Location","Receiving Location"]}[type]);
  const c=x=>h.findIndex(v=>v===x),add=(id,val)=>((parts[id.slice(-2)]??={})[id]??=[]).push(val);
  if(type==="orders"){const o={};for(const r of rows){const k=r[c("Order Number")];if(k){o[k]=[r[c("Ship To Code")],r[c("Order Date")],r[c("Order Status")]];n++}}return {one:o,n}}
  for(const r of rows){
    if(type==="serial")new Set(["Tag#","ESN or MEID","IMEI","SIM"].flatMap(x=>ids(r[c(x)]))).forEach(id=>add(id,[r[c("Order Number")],r[c("Shipment Date")]]));
    else h.forEach((col,i)=>{if(col!=="ZOHO_LINK_ID")for(const id of new Set(ids(r[i])))add(id,[r[c("Original Location")],r[c("Receiving Location")],r[c("Added Time")],col,r[c("ZOHO_LINK_ID")]])});
    n++;
  }
  return {parts,n};
}
async function save(slot,info){
  const old=meta.files[slot];
  info?meta.files[slot]=info:delete meta.files[slot];
  await put("meta",meta);
  for(const ov of [old?.v,old?.p].filter(Boolean))await api("del",{key:`d/${slot}/${ov}/`}),await api("del",{key:`d/${slot}/${ov}`});
  say(info?"Saved and locked.":"Deleted.");
}
const info=(v,file,n)=>({v,name:file.name,at:new Date().toLocaleString(),n});
async function upload(slot,type,file){
  say("Reading "+file.name+"… large files take a minute.",1);
  await new Promise(r=>setTimeout(r,50));
  const p=await parse(type,file),v=Date.now();
  if(p.one)await put(`d/${slot}/${v}`,p.one);
  else{const e=Object.entries(p.parts);for(let i=0;i<e.length;i+=5){say(`Saving ${Math.round(i/e.length*100)}%`,1);await Promise.all(e.slice(i,i+5).map(([k,d])=>put(`d/${slot}/${v}/${k}`,d)))}}
  await save(slot,info(v,file,p.n));
}
const slotRow=(slot,title,input=true)=>{const f=meta.files[slot];return `<tr><th>${title}</th><td>${f?`🔒 ${esc(f.name)}<br>${f.n} rows, ${f.at}`:"Not uploaded"}</td><td>${input?`<input type="file" accept=".xlsx,.xls,.csv" data-s="${slot}">`:""}${f?` <button class="stop" data-d="${slot}">Delete</button>`:""}</td></tr>`};
function bind(redraw){
  $$("[data-s]").forEach(i=>i.onchange=async()=>{const s=i.dataset.s;if(meta.files[s]&&!confirm("Replace the locked file?"))return redraw();await upload(s,s.split("/").pop(),i.files[0]);await start(redraw)});
  $$("[data-d]").forEach(b=>b.onclick=async()=>{if(confirm("Delete this file?")){await save(b.dataset.d,null);redraw()}});
}
const hiddenYears=()=>new Set(JSON.parse(localStorage.getItem("hiddenYears")||"[]").map(String));
function reports(){
  const hid=hiddenYears(),yrs=meta.years.map(String),allHidden=yrs.every(y=>hid.has(y));
  const block=y=>{
    const got=["orders","serial","zoho"].filter(t=>meta.files[`${y}/${t}`]).length;
    if(hid.has(String(y)))return `<section><div class="row"><h3 style="margin:0 auto 0 0">${y}</h3><span class="muted">${got} of 3 files uploaded</span><button class="q" data-hy="${y}">Show</button></div></section>`;
    return `<section><div class="row"><h3 style="margin:0 auto 0 0">${y}</h3><button class="q" data-hy="${y}">Hide</button></div><table>${Object.entries(TYPES).map(([t,n])=>t==="returns"?`<tr><th>${n}</th><td colspan="2">To be added once a sample is shared</td></tr>`:slotRow(`${y}/${t}`,n)).join("")}</table></section>`;
  };
  $("main").innerHTML=`<section><h3>Calling tree</h3><table>${slotRow("tree","Spacetel Calling Tree")}</table></section><div class="row"><button class="q" id="hy-all">${allHidden?"Show all years":"Hide all years"}</button></div>${meta.years.map(block).join("")}<button id="yr">Add year ${Math.max(...meta.years)+1}</button>`;
  bind(reports);
  const setHid=h=>{localStorage.setItem("hiddenYears",JSON.stringify([...h]));reports()};
  $$("[data-hy]").forEach(b=>b.onclick=()=>{const h=hiddenYears(),y=b.dataset.hy;h.has(y)?h.delete(y):h.add(y);setHid(h)});
  $("#hy-all").onclick=()=>setHid(allHidden?new Set():new Set(yrs));
  $("#yr").onclick=async()=>{meta.years.push(Math.max(...meta.years)+1);await put("meta",meta);reports()};
}
const ago=t=>{const m=Math.max(0,Math.round((Date.now()-t)/6e4));return m<1?"just now":m<60?m+" min ago":m<1440?Math.floor(m/60)+" h "+m%60+" min ago":Math.floor(m/1440)+" d ago"};
const STALE=3*36e5;   /* inventory older than 3 hours is flagged */
function storeCard(s){
  if(!s)return "";
  const t=stores[s]||{},f=meta.files["aged/"+s],old=f&&Date.now()-f.v>STALE,cls=!f?"no":old?"warn":"";
  return `<div class="sc ${cls}"><div class="sc-h"><div><div class="sc-n">${esc(short(t.name||s))}</div><div class="sc-s">Store ${esc(s)}${t.uid?` · UID ${esc(t.uid)}`:""}</div></div><span class="pill ${cls}">${!f?"No inventory yet":old?"Inventory is old":"Inventory up to date"}</span></div>
<div class="sc-g"><div><small>Area Manager</small><b>${esc(t.am||"–")}</b>${t.email?`<br><span>${esc(t.email)}</span>`:""}</div><div><small>Regional Manager</small><b>${esc(t.rm||"–")}</b></div><div><small>Aged inventory</small><b>${f?f.n+" items":"–"}</b></div><div><small>Last updated</small><b>${f?esc(f.at):"–"}</b>${f?`<br><span>${ago(f.v)}</span>`:""}</div></div>
${!f?`<div class="sc-m">Waiting for the admin to upload the Aged Inventory report.</div>`:old?`<div class="sc-m">This inventory was updated ${ago(f.v)}. Ask the admin to refresh the Aged report if stock has moved since.</div>`:""}</div>`;
}
const options=()=>'<option value="">Select location</option>'+Object.keys(stores).sort().map(i=>`<option value="${i}">${esc(short(stores[i].name))} (${esc(stores[i].uid)})${meta.files["aged/"+i]?" ✓":""}</option>`).join("");
function aged(){
  const sids=Object.keys(meta.files).filter(k=>k.startsWith("aged/")).map(k=>k.slice(5)).sort();
  const newest=sids.reduce((m,i)=>Math.max(m,meta.files["aged/"+i].v),0),lastF=newest&&meta.files["aged/"+sids.find(i=>meta.files["aged/"+i].v===newest)];
  $("main").innerHTML=`<section><h3>Aged inventory</h3><p>Upload the Aged Inventory report for <b>all stores</b> every 1 to 2 hours. Counters then pick their store and start counting straight away. A file with only one store also works and updates just that store.</p><div class="row"><input type="file" id="f" accept=".xlsx,.xls,.csv"></div>
<p class="muted">${lastF?`Last update: ${esc(lastF.at)} (${ago(newest)}), file ${esc(lastF.name)}, ${sids.length} stores.`:"No aged inventory uploaded yet."} ${meta.files.idx?`All-stores lookup: ${meta.files.idx.n} items, updated ${esc(meta.files.idx.at)}.`:"All-stores lookup is empty. Upload the all-stores aged report once."}</p></section>
<section><h3>Stores with inventory (${sids.length})</h3>${sids.length?`<table><tr><th>Store</th><th>Items</th><th>Last updated</th><th>Age</th><th></th></tr>${sids.map(i=>{const f=meta.files["aged/"+i],o=Date.now()-f.v>STALE;return `<tr><td>${esc(label(i))}</td><td>${f.n}</td><td>${esc(f.at)}</td><td class="${o?"old":""}">${ago(f.v)}</td><td><button class="stop" data-d="aged/${i}">Delete</button></td></tr>`}).join("")}</table>`:"<p class=\"muted\">Nothing yet.</p>"}</section>`;
  bind(aged);
  $("#f").onchange=async e=>{
    const file=e.target.files[0];e.target.value="";if(!file)return;
    say("Reading file… large files take a minute.",1);await new Promise(r=>setTimeout(r,50));
    const {h,rows}=table(await book(file),["Location Name","IMEI 1","IMEI 2","ICCID","Status"]),c=n=>h.indexOf(n);
    const sc=h.findIndex(x=>/vendor.*sku/i.test(x))>=0?h.findIndex(x=>/vendor.*sku/i.test(x)):h.findIndex(x=>/sku/i.test(x));
    const mk=r=>({p:String(r[c("Product Name")]||"").trim(),k:sc>=0?String(r[sc]||"").trim():"",l:String(r[c("Location Name")]||"").trim(),i:[...new Set(["IMEI 1","IMEI 2","ICCID"].flatMap(x=>ids(r[c(x)])))]});
    const avail=r=>String(r[c("Status")]).trim().toUpperCase()==="AVAILABLE";
    const locs=new Set(rows.map(r=>sid(r[c("Location Name")])).filter(Boolean));
    if(!locs.size)return alert("No recognised store found in the Location Name column.");
    const multi=locs.size>1,by={},sh={};let total=0,skipped=0;
    for(const s of locs)by[s]=[];
    for(const r of rows){
      if(!avail(r))continue;const s=sid(r[c("Location Name")]);if(!s)continue;
      const x=mk(r);if(!x.i.length)continue;
      if(!keepItem(x)){skipped++;continue}
      by[s].push(x);total++;
      if(multi)for(const id of x.i)(sh[id.slice(-2)]??={})[id]=[x.p,skuOf(x),x.l];
    }
    if(!multi&&!by[[...locs][0]].length)return alert("No AVAILABLE serialized items for this store.");
    meta=await get("meta")||meta;
    const v=Date.now(),inf=info(v,file,0),ent=Object.entries(by);
    for(let i=0;i<ent.length;i+=6){say(`Saving stores ${Math.round(i/ent.length*100)}%`,1);await Promise.all(ent.slice(i,i+6).map(([s,items])=>put(`d/aged/${s}/${v}`,items)))}
    let idxInfo=null;
    if(multi){const e=Object.entries(sh);for(let i=0;i<e.length;i+=6){say(`Saving all-stores lookup ${Math.round(i/e.length*100)}%`,1);await Promise.all(e.slice(i,i+6).map(([k,d])=>put(`d/idx/${v}/${k}`,d)))}idxInfo={...inf,n:total}}
    /* switch every store to the new version with ONE meta write; keep the previous version so counts in progress are not broken */
    const trash=[],oldIdx=meta.files.idx;
    for(const [s,items] of ent){const o=meta.files["aged/"+s];meta.files["aged/"+s]={...inf,n:items.length,p:o?.v};if(o?.p)trash.push(`d/aged/${s}/${o.p}`)}
    if(idxInfo)meta.files.idx={...idxInfo,p:oldIdx?.v};
    await put("meta",meta);
    for(let i=0;i<trash.length;i+=150)await api("delKeys",{keys:trash.slice(i,i+150)});
    if(idxInfo&&oldIdx?.p)await api("del",{key:`d/idx/${oldIdx.p}/`});
    say(`Updated ${ent.length} store${ent.length>1?"s":""}, ${total} items.${multi?" All-stores lookup updated.":" Single-store file: the all-stores lookup was not changed."}${skipped?` ${skipped} other SIM items were skipped.`:""}`,1);
    aged();
  };
}
async function users(){
  const l=(await api("users")).data,al=(await api("admins")).data;let edit={};
  $("main").innerHTML=`<section><h3 id="h">Add user</h3><div class="row"><input id="un" placeholder="Name"><input id="uc" placeholder="Access code"><input id="up" type="file" accept="image/*"><button id="us">Save user</button></div></section><section><table>${l.map((u,i)=>`<tr><td>${u.photo?`<img class="av" src="${esc(u.photo)}">`:""}</td><td>${esc(u.name)}</td><td><button data-e="${i}">Edit</button> <button class="stop" data-x="${i}">Delete</button></td></tr>`).join("")}</table></section><section><h3>Admin accounts</h3><table>${al.map(a=>`<tr><td>${esc(a.name)}</td><td>${esc(a.email)}</td><td>${a.id===me.id?"(you)":`<button class="stop" data-ax="${esc(a.id)}">Remove</button>`}</td></tr>`).join("")||"<tr><td>No admin accounts yet. Only the built-in Admin login exists.</td></tr>"}</table><p class="muted">New admins use “Create admin account” on the sign-in page. The 6-digit code goes to the back office, who approve by sharing it.</p></section>`;
  $$("[data-ax]").forEach(b=>b.onclick=async()=>{if(confirm("Remove this admin account?")){await api("delAdmin",{id:b.dataset.ax});users()}});
  $$("[data-e]").forEach(b=>b.onclick=()=>{edit=l[b.dataset.e];$("#h").textContent="Edit "+edit.name+" (blank code keeps the old one)";$("#un").value=edit.name});
  $$("[data-x]").forEach(b=>b.onclick=async()=>{if(confirm("Delete user?")){await api("delUser",{user:l[b.dataset.x]});users()}});
  $("#us").onclick=async()=>{
    let photo;const f=$("#up").files[0];
    if(f){const img=await createImageBitmap(f),cv=document.createElement("canvas"),m=Math.min(img.width,img.height);cv.width=cv.height=128;cv.getContext("2d").drawImage(img,(img.width-m)/2,(img.height-m)/2,m,m,0,0,128,128);photo=cv.toDataURL("image/jpeg",.8)}
    await api("saveUser",{user:{id:edit.id,name:$("#un").value.trim(),code:$("#uc").value,photo}});users();
  };
}
function audit(){
  $("main").innerHTML=`<section><div class="row"><select id="s">${options()}</select><button id="go" class="stop" disabled>Start count</button></div><div id="note"></div></section><div id="work"></div>`;
  $("#s").onchange=async()=>{
    meta=await get("meta")||meta;const s=$("#s").value,f=meta.files["aged/"+s];
    $("#go").disabled=!f;$("#go").className=f?"go":"stop";
    $("#note").innerHTML=storeCard(s);
  };
  $("#go").onclick=()=>count($("#s").value);
}
function count(store,o={}){
  const key=`draft-${me.name}-${store}`,rev=o.rev||1,miss=o.missing||[];
  let list=o.list?[...o.list]:JSON.parse(localStorage.getItem(key)||"[]");
  $("#s").disabled=$("#go").disabled=true;
  $("#work").innerHTML=`${rev>1?`<section style="border-color:var(--warn)"><b>Recount #${rev}</b>: your ${list.length} earlier scans are loaded. Scan the missing items and press Submit count again.<div id="miss"></div></section>`:""}<div class="two" style="grid-template-columns:1fr 2fr"><section><p>Scan or type an IMEI or ICCID, then press Enter. You can also paste a list.</p><textarea id="in" rows="3" style="width:100%"></textarea><div class="row"><button id="add">Add</button><button class="q" id="cancel">Change location</button></div></section><section><b id="n"></b><div id="l" style="max-height:60vh;overflow:auto"></div></section></div><button class="go" id="sub">Submit count</button>`;
  let inv=null,idxV=null;const far=new Map(),shards={};
  const shard=(v,k)=>shards[v+k]??=get(`d/idx/${v}/${k}`).catch(()=>null);
  const look=async id=>{if(far.has(id)||!idxV)return;far.set(id,undefined);let r=null;try{r=(await shard(idxV,id.slice(-2)))?.[id]||null}catch{}far.set(id,r);draw()};
  const draw=()=>{localStorage.setItem(key,JSON.stringify(list));
    const rowOf=v=>{const x=inv?.get(v);
      if(x)return {t:"here",p:x.p,k:skuOf(x)||"–",l:x.l||label(store)};
      if(!inv)return {t:"wait"};
      if(!idxV)return {t:"nolookup",p:"Not in this store's file",k:"",l:"(all-stores report not loaded)"};
      const f=far.get(v);
      if(f===undefined)return {t:"wait"};
      return f?{t:"other",p:f[0],k:f[1]||skuOf({p:f[0]})||"–",l:f[2]}:{t:"abo",p:"Not in ABO",k:"",l:""}};
    const R=list.map(rowOf),cnt=t=>R.filter(r=>r.t===t).length;
    $("#n").textContent=`${list.length} scanned`+(inv?` · ${cnt("here")} in this store · ${cnt("other")} in another store · ${cnt("abo")} not in ABO`:"");
    const bg={here:"#dcfce7",other:"#fef3c7",abo:"#fee2e2",nolookup:"#fef3c7"},fg={abo:"#b91c1c"};
    $("#l").innerHTML=list.length?`<table><tr><th>#</th><th>IMEI / ICCID</th><th>Product Name</th><th>Vendor SKU</th><th>Location</th><th></th></tr>${list.map((v,i)=>{const r=R[i];
      return `<tr style="${bg[r.t]?"background:"+bg[r.t]+";":""}${fg[r.t]?"color:"+fg[r.t]+";font-weight:600":""}"><td>${i+1}</td><td class="id">${v}</td><td>${r.t==="wait"?"Looking up…":esc(r.p)}</td><td>${r.t==="wait"?"":esc(dash(r.k))}</td><td>${r.t==="wait"?"":esc(r.l?short(r.l):"–")}</td><td><button class="q" data-r="${i}" aria-label="Remove">✕</button></td></tr>`}).reverse().join("")}</table>`:"";
    if(rev>1){const left=miss.filter(m=>!m.ids.some(i=>list.includes(i)));$("#miss").innerHTML=`<p><b>Still to find: ${left.length}</b></p>`+left.map(m=>`<div class="row"><span class="id">${esc(m.ids.join(" / "))}</span> ${esc(m.product)}</div>`).join("")}
    if(inv)list.forEach(v=>{if(!inv.has(v))look(v)})};
  (async()=>{try{const m=await get("meta"),f=m.files["aged/"+store],map=new Map();idxV=m.files.idx?.v||null;for(const x of (await get(`d/aged/${store}/${f.v}`)).filter(keepItem))x.i.forEach(i=>map.set(i,x));inv=map}catch{inv=new Map()}draw()})();
  const add=()=>{const bad=[],dup=[];for(const t of $("#in").value.split(/[\n,;\t]+/)){const v=t.replace(/\s/g,"").replace(/F$/i,"");if(!v)continue;if(!/^\d{14,22}$/.test(v))bad.push(v);else if(list.includes(v))dup.push(v);else list.push(v)}$("#in").value="";if(bad.length||dup.length)say((bad.length?"Not a valid IMEI or ICCID: "+bad.join(", ")+". ":"")+(dup.length?"Already scanned: "+dup.join(", "):""));draw();$("#in").focus()};
  $("#in").onkeydown=e=>{if(e.key==="Enter"||e.key==="Tab"){e.preventDefault();add()}};
  $("#in").onpaste=()=>setTimeout(add);
  $("#add").onclick=add;
  $("#l").onclick=e=>{const i=e.target.dataset.r;if(i!=null){list.splice(i,1);draw()}};
  $("#cancel").onclick=audit;
  $("#sub").onclick=async e=>{add();if(!list.length||!confirm(`Submit ${rev>1?"recount #"+rev+" with ":""}${list.length} scans?`))return;e.target.disabled=true;try{await reconcile(store,list,rev);localStorage.removeItem(key)}finally{e.target.disabled=false}};
  draw();$("#in").focus();
}
async function reconcile(store,list,rev=1){
  say("Comparing and tracing…",1);
  meta=await get("meta");
  const f0=meta.files["aged/"+store];if(!f0)throw Error("The inventory file was removed. Ask the admin.");
  const items=(await get(`d/aged/${store}/${f0.v}`)).filter(keepItem),scan=new Set(list),known=new Set();
  const rows=items.map(x=>{x.i.forEach(i=>known.add(i));return {status:x.i.some(i=>scan.has(i))?"Matched":"Missing",ids:x.i,product:x.p,sku:skuOf(x),loc:x.l||label(store),notes:[]}});
  const xv=meta.files.idx?.v,sh={};
  for(const i of list)if(!known.has(i)){
    let f=null;if(xv){try{f=(await (sh[i.slice(-2)]??=get(`d/idx/${xv}/${i.slice(-2)}`)))?.[i]||null}catch{}}
    rows.push(f?{status:"Overage",ids:[i],product:f[0],sku:f[1]||skuOf({p:f[0]}),loc:f[2],notes:[]}:{status:"Overage",ids:[i],product:xv?"Not in ABO":"",sku:"",loc:"",notes:[]});
  }
  const cache={},load=k=>cache[k]??=get(k),orders={};
  for(const y of meta.years){const f=meta.files[y+"/orders"];if(f)Object.assign(orders,await load(`d/${y}/orders/${f.v}`))}
  for(const r of rows.filter(r=>r.status!=="Matched")){
    const seen=new Set();
    for(const y of meta.years)for(const type of ["serial","zoho"]){
      const f=meta.files[`${y}/${type}`];if(!f)continue;
      for(const id of r.ids)for(const h of (await load(`d/${y}/${type}/${f.v}/${id.slice(-2)}`))?.[id]||[]){
        const k=type==="serial"?"o"+h[0]:"z"+h[4]+h[0]+h[1];if(seen.has(k))continue;seen.add(k);
        if(type==="serial"){const o=orders[h[0]];r.notes.push(`Order ${h[0]}, shipped ${String(h[1]).slice(0,10)}: ${o?`ordered to ${place(o[0])} (${o[2]})`:"not found in Order History"}`)}
        else r.notes.push(`Zoho transfer ${String(h[2]).slice(0,10)}: ${place(h[0])} to ${place(h[1])}`);
      }
    }
    if(!r.notes.length)r.notes=["No history in uploaded reports"];
  }
  const data={store,name:label(store),at:new Date().toLocaleString(),ts:Date.now(),scanned:list.length,rev,scans:list,rows};
  const {key}=await api("audit",{data}),d={...data,by:me.name,key};
  say(me.role==="admin"?"Count submitted. Emailing the results to the back office…":"Count submitted.",1);
  let mail="sent";
  try{await sendMail(d);say(me.role==="admin"?"Count submitted and emailed to the back office.":"Count submitted.")}
  catch(e){mail="failed";say("Count saved, but the email was not sent: "+e.message,1)}
  results(d,mail);
}
const toB64=buf=>new Promise(res=>{const r=new FileReader();r.onload=()=>res(r.result.split(",")[1]);r.readAsDataURL(new Blob([buf]))});
const sendMail=async d=>api("email",{key:d.key,name:reportName(d),file:await toB64(await buildWorkbook(d))});
const saveFile=(buf,name)=>{const a=document.createElement("a");a.href=URL.createObjectURL(new Blob([buf],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"}));a.download=name;a.click();setTimeout(()=>URL.revokeObjectURL(a.href),5000)};
function recount(d,missing){
  audit();$("#s").value=d.store;
  $("#s").onchange().then(()=>count(d.store,{list:d.scans,rev:(d.rev||1)+1,missing}));
}
function results(d,mail){
  d.ts??=+String(d.key||"").slice(6).split("-")[0]||Date.now();
  const admin=me.role==="admin",rows=reportRows(d),n=counts(rows),RC=COLORS,own=admin||d.by===me.name,showAct=admin||rows.some(r=>r.act||r.adate||r.rcpt||r.ctn),xd=admin?d:{...d,rows:d.rows.map(({bo,...r})=>r)};
  const ids=r=>r.ids.map(i=>`<div><small>${IDKIND(i)==="imei"?"IMEI":"ICCID"}</small>${esc(i)}</div>`).join("");
  const manual=(r,i)=>r.status==="Matched"?`<td colspan="4" class="muted">–</td>`:`<td><select data-i="${i}" data-f="act">${["","Active","Not Active"].map(o=>`<option${(r.act||"")===o?" selected":""}>${o}</option>`).join("")}</select></td><td><input type="date" data-i="${i}" data-f="adate" value="${esc(r.adate)}"></td><td><input data-i="${i}" data-f="rcpt" value="${esc(r.rcpt)}" placeholder="Receipt ID"></td><td><input data-i="${i}" data-f="ctn" value="${esc(r.ctn)}" placeholder="CTN no."></td>`;
  const cm=(r,i,f,ph,ro)=>r.status==="Matched"?`<td class="muted">–</td>`:ro?`<td>${esc(r[f])}</td>`:`<td><textarea rows="2" data-i="${i}" data-f="${f}" placeholder="${ph}">${esc(r[f])}</textarea></td>`;
  const manualRO=r=>r.status==="Matched"?`<td colspan="4" class="muted">–</td>`:`<td>${esc(r.act)}</td><td>${r.adate?esc(new Date(r.adate+"T00:00:00").toLocaleDateString()):""}</td><td>${esc(r.rcpt)}</td><td>${esc(r.ctn)}</td>`;
  const chip=s=>`<b class="chip" style="background:#${RC[s].tint};color:#${RC[s].dark};border-color:#${RC[s].dark}">${s}: ${n[s]}</b>`;
  const msg=mail==="sent"?(admin?"✔ Results emailed to the back office.":""):mail==="failed"?(admin?"⚠ The email was not sent. Press “Email to back office” to try again.":"⚠ The email was not sent. Please tell the admin, who can resend it from History."):"";
  $("main").innerHTML=`<div class="wide"><section><h3>${esc(short(d.name))}</h3><p>${esc(d.at)}, counted by ${esc(d.by)}, ${d.scanned} scans${(d.rev||1)>1?` (Recount #${d.rev})`:""}</p><div class="row">${ORDER.map(chip).join("")}<button id="x">Download Excel</button>${admin?`<button class="q" id="mail">Email to back office</button>`:""}${d.key&&own?`<button id="save">${admin?"Save updates":"Save comments"}</button>`:""}${d.scans?`<button class="go" id="again">Scan again / add missing items</button>`:""}</div><p id="ms" class="muted">${msg}</p></section>
<section><table class="fit${showAct?" adm":""}"><colgroup><col style="width:92px"><col style="width:235px"><col style="width:210px"><col style="width:96px"><col style="width:170px"><col><col style="width:200px">${showAct?'<col style="width:125px"><col style="width:140px"><col style="width:135px"><col style="width:125px">':""}${admin?'<col style="width:200px">':""}</colgroup>
<tr><th>Result</th><th>IMEI / ICCID</th><th>Product Name</th><th>Vendor SKU</th><th>Location</th><th>Findings (Order / Zoho Transfer History)</th><th class="mh">Manager Comments</th>${showAct?`<th class="mh">Activation Status</th><th class="mh">Active Date</th><th class="mh">Receipt ID</th><th class="mh">CTN Number</th>`:""}${admin?`<th class="mh">BO Comments</th>`:""}</tr>
<tbody id="tb">${rows.map((r,i)=>`<tr style="background:#${RC[r.status].tint}"><td><span class="rs" style="background:#${RC[r.status].dark}">${esc(r.status)}</span></td><td class="id">${ids(r)}</td><td>${esc(r.product||(r.status==="Overage"?NOT_IN_INV:""))}</td><td>${esc(dash(r.sku))}</td><td>${esc(r.loc?dash(short(r.loc)):"–")}</td><td>${(r.notes||[]).map(x=>esc(cleanNote(x))).join("<br>")}</td>${cm(r,i,"mgr","Manager comment",!own)}${admin?manual(r,i):showAct?manualRO(r):""}${admin?cm(r,i,"bo","BO comment"):""}</tr>`).join("")}</tbody></table></section></div>`;
  $("#x").onclick=async()=>{say("Building Excel…",1);saveFile(await buildWorkbook(xd),reportName(d));say("Excel downloaded.")};
  if(admin)$("#mail").onclick=async e=>{e.target.disabled=true;say("Sending email…",1);try{await sendMail(d);say("Email sent to the back office.");$("#ms").textContent="✔ Results emailed to the back office."}catch(err){say("Email failed: "+err.message,1)}finally{e.target.disabled=false}};
  if(d.scans)$("#again").onclick=()=>recount(d,rows.filter(r=>r.status==="Missing"));
  if(d.key&&own){
    let t;const saveNow=async()=>{clearTimeout(t);const {key,...rec}=d;if(!key)return say("Cannot save: this count has no record key.");
      try{if(admin)await put(key,rec);else await api("comments",{key,mgr:Object.fromEntries(d.rows.filter(r=>r.mgr).map(r=>[r.ids.join("|"),r.mgr]))});say(admin?"Updates saved.":"Comments saved.")}catch{}};
    const persist=()=>{clearTimeout(t);say("Saving…",1);t=setTimeout(saveNow,600)};
    $("#save").onclick=saveNow;
    $("#tb").addEventListener("input",e=>{const f=e.target.dataset.f;if(!f)return;rows[e.target.dataset.i][f]=e.target.value;persist()});
  }
}
async function history_(){
  const admin=me.role==="admin",list=(await api("history")).data,keys=list.map(x=>x.key),tsOf=k=>+k.slice(6).split("-")[0];
  const nums=n=>n?` &middot; <span style="color:#b91c1c">Missing ${n.Missing}</span> &middot; <span style="color:#b45309">Overage ${n.Overage}</span> &middot; <span style="color:#15803d">Matched ${n.Matched}</span>`:"";
  $("main").innerHTML=`<section><h3>Submitted counts (${keys.length})</h3>${admin&&keys.length?`<div class="row"><button class="q" id="hall">Select all</button><button class="q" id="hold">Select older than</button><select id="hdays"><option value="7">7 days</option><option value="30" selected>30 days</option><option value="60">60 days</option><option value="90">90 days</option></select><button class="stop" id="hdel" disabled>Delete selected</button><span class="muted" id="hn"></span></div>`:""}${list.map(x=>{const [t,s]=x.key.slice(6).split("-");return `<div class="row">${admin?`<input type="checkbox" data-c="${esc(x.key)}" aria-label="Select">`:""}<button data-k="${esc(x.key)}">Open</button><b>${esc(label(s))}</b> ${new Date(+t).toLocaleString()}${x.by?` &middot; counted by <b>${esc(x.by)}</b>`:""}${x.rev>1?` &middot; Recount #${x.rev}`:""}${nums(x.n)}</div>`}).join("")||"No counts submitted yet."}</section>`;
  $$("[data-k]").forEach(b=>b.onclick=async()=>results({...await get(b.dataset.k),key:b.dataset.k}));
  if(!admin||!keys.length)return;
  const boxes=[...$$("[data-c]")],sel=()=>boxes.filter(x=>x.checked),upd=()=>{const n=sel().length;$("#hdel").disabled=!n;$("#hdel").textContent=n?`Delete selected (${n})`:"Delete selected";$("#hn").textContent=n?`${n} selected`:""};
  boxes.forEach(x=>x.onchange=upd);
  $("#hall").onclick=()=>{const all=sel().length===boxes.length;boxes.forEach(x=>x.checked=!all);upd()};
  $("#hold").onclick=()=>{const cut=Date.now()-$("#hdays").value*864e5;boxes.forEach(x=>x.checked=tsOf(x.dataset.c)<cut);upd();if(!sel().length)say("No counts older than "+$("#hdays").value+" days.")};
  $("#hdel").onclick=async e=>{
    const ks=sel().map(x=>x.dataset.c);
    if(!ks.length||!confirm(`Delete ${ks.length} submitted count${ks.length>1?"s":""}? This cannot be undone.`))return;
    e.target.disabled=true;say("Deleting…",1);
    for(let i=0;i<ks.length;i+=100)await api("delAudit",{keys:ks.slice(i,i+100)});
    say(`Deleted ${ks.length} count${ks.length>1?"s":""}.`);history_();
  };
}
me?start():login();
