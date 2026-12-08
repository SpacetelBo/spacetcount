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
  app.innerHTML=`<section id="login"><h1>SPACECOUNT</h1><form><input id="n" placeholder="Username" required><input id="c" type="password" placeholder="Password or access code" required><button>Sign in</button></form></section>`;
  $("form").onsubmit=async e=>{e.preventDefault();me=await api("login",{name:$("#n").value.trim(),code:$("#c").value});sessionStorage.me=JSON.stringify(me);start()};
}
async function start(){
  meta=await get("meta")||{years:[2024,2025,2026],files:{}};
  stores=meta.files.tree?await get("d/tree/"+meta.files.tree.v):{};
  const admin=me.role==="admin",tabs={Reports:reports,"Store inventory":aged,Users:users,History:history_,Audit:audit};
  app.innerHTML=`<header><b>SPACECOUNT</b>${me.photo?`<img class="av" src="${esc(me.photo)}">`:""}<span>${esc(me.name)}</span>${admin?Object.keys(tabs).map(t=>`<button class="q" data-t="${t}">${t}</button>`).join(""):""}<button class="q" id="out">Sign out</button></header><main></main>`;
  $("#out").onclick=logout;
  $$("[data-t]").forEach(b=>b.onclick=()=>tabs[b.dataset.t]());
  admin?reports():audit();
}
const sid=s=>{s=String(s??"").trim();return (s.match(/^8022\d(\d{3})\b/)||s.match(/^(\d{3})\b/)||[])[1]||""};
const label=id=>stores[id]?.name||id;
const place=v=>stores[sid(v)]?label(sid(v)):String(v||"unknown");
const ids=v=>String(v??"").match(/\d{14,22}/g)||[];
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
  if(old)await api("del",{key:`d/${slot}/${old.v}/`}),await api("del",{key:`d/${slot}/${old.v}`});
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
  $$("[data-s]").forEach(i=>i.onchange=async()=>{const s=i.dataset.s;if(meta.files[s]&&!confirm("Replace the locked file?"))return redraw();await upload(s,s.split("/").pop(),i.files[0]);await start()});
  $$("[data-d]").forEach(b=>b.onclick=async()=>{if(confirm("Delete this file?")){await save(b.dataset.d,null);redraw()}});
}
function reports(){
  $("main").innerHTML=`<section><h3>Calling tree</h3><table>${slotRow("tree","Spacetel Calling Tree")}</table></section>${meta.years.map(y=>`<section><h3>${y}</h3><table>${Object.entries(TYPES).map(([t,n])=>t==="returns"?`<tr><th>${n}</th><td colspan="2">To be added once a sample is shared</td></tr>`:slotRow(`${y}/${t}`,n)).join("")}</table></section>`).join("")}<button id="yr">Add year ${Math.max(...meta.years)+1}</button>`;
  bind(reports);
  $("#yr").onclick=async()=>{meta.years.push(Math.max(...meta.years)+1);await put("meta",meta);reports()};
}
const options=()=>'<option value="">Select location</option>'+Object.keys(stores).sort().map(i=>`<option value="${i}">${esc(stores[i].name)} (${esc(stores[i].uid)})${meta.files["aged/"+i]?" ✓":""}</option>`).join("");
function aged(){
  $("main").innerHTML=`<section><h3>Aged inventory by store</h3><p>Select the store, then choose its file.</p><select id="s">${options()}</select> <input type="file" id="f" accept=".xlsx,.xls,.csv"><div id="cur"></div></section>`;
  $("#s").onchange=()=>{const s=$("#s").value;$("#cur").innerHTML=meta.files["aged/"+s]?`<table>${slotRow("aged/"+s,"Current file",false)}</table>`:"";bind(aged)};
  $("#f").onchange=async e=>{
    const s=$("#s").value,file=e.target.files[0];e.target.value="";
    if(!s)return say("Select a location first.");
    say("Reading file…",1);
    const {h,rows}=table(await book(file),["Location Name","IMEI 1","IMEI 2","ICCID","Status"]),c=n=>h.indexOf(n);
    const mine=rows.filter(r=>sid(r[c("Location Name")])===s),locs=new Set(rows.map(r=>sid(r[c("Location Name")])).filter(Boolean));
    if(!mine.length)return alert(`Location mismatch: you selected ${s}, but the file is for ${[...locs].slice(0,5).join(", ")||"no recognised store"}.`);
    if(locs.size>1&&!confirm(`This file covers ${locs.size} locations. Load only store ${s}?`))return say("Upload cancelled.");
    const items=mine.filter(r=>String(r[c("Status")]).trim().toUpperCase()==="AVAILABLE").map(r=>({p:r[c("Product Name")],i:[...new Set(["IMEI 1","IMEI 2","ICCID"].flatMap(x=>ids(r[c(x)])))]})).filter(x=>x.i.length);
    if(!items.length)return alert("No AVAILABLE serialized items for this store.");
    const v=Date.now();
    await put(`d/aged/${s}/${v}`,items);
    await save("aged/"+s,info(v,file,items.length));
    aged();
  };
}
async function users(){
  const l=(await api("users")).data;let edit={};
  $("main").innerHTML=`<section><h3 id="h">Add user</h3><div class="row"><input id="un" placeholder="Name"><input id="uc" placeholder="Access code"><input id="up" type="file" accept="image/*"><button id="us">Save user</button></div></section><section><table>${l.map((u,i)=>`<tr><td>${u.photo?`<img class="av" src="${esc(u.photo)}">`:""}</td><td>${esc(u.name)}</td><td><button data-e="${i}">Edit</button> <button class="stop" data-x="${i}">Delete</button></td></tr>`).join("")}</table></section>`;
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
    meta=await get("meta")||meta;const s=$("#s").value,f=meta.files["aged/"+s],t=stores[s]||{};
    $("#go").disabled=!f;$("#go").className=f?"go":"stop";
    $("#note").textContent=(f?`Inventory file uploaded ${f.at}.`:"Waiting for admin to upload this store's Aged Inventory report.")+(t.am?` Area Manager: ${t.am} ${t.email||""}`:"");
  };
  $("#go").onclick=()=>count($("#s").value);
}
function count(store){
  const key=`draft-${me.name}-${store}`;let list=JSON.parse(localStorage.getItem(key)||"[]");
  $("#s").disabled=$("#go").disabled=true;
  $("#work").innerHTML=`<div class="two"><section><p>Scan or type an IMEI or ICCID, then press Enter. You can also paste a list.</p><textarea id="in" rows="3" style="width:100%"></textarea><div class="row"><button id="add">Add</button><button class="q" id="cancel">Change location</button></div></section><section><b id="n"></b><div id="l" style="max-height:50vh;overflow:auto"></div></section></div><button class="go" id="sub">Submit count</button>`;
  const draw=()=>{localStorage.setItem(key,JSON.stringify(list));$("#n").textContent=`${list.length} scanned`;$("#l").innerHTML=list.map((v,i)=>`<div class="row">${i+1}. <span class="id">${v}</span><button class="q" data-r="${i}" aria-label="Remove">✕</button></div>`).reverse().join("")};
  const add=()=>{const bad=[],dup=[];for(const t of $("#in").value.split(/[\n,;\t]+/)){const v=t.replace(/\s/g,"").replace(/F$/i,"");if(!v)continue;if(!/^\d{14,22}$/.test(v))bad.push(v);else if(list.includes(v))dup.push(v);else list.push(v)}$("#in").value="";if(bad.length||dup.length)say((bad.length?"Not a valid IMEI or ICCID: "+bad.join(", ")+". ":"")+(dup.length?"Already scanned: "+dup.join(", "):""));draw();$("#in").focus()};
  $("#in").onkeydown=e=>{if(e.key==="Enter"||e.key==="Tab"){e.preventDefault();add()}};
  $("#in").onpaste=()=>setTimeout(add);
  $("#add").onclick=add;
  $("#l").onclick=e=>{const i=e.target.dataset.r;if(i!=null){list.splice(i,1);draw()}};
  $("#cancel").onclick=audit;
  $("#sub").onclick=async e=>{add();if(!list.length||!confirm(`Submit ${list.length} scans?`))return;e.target.disabled=true;try{await reconcile(store,list);localStorage.removeItem(key)}finally{e.target.disabled=false}};
  draw();$("#in").focus();
}
async function reconcile(store,list){
  say("Comparing and tracing…",1);
  meta=await get("meta");
  const f0=meta.files["aged/"+store];if(!f0)throw Error("The inventory file was removed. Ask the admin.");
  const items=await get(`d/aged/${store}/${f0.v}`),scan=new Set(list),known=new Set();
  const rows=items.map(x=>{x.i.forEach(i=>known.add(i));return {status:x.i.some(i=>scan.has(i))?"Matched":"Missing",ids:x.i,product:x.p,notes:[]}});
  for(const i of list)if(!known.has(i))rows.push({status:"Overage",ids:[i],product:"",notes:[]});
  const cache={},load=k=>cache[k]??=get(k),orders={};
  for(const y of meta.years){const f=meta.files[y+"/orders"];if(f)Object.assign(orders,await load(`d/${y}/orders/${f.v}`))}
  for(const r of rows.filter(r=>r.status!=="Matched")){
    const seen=new Set();
    for(const y of meta.years)for(const type of ["serial","zoho"]){
      const f=meta.files[`${y}/${type}`];if(!f)continue;
      for(const id of r.ids)for(const h of (await load(`d/${y}/${type}/${f.v}/${id.slice(-2)}`))?.[id]||[]){
        const k=type==="serial"?"o"+h[0]:"z"+h[4]+h[0]+h[1];if(seen.has(k))continue;seen.add(k);
        if(type==="serial"){const o=orders[h[0]];r.notes.push(`Order ${h[0]}, shipped ${String(h[1]).slice(0,10)}: ${o?`ordered to ${place(o[0])} (${o[2]})`:"not found in Order History"}`)}
        else r.notes.push(`Zoho transfer ${String(h[2]).slice(0,10)}: ${place(h[0])} to ${place(h[1])} (column "${h[3]}")`);
      }
    }
    if(!r.notes.length)r.notes=["No history in uploaded reports"];
  }
  const data={store,name:label(store),at:new Date().toLocaleString(),scanned:list.length,rows};
  await api("audit",{data});say("Count submitted.");
  results({...data,by:me.name});
}
function results(d){
  const col={Missing:"--no",Overage:"--warn",Matched:"--ok"},order=Object.keys(col);
  const rows=[...d.rows].sort((a,b)=>order.indexOf(a.status)-order.indexOf(b.status));
  $("main").innerHTML=`<section><h3>${esc(d.name)}</h3><p>${esc(d.at)}, counted by ${esc(d.by)}, ${d.scanned} scans</p><div class="row">${order.map(s=>`<b style="color:var(${col[s]})">${s}: ${rows.filter(r=>r.status===s).length}</b>`).join("")}<button id="x">Download Excel</button></div></section><section><table><tr><th>Result</th><th>IMEI / ICCID</th><th>Product</th><th>Findings</th></tr>${rows.map(r=>`<tr><td style="color:var(${col[r.status]})">${esc(r.status)}</td><td class="id">${esc(r.ids.join(" / "))}</td><td>${esc(r.product)}</td><td>${r.notes.map(esc).join("<br>")}</td></tr>`).join("")}</table></section>`;
  $("#x").onclick=()=>{const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(rows.map(r=>({Store:d.name,Result:r.status,"ID 1":r.ids[0],"ID 2":r.ids[1]||"","ID 3":r.ids[2]||"",Product:r.product,Findings:r.notes.join(" | ")}))),"Audit");XLSX.writeFile(wb,`SPACECOUNT_${d.store}.xlsx`)};
}
async function history_(){
  const keys=(await api("list",{key:"audit/"})).data.sort().reverse();
  $("main").innerHTML=`<section><h3>Submitted counts</h3>${keys.map(k=>{const [t,s]=k.slice(6).split("-");return `<div class="row"><button data-k="${esc(k)}">Open</button>${esc(label(s))}, ${new Date(+t).toLocaleString()}</div>`}).join("")||"No counts submitted yet."}</section>`;
  $$("[data-k]").forEach(b=>b.onclick=async()=>results(await get(b.dataset.k)));
}
me?start():login();
